import { DocBlockType, isDocumentNoteKind } from '../domain/document-kinds'
import type { FDocument } from './facade'
import { bodyRecord } from './document-body-style'
import { DOCUMENT_BODY_TOKENS as T, documentBodyLocalOffset } from './document-body-types'
import { assertDocumentPublicRange, type DocumentPublicBodyIndex } from './document-public-body'
import { collapsedSelection, documentBlockAncestry, findDocumentBlockContainer, textTargets } from '../features/document/model/document-model'
import { isDocumentStructuredBlock, isDocumentTextBlock } from '../features/document/model/document-structural-blocks'
import { documentNoteReferenceOffsets } from '../features/document/model/document-note-boundary'
import type { DocumentPublicRangeDeletePlan } from '../features/document/services/document-public-range-mutation'

export interface DocumentPublicDeleteRange { startOffset: number; endOffset: number; segmentId?: string }

export function normalizeDocumentPublicDeleteRange(index: DocumentPublicBodyIndex, range: DocumentPublicDeleteRange): DocumentPublicDeleteRange {
  if (!range || !Number.isSafeInteger(range.startOffset) || !Number.isSafeInteger(range.endOffset)
    || range.segmentId !== undefined && typeof range.segmentId !== 'string') throw new RangeError('文档删除范围必须使用整数 UTF-16 坐标。')
  const stream = index.data.body.dataStream, protectedEnd = stream.endsWith('\r\n') ? Math.max(0, stream.length - 2) : stream.length
  const endOffset = Math.min(Math.max(range.endOffset, 0), protectedEnd), startOffset = Math.min(Math.max(range.startOffset, 0), endOffset)
  assertDocumentPublicRange(index, startOffset, endOffset)
  return { ...range, startOffset, endOffset }
}

/** Fixed selection normalization preserves partial block/column sentinels and
 * the last required paragraph in each surviving editing container. */
export function documentPublicRangeDeletePlan(index: DocumentPublicBodyIndex, start: number, end: number): DocumentPublicRangeDeletePlan {
  assertDocumentPublicRange(index, start, end)
  const plan: DocumentPublicRangeDeletePlan = { textRanges: [], removeBlockIds: [], merges: [], emptyNotes: [] }
  if (start === end) return plan
  const structures = index.structures.blocks, complete = new Set(structures.filter(entry => entry.end > entry.start
    && start <= entry.start && end >= entry.end).map(entry => entry.block.id))
  const protectedOffsets = new Set<number>(), rawSelected = (at: number) => start <= at && end > at
  const fullStructures = structures.filter(entry => complete.has(entry.block.id)
    && (isDocumentStructuredBlock(entry.block) || entry.block.type === DocBlockType.Table))
  const structuralTokens = new Set<string>([T.blockStart, T.blockEnd, T.groupStart, T.groupEnd, T.columnStart, T.columnEnd,
    T.tableStart, T.tableEnd, T.rowStart, T.rowEnd, T.cellStart, T.cellEnd])
  for (let at = start; at < end; at++) if (structuralTokens.has(index.data.body.dataStream[at]!)
    && !fullStructures.some(entry => at >= entry.start && at < entry.end)) protectedOffsets.add(at)
  const containers = new Map<ReturnType<typeof findDocumentBlockContainer>, typeof index.positions>()
  for (const position of index.positions) if (isDocumentTextBlock(position.block)) {
    const container = findDocumentBlockContainer(index.model, position.block.id), values = containers.get(container) ?? []
    values.push(position); containers.set(container, values)
  }
  for (const positions of containers.values()) {
    if (!positions.length || (documentBlockAncestry(index.model, positions[0]!.block.id) ?? []).slice(0, -1)
      .some(block => complete.has(block.id))) continue
    const marks = positions.flatMap(position => {
      const paragraph = index.data.body.paragraphs?.find(paragraph => paragraph.paragraphId === position.block.id)
      return paragraph ? [paragraph.startIndex] : []
    })
    if (marks.length && marks.every(rawSelected)) protectedOffsets.add(marks.at(-1)!)
  }
  // A protected CR retains its original paragraph identity even when all of
  // that paragraph's visible text was selected.
  for (const entry of structures) if (isDocumentTextBlock(entry.block)) {
    const mark = index.data.body.paragraphs?.find(paragraph => paragraph.paragraphId === entry.block.id)?.startIndex
    if (mark !== undefined && protectedOffsets.has(mark)) complete.delete(entry.block.id)
  }
  const removed = (id: string) => (documentBlockAncestry(index.model, id) ?? []).some(block => complete.has(block.id))
  plan.removeBlockIds = structures.filter(entry => complete.has(entry.block.id)
    && !(documentBlockAncestry(index.model, entry.block.id) ?? []).slice(0, -1).some(block => complete.has(block.id))).map(entry => entry.block.id)
  const selected = (at: number) => rawSelected(at) && !protectedOffsets.has(at)
  const positions = index.positions.filter(position => !removed(position.block.id) && isDocumentTextBlock(position.block))
  for (const position of [...positions].reverse()) {
    const from = Math.max(start, position.start), to = Math.min(end, position.end)
    if (to < from) continue
    const localStart = documentBodyLocalOffset(position, from, 'start'), localEnd = documentBodyLocalOffset(position, to, 'end')
    if (localStart < localEnd) plan.textRanges.push({ paragraphId: position.block.id, startOffset: localStart, endOffset: localEnd })
    const references = documentNoteReferenceOffsets(position.block.runs), used = new Set<string>()
    for (const span of position.spans) if (span.noteReference && span.targetStart === span.targetEnd && start <= span.sourceStart && end >= span.sourceEnd) {
      const reference = references.find(reference => reference.startOffset === span.targetStart && reference.endOffset === span.targetEnd && !used.has(reference.runId))
      const run = reference && position.block.runs.find(run => run.id === reference.runId)
      const raw = bodyRecord(run?.metadata?.note ?? run?.metadata?.noteReference), id = raw.noteId ?? raw.id ?? raw.footnoteId ?? raw.endnoteId
      const kind = raw.kind ?? raw.type ?? raw.noteType ?? (raw.footnoteId !== undefined ? 'footnote' : raw.endnoteId !== undefined ? 'endnote' : undefined)
      if (run && (typeof id === 'string' || typeof id === 'number') && isDocumentNoteKind(kind)) {
        used.add(run.id); plan.emptyNotes.push({ runId: run.id, kind, noteId: String(id) })
      }
    }
  }
  for (const position of positions) {
    const paragraph = index.data.body.paragraphs?.find(paragraph => paragraph.paragraphId === position.block.id)
    if (!paragraph || !selected(paragraph.startIndex)) continue
    const container = findDocumentBlockContainer(index.model, position.block.id)!, at = container.indexOf(position.block)
    const next = container.slice(at + 1).find(block => !removed(block.id))
    // Domain paragraphs always own a terminator. An edge adjacent to a
    // surviving structural block keeps that legal boundary and its prefix.
    if (!next || !isDocumentTextBlock(next)) continue
    plan.merges.push({ leftParagraphId: position.block.id, rightParagraphId: next.id })
  }
  return plan
}

export function deleteDocumentPublicRange(document: FDocument, range: DocumentPublicDeleteRange): boolean {
  const segmentId = range.segmentId ?? '', index = document.getPublicBodyIndex(segmentId)
  const normalized = normalizeDocumentPublicDeleteRange(index, range)
  if (normalized.startOffset === normalized.endOffset) return false
  const plan = documentPublicRangeDeletePlan(index, normalized.startOffset, normalized.endOffset)
  if (!plan.textRanges.length && !plan.removeBlockIds.length && !plan.merges.length && !plan.emptyNotes.length) return false
  const target = textTargets(index.model)[0] ?? (index.model.blocks[0] ? { blockId: index.model.blocks[0].id } : undefined)
  if (!target) throw new RangeError('公开文档范围没有可编辑的来源段落。')
  const host = document.getSegmentHost(segmentId)
  return document.executeCommand({ id: 'doc.command.delete-public-range', plan, preserveInputSelection: true, ...(host ? { host } : {}) },
    collapsedSelection({ ...target, offset: 0 })).changed
}
