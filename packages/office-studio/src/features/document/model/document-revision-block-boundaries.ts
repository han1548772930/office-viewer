import type { DocumentBlock } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import type { DocumentBodyMarkerAnchor } from './document-body-marker-revisions'
import { blockAtPoint, runText, textTargets } from './document-model'
import { assertDocumentNoteReferenceBoundaryRank, type DocumentNoteReferenceOffset, documentNoteReferenceOffsets } from './document-note-boundary'
import { assertDocumentNoteReferenceOffsets, compareDocumentNoteBoundaries, remapDocumentNoteBoundaryParagraph } from './document-note-boundary-edit'
import { documentNoteBodyMarkerBoundaryCount, documentNoteBodyMarkerCollection, validateDocumentNoteBodyMarkerCollection, type DocumentNoteBodyMarker } from './document-note-body-marker'
import { isDocumentTextBoundary } from './document-story'

export interface DocumentRevisionParagraphBoundary {
  id: string
  text: string
  absoluteStart: number
  noteReferences: DocumentNoteReferenceOffset[]
  markers: DocumentNoteBodyMarker[]
  markerKind?: 'footnote' | 'endnote'
}

type ParagraphBoundary = DocumentRevisionParagraphBoundary

export type DocumentRevisionBlockBoundaryEdit =
  | { kind: 'range'; before: ParagraphBoundary[]; after: ParagraphBoundary[]; start: DocumentBodyMarkerAnchor; end: DocumentBodyMarkerAnchor }
  | { kind: 'remove'; before: ParagraphBoundary[]; after: ParagraphBoundary[]; destination: DocumentBodyMarkerAnchor }

/** A mutation's actual paragraph/rank geometry, captured before its metadata is
 * changed. This is a transient edit journal, never a second document tree. */
export function documentRevisionParagraphBoundaries(blocks: readonly DocumentBlock[]): ParagraphBoundary[] {
  const model = { blocks: [...blocks] }, paragraphs: ParagraphBoundary[] = []
  let absoluteStart = 0
  for (const target of textTargets(model)) {
    const block = blockAtPoint(model, target)!, text = runText(block.runs), collection = documentNoteBodyMarkerCollection(block)
    paragraphs.push({ id: block.id, text, absoluteStart,
      noteReferences: documentNoteReferenceOffsets(block.runs).map(reference => ({ ...reference })),
      markers: cloneModel(collection?.markers ?? []), ...(collection ? { markerKind: collection.kind } : {}) })
    absoluteStart += text.length + 1
  }
  return paragraphs
}

/** A CR journal describes one concrete replacement. Equal lengths cannot
 * prove that text or reference identities outside its range were retained. */
export function assertDocumentRevisionBlockBoundaryEdit(edit: DocumentRevisionBlockBoundaryEdit): void {
  const check = (paragraphs: readonly ParagraphBoundary[]) => {
    const ids = new Set<string>(), references = new Set<string>(), markers = new Set<string>()
    let absoluteStart = paragraphs[0]?.absoluteStart ?? 0
    if (!Number.isSafeInteger(absoluteStart) || absoluteStart < 0) throw new RangeError('段落修订日志的起点无效。')
    for (const paragraph of paragraphs) {
      if (!paragraph.id || ids.has(paragraph.id) || paragraph.absoluteStart !== absoluteStart) throw new RangeError('段落修订日志的段落身份或顺序无效。')
      ids.add(paragraph.id); absoluteStart += paragraph.text.length + 1
      assertDocumentNoteReferenceOffsets(paragraph.noteReferences, paragraph.text)
      if (paragraph.markerKind) validateDocumentNoteBodyMarkerCollection({ version: 1, kind: paragraph.markerKind, markers: paragraph.markers }, paragraph.text, paragraph.noteReferences)
      else if (paragraph.markers.length) throw new RangeError('段落修订日志的正文标记缺少类型。')
      for (const reference of paragraph.noteReferences) {
        if (references.has(reference.runId)) throw new RangeError('段落修订日志包含重复注释引用。')
        references.add(reference.runId)
      }
      for (const marker of paragraph.markers) {
        if (markers.has(marker.id)) throw new RangeError('段落修订日志包含重复正文标记。')
        markers.add(marker.id)
        documentRevisionParagraphBoundary(paragraph, marker.offset, marker.noteReferenceCount)
      }
    }
    if (!paragraphs.length) throw new RangeError('段落修订日志缺少真实段落。')
  }
  check(edit.before); check(edit.after)
  if (edit.kind === 'remove') { paragraphFor(edit.after, edit.destination); return }
  if (edit.before[0]!.absoluteStart || edit.after[0]!.absoluteStart) throw new RangeError('段落范围修订日志必须从其真实子范围起点开始。')
  const first = paragraphFor(edit.before, edit.start), last = paragraphFor(edit.before, edit.end)
  const start = first.absoluteStart + edit.start.offset, end = last.absoluteStart + edit.end.offset
  const source = edit.before.map(paragraph => paragraph.text).join('\n'), output = edit.after.map(paragraph => paragraph.text).join('\n')
  const insertedLength = output.length - source.length + end - start
  if (end < start || insertedLength < 0 || source.slice(0, start) !== output.slice(0, start)
    || source.slice(end) !== output.slice(start + insertedLength)) throw new RangeError('段落修订日志未保留编辑范围外的真实文字。')
  const references = (paragraphs: readonly ParagraphBoundary[]) => paragraphs.flatMap(paragraph => paragraph.noteReferences.map(reference => ({ ...reference,
    startOffset: paragraph.absoluteStart + reference.startOffset, endOffset: paragraph.absoluteStart + reference.endOffset })))
  const sourceReferences = references(edit.before), outputReferences = new Map(references(edit.after).map(reference => [reference.runId, reference]))
  const startRank = edit.before.filter(paragraph => paragraph.absoluteStart < first.absoluteStart)
    .reduce((count, paragraph) => count + paragraph.noteReferences.length, edit.start.noteReferenceCount)
  const endRank = edit.before.filter(paragraph => paragraph.absoluteStart < last.absoluteStart)
    .reduce((count, paragraph) => count + paragraph.noteReferences.length, edit.end.noteReferenceCount)
  for (const [index, reference] of sourceReferences.entries()) {
    const before = compareDocumentNoteBoundaries(reference.endOffset, index + 1, start, startRank) <= 0
    const after = compareDocumentNoteBoundaries(reference.startOffset, index, end, endRank) >= 0
    if (!before && !after) continue
    const current = outputReferences.get(reference.runId), delta = before ? 0 : output.length - source.length
    if (!current || current.startOffset !== reference.startOffset + delta || current.endOffset !== reference.endOffset + delta) {
      throw new RangeError('段落修订日志未保留编辑范围外的注释引用几何。')
    }
  }
}

export function documentRevisionParagraphBoundary(paragraph: ParagraphBoundary, offset: number,
  noteReferenceCount?: number, bodyMarkerCount?: number, after = false): DocumentBodyMarkerAnchor {
  if (!isDocumentTextBoundary(paragraph.text, offset)) throw new RangeError('段落结构修订锚点不是 UTF-16 文字边界。')
  const rank = assertDocumentNoteReferenceBoundaryRank(paragraph.noteReferences, offset, noteReferenceCount)
  return { blockId: paragraph.id, offset, noteReferenceCount: rank,
    bodyMarkerCount: documentNoteBodyMarkerBoundaryCount(paragraph.markers, offset, rank, bodyMarkerCount, after) }
}

function paragraphFor(paragraphs: readonly ParagraphBoundary[], point: DocumentBodyMarkerAnchor): ParagraphBoundary {
  const paragraph = paragraphs.find(value => value.id === point.blockId)
  if (!paragraph) throw new RangeError('段落结构修订锚点缺少实际来源。')
  documentRevisionParagraphBoundary(paragraph, point.offset, point.noteReferenceCount, point.bodyMarkerCount)
  return paragraph
}

/** Preserve the source side of zero-width notes and symbols through both left
 * editor-block merges and right public-CR merges. Deleted points collapse at
 * the surviving boundary; rejecting a move does not recreate accepted text. */
export function mapDocumentRevisionBlockBoundary(point: DocumentBodyMarkerAnchor,
  edit: DocumentRevisionBlockBoundaryEdit, right = false): DocumentBodyMarkerAnchor | undefined {
  const source = edit.before.find(paragraph => paragraph.id === point.blockId)
  if (!source) return undefined
  documentRevisionParagraphBoundary(source, point.offset, point.noteReferenceCount, point.bodyMarkerCount)
  if (edit.kind === 'remove') {
    const destination = paragraphFor(edit.after, edit.destination)
    return documentRevisionParagraphBoundary(destination, edit.destination.offset,
      edit.destination.noteReferenceCount, edit.destination.bodyMarkerCount)
  }
  const first = paragraphFor(edit.before, edit.start), last = paragraphFor(edit.before, edit.end)
  const start = first.absoluteStart + edit.start.offset, end = last.absoluteStart + edit.end.offset
  const oldEnd = edit.before.at(-1)!.absoluteStart + edit.before.at(-1)!.text.length
  const newEnd = edit.after.at(-1)!.absoluteStart + edit.after.at(-1)!.text.length
  const insertedLength = newEnd - oldEnd + end - start
  if (end < start || insertedLength < 0) throw new RangeError('段落结构修订的替换几何无效。')
  const absolute = source.absoluteStart + point.offset
  const from = compareDocumentNoteBoundaries(absolute, point.noteReferenceCount, start, edit.start.noteReferenceCount)
    || (source.id === first.id ? point.bodyMarkerCount - edit.start.bodyMarkerCount : 0)
  const to = compareDocumentNoteBoundaries(absolute, point.noteReferenceCount, end, edit.end.noteReferenceCount)
    || (source.id === last.id ? point.bodyMarkerCount - edit.end.bodyMarkerCount : 0)
  const collapsed = start === end && edit.start.noteReferenceCount === edit.end.noteReferenceCount
    && edit.start.bodyMarkerCount === edit.end.bodyMarkerCount
  const mappedAbsolute = from < 0 ? absolute : to > 0 || to === 0 && !collapsed
    ? absolute + newEnd - oldEnd : start + (right ? insertedLength : 0)
  const fallback = edit.after.find(paragraph => mappedAbsolute >= paragraph.absoluteStart
    && mappedAbsolute <= paragraph.absoluteStart + paragraph.text.length)
  if (!fallback) throw new RangeError('段落结构修订锚点缺少合并后的实际段落。')
  const references = edit.before.flatMap(paragraph => paragraph.noteReferences.map(reference => ({ ...reference,
    startOffset: paragraph.absoluteStart + reference.startOffset, endOffset: paragraph.absoluteStart + reference.endOffset })))
  const sourceRank = edit.before.filter(paragraph => paragraph.absoluteStart < source.absoluteStart)
    .reduce((count, paragraph) => count + paragraph.noteReferences.length, point.noteReferenceCount)
  const moved = remapDocumentNoteBoundaryParagraph(references, absolute, sourceRank, edit.after,
    { paragraph: fallback, offset: mappedAbsolute - fallback.absoluteStart })
  const rank = assertDocumentNoteReferenceBoundaryRank(moved.paragraph.noteReferences, moved.offset, moved.rank)
  const preceding = new Set(edit.before.flatMap(paragraph => paragraph.markers.filter((_, index) =>
    paragraph.absoluteStart < source.absoluteStart || paragraph.id === source.id && index < point.bodyMarkerCount).map(marker => marker.id)))
  const bodyMarkerCount = moved.paragraph.markers.reduce((count, marker) => {
    const order = compareDocumentNoteBoundaries(marker.offset, marker.noteReferenceCount, moved.offset, rank)
    return count + Number(order < 0 || order === 0 && preceding.has(marker.id))
  }, 0)
  return documentRevisionParagraphBoundary(moved.paragraph, moved.offset, rank, bodyMarkerCount)
}

/** Clip a pending text insertion before moving its surviving pieces. New text
 * and CRs at its caret keep their own ownership, rather than joining its author. */
export function mapDocumentRevisionBlockRange(start: DocumentBodyMarkerAnchor, end: DocumentBodyMarkerAnchor,
  edit: DocumentRevisionBlockBoundaryEdit): Array<{ start: DocumentBodyMarkerAnchor; end: DocumentBodyMarkerAnchor }> | undefined {
  const source = edit.before.find(paragraph => paragraph.id === start.blockId)
  if (!source) return undefined
  if (start.blockId !== end.blockId) throw new RangeError('文字修订的源区间必须位于同一段落。')
  documentRevisionParagraphBoundary(source, start.offset, start.noteReferenceCount, start.bodyMarkerCount)
  documentRevisionParagraphBoundary(source, end.offset, end.noteReferenceCount, end.bodyMarkerCount)
  if (edit.kind === 'remove') return []
  const compare = (point: DocumentBodyMarkerAnchor, boundary: DocumentBodyMarkerAnchor) => {
    const paragraph = paragraphFor(edit.before, boundary)
    return compareDocumentNoteBoundaries(source.absoluteStart + point.offset, point.noteReferenceCount,
      paragraph.absoluteStart + boundary.offset, boundary.noteReferenceCount)
      || (source.id === paragraph.id ? point.bodyMarkerCount - boundary.bodyMarkerCount : 0)
  }
  const pieces: Array<{ start: DocumentBodyMarkerAnchor; end: DocumentBodyMarkerAnchor }> = []
  if (compare(end, edit.start) <= 0 || compare(start, edit.end) >= 0) pieces.push({ start, end })
  else {
    if (compare(start, edit.start) < 0) pieces.push({ start, end: edit.start })
    if (compare(end, edit.end) > 0) pieces.push({ start: edit.end, end })
  }
  return pieces.flatMap(piece => {
    const first = mapDocumentRevisionBlockBoundary(piece.start, edit, true)!, last = mapDocumentRevisionBlockBoundary(piece.end, edit)!
    const from = paragraphFor(edit.after, first), to = paragraphFor(edit.after, last)
    const startAbsolute = from.absoluteStart + first.offset, endAbsolute = to.absoluteStart + last.offset
    const result: Array<{ start: DocumentBodyMarkerAnchor; end: DocumentBodyMarkerAnchor }> = []
    for (const paragraph of edit.after) {
      const a = Math.max(startAbsolute, paragraph.absoluteStart), b = Math.min(endAbsolute, paragraph.absoluteStart + paragraph.text.length)
      if (a >= b) continue
      result.push({ start: paragraph.id === first.blockId ? first : documentRevisionParagraphBoundary(paragraph, a - paragraph.absoluteStart, undefined, undefined, true),
        end: paragraph.id === last.blockId ? last : documentRevisionParagraphBoundary(paragraph, b - paragraph.absoluteStart) })
    }
    return result
  })
}
