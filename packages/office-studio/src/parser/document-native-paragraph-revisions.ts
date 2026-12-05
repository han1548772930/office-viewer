import type { DocumentBlock, DocumentModel, InlineRun } from '../domain/model'
import { documentParagraphRevisionLayout, documentSupportsParagraphRevisions, projectDocumentParagraphRevisions,
  refreshDocumentParagraphRevisionWordCount, supportedRevisionParagraph, type DocumentParagraphRevision, type DocumentParagraphRevisionRow } from '../features/document/model/document-paragraph-revisions'
import { runText } from '../features/document/model/document-model'
import { documentRevisionInlineText } from '../features/document/model/document-revisions'
import { isDocumentTextBoundary } from '../features/document/model/document-story'

const record = (value: unknown) => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const rows = (value: unknown): unknown[] => Array.isArray(value) ? value : []
const text = (value: unknown): string | undefined => typeof value === 'string' ? value : undefined
const normalized = (value: string) => documentRevisionInlineText(value)

function sourceRef(value: unknown) { return record(rows(record(value).sourceRefs)[0]) }
function exactBodyOwner(change: Record<string, unknown>, block: DocumentBlock, start: number, end = start): boolean {
  const ref = sourceRef(change)
  return rows(change.sourceRefs).length === 1 && ref.story === 'body' && ref.nodeId === block.id && ref.offsetEncoding === 'utf-16'
    && ref.start === start && ref.end === end
}

function removedRuns(change: Record<string, unknown>, evidence: readonly unknown[], expected: string,
  normalizeRun: (run: unknown, id: string) => InlineRun): InlineRun[] | undefined {
  const content = rows(change.content), children = rows(record(content[0]).children).map(record)
  if (content.length !== 1 || !children.length || children.some(run => run.type !== 'text' || typeof run.text !== 'string'
    || run.link !== undefined || run.fieldInstruction !== undefined || run.noteReference !== undefined)) return undefined
  if (normalized(children.map(run => run.text as string).join('')) !== expected) return undefined
  const runs: InlineRun[] = []
  let child = 0, consumed = 0, position = 0
  for (const raw of evidence) {
    const source = record(raw), span = normalized(text(source.text) ?? '')
    if (!span.length || expected.slice(position, position + span.length) !== span) return undefined
    for (let left = span.length; left;) {
      const current = children[child], rawText = text(current?.text)
      if (!current || rawText === undefined) return undefined
      const take = Math.min(left, rawText.length - consumed)
      if (!isDocumentTextBoundary(rawText, consumed + take)) return undefined
      if (take) runs.push(normalizeRun({ ...current, text: normalized(rawText.slice(consumed, consumed + take)),
        sourceFormat: source.sourceFormat }, `${String(change.id)}-paragraph-run-${runs.length}`))
      consumed += take; left -= take
      if (consumed === rawText.length) { child++; consumed = 0 }
    }
    position += span.length
  }
  return position === expected.length ? runs : undefined
}

function readWholeParagraph(block: DocumentBlock, found: readonly unknown[], normalizeRun: (run: unknown, id: string) => InlineRun): DocumentParagraphRevisionRow | undefined {
  const native = found.map(record), mark = native.find(change => change.scope === 'paragraph_mark')
  const id = text(mark?.id), markId = text(mark?.sourceId), kind = mark?.kind
  const visible = normalized(runText(block.runs))
  if (!mark || !id || !markId || kind !== 'insertion' && kind !== 'deletion' || !exactBodyOwner(mark, block, visible.length)) return undefined
  const source = record(block.metadata.source), details = record(source.details), proof = record(details.officeWholeParagraphRevision)
  if (proof.markSourceId !== markId) return undefined
  const author = text(mark.author) ?? '', date = text(mark.date)
  const runChange = native.find(change => change.scope === 'text'), payload = rows(proof.runs)
  let runs = block.runs
  if (runChange) {
    const captured = normalized(text(runChange.text) ?? ''), runRef = sourceRef(runChange), markRef = sourceRef(mark)
    if (native.length !== 2 || runChange.kind !== kind || proof.textSourceId !== runChange.sourceId || !text(proof.textSourceId)
      || !captured || payload.map(item => normalized(text(record(item).text) ?? '')).join('') !== captured
      || (text(runChange.author) ?? '') !== author || text(runChange.date) !== date || !text(runChange.id)
      || runRef.partName !== markRef.partName || !exactBodyOwner(runChange, block, 0, kind === 'insertion' ? visible.length : 0)) return undefined
    if (kind === 'insertion') { if (captured !== visible) return undefined }
    else {
      if (visible) return undefined
      const removed = removedRuns(runChange, payload, captured, normalizeRun)
      if (!removed?.length) return undefined
      runs = removed
    }
  } else if (visible || native.length !== 1 || proof.textSourceId !== undefined) return undefined
  const { officeWholeParagraphRevision: _consumed, ...retained } = details
  const snapshot = { ...block, runs, metadata: { ...block.metadata, source: { ...source, details: retained } } }
  if (!supportedRevisionParagraph(snapshot)) return undefined
  return { block: snapshot, revision: kind === 'insertion' ? { id, kind, author, date, blockId: block.id }
    : { id, kind, author, date, block: snapshot, beforeBlockId: '' } }
}

export interface ImportedParagraphRevisions {
  paragraphs: DocumentParagraphRevision[]
  /** Changes belonging to a paragraph mark are promoted together or retained together. */
  marked: Set<unknown>
  promoted: boolean
}

export function applyImportedDocumentParagraphRevisions(model: DocumentModel, input: readonly unknown[],
  normalizeRun: (run: unknown, id: string) => InlineRun): ImportedParagraphRevisions {
  const group = new Map<string, unknown[]>(), marked = new Set<unknown>(), ownerIds = new Set<string>()
  for (const item of input) if (record(item).scope === 'paragraph_mark') {
    marked.add(item)
    const owner = text(sourceRef(item).nodeId)
    if (owner) ownerIds.add(owner)
  }
  const unsupported: ImportedParagraphRevisions = { paragraphs: [], marked, promoted: false }
  if (!marked.size) return unsupported
  for (const item of input) {
    const owner = text(sourceRef(item).nodeId)
    if (!owner || !ownerIds.has(owner)) continue
    const list = group.get(owner) ?? []
    list.push(item); group.set(owner, list); marked.add(item)
  }
  if (!documentSupportsParagraphRevisions(model) || !model.blocks.every(supportedRevisionParagraph)) return unsupported
  const layout: DocumentParagraphRevisionRow[] = [], consumed = new Set<string>(), revisionIds = new Set<string>()
  for (const block of model.blocks) {
    const changes = group.get(block.id)
    if (!changes) { layout.push({ block }); continue }
    const row = readWholeParagraph(block, changes, normalizeRun)
    if (!row?.revision || revisionIds.has(row.revision.id) || consumed.has(block.id)) return unsupported
    layout.push(row); consumed.add(block.id); revisionIds.add(row.revision.id)
  }
  if (consumed.size !== group.size || [...marked].some(item => !ownerIds.has(text(sourceRef(item).nodeId) ?? ''))
    || layout.at(-1)?.revision) return unsupported
  const projected = projectDocumentParagraphRevisions(layout, new Set(), 'accept')
  documentParagraphRevisionLayout(projected.blocks, projected.revisions)
  model.blocks = projected.blocks
  refreshDocumentParagraphRevisionWordCount(model)
  return { paragraphs: projected.revisions, marked, promoted: true }
}
