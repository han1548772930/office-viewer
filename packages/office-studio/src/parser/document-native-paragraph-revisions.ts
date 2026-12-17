import { DocHostKind, DocRevisionKind, isDocumentRevisionKind } from '../domain/document-kinds'
import type { DocumentBlock, DocumentModel, InlineRun } from '../domain/model'
import { documentParagraphRevisionLayout, documentSupportsParagraphRevisions, projectDocumentParagraphRevisions,
  refreshDocumentParagraphRevisionWordCount, supportedRevisionParagraph, supportedRevisionParagraphSuccessor,
  validateDeletedParagraphRevisionChildren, type DocumentParagraphRevision, type DocumentParagraphRevisionRow } from '../features/document/model/document-paragraph-revisions'
import { runText } from '../features/document/model/document-model'
import { documentRevisionInlineText, type DocumentTrackedRevision } from '../features/document/model/document-revisions'
import { isDocumentTextBoundary } from '../features/document/model/document-story'
import { documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import { applyDocumentBlockHostModel, documentModelForStoredBlockHost } from '../features/document/services/document-block-host'

const record = (value: unknown) => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const rows = (value: unknown): unknown[] => Array.isArray(value) ? value : []
const text = (value: unknown): string | undefined => typeof value === 'string' ? value : undefined
const normalized = (value: string) => documentRevisionInlineText(value)
const withSourceAuthor = (value: unknown, sourceAuthorId: string | undefined) => sourceAuthorId === undefined
  ? value : { ...record(value), sourceAuthorId }

function sourceRef(value: unknown) { return record(rows(record(value).sourceRefs)[0]) }
function exactBodyOwner(change: Record<string, unknown>, block: DocumentBlock, start: number, end = start): boolean {
  const ref = sourceRef(change)
  const refs = rows(block.metadata.sourceRefs ?? record(block.metadata.source).sourceRefs)
  const owned = refs.length ? refs.some(value => sourceKey(record(value)) === sourceKey(ref)) : ref.story === 'body' && ref.nodeId === block.id
  return rows(change.sourceRefs).length === 1 && owned && ref.offsetEncoding === 'utf-16'
    && ref.start === start && ref.end === end
}
const sourceKey = (ref: Record<string, unknown>) => JSON.stringify([ref.partName ?? '', ref.story ?? '', ref.nodeId ?? ''])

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

interface WholeParagraphImport extends DocumentParagraphRevisionRow {
  consumed: Array<{ native: unknown; sourceAuthorId?: string }>
  nested: unknown[]
  deletedRuns: Map<unknown, InlineRun[]>
  sourceAuthors: Map<unknown, string>
}

function withoutArchivedDeletions(runs: InlineRun[], deletions: Array<{ start: number; end: number }>): InlineRun[] | undefined {
  const visible: InlineRun[] = []
  let cursor = 0, index = 0
  for (const run of runs) {
    const end = cursor + run.text.length, cut = deletions[index]
    if (!cut || end <= cut.start) visible.push(run)
    else {
      // The proof lists actual native runs, so an omission must cover whole runs.
      if (cursor < cut.start || end > cut.end) return undefined
      if (end === cut.end) index++
    }
    cursor = end
  }
  return index === deletions.length ? visible : undefined
}

function readWholeParagraph(block: DocumentBlock, found: readonly unknown[], normalizeRun: (run: unknown, id: string) => InlineRun): WholeParagraphImport | undefined {
  const native = found.map(record), mark = native.find(change => change.scope === 'paragraph_mark')
  const id = text(mark?.id), markId = text(mark?.sourceId), kind = mark?.kind
  const visible = normalized(runText(block.runs))
  if (!mark || !id || !markId || !isDocumentRevisionKind(kind) || !exactBodyOwner(mark, block, visible.length)) return undefined
  const source = record(block.metadata.source), details = record(source.details), proof = record(details.officeWholeParagraphRevision)
  if (proof.markSourceId !== markId) return undefined
  const author = text(mark.author) ?? '', date = text(mark.date)
  const runChange = native.find(change => change.scope === 'text' && change.sourceId === proof.textSourceId), payload = rows(proof.runs)
  const sourceAuthorId = text(proof.sourceAuthorId), sourceAuthors = new Map<unknown, string>()
  const consumed = [{ native: mark, sourceAuthorId }, ...(runChange ? [{ native: runChange, sourceAuthorId }] : [])]
  const nested: unknown[] = [], deletedRuns = new Map<unknown, InlineRun[]>(), archived: DocumentTrackedRevision[] = []
  const omissions: Array<{ start: number; end: number }> = []
  const childProofs = rows(proof.nested), used = new Set([mark, ...(runChange ? [runChange] : [])])
  if (proof.nested !== undefined && (!Array.isArray(proof.nested) || !runChange)) return undefined
  let runs = block.runs, quoted = visible
  if (runChange) {
    const captured = normalized(text(runChange.text) ?? ''), runRef = sourceRef(runChange), markRef = sourceRef(mark)
    if (native.length !== 2 + childProofs.length || runChange.kind !== kind || proof.textSourceId !== runChange.sourceId || !text(proof.textSourceId)
      || !captured && !childProofs.length || payload.map(item => normalized(text(record(item).text) ?? '')).join('') !== captured
      || (text(runChange.author) ?? '') !== author || text(runChange.date) !== date || !text(runChange.id)
      || runRef.partName !== markRef.partName || !exactBodyOwner(runChange, block, 0, kind === DocRevisionKind.Insertion ? visible.length : 0)) return undefined
    if (kind === DocRevisionKind.Insertion) { if (captured !== visible) return undefined }
    else {
      if (visible) return undefined
      const removed = removedRuns(runChange, payload, captured, normalizeRun)
      if (!removed?.length) return undefined
      runs = removed
      quoted = captured
    }
  } else if (visible || native.length !== 1 || proof.textSourceId !== undefined) return undefined
  let previousEnd = 0, quotedEnd = 0, removedUnits = 0
  for (const raw of childProofs) {
    const child = record(raw), candidates = native.filter(item => item.scope === 'text' && item.sourceId === child.sourceId)
    const change = candidates[0], captured = normalized(text(child.text) ?? ''), start = child.start, end = child.end
    const childId = text(change?.id), childSourceAuthorId = text(child.sourceAuthorId)
    if (candidates.length !== 1 || !change || used.has(change) || !childId || !text(child.sourceId) || !captured
      || change.kind !== child.kind || !isDocumentRevisionKind(child.kind)
      || (text(change.author) ?? '') !== (text(child.author) ?? '') || text(change.date) !== text(child.date)
      || normalized(text(change.text) ?? '') !== captured || typeof start !== 'number' || typeof end !== 'number'
      || !Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < previousEnd || end < start
      || !exactBodyOwner(change, block, kind === DocRevisionKind.Deletion ? 0 : start, kind === DocRevisionKind.Deletion ? 0 : end)) return undefined
    let removed: InlineRun[] | undefined
    if (child.kind === DocRevisionKind.Deletion) {
      if (start !== end || !(removed = removedRuns(change, rows(child.runs), captured, normalizeRun))?.length) return undefined
    } else if (end - start !== captured.length) return undefined
    if (kind === DocRevisionKind.Deletion) {
      const from = child.quotedStart, to = typeof from === 'number' ? from + captured.length : -1
      if (typeof from !== 'number' || !Number.isSafeInteger(from) || from < quotedEnd || from - removedUnits !== start
        || !isDocumentTextBoundary(quoted, from) || !isDocumentTextBoundary(quoted, to) || quoted.slice(from, to) !== captured) return undefined
      const anchor = { id: childId, blockId: block.id, author: text(change.author) ?? '', date: text(change.date),
        sourceAuthorId: childSourceAuthorId, startOffset: start, endOffset: end }
      if (removed) {
        archived.push({ ...anchor, kind: 'deletion', runs: removed })
        omissions.push({ start: from, end: to }); removedUnits += captured.length
      } else archived.push({ ...anchor, kind: 'insertion' })
      quotedEnd = to
      consumed.push({ native: change, sourceAuthorId: childSourceAuthorId })
    } else {
      if (!isDocumentTextBoundary(visible, start) || !isDocumentTextBoundary(visible, end)
        || child.kind === DocRevisionKind.Insertion && visible.slice(start, end) !== captured) return undefined
      if (removed) deletedRuns.set(change, removed)
      if (childSourceAuthorId !== undefined) sourceAuthors.set(change, childSourceAuthorId)
      nested.push(change)
    }
    previousEnd = end; used.add(change)
  }
  if (used.size !== native.length || new Set(native.map(change => change.id)).size !== native.length) return undefined
  if (omissions.length) {
    const retained = withoutArchivedDeletions(runs, omissions)
    if (!retained) return undefined
    runs = retained
  }
  const { officeWholeParagraphRevision: _consumed, ...retained } = details
  const snapshot = { ...block, runs, metadata: { ...block.metadata, source: { ...source, details: retained } } }
  if (!supportedRevisionParagraph(snapshot)) return undefined
  const revision: DocumentParagraphRevision = kind === DocRevisionKind.Insertion ? { id, kind, author, date, sourceAuthorId, blockId: block.id }
    : { id, kind, author, date, sourceAuthorId, block: snapshot, beforeBlockId: '', ...(archived.length ? { children: archived } : {}) }
  if (revision.kind === DocRevisionKind.Deletion) validateDeletedParagraphRevisionChildren(revision)
  return { block: snapshot, consumed, nested, deletedRuns, sourceAuthors, revision }
}

export interface ImportedParagraphRevisions {
  paragraphs: DocumentParagraphRevision[]
  /** An unproved paragraph retains every related record. Verified child text changes remain independent. */
  marked: Set<unknown>
  promoted: Set<unknown>
  deletedRuns: Map<unknown, InlineRun[]>
  sourceAuthors: Map<unknown, string>
  proofs: Array<{ host: DocumentAuxiliaryBlockHost; blockId: string; ownerRefs: unknown[]; revision: unknown }>
}

export function applyImportedDocumentParagraphRevisions(model: DocumentModel, input: readonly unknown[],
  normalizeRun: (run: unknown, id: string) => InlineRun): ImportedParagraphRevisions {
  const group = new Map<string, unknown[]>(), marked = new Set<unknown>(), ownerIds = new Set<string>()
  for (const item of input) if (record(item).scope === 'paragraph_mark') {
    marked.add(item)
    if (text(sourceRef(item).nodeId)) ownerIds.add(sourceKey(sourceRef(item)))
  }
  const result: ImportedParagraphRevisions = { paragraphs: [], marked, promoted: new Set(), deletedRuns: new Map(), sourceAuthors: new Map(), proofs: [] }
  if (!marked.size) return result
  for (const item of input) {
    const owner = sourceKey(sourceRef(item))
    if (!owner || !ownerIds.has(owner)) continue
    const list = group.get(owner) ?? []
    list.push(item); group.set(owner, list); marked.add(item)
  }
  const scopes: Array<{ host?: DocumentAuxiliaryBlockHost; model: DocumentModel }> = [
    { model }, ...documentStoredBlockHosts(model).map(({ host }) => ({ host, model: documentModelForStoredBlockHost(model, host) })),
  ]
  const mapped = new Map<DocumentBlock, unknown[]>(), owners = new Map<string, DocumentBlock[]>()
  for (const scope of scopes) for (const block of scope.model.blocks) {
    const refs = rows(block.metadata.sourceRefs ?? record(block.metadata.source).sourceRefs)
    for (const ref of refs.length ? refs.map(record) : [{ nodeId: block.id, story: 'body' }]) {
      const key = sourceKey(ref), list = owners.get(key) ?? []; list.push(block); owners.set(key, list)
    }
  }
  for (const [key, changes] of group) {
    let candidates = owners.get(key)
    if (!candidates && sourceRef(changes[0]).story === 'body') candidates = model.blocks.filter(block => block.id === sourceRef(changes[0]).nodeId
      && !rows(block.metadata.sourceRefs ?? record(block.metadata.source).sourceRefs).length)
    if (candidates?.length === 1) mapped.set(candidates[0]!, changes)
  }
  const revisionIds = new Set<string>()
  for (const scope of scopes) {
    if (!scope.model.blocks.some(block => mapped.has(block)) || !documentSupportsParagraphRevisions(scope.model)
      || !scope.model.blocks.every(block => !mapped.has(block) || supportedRevisionParagraph(block))) continue
    const layout: DocumentParagraphRevisionRow[] = [], local = new Set<string>(), imports = new Map<DocumentBlock, WholeParagraphImport>()
    let supported = true
    for (const block of scope.model.blocks) {
      const changes = mapped.get(block)
      if (!changes) { layout.push({ block }); continue }
      const row = readWholeParagraph(block, changes, normalizeRun)
      if (!row?.revision || revisionIds.has(row.revision.id) || local.has(row.revision.id)) { supported = false; break }
      layout.push(row); local.add(row.revision.id); imports.set(block, row)
    }
    if (!supported || layout.some((row, index) => row.revision && !supportedRevisionParagraphSuccessor(layout[index + 1]?.block))) continue
    const projected = projectDocumentParagraphRevisions(layout, new Set(), 'accept')
    documentParagraphRevisionLayout(projected.blocks, projected.revisions)
    for (const [block, imported] of imports) {
      for (const revision of imported.nested) result.marked.delete(revision)
      for (const [revision, runs] of imported.deletedRuns) result.deletedRuns.set(revision, runs)
      for (const [revision, author] of imported.sourceAuthors) result.sourceAuthors.set(revision, author)
      for (const { native: revision, sourceAuthorId } of imported.consumed) {
        result.promoted.add(revision)
        if (scope.host?.kind === DocHostKind.Story) result.proofs.push({ host: scope.host, blockId: block.id,
          ownerRefs: rows(block.metadata.sourceRefs ?? record(block.metadata.source).sourceRefs), revision: withSourceAuthor(revision, sourceAuthorId) })
      }
    }
    for (const id of local) revisionIds.add(id)
    result.paragraphs.push(...projected.revisions)
    scope.model.blocks = projected.blocks
    if (scope.host) applyDocumentBlockHostModel(model, scope.host, scope.model, { stored: true })
    else refreshDocumentParagraphRevisionWordCount(model)
  }
  return result
}
