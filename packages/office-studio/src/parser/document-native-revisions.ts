import type { DocumentModel, InlineRun } from '../domain/model'
import { blockAtPoint, runText, sliceRuns } from '../features/document/model/document-model'
import { canTrackDocumentInlineRuns, documentRevisionInlineText, documentRevisionTargets, setDocumentRevisionState, sortDocumentRevisions,
  type DocumentRevisionState, type DocumentTrackedRevision } from '../features/document/model/document-revisions'
import { normalizeNativeDocumentReviewProtection, setNativeDocumentReviewProtection } from '../features/document/model/document-review-protection'
import { isDocumentTextBoundary } from '../features/document/model/document-story'
import { applyImportedDocumentParagraphRevisions } from './document-native-paragraph-revisions'

function record(value: unknown): Record<string, unknown> {
  return value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
}
function rows(value: unknown): unknown[] { return Array.isArray(value) ? value : [] }
function string(value: unknown): string | undefined { return typeof value === 'string' ? value : undefined }

/** Duke supplies author, content and checked UTF-16 source references, through
 * the existing parser Worker. Promote only changes that match a model paragraph. */
export function applyImportedDocumentRevisions(model: DocumentModel, input: unknown, normalizeRun: (run: unknown, id: string) => InlineRun): void {
  if (input === undefined) return
  const source = record(input)
  if (source.version !== 1 || typeof source.tracking !== 'boolean' || !Array.isArray(source.revisions)) throw new TypeError('原生文档修订数据无效。')
  const structural = applyImportedDocumentParagraphRevisions(model, source.revisions, normalizeRun)
  const state: DocumentRevisionState = { version: 1, tracking: source.tracking, changes: [], unresolved: [],
    ...(structural.paragraphs.length ? { paragraphs: structural.paragraphs } : {}) }
  const targets = documentRevisionTargets(model), pending = new Map<string, Array<{ revision: DocumentTrackedRevision; native: unknown }>>()
  const unresolved = (id: string, revision: Record<string, unknown>, native: unknown) => {
    const blockIds = rows(revision.sourceRefs).map(ref => string(record(ref).nodeId)).filter((id): id is string => !!id)
    state.unresolved.push({ id, kind: string(revision.kind) ?? 'unknown', scope: string(revision.scope) ?? 'unknown', blockIds, source: native })
  }
  for (const [index, native] of source.revisions.entries()) {
    const revision = record(native), id = string(revision.id) || `native-revision-${index + 1}`
    if (structural.marked.has(native)) {
      if (!structural.promoted) unresolved(id, revision, native)
      continue
    }
    const refs = rows(revision.sourceRefs), ref = record(refs[0]), ownerId = string(ref.nodeId) ?? ''
    const target = targets.get(ownerId), block = target && blockAtPoint(model, target)
    const text = block && runText(block.runs), captured = string(revision.text)
    const { start, end } = ref, kind = revision.kind
    let supported: DocumentTrackedRevision | undefined
    if (block && !block.metadata.nativeComplexInlineBreak && text !== undefined && revision.scope === 'text' && refs.length === 1 && ref.story === 'body'
      && ref.offsetEncoding === 'utf-16' && typeof start === 'number' && typeof end === 'number' && start <= end
      && isDocumentTextBoundary(text, start) && isDocumentTextBoundary(text, end) && captured?.length) {
      const anchor = { id, blockId: block.id, author: string(revision.author) ?? '', date: string(revision.date), startOffset: start, endOffset: end }
      if (kind === 'insertion' && start < end && captured === text.slice(start, end) && canTrackDocumentInlineRuns(sliceRuns(block.runs, start, end), true)) {
        supported = { ...anchor, kind }
      } else if (kind === 'deletion' && start === end) {
        const content = rows(revision.content), children = rows(record(content[0]).children)
        if (content.length === 1 && children.length && children.every(value => {
          const run = record(value)
          return run.type === 'text' && run.fieldInstruction === undefined && run.noteReference === undefined
        })) {
          const runs = children.map((run, i) => normalizeRun(run, `${id}-removed-${i}`))
          if (runText(runs) === captured && canTrackDocumentInlineRuns(runs, true)) {
            supported = { ...anchor, kind, runs: runs.map(run => ({ ...run, text: documentRevisionInlineText(run.text) })) }
          }
        }
      }
    }
    if (!supported) { unresolved(id, revision, native); continue }
    const items = pending.get(supported.blockId) ?? []
    items.push({ revision: supported, native }); pending.set(supported.blockId, items)
  }
  const seen = new Set(structural.paragraphs.map(change => change.id))
  for (const blockId of targets.keys()) {
    const entries = pending.get(blockId)
    if (!entries) continue
    const native = new Map(entries.map(entry => [entry.revision, entry.native]))
    const sorted = sortDocumentRevisions(entries.map(entry => entry.revision))
    // Nested run changes require a tree rather than overlapping flat ranges.
    let end = -1, prior: DocumentTrackedRevision | undefined
    const conflicts = new Set<DocumentTrackedRevision>()
    for (const change of sorted) {
      if (change.startOffset < end && prior) { conflicts.add(change); conflicts.add(prior) }
      if (change.kind === 'insertion' && change.endOffset > end) { end = change.endOffset; prior = change }
    }
    for (const change of sorted) {
      if (conflicts.has(change) || seen.has(change.id)) unresolved(change.id, record(native.get(change)), native.get(change))
      else { seen.add(change.id); state.changes.push(change) }
    }
  }
  setDocumentRevisionState(model, state)
  if (source.protection !== undefined) setNativeDocumentReviewProtection(model, normalizeNativeDocumentReviewProtection(source.protection))
}
