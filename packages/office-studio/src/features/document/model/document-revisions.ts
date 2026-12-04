import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { compareOfficeHistoryText } from '../../history/office-history-text'
import { blockAtPoint, documentId, runText, sliceRuns, textTargets, type DocumentRun, type TextTarget } from './document-model'
import { isDocumentTextBoundary } from './document-story'

interface DocumentRevisionAnchor {
  id: string
  blockId: string
  author: string
  authorId?: string
  date?: string
  /** UTF-16 offsets in the current text. Deleted text has a zero-width anchor. */
  startOffset: number
  endOffset: number
}
export type DocumentTrackedRevision = DocumentRevisionAnchor & (
  | { kind: 'insertion'; runs?: never }
  | { kind: 'deletion'; runs: DocumentRun[] }
)
export interface DocumentUnresolvedNativeRevision {
  id: string
  kind: string
  scope: string
  blockIds: string[]
  /** Native data retained in snapshots while its editing/writing semantics are unsupported. */
  source: unknown
}
export interface DocumentRevisionState {
  version: 1
  tracking: boolean
  changes: DocumentTrackedRevision[]
  unresolved: DocumentUnresolvedNativeRevision[]
}
export interface DocumentRevisionActor { userId: string; author?: string; date?: string }
interface TextEdit { beforeStart: number; beforeEnd: number; afterStart: number; afterEnd: number }
interface DocumentRevisionTextEditHint {
  start: number
  end: number
  text: string
  /** Missing runs identify a derived field/binding cache refresh. */
  beforeRuns?: readonly DocumentRun[]
  trackableInsertion?: boolean
}

const changeLimit = 20_000
const removedTextLimit = 2_000_000
const trackedEditHints = new WeakMap<DocumentModel, Map<string, DocumentRevisionTextEditHint[]>>()
const decidedCandidates = new WeakSet<DocumentModel>()

export function documentRevisionState(model: Pick<DocumentModel, 'metadata'>): DocumentRevisionState {
  const state = model.metadata?.documentRevisions as DocumentRevisionState | undefined
  if (state === undefined) return { version: 1, tracking: false, changes: [], unresolved: [] }
  if (state.version !== 1 || typeof state.tracking !== 'boolean' || !Array.isArray(state.changes) || !Array.isArray(state.unresolved)) {
    throw new TypeError('文档修订状态无效。')
  }
  return state
}

export function setDocumentRevisionState(model: DocumentModel, state: DocumentRevisionState): void {
  if (state.changes.length + state.unresolved.length > changeLimit) throw new RangeError('文档修订数量超出预算。')
  let units = 0
  for (const change of state.changes) if (change.kind === 'deletion') {
    for (const run of change.runs) units += run.text.length
    if (units > removedTextLimit) throw new RangeError('修订保留的删除文本超出预算。')
  }
  if (state.tracking || state.changes.length || state.unresolved.length) {
    model.metadata = { ...model.metadata, documentRevisions: state }
  } else if (model.metadata?.documentRevisions !== undefined) {
    delete model.metadata.documentRevisions
  }
}

export function documentRevisionTargets(model: Pick<DocumentModel, 'blocks'>): Map<string, TextTarget> {
  return new Map(textTargets(model).map(target => [target.cellBlockId ?? target.blockId, target]))
}

/** Keep concrete edit ranges through same-character replacements and distinguish
 * derived cache refreshes from the author's edits in the same transaction. */
export function noteDocumentRevisionTextEdit(model: DocumentModel, blockId: string, edit: DocumentRevisionTextEditHint): void {
  if (model.metadata?.documentRevisions === undefined) return
  let hints = trackedEditHints.get(model)
  if (!hints) { hints = new Map(); trackedEditHints.set(model, hints) }
  const edits = hints.get(blockId) ?? []
  edits.push(edit); hints.set(blockId, edits)
}

/** Accept/reject supplies its own rebase so that a rejected deletion does not
 * become a new tracked insertion and vice versa. */
export function markDocumentRevisionDecision(model: DocumentModel): void { decidedCandidates.add(model) }

function verifiedEditHints(before: string, after: string, hints?: readonly DocumentRevisionTextEditHint[]): readonly DocumentRevisionTextEditHint[] | undefined {
  if (!hints?.length || (before.length + after.length) * (hints.length - 1) > 8_000_000) return undefined
  let current = before
  const changed: DocumentRevisionTextEditHint[] = []
  for (const hint of hints) {
    const { start, end, text } = hint
    if (start > end || !isDocumentTextBoundary(current, start) || !isDocumentTextBoundary(current, end)) return undefined
    if (current.slice(start, end) === text) continue
    current = current.slice(0, start) + text + current.slice(end)
    changed.push(hint)
  }
  return current === after ? changed : undefined
}

function editRanges(before: string, after: string): TextEdit[] {
  const diff = compareOfficeHistoryText(before, after)
  const edits: TextEdit[] = []
  let bi = 0, ai = 0, b = 0, a = 0, oldConsumed = 0, currentConsumed = 0
  while (bi < diff.before.length || ai < diff.after.length) {
    const old = diff.before[bi], current = diff.after[ai]
    if (old?.kind === 'equal' && current?.kind === 'equal') {
      // Either side may have coalesced across an edit on the other side.
      const count = Math.min(old.text.length - oldConsumed, current.text.length - currentConsumed)
      b += count; a += count; oldConsumed += count; currentConsumed += count
      if (oldConsumed === old.text.length) { bi++; oldConsumed = 0 }
      if (currentConsumed === current.text.length) { ai++; currentConsumed = 0 }
      continue
    }
    const beforeStart = b, afterStart = a
    if (old?.kind === 'delete') { b += old.text.length; bi++ }
    if (current?.kind === 'insert') { a += current.text.length; ai++ }
    if (beforeStart === b && afterStart === a) throw new Error('无法对齐修订前后的文本。')
    const previous = edits.at(-1)
    if (previous?.beforeEnd === beforeStart && previous.afterEnd === afterStart) { previous.beforeEnd = b; previous.afterEnd = a }
    else edits.push({ beforeStart, beforeEnd: b, afterStart, afterEnd: a })
  }
  return edits
}

function mapPoint(offset: number, edit: TextEdit, right: boolean): number {
  if (offset < edit.beforeStart) return offset
  if (offset > edit.beforeEnd) return offset + edit.afterEnd - edit.beforeEnd
  if (offset === edit.beforeEnd && edit.beforeStart < edit.beforeEnd) return edit.afterEnd
  return right ? edit.afterEnd : edit.afterStart
}

/** Rebase remaining changes through a concrete edit. Editing the middle of an
 * addition keeps the untouched pieces and does not claim the new text for its author. */
export function rebaseDocumentRevisionsForEdit(changes: readonly DocumentTrackedRevision[], edit: TextEdit, restoredIndex?: number): DocumentTrackedRevision[] {
  const result: DocumentTrackedRevision[] = []
  for (const [index, change] of changes.entries()) {
    if (change.kind === 'deletion') {
      if (index === restoredIndex) continue
      const offset = mapPoint(change.startOffset, edit, restoredIndex !== undefined && index > restoredIndex)
      result.push({ ...change, startOffset: offset, endOffset: offset }); continue
    }
    const start = change.startOffset, end = change.endOffset
    if (end <= edit.beforeStart || start >= edit.beforeEnd) {
      result.push({ ...change, startOffset: mapPoint(start, edit, true), endOffset: mapPoint(end, edit, false) }); continue
    }
    if (start < edit.beforeStart) result.push({ ...change, endOffset: edit.afterStart })
    if (end > edit.beforeEnd) result.push({ ...change, id: start < edit.beforeStart ? documentId('revision') : change.id,
      startOffset: edit.afterEnd, endOffset: mapPoint(end, edit, false) })
  }
  return result
}

function outsidePendingInsertions(start: number, end: number, changes: readonly DocumentTrackedRevision[]): Array<[number, number]> {
  const ranges: Array<[number, number]> = []
  let position = start
  for (const change of changes) if (change.kind === 'insertion' && change.endOffset > position && change.startOffset < end) {
    if (change.startOffset > position) ranges.push([position, change.startOffset])
    position = Math.min(end, change.endOffset)
  }
  if (position < end) ranges.push([position, end])
  return ranges
}

export function sortDocumentRevisions(changes: DocumentTrackedRevision[]): DocumentTrackedRevision[] {
  return changes.sort((a, b) => a.startOffset - b.startOffset || Number(a.kind === 'insertion') - Number(b.kind === 'insertion'))
}

/** Preserve paragraph topology, relationships and canonical text as the source
 * of truth. Revision metadata carries only pending plain/rich inline text. */
export function canTrackDocumentInlineRuns(runs: readonly DocumentRun[], allowSoftBreaks = false): boolean {
  return runs.every(run => !/[\uFFFC\r]/u.test(run.text) && (allowSoftBreaks || !run.text.includes('\n'))
    && !run.metadata?.note && !run.metadata?.noteReference && !run.metadata?.footnoteId && !run.metadata?.endnoteId
    && !run.metadata?.noteBodyMarker && !run.metadata?.shapeAtom && !run.metadata?.chartAtom && !run.metadata?.imageAtom
    && !run.metadata?.latexFormula)
}

/** The transaction invokes this on its final candidate before history is
 * published. Undo/redo uses already reconciled snapshots and does not retrack. */
export function reconcileDocumentRevisionsAfterEdit(before: DocumentModel, after: DocumentModel, actor: DocumentRevisionActor): void {
  if (decidedCandidates.has(after) || before.metadata?.documentRevisions === undefined) return
  const oldState = documentRevisionState(before), state = documentRevisionState(after)
  if (!oldState.tracking && !oldState.changes.length) return
  const oldTargets = documentRevisionTargets(before), newTargets = documentRevisionTargets(after)
  const hints = trackedEditHints.get(after)
  const byBlock = new Map<string, DocumentTrackedRevision[]>()
  for (const change of oldState.changes) {
    const entries = byBlock.get(change.blockId) ?? []
    entries.push(change); byBlock.set(change.blockId, entries)
    if (!newTargets.has(change.blockId)) throw new Error('此结构编辑会移除尚待处理的修订。请先处理该修订。')
  }
  // Do not represent changes to paragraph boundaries as text deletion and
  // reinsertion. The shared document structure still applies normally.
  const sameTopology = oldTargets.size === newTargets.size && [...oldTargets.keys()].every(id => newTargets.has(id))
  const capture = oldState.tracking && sameTopology
  const date = actor.date ?? new Date().toISOString()
  const changes: DocumentTrackedRevision[] = []
  for (const [blockId, target] of newTargets) {
    const oldTarget = oldTargets.get(blockId)
    if (!oldTarget || !capture && !byBlock.has(blockId)) continue
    const previous = blockAtPoint(before, oldTarget), candidate = blockAtPoint(after, target)
    if (!previous || !candidate) continue
    const oldText = runText(previous.runs), text = runText(candidate.runs)
    let revisions = sortDocumentRevisions(byBlock.get(blockId) ?? [])
    const blockHints = hints?.get(blockId)
    if (oldText !== text) {
      const verified = verifiedEditHints(oldText, text, blockHints)
      const edits = verified ? verified.map(({ start, end, text }): TextEdit => ({ beforeStart: start, beforeEnd: end,
        afterStart: start, afterEnd: start + text.length })) : editRanges(oldText, text).reverse()
      // Unknown writes mixed with a derived refresh cannot be attributed safely.
      const containsUnverifiedCache = !verified && blockHints?.some(hint => !hint.beforeRuns)
      if (!sameTopology && revisions.length && edits.some(edit => revisions.some(revision =>
        revision.startOffset <= edit.beforeEnd && revision.endOffset >= edit.beforeStart))) {
        throw new Error('此结构编辑会改变尚待处理的修订。请先处理该修订。')
      }
      for (const [index, sourceEdit] of edits.entries()) {
        const hint = verified?.[index]
        const edit = { ...sourceEdit, afterStart: sourceEdit.beforeStart,
          afterEnd: sourceEdit.beforeStart + sourceEdit.afterEnd - sourceEdit.afterStart }
        const originals = hint?.beforeRuns ?? previous.runs
        const oldRevisions = revisions
        revisions = rebaseDocumentRevisionsForEdit(revisions, edit)
        if (!capture || containsUnverifiedCache || hint && !hint.beforeRuns) continue
        const common = { blockId, author: actor.author || actor.userId, authorId: actor.userId, date }
        const removals: Array<{ from: number; revision: DocumentTrackedRevision }> = []
        for (const [start, end] of outsidePendingInsertions(edit.beforeStart, edit.beforeEnd, oldRevisions)) {
          const runs = sliceRuns(originals, start, end)
          if (!canTrackDocumentInlineRuns(runs)) continue
          removals.push({ from: start, revision: { ...common, id: documentId('revision'), kind: 'deletion',
            startOffset: edit.afterStart, endOffset: edit.afterStart, runs: cloneModel(runs) } })
        }
        // Earlier source offsets remain earlier even when several deletions
        // collapse to the same current caret (e.g. repeated Backspace).
        for (const removal of removals.reverse()) {
          const after = oldRevisions.findIndex(change => change.kind === 'deletion' && change.startOffset > removal.from)
          const next = after < 0 ? -1 : revisions.findIndex(change => change.id === oldRevisions[after]!.id)
          revisions.splice(next < 0 ? revisions.length : next, 0, removal.revision)
        }
        const trackableInsertion = hint ? hint.trackableInsertion
          : canTrackDocumentInlineRuns(sliceRuns(candidate.runs, sourceEdit.afterStart, sourceEdit.afterEnd))
        if (edit.afterStart < edit.afterEnd && trackableInsertion) {
          revisions.push({ ...common, id: documentId('revision'), kind: 'insertion', startOffset: edit.afterStart, endOffset: edit.afterEnd })
        }
        sortDocumentRevisions(revisions)
      }
    }
    for (const revision of revisions) {
      if (!isDocumentTextBoundary(text, revision.startOffset) || !isDocumentTextBoundary(text, revision.endOffset)) throw new RangeError('修订端点不在 UTF-16 文本边界。')
    }
    changes.push(...revisions)
  }
  setDocumentRevisionState(after, { ...state, changes })
}
