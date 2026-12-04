import type { DocumentModel } from '../../../domain/model.ts'
import { cloneModel } from '../../../domain/serialization.ts'
import type { HistoryEntry } from '../../../platform/history/history-types.ts'
import { runText, runsForTarget, textTargets } from '../model/document-model.ts'
import type { DocumentStoryFieldRefreshPlan } from './document-story-fields.ts'
import { rebaseDocumentRevisionsForFieldCaches } from '../model/document-revisions.ts'

interface DocumentSnapshotPair {
  before: DocumentModel
  after: DocumentModel
  pasteSelection?: (direction: 'undo' | 'redo') => void
}
const documentSnapshots = new WeakMap<() => void, DocumentSnapshotPair>()

export function documentHistoryBefore(entry: Pick<HistoryEntry, 'undo' | 'redo'>): DocumentModel {
  const snapshots = documentSnapshots.get(entry.undo)
  if (!snapshots || snapshots !== documentSnapshots.get(entry.redo)) throw new Error('文档历史未提供可合并的快照。')
  return snapshots.before
}

export function bindDocumentPasteHistorySelection(entry: Pick<HistoryEntry, 'undo' | 'redo'>,
  restore: (direction: 'undo' | 'redo') => void): boolean {
  const snapshots = documentSnapshots.get(entry.undo)
  if (!snapshots || snapshots !== documentSnapshots.get(entry.redo)) return false
  snapshots.pasteSelection = restore
  return true
}

/** Callbacks retain one pair of snapshots; removing an entry releases the pair. */
export function createDocumentSnapshotHistory(before: DocumentModel, after: DocumentModel, publish: (model: DocumentModel) => void,
  afterPublish?: (direction: 'undo' | 'redo') => void): Pick<HistoryEntry, 'undo' | 'redo'> {
  const snapshots: DocumentSnapshotPair = { before, after }
  const undo = () => { publish(snapshots.before); afterPublish?.('undo'); snapshots.pasteSelection?.('undo') }
  const redo = () => { publish(snapshots.after); afterPublish?.('redo'); snapshots.pasteSelection?.('redo') }
  documentSnapshots.set(undo, snapshots)
  documentSnapshots.set(redo, snapshots)
  return { undo, redo }
}

/** Stage a new redo for an exact-top history amendment. The original undo and
 * pair identity survive, so later field-cache rebasing still sees one pair.
 * Preparing, refusing an amendment, or a throwing publication changes no pair. */
export function prepareDocumentSnapshotHistoryAmend(entry: Pick<HistoryEntry, 'undo' | 'redo'>, after: DocumentModel,
  publish: (model: DocumentModel) => void): Pick<HistoryEntry, 'redo'> {
  const snapshots = documentSnapshots.get(entry.undo)
  if (!snapshots || snapshots !== documentSnapshots.get(entry.redo)) throw new Error('文档历史未提供可合并的快照。')
  let initial = true
  const redo = () => {
    if (initial) { publish(after); snapshots.after = after; initial = false }
    else { publish(snapshots.after); snapshots.pasteSelection?.('redo') }
  }
  documentSnapshots.set(redo, snapshots)
  return { redo }
}

export function applyDocumentFieldRefreshPlan(model: DocumentModel, plan: DocumentStoryFieldRefreshPlan): void {
  if (plan.sectionHeaderFooters !== undefined) model.sectionHeaderFooters = cloneModel(plan.sectionHeaderFooters)
  if (plan.blocks !== undefined) {
    model.blocks = cloneModel(plan.blocks)
    model.wordCount = textTargets(model).reduce((count, target) => count + runText(runsForTarget(model, target)).replace(/\s/gu, '').length, 0)
  }
  if (plan.contentControls !== undefined) model.contentControls = cloneModel(plan.contentControls)
  if (plan.comments !== undefined) model.comments = cloneModel(plan.comments)
  if (Object.hasOwn(plan, 'footnotes')) model.footnotes = plan.footnotes === undefined ? undefined : cloneModel(plan.footnotes)
  if (Object.hasOwn(plan, 'endnotes')) model.endnotes = plan.endnotes === undefined ? undefined : cloneModel(plan.endnotes)
  if (plan.blocks && plan.bodyRevisionCacheEdits?.length) {
    rebaseDocumentRevisionsForFieldCaches(model, plan.bodyRevisionCacheEdits, plan.onOpen ? undefined : plan.blocks)
  }
}

/** Prepare every retained undo/redo cache before publishing the live update.
 * History labels, revisions, savepoints and stack lengths remain unchanged.
 */
export function prepareDocumentHistoryCacheRebase(entries: readonly Pick<HistoryEntry, 'undo' | 'redo'>[], refresh: (snapshot: DocumentModel) => DocumentModel): () => void {
  const pairs = new Set<DocumentSnapshotPair>()
  for (const entry of entries) {
    const snapshots = documentSnapshots.get(entry.undo)
    if (!snapshots || snapshots !== documentSnapshots.get(entry.redo)) {
      throw new Error('文档历史未提供可重基的快照，无法自动更新字段缓存。')
    }
    pairs.add(snapshots)
  }
  const prepared = [...pairs].map(snapshots => ({ snapshots,
    before: refresh(cloneModel(snapshots.before)), after: refresh(cloneModel(snapshots.after)),
  }))
  return () => {
    for (const { snapshots, before, after } of prepared) { snapshots.before = before; snapshots.after = after }
  }
}
