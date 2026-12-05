import type { WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import type { HistoryEntry, HistorySnapshotPublication } from '../../platform/history/history-types.ts'
import { clearFormulaSpillCell, readFormulaSpillOwner } from './formula-spill.ts'
import { FORMULA_DERIVED_METADATA_KEYS } from './formula-cache-provenance.ts'

interface WorkbookSnapshotPair { before: WorkbookModel; after: WorkbookModel }
const snapshotsByCallback = new WeakMap<() => void, WorkbookSnapshotPair>()

/** Compare author inputs without turning a calculated spill into author values.
 * Extents, formatting, permission rules and every unknown source field remain
 * part of the comparison. No cache is copied across a different author input.
 */
export function equivalentWorkbookFormulaInputs(left: WorkbookModel, right: WorkbookModel): boolean {
  const author = (model: WorkbookModel): WorkbookModel => {
    const result = cloneModel(model)
    for (const sheet of result.sheets) for (const [key, original] of Object.entries(sheet.cells)) {
      const cell = readFormulaSpillOwner(original) ? clearFormulaSpillCell(original) : original
      if (cell.formula) {
        cell.value = null; cell.display = ''; cell.dataType = 'formula'; delete cell.cachedDataType
      }
      if (original.formula || readFormulaSpillOwner(original)) {
        const metadata = { ...cell.metadata }
        for (const name of FORMULA_DERIVED_METADATA_KEYS) delete metadata[name]
        cell.metadata = Object.keys(metadata).length ? metadata : undefined
      }
      sheet.cells[key] = cell
    }
    return result
  }
  return equivalentModelData(author(left), author(right), ['modified', 'activeSheetId'])
}

export function createWorkbookSnapshotHistory(before: WorkbookModel, after: WorkbookModel,
  publish: (model: WorkbookModel, direction: 'initial' | 'undo' | 'redo') => void): Pick<HistoryEntry, 'undo' | 'redo'> {
  const snapshots = { before, after }
  let initial = true
  const undo = () => publish(snapshots.before, 'undo')
  const redo = () => { publish(snapshots.after, initial ? 'initial' : 'redo'); initial = false }
  snapshotsByCallback.set(undo, snapshots); snapshotsByCallback.set(redo, snapshots)
  return { undo, redo }
}

/** Linked publication reads the same cache owners as ordinary history. */
export function workbookSnapshotHistoryModel(callbacks: Pick<HistoryEntry, 'undo' | 'redo'>, direction: 'initial' | 'undo' | 'redo'): WorkbookModel {
  const snapshots = snapshotsByCallback.get(callbacks.undo)
  if (!snapshots || snapshots !== snapshotsByCallback.get(callbacks.redo)) throw new Error('工作簿历史快照所有者不匹配。')
  return direction === 'undo' ? snapshots.before : snapshots.after
}

/** An amendment retains the original undo and the shared cache owner. */
export function prepareWorkbookSnapshotHistoryAmend(entry: Pick<HistoryEntry, 'undo' | 'redo'>,
  after: WorkbookModel, publish: (model: WorkbookModel, initial: boolean) => void): Pick<HistoryEntry, 'redo'> & HistorySnapshotPublication {
  const snapshots = snapshotsByCallback.get(entry.undo)
  if (!snapshots || snapshots !== snapshotsByCallback.get(entry.redo)) throw new Error('工作簿历史没有可合并的快照。')
  const previous = snapshots.after
  let committed = false
  const redo = () => {
    if (!committed) publish(after, true)
    else publish(snapshots.after, false)
  }
  snapshotsByCallback.set(redo, snapshots)
  return { redo, commit: () => { snapshots.after = after; committed = true },
    rollback: () => { snapshots.after = previous; committed = false } }
}

/** Rebase only snapshots with the exact author input that produced the result.
 * Other history inputs keep their own caches and recalculate on replay. */
export function prepareWorkbookFormulaHistoryRebase(entries: readonly HistoryEntry[],
  source: WorkbookModel, result: WorkbookModel, revision: number): HistorySnapshotPublication {
  const pairs = new Map<WorkbookSnapshotPair, { before: boolean; after: boolean }>()
  for (const entry of entries) {
    const snapshots = snapshotsByCallback.get(entry.undo)
    if (snapshots && snapshots === snapshotsByCallback.get(entry.redo)) {
      const sides = pairs.get(snapshots) ?? { before: false, after: false }
      sides.before ||= entry.before === revision; sides.after ||= entry.after === revision
      if (sides.before || sides.after) pairs.set(snapshots, sides)
    }
  }
  const refresh = (snapshot: WorkbookModel): WorkbookModel => {
    if (!equivalentWorkbookFormulaInputs(snapshot, source)) return snapshot
    const updated = cloneModel(result)
    updated.modified = snapshot.modified; updated.activeSheetId = snapshot.activeSheetId
    return updated
  }
  const prepared = [...pairs].map(([snapshots, sides]) => ({ snapshots, originalBefore: snapshots.before, originalAfter: snapshots.after,
    before: sides.before ? refresh(snapshots.before) : snapshots.before, after: sides.after ? refresh(snapshots.after) : snapshots.after }))
  let committed = false
  return { commit: () => {
    for (const { snapshots, originalBefore, originalAfter } of prepared) {
      if (snapshots.before !== originalBefore || snapshots.after !== originalAfter) throw new Error('公式缓存准备期间历史快照已更换。')
    }
    for (const { snapshots, before, after } of prepared) { snapshots.before = before; snapshots.after = after }
    committed = true
  }, rollback: () => {
    if (!committed) return
    for (const { snapshots, originalBefore, originalAfter } of prepared) { snapshots.before = originalBefore; snapshots.after = originalAfter }
    committed = false
  } }
}

/** The collaboration adapter retains canonical snapshots in addition to the
 * callbacks. Refresh those independent owners by the same input proof. */
export function rebaseWorkbookFormulaAdapterSnapshot(value: unknown, source: WorkbookModel, result: WorkbookModel): unknown {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return value
  const candidate = value as Partial<WorkbookModel>
  if (candidate.kind !== 'workbook' || candidate.id !== source.id || !Array.isArray(candidate.sheets)) return value
  // Adapter snapshots are validated by their own adapter before entering history.
  if (!equivalentWorkbookFormulaInputs(candidate as WorkbookModel, source)) return value
  const updated = cloneModel(result)
  if (!Object.hasOwn(value, 'modified')) delete (updated as Partial<WorkbookModel>).modified
  if (!Object.hasOwn(value, 'activeSheetId')) delete (updated as Partial<WorkbookModel>).activeSheetId
  return updated
}
