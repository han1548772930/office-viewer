import type { HistorySavepoint } from '../platform/history/history-types'
import type { WorkbookModel } from '../domain/model'
import { equivalentModelData } from '../platform/commands/model-equivalence'
import type { OfficeStudio } from './office-studio'
import { captureSheetCellCommentTarget, type SheetCellNoteTarget } from './sheet-cell-note-commands'
import { cloneModel } from '../domain/serialization'
import { sheetCellCommentAt, type SheetCellThread } from '../domain/sheet-cell-threads'
import type { SheetCellThreadChange } from '../features/sheet-workbench/sheet-cell-thread-edit'

export const SHEET_CELL_THREAD_COMMANDS = {
  open: 'sheet.operation.open-cell-thread', read: 'sheet.operation.read-cell-thread',
  change: 'sheet.command.change-cell-thread', add: 'sheet.operation.show-comment-modal', togglePanel: 'sheet.operation.toggle-comment-panel',
} as const
export type SheetCellThreadTarget = SheetCellNoteTarget

// A cancelled read of an empty anchor must not open a new composer.
export function readSheetCellThreadForEditor(api: OfficeStudio, target: SheetCellNoteTarget): SheetCellThread | undefined | false {
  const { unitId, sheetId } = target
  if (api.isDisposed || api.currentUserId !== target.expectedUserId) return false
  const book = api.getWorkbookModel(unitId), navigation = api.workbenchNavigationGeneration
  if (!book) return false
  const selection = () => JSON.stringify(api.getSelectionState(unitId, sheetId))
  const before = selection(), context = captureSheetCellCommentTarget(api, target)
  const result = api.executeCommandSync<SheetCellNoteTarget, SheetCellThread | undefined | false>(SHEET_CELL_THREAD_COMMANDS.read, target)
  if (result === false || api.isDisposed || book !== api.getWorkbookModel(unitId) || api.currentUserId !== target.expectedUserId
    || navigation !== api.workbenchNavigationGeneration || selection() !== before) return false
  try { context.check(false) } catch { return false }
  const sheet = book.sheets.find(item => item.id === sheetId)
  return sheet === context.sheet && equivalentModelData(result, sheetCellCommentAt(sheet.cellThreads, target, context.range)) ? result : false
}

type ThreadWrite = SheetCellNoteTarget & { change: SheetCellThreadChange }
type ThreadWriteOwner = {
  current: () => boolean
  prior?: SheetCellThread
  started: boolean
  receipt?: { book: WorkbookModel; point: HistorySavepoint }
}
// Keep ownership private and single-use, including when an observer replays the original input.
const threadWrites = new WeakMap<ThreadWrite, ThreadWriteOwner | null>()
export function executeSheetCellThreadEdit(api: OfficeStudio, target: SheetCellNoteTarget, prior: SheetCellThread | undefined,
  change: SheetCellThreadChange, current: () => boolean): 'saved' | 'stale' | 'rejected' {
  const { unitId, expectedRevision, expectedUserId, expectedHistoryGeneration } = target
  if (api.isDisposed || !current() || api.currentUserId !== expectedUserId || expectedRevision === undefined) return 'stale'
  const copy = cloneModel(change)
  if ('mentions' in copy && copy.mentions) {
    for (const mention of copy.mentions) { Object.freeze(mention.person); Object.freeze(mention) }
    Object.freeze(copy.mentions)
  }
  const input = Object.freeze({ ...target, change: Object.freeze(copy) })
  const owner: ThreadWriteOwner = { prior, current, started: false }
  threadWrites.set(input, owner)
  try {
    if (api.executeCommandSync<ThreadWrite, boolean>(SHEET_CELL_THREAD_COMMANDS.change, input) !== true) return current() ? 'rejected' : 'stale'
    const receipt = owner.receipt
    if (!receipt || api.isDisposed || api.currentUserId !== expectedUserId || api.getWorkbookModel(unitId) !== receipt.book
      || api.getWorkbookRevision(unitId) !== expectedRevision + 1 || receipt.point.generation !== expectedHistoryGeneration) return 'stale'
    const live = api.editor.history.captureSavepoint(unitId)
    return live.generation === receipt.point.generation && live.revision === receipt.point.revision ? 'saved' : 'stale'
  } finally { threadWrites.set(input, null) }
}

type Owner = (target: SheetCellNoteTarget) => boolean
const editors = new WeakMap<OfficeStudio, Map<string, { open: Owner; togglePanel?: () => boolean }>>()
export function bindSheetCellThreadEditor(api: OfficeStudio, unitId: string, open: Owner, togglePanel?: () => boolean): () => void {
  let owners = editors.get(api)
  if (!owners) { owners = new Map(); editors.set(api, owners) }
  const owner = { open, togglePanel }
  owners.set(unitId, owner)
  return () => { if (owners.get(unitId) === owner) owners.delete(unitId) }
}
export function disposeSheetCellThreadEditor(api: OfficeStudio, unitId?: string): void {
  if (unitId === undefined) editors.delete(api)
  else editors.get(api)?.delete(unitId)
}

export function registerSheetCellThreadCommands(api: OfficeStudio): void {
  const open = (target: SheetCellNoteTarget) => {
    captureSheetCellCommentTarget(api, target).check(false)
    return editors.get(api)?.get(target.unitId)?.open(target) ?? false
  }
  api.registerCommand(SHEET_CELL_THREAD_COMMANDS.open, open)
  api.registerCommand<SheetCellNoteTarget | undefined, boolean>(SHEET_CELL_THREAD_COMMANDS.add, requested => {
    const selected = api.getSelection(), primary = api.getSelectionState()?.primary
    const target = requested ?? (selected?.unitId && selected.sheetId ? { unitId: selected.unitId, sheetId: selected.sheetId,
      row: primary?.row ?? selected.startRow, col: primary?.column ?? selected.startColumn } : undefined)
    if (!target) return false
    const { sheet, range, check } = captureSheetCellCommentTarget(api, target)
    check(false)
    const thread = sheetCellCommentAt(sheet.cellThreads, target, range)
    const row = thread?.row ?? range.startRow, col = thread?.col ?? range.startCol
    api.assertSheetThreadWriteAllowed(target.unitId, { sheetId: sheet.id, row, col, rootId: thread?.root.id })
    if (sheet.cellNotes?.some(note => note.row === row && note.col === col)) return false
    return editors.get(api)?.get(target.unitId)?.open(target) ?? false
  })
  api.registerCommand<{ unitId?: string } | undefined, boolean>(SHEET_CELL_THREAD_COMMANDS.togglePanel, params => {
    const unitId = params?.unitId ?? api.activeWorkbookId
    if (!unitId || !api.getWorkbookModel(unitId)) return false
    api.assertContentReadAllowed(unitId)
    return editors.get(api)?.get(unitId)?.togglePanel?.() ?? false
  })
  api.registerCommand<SheetCellNoteTarget, SheetCellThread | undefined>(SHEET_CELL_THREAD_COMMANDS.read, target => {
    const { sheet, range, check } = captureSheetCellCommentTarget(api, target)
    check(false)
    const thread = sheetCellCommentAt(sheet.cellThreads, target, range)
    return thread && cloneModel(thread)
  })
  api.registerCommand<ThreadWrite, boolean>(SHEET_CELL_THREAD_COMMANDS.change, target => {
    const owner = threadWrites.get(target)
    if (owner === null || owner?.started) return false
    if (owner) owner.started = true
    const { range, sheet, check, revision, generation } = captureSheetCellCommentTarget(api, target)
    check(false)
    const prior = sheetCellCommentAt(sheet.cellThreads, target, range)
    const scope = { sheetId: sheet.id, row: prior?.row ?? range.startRow, col: prior?.col ?? range.startCol, rootId: prior?.root.id }
    const assertCurrent = () => {
      check(false)
      if (owner && (!owner.current() || !equivalentModelData(owner.prior, sheetCellCommentAt(sheet.cellThreads, target, range)))) {
        throw new Error('评论编辑会话已失效。')
      }
    }
    const { unitId } = target
    const before = owner && api.editor.history.captureSavepoint(unitId)
    const changed = api.commitSheetThread(unitId, scope, target.change, assertCurrent)
    // History observers run inside commitSheetThread. Accept only a single publication
    // from the captured head, then pin it before CommandExecuted observers run.
    if (changed && owner && before && !api.isDisposed) {
      const book = api.getWorkbookModel(unitId)
      if (book && api.getWorkbookRevision(unitId) === revision + 1) {
        const point = api.editor.history.captureSavepoint(unitId)
        const entry = api.editor.history.units[unitId]?.undo.at(-1)
        if (point.generation === generation && entry?.before === before.revision && entry.after === point.revision) {
          owner.receipt = { book, point }
        }
      }
    }
    return changed
  })
}
