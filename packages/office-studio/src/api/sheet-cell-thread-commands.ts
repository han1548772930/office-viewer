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
    const target = requested ?? (selected && { unitId: selected.unitId, sheetId: selected.sheetId,
      row: primary?.row ?? selected.startRow, col: primary?.column ?? selected.startColumn })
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
  api.registerCommand<SheetCellNoteTarget & { change: SheetCellThreadChange }, boolean>(SHEET_CELL_THREAD_COMMANDS.change, target => {
    const { range, sheet, check } = captureSheetCellCommentTarget(api, target)
    check(false)
    const prior = sheetCellCommentAt(sheet.cellThreads, target, range)
    const scope = { sheetId: sheet.id, row: prior?.row ?? range.startRow, col: prior?.col ?? range.startCol, rootId: prior?.root.id }
    return api.commitSheetThread(target.unitId, scope, target.change, () => check(false))
  })
}
