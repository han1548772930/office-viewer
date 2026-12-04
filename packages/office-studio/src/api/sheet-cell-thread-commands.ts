import type { OfficeStudio } from './office-studio'
import { captureSheetCellCommentTarget, type SheetCellNoteTarget } from './sheet-cell-note-commands'
import { cloneModel } from '../domain/serialization'
import type { SheetCellThread } from '../domain/sheet-cell-threads'
import { applySheetCellThreadChange, type SheetCellThreadChange } from '../features/sheet-workbench/sheet-cell-thread-edit'

export const SHEET_CELL_THREAD_COMMANDS = {
  open: 'sheet.operation.open-cell-thread', read: 'sheet.operation.read-cell-thread',
  change: 'sheet.command.change-cell-thread',
} as const

type Owner = (target: SheetCellNoteTarget) => boolean
const editors = new WeakMap<OfficeStudio, Map<string, Owner>>()
export function bindSheetCellThreadEditor(api: OfficeStudio, unitId: string, open: Owner): () => void {
  let owners = editors.get(api)
  if (!owners) { owners = new Map(); editors.set(api, owners) }
  owners.set(unitId, open)
  return () => { if (owners.get(unitId) === open) owners.delete(unitId) }
}
export function disposeSheetCellThreadEditor(api: OfficeStudio, unitId?: string): void {
  if (unitId === undefined) editors.delete(api)
  else editors.get(api)?.delete(unitId)
}

export function registerSheetCellThreadCommands(api: OfficeStudio): void {
  api.registerCommand<SheetCellNoteTarget, boolean>(SHEET_CELL_THREAD_COMMANDS.open, target => {
    captureSheetCellCommentTarget(api, target).check(false)
    return editors.get(api)?.get(target.unitId)?.(target) ?? false
  })
  api.registerCommand<SheetCellNoteTarget, SheetCellThread | undefined>(SHEET_CELL_THREAD_COMMANDS.read, target => {
    const { sheet, range, check } = captureSheetCellCommentTarget(api, target)
    check(false)
    const thread = sheet.cellThreads?.find(item => item.row === target.row && item.col === target.col)
      ?? sheet.cellThreads?.find(item => item.row >= range.startRow && item.row <= range.endRow && item.col >= range.startCol && item.col <= range.endCol)
    return thread && cloneModel(thread)
  })
  api.registerCommand<SheetCellNoteTarget & { change: SheetCellThreadChange }, boolean>(SHEET_CELL_THREAD_COMMANDS.change, target => {
    const { range, sheet, check, user, revision, generation } = captureSheetCellCommentTarget(api, target)
    check(true)
    const prior = sheet.cellThreads?.find(item => item.row === target.row && item.col === target.col)
    const row = prior?.row ?? range.startRow, col = prior?.col ?? range.startCol
    return api.commitWorkbook(target.unitId, '编辑单元格线程评论', draft => {
      applySheetCellThreadChange(draft, sheet.id, row, col, user, target.change)
    }, { expectedRevision: revision, expectedHistoryGeneration: generation, assertCurrent: () => check(true), recalculate: false })
  })
}
