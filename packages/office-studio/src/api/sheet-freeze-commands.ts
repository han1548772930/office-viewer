import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import { fromSheetFreeze, readSheetFreeze, selectionSheetFreeze, setSheetFreeze, type SheetFreeze, type SheetFreezeMode, type SheetFreezeView } from '../domain/sheet-freeze.ts'
import { assertSheetAxisCommandOwner, sheetAxisCommandOwner, type SheetAxisCommandOwner } from '../features/sheet-workbench/sheet-axis-gesture.ts'

export const SET_SHEET_FREEZE_COMMAND = 'sheet.command.set-frozen'
export const CANCEL_SHEET_FREEZE_COMMAND = 'sheet.command.cancel-frozen'
export const SHEET_FREEZE_UI_COMMANDS: Readonly<Record<SheetFreezeMode, string>> = Object.freeze({
  selection: 'sheet.command.set-selection-frozen', row: 'sheet.command.set-row-frozen', column: 'sheet.command.set-col-frozen',
  'first-row': 'sheet.command.set-first-row-frozen', 'first-column': 'sheet.command.set-first-column-frozen', cancel: CANCEL_SHEET_FREEZE_COMMAND,
})
const selectionModes: Record<string, SheetFreezeMode> = Object.fromEntries(Object.entries(SHEET_FREEZE_UI_COMMANDS)
  .map(([mode, command]) => [command, mode as SheetFreezeMode] as const))
const types = ['selection', 'row', 'column', 'first-row', 'first-column'] as const
interface FreezeInput extends Partial<SheetFreeze>, SheetAxisCommandOwner {
  unitId?: string; subUnitId?: string; sheetId?: string; type?: number
  visibleStart?: { row: number; column: number }
  primary?: { row: number; column: number; rangeType?: number }
}

export function registerSheetFreezeCommands(api: OfficeStudio): Disposable {
  const registrations = [SET_SHEET_FREEZE_COMMAND, ...Object.keys(selectionModes)].map(id => api.registerCommand<FreezeInput | undefined, boolean>(id, input => {
    if (input !== undefined && (!input || typeof input !== 'object' || Array.isArray(input))) return false
    if (input?.sheetId && input.subUnitId && input.sheetId !== input.subUnitId) return false
    const unitId = input?.unitId ?? api.activeWorkbookId, workbook = api.getWorkbookModel(unitId)
    const sheetId = input?.subUnitId ?? input?.sheetId ?? workbook?.activeSheetId
    const sheet = workbook?.sheets.find(candidate => candidate.id === sheetId)
    if (!sheet || !sheetId) return false
    const owner = sheetAxisCommandOwner({ ...input })
    const revision = api.getWorkbookRevision(unitId), generation = api.editor.history.captureSavepoint(unitId).generation, userId = api.currentUserId
    const assertCurrent = () => {
      assertSheetAxisCommandOwner(owner, { expectedRevision: api.getWorkbookRevision(unitId),
        expectedHistoryGeneration: api.editor.history.captureSavepoint(unitId).generation, expectedUserId: api.currentUserId })
      if (api.isDisposed || api.getWorkbookModel(unitId) !== workbook || api.getWorkbookRevision(unitId) !== revision
        || api.editor.history.captureSavepoint(unitId).generation !== generation || api.currentUserId !== userId
        || owner.host === 'workbench' && (api.activeWorkbookId !== unitId || api.editor.state.activeKind !== 'workbook'
          || workbook?.activeSheetId !== sheetId)) throw new Error('冻结窗格的目标已更改。')
      api.assertCanViewWorksheet(unitId, sheetId)
      api.assertCanEditWorksheet(unitId, sheetId)
    }
    assertCurrent()
    const rowCount = sheet.rowCount ?? 1_048_576, columnCount = sheet.columnCount ?? 16_384
    let frozen: SheetFreezeView | undefined
    if (id === SET_SHEET_FREEZE_COMMAND) {
      frozen = fromSheetFreeze(input ?? {}, rowCount, columnCount)
    } else {
      const mode = id === SHEET_FREEZE_UI_COMMANDS.selection && input?.type !== undefined ? types[input.type] : selectionModes[id]
      if (!mode) return false
      const selection = api.getSelectionState(unitId, sheetId), range = selection?.ranges.at(-1)
      const primary = input?.primary ?? (range ? { row: selection?.primary?.row ?? range.startRow,
        column: selection?.primary?.column ?? range.startColumn, rangeType: range.rangeType } : undefined)
      const start = input?.visibleStart ?? { row: 0, column: 0 }
      if (!validCell(start, rowCount, columnCount) || primary && !validCell(primary, rowCount, columnCount)) return false
      frozen = selectionSheetFreeze(mode, primary, start, rowCount, columnCount)
    }
    if (!frozen) return false
    const next = frozen, before = readSheetFreeze(sheet)
    if (next.rows === before.rows && next.columns === before.columns && next.firstRow === before.firstRow && next.firstColumn === before.firstColumn) return false
    return api.commitWorkbook(unitId, 'Set worksheet frozen panes', model => {
      assertCurrent()
      setSheetFreeze(model.sheets.find(candidate => candidate.id === sheetId)!, next)
    }, { recalculate: false, expectedRevision: revision, expectedHistoryGeneration: generation, assertCurrent, prepareView: assertCurrent })
  }))
  return { dispose: () => { for (const registration of registrations) registration.dispose() } }
}

function validCell(cell: { row: number; column: number }, rows: number, columns: number): boolean {
  return !!cell && Number.isSafeInteger(cell.row) && cell.row >= 0 && cell.row < rows
    && Number.isSafeInteger(cell.column) && cell.column >= 0 && cell.column < columns
}
