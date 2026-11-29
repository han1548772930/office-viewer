import type { OfficeStudio } from './office-studio.ts'
import type { ApiSheetSelection, Disposable } from './events.ts'
import { cloneModel } from '../domain/serialization.ts'
import { requireSheetTable } from '../features/sheet-tables/sheet-table-filter.ts'
import { SHEET_TABLE_COLUMN_COMMANDS, SheetTableColumnMergeConfirmationError, planSheetTableColumnCommand, sheetTableColumnCommandInput } from '../features/sheet-tables/sheet-table-columns.ts'
import { sheetTableCommandTarget } from './sheet-table-filter-commands.ts'
import { workbookCommandGuard } from './workbook-command-guards.ts'

export function registerSheetTableColumnCommands(api: OfficeStudio): Disposable {
  const registrations = Object.entries(SHEET_TABLE_COLUMN_COMMANDS).map(([action, commandId]) => api.registerCommand<unknown, boolean>(commandId, raw => {
    if (action !== 'insert' && action !== 'remove') return false
    const guard = workbookCommandGuard(raw), signature = JSON.stringify(raw)
    guard?.()
    const input = sheetTableColumnCommandInput(raw), target = sheetTableCommandTarget(api, input)
    const plan = planSheetTableColumnCommand(target.model, input, action, api.currentUserId, api.regionalSettings.region.value)
    const assertCurrent = () => {
      guard?.()
      if (JSON.stringify(raw) !== signature) throw new Error('表格列命令参数已在准备期间变化。')
      target.assertCurrent()
      for (const [sheetId, ranges] of Object.entries(plan.affected)) {
        api.assertCanViewWorksheet(input.unitId, sheetId); api.assertCanEditWorksheet(input.unitId, sheetId)
        for (const range of ranges) { api.assertCanViewRange(input.unitId, sheetId, range); api.assertCanEditRange(input.unitId, sheetId, range) }
      }
    }
    assertCurrent()
    if (plan.requiresConfirmation) throw new SheetTableColumnMergeConfirmationError(plan.mergeRanges)
    const nextTable = requireSheetTable(plan.workbook, input.tableId), before = api.getSelectionState(input.unitId, target.table.sheetId)
    const column = Math.min(input.index, nextTable.range.endCol)
    const after: ApiSheetSelection = { ranges: [{ unitId: input.unitId, sheetId: target.table.sheetId,
      startRow: nextTable.range.startRow, endRow: nextTable.range.startRow, startColumn: column, endColumn: column, rangeType: 0 }],
      activeRangeIndex: 0, primary: { row: nextTable.range.startRow, column } }
    const changed = api.commitWorkbook(input.unitId, action === 'insert' ? '插入表格列' : '删除表格列', model => {
      assertCurrent(); Object.assign(model, plan.workbook)
    }, { ...target.options, assertCurrent, ...(before ? { selections: { sheetId: target.table.sheetId, before, after } } : {}) })
    if (changed) {
      const published = api.getWorkbookModel(input.unitId), revision = api.getWorkbookRevision(input.unitId)
      const current = () => api.getWorkbookModel(input.unitId) === published && api.getWorkbookRevision(input.unitId) === revision
      api.publishObserverEvent('SheetStructureChanged', () => ({ workbookId: input.unitId, sheetId: target.table.sheetId, edits: [cloneModel(plan.edit)] }), current)
      for (const [sheetId, ranges] of Object.entries(plan.affected)) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: input.unitId, sheetId,
        ranges: ranges.map(range => ({ unitId: input.unitId, sheetId, startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol })) }), current)
    }
    return changed
  }))
  return { dispose() { registrations.forEach(registration => registration.dispose()) } }
}
