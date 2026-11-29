import type { OfficeStudio } from './office-studio.ts'
import type { ApiSheetSelection, Disposable } from './events.ts'
import { cloneModel } from '../domain/serialization.ts'
import { requireSheetTable, sheetTableDataRows } from '../features/sheet-tables/sheet-table-filter.ts'
import { SHEET_TABLE_ROW_COMMANDS, SheetTableRowMergeConfirmationError, planSheetTableRowCommand,
  sheetTableAppendRowsInput, sheetTableRowCommandInput, type SheetTableRowCommandInput } from '../features/sheet-tables/sheet-table-rows.ts'
import { workbookCommandGuard } from './workbook-command-guards.ts'
import { sheetTableCommandTarget } from './sheet-table-filter-commands.ts'

export function registerSheetTableRowCommands(api: OfficeStudio): Disposable {
  function executeRow(raw: unknown, action: 'insert' | 'remove', selection = false, append = false): boolean {
    const originalGuard = workbookCommandGuard(raw), signature = JSON.stringify(raw)
    originalGuard?.()
    const simple = selection || append ? sheetTableAppendRowsInput(raw) : undefined
    const direct = simple ?? sheetTableRowCommandInput(raw), target = sheetTableCommandTarget(api, direct)
    const selected = api.getSelectionState(direct.unitId, target.table.sheetId), selectionSignature = JSON.stringify(selected)
    let input: SheetTableRowCommandInput
    if (append) input = { ...direct, index: sheetTableDataRows(target.table).endRow + 1 }
    else if (selection) {
      if (!selected || selected.ranges.length !== 1) throw new RangeError('表格行命令需要一个位于表内的连续选区。')
      const range = selected.ranges[0]!
      if (range.startColumn < target.table.range.startCol || range.endColumn > target.table.range.endCol
        || range.startRow < target.table.range.startRow || range.endRow > target.table.range.endRow) throw new RangeError('选区必须完整位于目标表格。')
      input = { ...direct, index: range.startRow, count: range.endRow - range.startRow + 1 }
    } else input = sheetTableRowCommandInput(raw)
    const assertCurrent = () => {
      originalGuard?.()
      if (JSON.stringify(raw) !== signature) throw new Error('表格行命令参数已在准备期间变化。')
      target.assertCurrent()
      if (selection && JSON.stringify(api.getSelectionState(input.unitId, target.table.sheetId)) !== selectionSignature) throw new Error('表格行命令选区已改变。')
    }
    assertCurrent()
    const plan = planSheetTableRowCommand(target.model, input, action, api.currentUserId, api.regionalSettings.region.value)
    const assertPlanCurrent = () => {
      assertCurrent()
      for (const [sheetId, ranges] of Object.entries(plan.affected)) {
        api.assertCanViewWorksheet(input.unitId, sheetId); api.assertCanEditWorksheet(input.unitId, sheetId)
        for (const range of ranges) { api.assertCanViewRange(input.unitId, sheetId, range); api.assertCanEditRange(input.unitId, sheetId, range) }
      }
    }
    assertPlanCurrent()
    if (plan.requiresConfirmation) throw new SheetTableRowMergeConfirmationError(plan.mergeRanges)
    const table = requireSheetTable(plan.workbook, input.tableId), rows = sheetTableDataRows(table)
    const row = rows.startRow <= rows.endRow ? Math.min(input.index, rows.endRow) : table.range.startRow
    const column = selected?.primary && selected.primary.column >= table.range.startCol && selected.primary.column <= table.range.endCol
      ? selected.primary.column : table.range.startCol
    const after: ApiSheetSelection = { ranges: [{ unitId: input.unitId, sheetId: table.sheetId, startRow: row, endRow: row,
      startColumn: column, endColumn: column, rangeType: 0 }], activeRangeIndex: 0, primary: { row, column } }
    const changed = api.commitWorkbook(input.unitId, action === 'insert' ? '插入表格行' : '删除表格行', model => {
      assertPlanCurrent(); Object.assign(model, plan.workbook)
    }, { ...target.options, assertCurrent: assertPlanCurrent, ...(selected ? { selections: { sheetId: table.sheetId, before: selected, after } } : {}) })
    if (changed) {
      const published = api.getWorkbookModel(input.unitId), revision = api.getWorkbookRevision(input.unitId)
      const current = () => api.getWorkbookModel(input.unitId) === published && api.getWorkbookRevision(input.unitId) === revision
      api.publishObserverEvent('SheetStructureChanged', () => ({ workbookId: input.unitId, sheetId: table.sheetId, edits: [cloneModel(plan.edit)] }), current)
      for (const [sheetId, ranges] of Object.entries(plan.affected)) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: input.unitId, sheetId,
        ranges: ranges.map(range => ({ unitId: input.unitId, sheetId, startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol })) }), current)
    }
    return changed
  }
  const registrations: Disposable[] = [
    api.registerCommand<unknown, boolean>(SHEET_TABLE_ROW_COMMANDS.insert, raw => executeRow(raw, 'insert')),
    api.registerCommand<unknown, boolean>(SHEET_TABLE_ROW_COMMANDS.remove, raw => executeRow(raw, 'remove')),
    api.registerCommand<unknown, boolean>(SHEET_TABLE_ROW_COMMANDS.append, raw => executeRow(raw, 'insert', false, true)),
    api.registerCommand<unknown, boolean>(SHEET_TABLE_ROW_COMMANDS.insertSelection, raw => executeRow(raw, 'insert', true)),
    api.registerCommand<unknown, boolean>(SHEET_TABLE_ROW_COMMANDS.removeSelection, raw => executeRow(raw, 'remove', true)),
  ]
  return { dispose() { registrations.forEach(registration => registration.dispose()) } }
}
