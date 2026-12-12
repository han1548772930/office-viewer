import type { OfficeStudio } from './office-studio.ts'
import type { ApiSheetSelection, Disposable } from './events.ts'
import { cloneModel } from '../domain/serialization.ts'
import { requireSheetTable } from '../features/sheet-tables/sheet-table-filter.ts'
import { SHEET_TABLE_COLUMN_COMMANDS, SheetTableColumnMergeConfirmationError, planSheetTableColumnCommand, sheetTableColumnCommandInput } from '../features/sheet-tables/sheet-table-columns.ts'
import { sheetTableCommandTarget } from './sheet-table-filter-commands.ts'
import { assertSheetTableCommandContext } from '../features/sheet-tables/sheet-table-create.ts'
import { SHEET_TABLE_SELECTION_COLUMN_COMMANDS, sheetTableContextSelection } from '../features/sheet-tables/sheet-table-context-selection.ts'
import { workbookCommandGuard } from './workbook-command-guards.ts'

function selectionColumns(api: OfficeStudio, value: unknown) {
  assertSheetTableCommandContext(value)
  if ('index' in value || 'count' in value) throw new TypeError('选区列命令按当前选区确定列位置和数量。')
  const unitId = value.unitId ?? api.activeWorkbookId
  if (!unitId) return
  const model = api.getWorkbookModel(unitId), sheetId = value.sheetId ?? value.subUnitId ?? model?.activeSheetId
  if (!model || !sheetId) return
  const selected = api.getSelectionState(unitId, sheetId)
  if (!selected) return
  const table = model.tables?.find(entry => entry.sheetId === sheetId && (value.tableId === undefined || value.tableId === entry.id)
    && sheetTableContextSelection(entry.range, selected.ranges))
  if (!table) return
  const columns = sheetTableContextSelection(table.range, selected.ranges)!.columns
  const input = sheetTableColumnCommandInput({ ...value, unitId, sheetId, tableId: table.id, ...columns })
  const signature = JSON.stringify(selected)
  return { input, assertSelection() {
    if (JSON.stringify(api.getSelectionState(unitId, sheetId)) !== signature
      || value.unitId === undefined && api.activeWorkbookId !== unitId
      || value.sheetId === undefined && value.subUnitId === undefined && model.activeSheetId !== sheetId) {
      throw new Error('表格列命令选区或工作表已改变。')
    }
  } }
}

export function registerSheetTableColumnCommands(api: OfficeStudio): Disposable {
  function executeColumn(action: 'insert' | 'remove', raw: unknown, selection = false): boolean {
    const guard = workbookCommandGuard(raw), signature = JSON.stringify(raw)
    guard?.()
    const selected = selection ? selectionColumns(api, raw === undefined ? {} : raw) : undefined
    if (selection && !selected) return false
    const input = selected?.input ?? sheetTableColumnCommandInput(raw), target = sheetTableCommandTarget(api, input)
    selected?.assertSelection()
    const plan = planSheetTableColumnCommand(target.model, input, action, api.currentUserId, api.regionalSettings.region.value)
    const assertCurrent = () => {
      guard?.()
      if (JSON.stringify(raw) !== signature) throw new Error('表格列命令参数已在准备期间变化。')
      target.assertCurrent()
      for (const [sheetId, ranges] of Object.entries(plan.affected)) {
        api.assertCanViewWorksheet(input.unitId, sheetId); api.assertCanEditWorksheet(input.unitId, sheetId)
        for (const range of ranges) { api.assertCanViewRange(input.unitId, sheetId, range); api.assertCanEditRange(input.unitId, sheetId, range) }
      }
      selected?.assertSelection()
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
  }
  const registrations = (['insert', 'remove'] as const).flatMap(action => [
    api.registerCommand<unknown, boolean>(SHEET_TABLE_COLUMN_COMMANDS[action], raw => executeColumn(action, raw)),
    api.registerCommand<unknown, boolean>(SHEET_TABLE_SELECTION_COLUMN_COMMANDS[action], raw => executeColumn(action, raw, true)),
  ])
  return { dispose() { registrations.forEach(registration => registration.dispose()) } }
}
