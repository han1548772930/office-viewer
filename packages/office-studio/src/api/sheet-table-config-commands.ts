import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import { cloneModel } from '../domain/serialization.ts'
import { assertSheetTableCommandContext } from '../features/sheet-tables/sheet-table-create.ts'
import { DELETE_SHEET_TABLE_COMMAND, SHEET_TABLE_CONFIG_COMMAND, prepareSheetTableConfigMetadata, sheetTableConfigInput } from '../features/sheet-tables/sheet-table-config.ts'
import { prepareSheetTableCalculatedColumn } from '../features/sheet-tables/sheet-table-calculated-columns.ts'
import { requireSheetTable, sheetTableDataRows } from '../features/sheet-tables/sheet-table-filter.ts'
import { applyWorkbookTableConfigResources } from '../features/sheet-workbench/sheet-table-config-resources.ts'
import { compactSheetClipboardRanges } from '../features/sheet-workbench/sheet-clipboard-changes.ts'
import { assertSheetClipboardWorkbookChangesEditable } from '../features/sheet-workbench/sheet-clipboard-permissions.ts'
import { assertSheetRangeChangedValuesValid } from '../features/sheet-workbench/sheet-range-editor-validation.ts'
import { refreshWorkbookCellStyles } from '../features/sheet-workbench/sheet-style-inheritance.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { sheetTableCommandTarget } from './sheet-table-filter-commands.ts'

/** One public configuration command owns all eight fixed configuration fields.
 * Metadata edits never borrow the physical row/column movement commands. */
export function registerSheetTableConfigCommands(api: OfficeStudio): Disposable {
  const registrations: Disposable[] = [api.registerCommand<unknown, boolean>(SHEET_TABLE_CONFIG_COMMAND, raw => {
    const guard = workbookCommandGuard(raw), signature = workbookCommandParamsSignature(raw)
    guard?.()
    const input = sheetTableConfigInput(raw), model = api.getWorkbookModel(input.unitId)
    if (!model) throw new Error('表格配置工作簿已关闭。')
    const table = requireSheetTable(model, input.tableId, input.sheetId ?? input.subUnitId)
    const calculatedOnly = !!input.calculatedColumn && !['name', 'updateRange', 'rowColOperation', 'theme', 'options', 'filterButtons', 'sortInfo'].some(key => Object.hasOwn(input, key))
    const index = input.calculatedColumn ? table.columns.findIndex(column => column.id === input.calculatedColumn!.columnId) : -1, data = sheetTableDataRows(table)
    if (input.calculatedColumn && index < 0) throw new RangeError('计算列不属于目标表格。')
    const columnRanges = data.startRow <= data.endRow && index >= 0 ? [{ startRow: data.startRow, endRow: data.endRow,
      startCol: table.range.startCol + index, endCol: table.range.startCol + index }] : []
    const target = sheetTableCommandTarget(api, input, calculatedOnly ? columnRanges : undefined)
    let candidate = prepareSheetTableConfigMetadata(model, input)
    if (input.calculatedColumn) candidate = prepareSheetTableCalculatedColumn(candidate, { unitId: input.unitId, tableId: input.tableId,
      sheetId: table.sheetId, calculatedColumn: input.calculatedColumn })
    applyWorkbookTableConfigResources(candidate, model, table.id)
    refreshWorkbookCellStyles(candidate, undefined, false, api.regionalSettings.region.value)
    for (const before of model.sheets) assertSheetRangeChangedValuesValid(before, candidate, before.id,
      { userId: api.currentUserId, region: api.regionalSettings.region.value })
    // The standalone calculated field has an explicitly checked column scope;
    // every actual cell/other-resource change still enters the normal check.
    const affected = assertSheetClipboardWorkbookChangesEditable(model, calculatedOnly ? { ...candidate,
      tables: candidate.tables?.map(next => next.id === table.id ? table : next) } : candidate, api.currentUserId)
    if (calculatedOnly) affected[table.sheetId] = compactSheetClipboardRanges([...(affected[table.sheetId] ?? []), ...columnRanges])
    const assertCurrent = () => {
      guard?.(); target.assertCurrent()
      if (workbookCommandParamsSignature(raw) !== signature) throw new Error('表格配置参数已改变。')
      for (const [sheetId, ranges] of Object.entries(affected)) for (const range of ranges) {
        api.assertCanViewRange(input.unitId, sheetId, range); api.assertCanEditRange(input.unitId, sheetId, range)
      }
    }
    assertCurrent()
    const changed = api.commitWorkbook(input.unitId, input.name !== undefined ? '更新表格配置与名称' : '更新表格配置', draft => {
      assertCurrent(); Object.assign(draft, candidate)
    }, { ...target.options, assertCurrent })
    if (changed) {
      const published = api.getWorkbookModel(input.unitId), revision = api.getWorkbookRevision(input.unitId)
      for (const [sheetId, ranges] of Object.entries(affected)) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: input.unitId, sheetId,
        ranges: ranges.map(range => ({ unitId: input.unitId, sheetId, startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol })) }),
      () => api.getWorkbookModel(input.unitId) === published && api.getWorkbookRevision(input.unitId) === revision)
    }
    return changed
  }), api.registerCommand<unknown, boolean>(DELETE_SHEET_TABLE_COMMAND, raw => {
    assertSheetTableCommandContext(raw)
    if (Object.keys(raw).some(key => !['unitId', 'tableId', 'sheetId', 'subUnitId', 'expectedRevision', 'expectedHistoryGeneration', 'expectedUserId', 'host'].includes(key))
      || typeof raw.unitId !== 'string' || !('tableId' in raw) || typeof raw.tableId !== 'string') throw new TypeError('删除表格目标无效。')
    const guard = workbookCommandGuard(raw), signature = workbookCommandParamsSignature(raw)
    guard?.()
    const input = { ...raw, unitId: raw.unitId, tableId: raw.tableId }, target = sheetTableCommandTarget(api, input), candidate = cloneModel(target.model)
    candidate.tables = candidate.tables?.filter(table => table.id !== input.tableId)
    applyWorkbookTableConfigResources(candidate, target.model, input.tableId)
    refreshWorkbookCellStyles(candidate, undefined, false, api.regionalSettings.region.value)
    for (const before of target.model.sheets) assertSheetRangeChangedValuesValid(before, candidate, before.id,
      { userId: api.currentUserId, region: api.regionalSettings.region.value })
    const affected = assertSheetClipboardWorkbookChangesEditable(target.model, candidate, api.currentUserId)
    const assertCurrent = () => {
      guard?.(); target.assertCurrent()
      if (workbookCommandParamsSignature(raw) !== signature) throw new Error('删除表格参数已改变。')
      for (const [sheetId, ranges] of Object.entries(affected)) for (const range of ranges) {
        api.assertCanViewRange(input.unitId, sheetId, range); api.assertCanEditRange(input.unitId, sheetId, range)
      }
    }
    assertCurrent()
    const changed = api.commitWorkbook(input.unitId, '删除表格定义', draft => { assertCurrent(); Object.assign(draft, candidate) }, { ...target.options, assertCurrent })
    if (changed) {
      const published = api.getWorkbookModel(input.unitId), revision = api.getWorkbookRevision(input.unitId)
      for (const [sheetId, ranges] of Object.entries(affected)) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: input.unitId, sheetId,
        ranges: ranges.map(range => ({ unitId: input.unitId, sheetId, startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol })) }),
      () => api.getWorkbookModel(input.unitId) === published && api.getWorkbookRevision(input.unitId) === revision)
    }
    return changed
  })]
  return { dispose() { registrations.forEach(item => item.dispose()) } }
}
