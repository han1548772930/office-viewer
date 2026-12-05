import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { CellRange, SheetTableModel } from '../domain/model.ts'
import { cloneModel } from '../domain/serialization.ts'
import { bindWorkbookCommandGuard, workbookCommandGuard } from './workbook-command-guards.ts'
import { assertSheetTableCommandContext } from '../features/sheet-tables/sheet-table-create.ts'
import { SHEET_TABLE_FILTER_COMMANDS, configureSheetTableFilter, refreshSheetTableFilter, requireSheetTable,
  sheetTableColumnIndex, sheetTableCriteriaFromPublic, sheetTableDataRange, sheetTableDataRows, sheetTableAutoFilterRange, sheetTableSortInfo, sheetTableSortSource,
  type ConfigureSheetTableFilterInput, type SetSheetTableFilterInput, type SheetTableFilterButtonsInput,
  type SheetTableFilterTarget, type SheetTableSortInput } from '../features/sheet-tables/sheet-table-filter.ts'
import { compileSheetCellFilterCriteria, expandVisibleSortOrder, getNumericSortColumns, getSortedRowOrder, sortRange } from '../features/sheet-sort-filter/sort-filter-engine.ts'
import { sheetFilterPermissionRanges } from '../features/sheet-sort-filter/sheet-filter-column.ts'
import { translateFormulaReferences } from '../features/formula/formula-references.ts'
import { toExcelWorkbookView } from '../services/excelViewAdapter.ts'
import { normalizeSheetTableConditionInfo } from '../features/sheet-tables/sheet-table-condition.ts'

function tableFilterTarget(api: OfficeStudio, input: SheetTableFilterTarget, permissionRanges?: readonly CellRange[]) {
  assertSheetTableCommandContext(input)
  if (typeof input.unitId !== 'string' || !input.unitId.trim() || typeof input.tableId !== 'string' || !input.tableId.trim()) throw new TypeError('表格筛选目标无效。')
  const guard = workbookCommandGuard(input)
  guard?.()
  const model = api.getWorkbookModel(input.unitId)
  if (!model) throw new Error('表格目标工作簿已关闭。')
  const table = requireSheetTable(model, input.tableId, input.sheetId ?? input.subUnitId)
  const sheet = model.sheets.find(sheet => sheet.id === table.sheetId)
  if (!sheet) throw new Error('表格目标工作表已关闭。')
  const revision = api.getWorkbookRevision(input.unitId), historyGeneration = api.editor.history.captureSavepoint(input.unitId).generation
  const userId = api.currentUserId, signature = JSON.stringify(input), tableSignature = JSON.stringify(table)
  const assertCurrent = () => {
    guard?.()
    if (api.isDisposed || api.getWorkbookModel(input.unitId) !== model || api.getWorkbookRevision(input.unitId) !== revision
      || api.editor.history.captureSavepoint(input.unitId).generation !== historyGeneration || api.currentUserId !== userId
      || input.expectedRevision !== undefined && input.expectedRevision !== revision
      || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== historyGeneration
      || input.expectedUserId !== undefined && input.expectedUserId !== userId || JSON.stringify(input) !== signature
      || requireSheetTable(model, input.tableId) !== table || JSON.stringify(table) !== tableSignature) throw new Error('表格、用户、参数或内容版本已改变，请重新打开面板。')
    if (input.host === 'workbench' && (api.activeWorkbookId !== input.unitId || api.editor.state.activeKind !== 'workbook'
      || model.activeSheetId !== table.sheetId)) throw new Error('表格筛选宿主已切换。')
    api.assertCanViewWorksheet(input.unitId, table.sheetId); api.assertCanEditWorksheet(input.unitId, table.sheetId)
    for (const range of sheetFilterPermissionRanges(sheet, table.range)) api.assertCanViewRange(input.unitId, table.sheetId, range)
    for (const range of permissionRanges ?? sheetFilterPermissionRanges(sheet, table.range)) {
      api.assertCanViewRange(input.unitId, table.sheetId, range); api.assertCanEditRange(input.unitId, table.sheetId, range)
    }
  }
  assertCurrent()
  return { model, table, sheet, revision, historyGeneration, assertCurrent,
    options: { expectedRevision: revision, expectedHistoryGeneration: historyGeneration, assertCurrent, preserveStyleInheritance: true,
      prepareView: toExcelWorkbookView } }
}
export { tableFilterTarget as sheetTableCommandTarget }

/** Table filters, visibility and sorted records use one guarded content history. */
export function registerSheetTableFilterCommands(api: OfficeStudio): Disposable {
  const configure = (input: ConfigureSheetTableFilterInput): boolean => {
    const target = tableFilterTarget(api, input), plan = cloneModel(target.model)
    configureSheetTableFilter(plan, input)
    target.assertCurrent()
    return api.commitWorkbook(input.unitId, input.remove ? '移除表格筛选' : '配置表格筛选', draft => {
      requireSheetTable(draft, input.tableId).autoFilter = cloneModel(requireSheetTable(plan, input.tableId).autoFilter)
      if (input.remove) requireSheetTable(draft, input.tableId).showAutoFilter = false
    }, target.options)
  }
  const registrations: Disposable[] = [
    api.registerCommand<ConfigureSheetTableFilterInput, boolean>(SHEET_TABLE_FILTER_COMMANDS.configure, configure),
    api.registerCommand<SetSheetTableFilterInput, boolean>(SHEET_TABLE_FILTER_COMMANDS.setColumn, input => {
      const target = tableFilterTarget(api, input), column = sheetTableColumnIndex(target.table, input)
      if (Object.hasOwn(input, 'criteria') && Object.hasOwn(input, 'tableFilter')) throw new TypeError('表格筛选不能同时提供本地和公开条件。')
      const rawCriteria = Object.hasOwn(input, 'criteria') ? input.criteria : sheetTableCriteriaFromPublic(input.tableFilter)
      if (rawCriteria != null) compileSheetCellFilterCriteria(rawCriteria, { sheet: target.sheet, workbook: target.model,
        range: sheetTableAutoFilterRange(target.table), column, dataRows: sheetTableDataRows(target.table) })
      const criteria = rawCriteria == null ? rawCriteria : rawCriteria.kind === 'tableCondition'
        ? { kind: 'tableCondition' as const, filterInfo: normalizeSheetTableConditionInfo(rawCriteria.filterInfo) } : cloneModel(rawCriteria)
      if (criteria?.kind === 'values' && criteria.recordSelection && criteria.recordDate1904 === undefined) criteria.recordDate1904 = target.model.date1904 ?? false
      const columns = cloneModel(target.table.autoFilter?.columns ?? {})
      if (criteria === null || criteria === undefined) delete columns[column]
      else columns[column] = cloneModel(criteria)
      target.assertCurrent()
      return configure(bindWorkbookCommandGuard({ ...input, columns }, target.assertCurrent))
    }),
    api.registerCommand<SheetTableFilterTarget & { column?: number; columnId?: string }, boolean>(SHEET_TABLE_FILTER_COMMANDS.clear, input => {
      const target = tableFilterTarget(api, input)
      const columns = input.column !== undefined || input.columnId !== undefined ? cloneModel(target.table.autoFilter?.columns ?? {}) : {}
      if (input.column !== undefined || input.columnId !== undefined) delete columns[sheetTableColumnIndex(target.table, input)]
      target.assertCurrent()
      return configure(bindWorkbookCommandGuard({ ...input, columns }, target.assertCurrent))
    }),
    api.registerCommand<SheetTableFilterTarget, boolean>(SHEET_TABLE_FILTER_COMMANDS.reapply, input => {
      const target = tableFilterTarget(api, input), table = cloneModel(target.table)
      refreshSheetTableFilter(target.sheet, table, target.model)
      target.assertCurrent()
      return api.mutateWorkbook(input.unitId, 'sheet.operation.reapply-table-filter', '重新应用表格筛选', model => {
        target.assertCurrent()
        requireSheetTable(model, input.tableId).autoFilter = table.autoFilter
      }, input)
    }),
    api.registerCommand<SheetTableFilterTarget & { visible?: boolean }, boolean>(SHEET_TABLE_FILTER_COMMANDS.toggle, input => {
      const target = tableFilterTarget(api, input)
      if (input.visible !== undefined && typeof input.visible !== 'boolean') throw new TypeError('表格筛选按钮显隐参数无效。')
      return api.commitWorkbook(input.unitId, '切换表格筛选按钮', model => {
        requireSheetTable(model, input.tableId).showAutoFilter = input.visible ?? target.table.showAutoFilter === false
      }, target.options)
    }),
    api.registerCommand<SheetTableFilterButtonsInput, boolean>(SHEET_TABLE_FILTER_COMMANDS.buttons, input => {
      const target = tableFilterTarget(api, input)
      if (input.showAutoFilter !== undefined && typeof input.showAutoFilter !== 'boolean'
        || input.columns !== undefined && (!input.columns || typeof input.columns !== 'object' || Array.isArray(input.columns))) throw new TypeError('表格筛选按钮配置无效。')
      for (const [id, visible] of Object.entries(input.columns ?? {})) {
        if (typeof visible !== 'boolean' || !target.table.columns.some(column => column.id === id)) throw new TypeError('表格筛选按钮列 ID 或显隐无效。')
      }
      const columns = cloneModel(input.columns ?? {})
      return api.commitWorkbook(input.unitId, '设置表格筛选按钮', model => {
        const table = requireSheetTable(model, input.tableId)
        if (input.showAutoFilter !== undefined) table.showAutoFilter = input.showAutoFilter
        for (const column of table.columns) if (columns[column.id] !== undefined) column.showFilterButton = columns[column.id]
      }, target.options)
    }),
    api.registerCommand<SheetTableFilterTarget & { sortInfo?: { columnIndex: number; sortState: 'asc' | 'desc' | 'none' } }, boolean>(SHEET_TABLE_FILTER_COMMANDS.setSortState, input => {
      const target = tableFilterTarget(api, input), sort = input.sortInfo
      let info: SheetTableModel['sortInfo'] = { criteria: [] }
      if (sort !== undefined) {
        const column = sheetTableColumnIndex(target.table, { column: sort.columnIndex })
        if (sort.sortState !== 'none' && sort.sortState !== 'asc' && sort.sortState !== 'desc') throw new TypeError('表格排序状态无效。')
        if (sort.sortState !== 'none') info = sheetTableSortInfo(target.table, [{ column, direction: sort.sortState === 'asc' ? 'ascending' : 'descending' }])
      }
      return api.commitWorkbook(input.unitId, '设置表格排序状态', model => { requireSheetTable(model, input.tableId).sortInfo = info }, target.options)
    }),
    api.registerCommand<SheetTableSortInput, Promise<boolean>>(SHEET_TABLE_FILTER_COMMANDS.sort, async input => {
      const signal = input.signal, checkOwner = input.assertCurrent, onProgress = input.onProgress, locale = input.locale, timeoutMs = input.timeoutMs
      signal?.throwIfAborted(); checkOwner?.()
      const target = tableFilterTarget(api, input), dataRange = sheetTableDataRange(target.table)
      const info = sheetTableSortInfo(target.table, input.criteria, locale), criteria = cloneModel([...input.criteria])
      const assertCurrent = () => {
        signal?.throwIfAborted(); checkOwner?.()
        if (input.signal !== signal || input.assertCurrent !== checkOwner || input.onProgress !== onProgress) throw new Error('表格排序任务或宿主已被替换。')
        target.assertCurrent()
      }
      assertCurrent()
      let order: number[] | undefined
      if (dataRange) {
        const source = sheetTableSortSource(target.model, target.sheet)
        const numeric = getNumericSortColumns(source, dataRange, criteria, { hasHeader: false, locale }, target.model)
        if (numeric && numeric.rowCount > 0) {
          const result = await api.numericIndexService.sortRows(numeric, { documentId: input.unitId, modelRevision: target.revision,
            signal, timeoutMs, onProgress })
          assertCurrent()
          if (result) order = expandVisibleSortOrder(dataRange.endRow - dataRange.startRow + 1, numeric.destinationOffsets, Array.from(result.indices))
        }
        order ??= getSortedRowOrder(source, dataRange, criteria, { hasHeader: false, locale }, target.model)
      }
      assertCurrent()
      return api.commitWorkbook(input.unitId, '排序表格', model => {
        const table = requireSheetTable(model, input.tableId), sheet = model.sheets.find(sheet => sheet.id === table.sheetId)!
        if (dataRange) sortRange(sheet, dataRange, criteria, order, { hasHeader: false, locale }, translateFormulaReferences, model, 'table')
        table.sortInfo = cloneModel(info)
        for (const item of model.tables ?? []) if (item.sheetId === sheet.id) refreshSheetTableFilter(sheet, item, model)
      }, { ...target.options, assertCurrent })
    }, { asynchronous: true }),
  ]
  return { dispose() { registrations.forEach(registration => registration.dispose()) } }
}
