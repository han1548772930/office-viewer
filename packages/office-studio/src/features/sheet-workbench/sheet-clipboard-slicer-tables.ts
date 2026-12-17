import { SheetCopyTypes } from '../../domain/sheet-clipboard-modes.ts'
import type { SheetTableModel, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { indexFormulaDefinedNames } from '../formula/formula-defined-names.ts'
import { formulaCellUsesCalendar } from '../formula/formula-import-context.ts'
import { chartSourceDateDelta, remapChartSourceDateFilter } from '../charts/chart-source-import-dates.ts'
import { assertCopiedTableThemeBinding, captureTableThemeDependencies, importTableThemeDependencies, remapCopiedTableTheme } from '../sheet-tables/sheet-table-copy-themes.ts'
import { associatedClipboardTableIds, clipboardDependencyKey, type ClipboardDependencyBindings } from './sheet-clipboard-cross-dependencies.ts'
import { assertSheetClipboardResourceBindings, assertSheetClipboardWorkbookResources } from './sheet-clipboard-resource-validation.ts'
import type { SheetClipboardSnapshot, SheetClipboardWorkbookResources } from './sheet-clipboard-types.ts'

export type SheetClipboardSlicerTables = Pick<SheetClipboardWorkbookResources, 'rangeThemes'> & { tables: SheetTableModel[] }
export type ClipboardSlicerTableMapping = Map<string, { id: string; columns: Map<string, string> }>

export function captureSheetClipboardSlicerTables(workbook: WorkbookModel, snapshot: SheetClipboardSnapshot): SheetClipboardSlicerTables | undefined {
  const ids = associatedClipboardTableIds(snapshot)
  if (!ids.size) return undefined
  const tables = (workbook.tables ?? []).filter(table => ids.has(table.id)).map(detachedTable)
  if (tables.length !== ids.size) throw new Error('复制的切片器缺少其表格来源。')
  return { tables, rangeThemes: captureTableThemeDependencies(workbook, tables) }
}

export function assertSheetClipboardSlicerTables(snapshot: SheetClipboardSnapshot): void {
  const detached = snapshot.slicerTables, selected = snapshot.workbookResources
  if (detached === undefined) return
  if (!detached || !selected || !snapshot.objectData?.length || !snapshot.source || snapshot.copyType !== SheetCopyTypes.Copy || snapshot.formulaOnly || snapshot.externalFormat
    || Object.keys(detached).some(key => key !== 'tables' && key !== 'rangeThemes') || !Array.isArray(detached.tables)) {
    throw new TypeError('剪贴板切片器的表格来源无效。')
  }
  assertSheetClipboardWorkbookResources(detached)
  const ids = associatedClipboardTableIds(snapshot)
  if (detached.tables.length !== ids.size || detached.tables.some(table => !ids.has(table.id) || table.officeSource || table.totalsRowSource
    || table.columns.some(column => column.formula || column.totalsRowFormula))) throw new TypeError('剪贴板切片器的表格绑定无效。')
  assertSheetClipboardResourceBindings(selected, { ...selected, tables: [...selected.tables ?? [], ...detached.tables] }, false)
}

/** ONLYOFFICE core Slicer/SlicerCacheExt.cpp uses a table/column pair. The hidden
 * backing range lives in the workbook as a normal, filterable table. */
export function prepareClipboardSlicerTables(source: Pick<WorkbookModel, 'rangeThemes' | 'date1904'>, candidate: WorkbookModel,
  tables: readonly SheetTableModel[], bindings: ClipboardDependencyBindings, retain = false): ClipboardSlicerTableMapping {
  const result: ClipboardSlicerTableMapping = new Map()
  if (!tables.length) return result
  const names = new Set((candidate.tables ?? []).map(table => table.name.toLowerCase()))
  for (const name of indexFormulaDefinedNames(candidate).values()) names.add(name.name.toLowerCase())
  for (const table of tables) assertCopiedTableThemeBinding(table, source, candidate)
  const themes = importTableThemeDependencies(candidate, captureTableThemeDependencies(source, tables), retain)
  for (const table of tables) {
    const binding = bindings.get(clipboardDependencyKey(table.sheetId, table.range))
    if (!binding) throw new Error('粘贴的切片器缺少关联表格数据。')
    const next = detachedTable(table)
    let name = table.name, suffix = 1
    while (!retain && names.has(name.toLowerCase())) {
      const tail = `_copy${suffix++}`
      name = `${table.name.slice(0, 255 - tail.length)}${tail}`
    }
    names.add(name.toLowerCase())
    next.name = name; next.sheetId = binding.sheetId; next.range = { ...binding.range }
    if (!retain) next.id = `clipboard-table-${crypto.randomUUID()}`
    const columns = new Map(table.columns.map(column => [column.id, retain ? column.id : `clipboard-column-${crypto.randomUUID()}`]))
    for (const column of next.columns) column.id = columns.get(column.id)!
    if (next.sortInfo) next.sortInfo.criteria = next.sortInfo.criteria.map(criterion => ({ ...criterion, columnId: columns.get(criterion.columnId)! }))
    remapCopiedTableTheme(next, themes)
    remapClipboardTableFilterDates(next, candidate, source.date1904)
    ;(candidate.tables ??= []).push(next)
    result.set(table.id, { id: next.id, columns })
  }
  return result
}

export function remapClipboardTableFilterDates(table: SheetTableModel, workbook: WorkbookModel, sourceDate1904 = workbook.date1904): void {
  const delta = chartSourceDateDelta(sourceDate1904, workbook.date1904)
  if (!delta || !table.autoFilter) return
  const sheet = workbook.sheets.find(item => item.id === table.sheetId)
  if (!sheet) return
  const lastRow = table.range.endRow - Number(table.showTotalsRow)
  for (const [key, criteria] of Object.entries(table.autoFilter.columns)) {
    const column = Number(key)
    let dateColumn = table.columns[column - table.range.startCol]?.publicSource?.dataType === 'date'
    for (let row = table.range.startRow + Number(table.showHeaderRow); !dateColumn && row <= lastRow; row++) {
      const cell = sheet.cells[`${row}:${column}`]
      dateColumn = !!cell && formulaCellUsesCalendar(cell)
    }
    table.autoFilter.columns[column] = remapChartSourceDateFilter(criteria, delta, workbook.date1904, dateColumn)
  }
}

function detachedTable(table: SheetTableModel): SheetTableModel {
  const next = cloneModel(table)
  delete next.officeSource; delete next.officeTableId; delete next.officeSheetId
  delete next.totalsRowSource
  for (const column of next.columns) {
    delete column.formula; delete column.formulaIsArray
    delete column.totalsRowFormula; delete column.totalsRowFormulaIsArray; delete column.totalsRowFunction
  }
  return next
}
