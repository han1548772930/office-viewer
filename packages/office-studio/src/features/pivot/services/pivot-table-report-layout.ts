import type { PivotAxisOutputEntry, PivotFieldModel, PivotTableModel } from '../../../domain/model.ts'
import { getPivotValuesLayout } from './pivot-values-position.ts'
import { pivotTablePageLayout } from './pivot-table-layout-options.ts'

/** Fixed 1.6.3 BaseLayout: column field names precede the member hierarchy. */
export function pivotTableReportLayout(pivot: PivotTableModel) {
  const ordered = (area: PivotFieldModel['area']) => pivot.fields.filter(field => field.area === area)
    .sort((first, second) => first.position - second.position)
  const rows = ordered('row'), columns = ordered('column'), values = ordered('value'), page = pivotTablePageLayout(pivot.fields, pivot.options)
  const valueLayout = getPivotValuesLayout(pivot), multipleValues = values.length > 1
  const valueRows = multipleValues && valueLayout.area === 'row', valueColumns = multipleValues && !valueRows, valueIndex = valueLayout.index
  const compact = pivot.options.layout === 'compact' && rows.length > 0, pageOffset = page.rows ? page.rows + 1 : 0
  const columnTitleRows = Number(columns.length > 0)
  const tableHeaderRows = Math.max(1, columns.length + Number(valueColumns) + columnTitleRows)
  const rowHeaderCount = (compact ? 1 : rows.length) + Number(valueRows)
    + Number(!rows.length && columns.length > 0 && values.length === 1)
  const compactLabelColumn = Number(valueRows && valueIndex === 0)
  return { rows, columns, values, page, pageOffset, valueRows, valueColumns, valueIndex, compact, compactLabelColumn,
    rowHeaderCount, tableHeaderRows, headerRows: pageOffset + tableHeaderRows,
    valueColumn: compact ? 1 - compactLabelColumn : valueIndex,
    rowLabelColumn: (index: number) => index + Number(valueRows && index >= valueIndex),
    columnTitleColumn: (index: number) => rowHeaderCount + index + Number(valueColumns && index >= valueIndex),
    columnMemberRow: (level: number) => pageOffset + columnTitleRows + level + Number(valueColumns && level >= valueIndex),
    columnValueRow: pageOffset + columnTitleRows + valueIndex }
}

export interface PivotTableFilterCell {
  row: number
  col: number
  field: PivotFieldModel
}

/** Retained coordinates alone cannot distinguish an older report heading from a member cell. */
export function pivotTableFilterCellAvailable(cell: PivotTableFilterCell, metadata: Record<string, unknown> | null | undefined,
  pivotTableId: string): boolean {
  return metadata?.pivotTableId === pivotTableId && (metadata.pivotFilter === true && metadata.pivotFieldId === cell.field.id
    || cell.field.area === 'filter' && metadata.pivotPageFieldId === cell.field.id)
}

/** Filter cells are projection metadata; they do not run aggregation or mutate a report. */
export function pivotTableFilterCells(pivot: PivotTableModel): PivotTableFilterCell[] {
  const range = pivot.outputRange
  if (!range) return []
  const layout = pivotTableReportLayout(pivot), cells: PivotTableFilterCell[] = []
  const add = (row: number, col: number, field: PivotFieldModel) => {
    row += range.startRow; col += range.startCol
    if (row <= range.endRow && col <= range.endCol) cells.push({ row, col, field })
  }
  for (const item of layout.page.fields) add(item.row, item.column + 1, item.field)
  // A native/legacy report needs a refresh before new heading coordinates can be trusted.
  if (pivot.axisOutput?.headerRows !== layout.headerRows) return cells
  if (layout.compact) {
    if (layout.rows[0]) add(layout.headerRows - 1, layout.compactLabelColumn, layout.rows[0])
    if (layout.columns[0]) add(layout.pageOffset, layout.rowHeaderCount, layout.columns[0])
  } else {
    layout.rows.forEach((field, index) => add(layout.headerRows - 1, layout.rowLabelColumn(index), field))
    layout.columns.forEach((field, index) => add(layout.pageOffset, layout.columnTitleColumn(index), field))
  }
  return cells
}

export function pivotTableFilterAtCell(pivot: PivotTableModel, row: number, col: number,
  tableFieldId?: string): PivotTableFilterCell | undefined {
  return pivotTableFilterCells(pivot).find(cell => cell.row === row && cell.col === col
    && (tableFieldId === undefined || cell.field.id === tableFieldId))
}

/** Both the Canvas and the content command use the same field/member coordinate mapping. */
export function pivotTableCellCollapseTarget(pivot: PivotTableModel, row: number, col: number, axes: {
  rowAxis: readonly PivotAxisOutputEntry[]; columnAxis: readonly PivotAxisOutputEntry[]
} = pivot.axisOutput ?? { rowAxis: [], columnAxis: [] }) {
  const range = pivot.outputRange
  if (!range || row < range.startRow || row > range.endRow || col < range.startCol || col > range.endCol) return
  const rowOffset = row - range.startRow, colOffset = col - range.startCol, layout = pivotTableReportLayout(pivot)
  const rowItem = axes.rowAxis.find(item => item.index === rowOffset), columnItem = axes.columnAxis.find(item => item.index === colOffset)
  const area = rowItem && !columnItem ? 'row' : columnItem && !rowItem ? 'column' : undefined
  const item = area === 'row' ? rowItem : columnItem
  const field = area === 'row' ? layout.compact
    ? colOffset === layout.compactLabelColumn ? layout.rows.find(candidate => candidate.id === item?.fieldId) : undefined
    : layout.rows.find((_field, index) => layout.rowLabelColumn(index) === colOffset)
    : area === 'column' ? layout.columns.find((_field, level) => layout.columnMemberRow(level) === rowOffset) : undefined
  if (!area || !item || !field || !Object.hasOwn(item.fieldFilters, field.id)) return
  return { area, item, field, level: (area === 'row' ? layout.rows : layout.columns).indexOf(field) }
}
