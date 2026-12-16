import type { CellScalar, PivotAxisOutputEntry, PivotTableModel, WorkbookModel } from '../../domain/model'
import { calculatePivotReport, pivotOutputValues } from '../pivot/services/pivot-engine'
import { pivotTableReportLayout } from '../pivot/services/pivot-table-report-layout.ts'
import { getPivotValuesLayout } from '../pivot/services/pivot-values-position.ts'
import { formatSheetValue } from '../sheet-workbench/sheet-number-format'
import type { ChartRecords } from './chart-data'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { pivotChartAxisMetadata } from './chart-pivot-axis.ts'

export interface PivotChartSourceData extends ChartRecords {
  categoryFields: number[]
  valueFields: number[]
  syntheticValues?: boolean
  worksheetCells?: Array<Array<PivotChartWorksheetCell | undefined>>
}

interface PivotChartWorksheetCell { row: number; col: number }

/** Pivot output has multiple header rows and can put value fields on rows.
 * Normalize it once into the same field/record contract as other chart data. */
export function readPivotChartSource(workbook: WorkbookModel, pivotTableId: string, retainFormatting = false,
  retainWorksheetCells = false): PivotChartSourceData {
  const pivot = workbook.pivotTables?.find(item => item.id === pivotTableId)
  if (!pivot) throw new Error(`Pivot table not found: ${pivotTableId}`)
  if (!pivot.outputRange) return readOwnedPivotChartSource(workbook, pivot, retainFormatting)
  const sheet = workbook.sheets.find(item => item.id === pivot.anchor.subUnitId)
  const format = retainFormatting ? (row: number, column: number, value: CellScalar): string | null => {
    if (value === null) return null
    const cell = sheet?.cells[`${pivot.outputRange!.startRow + row}:${pivot.outputRange!.startCol + column}`]
    return cell?.style.numberFormat ? formatSheetValue(value, cell.style.numberFormat, workbook.date1904) ?? String(value) : String(value)
  } : undefined
  const matrix = pivotOutputValues(workbook, pivot)
  let axes = validPivotAxes(pivot, matrix, pivot.axisOutput) ? pivot.axisOutput : undefined
  if (!axes) {
    // Legacy output has no retained metadata. Use the authoritative calculation
    // only when it describes the exact stored matrix, preserving unrefreshed imports.
    const result = calculatePivotReport(workbook, pivot)
    if (equivalentModelData(result.values, matrix)) axes = result
  }
  return normalizePivotChartReport(pivot, matrix, format, axes, retainWorksheetCells)
}

export function readOwnedPivotChartSource(workbook: WorkbookModel, pivot: PivotTableModel, retainFormatting = false): PivotChartSourceData {
  const result = calculatePivotReport(workbook, pivot)
  const format = retainFormatting ? (row: number, column: number, value: CellScalar): string | null => {
    if (value === null) return null
    const pattern = result.numberFormats[`${row}:${column}`]
    return pattern ? formatSheetValue(value, pattern, workbook.date1904) ?? String(value) : String(value)
  } : undefined
  return normalizePivotChartReport(pivot, result.values, format, result)
}

function projectionLayout(pivot: PivotTableModel, axes: PivotTableModel['axisOutput']) {
  if (axes?.headerRows !== undefined) return pivotTableReportLayout(pivot)
  // Unrefreshed legacy output used a measure heading even for a single value
  // and did not reserve rows for page fields or column titles.
  const valuesLayout = getPivotValuesLayout(pivot), valueRows = valuesLayout.area === 'row'
  const rows = pivot.fields.filter(field => field.area === 'row').length
  const columns = pivot.fields.filter(field => field.area === 'column').length
  return { valueRows, valueIndex: valuesLayout.index, headerRows: Math.max(1, columns + Number(!valueRows)),
    rowHeaderCount: (pivot.options.layout === 'compact' && rows ? 1 : rows) + Number(valueRows) }
}

function normalizePivotChartReport(pivot: PivotTableModel, matrix: CellScalar[][],
  format?: (row: number, column: number, value: CellScalar) => string | null,
  axes?: PivotTableModel['axisOutput'], retainWorksheetCells = false): PivotChartSourceData {
  const rowFields = pivot.fields.filter(field => field.area === 'row').sort((a, b) => a.position - b.position)
  const columnFields = pivot.fields.filter(field => field.area === 'column').sort((a, b) => a.position - b.position)
  const valueFields = pivot.fields.filter(field => field.area === 'value').sort((a, b) => a.position - b.position)
  const emptyReport = (): PivotChartSourceData => {
    const fields = [...rowFields.map(field => field.displayName ?? field.name), ...valueFields.map(field => field.displayName ?? field.name)]
    return { fields, records: [], categoryFields: rowFields.map((_field, index) => index),
      valueFields: valueFields.map((_field, index) => rowFields.length + index), visibleFields: fields.map((_field, index) => index) }
  }
  // An independently owned report can be created before fields are placed.
  // Retain its empty field contract so authoring can continue in the field list.
  if (!rowFields.length || !valueFields.length) return emptyReport()
  if (matrix.length < 2 || (matrix[0]?.length ?? 0) < 2) return emptyReport()
  const { valueRows, valueIndex, headerRows, rowHeaderCount } = projectionLayout(pivot, axes)
  const compactLabels = pivot.options.layout === 'compact' && rowFields.length > 0
  const valueLabelColumn = compactLabels ? Number(valueIndex > 0) : valueIndex
  // A wide page-filter strip may extend past the data columns of the report.
  const dataWidth = axes ? rowHeaderCount + axes.columnAxis.length : matrix[0]!.length
  const rowsByIndex = new Map<number, PivotAxisOutputEntry>(axes?.rowAxis.map(entry => [entry.index, entry]))
  const columnsByIndex = new Map<number, PivotAxisOutputEntry>(axes?.columnAxis.map(entry => [entry.index, entry]))
  const sourceRows = matrix.slice(headerRows).map((row, index) => ({ values: row, index: headerRows + index, axis: rowsByIndex.get(headerRows + index) }))
    .filter(row => row.axis ? plottedAxisEntry(row.axis) : row.values.some(value => value != null && value !== '') && !isTotalRow(row.values, rowHeaderCount))
  const rows = sourceRows.map(row => row.values)
  if (!rows.length) return emptyReport()
  const range = pivot.outputRange
  const cell = (row: number, col: number) => retainWorksheetCells && range
    ? { row: range.startRow + row, col: range.startCol + col } : undefined
  const previousLabels = Array.from({ length: rowFields.length }, () => '')
  const categoryRows = sourceRows.map(sourceRow => rowsByIndex.has(sourceRow.index)
    ? rowFields.map((_field, index) => scalarLabel(sourceRow.axis!.labels[index]))
    : rowFields.map((_field, index) => {
    const column = compactLabels ? Number(valueRows && valueIndex === 0)
      : index + Number(valueRows && index >= valueIndex)
    const value = compactLabels && index > 0 ? undefined : sourceRow.values[column]
    if (value != null && value !== '') previousLabels[index] = scalarLabel(value)
    return previousLabels[index]!
  }))
  if (!valueRows) {
    const valueColumns = matrix[0]!.slice(0, dataWidth).map((_value, index) => index)
      .filter(index => index >= rowHeaderCount && (columnsByIndex.has(index)
        ? plottedAxisEntry(columnsByIndex.get(index)!) : !isTotalColumn(matrix, index, headerRows)))
    const dataFields = matrix[0]!.slice(rowHeaderCount, dataWidth).map((_value, index) => {
      const field = rowHeaderCount + index
      const axis = columnsByIndex.get(field), value = valueFields.find(value => value.id === axis?.valueFieldId)
      const labels = axis && plottedAxisEntry(axis) ? [...axis.labels, ...(value ? [value.displayName ?? value.name] : [])]
        : matrix.slice(0, headerRows).map(row => row[field])
      return labels.filter(label => label != null && label !== '').map(scalarLabel).join(' · ') || `字段 ${field + 1}`
    })
    return {
      fields: [...rowFields.map(field => field.displayName ?? field.name), ...dataFields],
      records: rows.map((row, index) => [...categoryRows[index]!, ...row.slice(rowHeaderCount, dataWidth)]),
      ...(format ? { formattedRecords: rows.map((row, index) => [...categoryRows[index]!, ...row.slice(rowHeaderCount, dataWidth)
        .map((value, field) => format(sourceRows[index]!.index, rowHeaderCount + field, value))]) } : {}),
      ...(retainWorksheetCells ? { worksheetCells: sourceRows.map((row, index) => [
        ...rowFields.map((_field, field) => {
          const col = compactLabels ? 0 : field
          const value = row.values[col]
          return value !== null && value !== undefined && scalarLabel(value) === categoryRows[index]?.[field] ? cell(row.index, col) : undefined
        }),
        ...row.values.slice(rowHeaderCount, dataWidth).map((_value, offset) => cell(row.index, rowHeaderCount + offset)),
      ]) } : {}),
      categoryFields: rowFields.map((_field, index) => index), valueFields: valueColumns.map(index => rowFields.length + index - rowHeaderCount),
      ...(axes ? { pivotAxis: pivotChartAxisMetadata(rowFields, columnFields, sourceRows.map(row => row.axis!), valueColumns.map(index => columnsByIndex.get(index)!)) } : {}),
    }
  }

  // Preserve the existing synthetic value-field indices (1..N). Independent
  // hierarchy fields follow them, so legacy snapshots keep their bindings.
  const categories = categoryRows.map(labels => labels.filter(Boolean).join(' / '))
  const categoryKeys = sourceRows.map((row, index) => JSON.stringify(row.axis?.labels ?? categoryRows[index]))
  const categoryNames = new Map<string, string>()
  const categoryLabels = new Map<string, string[]>()
  const categoryAxes = new Map<string, PivotAxisOutputEntry>()
  const seriesByKey = new Map<string, {
    name: string; values: Map<string, CellScalar>; formatted?: Map<string, string | null>; worksheetCells?: Map<string, PivotChartWorksheetCell>
  }>()
  for (const [rowIndex, row] of rows.entries()) {
    const category = categoryKeys[rowIndex]!
    categoryNames.set(category, categories[rowIndex]!)
    categoryLabels.set(category, categoryRows[rowIndex]!)
    if (sourceRows[rowIndex]!.axis && !categoryAxes.has(category)) categoryAxes.set(category, sourceRows[rowIndex]!.axis!)
    const valueName = scalarLabel(row[valueLabelColumn])
    for (let column = rowHeaderCount; column < dataWidth; column++) {
      const columnAxis = columnsByIndex.get(column)
      if (columnAxis ? !plottedAxisEntry(columnAxis) : isTotalColumn(matrix, column, headerRows)
        || columnFields.length > 0 && pivot.options.showColGrandTotal && column === matrix[0]!.length - 1) continue
      const raw = row[column] ?? null
      const value = numericValue(raw) ?? raw
      const columnName = (columnAxis ? columnAxis.labels : matrix.slice(0, headerRows).map(header => header[column]))
        .filter(label => label != null && label !== '').map(scalarLabel).join(' · ')
      const name = [columnName, valueName].filter(Boolean).join(' · ')
      const seriesKey = JSON.stringify([columnAxis?.labels ?? columnName, sourceRows[rowIndex]!.axis?.valueFieldId ?? valueName])
      const series = seriesByKey.get(seriesKey) ?? { name, values: new Map<string, CellScalar>(),
        ...(format ? { formatted: new Map<string, string | null>() } : {}),
        ...(retainWorksheetCells ? { worksheetCells: new Map<string, PivotChartWorksheetCell>() } : {}) }
      series.values.set(category, value); seriesByKey.set(seriesKey, series)
      if (format) series.formatted!.set(category, format(sourceRows[rowIndex]!.index, column, raw))
      const coordinate = cell(sourceRows[rowIndex]!.index, column)
      if (coordinate) series.worksheetCells?.set(category, coordinate)
    }
  }
  const allSeries = [...seriesByKey.values()]
  const uniqueCategories = [...new Set(categoryKeys)]
  return {
    fields: ['分类', ...allSeries.map(series => series.name), ...rowFields.map(field => field.name)],
    records: uniqueCategories.map(category => [categoryNames.get(category)!, ...allSeries.map(series => series.values.get(category) ?? null), ...categoryLabels.get(category)!]),
    ...(format ? { formattedRecords: uniqueCategories.map(category => [categoryNames.get(category)!,
      ...allSeries.map(series => series.formatted!.get(category) ?? null), ...categoryLabels.get(category)!]) } : {}),
    ...(retainWorksheetCells ? { worksheetCells: uniqueCategories.map(category => [undefined,
      ...allSeries.map(series => series.worksheetCells?.get(category)), ...rowFields.map(() => undefined)]) } : {}),
    categoryFields: [0], valueFields: allSeries.map((_series, index) => index + 1), syntheticValues: true,
    ...(axes ? { pivotAxis: pivotChartAxisMetadata(rowFields, columnFields, uniqueCategories.map(key => categoryAxes.get(key)!),
      axes.columnAxis.filter(plottedAxisEntry), rowFields.map((_field, index) => allSeries.length + 1 + index)) } : {}),
  }
}

function plottedAxisEntry(entry: PivotAxisOutputEntry): boolean { return entry.kind === 'detail' || entry.kind === 'collapsed' }

function validPivotAxes(pivot: PivotTableModel, matrix: CellScalar[][], axes: PivotTableModel['axisOutput']): boolean {
  if (!axes || !Array.isArray(axes.rowAxis) || !Array.isArray(axes.columnAxis)) return false
  const layout = projectionLayout(pivot, axes)
  const { headerRows, rowHeaderCount: headerColumns } = layout
  const dataWidth = headerColumns + axes.columnAxis.length
  const width = 'page' in layout
    ? Math.max(layout.page.columns, dataWidth, headerColumns + layout.columns.length + Number(layout.valueColumns))
    : dataWidth
  if (axes.headerRows !== undefined && axes.headerRows !== headerRows) return false
  const validEntry = (entry: PivotAxisOutputEntry, maximum: number, minimum: number): boolean => !!entry
    && Number.isSafeInteger(entry.index) && entry.index >= minimum && entry.index < maximum
    && ['detail', 'header', 'collapsed', 'subtotal', 'grand-total'].includes(entry.kind) && Array.isArray(entry.labels) && entry.labels.every(isScalar)
    && Number.isSafeInteger(entry.level) && entry.level >= -1
    && !!entry.fieldFilters && typeof entry.fieldFilters === 'object' && !Array.isArray(entry.fieldFilters)
    && Object.values(entry.fieldFilters).every(isScalar)
    && !!entry.fieldMembers && typeof entry.fieldMembers === 'object' && !Array.isArray(entry.fieldMembers)
    && Object.values(entry.fieldMembers).every(members => Array.isArray(members) && members.every(isScalar))
  return axes.rowAxis.length === Math.max(0, matrix.length - headerRows)
    && width === (matrix[0]?.length ?? 0)
    && axes.rowAxis.every(entry => validEntry(entry, matrix.length, headerRows))
    && axes.columnAxis.every(entry => validEntry(entry, dataWidth, headerColumns))
    && new Set(axes.rowAxis.map(entry => entry.index)).size === axes.rowAxis.length
    && new Set(axes.columnAxis.map(entry => entry.index)).size === axes.columnAxis.length
}

function isScalar(value: unknown): value is CellScalar {
  return value === null || typeof value === 'string' || typeof value === 'boolean' || typeof value === 'number' && Number.isFinite(value)
}

function isTotalColumn(matrix: CellScalar[][], column: number, headerRows: number): boolean {
  return matrix.slice(0, headerRows).some(row => typeof row[column] === 'string' && /^grand\s+total(?:\s+.+)?$/i.test(row[column]!.trim()))
}
function isTotalRow(row: CellScalar[], rowFieldCount: number): boolean {
  return row.slice(0, rowFieldCount).some(value => typeof value === 'string' && /^grand\s+total$/i.test(value.trim()))
}
function numericValue(value: CellScalar | undefined): number | null {
  return typeof value === 'number' && Number.isFinite(value) ? value
    : typeof value === 'string' && value.trim() !== '' && Number.isFinite(Number(value)) ? Number(value) : null
}
function scalarLabel(value: CellScalar | undefined): string { return value == null ? '' : String(value) }
