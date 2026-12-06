import type { DocumentChartData, DocumentChartDataCell, DocumentDrawingChartDTO } from '../../../domain/document-charts'
import { createBlankWorkbook, createCell, type CellScalar, type SpreadsheetCell, type WorkbookModel } from '../../../domain/model'
import { normalizeSheetCellValueType } from '../../../domain/sheet-cell-value'
import { originalSheetAxisPositions } from '../../sheet-workbench/sheet-axis-identities'
import { formatSheetValue } from '../../sheet-workbench/sheet-number-format'
import { DOCUMENT_CHART_MAX_CELLS, DOCUMENT_CHART_MAX_FIELDS, DOCUMENT_CHART_MAX_ROWS, normalizeDocumentChartData } from './document-chart-model'
import { remapDocumentChartGridBindings } from './document-chart-grid-bindings'

interface SourceDisplay {
  value: CellScalar
  formula: string | null
  pattern: string
  date1904: boolean
  text: string
}

export function assertDocumentChartGridSize(rowCount: number, columnCount: number): void {
  if (!Number.isSafeInteger(rowCount) || rowCount < 1 || rowCount > DOCUMENT_CHART_MAX_ROWS + 1
    || !Number.isSafeInteger(columnCount) || columnCount < 1 || columnCount > DOCUMENT_CHART_MAX_FIELDS
    || (rowCount - 1) * columnCount > DOCUMENT_CHART_MAX_CELLS) throw new RangeError('图表数据区域超出允许的行列数。')
}

export function assertDocumentChartGridSheet(workbook: WorkbookModel, sheetId: string) {
  const sheet = workbook.sheets[0]
  if (workbook.sheets.length !== 1 || sheet?.id !== sheetId || sheet.visible === false) {
    throw new RangeError('图表数据工作簿必须保留一张可见的数据表。')
  }
  assertDocumentChartGridSize(sheet.rowCount ?? 0, sheet.columnCount ?? 0)
  return sheet
}

// ONLYOFFICE web-apps f79972a400c3a696490094961772d1f86fac1b82,
// apps/common/main/lib/controller/ExternalDiagramEditor.js (setChartData/getChartData).
export function createDocumentChartGridWorkbook(data: DocumentChartData, id: string): WorkbookModel {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]!
  workbook.id = id
  workbook.name = sheet.name = '图表数据'
  workbook.date1904 = data.date1904 ?? false
  sheet.rowCount = data.records.length + 1
  sheet.columnCount = data.fields.length
  assertDocumentChartGridSize(sheet.rowCount, sheet.columnCount)
  const setCell = (row: number, col: number, value: CellScalar, text?: string | null) => {
    const key = row + ':' + col, source = data.cells?.[key]
    if (value === null && text == null && !source) return
    const cell = createCell(row, col, value)
    const pattern = source?.numberFormat ?? cell.style.numberFormat
    if (source?.numberFormat) {
      cell.style.numberFormat = source.numberFormat
      cell.authoredStyle = { numberFormat: source.numberFormat }
    }
    if (source?.formula) {
      cell.formula = source.formula
      cell.dataType = 'formula'
      cell.cachedDataType = source.cachedDataType
      if (source.cachedDataType === 'error' && typeof value === 'string') cell.metadata = { formulaError: value }
    }
    if (text != null) {
      cell.display = text
      const display: SourceDisplay = { value, formula: cell.formula, pattern, date1904: workbook.date1904, text }
      cell.metadata = { ...cell.metadata, documentChartSourceDisplay: display }
    } else if (pattern !== 'General') {
      cell.display = formatSheetValue(value, pattern, workbook.date1904) ?? cell.display
    }
    sheet.cells[key] = cell
  }
  for (const [col, field] of data.fields.entries()) setCell(0, col, field)
  for (const [row, record] of data.records.entries()) {
    for (const [col, value] of record.entries()) setCell(row + 1, col, value, data.formattedRecords?.[row]?.[col])
  }
  return workbook
}

function authoredCell(cell: SpreadsheetCell): DocumentChartDataCell | undefined {
  const pattern = cell.style.numberFormat, cachedType = normalizeSheetCellValueType(cell.cachedDataType)
  const formula = cell.formula, cachedDataType = cachedType === 'text' ? 'string' : cachedType
  const numberFormat = pattern && !/^General$/i.test(pattern) ? pattern : undefined
  if (!numberFormat && !formula) return undefined
  return { ...(numberFormat ? { numberFormat } : {}), ...(formula ? { formula } : {}),
    ...(formula && cachedDataType && cachedDataType !== 'blank' && cachedDataType !== 'formula' ? { cachedDataType } : {}) }
}

function formattedCell(cell: SpreadsheetCell, date1904: boolean, region: string): string | null {
  const pattern = cell.style.numberFormat
  const original = cell.metadata?.documentChartSourceDisplay as SourceDisplay | undefined
  if (original && Object.is(original.value, cell.value) && original.formula === cell.formula
    && original.pattern === pattern && original.date1904 === date1904) return original.text
  if (cell.formula && normalizeSheetCellValueType(cell.cachedDataType) === 'error') return cell.display
  if (cell.value === null || !pattern || /^General$/i.test(pattern)) return null
  return formatSheetValue(cell.value, pattern, date1904, region) ?? cell.display
}

export function readDocumentChartGridWorkbook(chart: DocumentDrawingChartDTO, workbook: WorkbookModel, sheetId: string,
  region: string): DocumentDrawingChartDTO {
  const sheet = assertDocumentChartGridSheet(workbook, sheetId)
  const rowCount = sheet.rowCount!, columnCount = sheet.columnCount!
  const fields = Array<string>(columnCount).fill('')
  const records = Array.from({ length: rowCount - 1 }, () => Array<CellScalar>(columnCount).fill(null))
  const cells: Record<string, DocumentChartDataCell> = {}
  const displays: Array<Array<string | null> | undefined> = []
  let hasDisplay = chart.data.formattedRecords !== undefined
  for (const key in sheet.cells) {
    const cell = sheet.cells[key]!
    if (cell.row >= rowCount || cell.col >= columnCount) continue
    const authored = authoredCell(cell)
    if (authored) cells[key] = authored
    if (cell.row === 0) {
      fields[cell.col] = cell.value === null ? '' : String(cell.value)
      continue
    }
    records[cell.row - 1]![cell.col] = cell.value
    const text = formattedCell(cell, workbook.date1904, region)
    if (text === null) continue
    const row = displays[cell.row - 1] ??= Array<string | null>(columnCount).fill(null)
    row[cell.col] = text
    hasDisplay = true
  }
  const data = normalizeDocumentChartData({ fields, records, ...(hasDisplay ? {
    formattedRecords: records.map((_, index) => displays[index] ?? Array<string | null>(columnCount).fill(null)),
  } : {}), ...(Object.keys(cells).length ? { cells } : {}),
  ...(chart.data.date1904 !== undefined || workbook.date1904 ? { date1904: workbook.date1904 } : {}) })
  const columns = originalSheetAxisPositions(sheet, 'column', columnCount), rows = originalSheetAxisPositions(sheet, 'row', rowCount)
  return { ...chart, ...remapDocumentChartGridBindings(chart, columns, rows), data }
}
