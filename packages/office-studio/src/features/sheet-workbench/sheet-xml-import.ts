import { readChartSheet } from '../charts/chart-sheet-model.ts'
import { createCell, type CellRange, type SpreadsheetCell, type SpreadsheetSheet } from '../../domain/model.ts'
import { clearSpreadsheetCellContent } from './sheet-clear-command.ts'
import { assertSheetCommandRanges, assertSheetRangesEditable, sheetRangeContainsCell, sheetRangesIntersect } from './sheet-range-command.ts'
import { assertFormulaSpillContentEdit, sheetFormulaSpillRanges } from './sheet-formula-spill-protection.ts'
import type { SheetTextImportPreview } from './sheet-text-import.ts'
import { setSheetCellStyleProperties } from './sheet-style-inheritance.ts'
import { DateSystem } from './number-format-engine/date-system.ts'
import { excelDateTimePartsToSerial, translateExcelCalendarSerial } from './number-format-engine/serial-date.ts'

export const SHEET_XML_IMPORT_MAX_BYTES = 16 * 1024 * 1024
export const SHEET_XML_IMPORT_MAX_CELLS = 250_000
export type SheetXmlDateOrder = 'iso' | 'dmy' | 'mdy' | 'ymd'
export interface SheetXmlImportPlan { range: CellRange; affected: CellRange[]; source: SpreadsheetSheet; preview: SheetTextImportPreview }
export interface SheetXmlImportResult { changed: boolean; sheetId: string; range: CellRange; rowCount: number; columnCount: number }

const regionalDate = /^(\d{1,4})([./-])(\d{1,2})\2(\d{1,4})(?:[Tt ](\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d{1,9}))?)?)?$/u
/** Interpret only full civil dates under an explicit order. A zone, partial date, invalid leap day or formula-like text stays text. */
function regionalXmlDate(text: string, order: Exclude<SheetXmlDateOrder, 'iso'>): { value: number; format: string } | undefined {
  const match = regionalDate.exec(text.trim())
  if (!match) return undefined
  const digits = [match[1]!, match[3]!, match[4]!]
  const yearText = digits[order.indexOf('y')]!, monthText = digits[order.indexOf('m')]!, dayText = digits[order.indexOf('d')]!
  if (yearText.length !== 4 || monthText.length > 2 || dayText.length > 2) return undefined
  const [year, month, day] = [Number(yearText), Number(monthText), Number(dayText)]
  if (day < 1 || year === 1900 && month === 2 && day === 29) return undefined
  const fraction = match[8], value = excelDateTimePartsToSerial({ year, month, day,
    hours: Number(match[5] ?? 0), minutes: Number(match[6] ?? 0), seconds: Number(match[7] ?? 0),
    fractionalSecond: fraction ? Number(`0.${fraction}`) : 0 }, { dateSystem: DateSystem.Date1900 })
  if (value === null) return undefined
  const separator = match[2]!, date = [...order].map(part => part === 'y' ? 'yyyy' : part.repeat(2)).join(separator)
  return { value, format: date + (match[5] ? ' hh:mm' : '') + (match[7] ? ':ss' : '') + (fraction ? `.${'0'.repeat(fraction.length)}` : '') }
}

/** Model preparation is cooperative and independent of a mounted workbench. */
export async function planSheetXmlImport(target: SpreadsheetSheet, source: SpreadsheetSheet, origin: CellRange, current: (ranges?: readonly CellRange[]) => void,
  dateOrder: SheetXmlDateOrder = 'iso'): Promise<SheetXmlImportPlan> {
  current()
  const height = source.metadata?.xmlDataExtent as { rows?: number; columns?: number } | undefined
  // Normalized parser sheets have a minimum viewport size. The authored XML
  // rectangle is retained separately so import never clears that viewport.
  const rows = height?.rows, columns = height?.columns
  if (!Number.isSafeInteger(rows) || !Number.isSafeInteger(columns) || !rows || !columns || rows < 1 || columns < 1
    || rows > 1_048_576 || columns > 16_384 || rows * columns > SHEET_XML_IMPORT_MAX_CELLS) throw new Error('XML 导入结果的尺寸或预算无效。')
  const range = { startRow: origin.startRow, endRow: origin.startRow + rows - 1, startCol: origin.startCol, endCol: origin.startCol + columns - 1 }
  assertSheetCommandRanges([range])
  if (readChartSheet(target) || target.mergedRanges.some(merge => sheetRangesIntersect(merge, range))) throw new Error('XML 导入目标不能包含图表工作表或合并单元格。')
  const affected = [range, ...sheetFormulaSpillRanges(target).filter(spill => sheetRangeContainsCell(range, spill.startRow, spill.startCol))]
  current(affected)
  let overwriteCount = 0, work = 0
  for (const key in target.cells) {
    const cell = target.cells[key]!
    if (sheetRangeContainsCell(range, cell.row, cell.col) && (cell.formula || cell.value != null && cell.value !== '' || cell.richText?.some(run => run.text) || cell.image || cell.metadata?.publicBody)) overwriteCount++
    if (++work % 4096 === 0) { await new Promise<void>(resolve => setTimeout(resolve, 0)); current(affected) }
  }
  if (dateOrder !== 'iso') {
    let normalized: SpreadsheetSheet['cells'] | undefined
    for (const key in source.cells) {
      const cell = source.cells[key]!
      if (cell.row > 0 && typeof cell.value === 'string') {
        const date = regionalXmlDate(cell.value, dateOrder)
        if (date) {
          normalized ??= { ...source.cells }
          normalized[key] = { ...cell, value: date.value, dataType: 'number', display: cell.value,
            authoredStyle: { ...cell.authoredStyle, numberFormat: date.format }, metadata: { ...cell.metadata, xmlDataDate1900: true } }
        }
      }
      if (++work % 4096 === 0) { await new Promise<void>(resolve => setTimeout(resolve, 0)); current(affected) }
    }
    if (normalized) source = { ...source, cells: normalized }
  }
  const previewRows = Array.from({ length: Math.min(rows, 20) }, (_, row) => Array.from({ length: Math.min(columns, 12) }, (_, column) => {
    const cell = source.cells[`${row}:${column}`]
    return String(cell?.display ?? cell?.value ?? '').slice(0, 4096)
  }))
  current(affected)
  return { source, range, affected, preview: { range, rowCount: rows, columnCount: columns, cellCount: rows * columns, overwriteCount, rows: previewRows } }
}

function importedCell(previous: SpreadsheetCell | undefined, source: SpreadsheetCell | undefined, row: number, col: number, date1904: boolean): SpreadsheetCell {
  const cell = clearSpreadsheetCellContent(previous ?? createCell(row, col, null))
  if (cell.metadata) {
    for (const key of ['publicCustomMetadata', 'publicTableValueNull', 'publicTableValueMissing', 'tableCalculatedColumn', 'nativeFormula',
      'unresolvedNativeFormula', 'formulaHyperlink', 'formulaImage', 'chartDependencyDateSource', 'xmlDataDate1900']) delete cell.metadata[key]
    if (!Object.keys(cell.metadata).length) cell.metadata = undefined
  }
  let value = source?.value ?? null
  if (typeof value === 'number' && source?.metadata?.xmlDataDate1900 === true && date1904) {
    value = translateExcelCalendarSerial(value, DateSystem.Date1900, DateSystem.Date1904)
  }
  const result = { ...cell, value, formula: null, display: source?.display ?? '',
    dataType: source?.dataType ?? 'blank', cachedDataType: null }
  const numberFormat = source?.authoredStyle?.numberFormat
  if (typeof numberFormat === 'string') setSheetCellStyleProperties(result, { numberFormat })
  return result
}

/** A single candidate mutation preserves target formatting and clears holes. */
export function applySheetXmlImport(target: SpreadsheetSheet, plan: SheetXmlImportPlan, userId: string, date1904 = false): void {
  assertSheetRangesEditable(target, plan.affected, userId)
  assertFormulaSpillContentEdit(target, [plan.range])
  const imported = { version: 1, range: { ...plan.range }, source: plan.source.metadata?.xmlDataSource }
  const extent = target.metadata?.xmlDataExtent as { rows?: number; columns?: number } | undefined
  const originalSource = typeof target.metadata?.xmlDataSource === 'string' && extent?.rows && extent.columns
    ? [{ version: 1, source: target.metadata.xmlDataSource, range: { startRow: 0, startCol: 0, endRow: extent.rows - 1, endCol: extent.columns - 1 } }] : []
  const previous = target.metadata?.xmlDataImports ?? (target.metadata?.xmlDataImport ? [target.metadata.xmlDataImport] : originalSource)
  if (!Array.isArray(previous) || previous.length >= 4096 || typeof imported.source !== 'string'
    || [...previous, imported].reduce((bytes, entry) => bytes + (typeof entry?.source === 'string' ? entry.source.length * 3 : Infinity), 0) > 64 * 1024 * 1024) {
    throw new RangeError('XML 导入来源累计超过保存预算。')
  }
  for (const key of Object.keys(target.cells)) {
    const cell = target.cells[key]!
    if (sheetRangeContainsCell(plan.range, cell.row, cell.col)) target.cells[key] = importedCell(cell,
      plan.source.cells[`${cell.row - plan.range.startRow}:${cell.col - plan.range.startCol}`], cell.row, cell.col, date1904)
  }
  for (const source of Object.values(plan.source.cells)) {
    const row = source.row + plan.range.startRow, col = source.col + plan.range.startCol
    if (!sheetRangeContainsCell(plan.range, row, col) || source.formula) throw new Error('XML 解析结果包含范围外单元格或意外公式。')
    const key = `${row}:${col}`
    target.cells[key] = importedCell(target.cells[key], source, row, col, date1904)
  }
  target.rowCount = Math.max(target.rowCount ?? 0, plan.range.endRow + 1)
  target.columnCount = Math.max(target.columnCount ?? 0, plan.range.endCol + 1)
  target.metadata = { ...target.metadata, xmlDataImport: imported, xmlDataImports: [...previous, imported] }
}
