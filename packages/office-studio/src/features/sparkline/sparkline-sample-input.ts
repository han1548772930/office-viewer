import type { CellScalar } from '../../domain/model.ts'
import { normalizeSheetCellValueType } from '../../domain/sheet-cell-value.ts'
import { sheetAxisSpanAt } from '../../domain/sheet-axis.ts'
import type { ExcelCellView, ExcelSheetView } from '../../services/excelViewAdapter.ts'
import type { FormulaValue } from '../formula/formula-types.ts'
import { chartDateSerial } from '../charts/chart-date-axis.ts'
import { SPARKLINE_SAMPLE_STATE } from '../../compute/sparkline-samples-protocol.ts'
import type { ResolvedSparklineSettings } from './sparkline-model.ts'
import type { SparklineSample } from './sparkline-render.ts'

export function sparklineScalarValue(cell: ExcelCellView | undefined): CellScalar | undefined {
  if (!cell) return undefined
  const cached = cell.formula && (cell.rawValue === undefined || cell.rawValue === null) ? cell.cachedValue : undefined
  return cached !== undefined ? cached : cell.rawValue !== undefined ? cell.rawValue : cell.value === '' ? null : cell.value
}
export function encodeSparklineScalar(cell: ExcelCellView | undefined, override?: FormulaValue, date1904 = false): { value: number; state: number } {
  if (override !== undefined) {
    if (override === null) return { value: 0, state: SPARKLINE_SAMPLE_STATE.empty }
    if (typeof override === 'object') return { value: 0, state: SPARKLINE_SAMPLE_STATE.error }
    if (typeof override === 'boolean') return { value: Number(override), state: SPARKLINE_SAMPLE_STATE.number }
    if (typeof override === 'number' && Number.isFinite(override)) return { value: override, state: SPARKLINE_SAMPLE_STATE.number }
    return { value: 0, state: SPARKLINE_SAMPLE_STATE.other }
  }
  const type = normalizeSheetCellValueType(cell?.formula ? cell.cachedDataType : cell?.dataType), value = sparklineScalarValue(cell)
  if (value === undefined || value === null || type === 'blank') return { value: 0, state: SPARKLINE_SAMPLE_STATE.empty }
  if (type === 'text' || type === 'error') return { value: 0, state: type === 'error' ? SPARKLINE_SAMPLE_STATE.error : SPARKLINE_SAMPLE_STATE.other }
  if (typeof value === 'boolean') return { value: Number(value), state: SPARKLINE_SAMPLE_STATE.number }
  if (type === 'boolean') {
    const boolean = /^(true|1)$/i.test(String(value)) ? 1 : /^(false|0)$/i.test(String(value)) ? 0 : undefined
    return boolean === undefined ? { value: 0, state: SPARKLINE_SAMPLE_STATE.other } : { value: boolean, state: SPARKLINE_SAMPLE_STATE.number }
  }
  const number = typeof value === 'number' ? value : type === 'number' && typeof value === 'string' && value.trim()
    ? /^(?:date|d)$/i.test(cell?.dataType ?? '') ? chartDateSerial(value, date1904) : Number(value) : undefined
  return typeof number === 'number' && Number.isFinite(number) ? { value: number, state: SPARKLINE_SAMPLE_STATE.number } : { value: 0, state: SPARKLINE_SAMPLE_STATE.other }
}
export function readSparklineSample(cell: ExcelCellView | undefined, settings: ResolvedSparklineSettings, override?: FormulaValue, date1904 = false): SparklineSample {
  const input = encodeSparklineScalar(cell, override, date1904)
  if (input.state === SPARKLINE_SAMPLE_STATE.number) return input.value
  const mode = input.state === SPARKLINE_SAMPLE_STATE.empty ? settings.emptyCells : settings.nonNumericCells
  return mode === 'zero' ? 0 : mode
}
export function sparklineSourceHidden(sheet: ExcelSheetView, row: number, column: number): boolean {
  return sheet.hiddenRows?.includes(row) === true || sheet.outlineHiddenRows?.includes(row) === true || sheet.filteredRows?.includes(row) === true
    || sheet.hiddenColumns?.includes(column) === true || sheet.outlineHiddenColumns?.includes(column) === true
    || sheetAxisSpanAt(sheet.rowHiddenSpans, row)?.value === true || sheetAxisSpanAt(sheet.columnHiddenSpans, column)?.value === true
    || sheetAxisSpanAt(sheet.outlineHiddenRowSpans, row)?.value === true || sheetAxisSpanAt(sheet.outlineHiddenColumnSpans, column)?.value === true
}
