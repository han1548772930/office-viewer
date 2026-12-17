import { SheetAxes, type SheetAxis } from '../../domain/sheet-axis-structure.ts'
import type { CellRange } from '../../domain/model.ts'
import type { SheetPrintAxisRange, SheetPrintSheetSettings } from '../../domain/sheet-print.ts'
import { cellAddress, columnLabel, parseAddress } from '../../rendering/spreadsheet/layout.ts'
import { normalizeSheetPrintRange, SheetPrintError } from './sheet-print-model.ts'
export function formatSheetPrintRanges(ranges: readonly CellRange[] = []): string { return ranges.map(range => `${cellAddress(range.startRow, range.startCol)}:${cellAddress(range.endRow, range.endCol)}`).join('; ') }
export function parseSheetPrintRanges(value: string): CellRange[] {
  if (!value.trim()) return []
  return value.trim().split(/[;,\n]+/).map(text => {
    if (!/^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?$/i.test(text.trim())) {
      throw new SheetPrintError('SHEET_PRINT_RANGE', '打印区域请使用 A1:D20; F1:H30 格式。')
    }
    const [first, last, extra] = text.trim().replaceAll('$', '').toUpperCase().split(':'), start = parseAddress(first ?? ''), end = parseAddress(last ?? first ?? '')
    if (!start || !end || extra !== undefined) throw new SheetPrintError('SHEET_PRINT_RANGE', '打印区域请使用 A1:D20; F1:H30 格式。')
    return normalizeSheetPrintRange({ startRow: Math.min(start.row, end.row), endRow: Math.max(start.row, end.row), startCol: Math.min(start.column, end.column), endCol: Math.max(start.column, end.column) })
  })
}
export function formatSheetPrintRepeat(value: SheetPrintAxisRange | undefined, axis: SheetAxis): string { return value ? axis === SheetAxes.Row ? `${value.start + 1}:${value.end + 1}` : `${columnLabel(value.start)}:${columnLabel(value.end)}` : '' }
export function parseSheetPrintRepeat(value: string, axis: SheetAxis): SheetPrintAxisRange | undefined {
  if (!value.trim()) return undefined
  const match = axis === SheetAxes.Row ? /^\$?(\d+):\$?(\d+)$/.exec(value.trim()) : /^\$?([A-Z]+):\$?([A-Z]+)$/i.exec(value.trim())
  if (!match) throw new SheetPrintError('SHEET_PRINT_REPEAT', axis === SheetAxes.Row ? '重复行请使用 1:3 格式。' : '重复列请使用 A:C 格式。')
  const first = axis === SheetAxes.Row ? Number(match[1]) - 1 : parseAddress(`${match[1]}1`)!.column, last = axis === SheetAxes.Row ? Number(match[2]) - 1 : parseAddress(`${match[2]}1`)!.column
  if (!Number.isSafeInteger(first) || !Number.isSafeInteger(last) || first < 0 || last < first || last > (axis === SheetAxes.Row ? 1048575 : 16383)) throw new SheetPrintError('SHEET_PRINT_REPEAT', '重复标题超出有效范围。')
  return { start: first, end: last }
}
export function parseSheetPrintBreaks(value: string, axis: SheetAxis): number[] {
  if (!value.trim()) return []
  const values = value.trim().split(/[;,\s]+/).map(text => /^\d+$/.test(text) ? Number(text) - 1 : NaN), limit = axis === SheetAxes.Row ? 1048575 : 16383
  if (values.some(value => !Number.isSafeInteger(value) || value < 1 || value > limit)) throw new SheetPrintError('SHEET_PRINT_BREAK', '分页位置必须是下一页首行/列的序号，且大于1。')
  return [...new Set(values)].sort((a, b) => a - b)
}

/** Keep input text independent of unrelated changes to the print configuration. */
export function sheetPrintAreaDraft(local?: SheetPrintSheetSettings) {
  return {
    rangeText: formatSheetPrintRanges(local?.printAreas), repeatRows: formatSheetPrintRepeat(local?.repeatRows, 'row'),
    repeatColumns: formatSheetPrintRepeat(local?.repeatColumns, 'column'),
    rowBreaks: local?.rowBreaks?.map(index => index + 1).join(', ') ?? '',
    columnBreaks: local?.columnBreaks?.map(index => index + 1).join(', ') ?? '',
  }
}
export type SheetPrintAreaDraft = ReturnType<typeof sheetPrintAreaDraft>

export function applySheetPrintAreaDraft(local: SheetPrintSheetSettings | undefined, draft: SheetPrintAreaDraft): SheetPrintSheetSettings {
  const value: SheetPrintSheetSettings = { ...local }
  const areas = parseSheetPrintRanges(draft.rangeText)
  const rows = parseSheetPrintRepeat(draft.repeatRows, 'row'), columns = parseSheetPrintRepeat(draft.repeatColumns, 'column')
  const rowBreaks = parseSheetPrintBreaks(draft.rowBreaks, 'row'), columnBreaks = parseSheetPrintBreaks(draft.columnBreaks, 'column')
  if (areas.length) value.printAreas = areas; else delete value.printAreas
  if (rows) value.repeatRows = rows; else delete value.repeatRows
  if (columns) value.repeatColumns = columns; else delete value.repeatColumns
  if (rowBreaks.length || local?.rowBreaks) value.rowBreaks = rowBreaks
  if (columnBreaks.length || local?.columnBreaks) value.columnBreaks = columnBreaks
  return value
}
