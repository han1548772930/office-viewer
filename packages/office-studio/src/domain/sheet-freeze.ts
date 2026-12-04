import type { SpreadsheetSheet } from './model.ts'

export interface SheetFreezeView { rows: number; columns: number; firstRow?: number; firstColumn?: number }
/** Univer's startRow/startColumn point to the first *scrolling* cell. */
export interface SheetFreeze { startRow: number; startColumn: number; ySplit: number; xSplit: number }
export type SheetFreezeMode = 'selection' | 'row' | 'column' | 'first-row' | 'first-column' | 'cancel'
const boundedIndex = (value: number, max: number): number => Number.isSafeInteger(value) ? Math.max(0, Math.min(max, value)) : 0

export function normalizeSheetFreeze(freeze: Partial<SheetFreezeView>, rowCount: number, columnCount: number): SheetFreezeView {
  const firstRow = boundedIndex(freeze.firstRow ?? 0, Math.max(0, rowCount - 2))
  const firstColumn = boundedIndex(freeze.firstColumn ?? 0, Math.max(0, columnCount - 2))
  const rows = boundedIndex(freeze.rows ?? 0, Math.max(0, rowCount - firstRow - 1))
  const columns = boundedIndex(freeze.columns ?? 0, Math.max(0, columnCount - firstColumn - 1))
  return { rows, columns, ...(rows && firstRow ? { firstRow } : {}), ...(columns && firstColumn ? { firstColumn } : {}) }
}

export function readSheetFreeze(sheet: SpreadsheetSheet): SheetFreezeView {
  return normalizeSheetFreeze({ rows: sheet.frozenRows, columns: sheet.frozenCols,
    firstRow: sheet.frozenFirstRow, firstColumn: sheet.frozenFirstColumn }, sheet.rowCount ?? 1_048_576, sheet.columnCount ?? 16_384)
}

export function setSheetFreeze(sheet: SpreadsheetSheet, freeze: SheetFreezeView): void {
  sheet.frozenRows = freeze.rows; sheet.frozenCols = freeze.columns
  if (freeze.firstRow) sheet.frozenFirstRow = freeze.firstRow
  else delete sheet.frozenFirstRow
  if (freeze.firstColumn) sheet.frozenFirstColumn = freeze.firstColumn
  else delete sheet.frozenFirstColumn
}

export function toSheetFreeze(value: SheetFreezeView): SheetFreeze {
  return { ySplit: value.rows, xSplit: value.columns,
    startRow: value.rows ? (value.firstRow ?? 0) + value.rows : -1,
    startColumn: value.columns ? (value.firstColumn ?? 0) + value.columns : -1 }
}

/** Validate public split coordinates without silently clamping authored input. */
export function fromSheetFreeze(value: Partial<SheetFreeze>, rowCount: number, columnCount: number): SheetFreezeView | undefined {
  function split(boundary: number | undefined, count: number | undefined, limit: number) {
    if (boundary === undefined || count === undefined || !Number.isSafeInteger(boundary) || !Number.isSafeInteger(count)) return
    if (count === 0 && (boundary === -1 || boundary === 0)) return { first: 0, count: 0 }
    if (count <= 0 || boundary < count || boundary >= limit) return
    return { first: boundary - count, count }
  }
  const rows = split(value.startRow, value.ySplit, rowCount), columns = split(value.startColumn, value.xSplit, columnCount)
  if (!rows || !columns) return
  return { rows: rows.count, columns: columns.count, ...(rows.first ? { firstRow: rows.first } : {}), ...(columns.first ? { firstColumn: columns.first } : {}) }
}

export function selectionSheetFreeze(mode: SheetFreezeMode, selection: { row: number; column: number; rangeType?: number } | undefined,
  origin: { row: number; column: number }, rowCount: number, columnCount: number): SheetFreezeView | undefined {
  if (mode === 'cancel') return { rows: 0, columns: 0 }
  const rowOnly = mode === 'row' || mode === 'first-row' || mode === 'selection' && selection?.rangeType === 1
  const columnOnly = mode === 'column' || mode === 'first-column' || mode === 'selection' && selection?.rangeType === 2
  if (mode === 'selection' && selection?.rangeType === 3 || !selection && mode !== 'first-row' && mode !== 'first-column') return
  const boundaries = (boundary: number, first: number, count: number) => {
    if (count <= 1) return { first: 0, count: 0 }
    const end = Math.max(1, Math.min(boundary, count - 1))
    return { first: Math.min(end - 1, first), count: Math.max(1, end - first) }
  }
  const rows = columnOnly ? { first: 0, count: 0 }
    : boundaries(mode === 'first-row' ? origin.row + 1 : selection!.row, origin.row, rowCount)
  const columns = rowOnly ? { first: 0, count: 0 }
    : boundaries(mode === 'first-column' ? origin.column + 1 : selection!.column, origin.column, columnCount)
  return normalizeSheetFreeze({ rows: rows.count, columns: columns.count, firstRow: rows.first, firstColumn: columns.first }, rowCount, columnCount)
}
