import type { SpreadsheetSheet } from './model.ts'
import { SheetAxes, SheetAxisEditKinds, mapSheetAxisIndex, sheetAxisMaximum, type SheetAxisEdit } from './sheet-axis-structure.ts'

/** Public ObjectMatrix rows can exist without cells; the flat canonical cell dictionary cannot encode that alone. */
export function normalizeSheetPublicEmptyRows(value: unknown, rowCount: number): number[] {
  if (value === undefined) return []
  if (!Number.isSafeInteger(rowCount) || rowCount < 1 || rowCount > 1_048_576) throw new RangeError('空存储行的工作表行数无效。')
  if (!Array.isArray(value) || value.some(row => !Number.isSafeInteger(row) || row < 0 || row >= rowCount)) {
    throw new RangeError('工作表空存储行坐标无效。')
  }
  return [...new Set<number>(value)].sort((left, right) => left - right)
}

export function sheetPublicEmptyRows(sheet: Pick<SpreadsheetSheet, 'rowCount' | 'metadata'>): number[] {
  return normalizeSheetPublicEmptyRows(sheet.metadata?.publicCellDataEmptyRows, sheet.rowCount === undefined ? sheetAxisMaximum('row') : sheet.rowCount)
}

/** Called before the row count is published, alongside the authoritative sparse-cell permutation. */
export function transformSheetPublicEmptyRows(sheet: Pick<SpreadsheetSheet, 'rowCount' | 'metadata'>, edit: SheetAxisEdit): void {
  if (edit.axis !== SheetAxes.Row || sheet.metadata?.publicCellDataEmptyRows === undefined) return
  const result = new Set<number>(), maximum = sheetAxisMaximum('row')
  for (const row of sheetPublicEmptyRows(sheet)) {
    const mapped = mapSheetAxisIndex(row, edit)
    if (mapped !== undefined) {
      if (mapped >= maximum) throw new RangeError('结构修改会把空存储行移出 Office 行数上限。')
      result.add(mapped)
    }
    if (edit.kind === SheetAxisEditKinds.Copy && row >= edit.start && row < edit.start + edit.count) {
      const copied = edit.destination + row - edit.start
      if (copied >= maximum) throw new RangeError('复制的空存储行超出 Office 行数上限。')
      result.add(copied)
    }
  }
  const metadata = { ...sheet.metadata }
  if (result.size) metadata.publicCellDataEmptyRows = [...result].sort((left, right) => left - right)
  else delete metadata.publicCellDataEmptyRows
  sheet.metadata = metadata
}
