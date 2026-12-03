import type { CellRange } from './model.ts'

/** Accept the public column names and the canonical model without losing empty clears. */
export function normalizeSheetMergedRanges(input: unknown): CellRange[] {
  if (input === undefined) return []
  if (!Array.isArray(input)) throw new TypeError('工作表合并范围必须为数组。')
  const ranges: CellRange[] = []
  for (const raw of input) {
    const item: unknown = raw
    if (!item || typeof item !== 'object' || Array.isArray(item)) throw new TypeError('工作表合并范围无效。')
    const startRow = 'startRow' in item ? item.startRow : undefined, endRow = 'endRow' in item ? item.endRow : undefined
    const startCol = 'startCol' in item ? item.startCol : 'startColumn' in item ? item.startColumn : undefined
    const endCol = 'endCol' in item ? item.endCol : 'endColumn' in item ? item.endColumn : undefined
    if (typeof startRow !== 'number' || typeof endRow !== 'number' || typeof startCol !== 'number' || typeof endCol !== 'number'
      || ![startRow, endRow, startCol, endCol].every(Number.isSafeInteger) || startRow < 0 || startCol < 0
      || endRow < startRow || endCol < startCol || endRow >= 1_048_576 || endCol >= 16_384) throw new RangeError('工作表合并范围越界或无效。')
    ranges.push({ startRow, endRow, startCol, endCol })
  }
  return ranges
}

/** Sparse merge extents count even when only the owner cell was serialized. */
export function sheetMergedRangeExtent(ranges: readonly CellRange[]): { rows: number; columns: number } {
  let rows = 0, columns = 0
  for (const range of ranges) {
    if (![range.startRow, range.endRow, range.startCol, range.endCol].every(Number.isSafeInteger)
      || range.startRow < 0 || range.startCol < 0 || range.endRow < range.startRow || range.endCol < range.startCol
      || range.endRow >= 1_048_576 || range.endCol >= 16_384) throw new RangeError('工作表合并范围越界或无效。')
    rows = Math.max(rows, range.endRow + 1); columns = Math.max(columns, range.endCol + 1)
  }
  return { rows, columns }
}
