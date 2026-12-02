import type { CellRange } from '../../domain/model.ts'
import { sheetRangePositions } from './sheet-range-execution.ts'

export interface SheetFormatRangePosition { row: number; col: number; duplicate: boolean }

/** Each cursor is fully consumed, including overlapping ranges. Callers count
 * every emitted position before skipping duplicates, so a repeated large
 * range still yields and releases its Rust cursor on cancellation. */
export function* sheetFormatRangePositions(ranges: readonly CellRange[], filteredRows: ReadonlySet<number> = new Set()): Generator<SheetFormatRangePosition> {
  const visited = new Set<number>()
  for (const range of ranges) {
    const rows = Array.from({ length: range.endRow - range.startRow + 1 }, (_, offset) => range.startRow + offset)
      .filter(row => !filteredRows.has(row))
    if (!rows.length) continue
    const columns = Array.from({ length: range.endCol - range.startCol + 1 }, (_, offset) => range.startCol + offset)
    for (const position of sheetRangePositions(rows, columns, { sourceRows: 1, sourceColumns: 1, direction: 'copy' })) {
      const index = position.row * 16_384 + position.col, duplicate = visited.has(index)
      if (!duplicate) visited.add(index)
      yield { row: position.row, col: position.col, duplicate }
    }
  }
}

/** Sparse per-cell formats use one paired-coordinate cursor, rather than a
 * WASM call per cell or the Cartesian product of unrelated row/column axes. */
export function* sheetFormatCellPositions(values: readonly { row: number; col: number }[]): Generator<SheetFormatRangePosition> {
  if (!values.length) return
  const rows = values.map(value => value.row), columns = values.map(value => value.col), visited = new Set<number>()
  for (const position of sheetRangePositions(rows, columns, { sourceRows: 1, sourceColumns: 1, direction: 'copy', paired: true })) {
    const index = position.row * 16_384 + position.col, duplicate = visited.has(index)
    if (!duplicate) visited.add(index)
    yield { row: position.row, col: position.col, duplicate }
  }
}
