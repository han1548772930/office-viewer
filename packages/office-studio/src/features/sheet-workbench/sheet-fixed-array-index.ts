import type { CellRange } from '../../domain/model.ts'
import { indexFixedFormulaRanges, protectedFormulaArrayRange } from '../formula/formula-fixed-array.ts'
import { sheetCommandRangeIndexAt, type SheetRangeIndexNode } from './sheet-range-command.ts'

interface Cell { formula?: string | null; metadata?: Record<string, unknown> | null }
const indexes = new WeakMap<object, { ranges: readonly CellRange[]; root: SheetRangeIndexNode }>()

/** The caller already visits the physical cells when building the sheet geometry. Never visit the output cells. */
export function fixedArrayLayoutIndex() {
  const ranges: CellRange[] = []
  return {
    add(cell: Cell, row: number, column: number) {
      const range = protectedFormulaArrayRange(cell, row, column)
      if (range) ranges.push(range)
    },
    publish(cells: object) {
      indexes.delete(cells)
      if (!ranges.length) return
      try {
        const root = indexFixedFormulaRanges(ranges)
        if (root) indexes.set(cells, { root, ranges })
      } catch (error) {
        // A malformed overlapping native array must not redirect editing to an arbitrary anchor.
        if (!(error instanceof RangeError)) throw error
      }
    },
  }
}
export function fixedArrayAt(cells: object, row: number, column: number) {
  const index = indexes.get(cells)
  if (!index) return
  const id = sheetCommandRangeIndexAt(index.root, row, column)
  return id === undefined ? undefined : index.ranges[id]
}
