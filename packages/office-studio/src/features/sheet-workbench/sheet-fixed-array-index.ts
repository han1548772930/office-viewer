import type { CellRange } from '../../domain/model.ts'
import { indexFixedFormulaRanges, protectedFormulaArrayRange } from '../formula/formula-fixed-array.ts'
import { formulaSpillRange, readFormulaSpill } from '../formula/formula-spill.ts'
import { sheetCommandRangeIndexAt, type SheetRangeIndexNode } from './sheet-range-command.ts'

interface Cell { value?: unknown; formula?: string | null; metadata?: Record<string, unknown> | null }
const indexes = new WeakMap<object, { ranges: readonly CellRange[]; root: SheetRangeIndexNode }>()

export function activeSpillAnchor(cell: Cell | undefined): boolean {
  return Boolean(cell?.formula?.trim() && cell.metadata?.formulaSpillBlocked !== cell.formula
    && cell.metadata?.formulaError !== '#SPILL!' && cell.value !== '#SPILL!')
}
export function dynamicArrayRange(cell: Cell, row: number, column: number): CellRange | undefined {
  if (!activeSpillAnchor(cell)) return
  const spill = readFormulaSpill(cell)
  if (!spill || spill.rows === 1 && spill.columns === 1 || row + spill.rows > 1_048_576 || column + spill.columns > 16_384) return
  return formulaSpillRange({ row, column }, spill)
}

/** The caller already visits the physical cells when building the sheet geometry. Never visit the output cells. */
export function fixedArrayLayoutIndex() {
  const ranges: CellRange[] = []
  return {
    add(cell: Cell, row: number, column: number) {
      const range = protectedFormulaArrayRange(cell, row, column) ?? dynamicArrayRange(cell, row, column)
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
