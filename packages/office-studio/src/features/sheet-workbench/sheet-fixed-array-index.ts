import type { CellRange } from '../../domain/model.ts'
import { indexFixedFormulaRanges, protectedFormulaArrayRange } from '../formula/formula-fixed-array.ts'
import { formulaSpillRange, readFormulaSpill, readFormulaSpillOwner } from '../formula/formula-spill.ts'
import { sheetCommandRangeIndexAt, type SheetRangeIndexNode } from './sheet-range-command.ts'

interface Cell { image?: unknown; richText?: unknown; value?: unknown; formula?: string | null; metadata?: Record<string, unknown> | null }
const indexes = new WeakMap<object, { ranges: readonly CellRange[]; root: SheetRangeIndexNode; blocked: Set<number> }>()

export function spillAuthorContent(cell: Cell | undefined): boolean {
  return !!cell && !readFormulaSpillOwner(cell) && Boolean(cell.formula || cell.value != null && cell.value !== '' || cell.image || cell.richText)
}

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
  const ranges: CellRange[] = [], dynamic = new Set<number>()
  return {
    add(cell: Cell, row: number, column: number) {
      const fixed = protectedFormulaArrayRange(cell, row, column)
      const range = fixed ?? dynamicArrayRange(cell, row, column)
      if (range && !fixed) dynamic.add(ranges.length)
      if (range) ranges.push(range)
    },
    publish(cells: Record<string, Cell>, parse?: (key: string) => { row: number; column: number } | undefined) {
      indexes.delete(cells)
      if (!ranges.length) return
      try {
        const root = indexFixedFormulaRanges(ranges)
        if (!root) return
        const blocked = new Set<number>()
        // Only layouts containing dynamic arrays need this pass. Hidden cells
        // can obstruct a spill too. Do not materialize the output rectangles.
        if (dynamic.size && parse) for (const key in cells) {
          if (!spillAuthorContent(cells[key])) continue
          const at = parse(key)
          if (!at) continue
          const id = sheetCommandRangeIndexAt(root, at.row, at.column)
          if (id === undefined || !dynamic.has(id)) continue
          const anchor = ranges[id]!
          if (anchor.startRow !== at.row || anchor.startCol !== at.column) blocked.add(id)
          if (blocked.size === dynamic.size) break
        }
        indexes.set(cells, { root, ranges, blocked })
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
  return id === undefined || index.blocked.has(id) ? undefined : index.ranges[id]
}

export function blockedSpillAt(cells: object, row: number, column: number, range: CellRange): boolean {
  const index = indexes.get(cells)
  if (!index?.blocked.size) return false
  const id = sheetCommandRangeIndexAt(index.root, row, column)
  if (id === undefined || !index.blocked.has(id)) return false
  const cached = index.ranges[id]!
  return cached.startRow === row && cached.startCol === column && cached.endRow === range.endRow && cached.endCol === range.endCol
}
