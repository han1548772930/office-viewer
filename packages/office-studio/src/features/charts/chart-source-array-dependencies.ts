import type { CellRange, SpreadsheetCell, SpreadsheetSheet } from '../../domain/model.ts'
import { fixedFormulaRange } from '../formula/formula-fixed-array.ts'
import { iterateSheetCommandRangeIndex, sheetCommandRangeIndexAt, sheetCommandRangeIndexIntersections,
  type SheetRangeIndexNode } from '../sheet-workbench/sheet-range-command.ts'

export interface ChartSourceFixedArrays {
  owners: SpreadsheetCell[]
  ranges: CellRange[]
  index?: SheetRangeIndexNode
}

/** CSE children have cached values, while their formula belongs to the anchor.
 * Index the sparse anchors so an imported child retains the complete array. */
export function* indexChartSourceFixedArrays(sheet: SpreadsheetSheet,
  charge?: (range: CellRange) => void): Generator<void, ChartSourceFixedArrays> {
  const owners: SpreadsheetCell[] = [], ranges: CellRange[] = []
  let work = 0
  for (const key in sheet.cells) {
    if (++work % 256 === 0) yield
    if (!Object.hasOwn(sheet.cells, key)) continue
    const cell = sheet.cells[key]!, range = fixedFormulaRange(cell, cell.row, cell.col)
    if (!range) continue
    if (ranges.length >= 8192) throw new RangeError('图表依赖的固定数组数量超出预算。')
    charge?.(range); owners.push(cell); ranges.push(range)
  }
  const builder = iterateSheetCommandRangeIndex(ranges, '图表依赖的固定数组区域不能重叠。')
  try {
    for (;;) {
      const step = builder.next()
      if (step.done) return { owners, ranges, index: step.value }
      yield
    }
  } finally { builder.return?.(undefined as never) }
}

export function* chartSourceFixedArrayIntersections(arrays: ChartSourceFixedArrays, range: CellRange):
  Generator<{ owner: SpreadsheetCell; range: CellRange }> {
  for (const index of sheetCommandRangeIndexIntersections(arrays.index, range)) {
    yield { owner: arrays.owners[index]!, range: arrays.ranges[index]! }
  }
}

export function chartSourceFixedArrayOwner(arrays: ChartSourceFixedArrays, row: number, col: number): SpreadsheetCell | undefined {
  const index = sheetCommandRangeIndexAt(arrays.index, row, col)
  return index === undefined ? undefined : arrays.owners[index]
}
