import { describe, expect, it } from 'vitest'
import { planSheetArrowSelection, SheetSelectionDirections } from '../src/features/sheet-workbench/sheet-selection-navigation.ts'
import { normalizeSheetSelection } from '../src/features/sheet-workbench/sheet-selection.ts'
import { resolveActiveSelectionIndex, selectionFillHandleHitRect } from '../src/rendering/spreadsheet/selection.ts'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { createBlankSheet } from '../src/domain/model.ts'

describe('Sheets Univer 1.6.3 arrow navigation & fill handle contracts', () => {
  const baseSheet = {
    rowCount: 20,
    columnCount: 10,
    defaultRowHeight: 24,
    defaultColumnWidth: 80,
    mergedRanges: [{ startRow: 1, endRow: 2, startCol: 1, endCol: 2 }],
  }

  it('exits merged cells in one arrow press instead of stepping through interiors', () => {
    const state = normalizeSheetSelection(
      [{ startRow: 1, endRow: 2, startCol: 1, endCol: 2 }],
      baseSheet,
      { activeRangeIndex: 0, primary: { row: 1, column: 1 } },
    )
    const down = planSheetArrowSelection(state, SheetSelectionDirections.DOWN, {}, baseSheet)
    expect(down?.primary).toEqual({ row: 3, column: 1 })
    expect(down?.ranges).toEqual([{ startRow: 3, endRow: 3, startCol: 1, endCol: 1, rangeType: 0 }])

    const right = planSheetArrowSelection(state, SheetSelectionDirections.RIGHT, {}, baseSheet)
    expect(right?.primary).toEqual({ row: 1, column: 3 })
    expect(right?.ranges).toEqual([{ startRow: 1, endRow: 1, startCol: 3, endCol: 3, rangeType: 0 }])

    const up = planSheetArrowSelection(state, SheetSelectionDirections.UP, {}, baseSheet)
    expect(up?.primary).toEqual({ row: 0, column: 1 })

    const left = planSheetArrowSelection(state, SheetSelectionDirections.LEFT, {}, baseSheet)
    expect(left?.primary).toEqual({ row: 1, column: 0 })
  })

  it('keeps primary fixed on Shift+Arrow for pointer-dragged ranges and shrinks cleanly', () => {
    const dragged = normalizeSheetSelection(
      [{ startRow: 0, endRow: 2, startCol: 0, endCol: 2 }],
      { rowCount: 20, columnCount: 10 },
      { activeRangeIndex: 0, primary: { row: 0, column: 0 } },
    )
    const expanded = planSheetArrowSelection(dragged, SheetSelectionDirections.RIGHT, { extend: true }, { rowCount: 20, columnCount: 10 })
    expect(expanded?.primary).toEqual({ row: 0, column: 0 })
    expect(expanded?.ranges).toEqual([{ startRow: 0, endRow: 2, startCol: 0, endCol: 3, rangeType: 0 }])

    const reversed = normalizeSheetSelection(
      [{ startRow: 0, endRow: 2, startCol: 0, endCol: 2 }],
      { rowCount: 20, columnCount: 10 },
      { activeRangeIndex: 0, primary: { row: 2, column: 2 } },
    )
    const shrunk = planSheetArrowSelection(reversed, SheetSelectionDirections.DOWN, { extend: true }, { rowCount: 20, columnCount: 10 })
    expect(shrunk?.primary).toEqual({ row: 2, column: 2 })
    expect(shrunk?.ranges).toEqual([{ startRow: 1, endRow: 2, startCol: 0, endCol: 2, rangeType: 0 }])
  })

  it('jumps across contiguous data runs and gaps with Ctrl+Arrow and skips hidden rows', () => {
    const filled = new Set(['0:0', '1:0', '2:0', '5:0', '6:0'])
    const sheet = {
      rowCount: 12,
      columnCount: 5,
      hiddenRows: [1],
      hasCellValue: (row: number, col: number) => filled.has(`${row}:${col}`),
    }
    const start = normalizeSheetSelection([{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }], sheet, { primary: { row: 0, column: 0 } })
    const endOfRun = planSheetArrowSelection(start, SheetSelectionDirections.DOWN, { jumpGap: true }, sheet)
    expect(endOfRun?.primary).toEqual({ row: 2, column: 0 })

    const nextRun = planSheetArrowSelection(endOfRun!, SheetSelectionDirections.DOWN, { jumpGap: true }, sheet)
    expect(nextRun?.primary).toEqual({ row: 5, column: 0 })

    const extended = planSheetArrowSelection(start, SheetSelectionDirections.DOWN, { extend: true, jumpGap: true }, sheet)
    expect(extended?.primary).toEqual({ row: 0, column: 0 })
    expect(extended?.ranges).toEqual([{ startRow: 0, endRow: 2, startCol: 0, endCol: 0, rangeType: 0 }])
  })

  it('resolves standalone -1 activeRangeIndex and clips scrolled-away fill handles', () => {
    expect(resolveActiveSelectionIndex(2, -1)).toBe(1)
    expect(resolveActiveSelectionIndex(2, undefined)).toBe(1)
    expect(resolveActiveSelectionIndex(2, 0)).toBe(0)
    expect(resolveActiveSelectionIndex(2, 5)).toBe(1)

    const sheet = createBlankSheet('s1', 'Sheet1')
    sheet.rowCount = 50
    sheet.columnCount = 20
    const geometry = new SpreadsheetGeometry(sheet)
    const visible = selectionFillHandleHitRect(geometry, [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }], {
      width: 600, height: 400, scrollLeft: 0, scrollTop: 0, zoom: 1,
    })
    expect(visible).toBeDefined()
    const scrolledAway = selectionFillHandleHitRect(geometry, [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }], {
      width: 600, height: 400, scrollLeft: 0, scrollTop: 200, zoom: 1,
    })
    expect(scrolledAway).toBeUndefined()
  })
})
