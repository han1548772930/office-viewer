import type { CellRange } from '../../domain/model.ts'
import { sheetRangeContainsCell } from './sheet-range-command.ts'
import { cloneSheetSelection, createSheetSelectionAxisIndexes, normalizeSheetSelection, resolveVisibleSheetSelection, type SheetSelectionCell, type SheetSelectionSheet, type SheetSelectionState } from './sheet-selection.ts'

export const SheetSelectionDirections = Object.freeze({ UP: 0, RIGHT: 1, DOWN: 2, LEFT: 3 } as const)
export type SheetSelectionDirection = typeof SheetSelectionDirections[keyof typeof SheetSelectionDirections]
export interface SheetSelectionNavigationResult { range: CellRange; primary: SheetSelectionCell; activeRangeIndex: number }
export type SheetSelectionNavigationSheet = SheetSelectionSheet & { mergedRanges?: readonly CellRange[] }
export type SheetSelectionShortcutKey = 'Enter' | 'Tab'
export type SheetSelectionShortcutPlan = { selection: SheetSelectionState; tabStart?: SheetSelectionState }
export interface SheetArrowSelectionOptions { extend?: boolean; jumpGap?: boolean; minRow?: number; minColumn?: number }
export type SheetArrowSelectionSheet = SheetSelectionNavigationSheet & { hasCellValue?: (row: number, column: number) => boolean }

function assertDirection(direction: SheetSelectionDirection): void {
  if (direction !== 0 && direction !== 1 && direction !== 2 && direction !== 3) throw new TypeError('选区移动方向无效。')
}

function sameRange(first: CellRange, second: CellRange): boolean {
  return first.startRow === second.startRow && first.endRow === second.endRow && first.startCol === second.startCol && first.endCol === second.endCol
}

/** Tab visits rows; Enter visits columns. Hidden runs and merged interiors are skipped by interval bounds. */
export function nextSheetSelectionCell(state: SheetSelectionState, direction: SheetSelectionDirection,
  sheet: SheetSelectionNavigationSheet, filteredRows: readonly number[] = []): SheetSelectionNavigationResult | null {
  assertDirection(direction)
  const selection = resolveVisibleSheetSelection(state, sheet, filteredRows)
  if (!selection.primary) return null
  const { rows, columns } = createSheetSelectionAxisIndexes(sheet, filteredRows)
  const horizontal = direction === 1 || direction === 3, step = direction === 0 || direction === 3 ? -1 : 1
  const primaryAxis = horizontal ? columns : rows, secondaryAxis = horizontal ? rows : columns
  const mergedAt = (row: number, column: number) => sheet.mergedRanges?.find(range => sheetRangeContainsCell(range, row, column))
  const mergePrimary = (merge: CellRange): SheetSelectionCell | undefined => {
    const row = rows.nextVisible(merge.startRow, 1), column = columns.nextVisible(merge.startCol, 1)
    return row !== undefined && row <= merge.endRow && column !== undefined && column <= merge.endCol ? { row, column } : undefined
  }
  const result = (point: SheetSelectionCell, index: number): SheetSelectionNavigationResult => {
    const merge = mergedAt(point.row, point.column)
    return { range: merge ? { ...merge } : { startRow: point.row, endRow: point.row, startCol: point.column, endCol: point.column },
      primary: { ...point }, activeRangeIndex: index }
  }
  const within = (index: number, current?: SheetSelectionCell): SheetSelectionNavigationResult | undefined => {
    const range = selection.ranges[index]!
    const primaryStart = horizontal ? range.startCol : range.startRow, primaryEnd = horizontal ? range.endCol : range.endRow
    const secondaryStart = horizontal ? range.startRow : range.startCol, secondaryEnd = horizontal ? range.endRow : range.endCol
    const primaryEdge = step === 1 ? primaryStart : primaryEnd, secondaryEdge = step === 1 ? secondaryStart : secondaryEnd
    const insidePrimary = (value: number | undefined): value is number => value !== undefined && value >= primaryStart && value <= primaryEnd
    const insideSecondary = (value: number | undefined): value is number => value !== undefined && value >= secondaryStart && value <= secondaryEnd
    const edge = primaryAxis.nextVisible(primaryEdge, step)
    if (!insidePrimary(edge)) return undefined
    let secondary = current ? horizontal ? current.row : current.column : secondaryAxis.nextVisible(secondaryEdge, step)
    const currentMerge = current ? mergedAt(current.row, current.column) : undefined
    const currentPrimary = current ? horizontal ? current.column : current.row : undefined
    const currentBound = currentMerge
      ? horizontal ? step === 1 ? currentMerge.endCol : currentMerge.startCol : step === 1 ? currentMerge.endRow : currentMerge.startRow
      : currentPrimary
    let primary = currentBound === undefined ? edge : primaryAxis.nextVisible(currentBound + step, step)
    while (insideSecondary(secondary)) {
      let secondaryJump: number | undefined
      while (insidePrimary(primary)) {
        const point = horizontal ? { row: secondary, column: primary } : { row: primary, column: secondary }
        const merge = mergedAt(point.row, point.column)
        const representative = merge ? mergePrimary(merge) : undefined
        if (!merge || representative && point.row === representative.row && point.column === representative.column) return result(point, index)
        const mergePrimaryStart = horizontal ? merge.startCol : merge.startRow, mergePrimaryEnd = horizontal ? merge.endCol : merge.endRow
        const mergeSecondaryStart = horizontal ? merge.startRow : merge.startCol
        const representativePrimary = representative ? horizontal ? representative.column : representative.row : undefined
        const representativeSecondary = representative ? horizontal ? representative.row : representative.column : undefined
        if (step === -1 && representative && secondary === representativeSecondary && insidePrimary(representativePrimary)) return result(representative, index)
        if (mergePrimaryStart <= primaryStart && mergePrimaryEnd >= primaryEnd) {
          secondaryJump = step === 1 ? (horizontal ? merge.endRow : merge.endCol) + 1
            : representativeSecondary !== undefined && representativeSecondary < secondary ? representativeSecondary : mergeSecondaryStart - 1
          break
        }
        primary = primaryAxis.nextVisible(step === 1 ? mergePrimaryEnd + 1 : mergePrimaryStart - 1, step)
      }
      secondary = secondaryAxis.nextVisible(secondaryJump ?? secondary + step, step)
      primary = edge
    }
    return undefined
  }
  const next = within(selection.activeRangeIndex, selection.primary)
  if (next) return next
  for (let offset = 1; offset <= selection.ranges.length; offset++) {
    const index = (selection.activeRangeIndex + step * offset + selection.ranges.length) % selection.ranges.length
    const candidate = within(index)
    if (candidate) return candidate
  }
  return null
}

/** Shared keyboard plan. A range cycles within its selected cells; an isolated cell advances in the sheet. */
export function planSheetSelectionShortcut(state: SheetSelectionState, direction: SheetSelectionDirection, key: SheetSelectionShortcutKey,
  sheet: SheetSelectionNavigationSheet, tabStart?: SheetSelectionState, filteredRows: readonly number[] = []): SheetSelectionShortcutPlan | null {
  assertDirection(direction)
  if (key !== 'Enter' && key !== 'Tab' || key === 'Tab' && direction !== 1 && direction !== 3 || key === 'Enter' && direction !== 0 && direction !== 2) {
    throw new TypeError('选区移动按键与方向不一致。')
  }
  const selection = resolveVisibleSheetSelection(state, sheet, filteredRows)
  if (!selection.primary) return null
  const current = selection.primary, active = selection.ranges[selection.activeRangeIndex]!
  const merge = sheet.mergedRanges?.find(range => sheetRangeContainsCell(range, current.row, current.column))
  const single = { startRow: current.row, endRow: current.row, startCol: current.column, endCol: current.column }
  if (selection.ranges.length > 1 || !sameRange(active, single) && (!merge || !sameRange(active, merge))) {
    const next = nextSheetSelectionCell(selection, direction, sheet, filteredRows)
    return { selection: next ? { ranges: selection.ranges, activeRangeIndex: next.activeRangeIndex, primary: next.primary } : selection }
  }
  const origin = key === 'Enter' && tabStart ? resolveVisibleSheetSelection(tabStart, sheet, filteredRows) : selection
  const start = origin.primary ?? current
  const startMerge = sheet.mergedRanges?.find(range => sheetRangeContainsCell(range, start.row, start.column))
  const { rows, columns } = createSheetSelectionAxisIndexes(sheet, filteredRows)
  const horizontal = direction === 1 || direction === 3, step = direction === 0 || direction === 3 ? -1 : 1
  const bound = startMerge ? horizontal ? step === 1 ? startMerge.endCol : startMerge.startCol : step === 1 ? startMerge.endRow : startMerge.startRow
    : horizontal ? start.column : start.row
  const nextIndex = (horizontal ? columns : rows).nextVisible(bound + step, step)
  const remembered = key === 'Tab' ? tabStart ?? (direction === 1 ? cloneSheetSelection(selection) : undefined) : undefined
  if (nextIndex === undefined) return { selection, ...(remembered ? { tabStart: cloneSheetSelection(remembered) } : {}) }
  const point = horizontal ? { row: start.row, column: nextIndex } : { row: nextIndex, column: start.column }
  const targetMerge = sheet.mergedRanges?.find(range => sheetRangeContainsCell(range, point.row, point.column))
  if (targetMerge) {
    point.row = rows.nextVisible(targetMerge.startRow, 1) ?? point.row
    point.column = columns.nextVisible(targetMerge.startCol, 1) ?? point.column
  }
  const range = targetMerge ? { ...targetMerge, rangeType: 0 as const }
    : { startRow: point.row, endRow: point.row, startCol: point.column, endCol: point.column, rangeType: 0 as const }
  return { selection: normalizeSheetSelection([range], sheet, { activeRangeIndex: 0, primary: point }),
    ...(remembered ? { tabStart: cloneSheetSelection(remembered) } : {}) }
}

/** Move or extend selection with Arrow / Shift+Arrow / Ctrl+Arrow / Ctrl+Shift+Arrow.
 * Matches Univer 1.6.3 MoveSelectionCommand and ExpandSelectionCommand:
 * plain moves exit merged cells in one step, extend keeps `primary` fixed,
 * and `jumpGap` jumps across contiguous data runs and empty gaps. */
export function planSheetArrowSelection(state: SheetSelectionState, direction: SheetSelectionDirection,
  options: SheetArrowSelectionOptions, sheet: SheetArrowSelectionSheet, filteredRows: readonly number[] = []): SheetSelectionState | null {
  assertDirection(direction)
  const selection = resolveVisibleSheetSelection(state, sheet, filteredRows)
  if (!selection.primary) return null
  const { rows, columns } = createSheetSelectionAxisIndexes(sheet, filteredRows)
  const rowCount = sheet.rowCount ?? 1_048_576, columnCount = sheet.columnCount ?? 16_384
  const minRow = Math.max(0, options.minRow ?? 0), minColumn = Math.max(0, options.minColumn ?? 0)
  const horizontal = direction === SheetSelectionDirections.LEFT || direction === SheetSelectionDirections.RIGHT
  const step = direction === SheetSelectionDirections.UP || direction === SheetSelectionDirections.LEFT ? -1 : 1
  const axis = horizontal ? columns : rows
  const minBound = horizontal ? minColumn : minRow
  const maxBound = (horizontal ? columnCount : rowCount) - 1
  const single = (point: SheetSelectionCell): CellRange => ({ startRow: point.row, endRow: point.row, startCol: point.column, endCol: point.column })
  const mergedAt = (row: number, column: number) => sheet.mergedRanges?.find(range => sheetRangeContainsCell(range, row, column))
  const expandMerges = (input: CellRange): CellRange => {
    const result = { startRow: input.startRow, endRow: input.endRow, startCol: input.startCol, endCol: input.endCol }
    const merges = sheet.mergedRanges ?? []
    if (!merges.length) return result
    let changed = true
    while (changed) {
      changed = false
      for (const merge of merges) {
        const intersects = merge.startRow <= result.endRow && merge.endRow >= result.startRow
          && merge.startCol <= result.endCol && merge.endCol >= result.startCol
        if (!intersects) continue
        if (merge.startRow < result.startRow) { result.startRow = merge.startRow; changed = true }
        if (merge.endRow > result.endRow) { result.endRow = merge.endRow; changed = true }
        if (merge.startCol < result.startCol) { result.startCol = merge.startCol; changed = true }
        if (merge.endCol > result.endCol) { result.endCol = merge.endCol; changed = true }
      }
    }
    return result
  }
  const cellFilled = (row: number, column: number): boolean => {
    const merge = mergedAt(row, column)
    return merge ? Boolean(sheet.hasCellValue?.(merge.startRow, merge.startCol)) : Boolean(sheet.hasCellValue?.(row, column))
  }
  const nextVisibleClamped = (from: number, dir: 1 | -1, floor = minBound, ceil = maxBound): number | undefined => {
    if (dir === -1 ? from < floor : from > ceil) return undefined
    const next = axis.nextVisible(from, dir)
    if (next === undefined || next < floor || next > ceil) return undefined
    return next
  }
  const visibleMergeEdge = (row: number, column: number, dir: 1 | -1): number | undefined => {
    const merge = mergedAt(row, column)
    if (!merge) return undefined
    return horizontal ? dir === 1 ? merge.endCol : merge.startCol : dir === 1 ? merge.endRow : merge.startRow
  }
  const jumpGapIndex = (startIndex: number, fixedCoord: number, dir: 1 | -1, floor = minBound, ceil = maxBound): number => {
    const at = (index: number) => horizontal ? { row: fixedCoord, column: index } : { row: index, column: fixedCoord }
    const startPoint = at(startIndex)
    const currentFilled = cellFilled(startPoint.row, startPoint.column)
    const startEdge = visibleMergeEdge(startPoint.row, startPoint.column, dir) ?? startIndex
    const first = nextVisibleClamped(startEdge + dir, dir, floor, ceil)
    if (first === undefined) return startIndex
    const firstPoint = at(first)
    const firstFilled = cellFilled(firstPoint.row, firstPoint.column)
    if (currentFilled && firstFilled) {
      let last = first
      let cursor = first
      for (;;) {
        const cursorPoint = at(cursor)
        const edge = visibleMergeEdge(cursorPoint.row, cursorPoint.column, dir) ?? cursor
        const next = nextVisibleClamped(edge + dir, dir, floor, ceil)
        if (next === undefined) return last
        const nextPoint = at(next)
        if (!cellFilled(nextPoint.row, nextPoint.column)) return last
        last = next
        cursor = next
      }
    }
    let cursor = first
    for (;;) {
      const cursorPoint = at(cursor)
      if (cellFilled(cursorPoint.row, cursorPoint.column)) return cursor
      const edge = visibleMergeEdge(cursorPoint.row, cursorPoint.column, dir) ?? cursor
      const next = nextVisibleClamped(edge + dir, dir, floor, ceil)
      if (next === undefined) return cursor
      cursor = next
    }
  }
  const primary = selection.primary
  const primarySpan = mergedAt(primary.row, primary.column) ?? single(primary)
  const visibleTopLeft = (range: CellRange): SheetSelectionCell => ({
    row: rows.nextVisible(range.startRow, 1) ?? range.startRow,
    column: columns.nextVisible(range.startCol, 1) ?? range.startCol,
  })
  if (!options.extend) {
    const startEdge = horizontal
      ? step === 1 ? primarySpan.endCol : primarySpan.startCol
      : step === 1 ? primarySpan.endRow : primarySpan.startRow
    const fixedCoord = horizontal ? primary.row : primary.column
    const targetIndex = options.jumpGap
      ? jumpGapIndex(startEdge, fixedCoord, step)
      : nextVisibleClamped(startEdge + step, step)
    if (targetIndex === undefined || targetIndex === startEdge) return null
    const targetPoint = horizontal ? { row: primary.row, column: targetIndex } : { row: targetIndex, column: primary.column }
    const targetMerge = mergedAt(targetPoint.row, targetPoint.column)
    const nextPrimary = targetMerge ? visibleTopLeft(targetMerge) : targetPoint
    const nextRange = targetMerge ? { ...targetMerge, rangeType: 0 as const } : { ...single(targetPoint), rangeType: 0 as const }
    return normalizeSheetSelection([nextRange], sheet, { activeRangeIndex: 0, primary: nextPrimary })
  }
  const active = expandMerges(selection.ranges[selection.activeRangeIndex]!)
  const shrinking = direction === SheetSelectionDirections.DOWN ? active.startRow < primarySpan.startRow
    : direction === SheetSelectionDirections.UP ? active.endRow > primarySpan.endRow
      : direction === SheetSelectionDirections.RIGHT ? active.startCol < primarySpan.startCol
        : active.endCol > primarySpan.endCol
  const fixedCoord = horizontal ? primary.row : primary.column
  const nextRange: CellRange = { startRow: active.startRow, endRow: active.endRow, startCol: active.startCol, endCol: active.endCol }
  if (shrinking) {
    if (direction === SheetSelectionDirections.DOWN) {
      const target = options.jumpGap ? jumpGapIndex(active.startRow, fixedCoord, 1, minRow, primarySpan.startRow)
        : nextVisibleClamped(active.startRow + 1, 1, minRow, primarySpan.startRow)
      nextRange.startRow = Math.min(primarySpan.startRow, target ?? primarySpan.startRow)
    } else if (direction === SheetSelectionDirections.UP) {
      const target = options.jumpGap ? jumpGapIndex(active.endRow, fixedCoord, -1, primarySpan.endRow, rowCount - 1)
        : nextVisibleClamped(active.endRow - 1, -1, primarySpan.endRow, rowCount - 1)
      nextRange.endRow = Math.max(primarySpan.endRow, target ?? primarySpan.endRow)
    } else if (direction === SheetSelectionDirections.RIGHT) {
      const target = options.jumpGap ? jumpGapIndex(active.startCol, fixedCoord, 1, minColumn, primarySpan.startCol)
        : nextVisibleClamped(active.startCol + 1, 1, minColumn, primarySpan.startCol)
      nextRange.startCol = Math.min(primarySpan.startCol, target ?? primarySpan.startCol)
    } else {
      const target = options.jumpGap ? jumpGapIndex(active.endCol, fixedCoord, -1, primarySpan.endCol, columnCount - 1)
        : nextVisibleClamped(active.endCol - 1, -1, primarySpan.endCol, columnCount - 1)
      nextRange.endCol = Math.max(primarySpan.endCol, target ?? primarySpan.endCol)
    }
  } else if (direction === SheetSelectionDirections.DOWN) {
    const target = options.jumpGap ? jumpGapIndex(active.endRow, fixedCoord, 1) : nextVisibleClamped(active.endRow + 1, 1)
    if (target === undefined || target === active.endRow) return null
    nextRange.endRow = target
  } else if (direction === SheetSelectionDirections.UP) {
    const target = options.jumpGap ? jumpGapIndex(active.startRow, fixedCoord, -1) : nextVisibleClamped(active.startRow - 1, -1)
    if (target === undefined || target === active.startRow) return null
    nextRange.startRow = target
  } else if (direction === SheetSelectionDirections.RIGHT) {
    const target = options.jumpGap ? jumpGapIndex(active.endCol, fixedCoord, 1) : nextVisibleClamped(active.endCol + 1, 1)
    if (target === undefined || target === active.endCol) return null
    nextRange.endCol = target
  } else {
    const target = options.jumpGap ? jumpGapIndex(active.startCol, fixedCoord, -1) : nextVisibleClamped(active.startCol - 1, -1)
    if (target === undefined || target === active.startCol) return null
    nextRange.startCol = target
  }
  const expanded = expandMerges(nextRange)
  if (sameRange(expanded, active)) return null
  return normalizeSheetSelection([{ ...expanded, rangeType: 0 as const }], sheet, { activeRangeIndex: 0, primary })
}
