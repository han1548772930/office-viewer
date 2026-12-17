import { activeSpillAnchor, blockedSpillAt, dynamicArrayRange, fixedArrayAt, spillAuthorContent as authorContent } from './sheet-fixed-array-index.ts'
import type { CellRange } from '../../domain/model.ts'
import { indexFixedFormulaRanges, protectedFormulaArrayRange } from '../formula/formula-fixed-array.ts'
import { formulaSpillRange, formulaSpillRangesIntersect, readFormulaSpill, readFormulaSpillOwner, type FormulaSpillOwner } from '../formula/formula-spill.ts'
import { cellKey, parseCellKey } from '../../services/excelViewAdapter.ts'
import { SheetAxes, SheetAxisEditKinds, sheetAxisEditSegments, sheetAxisMaximum, type SheetAxisEdit } from '../../domain/sheet-axis-structure.ts'
import type { SheetCellShiftEdit } from '../../domain/sheet-cell-shift.ts'

import { sheetCommandRangeIndexAt } from './sheet-range-command.ts'

interface SpillCell { value?: unknown; image?: unknown; richText?: unknown; formula?: string | null; metadata?: Record<string, unknown> | null; row?: number; col?: number }
type FormulaViewSheet = { id: string; cells: Record<string, SpillCell> }
type SpillSheet = FormulaViewSheet
// Model cells carry coordinates; workbench cells use A1 keys. Both enforce the
// array-edit restriction in sdkjs/cell/view/WorksheetView.js (9d2138866d92).
function position(cell: SpillCell, key: string): { row: number; col: number } | undefined {
  return cell.row !== undefined && cell.col !== undefined ? { row: cell.row, col: cell.col } : parseCellKey(key) ?? undefined
}
const contains = (range: CellRange, row: number, column: number) => row >= range.startRow && row <= range.endRow && column >= range.startCol && column <= range.endCol
const modelKey = (row: number, col: number): string => `${row}:${col}`
function activeOwner(sheet: FormulaViewSheet, cell: SpillCell, address: string): FormulaSpillOwner | undefined {
  const owner = readFormulaSpillOwner(cell)
  if (!owner || owner.sheetId !== sheet.id) return undefined
  const anchor = sheet.cells[modelKey(owner.row, owner.column)] ?? sheet.cells[cellKey(owner.row, owner.column)]
  const location = position(cell, address)
  if (!location || !anchor || !activeSpillAnchor(anchor) || owner.row + owner.rowOffset !== location.row
    || owner.column + owner.columnOffset !== location.col || location.row >= 1_048_576 || location.col >= 16_384) return
  const fixed = protectedFormulaArrayRange(anchor, owner.row, owner.column)
  const range = fixed ?? dynamicArrayRange(anchor, owner.row, owner.column)
  if (range ? !contains(range, location.row, location.col) : readFormulaSpill(anchor)) return
  return owner
}

/** A cached dynamic rectangle can outlive a write from another client. A physical
 * author blocker means the source must recalculate before it can own that area.
 * Native CSE and unresolved arrays retain their explicit file reservation. */
function blockedDynamicAnchors(sheet: SpillSheet, targets?: readonly CellRange[]): Set<string> {
  const candidates: CellRange[] = [], blocked = new Set<string>()
  for (const key in sheet.cells) {
    const cell = sheet.cells[key]!
    if (!cell.formula || !cell.metadata?.formulaSpill) continue
    const at = position(cell, key)
    if (!at || protectedFormulaArrayRange(cell, at.row, at.col)) continue
    const range = dynamicArrayRange(cell, at.row, at.col)
    if (range && (!targets || targets.some(target => formulaSpillRangesIntersect(range, target)))) candidates.push(range)
  }
  if (!candidates.length) return blocked
  let index: ReturnType<typeof indexFixedFormulaRanges>
  try { index = indexFixedFormulaRanges(candidates) }
  catch (error) {
    if (error instanceof RangeError) return blocked // Ambiguous owners must stay protected.
    throw error
  }
  for (const key in sheet.cells) {
    const cell = sheet.cells[key]!
    if (!authorContent(cell)) continue
    const at = position(cell, key)
    if (!at) continue
    const id = sheetCommandRangeIndexAt(index, at.row, at.col)
    if (id === undefined) continue
    const source = candidates[id]!
    if (source.startRow !== at.row || source.startCol !== at.col) blocked.add(modelKey(source.startRow, source.startCol))
  }
  return blocked
}

/** Fixed arrays may be removed or moved as a whole, including unmaterialized child cells. */
function fixedArrayConflict(sheet: SpillSheet, ranges: readonly CellRange[]): CellRange | undefined {
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const location = position(cell, key)
    if (!location) continue
    const fixed = protectedFormulaArrayRange(cell, location.row, location.col)
    if (!fixed) continue
    const edits = ranges.filter(range => formulaSpillRangesIntersect(fixed, range))
    if (!edits.length || edits.some(range => contains(range, fixed.startRow, fixed.startCol) && contains(range, fixed.endRow, fixed.endCol))) continue
    // Range API writes sometimes supply disjoint row strips. Cover the rectangle
    // by row bands, without iterating over the fixed array's individual cells.
    const bands = [...new Set([fixed.startRow, ...edits.flatMap(range => [Math.max(range.startRow, fixed.startRow), range.endRow + 1])])]
      .filter(row => row <= fixed.endRow)
    const sorted = edits.sort((a, b) => a.startCol - b.startCol)
    if (bands.some(row => {
      let column = fixed.startCol
      for (const edit of sorted) {
        if (row < edit.startRow || row > edit.endRow || edit.endCol < column) continue
        if (edit.startCol > column) return true
        column = edit.endCol + 1
        if (column > fixed.endCol) return false
      }
      return true
    })) return fixed
  }
  return undefined
}

/** Cell formats are independent author data. This guard is only for content writes/clears, never style updates. */
export function formulaSpillContentConflict(sheet: SpillSheet, ranges: readonly CellRange[]): FormulaSpillOwner | undefined {
  const blocked = blockedDynamicAnchors(sheet, ranges)
  for (const [key, cell] of Object.entries(sheet.cells)) {
    // A sparse result may carry only the anchor. Intersect the cached footprint
    // without visiting every output coordinate, including on headless commands.
    if (cell.formula && cell.metadata?.formulaSpill) {
      const location = position(cell, key)
      const spill = location && !protectedFormulaArrayRange(cell, location.row, location.col)
        ? dynamicArrayRange(cell, location.row, location.col) : undefined
      if (spill && !blocked.has(modelKey(spill.startRow, spill.startCol)) && !ranges.some(range => contains(range, spill.startRow, spill.startCol))) {
        const hit = ranges.find(range => formulaSpillRangesIntersect(spill, range))
        if (hit) return { version: 1, sheetId: sheet.id, row: spill.startRow, column: spill.startCol,
          rowOffset: Math.max(hit.startRow - spill.startRow, 0), columnOffset: Math.max(hit.startCol - spill.startCol, 0) }
      }
    }
    const owner = activeOwner(sheet, cell, key)
    if (!owner || blocked.has(modelKey(owner.row, owner.column)) || !ranges.some(range => contains(range, owner.row + owner.rowOffset, owner.column + owner.columnOffset))) continue
    // Replacing/removing the anchor releases its entire calculated footprint in the next recalculation.
    if (!ranges.some(range => contains(range, owner.row, owner.column))) return owner
  }
  return undefined
}
export function assertFormulaSpillContentEdit(sheet: SpillSheet, ranges: readonly CellRange[]): void {
  const fixed = fixedArrayConflict(sheet, ranges)
  if (fixed) throw new Error(`无法修改数组公式的一部分，请选择 ${cellKey(fixed.startRow, fixed.startCol)} 所在的整个数组。`)
  const owner = formulaSpillContentConflict(sheet, ranges)
  if (owner) throw new Error(`无法修改动态数组的一部分，请编辑 ${cellKey(owner.row, owner.column)} 中的源公式。`)
}
/** Resolve the active A1 address directly. Painting must never enumerate all formula cells. */
function activeArrayFormula(sheet: FormulaViewSheet, key: string): { key: string; range?: CellRange } | undefined {
  const cell = sheet.cells[key]
  const selected = parseCellKey(key)
  if (!selected || selected.row >= 1_048_576 || selected.col >= 16_384) return
  // A moved or recalculated array can cover a cell still carrying an obsolete
  // derived marker. Only a live owner can supersede the new layout index.
  const owner = cell && activeOwner(sheet, cell, key)
  const indexed = !cell?.formula ? fixedArrayAt(sheet.cells, selected.row, selected.col) : undefined
  if (owner && indexed && (owner.row !== indexed.startRow || owner.column !== indexed.startCol)) return
  const row = owner?.row ?? indexed?.startRow ?? selected.row, column = owner?.column ?? indexed?.startCol ?? selected.col
  const anchorKey = owner || indexed ? cellKey(row, column) : key
  const anchor = sheet.cells[anchorKey]
  if (!anchor || !activeSpillAnchor(anchor)) return
  const spill = readFormulaSpill(anchor)
  const fixed = protectedFormulaArrayRange(anchor, row, column)
  const range = fixed ?? (spill && formulaSpillRange({ row, column }, spill))
  if (!fixed && range && blockedSpillAt(sheet.cells, row, column, range)) return
  // Avoid a sheet scan on selection. A local author value wins even if a
  // remote edit arrived after the last layout published its cached index.
  if (indexed && !fixed && authorContent(cell)) return
  if (indexed && (!range || range.endRow !== indexed.endRow || range.endCol !== indexed.endCol)) return
  // Older calculated views can carry owner links without a cached footprint.
  if (!range) return owner ? { key: anchorKey } : undefined
  if (range.endRow >= 1_048_576 || range.endCol >= 16_384 || !contains(range, selected.row, selected.col)
    || range.startRow === range.endRow && range.startCol === range.endCol) return
  return { key: anchorKey, range }
}
export function activeArrayFormulaRange(sheet: FormulaViewSheet, key: string): CellRange | undefined {
  return activeArrayFormula(sheet, key)?.range
}
export function formulaSpillEditorKey(sheet: FormulaViewSheet, key: string): string {
  return activeArrayFormula(sheet, key)?.key ?? key
}

/** Cached dimensions belong to formula anchors; obsolete owners never restrict author edits. */
export function sheetFormulaSpillRanges(sheet: SpillSheet): CellRange[] {
  const blocked = blockedDynamicAnchors(sheet)
  const ranges = new Map<string, CellRange>()
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const location = position(cell, key)
    if (!location) continue
    if (cell.formula) {
      const footprint = dynamicArrayRange(cell, location.row, location.col)
      const fixed = protectedFormulaArrayRange(cell, location.row, location.col)
      if (fixed) ranges.set(modelKey(location.row, location.col), fixed)
      else if (footprint && !blocked.has(modelKey(location.row, location.col))) {
        ranges.set(modelKey(location.row, location.col), footprint)
      }
    }
    const owner = activeOwner(sheet, cell, key)
    if (!owner || blocked.has(modelKey(owner.row, owner.column))) continue
    const anchorKey = modelKey(owner.row, owner.column), previous = ranges.get(anchorKey)
    ranges.set(anchorKey, { startRow: owner.row, startCol: owner.column,
      endRow: Math.max(previous?.endRow ?? owner.row, owner.row + owner.rowOffset),
      endCol: Math.max(previous?.endCol ?? owner.column, owner.column + owner.columnOffset) })
  }
  return [...ranges.values()]
}

export function assertFormulaSpillMerge(sheet: SpillSheet, ranges: readonly CellRange[]): void {
  const conflict = sheetFormulaSpillRanges(sheet).find(spill => ranges.some(range => formulaSpillRangesIntersect(spill, range)))
  if (conflict) throw new Error(`无法合并数组公式中的单元格，请先修改 ${cellKey(conflict.startRow, conflict.startCol)} 中的源公式。`)
}

/** An axis edit must translate or remove a calculated footprint as a whole. Copy sources can be partial static values. */
export function assertFormulaSpillAxisEdit(sheet: SpillSheet, edit: SheetAxisEdit): void {
  const segments = sheetAxisEditSegments(edit)
  for (const spill of sheetFormulaSpillRanges(sheet)) {
    const start = edit.axis === SheetAxes.Row ? spill.startRow : spill.startCol
    const end = edit.axis === SheetAxes.Row ? spill.endRow : spill.endCol
    let covered = 0
    const offsets = new Set<number>()
    for (const segment of segments) {
      const length = Math.min(end, segment.end) - Math.max(start, segment.start) + 1
      if (length <= 0) continue
      if (Math.min(end, segment.end) + segment.offset >= sheetAxisMaximum(edit.axis)) {
        throw new Error(`行列操作会将 ${cellKey(spill.startRow, spill.startCol)} 中的数组公式移出工作表。`)
      }
      covered += length; offsets.add(segment.offset)
    }
    if (covered !== 0 && (covered !== end - start + 1 || offsets.size !== 1)) {
      throw new Error(`行列操作会拆开 ${cellKey(spill.startRow, spill.startCol)} 中的数组公式，请选择完整数组或数组边界。`)
    }
  }
}

export function assertFormulaSpillCellShift(sheet: SpillSheet, edit: SheetCellShiftEdit): void {
  for (const spill of sheetFormulaSpillRanges(sheet)) {
    const start = edit.axis === SheetAxes.Row ? spill.startRow : spill.startCol
    const end = edit.axis === SheetAxes.Row ? spill.endRow : spill.endCol
    const bandStart = edit.axis === SheetAxes.Row ? spill.startCol : spill.startRow
    const bandEnd = edit.axis === SheetAxes.Row ? spill.endCol : spill.endRow
    if (end < edit.start || bandEnd < edit.bandStart || bandStart > edit.bandEnd) continue
    const wholeBand = bandStart >= edit.bandStart && bandEnd <= edit.bandEnd
    if (wholeBand && edit.kind === SheetAxisEditKinds.Insert && start >= edit.start && end + edit.count >= sheetAxisMaximum(edit.axis)) {
      throw new Error(`单元格移位会将 ${cellKey(spill.startRow, spill.startCol)} 中的数组公式移出工作表。`)
    }
    const deleted = edit.kind === SheetAxisEditKinds.Delete && start >= edit.start && end < edit.start + edit.count
    const translated = start >= edit.start + (edit.kind === SheetAxisEditKinds.Delete ? edit.count : 0)
    if (!wholeBand || !deleted && !translated) {
      throw new Error(`单元格移位会拆开 ${cellKey(spill.startRow, spill.startCol)} 中的数组公式，请选择完整数组或数组边界。`)
    }
  }
}
