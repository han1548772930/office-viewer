import type { SpreadsheetCell } from '../../domain/model.ts'
import { readFixedFormulaSize, readUnresolvedFormulaArraySize } from '../formula/formula-fixed-array.ts'
import { formulaSpillRangesIntersect } from '../formula/formula-spill.ts'
import type { SheetClipboardTargetGeometry } from './sheet-clipboard-target.ts'
import { readFormulaSpill, readFormulaSpillOwner, type FormulaSpillOwner } from '../formula/formula-spill.ts'
import type { SheetClipboardSnapshot } from './sheet-clipboard-types.ts'

export interface SheetClipboardSpillProjection {
  sourceSpillAnchorIncluded?: boolean
  copiedSpillOwner?: FormulaSpillOwner
}

/** A cached child may remain calculated only when its source anchor is copied into this exact tile. */
export function sheetClipboardSpillProjection(
  snapshot: SheetClipboardSnapshot, targetRows: readonly number[], targetColumns: readonly number[],
  rowIndex: number, columnIndex: number, targetSheetId: string, sourceSheetId = snapshot.source?.sheetId,
  sourceRowIndex = rowIndex % snapshot.rows.length, sourceColumnIndex = columnIndex % snapshot.columns.length,
): SheetClipboardSpillProjection {
  const child = snapshot.cells[`${sourceRowIndex}:${sourceColumnIndex}`]
  const owner = readFormulaSpillOwner(child)
  if (!owner || owner.sheetId !== sourceSheetId
    || owner.row + owner.rowOffset !== snapshot.rows[sourceRowIndex]
    || owner.column + owner.columnOffset !== snapshot.columns[sourceColumnIndex]) return {}
  const anchorRowIndex = snapshot.rows.indexOf(owner.row), anchorColumnIndex = snapshot.columns.indexOf(owner.column)
  if (anchorRowIndex < 0 || anchorColumnIndex < 0) return {}
  const anchor: SpreadsheetCell | undefined = snapshot.cells[`${anchorRowIndex}:${anchorColumnIndex}`]
  const footprint = readFixedFormulaSize(anchor) ?? readFormulaSpill(anchor)
  if (!anchor?.formula || !footprint || owner.rowOffset >= footprint.rows || owner.columnOffset >= footprint.columns) return {}
  const targetRowIndex = rowIndex - sourceRowIndex + anchorRowIndex
  const targetColumnIndex = columnIndex - sourceColumnIndex + anchorColumnIndex
  const row = targetRows[targetRowIndex], column = targetColumns[targetColumnIndex]
  if (row === undefined || column === undefined) return {}
  // Filtered/compressed coordinates cannot be reused as a spill grid. Let the copied anchor regenerate them.
  if (row + owner.rowOffset !== targetRows[rowIndex] || column + owner.columnOffset !== targetColumns[columnIndex]) {
    return { sourceSpillAnchorIncluded: true }
  }
  return { sourceSpillAnchorIncluded: true, copiedSpillOwner: { ...owner, sheetId: targetSheetId, row, column } }
}

/** The complete source and each destination tile must preserve the physical CSE footprint. */
export function assertFixedFormulaClipboardProjection(snapshot: SheetClipboardSnapshot, geometry: SheetClipboardTargetGeometry): void {
  const { rows, columns } = geometry
  for (const anchor of Object.values(snapshot.cells)) {
    const size = readFixedFormulaSize(anchor) ?? readUnresolvedFormulaArraySize(anchor)
    if (!size) continue
    const finalRow = anchor.row + size.rows - 1, finalCol = anchor.col + size.columns - 1
    if (finalRow >= snapshot.rows.length || finalCol >= snapshot.columns.length
      || snapshot.rows[finalRow]! - snapshot.rows[anchor.row]! !== size.rows - 1
      || snapshot.columns[finalCol]! - snapshot.columns[anchor.col]! !== size.columns - 1) throw new RangeError('剪贴板没有包含完整的固定数组。')
    if (geometry.contentOnlyMerge) throw new RangeError('不能把固定数组粘贴到合并单元格。')
    for (let top = 0; top < rows.length; top += snapshot.rows.length) for (let left = 0; left < columns.length; left += snapshot.columns.length) {
      const startRow = rows[top + anchor.row], startCol = columns[left + anchor.col], endRow = rows[top + finalRow], endCol = columns[left + finalCol]
      if (startRow === undefined || endRow === undefined || startCol === undefined || endCol === undefined
        || endRow - startRow !== size.rows - 1 || endCol - startCol !== size.columns - 1) throw new RangeError('目标筛选行或选区边界会拆开固定数组。')
      if (geometry.merges.some(merge => formulaSpillRangesIntersect(merge, { startRow, endRow, startCol, endCol }))) {
        throw new RangeError('固定数组不能与粘贴的合并区域重叠。')
      }
    }
  }
}
