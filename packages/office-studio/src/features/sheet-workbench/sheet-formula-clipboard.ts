import type { SpreadsheetCell } from '../../domain/model.ts'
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
  const footprint = readFormulaSpill(anchor)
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
