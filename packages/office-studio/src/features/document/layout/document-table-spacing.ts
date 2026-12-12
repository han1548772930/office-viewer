import type { DocumentTableBorder, DocumentTableBorderSide, DocumentTableCellMargin } from '../model/document-model'
import type { DocumentTableGrid, DocumentTableGridCell } from '../model/document-table-grid'
import { resolveDocumentTableGridWidths, authoredCellBorder, documentTableBorderDefaults, documentTableCellMargin, documentTableRowSpacing } from '../model/document-table-style'

export type DocumentTableFrame = Partial<Record<DocumentTableBorderSide, DocumentTableBorder>>
export interface DocumentTableRowBox {
  spacing?: number
  boundaryTop: number; boundaryBottom: number
  top: number; bottom: number; topWidth: number; bottomWidth: number
  frame?: DocumentTableFrame
}
export interface DocumentTableCellBox {
  margin: DocumentTableCellMargin
  spacingInsets?: DocumentTableCellMargin
}

export function documentTableInkWidth(border?: DocumentTableBorder): number {
  return !border || border.color === 'transparent' ? 0 : Math.max(0, border.width)
}

export function documentTableFrameCandidate(frame: DocumentTableFrame, side: DocumentTableBorderSide, border?: DocumentTableBorder): void {
  if (border && documentTableInkWidth(border) > documentTableInkWidth(frame[side])) frame[side] = { ...border }
}

/** Aggregate once in source coordinates. Repeated headers use the same row
 * statistics as their originals, even when another column wraps first. */
export function documentTableRowBoxes(grid: DocumentTableGrid, traditional: boolean): DocumentTableRowBox[] | undefined {
  const spaced = grid.rows.some((_, index) => documentTableRowSpacing(grid.table, index) !== undefined)
  if (!spaced && !traditional) return
  return grid.rows.map((owners, index) => {
    const defaults = documentTableBorderDefaults(grid.table, index)
    const frame: DocumentTableFrame | undefined = spaced ? {} : undefined
    const row: DocumentTableRowBox = { spacing: documentTableRowSpacing(grid.table, index), boundaryTop: 0, boundaryBottom: 0, top: 0, bottom: 0, topWidth: 0, bottomWidth: 0, frame }
    for (const owner of owners) {
      const margin = documentTableCellMargin(grid.table, owner.cell, index)
      const top = owner.row === index ? authoredCellBorder(grid, owner, 'top') : defaults?.insideHorizontal
      const bottom = owner.row + owner.rowSpan === index + 1
        ? owner.cell.style.borders?.bottom ?? (index === grid.rowCount - 1 ? defaults?.bottom : defaults?.insideHorizontal) : defaults?.insideHorizontal
      row.top = Math.max(row.top, margin.top)
      row.bottom = Math.max(row.bottom, margin.bottom)
      row.topWidth = Math.max(row.topWidth, documentTableInkWidth(top))
      row.bottomWidth = Math.max(row.bottomWidth, documentTableInkWidth(bottom))
      const boundaryTop = owner.cell.style.borders?.top ?? (top ? defaults?.top ?? (index === 0 ? top : undefined) : undefined)
      const boundaryBottom = owner.cell.style.borders?.bottom ?? (bottom ? defaults?.bottom ?? (index === grid.rowCount - 1 ? bottom : undefined) : undefined)
      row.boundaryTop = Math.max(row.boundaryTop, documentTableInkWidth(boundaryTop))
      row.boundaryBottom = Math.max(row.boundaryBottom, documentTableInkWidth(boundaryBottom))
      if (frame) {
        documentTableFrameCandidate(frame, 'top', defaults?.top ?? top)
        documentTableFrameCandidate(frame, 'bottom', defaults?.bottom ?? bottom)
        if (owner.column === 0) documentTableFrameCandidate(frame, 'left', defaults?.left ?? owner.cell.style.borders?.left)
        if (owner.column + owner.colSpan === grid.columnCount) documentTableFrameCandidate(frame, 'right', defaults?.right ?? owner.cell.style.borders?.right)
      }
    }
    return row
  })
}

function verticalInset(rows: DocumentTableRowBox[], index: number, side: 'top' | 'bottom'): number {
  const row = rows[index]!, upper = side === 'top', edge = upper ? row.topWidth : row.bottomWidth
  if (row.spacing !== undefined) return row[side] + row.spacing + edge
  const adjacent = upper ? rows[index - 1]?.bottomWidth : rows[index + 1]?.topWidth
  return row[side] + Math.max(edge, adjacent ?? 0) / 2
}

/** Keep outer gaps out of the source cursor and of the row resize metric. */
export function documentTableOuterGap(row: DocumentTableRowBox | undefined, side: 'top' | 'bottom',
  traditional: boolean, split: boolean): number {
  if (!row) return 0
  const width = side === 'top' ? row.boundaryTop : row.boundaryBottom
  if (row.spacing === undefined) return traditional ? width / 2 : 0
  return width + (traditional && split ? 0 : row.spacing)
}

/** Outer strokes straddle the two grid boundaries. Reserve the outer
 * half in the table rectangle without changing the stored column widths. */
export function documentTableGridInsets(rows?: readonly DocumentTableRowBox[]) {
  let left = 0, right = 0
  if (rows?.[0]?.frame) for (const row of rows) {
    left = Math.max(left, documentTableInkWidth(row.frame?.left) / 2)
    right = Math.max(right, documentTableInkWidth(row.frame?.right) / 2)
  }
  return { left, right }
}

/** The row command stores a content height. A drag on an automatic row
 * creates a minimum, while an exact row only adds the separated edge band. */
export function documentTableRowHeightInset(rows: DocumentTableRowBox[] | undefined, index: number,
  exact: boolean, traditional: boolean): number {
  const row = rows?.[index]
  if (!rows || !row) return 0
  if (exact) return row.spacing === undefined ? 0 : row.spacing * 2 + row.topWidth + row.bottomWidth
  return traditional || row.spacing !== undefined ? verticalInset(rows, index, 'top') + verticalInset(rows, index, 'bottom') : 0
}

/** Intrinsic widths use the uncompressed horizontal margins. Fixed widths
 * reserve one unit of editable space before positioning the text and controls. */
export function documentTableCellBox(grid: DocumentTableGrid, owner: DocumentTableGridCell,
  width = Number.POSITIVE_INFINITY, rows?: DocumentTableRowBox[], traditional = false): DocumentTableCellBox {
  const margin = documentTableCellMargin(grid.table, owner.cell, owner.row)
  const spacing = documentTableRowSpacing(grid.table, owner.row), last = owner.row + owner.rowSpan - 1
  let spacingInsets: DocumentTableCellMargin | undefined
  if (spacing !== undefined) {
    const ink = (side: DocumentTableBorderSide) => documentTableInkWidth(authoredCellBorder(grid, owner, side))
    const left = ink('left'), right = ink('right')
    spacingInsets = {
      left: spacing * (owner.column === 0 ? 2 : 1) + left / 2,
      right: spacing * (owner.column + owner.colSpan === grid.columnCount ? 2 : 1) + right / 2,
      top: spacing + ink('top') / 2 + ((rows?.[owner.row]?.top ?? margin.top) - margin.top),
      bottom: (documentTableRowSpacing(grid.table, last) ?? 0) + ink('bottom') / 2,
    }
    margin.left += spacingInsets.left + left / 2
    margin.right += spacingInsets.right + right / 2
  }
  if (rows && (traditional || spacing !== undefined)) {
    margin.top = verticalInset(rows, owner.row, 'top')
    margin.bottom = verticalInset(rows, last, 'bottom')
  }
  const total = margin.left + margin.right
  if (total >= width && total > 0) {
    const available = Math.max(0, width - 1)
    margin.left = available * (margin.left / total)
    margin.right = available - margin.left
  }
  return { margin, spacingInsets }
}

/** Native preferred width is the frame width. The grid owns only the space between the outer half borders. */
export function documentTableProjectedColumns(grid: DocumentTableGrid, available: number,
  rows = documentTableRowBoxes(grid, false)): number[] {
  const { left, right } = documentTableGridInsets(rows)
  return resolveDocumentTableGridWidths(grid, available, left + right)
}
