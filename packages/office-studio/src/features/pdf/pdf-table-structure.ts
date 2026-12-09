import { claimPdfRecordId, newPdfTableCellStyle, pdfTableSize, type PdfTableContent, type PdfTableRange } from './pdf-structured-content.ts'

export interface PdfTableCellPosition { readonly row: number; readonly column: number }

export function pdfTableIndex(table: PdfTableContent, row: number, column: number): number {
  if (!Number.isInteger(row) || !Number.isInteger(column) || row < 0 || row >= table.rowCount || column < 0 || column >= table.columnCount) {
    throw new RangeError('PDF table cell is outside the grid.')
  }
  return row * table.columnCount + column
}

export function pdfTableRangeAtCell(table: PdfTableContent, { row, column }: PdfTableCellPosition): PdfTableRange {
  pdfTableIndex(table, row, column)
  return table.merges.find(merge => row >= merge.top && row <= merge.bottom && column >= merge.left && column <= merge.right)
    ?? { top: row, left: column, bottom: row, right: column }
}

/**
 * Plans row-major Tab navigation without publishing content or selection.
 * Mirrors Univer Docs doc.table.tab-in-table: forward from the last cell adds
 * one row, while backward from the first cell keeps the current selection.
 * Covered cells are retained in the model but are not editing destinations.
 */
export function navigatePdfTableCell(table: PdfTableContent, position: PdfTableCellPosition,
  direction: 'forward' | 'backward'): { table: PdfTableContent; cell: PdfTableCellPosition } {
  if (direction !== 'forward' && direction !== 'backward') throw new RangeError('Invalid PDF table navigation direction.')
  const anchor = pdfTableRangeAtCell(table, position)
  const step = direction === 'forward' ? 1 : -1
  const covered = new Uint8Array(table.cells.length)
  for (const merge of table.merges) {
    for (let row = merge.top; row <= merge.bottom; row++) {
      const start = row * table.columnCount + merge.left + (row === merge.top ? 1 : 0)
      covered.fill(1, start, row * table.columnCount + merge.right + 1)
    }
  }
  for (let index = anchor.top * table.columnCount + anchor.left + step; index >= 0 && index < table.cells.length; index += step) {
    if (!covered[index]) return { table, cell: { row: Math.floor(index / table.columnCount), column: index % table.columnCount } }
  }
  if (direction === 'backward') return { table, cell: { row: anchor.top, column: anchor.left } }
  return { table: changePdfTableAxis(table, 'row', table.rowCount, 'insert'), cell: { row: table.rowCount, column: 0 } }
}

function remapTable(table: PdfTableContent, rows: readonly (number | null)[], columns: readonly (number | null)[]): PdfTableContent {
  pdfTableSize(rows.length, columns.length)
  const ids = new Set(table.cells.map(cell => cell.id))
  const cells = rows.flatMap(row => columns.map(column => {
    if (row !== null && column !== null) return table.cells[row * table.columnCount + column]!
    return { id: claimPdfRecordId('cell', ids), text: '', style: newPdfTableCellStyle() }
  }))
  const rowMap = new Map(rows.map((row, index) => [row, index])), columnMap = new Map(columns.map((column, index) => [column, index]))
  const merges = table.merges.flatMap(merge => {
    const survivingRows = new Array(merge.bottom - merge.top + 1).fill(0).map((_, index) => rowMap.get(merge.top + index)).filter(index => index !== undefined)
    const survivingColumns = new Array(merge.right - merge.left + 1).fill(0).map((_, index) => columnMap.get(merge.left + index)).filter(index => index !== undefined)
    if (!survivingRows.length || !survivingColumns.length) return []
    const top = survivingRows[0]!, bottom = survivingRows[survivingRows.length - 1]!
    const left = survivingColumns[0]!, right = survivingColumns[survivingColumns.length - 1]!
    return top === bottom && left === right ? [] : [{ top, left, bottom, right }]
  })
  return { ...table, rowCount: rows.length, columnCount: columns.length, cells, merges,
    rowSizes: remapSizes(table.rowSizes, rows), columnSizes: remapSizes(table.columnSizes, columns) }
}

function remapSizes(sizes: readonly number[], indices: readonly (number | null)[]): number[] {
  const typical = sizes.reduce((total, size) => total + size, 0) / sizes.length
  return indices.map(index => index === null ? typical : sizes[index]!)
}

export function resizePdfTable(table: PdfTableContent, rowCount: number, columnCount: number): PdfTableContent {
  pdfTableSize(rowCount, columnCount)
  if (table.rowCount === rowCount && table.columnCount === columnCount) return table
  return remapTable(table, Array.from({ length: rowCount }, (_, index) => index < table.rowCount ? index : null),
    Array.from({ length: columnCount }, (_, index) => index < table.columnCount ? index : null))
}

export function changePdfTableAxis(table: PdfTableContent, axis: 'row' | 'column', index: number, action: 'insert' | 'remove'): PdfTableContent {
  if (axis !== 'row' && axis !== 'column' || action !== 'insert' && action !== 'remove') throw new RangeError('Invalid PDF table row or column edit.')
  const length = axis === 'row' ? table.rowCount : table.columnCount
  if (!Number.isInteger(index) || index < 0 || index > length || action === 'remove' && (index === length || length === 1)) {
    throw new RangeError('Invalid PDF table row or column edit.')
  }
  const rows = Array.from({ length: table.rowCount }, (_, index): number | null => index)
  const columns = Array.from({ length: table.columnCount }, (_, index): number | null => index)
  const indices = axis === 'row' ? rows : columns
  if (action === 'insert') indices.splice(index, 0, null)
  else indices.splice(index, 1)
  return remapTable(table, rows, columns)
}

function intersects(a: PdfTableRange, b: PdfTableRange): boolean {
  return a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right
}

export function mergePdfTableCells(table: PdfTableContent, range: PdfTableRange): PdfTableContent {
  pdfTableIndex(table, range.top, range.left)
  pdfTableIndex(table, range.bottom, range.right)
  if (range.top > range.bottom || range.left > range.right || range.top === range.bottom && range.left === range.right) throw new RangeError('Select multiple cells to merge.')
  const merges = table.merges.filter(merge => {
    if (!intersects(merge, range)) return true
    if (merge.top < range.top || merge.left < range.left || merge.bottom > range.bottom || merge.right > range.right) {
      throw new RangeError('Select the entire merged PDF table cell.')
    }
    return false
  })
  return { ...table, merges: [...merges, range] }
}

export function splitPdfTableCell(table: PdfTableContent, row: number, column: number): PdfTableContent {
  pdfTableIndex(table, row, column)
  const cell = { top: row, bottom: row, left: column, right: column }
  const merges = table.merges.filter(merge => !intersects(merge, cell))
  return merges.length === table.merges.length ? table : { ...table, merges }
}

export function pdfTableCellAtOffset(sizes: readonly number[], fraction: number): number {
  const target = fraction * sizes.reduce((total, size) => total + size, 0)
  let boundary = 0
  for (let index = 0; index < sizes.length; index++) {
    boundary += sizes[index]!
    if (target < boundary) return index
  }
  return sizes.length - 1
}

export function pdfTableAxisSize(sizes: readonly number[], index: number, extent: number): number {
  return sizes[index]! / sizes.reduce((total, size) => total + size, 0) * extent
}

export function setPdfTableAxisSize(sizes: readonly number[], index: number, size: number, extent: number): { sizes: number[]; extent: number } {
  if (!Number.isFinite(size) || size <= 0 || size > 14_400 || !Number.isFinite(extent) || extent <= 0
    || !Number.isInteger(index) || index < 0 || index >= sizes.length) {
    throw new RangeError('Invalid PDF table dimension.')
  }
  const total = sizes.reduce((sum, value) => sum + value, 0)
  const physical = sizes.map((value, entry) => entry === index ? size : value / total * extent)
  const shortest = Math.min(...physical), longest = Math.max(...physical)
  if (longest / shortest > 14_400 / .001) throw new RangeError('PDF table track sizes exceed the representable range.')
  const scale = shortest < .001 ? .001 / shortest : longest > 14_400 ? 14_400 / longest : 1
  return { extent: physical.reduce((sum, value) => sum + value, 0), sizes: physical.map(value => Math.max(.001, Math.min(14_400, value * scale))) }
}
