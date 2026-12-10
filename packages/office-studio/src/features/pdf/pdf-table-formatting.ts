import type { PdfTableCellStyle, PdfTableContent } from './pdf-structured-content.ts'
import { normalizePdfStructuredContent } from './pdf-structured-content.ts'
import { pdfTableRangeAtCell } from './pdf-table-structure.ts'

/** The active merged cell owns appearance; covered cells keep their original overrides. */
export function formatPdfTableCell(body: PdfTableContent, id: string, style: PdfTableCellStyle): PdfTableContent {
  const index = body.cells.findIndex(cell => cell.id === id)
  if (index < 0) throw new RangeError('PDF table cell no longer exists.')
  const range = pdfTableRangeAtCell(body, { row: Math.floor(index / body.columnCount), column: index % body.columnCount })
  const anchor = range.top * body.columnCount + range.left
  return normalizePdfStructuredContent({ ...body, cells: body.cells.map((cell, index) => index === anchor
    ? { ...cell, style: { ...cell.style, ...style } } : cell) }) as PdfTableContent
}
