import type { PdfTableCellStyle, PdfTableContent } from './pdf-structured-content.ts'
import { normalizePdfStructuredContent } from './pdf-structured-content.ts'
import { pdfTableRangeAtCell } from './pdf-table-structure.ts'

/** Explicit reset is distinct from an omitted property in a direct style patch. */
export function patchPdfCellStyle(current: PdfTableCellStyle | undefined, change: PdfTableCellStyle): PdfTableCellStyle {
  if (change.noFill && change.fill !== undefined) throw new TypeError('Conflicting PDF cell backgrounds.')
  return { ...current, ...change, ...(change.noFill ? { fill: undefined } : 'fill' in change ? { noFill: undefined } : {}) }
}

/** The active merged cell owns appearance; covered cells keep their original overrides. */
export function formatPdfTableCell(body: PdfTableContent, id: string, style: PdfTableCellStyle): PdfTableContent {
  const index = body.cells.findIndex(cell => cell.id === id)
  if (index < 0) throw new RangeError('PDF table cell no longer exists.')
  const range = pdfTableRangeAtCell(body, { row: Math.floor(index / body.columnCount), column: index % body.columnCount })
  const anchor = range.top * body.columnCount + range.left
  return normalizePdfStructuredContent({ ...body, cells: body.cells.map((cell, index) => index === anchor
    ? { ...cell, style: patchPdfCellStyle(cell.style, style) } : cell) }) as PdfTableContent
}
