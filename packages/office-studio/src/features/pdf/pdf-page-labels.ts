import type { PdfPage } from './pdf-page-plan.ts'

/** Imported labels follow source pages, not their mutable physical positions. */
export function pdfPageLabel(page: PdfPage, index: number, labels?: readonly string[]): string {
  return (page.sourceIndex === null ? undefined : labels?.[page.sourceIndex]) ?? String(index + 1)
}

export function pdfPageCaption(page: PdfPage, index: number, labels?: readonly string[]) {
  const physical = String(index + 1), label = pdfPageLabel(page, index, labels)
  const distinct = label !== '' && label !== physical
  return { label, text: distinct ? label : physical, title: distinct ? `第 ${physical} 页 · ${label}` : `第 ${physical} 页` }
}
