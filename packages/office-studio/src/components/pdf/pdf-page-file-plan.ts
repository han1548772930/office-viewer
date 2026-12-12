import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { pdfPrintPages } from '../../features/pdf/pdf-print.ts'

export type PdfAppendPlacement = 'before' | 'after' | 'end'
export interface PdfPageExportSelection { pageIds?: readonly string[]; scope: 'selection' | 'all' | 'current' | 'custom' | 'odd' | 'even'; ranges: string; groupSize?: number }

export function pdfAppendIndex(pages: readonly PdfPage[], reference: string, placement: PdfAppendPlacement): number {
  if (placement === 'end') return pages.length
  const index = pages.findIndex(page => page.id === reference)
  if (index < 0) throw new RangeError('找不到插入位置对应的 PDF 页面。')
  return index + Number(placement === 'after')
}

export function pdfPageFilePlan(pages: readonly PdfPage[], reference: string, selection: PdfPageExportSelection): readonly (readonly string[])[] {
  if (selection.scope === 'custom' && !selection.ranges.trim()) throw new RangeError('请输入要输出的页码范围。')
  const chosen = pdfPrintPages(pages, { scope: selection.scope, currentPageId: reference, pageRanges: selection.ranges,
    pageIds: selection.scope === 'selection' ? selection.pageIds : undefined })
  const size = selection.groupSize ?? chosen.length
  if (!Number.isSafeInteger(size) || size < 1 || size > pages.length) throw new RangeError('请输入有效的每份页数。')
  const result: string[][] = []
  for (let start = 0; start < chosen.length; start += size) result.push(chosen.slice(start, start + size).map(page => page.id))
  return result
}
