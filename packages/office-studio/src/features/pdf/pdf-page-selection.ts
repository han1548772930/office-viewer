import type { PdfPage } from './pdf-page-plan.ts'

/** pdfs-ui 1.6.3 tf / Vd: selection and reading page are independent; Shift wins
 * over toggle and keeps the anchor, even after selecting a backwards range. */
export function pdfThumbnailSelection(pages: readonly PdfPage[], previous: ReadonlySet<string>, anchor: string,
  id: string, toggle = false, range = false) {
  const ids = pages.map(page => page.id), a = ids.indexOf(anchor), b = ids.indexOf(id)
  if (range && a >= 0 && b >= 0) return { ids: new Set(ids.slice(Math.min(a, b), Math.max(a, b) + 1)), anchor }
  if (!toggle) return { ids: new Set([id]), anchor: id }
  return { ids: new Set(ids.filter(pageId => pageId === id ? !previous.has(id) : previous.has(pageId))), anchor: id }
}

/** Reconcile only when the active page or document order changes, preserving a
 * deliberate Ctrl deselection until that next change (pdfs-ui 1.6.3 tf). */
export function reconcilePdfThumbnailSelection(pages: readonly PdfPage[], previous: ReadonlySet<string>, anchor: string, currentId: string, selecting = false) {
  const ids = pages.filter(page => previous.has(page.id)).map(page => page.id)
  if (!selecting && !ids.length && pages.some(page => page.id === currentId)) ids.push(currentId)
  return { ids: new Set(ids), anchor: pages.some(page => page.id === anchor) ? anchor : ids.at(-1) ?? '' }
}

/** Move a selected group past its nearest unselected neighbor, retaining document order. */
export function stepPdfPageSelection(pages: readonly PdfPage[], pageIds: readonly string[], direction: -1 | 1): readonly string[] | undefined {
  const selected = new Set(pageIds)
  if (!selected.size || selected.size !== pageIds.length) return undefined
  const ordered = pages.filter(page => selected.has(page.id)).map(page => page.id)
  if (ordered.length !== selected.size) return undefined
  const edge = pages.findIndex(page => page.id === (direction < 0 ? ordered[0] : ordered.at(-1)))
  const adjacent = pages[edge + direction]
  if (!adjacent) return undefined
  const result = pages.filter(page => !selected.has(page.id)).map(page => page.id)
  const position = result.indexOf(adjacent.id)
  if (position < 0) return undefined
  result.splice(position + Number(direction > 0), 0, ...ordered)
  return result
}

/** Place selected pages as a block, preserving document order rather than click order. */
export function dropPdfPageSelection(pages: readonly PdfPage[], selected: ReadonlySet<string>, targetId: string, after: boolean): readonly string[] | undefined {
  if (!selected.size || selected.has(targetId)) return
  const moved: string[] = [], remaining: string[] = []
  for (const { id } of pages) (selected.has(id) ? moved : remaining).push(id)
  const target = remaining.indexOf(targetId)
  if (target < 0 || moved.length !== selected.size) return
  remaining.splice(target + Number(after), 0, ...moved)
  return remaining.some((id, i) => pages[i]?.id !== id) ? remaining : undefined
}

export const PDF_THUMBNAIL_ROW_HEIGHT = 210

/** Sidebar scroll is independent of the document. Only reveal the active row
 * on a navigation, order or viewport-size change, never on manual scrolling. */
export function pdfThumbnailReveal(count: number, index: number, scrollTop: number, height: number): number {
  if (!count) return 0
  const row = PDF_THUMBNAIL_ROW_HEIGHT
  const viewport = Math.max(0, height)
  const max = Math.max(0, count * row - viewport)
  const offset = Math.max(0, Math.min(scrollTop, max))
  const top = Math.max(0, Math.min(index, count - 1)) * row
  if (top < offset) return top
  return Math.min(max, Math.max(offset, top + row - viewport))
}

/** The end indices are exclusive. Keep the visible and preload bands separate. */
export function pdfThumbnailWindow(count: number, scrollTop: number, height: number) {
  const row = PDF_THUMBNAIL_ROW_HEIGHT
  const viewport = Math.max(row, height)
  const max = Math.max(0, count * row - viewport)
  const offset = Number.isFinite(scrollTop) ? Math.min(max, Math.max(0, scrollTop)) : max
  const visibleStart = Math.floor(offset / row)
  const visibleEnd = Math.min(count, Math.ceil((offset + viewport) / row))
  return { visibleStart, visibleEnd, start: Math.max(0, visibleStart - 3), end: Math.min(count, visibleEnd + 3) }
}

/** Resolve against physical page order once. Native sourceIndex can be null or
 * refer to a different position after insert, rotate, duplicate or reorder. */
export function pdfSelectedPageIndices(pages: readonly PdfPage[], ids: readonly string[]): number[] {
  if (!Array.isArray(ids) || ids.length < 1 || ids.length > pages.length) throw new TypeError('Invalid PDF page selection.')
  const positions = new Map(pages.map((page, index) => [page.id, index]))
  const selected: number[] = [], used = new Set<number>()
  const count = ids.length
  for (let i = 0; i < count; i++) {
    if (!Object.hasOwn(ids, i)) throw new TypeError('Invalid PDF page selection.')
    const index = positions.get(ids[i]!)
    if (index === undefined) throw new RangeError('PDF page not found.')
    if (used.has(index)) throw new TypeError('Duplicate PDF page selection.')
    used.add(index)
    selected.push(index)
  }
  return selected
}

/** Validate the complete partition before dispatching its first native job. */
export function pdfExportGroups(pages: readonly PdfPage[], groups: readonly (readonly string[])[]): readonly (readonly string[])[] {
  if (!Array.isArray(groups) || !groups.length || groups.length > pages.length) throw new RangeError('Invalid PDF export group count.')
  const result: (readonly string[])[] = [], ids: string[] = []
  for (const group of groups) {
    if (!Array.isArray(group) || !group.length || group.length > pages.length - ids.length) throw new RangeError('Invalid PDF export group size.')
    const part = Object.freeze([...group])
    ids.push(...part)
    result.push(part)
  }
  pdfSelectedPageIndices(pages, ids)
  return Object.freeze(result)
}

export function pdfExportPartName(title: string, index: number, count: number): string {
  const base = title.replace(/\.pdf$/i, '') || 'PDF'
  return `${base}-${String(index + 1).padStart(String(count).length, '0')}.pdf`
}
