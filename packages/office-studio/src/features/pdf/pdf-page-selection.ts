import type { PdfPage } from './pdf-page-plan.ts'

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
