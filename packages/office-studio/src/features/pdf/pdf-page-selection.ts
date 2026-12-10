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
