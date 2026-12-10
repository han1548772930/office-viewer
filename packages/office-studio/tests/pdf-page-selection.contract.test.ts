import { describe, expect, it } from 'vitest'
import { dropPdfPageSelection, pdfThumbnailSelection, reconcilePdfThumbnailSelection, stepPdfPageSelection } from '../src/features/pdf/pdf-page-selection.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'

describe('PDF organizer selected-page movement', () => {
  const pages: PdfPage[] = ['a', 'b', 'c', 'd', 'e'].map((id, sourceIndex) => ({ id, sourceIndex, width: 200, height: 300, rotation: 0 }))
  it('initially selects the active page and keeps a surviving group when the reading page changes', () => {
    const initial = reconcilePdfThumbnailSelection(pages, new Set(), '', 'b')
    expect([...initial.ids]).toEqual(['b'])
    expect(initial.anchor).toBe('b')
    const next = reconcilePdfThumbnailSelection(pages, new Set(['d', 'b', 'missing']), 'missing', 'a')
    expect([...next.ids]).toEqual(['b', 'd'])
    expect(next.anchor).toBe('d')
    const remaining = reconcilePdfThumbnailSelection(pages.filter(page => page.id !== 'b'), new Set(['b']), 'b', 'c')
    expect([...remaining.ids]).toEqual(['c'])
    expect(remaining.anchor).toBe('c')
    expect([...reconcilePdfThumbnailSelection(pages, new Set(), '', 'missing').ids]).toEqual([])
  })
  it('extends backwards from the last toggle and does not union a Ctrl+Shift range', () => {
    const first = pdfThumbnailSelection(pages, new Set(), '', 'e')
    const next = pdfThumbnailSelection(pages, first.ids, first.anchor, 'd', true)
    expect([...next.ids]).toEqual(['d', 'e'])
    const back = pdfThumbnailSelection(pages, next.ids, next.anchor, 'b', true, true)
    expect([...back.ids]).toEqual(['b', 'c', 'd'])
    expect(back.anchor).toBe('d')
    expect([...pdfThumbnailSelection(pages, back.ids, back.anchor, 'b', true).ids]).toEqual(['c', 'd'])
  })
  it('moves contiguous and disjoint selections as one group in document order', () => {
    expect(stepPdfPageSelection(pages, ['b', 'c'], -1)).toEqual(['b', 'c', 'a', 'd', 'e'])
    expect(stepPdfPageSelection(pages, ['b', 'c'], 1)).toEqual(['a', 'd', 'b', 'c', 'e'])
    expect(stepPdfPageSelection(pages, ['d', 'b'], 1)).toEqual(['a', 'c', 'e', 'b', 'd'])
    expect(stepPdfPageSelection(pages, ['d', 'b'], -1)).toEqual(['b', 'd', 'a', 'c', 'e'])
    expect(pages.map(page => page.id)).toEqual(['a', 'b', 'c', 'd', 'e'])
  })
  it('drops in document order and ignores stale, self and unchanged destinations', () => {
    expect(dropPdfPageSelection(pages, new Set(['d', 'b']), 'e', true)).toEqual(['a', 'c', 'e', 'b', 'd'])
    expect(dropPdfPageSelection(pages, new Set(['d', 'b']), 'a', false)).toEqual(['b', 'd', 'a', 'c', 'e'])
    for (const [ids, target, after] of [
      [['a', 'b'], 'c', false], [['a'], 'a', true], [['missing'], 'c', true], [['b'], 'missing', true],
    ] as const) expect(dropPdfPageSelection(pages, new Set<string>(ids), target, after)).toBeUndefined()
  })
  it('rejects stale selections and moves beyond the document edge', () => {
    for (const ids of [[], ['missing'], ['b', 'b'], ['b', 'missing']]) {
      expect(stepPdfPageSelection(pages, ids, 1)).toBeUndefined()
    }
    expect(stepPdfPageSelection(pages, ['a', 'c'], -1)).toBeUndefined()
    expect(stepPdfPageSelection(pages, ['b', 'e'], 1)).toBeUndefined()
    expect(stepPdfPageSelection(pages, pages.map(page => page.id), 1)).toBeUndefined()
  })
})
