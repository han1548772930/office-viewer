import { describe, expect, it } from 'vitest'
import { stepPdfPageSelection } from '../src/features/pdf/pdf-page-selection.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'

describe('PDF organizer selected-page movement', () => {
  const pages: PdfPage[] = ['a', 'b', 'c', 'd', 'e'].map((id, sourceIndex) => ({ id, sourceIndex, width: 200, height: 300, rotation: 0 }))
  it('moves contiguous and disjoint selections as one group in document order', () => {
    expect(stepPdfPageSelection(pages, ['b', 'c'], -1)).toEqual(['b', 'c', 'a', 'd', 'e'])
    expect(stepPdfPageSelection(pages, ['b', 'c'], 1)).toEqual(['a', 'd', 'b', 'c', 'e'])
    expect(stepPdfPageSelection(pages, ['d', 'b'], 1)).toEqual(['a', 'c', 'e', 'b', 'd'])
    expect(stepPdfPageSelection(pages, ['d', 'b'], -1)).toEqual(['b', 'd', 'a', 'c', 'e'])
    expect(pages.map(page => page.id)).toEqual(['a', 'b', 'c', 'd', 'e'])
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
