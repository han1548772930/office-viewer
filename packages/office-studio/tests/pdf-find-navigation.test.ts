import { expect, test } from 'vitest'
import { firstPdfFindHit } from '../src/components/pdf/use-pdf-find.ts'

test('PDF find starts at the current page or the next page in the requested direction', () => {
  const pages = ['page-4', 'page-1', 'page-3', 'page-2', 'last'].map(id => ({ id }))
  const matches = ['page-1', 'page-1', 'page-2', 'page-2'].map(pageId => ({ pageId }))
  expect(firstPdfFindHit(matches, pages, 'page-3', 1)).toBe(2)
  expect(firstPdfFindHit(matches, pages, 'page-3', -1)).toBe(1)
  expect(firstPdfFindHit(matches, pages, 'page-2', 1)).toBe(2)
  expect(firstPdfFindHit(matches, pages, 'page-2', -1)).toBe(3)
  expect(firstPdfFindHit(matches, pages, 'page-4', -1)).toBe(3)
  expect(firstPdfFindHit(matches, pages, 'last', 1)).toBe(0)
})
