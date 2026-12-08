import { expect, test } from 'vitest'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'
import { pdfSignatureBounds } from '../src/components/pdf/pdf-signature-artwork.ts'

const page: PdfPage = { id: 'page', sourceIndex: 0, width: 240, height: 320, rotation: 90 }

test('PDF visual signature geometry uses physical rotated page size and preserves image aspect', () => {
  const [left, top, right, bottom] = pdfSignatureBounds([.6, .35], { width: 1200, height: 360 }, page)
  expect((left + right) / 2).toBeCloseTo(.6)
  expect((top + bottom) / 2).toBeCloseTo(.35)
  expect((right - left) * 320).toBeCloseTo(180)
  expect((bottom - top) * 240).toBeCloseTo(54)
})

test('PDF visual signature fits a tiny page and rejects an invalid image size', () => {
  const [left, top, right, bottom] = pdfSignatureBounds([0, 1], { width: 20, height: 40 }, { ...page, width: 45, height: 30, rotation: 0 })
  expect(left).toBe(0)
  expect(bottom).toBe(1)
  expect((right - left) * 45 / ((bottom - top) * 30)).toBeCloseTo(.5)
  expect(() => pdfSignatureBounds([.5, .5], { width: 0, height: 1 }, page)).toThrow(RangeError)
})
