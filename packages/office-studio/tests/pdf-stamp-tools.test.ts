import { expect, test } from 'vitest'
import { pdfStampBounds, pdfStampCenter, pdfStampDate } from '../src/components/pdf/pdf-stamp-tools.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'

const page: PdfPage = { id: 'page', sourceIndex: 0, width: 240, height: 320, rotation: 90 }

test('PDF stamps center on the visible portion of a zoomed page and retain physical dimensions after rotation', () => {
  const paper = { left: -40, top: -20, right: 600, bottom: 460 }
  const viewport = { left: 0, top: 0, right: 320, bottom: 360 }
  const center = pdfStampCenter(paper, viewport)
  expect(center).toEqual([.3125, 200 / 480])
  const [left, top, right, bottom] = pdfStampBounds('SB_Draft', center, page)
  expect((right - left) * page.height).toBeCloseTo(119)
  expect((bottom - top) * page.width).toBeCloseTo(37)
  expect((left + right) / 2).toBeCloseTo(center[0])
  expect((top + bottom) / 2).toBeCloseTo(center[1])
})

test('PDF stamps fit a small page at its edge while preserving proportions and a local date', () => {
  const [left, top, right, bottom] = pdfStampBounds('D_Received', [1, 1], { ...page, width: 50, height: 40, rotation: 0 })
  expect(right).toBe(1)
  expect(bottom).toBe(1)
  expect(left).toBeGreaterThan(0)
  expect(top).toBeGreaterThan(0)
  expect((right - left) * 50 / ((bottom - top) * 40)).toBeCloseTo(328 / 58)
  expect(pdfStampDate(new Date(2026, 2, 7, 23, 59))).toBe('2026-03-07')
})
