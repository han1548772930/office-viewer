import { expect, test } from 'vitest'
import { pdfStampBounds, pdfStampCenter, pdfStampDate } from '../src/components/pdf/pdf-stamp-tools.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'
import { PDF_BUILTIN_STAMPS } from '../src/features/pdf/pdf-stamps.ts'

const page: PdfPage = { id: 'page', sourceIndex: 0, width: 240, height: 320, rotation: 90 }

test('PDF stamps center on the visible portion of a zoomed page and retain physical dimensions after rotation', () => {
  const paper = { left: -40, top: -20, right: 600, bottom: 460 }
  const viewport = { left: 0, top: 0, right: 320, bottom: 360 }
  const center = pdfStampCenter(paper, viewport)!
  expect(center).toEqual([.3125, 200 / 480])
  const [left, top, right, bottom] = pdfStampBounds('SB_Draft', center, page)!
  expect((right - left) * page.height).toBeCloseTo(119)
  expect((bottom - top) * page.width).toBeCloseTo(37)
  expect((left + right) / 2).toBeCloseTo(center[0])
  expect((top + bottom) / 2).toBeCloseTo(center[1])
})

test('PDF stamps fit a small page at its edge while preserving proportions and a local date', () => {
  const [left, top, right, bottom] = pdfStampBounds('D_Received', [1, 1], { ...page, width: 50, height: 40, rotation: 0 })!
  expect(right).toBe(1)
  expect(bottom).toBe(1)
  expect(left).toBeGreaterThan(0)
  expect(top).toBeGreaterThan(0)
  expect((right - left) * 50 / ((bottom - top) * 40)).toBeCloseTo(328 / 58)
  expect(pdfStampDate(new Date(2026, 2, 7, 23, 59))).toBe('2026-03-07')
})

test('stamp insertion has no fallback point for a hidden, disjoint or invalid page box', () => {
  const viewport = { left: 0, top: 0, right: 320, bottom: 360 }
  for (const paper of [
    { left: 320, top: 0, right: 500, bottom: 360 }, { left: 0, top: 360, right: 320, bottom: 500 },
    { left: 0, top: 0, right: 0, bottom: 360 }, { left: 320, top: 0, right: 0, bottom: 360 },
    { ...viewport, left: NaN }, { ...viewport, bottom: Infinity },
  ]) expect(pdfStampCenter(paper, viewport)).toBeUndefined()
  expect(pdfStampCenter(viewport, { ...viewport, right: 0 })).toBeUndefined()
  expect(pdfStampCenter({ left: -Number.MAX_VALUE, right: Number.MAX_VALUE, top: 0, bottom: 360 }, viewport)).toBeUndefined()
})

test('all accepted stamp presets retain bounded proportional geometry on a small rotated page', () => {
  expect(PDF_BUILTIN_STAMPS).toHaveLength(21)
  for (const stamp of PDF_BUILTIN_STAMPS) for (const rotation of [0, 90, 180, 270] as const) {
    const bounds = pdfStampBounds(stamp.name, [0, 1], { ...page, width: 30, height: 40, rotation })!
    expect(bounds.every(value => Number.isFinite(value) && value >= 0 && value <= 1)).toBe(true)
    expect(bounds[2]).toBeGreaterThan(bounds[0]); expect(bounds[3]).toBeGreaterThan(bounds[1])
    expect(bounds[0]).toBe(0); expect(bounds[3]).toBe(1)
  }
  for (const point of [[NaN, .5], [.5, Infinity], [-.01, .5], [.5, 1.01]] as const) {
    expect(pdfStampBounds('SB_Draft', point, page)).toBeUndefined()
  }
  for (const change of [{ width: 0 }, { height: -1 }, { width: NaN }, { height: Infinity }, { width: Number.MIN_VALUE }]) {
    expect(pdfStampBounds('SB_Draft', [.5, .5], { ...page, ...change })).toBeUndefined()
  }
})
