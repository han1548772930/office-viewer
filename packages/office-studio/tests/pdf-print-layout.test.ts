import { describe, expect, test } from 'vitest'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'
import { PDF_PRINT_PAPER_SIZES, pdfPrintLayout, pdfPrintPages, type PdfPrintOptions } from '../src/features/pdf/pdf-print.ts'

const first: PdfPage = { id: 'p1', sourceIndex: 0, width: 240, height: 320, rotation: 0 }
const second: PdfPage = { ...first, id: 'p2', sourceIndex: 1, rotation: 90 }

describe('native PDF print paper layout', () => {
  test('uses the rotated source sizes for mixed pages and all copies by default', () => {
    const pages = pdfPrintPages([first, second], { copies: 2, reverse: true })
    const layouts = pages.map(page => pdfPrintLayout(page, {}))
    const tall = { width: 240, height: 320, scale: 1, content: { x: 0, y: 0, width: 240, height: 320 } }
    const wide = { width: 320, height: 240, scale: 1, content: { x: 0, y: 0, width: 320, height: 240 } }
    expect(layouts).toEqual([wide, tall, wide, tall])
  })

  test('fits and centers the source in the area left by asymmetric physical margins', () => {
    expect(pdfPrintLayout(first, { paperSize: 'Letter', orientation: 'landscape', margins: { left: 24, top: 36, right: 0, bottom: 0 } })).toEqual({
      width: 792, height: 612, scale: 1.8, content: { x: 192, y: 36, width: 432, height: 576 },
    })
    const layout = pdfPrintLayout(second, { paperSize: { width: 240, height: 300 }, orientation: 'portrait' })
    expect(layout).toEqual({ width: 240, height: 300, scale: 0.75, content: { x: 0, y: 60, width: 240, height: 180 } })
  })

  test('matches the rotated source orientation for standard paper when requested', () => {
    const { width, height } = PDF_PRINT_PAPER_SIZES.A4
    expect(width * 25.4 / 72).toBeCloseTo(210)
    expect(height * 25.4 / 72).toBeCloseTo(297)
    expect(pdfPrintLayout(second, { paperSize: 'A4' })).toMatchObject({ width: height, height: width })
  })

  test('rejects invalid paper, orientation, or margins before printing', () => {
    const settings = [
      { paperSize: 'toString' }, { paperSize: null }, { paperSize: { width: -1, height: 100 } },
      { orientation: 'diagonal' }, { margins: { left: -1, top: 0, right: 0, bottom: 0 } },
      { margins: { left: 110, top: 0, right: 130, bottom: 0 } }, { margins: { left: 0, top: Number.NaN, right: 0, bottom: 0 } },
    ]
    for (const options of settings) expect(() => pdfPrintLayout(first, options as PdfPrintOptions)).toThrow(RangeError)
  })
})
