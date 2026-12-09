import { describe, expect, it } from 'vitest'
import type { PdfContentRecordLayout, PdfContentTextGlyphLayout, PdfContentTextRunLayout } from '../src/features/pdf/pdf-native-client.ts'
import { hitPdfInlineCanvas, movePdfInlineCanvasCaret, pdfInlineCanvasCaret, pdfInlineCanvasGeometry,
  pdfInlineCanvasScene, pdfInlineLocalPoint, pdfInlineWord } from '../src/components/pdf/pdf-inline-canvas.ts'

function glyph(start: number, end: number, displayText: string, line: number, left: number, right: number,
  top: number, bottom: number, rtl = false): PdfContentTextGlyphLayout {
  const before = [left, top, left, bottom] as const, after = [right, top, right, bottom] as const
  return { start, end, displayText, line, origin: [left, bottom - .05], bounds: [left, top, right, bottom],
    leading: rtl ? after : before, trailing: rtl ? before : after }
}
const run: Omit<PdfContentTextRunLayout, 'start' | 'end' | 'text' | 'glyphs'> = { bounds: [0, 0, 1, 1], fontName: 'Courier', fontSize: 20,
  bold: false, italic: false, underline: true, strikeout: false, textColor: [.2, .3, .4] }
const record: PdfContentRecordLayout = { id: 'mixed', bounds: [0, 0, 1, 1], textRuns: [
  { ...run, start: 0, end: 1, text: 'A', glyphs: [glyph(0, 1, 'A', 0, .1, .2, .1, .3)] },
  { ...run, fontSize: 30, bold: true, start: 1, end: 3, text: '😀', glyphs: [glyph(1, 3, '😀', 0, .2, .4, .05, .35)] },
  { ...run, start: 3, end: 5, text: '\tB', glyphs: [glyph(3, 4, '    ', 0, .4, .6, .1, .3), glyph(4, 5, 'B', 0, .6, .7, .1, .3)] },
  { ...run, start: 6, end: 8, text: 'אב', glyphs: [glyph(7, 8, 'ב', 1, .1, .2, .45, .65, true), glyph(6, 7, 'א', 1, .2, .3, .45, .65, true)] },
], textCarets: [{ offset: 9, line: 2, bounds: [.1, .8, .1, 1] }] }

describe('PDF Canvas uses native scalar and caret geometry', () => {
  it('hits the current native line before distance along the text and keeps surrogate/tab boundaries', () => {
    const geometry = pdfInlineCanvasGeometry(record, 200, 100, 'ltr')!
    expect(hitPdfInlineCanvas(geometry, 199, 20)?.offset).toBe(5)
    expect(hitPdfInlineCanvas(geometry, 79, 20)?.offset).toBe(3)
    expect(hitPdfInlineCanvas(geometry, 119, 20)?.offset).toBe(4)
    expect(geometry.carets.some(caret => caret.offset === 2)).toBe(false)
    expect(hitPdfInlineCanvas(geometry, 20, 95)?.offset).toBe(9)
  })
  it('moves between native baselines with a preserved position and uses RTL logical leading edges', () => {
    const geometry = pdfInlineCanvasGeometry(record, 200, 100, 'ltr')!
    const first = pdfInlineCanvasCaret(geometry, 0)!
    const right = movePdfInlineCanvasCaret(geometry, first, 'ArrowRight')!
    expect(right.caret.offset).toBe(1)
    expect(right.caret.bounds[1]).toBe(5)
    const down = movePdfInlineCanvasCaret(geometry, right.caret, 'ArrowDown')!
    expect(down.caret.offset).toBe(7)
    expect(down.preferred).toBe(40)
    const rtlStart = pdfInlineCanvasCaret(geometry, 6)!
    expect(movePdfInlineCanvasCaret(geometry, rtlStart, 'ArrowLeft')?.caret.offset).toBe(7)
    expect(movePdfInlineCanvasCaret(geometry, first, 'End')?.caret.offset).toBe(5)
  })
  it('projects authored bounds and rotates pointer coordinates around the actual center', () => {
    const geometry = pdfInlineCanvasGeometry({ ...record, bounds: [.1, 0, .9, 1] }, 160, 100, 'ltr')!
    expect(geometry.glyphs[0]!.origin[0]).toBe(0)
    expect(geometry.glyphs[0]!.bounds.width).toBeCloseTo(20)
    for (const angle of [0, 27, 90, 180, 270]) {
      const radians = angle * Math.PI / 180, x = -60, y = -30
      const local = pdfInlineLocalPoint(300 + x * Math.cos(radians) - y * Math.sin(radians),
        200 + x * Math.sin(radians) + y * Math.cos(radians), 300, 200, 200, 100, angle)
      expect(local.x).toBeCloseTo(40)
      expect(local.y).toBeCloseTo(20)
    }
  })
  it('paints author styles, baseline positions and source selections without measuring browser fonts', () => {
    const geometry = pdfInlineCanvasGeometry(record, 200, 100, 'ltr')!
    const scene = pdfInlineCanvasScene(geometry, 2, { start: 1, end: 4, visible: true },
      { background: '#fff', selection: '#abc', caret: '#123' })
    expect(scene.commands.filter(command => command.kind === 'rect')).toHaveLength(2)
    expect(scene.commands.find(command => command.kind === 'text' && command.text === '😀')).toMatchObject({
      x: 40, y: 30, font: '700 60px "Courier"', color: '#334d66', direction: 'ltr', baseline: 'alphabetic',
    })
    const caret = pdfInlineCanvasCaret(geometry, 7)!
    const collapsed = pdfInlineCanvasScene(geometry, 1, { start: 7, end: 7, caret, visible: true },
      { background: '#fff', selection: '#abc', caret: '#123' })
    expect(collapsed.commands.at(-1)).toMatchObject({ kind: 'line', x1: 40, x2: 40, y1: 45, y2: 65, color: '#123' })
  })
  it('navigates vertical columns and paints the native right-side underline', () => {
    const vertical: PdfContentRecordLayout = { id: 'v', bounds: [0, 0, 1, 1], textRuns: [{ ...run, start: 0, end: 1, text: 'A',
      glyphs: [{ start: 0, end: 1, line: 0, displayText: 'A', origin: [.65, .2], bounds: [.65, 0, .75, .24],
        leading: [.6, 0, .8, 0], trailing: [.6, .24, .8, .24] }] }], textCarets: [{ offset: 2, line: 1, bounds: [.3, 0, .5, 0] }] }
    const geometry = pdfInlineCanvasGeometry(vertical, 100, 100, 'vertical')!
    const start = pdfInlineCanvasCaret(geometry, 0)!
    expect(movePdfInlineCanvasCaret(geometry, start, 'ArrowDown')?.caret.offset).toBe(1)
    expect(movePdfInlineCanvasCaret(geometry, start, 'ArrowLeft')?.caret.offset).toBe(2)
    const scene = pdfInlineCanvasScene(geometry, 1, { start: 0, end: 0, visible: false }, { background: '#fff', selection: '#abc', caret: '#123' })
    const underline = scene.commands.find(command => command.kind === 'line')!
    expect(underline).toMatchObject({ kind: 'line', y1: 20, y2: 0 })
    if (underline.kind === 'line') expect(underline.x1).toBeCloseTo(77.6)
  })
  it('keeps empty-record caret geometry and refuses fragments without native glyph positions', () => {
    expect(pdfInlineCanvasGeometry({ id: 'legacy', bounds: [0, 0, 1, 1] }, 100, 100, 'ltr')).toBeUndefined()
    expect(pdfInlineCanvasGeometry({ id: 'old-run', bounds: [0, 0, 1, 1], textRuns: [{ ...run, start: 0, end: 1, text: 'A' }] }, 100, 100, 'ltr')).toBeUndefined()
    const geometry = pdfInlineCanvasGeometry({ id: 'empty', bounds: [0, 0, 1, 1], textRuns: [], textCarets: [{ offset: 0, line: 0, bounds: [.1, 0, .1, 1] }] }, 100, 100, 'ltr')!
    expect(hitPdfInlineCanvas(geometry, 99, 50)?.offset).toBe(0)
    expect(pdfInlineWord('A😀B', 2)).toEqual({ start: 1, end: 3 })
  })
})
