import { describe, expect, test } from 'vitest'
import { pdfSelectionRectangles, pdfSelectionText, pdfTextPosition, stepPdfTextPosition } from '../src/components/pdf/pdf-text-selection.ts'
import type { PdfTextSpan } from '../src/features/pdf/pdf-native-client.ts'

const rectangle = (x: number, y: number, width = .1, height = .08) => ({ x, y, width, height })
const first: PdfTextSpan = { id: 'first', text: 'A😀B', fontName: 'Helvetica', fontSize: 12, bold: false, italic: false, separatorBefore: '', rectangle: rectangle(.1, .1, .3), glyphs: [
  { start: 0, end: 1, rectangle: rectangle(.1, .1) }, { start: 1, end: 3, rectangle: rectangle(.2, .1) }, { start: 3, end: 4, rectangle: rectangle(.3, .1) },
] }
const second: PdfTextSpan = { ...first, id: 'second', text: 'word', separatorBefore: '\n', rectangle: rectangle(.1, .3, .4), glyphs: Array.from({ length: 4 }, (_, index) => ({ start: index, end: index + 1, rectangle: rectangle(.1 + index * .1, .3) })) }

describe('PDF native text selection projection', () => {
  test('uses UTF-16 glyph boundaries in forward, backward and keyboard selection', () => {
    expect(pdfTextPosition([first], { x: .22, y: .14 }, 0, false)).toEqual({ span: 0, offset: 1 })
    expect(pdfTextPosition([first], { x: .28, y: .14 }, 0, false)).toEqual({ span: 0, offset: 3 })
    const anchor = { span: 0, offset: 3 }, active = { span: 0, offset: 1 }
    expect(pdfSelectionText([first], { anchor, active })).toBe('😀')
    expect(pdfSelectionRectangles([first], { anchor, active })).toEqual([first.glyphs[1]!.rectangle])
    expect(stepPdfTextPosition([first], active, 1)).toEqual(anchor)
    expect(stepPdfTextPosition([first], anchor, -1)).toEqual(active)
  })

  test('preserves separators across spans, clips hidden end text and merges adjacent glyph rectangles', () => {
    const range = { anchor: { span: 1, offset: 2 }, active: { span: 0, offset: 1 } }
    expect(pdfSelectionText([first, second], range)).toBe('😀B\nwo')
    expect(pdfSelectionRectangles([first, second], range)).toHaveLength(2)
    const clipped = { ...first, glyphs: first.glyphs.slice(1, 2) }
    expect(pdfSelectionText([clipped], { anchor: { span: 0, offset: 0 }, active: { span: 0, offset: 4 } })).toBe('😀')
    expect(pdfSelectionRectangles([clipped], { anchor: { span: 0, offset: 0 }, active: { span: 0, offset: 4 } })).toEqual([first.glyphs[1]!.rectangle])
  })

  test('uses the screen-oriented reading axis for a rotated page in hit and extension', () => {
    const rotated: PdfTextSpan = { ...first, rectangle: rectangle(.4, .1, .08, .3), glyphs: first.glyphs.map((glyph, index) => ({ ...glyph, rectangle: rectangle(.4, .1 + index * .1, .08, .1) })) }
    expect(pdfTextPosition([rotated], { x: .44, y: .22 }, 90, false)).toEqual({ span: 0, offset: 1 })
    expect(pdfTextPosition([rotated], { x: .44, y: .29 }, 90, false)).toEqual({ span: 0, offset: 3 })
    expect(pdfTextPosition([rotated], { x: .7, y: .29 }, 90, false)).toBeUndefined()
    expect(pdfTextPosition([rotated], { x: .6, y: .6 }, 90, true)).toEqual({ span: 0, offset: 4 })
  })
})
