import { describe, expect, test } from 'vitest'
import { normalizeContentObject, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { formatPdfStructuredText, readPdfTextFormatting } from '../src/features/pdf/pdf-text-formatting.ts'
import { newPdfTable, type PdfParagraphContent, type PdfStructuredContent } from '../src/features/pdf/pdf-structured-content.ts'

const mixed: PdfParagraphContent = { kind: 'paragraph', blocks: [
  { id: 'first', text: 'A😀B', textStyle: { fontFamily: 'Stale record default', bold: false }, style: { align: 'right' }, textRuns: [
    { start: 0, end: 3, textStyle: { fontFamily: 'Courier', fontSize: 24, bold: false, underline: true } },
    { start: 3, end: 4, textStyle: { italic: false } },
  ] },
  { id: 'second', text: 'Second', textStyle: { fontSize: 18, italic: false }, style: { align: 'center' } },
] }
function object(body?: PdfStructuredContent): PdfContentObject {
  return { ...normalizeContentObject({ kind: body?.kind ?? 'text', bounds: [0, 0, 1, 1], body,
    fontName: 'Helvetica', fontSize: 12, bold: true, italic: true }), id: 'text', basisRotation: 0 }
}

describe('PDF selection and object formatting state', () => {
  test('mixed typography stays mixed and every run inherits the object independently of stale defaults', () => {
    expect(readPdfTextFormatting(object(mixed))).toEqual({ fontName: undefined, fontSize: undefined, bold: undefined,
      italic: undefined, alignment: undefined })
    expect(readPdfTextFormatting(object(mixed), { recordId: 'first', start: 0, end: 3 })).toEqual({
      fontName: 'Courier', fontSize: 24, bold: false, italic: true, alignment: 'right',
    })
    expect(readPdfTextFormatting(object(mixed), { recordId: 'first', start: 3, end: 4 })).toEqual({
      fontName: 'Helvetica', fontSize: 12, bold: true, italic: false, alignment: 'right',
    })
    expect(readPdfTextFormatting(object(mixed), { recordId: 'first', start: 3, end: 3 }).fontName).toBe('Courier')
  })

  test('draft body, empty record and false overrides are reflected without modifying the saved object', () => {
    const source = object(mixed)
    const body: PdfParagraphContent = { kind: 'paragraph', blocks: [{ id: 'empty', text: '', textStyle: { italic: false, fontSize: 9 } }] }
    expect(readPdfTextFormatting(source, { body, recordId: 'empty', start: 0, end: 0 })).toMatchObject({
      fontName: 'Helvetica', fontSize: 9, italic: false, alignment: 'left',
    })
    expect(readPdfTextFormatting(object({ kind: 'paragraph', blocks: [] })).fontSize).toBe(12)
    expect(source.body).toEqual(object(mixed).body)
    expect(() => readPdfTextFormatting(source, { recordId: 'absent' })).toThrow(/no longer exists/)
    for (const [start, end] of [[2, 3], [0, 2], [4, 3], [-1, 1], [0, 6]] as const) {
      expect(() => readPdfTextFormatting(source, { recordId: 'first', start, end })).toThrow(/selection/)
    }
  })

  test('whole-record formatting retains unrelated run properties, paragraph layout and other records', () => {
    const changed = formatPdfStructuredText(mixed, { italic: false }, { align: 'center' }, 'first') as PdfParagraphContent
    expect(changed.blocks[1]).toBe(mixed.blocks[1])
    expect(changed.blocks[0]?.textRuns).toMatchObject([
      { start: 0, end: 3, textStyle: { fontFamily: 'Courier', fontSize: 24, bold: false, underline: true, italic: false } },
      { start: 3, end: 4, textStyle: { italic: false } },
    ])
    expect(readPdfTextFormatting(object(changed))).toMatchObject({ italic: false, alignment: 'center', fontSize: undefined })
    const all = formatPdfStructuredText(changed, { fontFamily: 'Times-Roman' })
    expect(readPdfTextFormatting(object(all)).fontName).toBe('Times-Roman')
    expect(mixed.blocks[0]?.style?.align).toBe('right')
    expect(() => formatPdfStructuredText(mixed, { bold: true }, undefined, 'gone')).toThrow(/no longer exists/)
  })

  test('table formatting targets one cell and preserves fill, borders, merged storage and theme', () => {
    const base = newPdfTable(1, 2)
    const body = { ...base, theme: { styleId: 'dark' as const }, cells: [
      { ...base.cells[0]!, style: { fill: '#fff', bold: false, borders: { top: { color: '#123', width: 2 } } } },
      { ...base.cells[1]!, style: { fontFamily: 'Courier' } },
    ] }
    const changed = formatPdfStructuredText(body, { fontSize: 20, fill: '#369' }, { align: 'right' }, body.cells[0]!.id)
    if (changed.kind !== 'table') throw new Error('Expected table')
    expect(changed.cells[1]).toBe(body.cells[1])
    expect(changed.cells[0]?.style).toEqual({ fill: '#fff', bold: false, fontSize: 20, fontColor: '#369', horizontalAlignment: 'right',
      borders: { top: { color: '#123', width: 2 } } })
    expect(changed.theme).toBe(body.theme)
    const merged = { ...changed, merges: [{ top: 0, left: 0, bottom: 0, right: 1 }] }
    expect(readPdfTextFormatting(object(merged))).toMatchObject({ fontName: 'Helvetica', fontSize: 20, bold: false, alignment: 'right' })
    expect(readPdfTextFormatting(object(changed)).fontName).toBeUndefined()
  })
})
