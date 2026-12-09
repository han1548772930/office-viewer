import { describe, expect, it } from 'vitest'
import { normalizeContentObject, rotateContentBounds, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { newPdfTable } from '../src/features/pdf/pdf-structured-content.ts'
import { changePdfInlineRecord, pdfInlineAppearance, pdfInlinePlacement, pdfInlineRecordAtPoint } from '../src/components/pdf/pdf-inline-record.ts'

describe('native PDF record input geometry and retained text', () => {
  const source: PdfContentObject = { ...normalizeContentObject({ kind: 'table', bounds: [.1, .2, .7, .6], body: newPdfTable(2, 2) }), id: 'table', basisRotation: 0 }
  it.each([0, 90, 180, 270] as const)('maps a rotated page and an angled object to the same editable record at %s degrees', rotation => {
    const object = { ...source, angle: 27, bounds: rotateContentBounds(source.bounds, 0, rotation) }
    const width = rotation % 180 ? 800 : 600, height = rotation % 180 ? 600 : 800
    const records = [{ id: 'first', bounds: [0, 0, .5, 1] as const }, { id: 'last', bounds: [.5, 0, 1, 1] as const }]
    const box = pdfInlinePlacement(object, records[1]!.bounds, width, height, rotation)
    const point = { x: (box.left + box.width / 2) / width, y: (box.top + box.height / 2) / height }
    expect(pdfInlineRecordAtPoint(object, records, point, width, height, rotation)).toBe('last')
    expect(box.width).toBeCloseTo(180)
    expect(box.height).toBeCloseTo(320)
  })
  it('edits one cell without losing merged coverage, styles or adjacent identities', () => {
    const table = newPdfTable(1, 2)
    const body = { ...table, cells: [{ ...table.cells[0]!, style: { fontColor: '#f00' } }, { ...table.cells[1]!, text: 'Retained' }],
      merges: [{ top: 0, left: 0, bottom: 0, right: 1 }] }
    const next = changePdfInlineRecord(body, body.cells[0]!.id, 'Edited')
    expect(next).toMatchObject({ cells: [{ text: 'Edited', style: { fontColor: '#f00' } }, { text: 'Retained' }], merges: body.merges })
    expect(body.cells[0]!.text).toBe('')
    expect(pdfInlineAppearance(source, next, body.cells[0]!.id).textColor).toEqual([1, 0, 0])
    const native = pdfInlineAppearance(source, next, body.cells[0]!.id, {
      id: body.cells[0]!.id, bounds: [0, 0, 1, 1], textColor: [1, 1, 1], fill: [.1, .2, .3],
    })
    expect(native.textColor).toEqual([1, 1, 1])
    expect(native.fill).toEqual([.1, .2, .3])
    expect(() => changePdfInlineRecord(body, 'missing', '')).toThrow(/no longer exists/)
  })
  it('chooses the nearest native record when double-clicking the gap between paragraphs', () => {
    const records = [{ id: 'first', bounds: [0, 0, 1, .1] as const }, { id: 'next', bounds: [0, .3, 1, .4] as const }]
    const box = pdfInlinePlacement(source, [0, .27, 1, .27], 600, 800, 0)
    expect(pdfInlineRecordAtPoint(source, records, { x: (box.left + box.width / 2) / 600, y: box.top / 800 }, 600, 800, 0)).toBe('next')
    expect(pdfInlineRecordAtPoint(source, [], { x: .2, y: .3 }, 600, 800, 0)).toBeUndefined()
  })
  it('keeps mixed styles and untouched IDs when editing a structured record', () => {
    const body = { kind: 'paragraph' as const, blocks: [{ id: 'styled', text: 'BoldItalic', textRuns: [
      { start: 0, end: 4, textStyle: { bold: true } }, { start: 4, end: 10, textStyle: { italic: true } },
    ] }, { id: 'retained', text: 'Other' }] }
    const next = changePdfInlineRecord(body, 'styled', 'BoldItalic!')
    expect(next).toMatchObject({ blocks: [{ id: 'styled', text: 'BoldItalic!', textRuns: [
      { start: 0, end: 4, textStyle: { bold: true } }, { start: 4, end: 11, textStyle: { italic: true } },
    ] }, body.blocks[1]] })
    expect(body.blocks[0]!.text).toBe('BoldItalic')
  })
})
