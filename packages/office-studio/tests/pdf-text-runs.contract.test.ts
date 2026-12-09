import { describe, expect, test } from 'vitest'
import { normalizeContentObject, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { applyPdfObjectReplacements } from '../src/features/pdf/pdf-content-replacement.ts'
import { MAX_PDF_TEXT_RUNS, normalizePdfTextRuns, normalizePdfStructuredContent, type PdfParagraphBlock } from '../src/features/pdf/pdf-structured-content.ts'
import { deletePdfTextRecordBoundary, pdfTextRecordRuns, pdfTextRecordStyleAt, replacePdfTextRecordRange,
  replacePdfTextRecordRanges, setPdfTextRecordRangeStyle, setPdfTextRecordStyle, splitPdfTextRecord, updatePdfTextRecord } from '../src/features/pdf/pdf-structured-records.ts'

const mixed = (): PdfParagraphBlock => ({ id: 'mixed', text: 'A😀BCDEF', textStyle: { bold: true }, textRuns: [
  { start: 0, end: 3, textStyle: { fontFamily: 'Courier', fontSize: 24, bold: false, underline: true } },
  { start: 3, end: 5 },
  { start: 5, end: 8, textStyle: { fill: '#369', italic: true, strikeout: true } },
] })

describe('durable PDF UTF-16 text runs', () => {
  test('full coverage coalesces equivalent styles while preserving inherited and explicit false values', () => {
    expect(normalizePdfTextRuns('AB', [
      { start: 0, end: 1, textStyle: { fill: '#369', bold: false } },
      { start: 1, end: 2, textStyle: { bold: false, fill: [.2, .4, .6] } },
    ])).toMatchObject([{ start: 0, end: 2, textStyle: { bold: false, fill: [.2, .4, .6] } }])
    const source = mixed()
    expect(pdfTextRecordStyleAt(source, 3)).toBeUndefined()
    expect(pdfTextRecordStyleAt(source, 3, 'backward')).toMatchObject({ bold: false, fontFamily: 'Courier' })
    expect(normalizePdfTextRuns('', [])).toBeUndefined()
    const legacy = normalizePdfStructuredContent({ kind: 'paragraph', blocks: [{ id: 'a', text: 'A' }] })
    expect(JSON.stringify(legacy)).toBe('{"kind":"paragraph","blocks":[{"id":"a","text":"A"}]}')
  })

  test('gaps, overlaps, incomplete coverage, surrogate splits and excessive runs fail before publication', () => {
    for (const runs of [[], [{ start: 1, end: 4 }], [{ start: 0, end: 3 }],
      [{ start: 0, end: 2 }, { start: 2, end: 4 }],
      [{ start: 0, end: 3 }, { start: 2, end: 4 }],
      [{ start: 0, end: 1 }, { start: 3, end: 4 }],
      [{ start: 0, end: 4, textStyle: { fontSize: 0 } }],
    ]) expect(() => normalizePdfTextRuns('A😀B', runs)).toThrow()
    expect(() => normalizePdfTextRuns('x'.repeat(MAX_PDF_TEXT_RUNS + 1),
      Array.from({ length: MAX_PDF_TEXT_RUNS + 1 }, (_, i) => ({ start: i, end: i + 1 })))).toThrow(/count/)
  })

  test('split, selected deletion and insertion retain formatting independently of the old record default', () => {
    const source = mixed()
    const split = splitPdfTextRecord([source], source.id, 4, 6)
    expect(split.records.map(record => record.text)).toEqual(['A😀B', 'EF'])
    expect(split.records[0]?.textRuns).toMatchObject([{ start: 0, end: 3 }, { start: 3, end: 4 }])
    expect(split.records[1]?.textStyle).toMatchObject({ italic: true, strikeout: true })
    expect(split.records[1]?.textRuns).toBeUndefined()
    const insert = replacePdfTextRecordRange(source, 5, 5, 'x')
    expect(insert.text).toBe('A😀BCxDEF')
    expect(pdfTextRecordStyleAt(insert, 5)).toBeUndefined()
    expect(pdfTextRecordStyleAt(insert, 6)).toMatchObject({ italic: true })
    const replace = replacePdfTextRecordRange(source, 1, 6, 'Z')
    expect(replace.text).toBe('AZEF')
    expect(replace.textRuns).toMatchObject([{ start: 0, end: 2, textStyle: { bold: false } }, { start: 2, end: 4, textStyle: { italic: true } }])
    expect(() => replacePdfTextRecordRange(source, 2, 3, 'X')).toThrow(/selection/)
    expect(source.text).toBe('A😀BCDEF')
  })

  test('empty split and deletion inherit an unstyled run without restoring the stale paragraph default', () => {
    const source: PdfParagraphBlock = { id: 'inherited', text: 'AB', textStyle: { bold: true, fontSize: 24 },
      textRuns: [{ start: 0, end: 1 }, { start: 1, end: 2, textStyle: { italic: false } }] }
    const split = splitPdfTextRecord([source], source.id, 0)
    expect(split.records[0]?.text).toBe('')
    expect(split.records[0]?.textStyle).toBeUndefined()
    expect(replacePdfTextRecordRange(source, 0, 2, '').textStyle).toBeUndefined()
    expect(replacePdfTextRecordRanges(source, [{ start: 0, end: 2, text: '' }]).textStyle).toBeUndefined()
    const tail = { ...source, textRuns: [{ start: 0, end: 1, textStyle: { bold: false } }, { start: 1, end: 2 }] }
    const ending = splitPdfTextRecord([tail], tail.id, 2)
    expect(ending.records[1]?.textStyle).toBeUndefined()
    expect(updatePdfTextRecord(ending.records[1]!, 'X').textStyle).toBeUndefined()
  })

  test('ordinary editing, range formatting and whole-record formatting preserve other differences', () => {
    const source = mixed()
    const edited = updatePdfTextRecord(source, 'A😀BCDEFX')
    expect(pdfTextRecordStyleAt(edited, 8)).toMatchObject({ italic: true })
    const range = setPdfTextRecordRangeStyle(edited, 3, 7, { bold: false, underline: true })
    expect(pdfTextRecordStyleAt(range, 4)).toMatchObject({ bold: false, underline: true })
    expect(pdfTextRecordStyleAt(range, 6)).toMatchObject({ bold: false, italic: true, strikeout: true, underline: true })
    expect(pdfTextRecordStyleAt(range, 8)).toMatchObject({ italic: true })
    expect(pdfTextRecordStyleAt(range, 8)?.underline).toBeUndefined()
    const all = setPdfTextRecordStyle(range, { fontFamily: 'Times-Roman' })
    expect(pdfTextRecordRuns(all).every(run => run.textStyle?.fontFamily === 'Times-Roman')).toBe(true)
    expect(pdfTextRecordStyleAt(all, 6)).toMatchObject({ italic: true, strikeout: true })
    expect(() => setPdfTextRecordRangeStyle(source, 2, 3, { bold: true })).toThrow(/selection/)
  })

  test('merging preserves both sides and splitting the join restores their original local typography', () => {
    const source = mixed(), right: PdfParagraphBlock = { id: 'right', text: 'XY', textStyle: { italic: false, fontSize: 18 } }
    const next = deletePdfTextRecordBoundary([source, right], right.id, 'backward', 0)!
    expect(next.id).toBe(source.id)
    expect(next.offset).toBe(source.text.length)
    expect(pdfTextRecordStyleAt(next.records[0]!, 8)).toMatchObject({ italic: false, fontSize: 18 })
    const split = splitPdfTextRecord(next.records, next.id, next.offset)
    expect(pdfTextRecordRuns(split.records[0]!)).toEqual(pdfTextRecordRuns(source))
    expect(split.records[1]).toMatchObject({ text: right.text, textStyle: right.textStyle })
  })

  test('multiple source ranges retain the untouched middle runs and inherit each match independently', () => {
    const source: PdfParagraphBlock = { id: 'text', text: 'cat 😀 middle cat', textRuns: [
      { start: 0, end: 3, textStyle: { bold: true } },
      { start: 3, end: 14, textStyle: { italic: true } },
      { start: 14, end: 17, textStyle: { bold: false, underline: true } },
    ] }
    const edits = [{ start: 0, end: 3, text: 'kitten' }, { start: 14, end: 17, text: 'kitten' }]
    const next = replacePdfTextRecordRanges(source, edits)
    expect(next.text).toBe('kitten 😀 middle kitten')
    expect(next.textRuns).toMatchObject([
      { start: 0, end: 6, textStyle: { bold: true } },
      { start: 6, end: 17, textStyle: { italic: true } },
      { start: 17, end: 23, textStyle: { bold: false, underline: true } },
    ])
    expect(() => replacePdfTextRecordRanges(source, [edits[1]!, edits[0]!])).toThrow(/ranges/)
    const object: PdfContentObject = { ...normalizeContentObject({ kind: 'paragraph', bounds: [0, 0, 1, 1],
      body: { kind: 'paragraph', blocks: [source] } }), id: 'paragraph', basisRotation: 0 }
    expect(applyPdfObjectReplacements([object], new Map([['1', { text: next.text, edits }]]))[0]?.body)
      .toMatchObject({ blocks: [{ text: next.text, textRuns: next.textRuns }] })
    expect(() => applyPdfObjectReplacements([object], new Map([['1', next.text]]))).toThrow(/exact text ranges/)
    expect(() => applyPdfObjectReplacements([object], new Map([['1', { text: 'wrong', edits }]]))).toThrow(/reproduce/)
  })
})
