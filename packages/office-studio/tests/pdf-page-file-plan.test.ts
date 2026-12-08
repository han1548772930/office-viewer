import { describe, expect, test } from 'vitest'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'
import { pdfAppendIndex, pdfPageFilePlan } from '../src/components/pdf/pdf-page-file-plan.ts'

const pages: readonly PdfPage[] = ['p1', 'p2', 'p3', 'p4', 'p5'].map((id, sourceIndex) => ({ id, sourceIndex, width: 240, height: 320, rotation: 0 }))

describe('native PDF page file selection', () => {
  test('positions external PDF pages around the stable reference identity', () => {
    expect(pdfAppendIndex(pages, 'p2', 'before')).toBe(1)
    expect(pdfAppendIndex(pages, 'p2', 'after')).toBe(2)
    expect(pdfAppendIndex(pages, 'removed', 'end')).toBe(5)
    expect(() => pdfAppendIndex(pages, 'removed', 'before')).toThrow()
  })

  test('extracts one scope and splits the selected pages in document order without duplicating overlaps', () => {
    expect(pdfPageFilePlan(pages, 'p3', { scope: 'current', ranges: '' })).toEqual([['p3']])
    expect(pdfPageFilePlan(pages, 'p3', { scope: 'custom', ranges: '4-,1,4', groupSize: 2 })).toEqual([['p1', 'p4'], ['p5']])
    expect(() => pdfPageFilePlan(pages, 'p3', { scope: 'custom', ranges: '' })).toThrow()
    expect(() => pdfPageFilePlan(pages, 'p3', { scope: 'all', ranges: '', groupSize: 0 })).toThrow()
  })
})
