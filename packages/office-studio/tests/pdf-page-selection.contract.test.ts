import { describe, expect, it } from 'vitest'
import { createPdfRasterQueue } from '../src/components/pdf/pdf-raster-queue.ts'
import { pdfPageFilePlan } from '../src/components/pdf/pdf-page-file-plan.ts'
import { nativePdfDownload } from '../src/features/pdf/pdf-download-model.ts'
import { pdfPrintPages } from '../src/features/pdf/pdf-print.ts'
import { pdfSelectedPageIndices, pdfThumbnailWindow, pdfThumbnailReveal, dropPdfPageSelection, pdfThumbnailSelection, reconcilePdfThumbnailSelection, stepPdfPageSelection } from '../src/features/pdf/pdf-page-selection.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'

describe('PDF organizer selected-page movement', () => {
  const pages: PdfPage[] = ['a', 'b', 'c', 'd', 'e'].map((id, sourceIndex) => ({ id, sourceIndex, width: 200, height: 300, rotation: 0 }))
  it('keeps requested physical pages through grouping, download and reversed print copies after reorder', () => {
    const moved = [...pages].reverse(), pageIds = ['b', 'e', 'c']
    expect(pdfSelectedPageIndices(moved, pageIds)).toEqual([3, 0, 2])
    expect(nativePdfDownload('docx', moved, { pageIds }).pages.map(p => p.pageNumber)).toEqual([4, 1, 3])
    expect(pdfPageFilePlan(moved, 'a', { scope: 'selection', pageIds, ranges: '', groupSize: 2 })).toEqual([['b', 'e'], ['c']])
    expect(pdfPageFilePlan(moved, 'a', { scope: 'even', ranges: '' })).toEqual([['d', 'b']])
    expect(pdfPrintPages(moved, { pageIds, reverse: true, copies: 2 }).map(p => p.id)).toEqual(['c', 'e', 'b', 'c', 'e', 'b'])
    expect(pageIds).toEqual(['b', 'e', 'c'])
  })
  it('binds tagged archive descriptions to selected stable IDs before crossing the worker boundary', () => {
    const pageIds = ['e', 'a'], first = { pageId: 'a', altText: '首页' }, last = { pageId: 'e', altText: '尾页' }
    const archiveTags = { language: 'zh-CN', pages: [first, last] }
    const output = nativePdfDownload('pdfa', pages, { pageIds, archiveTags })
    expect(output.archiveTags).toEqual({ language: 'zh-CN', descriptions: ['尾页', '首页'] })
    const multilingual = { ...archiveTags, pages: [{ ...first, language: 'zh-Hant' }, last] }
    const sections = { ...archiveTags, pages: [first, { ...last, sectionTitle: '第一章' }] }
    expect(nativePdfDownload('pdfa', pages, { pageIds, archiveTags: sections }).archiveTags?.sectionTitles).toEqual(['第一章', null])
    for (const sectionTitle of [' ', '\u0085', 'a\0b', 'x'.repeat(8193)]) {
      expect(() => nativePdfDownload('pdfa', pages, { pageIds, archiveTags: {
        ...archiveTags, pages: [first, { ...last, sectionTitle }],
      } })).toThrow()
    }
    expect(nativePdfDownload('pdfa', pages, { pageIds, archiveTags: multilingual }).archiveTags?.pageLanguages)
      .toEqual([null, 'zh-Hant'])
    expect(() => nativePdfDownload('pdfa', pages, { pageIds, archiveTags: {
      ...archiveTags, pages: [first, { ...last, language: 'zh--CN' }],
    } })).toThrow(/语言/)
    const transcribed = { ...archiveTags, pages: archiveTags.pages.map(page => page.altText === '首页'
      ? { ...page, actualText: '正文第一行\n正文第二行' } : page) }
    expect(nativePdfDownload('pdfa', pages, { pageIds, archiveTags: transcribed }).archiveTags?.actualTexts)
      .toEqual([null, '正文第一行\n正文第二行'])
    for (const altText of ['\u0085', '\uFEFF \t\u0085']) {
      expect(() => nativePdfDownload('pdfa', pages, { pageIds, archiveTags: {
        language: 'en', pages: [last, { ...first, altText }],
      } })).toThrow()
    }
    expect(() => nativePdfDownload('txt', pages, { pageIds, archiveTags })).toThrow()
    for (const invalid of [{ language: 'en--US' }, { pages: [first, first] }, { pages: [last] },
      { pages: [last, { ...first, altText: ' ' }] }, { pages: [last, { ...first, pageId: 'd' }] }]) {
      expect(() => nativePdfDownload('pdfa', pages, { pageIds, archiveTags: { ...archiveTags, ...invalid } })).toThrow()
    }
  })
  it('never expands invalid or missing selection into a whole-document job', () => {
    for (const pageIds of [[], new Array<string>(1), ['a', 'a'], ['a', 'missing']]) {
      expect(() => nativePdfDownload('pdfa', pages, { pageIds })).toThrow()
      expect(() => pdfPrintPages(pages, { scope: 'selection', pageIds })).toThrow()
    }
    expect(() => pdfPrintPages(pages, { scope: 'selection' })).toThrow()
    expect(() => pdfPrintPages(pages, { scope: 'all', pageIds: ['a'] })).toThrow()
  })
  it('initially selects the active page and keeps a surviving group when the reading page changes', () => {
    const initial = reconcilePdfThumbnailSelection(pages, new Set(), '', 'b')
    expect([...initial.ids]).toEqual(['b'])
    expect(initial.anchor).toBe('b')
    const next = reconcilePdfThumbnailSelection(pages, new Set(['d', 'b', 'missing']), 'missing', 'a')
    expect([...next.ids]).toEqual(['b', 'd'])
    expect(next.anchor).toBe('d')
    const remaining = reconcilePdfThumbnailSelection(pages.filter(page => page.id !== 'b'), new Set(['b']), 'b', 'c')
    expect([...remaining.ids]).toEqual(['c'])
    expect(remaining.anchor).toBe('c')
    expect([...reconcilePdfThumbnailSelection(pages, new Set(), '', 'missing').ids]).toEqual([])
  })
  it('extends backwards from the last toggle and does not union a Ctrl+Shift range', () => {
    const first = pdfThumbnailSelection(pages, new Set(), '', 'e')
    const next = pdfThumbnailSelection(pages, first.ids, first.anchor, 'd', true)
    expect([...next.ids]).toEqual(['d', 'e'])
    const back = pdfThumbnailSelection(pages, next.ids, next.anchor, 'b', true, true)
    expect([...back.ids]).toEqual(['b', 'c', 'd'])
    expect(back.anchor).toBe('d')
    expect([...pdfThumbnailSelection(pages, back.ids, back.anchor, 'b', true).ids]).toEqual(['c', 'd'])
  })
  it('moves contiguous and disjoint selections as one group in document order', () => {
    expect(stepPdfPageSelection(pages, ['b', 'c'], -1)).toEqual(['b', 'c', 'a', 'd', 'e'])
    expect(stepPdfPageSelection(pages, ['b', 'c'], 1)).toEqual(['a', 'd', 'b', 'c', 'e'])
    expect(stepPdfPageSelection(pages, ['d', 'b'], 1)).toEqual(['a', 'c', 'e', 'b', 'd'])
    expect(stepPdfPageSelection(pages, ['d', 'b'], -1)).toEqual(['b', 'd', 'a', 'c', 'e'])
    expect(pages.map(page => page.id)).toEqual(['a', 'b', 'c', 'd', 'e'])
  })
  it('drops in document order and ignores stale, self and unchanged destinations', () => {
    expect(dropPdfPageSelection(pages, new Set(['d', 'b']), 'e', true)).toEqual(['a', 'c', 'e', 'b', 'd'])
    expect(dropPdfPageSelection(pages, new Set(['d', 'b']), 'a', false)).toEqual(['b', 'd', 'a', 'c', 'e'])
    for (const [ids, target, after] of [
      [['a', 'b'], 'c', false], [['a'], 'a', true], [['missing'], 'c', true], [['b'], 'missing', true],
    ] as const) expect(dropPdfPageSelection(pages, new Set<string>(ids), target, after)).toBeUndefined()
  })
  it('rejects stale selections and moves beyond the document edge', () => {
    for (const ids of [[], ['missing'], ['b', 'b'], ['b', 'missing']]) {
      expect(stepPdfPageSelection(pages, ids, 1)).toBeUndefined()
    }
    expect(stepPdfPageSelection(pages, ['a', 'c'], -1)).toBeUndefined()
    expect(stepPdfPageSelection(pages, ['b', 'e'], 1)).toBeUndefined()
    expect(stepPdfPageSelection(pages, pages.map(page => page.id), 1)).toBeUndefined()
  })
})


describe('PDF thumbnail viewport and mobile selection', () => {
  it('clips overscan on each edge and clamps stale positions when the page count shrinks', () => {
    expect(pdfThumbnailWindow(0, 5000, 420)).toEqual({ start: 0, end: 0, visibleStart: 0, visibleEnd: 0 })
    expect(pdfThumbnailWindow(40, 0, 420)).toEqual({ start: 0, end: 5, visibleStart: 0, visibleEnd: 2 })
    expect(pdfThumbnailWindow(40, 2101, 420)).toEqual({ start: 7, end: 16, visibleStart: 10, visibleEnd: 13 })
    expect(pdfThumbnailWindow(8, 2101, 420)).toEqual({ start: 3, end: 8, visibleStart: 6, visibleEnd: 8 })
    expect(pdfThumbnailReveal(40, 11, 2101, 420)).toBe(2101)
    expect(pdfThumbnailReveal(40, 10, 2101, 420)).toBe(2100)
    expect(pdfThumbnailReveal(40, 12, 2101, 420)).toBe(2310)
    expect(pdfThumbnailReveal(8, 7, 2101, 420)).toBe(1260)
    expect(pdfThumbnailReveal(8, 7, 1260, 2000)).toBe(0)
  })
  it('allows the mobile selection to stay empty until Done', () => {
    const pages = [{ id: 'a', sourceIndex: 0, width: 100, height: 100, rotation: 0 }] satisfies PdfPage[]
    const empty = reconcilePdfThumbnailSelection(pages, new Set(['removed']), 'removed', 'a', true)
    expect(empty.ids.size).toBe(0)
    expect([...reconcilePdfThumbnailSelection(pages, empty.ids, empty.anchor, 'a', false).ids]).toEqual(['a'])
  })
  it('reprioritizes pending thumbnails after scrolling without preempting the running page', async () => {
    const queue = createPdfRasterQueue(), signal = new AbortController().signal, order: string[] = []
    let release!: () => void, visible = 'a'
    const busy = queue.run(() => new Promise<void>(resolve => { release = resolve }), signal, false)
    const append = (id: string) => queue.run(async () => order.push(id), signal, true, () => visible !== id)
    const renders = [append('a'), append('b'), append('c'), queue.run(async () => order.push('main'), signal, false)]
    visible = 'c'
    release()
    await Promise.all([busy, ...renders])
    expect(order).toEqual(['main', 'c', 'a', 'b'])
  })
})
