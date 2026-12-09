import { describe, expect, it } from 'vitest'
import { pdfPageIndexAt, pdfPageSize, pdfVisiblePageRegions, positionPdfPages, restorePdfScroll, restorePdfScrollLeft, visiblePdfPages } from '../src/features/pdf/pdf-page-viewport.ts'
import { PDF_WORKBENCH_ACTIONS } from '../src/features/pdf/pdf-workbench-actions.ts'
import { PdfWorkbenchHosts, type PdfWorkbenchHost } from '../src/features/pdf/pdf-workbench-hosts.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'

describe('PDF page viewport', () => {
  const source: PdfPage = { id: 'paper', sourceIndex: 0, width: 240, height: 320, rotation: 0 }

  it('fits rotated mixed paper sizes with the same geometry used for page lookup', () => {
    const viewport = { width: 560, height: 520 }
    const rotated = { ...source, id: 'landscape', rotation: 90 } satisfies PdfPage
    expect(pdfPageSize(rotated, viewport, 'fit-width')).toMatchObject({ width: 520, height: 390 })
    const { frames, contentWidth, contentHeight } = positionPdfPages([source, rotated], viewport, 'fit-page')
    expect(contentWidth).toBe(520)
    expect(frames.map(frame => [frame.id, frame.top, frame.height])).toEqual([['paper', 20, 480], ['landscape', 516, 360]])
    expect(pdfPageIndexAt(frames, 500)).toBe(0)
    expect(pdfPageIndexAt(frames, 509)).toBe(1)
    expect(contentHeight).toBe(896)
  })

  it('mounts all pages that intersect the viewport and at most one neighbor on each side', () => {
    const pages = Array.from({ length: 4_000 }, (_, index): PdfPage => ({
      id: String(index), sourceIndex: index, width: 1, height: 1, rotation: 0,
    }))
    const { frames } = positionPdfPages(pages, { width: 1200, height: 800 }, 10)
    const visible = visiblePdfPages(frames, 1_000, 800)
    const intersecting = frames.filter(frame => frame.top < 1800 && frame.top + frame.height > 1000)
    expect(intersecting.every(frame => visible.includes(frame))).toBe(true)
    expect(visible.length - intersecting.length).toBeLessThanOrEqual(2)
    expect(visiblePdfPages(frames, frames.at(-1)!.top, 800).at(-1)?.id).toBe('3999')
  })

  it('keeps the horizontal reading fraction when zoom or sidebar width changes', () => {
    const [from] = positionPdfPages([source], { width: 400, height: 500 }, 150).frames
    const [to] = positionPdfPages([source], { width: 300, height: 500 }, 300).frames
    // 90px of scroll places the old center 30px right of the strip midpoint.
    expect(restorePdfScrollLeft(from!, to!, 90, 520, 1000, 400, 300)).toBe(410)
    expect(restorePdfScrollLeft(to!, from!, 410, 1000, 520, 300, 600)).toBe(0)
  })

  it('preserves the reading position within the same page when the sidebar or zoom changes', () => {
    const pages = [source, { ...source, id: 'second' }]
    const before = positionPdfPages(pages, { width: 600, height: 500 }, 75).frames
    const after = positionPdfPages(pages, { width: 440, height: 500 }, 150).frames
    const top = before[1]!.top + 16
    expect(restorePdfScroll(before, after, top, 500, 500)).toBe(after[1]!.top + 96)
  })

  it('clips thumbnail reading rectangles to both viewport axes and excludes prefetched neighbors', () => {
    const frames = [
      { id: 'above', index: 0, top: 20, width: 600, height: 600, percentage: 100 },
      { id: 'reading', index: 1, top: 636, width: 800, height: 1000, percentage: 100 },
      { id: 'below', index: 2, top: 1652, width: 600, height: 600, percentage: 100 },
    ]
    const regions = pdfVisiblePageRegions(frames, { left: 220, top: 836, width: 400, height: 500 }, 840)
    expect([...regions.keys()]).toEqual(['reading'])
    expect(regions.get('reading')).toEqual({ x: .25, y: .2, width: .5, height: .5 })
    expect(pdfVisiblePageRegions(frames, { left: 0, top: 0, width: 0, height: 500 }, 840).size).toBe(0)
  })

  it('maps the visible part of each mixed rotated frame without acquiring a region in the page gap', () => {
    const frames = positionPdfPages([source, { ...source, id: 'rotated', rotation: 90 }], { width: 400, height: 500 }, 75).frames
    const regions = pdfVisiblePageRegions(frames, { left: 0, top: 300, width: 400, height: 100 }, 360)
    expect(regions.get('paper')).toEqual({ x: 0, y: .875, width: 1, height: .125 })
    expect(regions.get('rotated')).toEqual({ x: 0, y: 0, width: 1, height: 64 / 240 })
    expect(pdfVisiblePageRegions(frames, { left: 0, top: 341, width: 400, height: 10 }, 360).size).toBe(0)
  })

  it('keeps a single-page reading position through zoom and refuses a different selected page', () => {
    const before = positionPdfPages([source], { width: 400, height: 500 }, 150).frames
    const after = positionPdfPages([source], { width: 400, height: 500 }, 300).frames
    expect(restorePdfScroll(before, after, 120, 500, 500)).toBe(284)
    expect(restorePdfScroll(before, [{ ...after[0]!, id: 'different-page' }], 120, 500, 500)).toBeUndefined()
  })
})

describe('PDF workbench command ownership', () => {
  it('copies batch page selections and rejects mutation during command callbacks', () => {
    const routing = new PdfWorkbenchHosts(), received: Readonly<{ pageIds?: readonly string[] }>[] = []
    const host: PdfWorkbenchHost = { current: () => true, focused: () => true, capture: () => () => true,
      run: (_action, params) => { received.push(params); return true } }
    routing.bind('doc', host)
    const input = { unitId: 'doc', pageIds: ['second', 'first'] }
    const explicit = routing.forHost(input, host)
    input.pageIds.reverse()
    routing.run(PDF_WORKBENCH_ACTIONS.reorderPages, explicit)
    expect(received[0]?.pageIds).toEqual(['second', 'first'])
    expect(Object.isFrozen(received[0]?.pageIds)).toBe(true)
    const captured = routing.capture(input)
    input.pageIds.push('third')
    expect(() => captured.assertCurrent()).toThrow(/context changed/)
    for (const pageIds of [[], ['one', 'one'], [' '], [1], Array.from({ length: 4001 }, (_, index) => String(index))]) {
      expect(() => routing.run(PDF_WORKBENCH_ACTIONS.reorderPages, { unitId: 'doc', pageIds })).toThrow(/parameters/)
    }
  })

  it('preserves UTF-16 editor selections through explicit and public command routing', () => {
    const routing = new PdfWorkbenchHosts()
    const calls: unknown[] = []
    const host: PdfWorkbenchHost = {
      current: () => true, focused: () => true, capture: () => () => true,
      run: (action, params) => { calls.push([action, params.selectionStart, params.selectionEnd]); return true },
    }
    routing.bind('doc', host)
    const params = { unitId: 'doc', selectionStart: 2, selectionEnd: 7 }
    routing.run(PDF_WORKBENCH_ACTIONS.splitTextRecord, routing.forHost(params, host))
    routing.run(PDF_WORKBENCH_ACTIONS.deleteTextRecordBoundary, { ...params, value: 'backward' })
    expect(calls).toEqual([
      [PDF_WORKBENCH_ACTIONS.splitTextRecord, 2, 7], [PDF_WORKBENCH_ACTIONS.deleteTextRecordBoundary, 2, 7],
    ])
    const captured = routing.capture(params)
    params.selectionEnd = 8
    expect(() => captured.assertCurrent()).toThrow(/context changed/)
    for (const invalid of [{ selectionStart: -1 }, { selectionEnd: 1.5 }, { selectionStart: 8, selectionEnd: 2 }]) {
      expect(() => routing.run(PDF_WORKBENCH_ACTIONS.splitTextRecord, { unitId: 'doc', ...invalid })).toThrow(/parameters/)
    }
  })

  it('uses the focused view for public operations and honors the explicit source view for toolbar calls', () => {
    const routing = new PdfWorkbenchHosts()
    const calls: string[] = []
    const host = (name: string, focused: boolean): PdfWorkbenchHost => ({
      current: () => true, focused: () => focused, capture: () => () => true,
      run: () => { calls.push(name); return true },
    })
    const first = host('first', false)
    const second = host('second', true)
    const registration = routing.bind('doc', first)
    routing.bind('doc', second)
    const explicit = routing.forHost({ unitId: 'doc' }, first)
    expect(routing.run(PDF_WORKBENCH_ACTIONS.next, { unitId: 'doc' })).toBe(true)
    expect(routing.run(PDF_WORKBENCH_ACTIONS.next, explicit)).toBe(true)
    registration.dispose()
    expect(routing.run(PDF_WORKBENCH_ACTIONS.next, explicit)).toBe(false)
    expect(calls).toEqual(['second', 'first'])
  })

  it('rejects reentrant changes to the view, selected context or request before a command applies', () => {
    const routing = new PdfWorkbenchHosts()
    let selection = 0
    const host: PdfWorkbenchHost = {
      current: () => true, focused: () => true,
      capture: () => { const before = selection; return () => selection === before }, run: () => true,
    }
    routing.bind('doc', host)
    const input = { unitId: 'doc', index: 1 }
    const first = routing.capture(input)
    input.index = 2
    expect(() => first.assertCurrent()).toThrow(/context changed/)
    const second = routing.capture(input)
    selection++
    expect(() => second.assertCurrent()).toThrow(/context changed/)
    const third = routing.capture(input)
    routing.close('doc')
    expect(() => third.assertCurrent()).toThrow(/context changed/)
  })
})
