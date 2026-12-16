import { describe, expect, it } from 'vitest'
import { PDF_READER_PAGE_VIEWPORT, pdfActivePageIndex, pdfPageIntersectsViewport, restorePdfZoom, pdfPageIndexAt, pdfPageSize, pdfThumbnailFitPercent, pdfThumbnailPanDrag, pdfThumbnailZoomDrag, pdfVisiblePageRegions, positionPdfPages, restorePdfScroll, restorePdfScrollLeft, visiblePdfPages } from '../src/features/pdf/pdf-page-viewport.ts'
import { PDF_WORKBENCH_ACTIONS } from '../src/features/pdf/pdf-workbench-actions.ts'
import { PdfWorkbenchHosts, type PdfWorkbenchHost } from '../src/features/pdf/pdf-workbench-hosts.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'

import { pdfPanStep, pdfPanVelocity, pdfPinch } from '../src/features/pdf/pdf-touch-navigation.ts'
import { pdfInputPageIndex, pdfWheelPercent, pdfWheelPage } from '../src/features/pdf/pdf-view-input.ts'

describe('PDF-specific viewport input (pdfs-ui 1.6.3 zd / Ef / Ld)', () => {
  it('scales multiplicatively, ignores lateral deltas and honors wheel units and limits', () => {
    const wheel = (deltaY: number, deltaMode = 0, deltaX = 0) => ({ deltaX, deltaY, deltaMode })
    const up = pdfWheelPercent(100, wheel(-80))
    expect(up).toBeCloseTo(189.648, 2)
    expect(pdfWheelPercent(up, wheel(80))).toBeCloseTo(100)
    expect(pdfWheelPercent(137, wheel(0, 0, 80))).toBe(137)
    expect(pdfWheelPercent(100, wheel(-1, 1))).toBeCloseTo(pdfWheelPercent(100, wheel(-16)))
    expect(pdfWheelPercent(100, wheel(1, 2))).toBe(10)
    expect(pdfWheelPercent(100, { ...wheel(0), wheelDelta: 900 })).toBe(400)
  })
  it('turns only at a vertical page edge and clamps entered page numbers', () => {
    expect(pdfWheelPage(1, 3, 0, 1, 99.7, 100, 200)).toBe(2)
    expect(pdfWheelPage(1, 3, 2, -1, 0, 100, 200)).toBeUndefined()
    expect(pdfWheelPage(1, 3, 0, -1, 0, 100, 200)).toBe(0)
    expect(pdfWheelPage(2, 3, 0, 1, 100, 100, 200)).toBeUndefined()
    expect(['', 0, 2.5, 999].map(n => pdfInputPageIndex(n, 3))).toEqual([undefined, 0, undefined, 2])
  })
})

describe('PDF page viewport', () => {
  const source: PdfPage = { id: 'paper', sourceIndex: 0, width: 240, height: 320, rotation: 0 }

  it('fits the configured reader at up to 100 percent with the release gutter and page gap', () => {
    const viewport = { width: 960, height: 680 }
    const pages = [source, { ...source, id: 'next', sourceIndex: 1 }]
    const { frames, contentWidth } = positionPdfPages(pages, viewport, 'fit-width', PDF_READER_PAGE_VIEWPORT)
    const [first, second] = frames
    expect(first).toMatchObject({ top: 12, percentage: 100 })
    expect(contentWidth).toBeCloseTo(344)
    const bottom = first!.top + first!.height
    expect(second!.top - bottom).toBeCloseTo(24)
    expect(pdfPageIndexAt(frames, bottom + 11)).toBe(0)
    expect(pdfPageIndexAt(frames, bottom + 13)).toBe(1)
    expect(pdfPageSize(source, { ...viewport, width: 184 }, 'fit-width', PDF_READER_PAGE_VIEWPORT).percentage).toBe(50)
    expect(pdfPageSize(source, viewport, 150, PDF_READER_PAGE_VIEWPORT).percentage).toBe(150)
  })

  it('fits rotated mixed paper sizes with the same geometry used for page lookup', () => {
    const viewport = { width: 560, height: 520 }
    const rotated = { ...source, id: 'landscape', rotation: 90 } satisfies PdfPage
    expect(pdfPageSize(rotated, viewport, 'fit-width')).toMatchObject({ width: 512, height: 384 })
    const { frames, contentWidth, contentHeight } = positionPdfPages([source, rotated], viewport, 'fit-page')
    expect(contentWidth).toBe(520)
    expect(frames.map(frame => [frame.id, frame.top, frame.height])).toEqual([['paper', 24, 472], ['landscape', 520, 354]])
    expect(pdfPageIndexAt(frames, 500)).toBe(0)
    expect(pdfPageIndexAt(frames, 509)).toBe(1)
    expect(contentHeight).toBe(898)
  })

  it('keeps the active thumbnail at the threshold and uses visible area on mixed-width pages', () => {
    const frames = [0, 1, 2].map(index => ({ id: String(index), top: 24 + index * 424, index, width: 400, height: 400, percentage: 100 }))
    const view = { width: 448, height: 200 }
    const active = (top: number, current: number) => pdfActivePageIndex(frames, top, view, current)
    expect(active(24, 1)).toBe(0)
    expect(active(341, 0)).toBe(0) // 83px vs 93px, exactly 5 percent
    expect(active(342, 0)).toBe(1)
    expect(active(331, 1)).toBe(1)
    expect(active(330, 1)).toBe(0)
    expect(active(1072, 1)).toBe(2)
    const allVisible = { ...view, height: 1300 }
    expect(pdfActivePageIndex(frames, 0, allVisible, 2)).toBe(2)
    expect(pdfActivePageIndex(frames, 0, allVisible, 1)).toBe(1)
    expect(pdfActivePageIndex(frames, 0, allVisible, -1)).toBe(0)
    frames[0]!.width = 100
    expect(active(320, 0)).toBe(1)
    expect(pdfActivePageIndex([], 0, view, 0)).toBe(-1)
  })

  it('mounts two neighbors on either side of the start-based window and defers offscreen pages', () => {
    const frames = Array.from({ length: 4000 }, (_, index) => ({ id: String(index), index, width: 400,
      height: 100, top: 24 + index * 124, percentage: 100 }))
    const start = frames[100]!.top + 110
    const window = visiblePdfPages(frames, start, 150)
    expect(window.map(frame => frame.index)).toEqual([98, 99, 100, 101, 102, 103, 104])
    expect(window.filter(frame => pdfPageIntersectsViewport(frame, start, 150)).map(frame => frame.index)).toEqual([101, 102])
    expect(visiblePdfPages(frames, 0, 100).length).toBe(3)
    expect(visiblePdfPages(frames, frames.at(-1)!.top, 800).at(-1)?.id).toBe('3999')
  })

  it('restores non-pointer zoom from the active page origin or the reader top edge', () => {
    const pages = [source, { ...source, id: 'second' }]
    const before = positionPdfPages(pages, { width: 440, height: 500 }, 75).frames
    const after = positionPdfPages(pages, { width: 440, height: 500 }, 150).frames
    expect(restorePdfZoom(before, after, 'second', 384, 32, true)).toEqual({ top: 744, left: 64 })
    expect(restorePdfZoom(before, after, 'second', 300, 32, true)).toEqual({ top: 664, left: 64 })
    expect(restorePdfZoom(before, after, 'second', 0, 10, false)).toEqual({ top: 0, left: 10 })
    expect(restorePdfZoom(before, after, 'second', 124, 10, false)).toEqual({ top: 224, left: 10 })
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

  it('sizes the thumbnail viewport by the dominant relative axis and clamps its original top left', () => {
    const geometry = { page: { width: 900, height: 1200 }, viewport: { width: 450, height: 600 }, start: 200 }
    const marker = { x: .49, y: .35, width: .5, height: .5 }, pixels = { width: 60, height: 80 }
    const expand = pdfThumbnailZoomDrag(geometry, marker, pixels, 10, 40)!
    expect(expand.zoom).toBeCloseTo(200 / 1.5)
    expect(expand.region).toEqual({ width: expect.closeTo(.75, 12), height: expect.closeTo(.75, 12),
      x: expect.closeTo(.25, 12), y: expect.closeTo(.25, 12) })
    expect(pdfThumbnailZoomDrag(geometry, marker, pixels, -40, 5)!.zoom).toBe(400)
    expect(pdfThumbnailZoomDrag(geometry, marker, pixels, 600, 0)!.zoom).toBeCloseTo(402 / 450 * 100)
    expect(pdfThumbnailFitPercent({ width: 4000, height: 2000 }, geometry.viewport)).toBeCloseTo(10.05)
    expect(pdfThumbnailFitPercent({ width: 8000, height: 8000 }, geometry.viewport)).toBe(10)
  })

  it('preserves both pan grab offsets and clamps to the displayed page edges', () => {
    const marker = { x: .2, y: .3, width: .4, height: .5 }, rect = { left: 10, top: 20, width: 100, height: 200 }
    expect(pdfThumbnailPanDrag(marker, rect, { x: .1, y: .2 }, 60, 150)).toEqual({ x: .4, y: .45 })
    expect(pdfThumbnailPanDrag(marker, rect, { x: .1, y: .2 }, 1000, -1000)).toEqual({ x: .6, y: 0 })
    expect(pdfThumbnailPanDrag({ x: 0, y: 0, width: 1, height: 1 }, rect, { x: .5, y: .5 }, 1000, 1000)).toEqual({ x: 0, y: 0 })
  })

  it('rejects invalid pan and zoom geometry before producing a view request', () => {
    const marker = { x: .2, y: .3, width: .4, height: .5 }, rect = { left: 10, top: 20, width: 100, height: 200 }
    const geometry = { page: { width: 900, height: 1200 }, viewport: { width: 450, height: 600 }, start: 200 }
    for (const region of [{ ...marker, x: NaN }, { ...marker, x: -.1 }, { ...marker, width: 0 }, { ...marker, y: .9 }]) {
      expect(pdfThumbnailPanDrag(region, rect, { x: .1, y: .2 }, 60, 150)).toBeUndefined()
      expect(pdfThumbnailZoomDrag(geometry, region, rect, 5, 10)).toBeUndefined()
    }
    expect(pdfThumbnailPanDrag(marker, { ...rect, width: 0 }, { x: .1, y: .2 }, 60, 150)).toBeUndefined()
    expect(pdfThumbnailPanDrag(marker, rect, { x: .5, y: .2 }, 60, 150)).toBeUndefined()
    expect(pdfThumbnailPanDrag(marker, rect, { x: .1, y: .2 }, NaN, 150)).toBeUndefined()
    for (const start of [0, -1, NaN, Infinity]) expect(pdfThumbnailZoomDrag({ ...geometry, start }, marker, rect, 5, 10)).toBeUndefined()
    expect(pdfThumbnailZoomDrag({ ...geometry, viewport: { width: 0, height: 600 } }, marker, rect, 5, 10)).toBeUndefined()
    expect(pdfThumbnailZoomDrag(geometry, marker, { width: 0, height: 10 }, 5, 10)).toBeUndefined()
    expect(pdfThumbnailZoomDrag(geometry, marker, rect, NaN, 10)).toBeUndefined()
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
    const regions = pdfVisiblePageRegions(frames, { left: 0, top: 304, width: 400, height: 100 }, 368)
    expect(regions.get('paper')).toEqual({ x: 0, y: .875, width: 1, height: .125 })
    expect(regions.get('rotated')).toEqual({ x: 0, y: 0, width: 1, height: 36 / 240 })
    expect(pdfVisiblePageRegions(frames, { left: 0, top: 345, width: 400, height: 10 }, 368).size).toBe(0)
  })

  it('keeps a single-page reading position through zoom and refuses a different selected page', () => {
    const before = positionPdfPages([source], { width: 400, height: 500 }, 150).frames
    const after = positionPdfPages([source], { width: 400, height: 500 }, 300).frames
    expect(restorePdfScroll(before, after, 120, 500, 500)).toBe(280)
    expect(restorePdfScroll(before, [{ ...after[0]!, id: 'different-page' }], 120, 500, 500)).toBeUndefined()
  })
})

describe('PDF workbench command ownership', () => {
  it('retains only the bound request identity for private browser clipboard data', () => {
    const routing = new PdfWorkbenchHosts(), calls: unknown[] = []
    const gestures = new WeakMap<object, string>()
    const host: PdfWorkbenchHost = { current: () => true, focused: () => true, capture: () => () => true,
      run: (_id, request) => { calls.push(gestures.get(request)); return true } }
    routing.bind('doc', host)
    const explicit = routing.forHost({ unitId: 'doc' }, host)
    gestures.set(explicit, 'native paste')
    routing.run(PDF_WORKBENCH_ACTIONS.paste, { ...explicit })
    routing.run(PDF_WORKBENCH_ACTIONS.paste, explicit)
    expect(calls).toEqual([undefined, 'native paste'])
  })

  it('routes a bounded object nudge and detects reentrant direction changes', () => {
    const routing = new PdfWorkbenchHosts(), calls: unknown[] = []
    const host: PdfWorkbenchHost = { focused: () => true, current: () => true, capture: () => () => true,
      run: (_, params) => { calls.push([params.direction, params.step]); return true } }
    routing.bind('doc', host)
    const params = { unitId: 'doc', direction: 'right', step: 10 }
    const captured = routing.capture(params)
    expect(routing.run(PDF_WORKBENCH_ACTIONS.nudgeObject, params)).toBe(true)
    expect(calls).toEqual([['right', 10]])
    params.direction = 'up'
    expect(() => captured.assertCurrent()).toThrow(/context changed/)
    for (const change of [{ step: 0 }, { step: -1 }, { direction: 'diagonal' }]) {
      expect(() => routing.run(PDF_WORKBENCH_ACTIONS.nudgeObject, { ...params, ...change })).toThrow(/parameters/)
    }
  })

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

  it('does not resurrect captured requests when the same view rebinds', () => {
    const routing = new PdfWorkbenchHosts()
    const host: PdfWorkbenchHost = { current: () => true, focused: () => true, capture: () => () => true, run: () => true }
    const request = () => routing.forHost({ unitId: 'doc' }, host)
    const orphan = request(), first = routing.bind('doc', host), second = routing.bind('doc', host)
    const bound = request(), captured = routing.capture({ unitId: 'doc' })
    expect(routing.run(PDF_WORKBENCH_ACTIONS.next, orphan)).toBe(false)
    first.dispose(); first.dispose()
    expect(routing.run(PDF_WORKBENCH_ACTIONS.next, bound)).toBe(true)
    second.dispose(); routing.bind('doc', host)
    expect(routing.run(PDF_WORKBENCH_ACTIONS.next, bound)).toBe(false)
    expect(() => captured.assertCurrent()).toThrow(/context changed/)
  })

  it('allows headless output but never silently skips an ambiguous mounted draft', () => {
    const routing = new PdfWorkbenchHosts(), prepared: string[] = []
    let focused = ''
    const host = (name: string): PdfWorkbenchHost => ({ current: () => true, focused: () => focused === name,
      capture: () => () => true, run: () => true, prepareOutput: () => { prepared.push(name); return true } })
    expect(routing.prepareOutput('doc')).toBe(true)
    routing.bind('doc', host('left')); routing.bind('doc', host('right'))
    expect(routing.prepareOutput('doc')).toBe(false)
    focused = 'right'
    expect(routing.prepareOutput('doc')).toBe(true)
    expect(prepared).toEqual(['right'])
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

it('captures the annotation frame independently of caller changes and rejects mixed transform requests', () => {
  const routing = new PdfWorkbenchHosts()
  const host: PdfWorkbenchHost = { focused: () => true, current: () => true, capture: () => () => true, run: () => true }
  routing.bind('doc', host)
  const bounds: [number, number, number, number] = [.1, .2, .6, .7]
  const input = { unitId: 'doc', pageId: 'page', objectId: 'ink', annotationPlacement: { angle: 32, bounds } }
  const captured = routing.capture(input), request = routing.forHost(input, host)
  bounds[0] = .3
  expect(() => captured.assertCurrent()).toThrow(/changed/)
  expect(request.annotationPlacement?.bounds[0]).toBe(.1)
  expect(Object.isFrozen(request.annotationPlacement?.bounds)).toBe(true)
  expect(() => routing.capture({ ...input, value: 'flip-horizontal' })).toThrow()
  expect(() => routing.capture({ ...input, objectId: undefined })).toThrow()
  bounds[3] = .1
  expect(() => routing.capture(input)).toThrow()
})


describe('Mobile PDF viewport', () => {
  it('keeps the initial scale across frames, updates the midpoint even at a limit and handles coincident contacts', () => {
    const start = pdfPinch({ x: 10, y: 0 }, { x: 40, y: 40 }, 125)
    expect(start.distance).toBe(50)
    expect(pdfPinch({ x: 20, y: 0 }, { x: 80, y: 80 }, start)).toMatchObject({ x: 50, y: 40, percent: 250 })
    expect(pdfPinch({ x: 10, y: 0 }, { x: 410, y: 0 }, start)).toMatchObject({ x: 210, percent: 400 })
    const equal = pdfPinch({ x: 4, y: 4 }, { x: 4, y: 4 }, start)
    expect(equal.percent).toBe(10)
    expect(pdfPinch({ x: 0, y: 1 }, { x: 0, y: 3 }, equal).percent).toBe(20)
  })
  it('weights recent samples and caps speed and the duration of an inertial frame', () => {
    const v = pdfPanVelocity([{ x: 9, y: 9, time: 0 }, { x: 1, y: -6, time: 21 }, { x: 3, y: -7, time: 101 }])
    expect(pdfPanVelocity([{ x: 1, y: -6, time: 21 }, { x: 3, y: -7, time: 101 }, { x: 0, y: 0, time: 190 }])).toEqual(v)
    expect(v).toEqual({ x: 2.6, y: -4 })
    expect(pdfPanStep(v, 1000)).toEqual(pdfPanStep(v, 32))
    const a = pdfPanStep(v, 16), b = pdfPanStep(a.velocity, 16)
    expect(a.dx + b.dx).toBeCloseTo(pdfPanStep(v, 32).dx)
    expect(b.velocity.y).toBeGreaterThan(v.y)
  })
})
