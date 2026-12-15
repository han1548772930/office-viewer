import { describe, expect, it } from 'vitest'
import { normalizePdfDestination, pdfDestinationView, pdfFitSurplus } from '../src/features/pdf/pdf-destination.ts'
import { normalizePdfLinkTarget } from '../src/features/pdf/pdf-link-model.ts'
import { nativePdfOutlineEdits, snapshotPdfOutlineChange } from '../src/features/pdf/pdf-outline-model.ts'
import { PdfWorkbenchHosts, type PdfWorkbenchHost } from '../src/features/pdf/pdf-workbench-hosts.ts'
import { PDF_WORKBENCH_ACTIONS } from '../src/features/pdf/pdf-workbench-actions.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'

const page: PdfPage = { id: 'target', sourceIndex: 2, width: 600, height: 800, rotation: 0 }
const viewport = { width: 840, height: 640 }

describe('PDF precise page destinations', () => {
  it('rejects missing, reversed, out-of-page and non-finite measured edges before deriving zoom', () => {
    const sparse: [number, number, number, number] = [0, 0, 1, 1]
    Reflect.deleteProperty(sparse, '1')
    for (const box of [sparse, [0, 0, Infinity, 1], [0, .5, 1, .5], [.3, .1, .2, 1], [-.1, 0, .8, 1]] as const) {
      expect(() => pdfDestinationView({ kind: 'fit-bounds' }, page, viewport, 20, box)).toThrow(TypeError)
    }
    expect(() => normalizePdfDestination({ kind: 'fit-rectangle', bounds: sparse })).toThrow(TypeError)
  })
  it.each([
    { rotation: 0, point: { x: .2, y: .3 } }, { rotation: 90, point: { x: .7, y: .2 } },
    { rotation: 180, point: { x: .8, y: .7 } }, { rotation: 270, point: { x: .3, y: .8 } },
  ] as const)('transforms author axes at $rotation degrees without rounding the target', ({ rotation, point }) => {
    const view = pdfDestinationView({ kind: 'xyz', left: .2, top: .7, zoom: 2 }, { ...page, rotation }, viewport, 20)
    expect(view.x).toBeCloseTo(point.x)
    expect(view.y).toBeCloseTo(point.y)
    expect(view.zoom).toBe(200)
  })
  it('preserves null components, rotates the unchanged axis and interprets zero zoom as unchanged', () => {
    const destination = normalizePdfDestination({ kind: 'xyz', left: null, top: .6, zoom: 0 })
    expect(pdfDestinationView(destination, { ...page, rotation: 90 }, viewport, 20)).toEqual({ x: .6, y: null, zoom: undefined })
    expect(pdfDestinationView({ kind: 'fit-width', top: null }, page, viewport, 20)).toEqual({ x: 0, y: null, zoom: 100 })
    expect(pdfDestinationView({ kind: 'fit-height', left: null }, page, viewport, 20)).toEqual({ x: null, y: 0, zoom: 56.25 })
    expect(pdfDestinationView({ kind: 'fit-width', top: .5 }, { ...page, rotation: 90 }, viewport, 20)).toEqual({ x: .5, y: 0, zoom: 75 })
  })
  it('centers FitR in the surplus axis after rotation and never centers XYZ', () => {
    const target = { kind: 'fit-rectangle' as const, bounds: [.1, .25, .6, .5] as const }
    const paper = { width: 1600, height: 1200 }
    expect(pdfFitSurplus(target, 90, paper, viewport, 20)).toEqual({ x: 200, y: 0 })
    expect(pdfFitSurplus(target, 0, paper, viewport, 20)).toEqual({ x: 0, y: 150 })
    expect(pdfFitSurplus({ kind: 'xyz', left: null, top: null, zoom: null }, 0, page, viewport, 20)).toEqual({ x: 0, y: 0 })
  })
  it('fits only the requested target page or rotated target rectangle', () => {
    expect(pdfDestinationView({ kind: 'fit' }, page, viewport, 20)).toEqual({ x: 0, y: 0, zoom: 56.25 })
    expect(pdfDestinationView({ kind: 'fit-rectangle', bounds: [.25, .25, .75, .75] }, { ...page, rotation: 90 }, viewport, 20))
      .toEqual({ x: .25, y: .25, zoom: 150 })
  })
  it('fits displayed ink, preserves null native axes and centers only the two-axis fit', () => {
    const box = [.125, .25, .625, .75] as const
    const full = normalizePdfDestination({ kind: 'fit-bounds' })
    expect(() => pdfDestinationView(full, page, viewport, 20)).toThrow()
    expect(pdfDestinationView(full, page, viewport, 20, box)).toEqual({ x: .125, y: .25, zoom: 112.5 })
    expect(pdfFitSurplus(full, 0, { width: 900, height: 1200 }, viewport, 20, box)).toEqual({ x: 175, y: 0 })
    expect(pdfDestinationView({ kind: 'fit-bounds-width', top: null }, page, viewport, 20, box))
      .toEqual({ x: .125, y: null, zoom: 200 })
    expect(pdfDestinationView({ kind: 'fit-bounds-height', left: .25 }, { ...page, rotation: 270 }, viewport, 20, box))
      .toEqual({ x: .125, y: .75, zoom: 150 })
    expect(pdfDestinationView({ kind: 'fit-bounds-width', top: .75 }, { ...page, rotation: 90 }, viewport, 20, box))
      .toEqual({ x: .75, y: .25, zoom: 150 })
  })
  it.each([null, {}, { kind: 'fit-bounds-width' }, { kind: 'fit-bounds-height', left: Infinity }, { kind: 'xyz', left: 0, top: Infinity, zoom: null },
    { kind: 'xyz', left: null, top: null, zoom: -1 }, { kind: 'fit-width', top: '2' },
    { kind: 'fit-rectangle', bounds: [1, 0, 0, 1] }, { kind: 'fit-rectangle', bounds: [-Number.MAX_VALUE, 0, Number.MAX_VALUE, 1] }])
  ('rejects malformed destination data %j', value => { expect(() => normalizePdfDestination(value)).toThrow(/destination/) })
  it('snapshots destination parameters and rejects reentrant mutation before routing', () => {
    const hosts = new PdfWorkbenchHosts(), calls: unknown[] = []
    const host: PdfWorkbenchHost = { current: () => true, focused: () => true, capture: () => () => true,
      run: (_action, params) => { calls.push(params.destination); return true } }
    hosts.bind('pdf', host)
    const input = { unitId: 'pdf', pageId: 'target', destination: { kind: 'fit-rectangle' as const, bounds: [0, .1, .8, .9] as [number, number, number, number] } }
    const captured = hosts.capture(input), explicit = hosts.forHost(input, host)
    input.destination.bounds[1] = .2
    expect(() => captured.assertCurrent()).toThrow(/context changed/)
    hosts.run(PDF_WORKBENCH_ACTIONS.goToPage, explicit)
    expect(calls).toEqual([{ kind: 'fit-rectangle', bounds: [0, .1, .8, .9] }])
    expect(Object.isFrozen(explicit.destination)).toBe(true)
  })
  it('keeps page identity and normalized destinations in authored links and outline edits', () => {
    const destination = { kind: 'xyz' as const, left: .2, top: .8, zoom: 1.5 }
    expect(normalizePdfLinkTarget({ kind: 'page', pageId: page.id, destination })).toEqual({ kind: 'page', pageId: page.id, destination })
    const edits = nativePdfOutlineEdits([
      { kind: 'add', id: 'office-outline-new', parentId: null, index: 0, title: 'Target', pageId: page.id, destination },
      { kind: 'update', id: 'original', pageId: page.id, destination },
      { kind: 'update', id: 'unchanged', title: 'Rename only' },
    ], [page])
    expect(edits[0]).toMatchObject({ pageIndex: 0, destination })
    expect(edits[1]).toMatchObject({ target: { kind: 'page', pageIndex: 0, destination } })
    expect(edits[2]).not.toHaveProperty('target')
    expect(() => nativePdfOutlineEdits([{ kind: 'update', id: 'original', destination }], [page])).toThrow(/explicit target page/)
  })

  it('copies queued bookmark changes through native validation without retaining caller arrays', () => {
    const change = { kind: 'update' as const, id: 'original', title: 'Before', pageId: page.id,
      destination: { kind: 'fit-rectangle' as const, bounds: [.1, .2, .8, .9] as [number, number, number, number] } }
    const saved = snapshotPdfOutlineChange(change, [page])
    change.title = 'After'; change.destination.bounds[1] = .4
    expect(saved).toEqual({ kind: 'update', id: 'original', title: 'Before', pageId: page.id,
      destination: { kind: 'fit-rectangle', bounds: [.1, .2, .8, .9] } })
    expect(Object.isFrozen(saved)).toBe(true)
    expect(snapshotPdfOutlineChange({ kind: 'update', id: 'original', pageId: null }, [page])).toEqual({ kind: 'update', id: 'original', pageId: null })
    expect(snapshotPdfOutlineChange({ kind: 'update', id: 'original', title: 'Only title' }, [page])).not.toHaveProperty('pageId')
    expect(snapshotPdfOutlineChange({ kind: 'add', id: 'office-outline-new', parentId: null, index: 0, pageId: page.id, title: 'New' }, [page]))
      .toEqual({ kind: 'add', id: 'office-outline-new', parentId: null, index: 0, pageId: page.id, title: 'New', expanded: false })
    expect(() => snapshotPdfOutlineChange({ kind: 'update', id: 'original', title: '' }, [page])).toThrow(/title/)
    for (const navigation of ['first', 'last', 'previous', 'next'] as const) {
      const add = { kind: 'add', id: 'office-outline-new', parentId: null, index: 0, title: 'Relative', pageId: null, navigation } as const
      expect(snapshotPdfOutlineChange(add, [page])).toMatchObject(add)
      const action = { kind: 'update', id: add.id, target: { kind: navigation } }
      expect(nativePdfOutlineEdits([add], [page])[1]).toEqual(action)
      expect(nativePdfOutlineEdits([{ kind: 'update', id: add.id, navigation }], [page])).toEqual([action])
      expect(() => nativePdfOutlineEdits([{ ...add, pageId: page.id }], [page])).toThrow(/navigation/)
    }
  })
})


it('keeps local button offsets separate from normalized page coordinates', () => {
  const hosts = new PdfWorkbenchHosts()
  const host: PdfWorkbenchHost = { current: () => true, focused: () => true, capture: () => () => true, run: () => true }
  const point: [number, number] = [16, 4]
  const params = hosts.forHost({ unitId: 'pdf', widgetPoint: point }, host)
  point[0] = 7
  expect(params.widgetPoint).toEqual([16, 4])
  expect(() => hosts.forHost({ unitId: 'pdf', at: point }, host)).toThrow()
  expect(() => hosts.forHost({ unitId: 'pdf', widgetPoint: [-1, 3] }, host)).toThrow()
  expect(() => hosts.forHost({ unitId: 'pdf', widgetPoint: [1, .2] }, host)).toThrow()
})
