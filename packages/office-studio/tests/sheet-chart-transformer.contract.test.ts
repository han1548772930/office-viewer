import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankSheet } from '../src/domain/model.ts'
import { drawingAffineBounds, drawingAffineFrame, drawingAffinePoint, type DrawingAffineGeometry } from '../src/domain/drawing-affine.ts'
import { chartDrawingViewportPoint, type ChartDrawingProjection, type ChartDrawingViewport } from '../src/features/charts/chart-drawing-affine.ts'
import { sheetDrawingGestureFrame, sheetDrawingPaneLayouts } from '../src/features/sheet-drawings/sheet-drawing-viewport.ts'
import { hitSheetChartResizeHandle, SHEET_CHART_RESIZE_HANDLES, sheetChartPlacementDraft, sheetChartPlacementPatch,
  sheetChartResizeHandleCommands, sheetChartResizeHandleLayouts, type SheetChartResizeHandle } from '../src/features/sheet-workbench/sheet-chart-transformer.ts'
import { GRID_HEADER_HEIGHT as H, GRID_HEADER_WIDTH as W, SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { sheetDrawingWorkbook } from './fixtures/sheet-drawing-model-fixture.js'

// Deferred contracts: syntax/reference checks only; these tests have not run.
const near = (actual: number, expected: number, tolerance = 1e-7) => assert.ok(Math.abs(actual - expected) < tolerance, `${actual} != ${expected}`)
const json = <T>(value: T): T => JSON.parse(JSON.stringify(value))
const pointNear = (actual: { x: number; y: number }, expected: { x: number; y: number }) => { near(actual.x, expected.x); near(actual.y, expected.y) }
const legacy = (): ChartDrawingProjection => ({ position: { x: W + 280, y: H + 180 }, size: { width: 320, height: 240 } })
const affine = (matrix = { a: 1.2, b: .3, c: -.25, d: 1.1, e: 400, f: 220 }): ChartDrawingProjection => {
  const drawingGeometry = { width: 260, height: 180, matrix }, bounds = drawingAffineBounds(drawingGeometry)
  return { position: { x: W + bounds.left, y: H + bounds.top }, size: { width: 520, height: 360 }, drawingGeometry }
}
const view = { zoom: 125, scrollLeft: 70, scrollTop: 40 }
const opposite = (frame: DrawingAffineGeometry, handle: SheetChartResizeHandle) => drawingAffinePoint(frame.matrix,
  frame.width * (handle.includes('w') ? 1 : handle.includes('e') ? 0 : .5),
  frame.height * (handle.includes('n') ? 1 : handle.includes('s') ? 0 : .5))
const localDelta = (handle: SheetChartResizeHandle) => ({ x: handle.includes('w') ? -30 : handle.includes('e') ? 30 : 0,
  y: handle.includes('n') ? -25 : handle.includes('s') ? 25 : 0 })
function gesture(chart: ChartDrawingProjection, handle: SheetChartResizeHandle, delta = localDelta(handle), viewport: ChartDrawingViewport = view,
  modifiers: { shiftKey?: boolean; altKey?: boolean } = {}) {
  const start = sheetChartResizeHandleLayouts(chart, viewport).find(value => value.handle === handle)!.center,
    matrix = chart.drawingGeometry?.matrix ?? { a: 1, b: 0, c: 0, d: 1 }, scale = viewport.zoom / 100,
    last = { x: start.x + (matrix.a * delta.x + matrix.c * delta.y) * scale,
      y: start.y + (matrix.b * delta.x + matrix.d * delta.y) * scale }
  return sheetChartPlacementDraft(chart, start, last, viewport, handle, modifiers)
}

test('all eight fixed canva handles retain artwork size, radius, stroke-origin offset and native rectangular stroke hits at every zoom', () => {
  const chart = legacy(), saved = structuredClone(chart)
  for (const zoom of [25, 50, 100, 125, 200, 400]) {
    const viewport = { ...view, zoom }, handles = sheetChartResizeHandleLayouts(chart, viewport)
    assert.deepEqual(handles.map(handle => handle.handle), ['nw', 'n', 'ne', 'w', 'e', 'sw', 's', 'se'])
    for (const handle of handles) {
      const horizontal = ['n', 's'].includes(handle.handle), vertical = ['e', 'w'].includes(handle.handle),
        anchor = chartDrawingViewportPoint(chart, { x: chart.size.width * (handle.handle.includes('w') ? 0 : handle.handle.includes('e') ? 1 : .5),
          y: chart.size.height * (handle.handle.includes('n') ? 0 : handle.handle.includes('s') ? 1 : .5) }, viewport)
      assert.deepEqual([handle.width, handle.height, handle.radius], horizontal ? [16, 5, 2.5] : vertical ? [5, 16, 2.5] : [8, 8, 4])
      near(handle.center.x - anchor.x, (handle.handle.includes('w') ? -3 : handle.handle.includes('e') ? 3 : 0) - .75)
      near(handle.center.y - anchor.y, (handle.handle.includes('n') ? -3 : handle.handle.includes('s') ? 3 : 0) - .75)
      assert.equal(hitSheetChartResizeHandle([handle], handle.center)?.handle, handle.handle)
      assert.equal(hitSheetChartResizeHandle([handle], { x: handle.center.x + handle.width / 2 + .74, y: handle.center.y })?.handle, handle.handle)
      assert.equal(hitSheetChartResizeHandle([handle], { x: handle.center.x + handle.width / 2 + .76, y: handle.center.y }), undefined)
      assert.equal(hitSheetChartResizeHandle([handle], { x: handle.center.x + handle.width / 2 + .7,
        y: handle.center.y + handle.height / 2 + .7 })?.handle, handle.handle, 'BaseObject.isHit includes rounded-artwork corners inside the stroke bounds')
    }
  }
  assert.deepEqual(chart, saved)
})

test('quarter rotation and reflection rotate each actual resize cursor while shear keeps orthogonal screen capsules', () => {
  const cases = [
    { matrix: { a: 0, b: 1, c: -1, d: 0, e: 500, f: 200 }, cursors: ['ne', 'e', 'se', 'n', 's', 'nw', 'w', 'sw'] },
    { matrix: { a: -1, b: 0, c: 0, d: 1, e: 700, f: 200 }, cursors: ['ne', 'n', 'nw', 'e', 'w', 'se', 's', 'sw'] },
  ]
  for (const value of cases) for (const zoom of [50, 125, 400]) {
    const handles = sheetChartResizeHandleLayouts(affine(value.matrix), { ...view, zoom })
    assert.deepEqual(handles.map(handle => handle.cursor), value.cursors.map(cursor => cursor + '-resize'))
    for (const handle of handles) {
      const dx = (handle.width / 2 + .74) * Math.cos(handle.angle), dy = (handle.width / 2 + .74) * Math.sin(handle.angle)
      assert.equal(hitSheetChartResizeHandle([handle], { x: handle.center.x + dx, y: handle.center.y + dy })?.handle, handle.handle)
    }
  }
  const chart = affine(), origin = chartDrawingViewportPoint(chart, { x: 0, y: 0 }, view),
    right = chartDrawingViewportPoint(chart, { x: chart.size.width, y: 0 }, view), bottom = chartDrawingViewportPoint(chart, { x: 0, y: chart.size.height }, view),
    u = { x: right.x - origin.x, y: right.y - origin.y }, v = { x: bottom.x - origin.x, y: bottom.y - origin.y }
  for (const handle of sheetChartResizeHandleLayouts(chart, view)) {
    assert.ok([5, 8, 16].includes(handle.width)); assert.ok([5, 8, 16].includes(handle.height))
    if (handle.handle.includes('w')) near(Math.abs(v.x * (handle.center.y - origin.y) - v.y * (handle.center.x - origin.x)) / Math.hypot(v.x, v.y), 3.75)
    if (handle.handle.includes('e')) near(Math.abs(v.x * (handle.center.y - right.y) - v.y * (handle.center.x - right.x)) / Math.hypot(v.x, v.y), 2.25)
    if (handle.handle.includes('n')) near(Math.abs(u.x * (handle.center.y - origin.y) - u.y * (handle.center.x - origin.x)) / Math.hypot(u.x, u.y), 3.75)
    if (handle.handle.includes('s')) near(Math.abs(u.x * (handle.center.y - bottom.y) - u.y * (handle.center.x - bottom.x)) / Math.hypot(u.x, u.y), 2.25)
  }
  assert.deepEqual(sheetChartResizeHandleLayouts(affine({ a: 1, b: 0, c: 1, d: 0, e: 0, f: 0 }), view), [])
})

test('touch chooses the nearest 22-screen-pixel handle, including stable native order for ties, while mouse and pen retain exact rectangle hits', () => {
  for (const zoom of [25, 100, 400]) {
    const handles = sheetChartResizeHandleLayouts(affine(), { ...view, zoom }), handle = handles.find(value => value.handle === 'e')!,
      point = { x: handle.center.x + 21.9 * Math.cos(handle.angle), y: handle.center.y + 21.9 * Math.sin(handle.angle) }
    assert.equal(hitSheetChartResizeHandle([handle], point, 'touch')?.handle, 'e')
    assert.equal(hitSheetChartResizeHandle([handle], point, 'mouse'), undefined)
    assert.equal(hitSheetChartResizeHandle([handle], point, 'pen'), undefined)
    assert.equal(hitSheetChartResizeHandle([handle], { x: point.x + .2 * Math.cos(handle.angle), y: point.y + .2 * Math.sin(handle.angle) }, 'touch'), undefined)
  }
  const handles = sheetChartResizeHandleLayouts(legacy(), view), first = { ...handles[0]!, center: { x: 100, y: 100 } },
    second = { ...handles[1]!, center: { x: 110, y: 100 } }
  assert.equal(hitSheetChartResizeHandle([first, second], { x: 101, y: 110 }, 'touch')?.handle, first.handle)
  assert.equal(hitSheetChartResizeHandle([first, second], { x: 109, y: 110 }, 'touch')?.handle, second.handle)
  assert.equal(hitSheetChartResizeHandle([first, second], { x: 105, y: 110 }, 'touch')?.handle, second.handle)
})

test('Canvas polygons share ownership, theme colors and exact screen extents with the handle hit layouts', () => {
  const chart = affine(), saved = structuredClone(chart)
  for (const zoom of [50, 125, 400]) {
    const commands = sheetChartResizeHandleCommands(chart, 'c', zoom, '#123456', '#abcdef'), scale = zoom / 100,
      handles = sheetChartResizeHandleLayouts(chart, { zoom, scrollLeft: 0, scrollTop: 0 })
    assert.equal(commands.length, 16)
    commands.forEach((command, index) => {
      assert.equal(command.kind, 'polygon'); assert.equal(command.drawingOverlay, true)
      assert.deepEqual(command.drawingRef, { kind: 'chart', id: 'c' })
      if (command.kind !== 'polygon') throw new Error('Expected rounded Canvas path')
      assert.equal(command.fill, index % 2 ? '#abcdef' : '#123456'); assert.equal(command.points.length, 36)
      const handle = handles[Math.floor(index / 2)]!, cosine = Math.cos(handle.angle), sine = Math.sin(handle.angle),
        points = command.points.map(point => ({ x: W + (point.x - W) * scale - handle.center.x, y: H + (point.y - H) * scale - handle.center.y })),
        xs = points.map(point => point.x * cosine + point.y * sine), ys = points.map(point => -point.x * sine + point.y * cosine), extra = index % 2 ? -1.5 : 1.5
      near(Math.max(...xs) - Math.min(...xs), handle.width + extra); near(Math.max(...ys) - Math.min(...ys), handle.height + extra)
    })
  }
  assert.deepEqual(chart, saved)
})

for (const handle of SHEET_CHART_RESIZE_HANDLES) test(`${handle} keeps the complete opposite anchor and retained affine basis in one author patch`, () => {
  for (const matrix of [{ a: 1.2, b: .3, c: -.25, d: 1.1, e: 400, f: 220 },
    { a: -1.2, b: .3, c: .25, d: 1.1, e: 700, f: 220 }, { a: 0, b: 1.5, c: -1, d: 0, e: 700, f: 220 }]) {
    const chart = affine(matrix), saved = structuredClone(chart), before = chart.drawingGeometry!, next = gesture(chart, handle), after = next.drawingGeometry!, patch = sheetChartPlacementPatch(chart, next)!
    assert.deepEqual([after.matrix.a, after.matrix.b, after.matrix.c, after.matrix.d], [matrix.a, matrix.b, matrix.c, matrix.d])
    pointNear(opposite(after, handle), opposite(before, handle))
    near(after.width, before.width + (handle.includes('w') || handle.includes('e') ? 30 : 0))
    near(after.height, before.height + (handle.includes('n') || handle.includes('s') ? 25 : 0))
    const bounds = drawingAffineBounds(after)
    pointNear(next.position, { x: W + bounds.left, y: H + bounds.top })
    near(next.size.width, chart.size.width * after.width / before.width); near(next.size.height, chart.size.height * after.height / before.height)
    assert.deepEqual(patch, { position: next.position, size: next.size, drawingGeometry: after }); assert.deepEqual(chart, saved)
  }
})

test('the fixed chart-specific keepRatio=false overrides the generic default for every corner, while Shift keeps the accepted ratio contract', () => {
  for (const handle of ['nw', 'ne', 'sw', 'se'] as const) for (const chart of [legacy(), affine()]) {
    const delta = { x: handle.includes('w') ? -40 : 40, y: handle.includes('n') ? -12 : 12 },
      next = gesture(chart, handle, delta), proportional = gesture(chart, handle, delta, view, { shiftKey: true }),
      width = chart.drawingGeometry?.width ?? chart.size.width, height = chart.drawingGeometry?.height ?? chart.size.height
    near(next.size.width / chart.size.width, (width + 40) / width)
    near(next.size.height / chart.size.height, (height + 12) / height)
    assert.ok(Math.abs(next.size.width / next.size.height - chart.size.width / chart.size.height) > .01)
    near(proportional.size.width / proportional.size.height, chart.size.width / chart.size.height)
  }
})

test('ordinary north/west charts commit position with size without introducing an affine field, and a no-op creates no patch', () => {
  const chart = legacy(), next = gesture(chart, 'nw'), patch = sheetChartPlacementPatch(chart, next)!
  pointNear(next.position, { x: chart.position.x - 30, y: chart.position.y - 25 })
  assert.deepEqual(next.size, { width: 350, height: 265 }); assert.equal(Object.hasOwn(patch, 'drawingGeometry'), false)
  assert.equal(sheetChartPlacementPatch(chart, structuredClone(chart)), undefined)
  const start = sheetChartResizeHandleLayouts(chart, view)[0]!.center
  assert.equal(sheetChartPlacementPatch(chart, sheetChartPlacementDraft(chart, start, start, view, 'nw')), undefined)
})

test('minimumSize is measured before the retained matrix and still fixes the opposite edge or Alt center', () => {
  const frame = { width: 200, height: 160, matrix: { a: 2, b: .5, c: .4, d: 3, e: 400, f: 220 } },
    start = drawingAffinePoint(frame.matrix, 0, 0), end = drawingAffinePoint(frame.matrix, 900, 800),
    next = sheetDrawingGestureFrame(frame, start, end, 'nw', { minimumSize: { width: 80, height: 60 } })
  near(next.width, 80); near(next.height, 60); pointNear(opposite(next, 'nw'), opposite(frame, 'nw'))
  const centered = sheetDrawingGestureFrame(frame, start, end, 'nw', { altKey: true, minimumSize: { width: 80, height: 60 } })
  near(centered.width, 80); near(centered.height, 60)
  pointNear(drawingAffinePoint(centered.matrix, centered.width / 2, centered.height / 2), drawingAffinePoint(frame.matrix, 100, 80))
  const proportional = sheetDrawingGestureFrame(frame, start, end, 'nw', { shiftKey: true, minimumSize: { width: 90, height: 70 } })
  near(proportional.width / proportional.height, frame.width / frame.height)
  assert.ok(proportional.width >= 90 && proportional.height >= 70); pointNear(opposite(proportional, 'nw'), opposite(frame, 'nw'))
  assert.equal(proportional.width, 90); near(proportional.height, 72)
  const tall = sheetDrawingGestureFrame(frame, start, end, 'nw', { shiftKey: true, altKey: true, minimumSize: { width: 80, height: 90 } })
  assert.equal(tall.height, 90); near(tall.width, 112.5)
  pointNear(drawingAffinePoint(tall.matrix, tall.width / 2, tall.height / 2), drawingAffinePoint(frame.matrix, 100, 80))
  assert.throws(() => sheetDrawingGestureFrame(frame, start, end, 'nw', { minimumSize: { width: NaN, height: 1 } }), RangeError)
})

test('chart minimum lengths account for nonuniform retained scale and small imported charts never jump on an untouched axis', () => {
  const chart = affine({ a: 2, b: 0, c: 0, d: 3, e: 400, f: 220 })
  chart.drawingGeometry!.width = chart.drawingGeometry!.height = 100
  const next = gesture(chart, 'e', { x: -900, y: 0 }), lengths = drawingAffineFrame(next.drawingGeometry!)
  near(lengths.width, 160); near(lengths.height, 300); near(next.drawingGeometry!.width, 80)
  const small = { ...legacy(), size: { width: 90, height: 60 } }, enlarged = gesture(small, 'e', { x: 10, y: 0 })
  assert.deepEqual(enlarged.size, { width: 100, height: 60 }); assert.deepEqual(enlarged.position, small.position)
})

test('Shift preserves ratio, Alt preserves center and a boundary-limited northwest path preserves the opposite corner', () => {
  const chart = affine(), before = chart.drawingGeometry!, next = gesture(chart, 'nw', { x: -45, y: -10 }, view, { shiftKey: true, altKey: true }), after = next.drawingGeometry!
  near(after.width / after.height, before.width / before.height)
  pointNear(drawingAffinePoint(after.matrix, after.width / 2, after.height / 2), drawingAffinePoint(before.matrix, before.width / 2, before.height / 2))
  const limited = gesture(chart, 'nw', { x: -4000, y: -3000 }).drawingGeometry!, bounds = drawingAffineBounds(limited)
  assert.ok(bounds.left >= -W - 1e-7 && bounds.top >= -H - 1e-7)
  assert.ok(Math.abs(bounds.left + W) < 1e-5 || Math.abs(bounds.top + H) < 1e-5)
  pointNear(opposite(limited, 'nw'), opposite(before, 'nw'))
})

test('all four frozen pane coordinate systems produce the same world resize at custom headers and zoom', () => {
  const geometry = new SpreadsheetGeometry({ ...createBlankSheet(), rowCount: 40, columnCount: 20, defaultRowHeight: 20,
    defaultColumnWidth: 100, cells: {}, merges: [], freeze: { rows: 2, columns: 2 } }),
    viewport = { width: 1000, height: 600, zoom: 1.25, scrollLeft: 50, scrollTop: 30 },
    chart = affine({ a: 1, b: .1, c: .15, d: 1, e: 100, f: 20 }),
    layouts = sheetDrawingPaneLayouts(geometry, viewport, chart.drawingGeometry!, true)
  assert.equal(layouts.length, 4)
  const expected = gesture(chart, 'se')
  for (const layout of layouts) {
    const pane = { zoom: 125, headerWidth: geometry.headerWidth, headerHeight: geometry.headerHeight,
      scrollLeft: (layout.frozenX ? 0 : viewport.scrollLeft) + (layout.sheetOriginX ?? 0) * viewport.zoom,
      scrollTop: (layout.frozenY ? 0 : viewport.scrollTop) + (layout.sheetOriginY ?? 0) * viewport.zoom }, next = gesture(chart, 'se', localDelta('se'), pane)
    pointNear(next.position, expected.position); pointNear({ x: next.size.width, y: next.size.height }, { x: expected.size.width, y: expected.size.height })
    near(next.drawingGeometry!.width, expected.drawingGeometry!.width); near(next.drawingGeometry!.height, expected.drawingGeometry!.height)
    for (const key of ['a', 'b', 'c', 'd', 'e', 'f'] as const) near(next.drawingGeometry!.matrix[key], expected.drawingGeometry!.matrix[key])
  }
})

test('an exact affine resize reaches update-chart as one history entry and survives undo, redo and snapshot reopen', async () => {
  const model = sheetDrawingWorkbook(), projection = affine()
  Object.assign(model.charts[0]!, projection)
  const studio = new OfficeStudio({ workbook: model }), book = FOffice.newAPI(studio).getActiveWorkbook()!, id = book.getId(),
    source = json(studio.getWorkbookModel(id)!.charts![0]!), revision = studio.getWorkbookRevision(id),
    history = studio.editor.history.units[id]?.undo.length ?? 0, patch = sheetChartPlacementPatch(source, gesture(source, 'nw'))!, events: string[] = []
  let reopened: OfficeStudio | undefined
  try {
    studio.events.addEvent('CommandExecuted', event => { if (event.id === 'sheet.command.update-chart') events.push(event.id) })
    assert.equal(await studio.executeCommand('sheet.command.update-chart', { unitId: id, chartId: source.id, patch, expectedRevision: revision }), true)
    const saved = json(studio.getWorkbookModel(id)!.charts![0]!)
    assert.deepEqual(saved.drawingGeometry, patch.drawingGeometry); assert.deepEqual(saved.position, patch.position); assert.deepEqual(saved.size, patch.size)
    assert.equal(studio.getWorkbookRevision(id), revision + 1); assert.equal(studio.editor.history.units[id]!.undo.length, history + 1)
    assert.deepEqual(events, ['sheet.command.update-chart'])
    book.undo(); assert.deepEqual(json(studio.getWorkbookModel(id)!.charts![0]), source)
    book.redo(); assert.deepEqual(json(studio.getWorkbookModel(id)!.charts![0]), saved)
    reopened = new OfficeStudio({ workbook: JSON.parse(JSON.stringify(book.save())) })
    assert.deepEqual(json(reopened.getWorkbookModel(id)!.charts![0]), saved)
    const count = studio.editor.history.units[id]!.undo.length
    await assert.rejects(studio.executeCommand('sheet.command.update-chart', { unitId: id, chartId: source.id, patch, expectedRevision: revision }), /图表内容已更改/)
    assert.deepEqual(json(studio.getWorkbookModel(id)!.charts![0]), saved); assert.equal(studio.editor.history.units[id]!.undo.length, count)
  } finally { reopened?.dispose(); studio.dispose() }
})

test('resize command veto, event reentry and worksheet edit denial leave geometry and history unchanged', async () => {
  for (const kind of ['veto', 'reentry', 'permission']) {
    const model = sheetDrawingWorkbook()
    Object.assign(model.charts[0]!, affine())
    if (kind === 'permission') model.sheets[0]!.worksheetProtection = { id: 'locked', permissionId: 'locked', unitType: 'worksheet',
      ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView' }
    const studio = new OfficeStudio({ workbook: model, currentUserId: 'peer' }), id = model.id, source = json(studio.getWorkbookModel(id)!.charts![0]!),
      revision = studio.getWorkbookRevision(id), count = studio.editor.history.units[id]?.undo.length ?? 0,
      params = { unitId: id, chartId: source.id, patch: sheetChartPlacementPatch(source, gesture(source, 'w'))!, expectedRevision: revision }
    let registration: { dispose(): void } | undefined
    try {
      if (kind === 'veto') registration = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'sheet.command.update-chart') event.cancel = true })
      if (kind === 'reentry') registration = studio.events.addEvent('BeforeCommandExecute', event => {
        if (event.id === 'sheet.command.update-chart') studio.commitWorkbook(id, 'concurrent fixture edit', value => { value.sheets[0]!.name = 'Concurrent' })
      })
      if (kind === 'veto') assert.equal(await studio.executeCommand('sheet.command.update-chart', params), false)
      else await assert.rejects(studio.executeCommand('sheet.command.update-chart', params), kind === 'reentry' ? /图表内容已更改/ : /权限|编辑/)
      assert.deepEqual(json(studio.getWorkbookModel(id)!.charts![0]), source)
      assert.equal(studio.editor.history.units[id]?.undo.length ?? 0, count + (kind === 'reentry' ? 1 : 0))
    } finally { registration?.dispose(); studio.dispose() }
  }
})
