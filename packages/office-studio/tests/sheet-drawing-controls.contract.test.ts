import assert from 'node:assert/strict'
import { test } from 'vitest'
import { drawingAffineFrame, drawingAffineFromFrame, drawingAffinePoint, multiplyDrawingAffine, type DrawingAffineGeometry } from '../src/domain/drawing-affine.ts'
import { sheetDrawingControlCommands, sheetDrawingControlLayout, sheetDrawingControlPanes, sheetDrawingPointInPane,
  hitSheetDrawingControls, hitSheetDrawingControlPanes, SHEET_DRAWING_CONTROL_ORDER } from '../src/features/sheet-drawings/sheet-drawing-controls.ts'
import { sheetDrawingPointerFrame } from '../src/features/sheet-drawings/sheet-drawing-pointer.ts'
import { sheetDrawingGestureFrame, sheetDrawingWorldPoint, SHEET_DRAWING_HANDLES, type SheetDrawingHandle } from '../src/features/sheet-drawings/sheet-drawing-viewport.ts'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { sheetImagePaneLayouts, hitSheetFloatingImage } from '../src/features/sheet-images/sheet-image-layout.ts'
import { sheetImageDrawingGeometry } from '../src/features/sheet-images/sheet-image-placement.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { sheetDrawingWorkbook } from './fixtures/sheet-drawing-model-fixture.js'

// Deferred numeric/layout contracts. No type, test, browser or file validation has run.
const near = (actual: number, expected: number, epsilon = 1e-7) => assert.ok(Math.abs(actual - expected) < epsilon, `${actual} != ${expected}`)
const pointNear = (actual: { x: number; y: number }, expected: { x: number; y: number }) => { near(actual.x, expected.x); near(actual.y, expected.y) }
const clip = { x: 0, y: 0, width: 4000, height: 4000 }
const frame = (): DrawingAffineGeometry => drawingAffineFromFrame({ left: 400, top: 400, width: 320, height: 200 })
const anchor = (geometry: DrawingAffineGeometry, handle: SheetDrawingHandle) => drawingAffinePoint(geometry.matrix,
  geometry.width * (handle.includes('w') ? 1 : handle.includes('e') ? 0 : .5),
  geometry.height * (handle.includes('n') ? 1 : handle.includes('s') ? 0 : .5))
function resize(geometry: DrawingAffineGeometry, handle: SheetDrawingHandle, dx: number, dy: number, options: Parameters<typeof sheetDrawingPointerFrame>[4] = {}) {
  const start = drawingAffinePoint(geometry.matrix, geometry.width / 2, geometry.height / 2),
    end = { x: start.x + geometry.matrix.a * dx + geometry.matrix.c * dy, y: start.y + geometry.matrix.b * dx + geometry.matrix.d * dy }
  return sheetDrawingPointerFrame(geometry, start, end, handle, options)
}

test('fixed draw order and constant screen canva artwork preserve the public clockwise helper at every zoom', () => {
  assert.deepEqual(SHEET_DRAWING_HANDLES, ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'])
  for (const zoom of [.25, .5, 1, 1.25, 2, 4]) {
    const before = frame(), projected = { ...before, matrix: multiplyDrawingAffine({ a: zoom, b: 0, c: 0, d: zoom, e: 200, f: 200 }, before.matrix) },
      controls = sheetDrawingControlLayout(projected, clip)!
    assert.deepEqual(controls.resize.map(control => control.handle), SHEET_DRAWING_CONTROL_ORDER)
    for (const control of controls.resize) {
      const x = control.handle.includes('w') ? 0 : control.handle.includes('e') ? 1 : .5,
        y = control.handle.includes('n') ? 0 : control.handle.includes('s') ? 1 : .5,
        raw = drawingAffinePoint(projected.matrix, projected.width * x, projected.height * y),
        horizontal = control.handle === 'n' || control.handle === 's', vertical = control.handle === 'e' || control.handle === 'w'
      assert.deepEqual([control.width, control.height, control.radius], horizontal ? [16, 5, 2.5] : vertical ? [5, 16, 2.5] : [8, 8, 4])
      near(control.center.x - raw.x, (x === 0 ? -3 : x === 1 ? 3 : 0) - .75)
      near(control.center.y - raw.y, (y === 0 ? -3 : y === 1 ? 3 : 0) - .75)
      assert.equal(hitSheetDrawingControls(controls, control.center)?.handle, control.handle)
    }
    const origin = drawingAffinePoint(projected.matrix, 0, 0), end = drawingAffinePoint(projected.matrix, projected.width, projected.height)
    pointNear(controls.outline[0]!, { x: origin.x - 3.5, y: origin.y - 3.5 })
    pointNear(controls.outline[2]!, { x: end.x + 2.5, y: end.y + 2.5 })
    assert.equal(controls.rotation?.side, 'bottom'); assert.equal(controls.rotation?.adjusted, false)
    pointNear(controls.rotation!.controlCenter, { x: origin.x + projected.width * zoom / 2 - .5, y: end.y + 40.5 })
  }
})

test('mouse and pen use the exact stroked rectangle while touch chooses the closest 22px control with stable paint ties', () => {
  const controls = sheetDrawingControlLayout(frame(), clip)!, control = controls.resize.find(control => control.handle === 'e')!, single = { ...controls, resize: [control], rotation: undefined }
  for (const pointer of ['mouse', 'pen']) {
    assert.equal(hitSheetDrawingControls(single, { x: control.center.x + control.width / 2 + .74, y: control.center.y + control.height / 2 + .74 }, pointer)?.handle, 'e')
    assert.equal(hitSheetDrawingControls(single, { x: control.center.x + control.width / 2 + .76, y: control.center.y }, pointer), undefined)
  }
  const point = { x: control.center.x + 21.9, y: control.center.y }
  assert.equal(hitSheetDrawingControls(single, point, 'touch')?.handle, 'e'); assert.equal(hitSheetDrawingControls(single, point, 'mouse'), undefined)
  assert.equal(hitSheetDrawingControls(single, { ...point, x: point.x + .2 }, 'touch'), undefined)
  const first = { ...control, handle: 'nw' as const, center: { x: 100, y: 100 } }, last = { ...control, handle: 'n' as const, center: { x: 110, y: 100 } },
    overlap = { ...single, resize: [first, last] }
  assert.equal(hitSheetDrawingControls(overlap, { x: 101, y: 110 }, 'touch')?.handle, 'nw')
  assert.equal(hitSheetDrawingControls(overlap, { x: 105, y: 110 }, 'touch')?.handle, 'n')
})

test('quarter rotation, reflection and shear keep screen artwork orthogonal and cursors aligned with the actual axes', () => {
  for (const value of [
    { matrix: { a: 0, b: 1, c: -1, d: 0, e: 900, f: 400 }, cursors: ['ne', 'e', 'se', 'n', 's', 'nw', 'w', 'sw'] },
    { matrix: { a: -1, b: 0, c: 0, d: 1, e: 900, f: 400 }, cursors: ['ne', 'n', 'nw', 'e', 'w', 'se', 's', 'sw'] },
  ]) {
    const controls = sheetDrawingControlLayout({ ...frame(), matrix: value.matrix }, clip)!
    assert.deepEqual(controls.resize.map(control => control.cursor), value.cursors.map(cursor => cursor + '-resize'))
    for (const control of controls.resize) {
      const point = { x: control.center.x + (control.width / 2 + .74) * Math.cos(control.angle), y: control.center.y + (control.width / 2 + .74) * Math.sin(control.angle) }
      assert.equal(hitSheetDrawingControls({ ...controls, resize: [control], rotation: undefined }, point)?.handle, control.handle)
    }
  }
  const geometry = { ...frame(), matrix: { a: 1.2, b: .3, c: -.25, d: 1.1, e: 400, f: 300 } }, controls = sheetDrawingControlLayout(geometry, clip)!
  const origin = drawingAffinePoint(geometry.matrix, 0, 0), right = drawingAffinePoint(geometry.matrix, geometry.width, 0),
    u = { x: geometry.matrix.a, y: geometry.matrix.b }, v = { x: geometry.matrix.c, y: geometry.matrix.d }
  for (const control of controls.resize) {
    if (control.handle.includes('w')) near(Math.abs(v.x * (control.center.y - origin.y) - v.y * (control.center.x - origin.x)) / Math.hypot(v.x, v.y), 3.75)
    if (control.handle.includes('e')) near(Math.abs(v.x * (control.center.y - right.y) - v.y * (control.center.x - right.x)) / Math.hypot(v.x, v.y), 2.25)
    assert.ok([5, 8, 16].includes(control.width)); assert.ok([5, 8, 16].includes(control.height))
  }
  assert.equal(sheetDrawingControlLayout({ ...geometry, matrix: { a: 1, b: 0, c: 1, d: 0, e: 0, f: 0 } }, clip), undefined)
})

test('Canvas paths share theme, stroked dimensions and overlay ownership with hit geometry', () => {
  const controls = sheetDrawingControlLayout(frame(), clip)!, commands = sheetDrawingControlCommands(controls, '#123456', '#abcdef'),
    polygons = commands.filter(command => command.kind === 'polygon').slice(-16)
  assert.ok(commands.every(command => command.drawingOverlay && command.clip === clip)); assert.equal(polygons.length, 16)
  polygons.forEach((command, index) => {
    if (command.kind !== 'polygon') throw new Error('Expected canva polygon')
    const control = controls.resize[Math.floor(index / 2)]!, cosine = Math.cos(control.angle), sine = Math.sin(control.angle),
      points = command.points.map(point => ({ x: point.x - control.center.x, y: point.y - control.center.y })),
      xs = points.map(point => point.x * cosine + point.y * sine), ys = points.map(point => -point.x * sine + point.y * cosine)
    near(Math.max(...xs) - Math.min(...xs), control.width + (index % 2 ? -1.5 : 1.5))
    near(Math.max(...ys) - Math.min(...ys), control.height + (index % 2 ? -1.5 : 1.5))
    assert.equal(command.fill, index % 2 ? '#abcdef' : '#123456')
  })
  const outline = sheetDrawingControlCommands(controls, '#123456', '#abcdef', false)
  assert.ok(outline.every(command => command.kind === 'line' || command.kind === 'rect'))
})

test('rotation placements stay inside the pane, avoid adjustment points and retain hysteresis near the boundary', () => {
  const large = { ...frame(), matrix: { a: 1, b: 0, c: 0, d: 1, e: 200, f: 300 } },
    viewport = { x: 44, y: 26, width: 900, height: 700 }, normal = sheetDrawingControlLayout(large, viewport)!
  const blocked = sheetDrawingControlLayout(large, viewport, { obstacles: [{ ...normal.rotation!.center, radius: 18 }] })!
  assert.ok(blocked.rotation); assert.ok(Math.hypot(blocked.rotation!.center.x - normal.rotation!.center.x, blocked.rotation!.center.y - normal.rotation!.center.y) >= 32)
  for (const geometry of [large, { ...large, matrix: { ...large.matrix, f: 490 } }, { ...large, matrix: { ...large.matrix, f: -80 } }]) {
    const controls = sheetDrawingControlLayout(geometry, viewport)!, rotate = controls.rotation!
    assert.ok(rotate); assert.ok(rotate.center.x >= viewport.x + 30 && rotate.center.x <= viewport.x + viewport.width - 30)
    assert.ok(rotate.center.y >= viewport.y + 30 && rotate.center.y <= viewport.y + viewport.height - 30)
    assert.equal(hitSheetDrawingControls(controls, rotate.controlCenter)?.handle, 'rotate')
  }
  const edge = { ...large, matrix: { ...large.matrix, f: 379 } }, retained = sheetDrawingControlLayout(edge, { ...viewport, height: 620 }, { previousSide: 'top' })!
  assert.equal(retained.rotation?.side, 'top')
  assert.equal(sheetDrawingControlLayout({ ...large, matrix: { ...large.matrix, f: 2000 } }, viewport), undefined)
})

test('frozen panes use one world origin and half-open seams for the content and exact same controls', () => {
  const workbook = sheetDrawingWorkbook(); workbook.sheets[0]!.frozenRows = 8; workbook.sheets[0]!.frozenCols = 2
  const grid = new SpreadsheetGeometry(toExcelWorkbookView(workbook).sheets[0]!), viewport = { width: 1200, height: 800, zoom: 1.25, scrollLeft: 70, scrollTop: 50 },
    geometry = drawingAffineFromFrame({ left: 100, top: 90, width: 440, height: 300 }), panes = sheetDrawingControlPanes(grid, viewport, geometry)
  assert.equal(panes.length, 4)
  for (const pane of panes) {
    pointNear(sheetDrawingWorldPoint(viewport, drawingAffinePoint(pane.frame.matrix, 20, 30), pane), drawingAffinePoint(geometry.matrix, 20, 30))
    for (const control of pane.controls.resize) {
      if (!sheetDrawingPointInPane(control.center, pane.clip)) continue
      const hit = hitSheetDrawingControlPanes(panes, control.center)
      assert.ok(hit); assert.equal(hit.layout.frozenX, pane.frozenX); assert.equal(hit.layout.frozenY, pane.frozenY)
    }
    assert.equal(hitSheetDrawingControls(pane.controls, { x: pane.clip.x + pane.clip.width, y: pane.clip.y + pane.clip.height / 2 }, 'touch'), undefined)
  }
  for (const image of workbook.sheets[0]!.images!) for (const pane of sheetImagePaneLayouts(grid, viewport, [image])) {
    const owner = sheetDrawingControlPanes(grid, viewport, sheetImageDrawingGeometry(image, grid)).find(value => value.frozenX === pane.frozenX && value.frozenY === pane.frozenY)!
    assert.ok(owner); assert.equal(hitSheetFloatingImage([pane], pane.clip.x + pane.clip.width, pane.clip.y + pane.clip.height / 2), undefined)
  }
})

test('legacy and affine image content project through the same nonzero freeze origin as their outside controls', () => {
  const workbook = sheetDrawingWorkbook(), source = workbook.sheets[0]!
  source.frozenRows = 8; source.frozenCols = 3; source.frozenFirstRow = 1; source.frozenFirstColumn = 1
  const grid = new SpreadsheetGeometry(toExcelWorkbookView(workbook).sheets[0]!), viewport = { width: 1200, height: 800, zoom: 1.25, scrollLeft: 60, scrollTop: 40 },
    original = { ...source.images![0]!, anchorType: '2' as const, absolutePosition: { left: 180, top: 100 }, size: { width: 120, height: 80 }, rotation: 30 },
    affine = { ...original, drawingGeometry: { width: 120, height: 80, matrix: { a: -1.1, b: .2, c: .25, d: 1, e: 420, f: 100 } } }
  assert.equal(grid.sheetOriginX, 100); assert.equal(grid.sheetOriginY, 20)
  for (const image of [original, affine]) {
    const geometry = sheetImageDrawingGeometry(image, grid), controls = sheetDrawingControlPanes(grid, viewport, geometry)
    for (const pane of sheetImagePaneLayouts(grid, viewport, [image])) {
      const owner = controls.find(value => value.frozenX === pane.frozenX && value.frozenY === pane.frozenY)!
      const localCenter = { x: pane.rect.x + pane.rect.width / 2, y: pane.rect.y + pane.rect.height / 2 },
        actual = pane.matrix ? drawingAffinePoint(pane.matrix, localCenter.x, localCenter.y) : localCenter,
        expected = drawingAffinePoint(owner.frame.matrix, geometry.width / 2, geometry.height / 2)
      pointNear(actual, expected)
      if (sheetDrawingPointInPane(actual, pane.clip)) assert.equal(hitSheetFloatingImage([pane], actual.x, actual.y)?.layout, pane)
    }
  }
})

test('ordinary single corners keep the fixed driving-axis ratio while side grips, groups and explicit unlocked images remain free', () => {
  for (const handle of ['nw', 'ne', 'sw', 'se'] as const) {
    const geometry = frame(), dx = handle.includes('w') ? -30 : 30, dy = handle.includes('n') ? -10 : 10,
      result = resize(geometry, handle, dx, dy), free = resize(geometry, handle, dx, dy, { keepRatio: false }), group = resize(geometry, handle, dx, dy, { group: true })
    near(result.width / result.height, geometry.width / geometry.height); pointNear(anchor(result, handle), anchor(geometry, handle))
    near(free.width, 350); near(free.height, 210); assert.deepEqual(group, free)
  }
  // NW selects the smaller outward delta in the fixed _fixMoveLtRb branch.
  const northwest = resize(frame(), 'nw', -30, -10); near(northwest.width, 336); near(northwest.height, 210)
  const east = resize(frame(), 'e', 40, 90); near(east.width, 360); near(east.height, 200)
  const south = resize(frame(), 's', 40, 90); near(south.width, 320); near(south.height, 290)
  const center = drawingAffinePoint(frame().matrix, 160, 100), centered = resize(frame(), 'se', 30, 10, { altKey: true })
  pointNear(drawingAffinePoint(centered.matrix, centered.width / 2, centered.height / 2), center)
  const shifted = resize(frame(), 'se', 30, 10, { keepRatio: false, shiftKey: true }); near(shifted.width / shifted.height, 1.6)
  const legacyFree = sheetDrawingGestureFrame(frame(), { x: 400, y: 400 }, { x: 430, y: 410 }, 'se'); near(legacyFree.width, 350); near(legacyFree.height, 210)
})

test('20px minimum belongs to model edge lengths after retained scale and preserves small author frames including tiny local units', () => {
  for (const matrix of [{ a: 2, b: 0, c: 0, d: 3, e: 100, f: 100 }, { a: -2, b: .5, c: .25, d: 3, e: 800, f: 100 }]) {
    const geometry = { width: 100, height: 50, matrix }, result = resize(geometry, 'se', -1000, -1000, { group: true }), lengths = drawingAffineFrame(result)
    near(lengths.width, 20); near(lengths.height, 20); pointNear(anchor(result, 'se'), anchor(geometry, 'se'))
    const ratio = resize(geometry, 'se', -1000, -1000), size = drawingAffineFrame(ratio)
    near(Math.min(size.width, size.height), 20); near(size.width / size.height, drawingAffineFrame(geometry).width / drawingAffineFrame(geometry).height)
  }
  const small = { width: .001, height: .002, matrix: { a: 10000, b: 0, c: 0, d: 5000, e: 100, f: 100 } }, start = { x: 100, y: 100 }
  assert.equal(sheetDrawingPointerFrame(small, start, start, 'se'), small)
  const retained = resize(small, 'se', -.0001, -.0001, { group: true }); near(drawingAffineFrame(retained).width, 10); near(drawingAffineFrame(retained).height, 10)
  assert.throws(() => sheetDrawingGestureFrame(frame(), start, { x: 101, y: 101 }, 'e', { minimumSize: { width: 0, height: 1 } }), /最小/)
})

test('pointer rotation keeps affine shear/reflection and Shift snaps by 15 degrees with one stable center', () => {
  const geometry = { ...frame(), matrix: { a: -1.2, b: .3, c: .25, d: 1.1, e: 900, f: 300 } }, center = drawingAffinePoint(geometry.matrix, geometry.width / 2, geometry.height / 2),
    start = { x: center.x + 100, y: center.y }, point = { x: center.x + Math.cos(17 * Math.PI / 180) * 100, y: center.y + Math.sin(17 * Math.PI / 180) * 100 },
    result = sheetDrawingPointerFrame(geometry, start, point, 'rotate', { shiftKey: true })
  pointNear(drawingAffinePoint(result.matrix, result.width / 2, result.height / 2), center)
  near(result.matrix.a * result.matrix.d - result.matrix.b * result.matrix.c, geometry.matrix.a * geometry.matrix.d - geometry.matrix.b * geometry.matrix.c)
  const delta = Math.atan2(result.matrix.b, result.matrix.a) - Math.atan2(geometry.matrix.b, geometry.matrix.a)
  near(Math.atan2(Math.sin(delta), Math.cos(delta)), 15 * Math.PI / 180)
})
