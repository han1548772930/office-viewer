// New increment after the frozen 40 shape drafts. All execution remains deferred.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { effectScope, ref } from 'vue'
import { shapeAtEditHandle, shapeAdjustmentAtPoint, shapeEditControls, shapeEditHandleId, shapeConnectionSites, shapeEditWorldBounds } from '../src/features/sheet-shapes/shape-edit-handles.ts'
import { sheetShapeGeometry } from '../src/features/sheet-shapes/sheet-shape-geometry.ts'
import { shapeWithAdjustmentValues } from '../src/features/sheet-shapes/shape-adjustments.ts'
import { resolveSheetShapeConnection } from '../src/features/sheet-shapes/sheet-shape-connectors.ts'
import { useSheetShapeHandles } from '../src/components/spreadsheet/use-sheet-shape-handles.ts'
import { createSheetDrawingScene } from '../src/features/sheet-drawings/sheet-drawing-host.ts'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { json, sheetShapeWorkbook, shapeRef } from './fixtures/sheet-shape-model-fixture.js'

const near = (actual, expected, epsilon = .05) => assert.ok(Math.abs(actual - expected) < epsilon, `${actual} != ${expected}`)
const pointer = (type, x = {}) => ({ type, button: 0, pointerId: 7, altKey: false, preventDefault() {}, stopPropagation() {}, ...x })
const key = (value, x = {}) => ({ key: value, isComposing: false, keyCode: 0, ctrlKey: false, metaKey: false, altKey: false, shiftKey: false, preventDefault() {}, stopPropagation() {}, ...x })
function hookFixture(selected = 'first', allow = () => true) {
  const workbook = ref(sheetShapeWorkbook()), selection = ref([shapeRef(selected)]), revision = ref(0), generation = ref(0), user = ref('editor'), denied = ref(false), blocked = ref(false),
    viewport = ref({ width: 1200, height: 800, zoom: 1, scrollLeft: 0, scrollTop: 0, headerWidth: 44, headerHeight: 26 }), captured = [], released = [], commands = [], scope = effectScope(),
    scene = () => createSheetDrawingScene(workbook.value, 'data'), geometry = () => new SpreadsheetGeometry(toExcelWorkbookView(workbook.value).sheets[0])
  const ui = scope.run(() => useSheetShapeHandles({ unitId: () => workbook.value.id, sheetId: () => 'data', shapes: () => workbook.value.sheets[0].shapes, scene,
    geometry, viewport: () => viewport.value, selection: () => selection.value, revision: () => revision.value, generation: () => generation.value, userId: () => user.value,
    blocked: () => blocked.value, canEdit: (_shape, candidate) => !denied.value && allow(candidate), canBind: shape => shape.id !== 'first', color: () => '#0066CC', background: () => '#FFFFFF', adjustmentColor: () => '#CC9900', connectedColor: () => '#00AA44',
    command: (id, input) => commands.push({ id, input: json(input) }), capture: id => captured.push(id), release: id => released.push(id), focus() {}, render() {},
  }))
  function handlePoint(handleId) {
    const shape = workbook.value.sheets[0].shapes.find(shape => shape.id === selection.value[0].id), control = shapeEditControls(shape, { shapes: workbook.value.sheets[0].shapes }).find(control => shapeEditHandleId(control.handle) === handleId)
    return { x: 44 + control.world.x * viewport.value.zoom - viewport.value.scrollLeft, y: 26 + control.world.y * viewport.value.zoom - viewport.value.scrollTop }
  }
  return { workbook, selection, revision, generation, user, denied, blocked, viewport, captured, released, commands, ui, handlePoint, dispose() { ui.cancel(true); scope.stop() } }
}

test('dragging a round rectangle handle solves its standard guide in local coordinates', () => {
  const shape = sheetShapeWorkbook().sheets[0].shapes[0], before = json(shape), next = shapeAdjustmentAtPoint(shape, 0, { x: 20, y: 0 })
  near(next.source.adjustments.adj, 20000, .1); near(sheetShapeGeometry(next).handles[0].position.x, 20)
  assert.deepEqual(shape, before); assert.deepEqual(next.geometry, shape.geometry)
})

test('the adjustment inverse escapes a pinned derivative and clamps both ends', () => {
  const source = sheetShapeWorkbook().sheets[0].shapes[0], shape = shapeWithAdjustmentValues(source, { adj: 50000 }), moved = shapeAdjustmentAtPoint(shape, 0, { x: 10, y: 0 })
  near(moved.source.adjustments.adj, 10000, .1)
  assert.equal(shapeAdjustmentAtPoint(source, 0, { x: 1000, y: 0 }).source.adjustments.adj, 50000)
  assert.equal(shapeAdjustmentAtPoint(source, 0, { x: -1000, y: 0 }).source.adjustments.adj, 0)
})

test('invalid handle indices and accessor coordinates fail without executing the getter', () => {
  const shape = sheetShapeWorkbook().sheets[0].shapes[0]; let reads = 0
  assert.throws(() => shapeAdjustmentAtPoint(shape, 999, { x: 1, y: 1 }))
  assert.throws(() => shapeAdjustmentAtPoint(shape, 0, Object.defineProperty({ y: 0 }, 'x', { enumerable: true, get() { reads++; return 1 } })))
  assert.equal(reads, 0); assert.throws(() => shapeAdjustmentAtPoint(shape, 0, { x: NaN, y: 0 }))
})

test('connector endpoints and route controls expose stable identities and resolved world points', () => {
  const shapes = sheetShapeWorkbook().sheets[0].shapes, connector = shapes[2]
  connector.shapeData.connector.route = [{ x: 40, y: 70 }]
  const controls = shapeEditControls(connector, { shapes })
  assert.deepEqual(controls.map(control => shapeEditHandleId(control.handle)), ['endpoint:start', 'endpoint:end', 'route:0'])
  assert.equal(controls[0].bound, true); assert.deepEqual(controls[0].world, { x: resolveSheetShapeConnection(shapes[0], 0, { shapes }).x, y: resolveSheetShapeConnection(shapes[0], 0, { shapes }).y })
  assert.deepEqual(controls[2].world, { x: 220, y: 190 })
})

test('a reflected/sheared connector stores dragged free points in its own local basis', () => {
  const shapes = sheetShapeWorkbook().sheets[0].shapes, connector = shapes[2]; connector.geometry.matrix = { a: -1, b: .5, c: .25, d: 1, e: 300, f: 100 }
  const next = shapeAtEditHandle(connector, { kind: 'endpoint', end: 'start' }, { x: 200, y: 200 }, { shapes }, { skipBinding: true }), point = shapeEditControls(next, { shapes }).find(control => control.handle.kind === 'endpoint' && control.handle.end === 'start')
  near(point.world.x, 200); near(point.world.y, 200); assert.equal(next.shapeData.connector.start.shapeId, undefined)
  assert.deepEqual(next.geometry, connector.geometry); assert.equal(connector.shapeData.connector.start.shapeId, 'first')
})

test('endpoint snapping binds an actual target site and Alt-style bypass leaves a free endpoint', () => {
  const shapes = sheetShapeWorkbook().sheets[0].shapes, connector = shapes[2], site = resolveSheetShapeConnection(shapes[1], 1, { shapes }), world = { x: site.x + 2, y: site.y + 1 }, handle = { kind: 'endpoint', end: 'start' }
  const bound = shapeAtEditHandle(connector, handle, world, { shapes }, { snapDistance: 10 }), free = shapeAtEditHandle(connector, handle, world, { shapes }, { snapDistance: 10, skipBinding: true })
  assert.equal(bound.shapeData.connector.start.shapeId, 'second'); assert.equal(bound.shapeData.connector.start.connectionIndex, 1)
  assert.equal(free.shapeData.connector.start.shapeId, undefined)
  const denied = shapeAtEditHandle(connector, handle, world, { shapes }, { eligibleTarget: () => false }); assert.equal(denied.shapeData.connector.start.shapeId, undefined)
})

test('connection sites never include the connector itself or hidden/unselectable targets', () => {
  const shapes = sheetShapeWorkbook().sheets[0].shapes; shapes[0].visible = false; shapes[1].selectable = false
  assert.deepEqual(shapeConnectionSites(shapes, 'connector'), [])
})

test('editing one explicit route control retains both bindings and other bend points', () => {
  const shapes = sheetShapeWorkbook().sheets[0].shapes, connector = shapes[2]; connector.shapeData.connector.route = [{ x: 10, y: 10 }, { x: 20, y: 20 }]
  const next = shapeAtEditHandle(connector, { kind: 'route', index: 1 }, { x: 240, y: 300 }, { shapes })
  assert.deepEqual(next.shapeData.connector.route, [{ x: 10, y: 10 }, { x: 60, y: 180 }])
  assert.deepEqual(next.shapeData.connector.start, connector.shapeData.connector.start); assert.deepEqual(next.shapeData.connector.end, connector.shapeData.connector.end)
})

test('control permission bounds include the true world route beyond its author frame', () => {
  const shapes = sheetShapeWorkbook().sheets[0].shapes, connector = shapes[2]; connector.shapeData.connector.route = [{ x: 1700, y: 700 }]
  const bounds = shapeEditWorldBounds(connector, { shapes }); assert.ok(bounds.left + bounds.width >= 1880); assert.ok(bounds.top + bounds.height >= 820)
})

test('pointer previews update raster content without mutating authors and pointerup emits one guarded patch', () => {
  const f = hookFixture()
  try {
    const before = json(f.workbook.value), point = f.handlePoint('adjust:0')
    assert.equal(f.ui.begin(point, pointer('pointerdown')), true); f.ui.move({ x: point.x + 20, y: point.y }, pointer('pointermove'))
    assert.ok(f.ui.preview('first').source.adjustments.adj > 16667); assert.equal(f.commands.length, 0); assert.deepEqual(json(f.workbook.value), before)
    f.ui.end({ x: point.x + 20, y: point.y }, pointer('pointerup'))
    assert.equal(f.commands.length, 1); assert.equal(f.commands[0].id, 'sheet.command.update-shape-data'); assert.deepEqual(f.commands[0].input.expectedSelection, [shapeRef('first')])
    assert.equal(f.commands[0].input.expectedRevision, 0); assert.equal(f.commands[0].input.expectedHistoryGeneration, 0)
    assert.deepEqual(f.captured, [7]); assert.deepEqual(f.released, [7]); assert.equal(f.ui.preview('first'), undefined)
  } finally { f.dispose() }
})

test('Escape cancels pointer preview and a late pointerup cannot publish it', () => {
  const f = hookFixture()
  try {
    const point = f.handlePoint('adjust:0'); f.ui.begin(point, pointer('pointerdown')); f.ui.move({ x: point.x + 20, y: point.y }, pointer('pointermove'))
    assert.equal(f.ui.keydown(key('Escape')), true); assert.equal(f.ui.hasGesture(), false)
    assert.equal(f.ui.end(point, pointer('pointerup')), false); assert.equal(f.commands.length, 0); assert.deepEqual(f.released, [7])
  } finally { f.dispose() }
})

test('pointercancel and lost capture each discard the transient edit without history', () => {
  for (const type of ['pointercancel', 'lostpointercapture']) {
    const f = hookFixture()
    try { const point = f.handlePoint('adjust:0'); f.ui.begin(point, pointer('pointerdown')); f.ui.move({ x: point.x + 10, y: point.y }, pointer('pointermove')); assert.equal(f.ui.end(point, pointer(type)), true); assert.equal(f.commands.length, 0); assert.equal(f.ui.preview('first'), undefined) }
    finally { f.dispose() }
  }
})

test('revision/history/user/viewport or owner switches cancel stale gestures', () => {
  for (const change of [f => f.revision.value++, f => f.generation.value++, f => f.user.value = 'peer', f => f.viewport.value.zoom = 2, f => f.selection.value = [shapeRef('second')], f => f.workbook.value.id = 'other-book']) {
    const f = hookFixture()
    try { const point = f.handlePoint('adjust:0'); f.ui.begin(point, pointer('pointerdown')); f.ui.move({ x: point.x + 10, y: point.y }, pointer('pointermove')); change(f); assert.equal(f.ui.hasGesture(), false); f.ui.end(point, pointer('pointerup')); assert.equal(f.commands.length, 0) }
    finally { f.dispose() }
  }
})

test('Tab focuses Canvas controls; repeated arrows stay transient and keyup emits one edit', () => {
  const f = hookFixture()
  try {
    assert.equal(f.ui.keydown(key('Tab')), true); assert.equal(f.ui.focusedLabel.value, '形状调整点 1')
    f.ui.keydown(key('ArrowRight')); f.ui.keydown(key('ArrowRight', { repeat: true })); assert.equal(f.commands.length, 0)
    f.ui.keyup(key('ArrowRight')); assert.equal(f.commands.length, 1)
    near(f.commands[0].input.patch.source.adjustments.adj, 18667, 2)
  } finally { f.dispose() }
})

test('keyboard Escape and composition cannot publish a control edit', () => {
  const f = hookFixture()
  try { f.ui.keydown(key('Tab')); assert.equal(f.ui.keydown(key('ArrowRight', { isComposing: true, keyCode: 229 })), false); f.ui.keydown(key('ArrowRight')); f.ui.keydown(key('Escape')); f.ui.keyup(key('ArrowRight')); assert.equal(f.commands.length, 0) }
  finally { f.dispose() }
})

test('a denied candidate and an unchanged pointer press both produce no content command', () => {
  const f = hookFixture()
  try {
    const point = f.handlePoint('adjust:0'); f.ui.begin(point, pointer('pointerdown')); f.ui.end(point, pointer('pointerup')); assert.equal(f.commands.length, 0)
    f.ui.begin(point, pointer('pointerdown')); f.denied.value = true; f.ui.move({ x: point.x + 20, y: point.y }, pointer('pointermove')); f.ui.end(point, pointer('pointerup')); assert.equal(f.commands.length, 0)
  } finally { f.dispose() }
})

test('candidate-only denial rejects the whole gesture and retains the original author', () => {
  const f = hookFixture('first', candidate => (candidate.source.adjustments?.adj ?? 16667) <= 25000)
  try {
    const before = json(f.workbook.value), point = f.handlePoint('adjust:0'); f.ui.begin(point, pointer('pointerdown')); f.ui.move({ x: point.x + 20, y: point.y }, pointer('pointermove'))
    assert.match(f.ui.error.value, /权限/); f.ui.end({ x: point.x + 20, y: point.y }, pointer('pointerup'))
    assert.equal(f.commands.length, 0); assert.deepEqual(json(f.workbook.value), before)
  } finally { f.dispose() }
})

test('changing from keyboard control editing to a pointer drops the keyboard preview', () => {
  const f = hookFixture()
  try { f.ui.keydown(key('Tab')); f.ui.keydown(key('ArrowRight')); assert.equal(f.ui.hasGesture(), true); f.ui.preparePointer(); assert.equal(f.ui.hasGesture(), false); assert.equal(f.ui.focusedLabel.value, undefined); f.ui.keyup(key('ArrowRight')); assert.equal(f.commands.length, 0) }
  finally { f.dispose() }
})

test('adjustment targets share nonzero freeze origin, half-open pane clips and screenshot overlay ownership', () => {
  const f = hookFixture()
  try {
    f.workbook.value.sheets[0].frozenRows = 8; f.workbook.value.sheets[0].frozenCols = 3
    f.workbook.value.sheets[0].frozenFirstRow = 1; f.workbook.value.sheets[0].frozenFirstColumn = 1
    f.workbook.value.sheets[0].defaultRowHeight = 20; f.workbook.value.sheets[0].defaultColumnWidth = 100
    f.workbook.value.sheets[0].shapes[0].geometry.matrix.e = 180
    f.viewport.value = { ...f.viewport.value, zoom: 1.25, scrollLeft: 50, scrollTop: 30 }
    const point = f.ui.controlObstacles()[0]
    assert.ok(point); assert.equal(f.ui.hit(point)?.handle.kind, 'adjust')
    const shape = f.workbook.value.sheets[0].shapes[0], control = shapeEditControls(shape, { shapes: f.workbook.value.sheets[0].shapes })[0]
    near(point.x, 44 + (control.world.x - 100) * 1.25); near(point.y, 26 + (control.world.y - 20) * 1.25)
    assert.ok(f.ui.commands.value.every(command => command.drawingOverlay === true))
    f.ui.begin(point, pointer('pointerdown')); f.ui.move({ x: point.x + 25, y: point.y }, pointer('pointermove')); f.ui.end({ x: point.x + 25, y: point.y }, pointer('pointerup'))
    assert.equal(f.commands.length, 1); assert.ok(f.commands[0].input.patch.source.adjustments.adj > (shape.source.adjustments?.adj ?? 16667))
    const seam = f.ui.commands.value[0].clip, right = { x: seam.x + seam.width, y: point.y }
    assert.equal(f.ui.hit(right), undefined)
  } finally { f.dispose() }
})

test('consumed and IME keyup cancel an adjustment preview before a later unconsumed release', () => {
  for (const extra of [{ defaultPrevented: true }, { isComposing: true }, { keyCode: 229 }]) {
    const f = hookFixture()
    try {
      f.ui.keydown(key('Tab')); f.ui.keydown(key('ArrowRight')); assert.equal(f.ui.hasGesture(), true)
      assert.equal(f.ui.keyup(key('ArrowRight', extra)), false); assert.equal(f.ui.hasGesture(), false)
      f.ui.keyup(key('ArrowRight')); assert.equal(f.commands.length, 0)
    } finally { f.dispose() }
  }
})

test('consumed Tab keeps shape controls unfocused and focus loss cannot commit held arrows', () => {
  const f = hookFixture()
  try {
    assert.equal(f.ui.keydown(key('Tab', { defaultPrevented: true })), false); assert.equal(f.ui.focusedLabel.value, undefined)
    f.ui.keydown(key('Tab')); f.ui.keydown(key('ArrowRight')); f.ui.cancelKeyboardPreview(); f.ui.keyup(key('ArrowRight'))
    assert.equal(f.commands.length, 0); assert.equal(f.ui.hasGesture(), false)
  } finally { f.dispose() }
})
