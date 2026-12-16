import assert from 'node:assert/strict'
import { test } from 'vitest'
import { effectScope, ref, shallowRef } from 'vue'
import { drawingAffineFrame, drawingAffineFromFrame } from '../src/domain/drawing-affine.ts'
import { normalizeDrawingState, SHEET_DRAWING_GROUP_COMMAND_IDS } from '../src/features/drawing-groups/index.ts'
import { transformDrawingGeometry } from '../src/features/drawing-groups/drawing-group-geometry.ts'
import { sheetDrawingControlPanes } from '../src/features/sheet-drawings/sheet-drawing-controls.ts'
import { useSheetDrawingCanvas } from '../src/components/spreadsheet/use-sheet-drawing-canvas.ts'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { sheetDrawingWorkbook } from './fixtures/sheet-drawing-model-fixture.js'

// Deferred controller contracts: run only in the later unified validation phase.
const json = value => JSON.parse(JSON.stringify(value))
const near = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-7, `${actual} != ${expected}`)
const pointer = (type, extra = {}) => ({ type, button: 0, pointerId: 7, pointerType: 'mouse', shiftKey: false, altKey: false,
  ctrlKey: false, metaKey: false, preventDefault() {}, stopPropagation() {}, ...extra })
const keyboard = (key, extra = {}) => ({ key, defaultPrevented: false, isComposing: false, keyCode: 0, shiftKey: false, altKey: false, ctrlKey: false, metaKey: false,
  preventDefault() { this.defaultPrevented = true }, stopPropagation() { this.stopped = true }, ...extra })
function fixture({ focus, release, captureError, small = false, resizeBehavior } = {}) {
  const model = sheetDrawingWorkbook(), grid = new SpreadsheetGeometry(toExcelWorkbookView(model).sheets[0]),
    geometry = drawingAffineFromFrame({ left: 250, top: 200, width: small ? 12 : 160, height: small ? 8 : 100 }),
    object = { ref: { kind: 'shape', id: 'shape' }, sheetId: 'data', geometry, ...(resizeBehavior ? { resizeBehavior } : {}) },
    scene = shallowRef({ sheetId: 'data', objects: [object], state: normalizeDrawingState({ sheetId: 'data', objects: [object] }) }),
    selection = shallowRef([{ ...object.ref }]), unit = ref('book'), revision = ref(4), generation = ref(8), user = ref('editor'), blocked = ref(false),
    viewport = shallowRef({ width: 1200, height: 800, zoom: 1.25, scrollLeft: 10, scrollTop: 20, headerWidth: grid.headerWidth, headerHeight: grid.headerHeight }),
    scope = effectScope(), commands = [], captures = [], releases = []
  const state = { scene, selection, unit, revision, generation, user, blocked, viewport }
  const ui = scope.run(() => useSheetDrawingCanvas({ scene: () => scene.value, geometry: () => grid, viewport: () => viewport.value, selection: () => selection.value,
    unitId: () => unit.value, revision: () => revision.value, generation: () => generation.value, userId: () => user.value, blocked: () => blocked.value,
    visible: () => true, color: () => '#0066cc', background: () => '#fff',
    select(ref, additive, preserve) { if (!preserve) selection.value = ref ? additive ? [...selection.value, ref] : [ref] : [] },
    command: (id, input) => commands.push({ id, input: json(input) }), focus: () => focus?.(state),
    capture(id) { if (captureError) throw new Error('fixture capture rejected'); captures.push(id) }, release(id) { releases.push(id); release?.(state) }, render() {},
  }))
  return { ...state, ui, commands, captures, releases, geometry, control(handle = 'se') {
    const controls = sheetDrawingControlPanes(grid, viewport.value, scene.value.objects[0].geometry)[0].controls
    return handle === 'rotate' ? controls.rotation.controlCenter : controls.resize.find(control => control.handle === handle).center
  }, dispose() { ui.cancel(); scope.stop() } }
}

test('ordinary shape pointer preview shares Canvas geometry and commits one guarded transform with its retained cursor', () => {
  const f = fixture()
  try {
    const before = json(f.scene.value), start = f.control(), end = { x: start.x + 40, y: start.y + 12.5 }
    assert.equal(f.ui.begin(start, pointer('pointerdown')), true); assert.equal(f.ui.dragCursor(), 'se-resize')
    f.ui.move(end, pointer('pointermove')); assert.equal(f.commands.length, 0); assert.deepEqual(json(f.scene.value), before)
    const preview = f.ui.previewGeometry.value.get('shape:shape'); assert.ok(preview)
    near(drawingAffineFrame(preview).width, 192); near(drawingAffineFrame(preview).height, 120)
    assert.ok(f.ui.commands.value.every(command => command.drawingOverlay === true))
    f.ui.end(end, pointer('pointerup')); assert.equal(f.commands.length, 1); assert.equal(f.ui.hasGesture(), false)
    const command = f.commands[0]; assert.equal(command.id, SHEET_DRAWING_GROUP_COMMAND_IDS.transform)
    assert.deepEqual(command.input.expectedSelection, [{ kind: 'shape', id: 'shape' }]); assert.equal(command.input.expectedRevision, 4)
    near(drawingAffineFrame(transformDrawingGeometry(f.geometry, command.input.delta)).width, 192)
    assert.deepEqual(f.captures, [7]); assert.deepEqual(f.releases, [7])
  } finally { f.dispose() }
})

for (const [name, change] of [
  ['unit', f => { f.unit.value = 'replacement' }], ['history generation', f => { f.generation.value++ }], ['revision', f => { f.revision.value++ }],
  ['user', f => { f.user.value = 'peer' }], ['mode', f => { f.blocked.value = true }], ['selection', f => { f.selection.value = [] }],
  ['zoom', f => { f.viewport.value = { ...f.viewport.value, zoom: 2 } }], ['header', f => { f.viewport.value = { ...f.viewport.value, headerWidth: 60 } }],
  ['author scene', f => { f.scene.value = { ...f.scene.value, objects: [{ ...f.scene.value.objects[0], editable: false }] } }],
]) test(name + ' changes retire an ordinary drawing preview before a late pointerup', () => {
  const f = fixture()
  try {
    const start = f.control(), end = { x: start.x + 25, y: start.y + 12.5 }; f.ui.begin(start, pointer('pointerdown')); f.ui.move(end, pointer('pointermove'))
    change(f); assert.equal(f.ui.hasGesture(), false); f.ui.end(end, pointer('pointerup')); assert.equal(f.commands.length, 0)
  } finally { f.dispose() }
})

test('focus reentry rejects a gesture before capture, and release reentry rejects its final candidate', () => {
  for (const phase of ['focus', 'release']) {
    const f = fixture({ [phase]: state => { state.unit.value = 'reentrant replacement' } })
    try {
      const start = f.control(), end = { x: start.x + 25, y: start.y + 12.5 }; f.ui.begin(start, pointer('pointerdown'))
      if (phase === 'focus') { assert.equal(f.ui.hasGesture(), false); assert.deepEqual(f.captures, []) }
      else { f.ui.move(end, pointer('pointermove')); f.ui.end(end, pointer('pointerup')) }
      assert.equal(f.commands.length, 0)
    } finally { f.dispose() }
  }
})

test('capture failure and a subsequent invalid pointer result never publish the preceding valid preview', () => {
  const failed = fixture({ captureError: true })
  try { failed.ui.begin(failed.control(), pointer('pointerdown')); assert.equal(failed.ui.hasGesture(), false); assert.match(failed.ui.error.value, /capture/); assert.equal(failed.commands.length, 0) } finally { failed.dispose() }
  const f = fixture()
  try {
    const start = f.control(); f.ui.begin(start, pointer('pointerdown')); f.ui.move({ x: start.x + 25, y: start.y + 12.5 }, pointer('pointermove'))
    assert.ok(f.ui.previewGeometry.value.size); f.ui.move({ x: NaN, y: start.y }, pointer('pointermove'))
    assert.equal(f.ui.previewGeometry.value.size, 0); f.ui.end({ x: NaN, y: start.y }, pointer('pointerup')); assert.equal(f.commands.length, 0)
  } finally { f.dispose() }
})

test('a small imported shape press/release and canceled transform preserve its exact author dimensions', () => {
  const f = fixture({ small: true })
  try {
    const before = json(f.scene.value), start = f.control(); f.ui.begin(start, pointer('pointerdown')); f.ui.end(start, pointer('pointerup'))
    assert.deepEqual(json(f.scene.value), before); assert.equal(f.commands.length, 0)
    f.ui.begin(start, pointer('pointerdown')); f.ui.move({ x: start.x + 25, y: start.y + 12.5 }, pointer('pointermove'))
    f.ui.end(start, pointer('pointercancel')); assert.equal(f.commands.length, 0); assert.deepEqual(json(f.scene.value), before)
  } finally { f.dispose() }
})

test('height-auto retains only horizontal handles and pointer hover uses the actual rendered capability', () => {
  const f = fixture({ resizeBehavior: 'height-auto' })
  try {
    assert.equal(f.ui.hasControlAt(f.control('n')), false); assert.equal(f.ui.hasControlAt(f.control('e')), true)
    assert.equal(f.ui.controlCursor(f.control('e')), 'e-resize')
  } finally { f.dispose() }
})

test('ordinary shapes use one shared move/delete command with the guarded selection and revision', () => {
  const f = fixture()
  try {
    f.ui.keydown(keyboard('ArrowLeft')); f.ui.keydown(keyboard('ArrowDown', { shiftKey: true })); f.ui.keydown(keyboard('Backspace'))
    assert.deepEqual(f.commands.map(command => command.id), ['sheet.command.move-drawing', 'sheet.command.move-drawing', 'sheet.command.remove-sheet-drawings'])
    assert.deepEqual(f.commands.slice(0, 2).map(command => [command.input.direction, command.input.step]), [[3, 1], [2, 10]])
    for (const command of f.commands) {
      assert.equal(command.input.expectedRevision, 4); assert.equal(command.input.expectedHistoryGeneration, 8)
      assert.deepEqual(command.input.expectedSelection, [{ kind: 'shape', id: 'shape' }]); assert.deepEqual(command.input.host, { unitId: 'book', sheetId: 'data' })
    }
  } finally { f.dispose() }
})

test('consumed/IME arrows and modified drawing deletion never become worksheet drawing actions', () => {
  const f = fixture()
  try {
    for (const extra of [{ defaultPrevented: true }, { isComposing: true }, { keyCode: 229 }, { ctrlKey: true }, { metaKey: true }, { altKey: true }]) {
      assert.equal(f.ui.keydown(keyboard('ArrowRight', extra)), false)
      assert.equal(f.ui.keydown(keyboard('Delete', extra)), false)
    }
    assert.equal(f.commands.length, 0)
  } finally { f.dispose() }
})

test('locked shape movement is consumed and Escape clears its selection without a content command', () => {
  const f = fixture()
  try {
    f.scene.value = { ...f.scene.value, objects: [{ ...f.scene.value.objects[0], editable: false }] }
    const event = keyboard('ArrowRight'); assert.equal(f.ui.keydown(event), true); assert.equal(event.defaultPrevented, true); assert.equal(event.stopped, true)
    f.ui.keydown(keyboard('Delete')); assert.equal(f.commands.length, 0)
    f.ui.keydown(keyboard('Escape')); assert.deepEqual(f.selection.value, []); assert.equal(f.commands.length, 0)
  } finally { f.dispose() }
})

test('Escape first cancels a pointer transform and releases capture, then exits drawing selection', () => {
  const f = fixture()
  try {
    const start = f.control(), end = { x: start.x + 25, y: start.y + 12.5 }
    f.ui.begin(start, pointer('pointerdown')); f.ui.move(end, pointer('pointermove')); f.ui.keydown(keyboard('ArrowRight')); assert.equal(f.commands.length, 0)
    f.ui.keydown(keyboard('Escape')); assert.equal(f.ui.hasGesture(), false); assert.deepEqual(f.releases, [7]); assert.deepEqual(f.selection.value, [{ kind: 'shape', id: 'shape' }])
    f.ui.end(end, pointer('pointerup')); assert.equal(f.commands.length, 0)
    f.ui.keydown(keyboard('Escape')); assert.deepEqual(f.selection.value, [])
  } finally { f.dispose() }
})

test('Delete cannot retarget a newer host from the pointer-release callback', () => {
  const f = fixture({ release: state => { state.unit.value = 'replacement'; state.generation.value++ } })
  try {
    const start = f.control(); f.ui.begin(start, pointer('pointerdown')); f.ui.move({ x: start.x + 20, y: start.y }, pointer('pointermove'))
    assert.equal(f.ui.keydown(keyboard('Delete')), true); assert.equal(f.ui.hasGesture(), false); assert.equal(f.commands.length, 0)
  } finally { f.dispose() }
})
