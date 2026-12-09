import assert from 'node:assert/strict'
import { afterAll, test } from 'vitest'
import { Window } from 'happy-dom'
import { effectScope, ref, shallowRef } from 'vue'
import { sheetDrawingKeyboardAllowed } from '../src/features/sheet-drawings/sheet-drawing-keyboard.ts'
import { useSheetImageCanvas } from '../src/components/spreadsheet/use-sheet-image-canvas.ts'
import { useSheetSmartArtCanvas } from '../src/components/spreadsheet/use-sheet-smart-art-canvas.ts'
import { createSheetSmartArtFromLayout, SHEET_SMART_ART_CATALOG } from '../src/features/sheet-shapes/sheet-smart-art-catalog.ts'
import { drawingAffineFromFrame } from '../src/domain/drawing-affine.ts'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { sheetDrawingWorkbook } from './fixtures/sheet-drawing-model-fixture.js'

// Deferred input ownership/controller contracts. Native IME and focus acceptance remain in the browser drafts.
const browser = new Window(), otherRealm = new Window(), json = value => JSON.parse(JSON.stringify(value))
afterAll(async () => { await browser.happyDOM.close(); await otherRealm.happyDOM.close() })
const key = (value, extra = {}) => ({ key: value, defaultPrevented: false, isComposing: false, keyCode: 0,
  ctrlKey: false, metaKey: false, altKey: false, shiftKey: false,
  preventDefault() { this.defaultPrevented = true }, stopPropagation() { this.stopped = true }, ...extra })

test('consumed and composing keyboard events never own a drawing action', () => {
  for (const extra of [{ defaultPrevented: true }, { isComposing: true }, { keyCode: 229 }])
    assert.equal(sheetDrawingKeyboardAllowed(key('Delete', extra)), false)
  assert.equal(sheetDrawingKeyboardAllowed(key('ArrowRight')), true)
  assert.equal(sheetDrawingKeyboardAllowed(key('ArrowRight'), { host: null }), false)
})

test('native and library controls keep their keys, including targets from another embedding realm', () => {
  const host = browser.document.createElement('div')
  for (const tag of ['input', 'textarea', 'select', 'button', 'a', 'div']) {
    const control = browser.document.createElement(tag)
    if (tag === 'a') control.setAttribute('href', '#test')
    if (tag === 'div') control.setAttribute('contenteditable', 'true')
    host.append(control)
    assert.equal(sheetDrawingKeyboardAllowed(key('Delete', { target: control }), { host }), false, tag)
  }
  for (const role of ['textbox', 'combobox', 'spinbutton', 'slider', 'button', 'checkbox', 'radio', 'switch', 'tab', 'menuitemcheckbox']) {
    const control = otherRealm.document.createElement('div'); control.setAttribute('role', role)
    assert.equal(sheetDrawingKeyboardAllowed(key('ArrowRight', { target: control })), false, role)
  }
})

test('Canvas button exceptions belong to their host and never exempt an inner form editor', () => {
  const host = browser.document.createElement('div'), button = browser.document.createElement('button'), icon = browser.document.createElement('span'),
    otherHost = browser.document.createElement('div'), otherButton = browser.document.createElement('button')
  button.className = otherButton.className = 'chart-hitbox'; button.append(icon); host.append(button); otherHost.append(otherButton)
  const scope = { host, controls: '.chart-hitbox' }
  assert.equal(sheetDrawingKeyboardAllowed(key('ArrowRight', { target: icon }), scope), true)
  assert.equal(sheetDrawingKeyboardAllowed(key('ArrowRight', { target: otherButton }), scope), false)
  const editor = browser.document.createElement('input'); button.append(editor)
  assert.equal(sheetDrawingKeyboardAllowed(key('Delete', { target: editor }), scope), false)
})

test('a retargeted shadow event still excludes its inner input and rejects the other owner', () => {
  const host = browser.document.createElement('div'), shadowHost = browser.document.createElement('div'), input = otherRealm.document.createElement('input'),
    otherHost = browser.document.createElement('div')
  host.append(shadowHost)
  const event = key('Delete', { target: shadowHost, composedPath: () => [input, shadowHost, host] })
  assert.equal(sheetDrawingKeyboardAllowed(event, { host }), false)
  assert.equal(sheetDrawingKeyboardAllowed(event, { host: otherHost }), false)
  assert.equal(sheetDrawingKeyboardAllowed(key('Escape', { target: shadowHost, composedPath: () => [shadowHost, host] }), { host }), true)
})

function imageFixture() {
  const model = sheetDrawingWorkbook(), renderSheet = shallowRef(toExcelWorkbookView(model).sheets[0]), grid = new SpreadsheetGeometry(renderSheet.value),
    selected = shallowRef(['a']), editing = ref(false), composing = ref(false), painter = ref(false), revision = ref(4), scope = effectScope(), commands = []
  // Keep decoding outside this keyboard contract; the workbench drafts use the actual media and Canvas.
  const ui = scope.run(() => useSheetImageCanvas({ geometry: () => grid, sheet: () => renderSheet.value,
    viewport: () => ({ width: 1, height: 1, zoom: 1.25, scrollLeft: 0, scrollTop: 0 }),
    selectedId: () => selected.value.at(-1), selectedIds: () => selected.value, revision: () => revision.value, userId: () => 'local-user',
    editing: () => editing.value, composing: () => composing.value, painter: () => painter.value, color: () => '#06c', background: () => '#fff',
    select: id => { selected.value = id ? [id] : [] }, edit: id => commands.push({ kind: 'edit', id }),
    update: () => commands.push({ kind: 'fallback' }), updateBatch: () => commands.push({ kind: 'fallback-batch' }),
    nudge: (ids, direction, step, expectedRevision) => { commands.push({ kind: 'nudge', ids: [...ids], direction, step, expectedRevision }); return true },
    remove: id => commands.push({ kind: 'remove', ids: [id] }), removeMany: ids => commands.push({ kind: 'remove', ids }),
    crop() {}, render() {},
  }))
  return { ui, renderSheet, selected, editing, composing, painter, revision, commands, dispose() { scope.stop(); ui.cancel() } }
}

test('single and multiple images dispatch the common move once with world-pixel steps and the captured revision', () => {
  const f = imageFixture()
  try {
    assert.equal(f.ui.keydown(key('ArrowRight')), true)
    f.selected.value = ['a', 'd']; assert.equal(f.ui.keydown(key('ArrowUp', { shiftKey: true })), true)
    assert.deepEqual(f.commands, [{ kind: 'nudge', ids: ['a'], direction: 1, step: 1, expectedRevision: 4 },
      { kind: 'nudge', ids: ['a', 'd'], direction: 0, step: 10, expectedRevision: 4 }])
    f.ui.keydown(key('Backspace')); assert.deepEqual(f.commands.at(-1), { kind: 'remove', ids: ['a', 'd'] })
  } finally { f.dispose() }
})

test('image composition, painter, editor focus and modified delete do not dispatch content actions', () => {
  const f = imageFixture()
  try {
    for (const extra of [{ defaultPrevented: true }, { isComposing: true }, { keyCode: 229 }, { ctrlKey: true }, { metaKey: true }, { altKey: true },
      { target: otherRealm.document.createElement('input') }]) assert.equal(f.ui.keydown(key('Delete', extra)), false)
    for (const blocked of [f.editing, f.composing, f.painter]) { blocked.value = true; assert.equal(f.ui.keydown(key('ArrowRight')), false); blocked.value = false }
    assert.equal(f.commands.length, 0)
  } finally { f.dispose() }
})

test('denied image arrows are consumed without moving worksheet cells; Escape only clears view selection', () => {
  const f = imageFixture()
  try {
    f.renderSheet.value = { ...f.renderSheet.value, worksheetProtection: { id: 'denied', permissionId: 'denied', unitType: 'worksheet',
      ownerUserId: 'peer', allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView' } }
    const event = key('ArrowRight'); assert.equal(f.ui.keydown(event), true); assert.equal(event.defaultPrevented, true); assert.equal(event.stopped, true)
    assert.equal(f.ui.keydown(key('Delete')), true); assert.equal(f.commands.length, 0)
    f.ui.keydown(key('Escape')); assert.deepEqual(f.selected.value, []); assert.equal(f.commands.length, 0)
  } finally { f.dispose() }
})

function smartArtFixture() {
  const model = sheetDrawingWorkbook(), grid = new SpreadsheetGeometry(toExcelWorkbookView(model).sheets[0]),
    smartArt = createSheetSmartArtFromLayout(SHEET_SMART_ART_CATALOG[0].id, { idPrefix: 'keyboard-smart-art' }),
    parent = { id: 'smart-art', sheetId: 'data', geometry: drawingAffineFromFrame({ left: 100, top: 100, width: smartArt.viewport.width, height: smartArt.viewport.height }),
      source: { kind: 'preset', preset: 'rect' }, style: {}, shapeData: { smartArt } },
    parents = shallowRef([parent]), blocked = ref(false), scope = effectScope(), commands = []
  const ui = scope.run(() => useSheetSmartArtCanvas({ unitId: () => 'book', sheetId: () => 'data', parents: () => parents.value,
    selection: () => [{ kind: 'shape', id: parent.id }], geometry: () => grid, viewport: () => ({ width: 1200, height: 800, zoom: 1, scrollLeft: 0, scrollTop: 0 }),
    revision: () => 4, generation: () => 8, userId: () => 'local-user', blocked: () => blocked.value, color: () => '#06c', background: () => '#fff',
    canEdit: () => true, select() {}, command: (id, input) => commands.push({ id, input: json(input) }), focus() {}, capture() {}, release() {}, render() {},
  }))
  // The API can enter a parent without a hit child and uses its first retained presentation identity.
  ui.enter(parent.id, { x: -1000, y: -1000 })
  return { ui, commands, parents, blocked, dispose() { ui.cancel(); scope.stop() } }
}

test('SmartArt repeated arrows preview one child and consumed keyup or focus loss discards the pending operation', () => {
  const f = smartArtFixture()
  try {
    const before = json(f.parents.value)
    f.ui.keydown(key('ArrowRight')); f.ui.keydown(key('ArrowRight', { repeat: true })); assert.equal(f.commands.length, 0)
    assert.equal(f.ui.keyup(key('ArrowRight', { defaultPrevented: true })), false); assert.equal(f.ui.hasGesture(), false)
    f.ui.keyup(key('ArrowRight')); assert.equal(f.commands.length, 0)
    f.ui.keydown(key('ArrowDown')); f.ui.focusOut(); f.ui.keyup(key('ArrowDown')); assert.equal(f.commands.length, 0)
    assert.deepEqual(json(f.parents.value), before)
    f.ui.keydown(key('ArrowRight')); f.ui.keyup(key('ArrowRight')); assert.equal(f.commands.length, 1)
    assert.equal(f.commands[0].input.smartArtOperations.length, 1); assert.equal(f.commands[0].input.expectedHistoryGeneration, 8)
  } finally { f.dispose() }
})

test('SmartArt text keeps its explicit Ctrl+Enter/Escape commands while consumed and IME keys remain untouched', () => {
  const f = smartArtFixture()
  try {
    for (let index = 0; index < f.ui.parent.value.shapeData.smartArt.presentationOrder.length
      && ['image', 'connector'].includes(f.ui.presentation.value.role); index++) f.ui.keydown(key('Tab'))
    f.ui.keydown(key('Enter')); assert.ok(f.ui.textEdit.value)
    f.ui.draft.value += ' edited'
    const target = otherRealm.document.createElement('textarea')
    assert.equal(f.ui.keydown(key('Enter', { ctrlKey: true, target, defaultPrevented: true })), false)
    assert.equal(f.ui.keydown(key('Enter', { ctrlKey: true, target, isComposing: true })), false)
    assert.equal(f.commands.length, 0); assert.ok(f.ui.textEdit.value)
    f.ui.keydown(key('Enter', { ctrlKey: true, target })); assert.equal(f.commands.length, 1)
    f.ui.keydown(key('Enter')); assert.ok(f.ui.textEdit.value); f.ui.cancelKeyboardPreview(); assert.ok(f.ui.textEdit.value)
    f.ui.keydown(key('Escape', { target })); assert.equal(f.ui.textEdit.value, undefined); assert.equal(f.commands.length, 1)
  } finally { f.dispose() }
})
