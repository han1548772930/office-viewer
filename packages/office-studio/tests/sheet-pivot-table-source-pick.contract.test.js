// Deferred drafts: execute during the final unified validation stage.
import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { effectScope, nextTick, ref, shallowRef } from 'vue'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { useSheetPivotTableSourcePick } from '../src/components/spreadsheet/use-sheet-pivot-table-source-pick.ts'
import { pivotChartFieldButtonsIds as ids, pivotChartFieldButtonsWorkbook } from './fixtures/pivot-chart-field-buttons-fixture.js'

const reference = "'Data'!D3:H7"
function fixture(previewOverride) {
  const studio = new OfficeStudio({ workbook: pivotChartFieldButtonsWorkbook(), currentUserId: 'local-user' })
  const book = FOffice.newAPI(studio).getActiveWorkbook(), active = ref(true), slot = shallowRef()
  const generation = studio.editor.history.captureSavepoint(ids.unit).generation
  const context = { key: 'source-owner', studio, unitId: ids.unit, sheetId: ids.host, pivotTableId: ids.primary,
    current: () => slot.value === context && !studio.isDisposed && studio.editor.history.captureSavepoint(ids.unit).generation === generation,
    setOpen() {}, setBusy() {} }
  slot.value = context
  const previews = [], scope = effectScope()
  let override = previewOverride
  const ui = scope.run(() => useSheetPivotTableSourcePick({ context: () => slot.value, active: () => active.value,
    preview(target, lifecycle) {
      const entry = { target, lifecycle, closed: 0, sheetId: ids.host }
      const preview = { sheetId: () => entry.sheetId, display(sheetId) { entry.sheetId = sheetId; return true },
        close() { entry.closed++ } }
      entry.preview = preview; previews.push(entry)
      return override ? override(entry, ui, previews.length) : preview
    } }))
  onTestFinished(() => { scope.stop(); studio.dispose() })
  const state = () => ({ model: JSON.stringify(studio.getWorkbookModel(ids.unit)), revision: studio.getWorkbookRevision(ids.unit),
    generation: studio.editor.history.captureSavepoint(ids.unit).generation, undo: studio.editor.history.units[ids.unit].undo.length,
    selection: JSON.stringify(studio.getSelectionState(ids.unit, ids.host)), navigation: studio.workbenchNavigationGeneration })
  return { studio, book, active, slot, context, ui, previews, scope, state, override(value) { override = value } }
}

test('cross-sheet guides change only the temporary preview until confirmation', async () => {
  const f = fixture(), before = f.state(), pending = f.ui.begin(reference), request = f.ui.request.value
  assert.equal(request.sheetId, ids.source); assert.equal(f.previews[0].sheetId, ids.source)
  assert.equal(f.ui.display(ids.other), true); assert.equal(f.ui.request.value.sheetId, ids.other)
  assert.equal(f.ui.display('missing-sheet'), false); assert.equal(f.ui.request.value.sheetId, ids.other)
  assert.equal(f.ui.display(ids.source), true)
  const guide = f.ui.canvas.value, range = { startRow: 2, endRow: 6, startColumn: 3, endColumn: 7 }
  assert.equal(f.ui.pick('foreign-preview', range), false); assert.equal(f.ui.pick(guide.owner, range), true)
  assert.equal(f.ui.request.value.reference, reference); assert.deepEqual(f.state(), before)
  assert.equal(f.ui.confirm(request.id), true); assert.equal(await pending, reference)
  assert.equal(f.ui.request.value, undefined); assert.equal(f.ui.canvas.value, undefined)
  assert.equal(f.previews[0].closed, 1); assert.deepEqual(f.state(), before)
})

test('a preview close failure resolves the request and returns a rejected confirmation', async () => {
  const f = fixture(entry => ({ ...entry.preview, close() { entry.closed++; throw new Error('preview close failed') } }))
  const before = f.state(), pending = f.ui.begin(reference), request = f.ui.request.value
  assert.equal(f.ui.confirm(request.id), false); assert.equal(await pending, undefined)
  assert.equal(f.ui.request.value, undefined); assert.match(f.ui.error.value, /preview close failed/)
  assert.equal(f.previews[0].closed, 1); assert.deepEqual(f.state(), before)
  f.override(undefined)
  const fresh = f.ui.begin(reference); assert.equal(f.ui.confirm(f.ui.request.value.id), true); assert.equal(await fresh, reference)
})

test('a preview factory failure releases its request and permits a fresh picker', async () => {
  const f = fixture(() => { throw new Error('preview allocation failed') }), before = f.state()
  assert.equal(await f.ui.begin(reference), undefined); assert.equal(f.ui.request.value, undefined)
  assert.match(f.ui.error.value, /preview allocation failed/); assert.deepEqual(f.state(), before)
  f.override(undefined); const fresh = f.ui.begin(reference); f.ui.cancel(); assert.equal(await fresh, undefined)
  assert.equal(f.previews[1].closed, 1)
})

test('synchronous preview cancellation releases the subsequently returned preview exactly once', async () => {
  const f = fixture(entry => { entry.lifecycle.cancel(); return entry.preview }), before = f.state()
  assert.equal(await f.ui.begin(reference), undefined); assert.equal(f.ui.request.value, undefined)
  assert.equal(f.previews[0].closed, 1); assert.deepEqual(f.state(), before)
})

test('a late close callback from a replaced preview cannot cancel the newer session', async () => {
  let replacement
  const f = fixture((entry, ui, sequence) => {
    if (sequence !== 1) return entry.preview
    entry.lifecycle.cancel(); replacement = ui.begin(reference)
    return { ...entry.preview, close() { entry.closed++; entry.lifecycle.stop() } }
  })
  assert.equal(await f.ui.begin(reference), undefined)
  const current = f.ui.request.value
  assert.equal(current.id, 2); assert.equal(current.current(), true); assert.equal(f.previews[0].closed, 1)
  assert.equal(f.previews[1].closed, 0); assert.equal(f.ui.confirm(current.id), true)
  assert.equal(await replacement, reference); assert.equal(f.previews[1].closed, 1)
})

test.each(['factory', 'close'])('a stale %s failure preserves the newer picker error and request', async boundary => {
  let replacement, replacementError
  const f = fixture((entry, ui, sequence) => {
    if (sequence !== 1) return entry.preview
    entry.lifecycle.cancel(); replacement = ui.begin(reference)
    const current = ui.request.value
    ui.update(current.id, "'Data'!D3:H3")
    assert.equal(ui.confirm(current.id), false)
    replacementError = ui.error.value
    if (boundary === 'factory') throw new Error('stale preview factory failed')
    return { ...entry.preview, close() { entry.closed++; entry.lifecycle.stop(); throw new Error('stale preview close failed') } }
  })
  assert.equal(await f.ui.begin(reference), undefined)
  const current = f.ui.request.value
  assert.equal(current.id, 2); assert.equal(current.current(), true)
  assert.match(replacementError, /标题行/); assert.equal(f.ui.error.value, replacementError)
  assert.equal(f.previews[1].closed, 0)
  f.ui.update(current.id, reference); assert.equal(f.ui.confirm(current.id), true)
  assert.equal(await replacement, reference); assert.equal(f.previews[1].closed, 1)
})

test('a display failure releases the pending picker without publishing content', async () => {
  const f = fixture(entry => ({ ...entry.preview, display(sheetId) {
    if (sheetId === ids.other) throw new Error('preview display failed')
    return entry.preview.display(sheetId)
  } }))
  const before = f.state(), pending = f.ui.begin(reference)
  assert.equal(f.ui.display(ids.other), false); assert.equal(await pending, undefined)
  assert.equal(f.ui.request.value, undefined); assert.equal(f.previews[0].closed, 1)
  assert.match(f.ui.error.value, /preview display failed/); assert.deepEqual(f.state(), before)
  f.override(undefined)
  const fresh = f.ui.begin(reference); f.ui.cancel(); assert.equal(await fresh, undefined)
})

test('a replaced display failure cannot release or report an error to the newer picker', async () => {
  let replacement
  const f = fixture((entry, ui, sequence) => sequence === 1 ? { ...entry.preview, display(sheetId) {
    if (sheetId !== ids.other) return entry.preview.display(sheetId)
    entry.lifecycle.cancel(); replacement = ui.begin(reference)
    throw new Error('stale preview display failed')
  } } : entry.preview)
  const before = f.state(), pending = f.ui.begin(reference)
  assert.equal(f.ui.display(ids.other), false); assert.equal(await pending, undefined)
  const current = f.ui.request.value
  assert.equal(current.id, 2); assert.equal(current.current(), true); assert.equal(f.ui.error.value, '')
  assert.equal(f.previews[0].closed, 1); assert.equal(f.previews[1].closed, 0)
  assert.equal(f.ui.confirm(current.id), true); assert.equal(await replacement, reference)
  assert.equal(f.previews[1].closed, 1); assert.deepEqual(f.state(), before)
})

test('scroll restoration stays legal after completion until a newer session or owner change', async () => {
  const f = fixture(), pending = f.ui.begin(reference), first = f.previews[0]
  assert.equal(f.ui.confirm(f.ui.request.value.id), true); assert.equal(await pending, reference)
  assert.doesNotThrow(() => first.lifecycle.restore())
  const fresh = f.ui.begin(reference)
  assert.throws(() => first.lifecycle.restore(), /已过期/)
  f.ui.cancel(); assert.equal(await fresh, undefined)
  assert.doesNotThrow(() => f.previews[1].lifecycle.restore())
  f.active.value = false
  assert.throws(() => f.previews[1].lifecycle.restore(), /已过期/)
})

test.each(['context', 'active', 'user', 'revision', 'history'])('%s invalidation refuses old references and releases their preview', async boundary => {
  const f = fixture(), pending = f.ui.begin(reference), request = f.ui.request.value
  if (boundary === 'context') f.slot.value = { ...f.context, key: 'replacement-owner', current: () => true }
  if (boundary === 'active') f.active.value = false
  if (boundary === 'user') Object.defineProperty(f.studio, 'currentUserId', { value: 'peer', configurable: true })
  if (boundary === 'revision') f.book.getSheetBySheetId(ids.source).getRange('E4').setValue(111)
  if (boundary === 'history') f.studio.editor.history.clear(ids.unit)
  await nextTick(); assert.equal(f.ui.confirm(request.id), false)
  assert.equal(await pending, undefined); assert.equal(f.ui.request.value, undefined)
  assert.equal(f.previews[0].closed, 1)
  assert.throws(() => f.previews[0].lifecycle.restore(), /已过期/)
})

test('invalid source data keeps the draft for correction and never publishes content', async () => {
  const f = fixture(), before = f.state(), pending = f.ui.begin(reference), request = f.ui.request.value
  f.ui.update(request.id, "'Data'!D3:H3")
  assert.equal(f.ui.confirm(request.id), false); assert.match(f.ui.error.value, /标题行/)
  assert.equal(f.ui.request.value, request); assert.equal(f.previews[0].closed, 0); assert.deepEqual(f.state(), before)
  f.ui.update(request.id, reference); assert.equal(f.ui.confirm(request.id), true); assert.equal(await pending, reference)
})

test('disposing the owning scope releases the pending preview and reference', async () => {
  const f = fixture(), before = f.state(), pending = f.ui.begin(reference)
  f.scope.stop(); assert.equal(await pending, undefined); assert.equal(f.previews[0].closed, 1)
  assert.equal(f.ui.request.value, undefined); assert.deepEqual(f.state(), before)
  assert.equal(await f.ui.begin(reference), undefined)
})

test('sidebar source pins typed coordinates to the displayed sheet and suspends drags during IME', async () => {
  const f = fixture(), before = f.state(), pending = f.ui.begin(reference), request = f.ui.request.value
  const old = f.ui.canvas.value, range = { startRow: 1, endRow: 2, startColumn: 0, endColumn: 1 }
  f.ui.composing.value = true
  assert.ok(f.previews[0].lifecycle.busy())
  f.previews[0].lifecycle.cancel()
  assert.equal(f.ui.display(ids.other), false); assert.equal(f.ui.confirm(request.id), false)
  assert.equal(f.ui.pick(old.owner, range), false)
  f.ui.composing.value = false
  f.ui.update(request.id, 'D3:H7'); assert.ok(f.ui.display(ids.other))
  assert.equal(request.reference, reference)
  assert.ok(f.ui.display(ids.source)); assert.equal(old.canSelect(range), false)
  old.onPreview(range); assert.equal(request.reference, reference)
  assert.equal(f.ui.confirm(request.id), true); assert.equal(await pending, reference)
  assert.deepEqual(f.state(), before)
})

test('source picker keeps typed input when a delayed drag or obsolete cancel arrives', async () => {
  const f = fixture(), first = f.ui.begin(reference), id = f.ui.request.value.id
  f.ui.cancel(id); assert.equal(await first, undefined)
  const pending = f.ui.begin(reference), request = f.ui.request.value, drag = f.ui.canvas.value
  f.ui.composition(id, true); f.ui.cancel(id)
  assert.equal(f.ui.request.value, request); assert.equal(f.ui.composing.value, false)
  f.ui.update(request.id, 'D3:H7'); drag.onPreview({ startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 })
  assert.equal(request.reference, 'D3:H7')
  f.ui.composition(request.id, true); f.ui.cancel(request.id); assert.equal(f.ui.request.value, request)
  f.ui.composition(request.id, false); f.ui.cancel(request.id); assert.equal(await pending, undefined)
})
