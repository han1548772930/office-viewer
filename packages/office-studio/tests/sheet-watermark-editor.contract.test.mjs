import assert from 'node:assert/strict'
import { beforeAll, afterAll, afterEach, test } from 'vitest'
import { createServer } from 'vite'
import { effectScope, nextTick, ref, shallowRef } from 'vue'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { toExcelWorkbookView, applyExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { createSheetWatermark } from '../src/features/sheet-watermark/sheet-watermark-model.ts'
import { SHEET_WATERMARK_COMMANDS as commands } from '../src/features/sheet-watermark/sheet-watermark-commands.ts'

// Deferred document-scope command/controller drafts; instance settings and native Office contracts are owned by the shared batch.
let server, OfficeStudio, editors, useSheetWatermark
const studios = new Set(), scopes = new Set()
beforeAll(async () => {
  server = await createServer({ cacheDir: 'node_modules/.vite/sheet-watermark-editor', optimizeDeps: { noDiscovery: true },
    server: { middlewareMode: true, hmr: false, ws: false }, appType: 'custom', logLevel: 'error' })
  ;({ OfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio.ts'))
  editors = await server.ssrLoadModule('/packages/office-studio/src/api/sheet-watermark-editors.ts')
  ;({ useSheetWatermark } = await server.ssrLoadModule('/packages/office-studio/src/components/spreadsheet/use-sheet-watermark.ts'))
})
afterEach(() => { for (const scope of scopes) scope.stop(); scopes.clear(); for (const studio of studios) studio.dispose(); studios.clear() })
afterAll(async () => server?.close())
const watermark = content => createSheetWatermark('text', { content: content ?? 'Author' })
const copy = value => JSON.parse(JSON.stringify(value))
function sample(withWatermark = false) {
  const model = createBlankWorkbook(); model.id = 'watermark-editor'; model.calculationMode = 'manual'
  model.activeSheetId = model.sheets[0].id = 'data'; model.sheets[0].rowCount = 30; model.sheets[0].columnCount = 12
  model.sheets[0].cells['0:0'] = createCell(0, 0, 'Original'); const other = createBlankSheet('Other'); other.id = 'other'; model.sheets.push(other)
  if (withWatermark) model.watermark = watermark()
  return model
}
function open(model = sample()) { const studio = new OfficeStudio({ workbook: model, currentUserId: 'editor' }); studios.add(studio); return studio }
const target = studio => ({ unitId: studio.activeWorkbookId, sheetId: 'data' })
const history = studio => studio.editor.history.units[studio.activeWorkbookId]?.undo.length ?? 0
function host(studio, model = sample()) {
  const view = ref(toExcelWorkbookView(studio?.getWorkbookModel(studio.activeWorkbookId) ?? model)), owner = shallowRef(studio), active = ref(true),
    user = ref('editor'), editable = ref(true), calls = { changed: [], focused: 0, applied: 0, notices: [] }, scope = effectScope()
  scopes.add(scope)
  const context = { studio: () => owner.value, workbook: () => view.value, sheetId: () => view.value.activeSheetId,
    userId: () => user.value, user: () => ({ name: '张三', uid: user.value }), active: () => active.value, finishEdit: () => editable.value,
    applyView: value => { view.value = value; calls.applied++ }, changed: options => calls.changed.push(options), focus: () => calls.focused++, notify: value => calls.notices.push(value) }
  const ui = scope.run(() => useSheetWatermark(context))
  return { view, owner, active, user, editable, context, ui, calls, scope }
}

test('set/edit/delete are separate atomic author edits with one history entry each and unchanged cell contents', () => {
  const studio = open(), before = copy(studio.getWorkbookModel(studio.activeWorkbookId).sheets)
  for (const [id, fields] of [[commands.set, { watermark: watermark() }], [commands.set, { watermark: watermark('Changed') }], [commands.remove, {}]]) {
    assert.equal(studio.executeCommandSync(id, { ...target(studio), ...fields }), true)
  }
  assert.equal(history(studio), 3); assert.deepEqual(studio.getWorkbookModel(studio.activeWorkbookId).sheets, before)
  assert.equal(studio.getWorkbookModel(studio.activeWorkbookId).watermark, undefined)
  assert.equal(studio.undo('workbook', studio.activeWorkbookId), true)
  assert.equal(studio.getWorkbookModel(studio.activeWorkbookId).watermark.config.text.content, 'Changed')
  assert.equal(studio.redo('workbook', studio.activeWorkbookId), true); assert.equal(studio.getWorkbookModel(studio.activeWorkbookId).watermark, undefined)
})

test('identical settings and deleting an absent author create no content history', () => {
  const studio = open()
  assert.equal(studio.executeCommandSync(commands.remove, target(studio)), false)
  studio.executeCommandSync(commands.set, { ...target(studio), watermark: watermark() })
  assert.equal(studio.executeCommandSync(commands.set, { ...target(studio), watermark: watermark() }), false); assert.equal(history(studio), 1)
})

test('watermark events describe the workbook resource and do not fabricate a cell-value event', () => {
  const studio = open(), events = [], cells = []
  studio.events.addEvent('SheetWatermarkChanged', event => events.push(event)); studio.events.addEvent('SheetValueChanged', event => cells.push(event))
  studio.executeCommandSync(commands.set, { ...target(studio), watermark: watermark() }); studio.executeCommandSync(commands.remove, target(studio))
  assert.equal(events.length, 2); assert.equal(events[0].scope, 'workbook'); assert.equal(events[0].unitId, studio.activeWorkbookId)
  assert.equal(events[0].watermark.config.text.content, 'Author'); assert.equal(events[1].watermark, null); assert.equal(cells.length, 0)
})

test('each worksheet must permit watermark view/edit, including worksheets that are not active', () => {
  const model = sample(), other = model.sheets[1]
  other.worksheetProtection = { id: 'locked', unitType: 'worksheet', ownerUserId: 'owner', allowedUserIds: [], permissionId: 'locked', editState: 'onlyMe', viewState: 'othersCanView' }
  const studio = open(model), before = JSON.stringify(studio.getWorkbookModel(studio.activeWorkbookId))
  assert.throws(() => studio.executeCommandSync(commands.set, { ...target(studio), watermark: watermark() }), /权限|保护/)
  assert.equal(JSON.stringify(studio.getWorkbookModel(studio.activeWorkbookId)), before); assert.equal(history(studio), 0)
})

test('stale revision/history/user and a mismatched editor host cannot commit author changes', () => {
  const studio = open()
  for (const fields of [{ expectedRevision: studio.getWorkbookRevision(studio.activeWorkbookId) + 1 }, { expectedHistoryGeneration: 999 },
    { expectedUserId: 'other' }, { host: { unitId: studio.activeWorkbookId, sheetId: 'other' } }]) {
    assert.throws(() => studio.executeCommandSync(commands.set, { ...target(studio), watermark: watermark(), ...fields }))
  }
  assert.equal(history(studio), 0); assert.equal(studio.getWorkbookModel(studio.activeWorkbookId).watermark, undefined)
})

test('BeforeCommand parameter mutation cannot replace a reviewed author watermark', () => {
  const studio = open(), params = { ...target(studio), watermark: watermark() }
  studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === commands.set) params.watermark.config.text.content = 'Injected' })
  assert.throws(() => studio.executeCommandSync(commands.set, params), /参数|改变|更改/)
  assert.equal(studio.getWorkbookModel(studio.activeWorkbookId).watermark, undefined); assert.equal(history(studio), 0)
})

test('opening an author editor is a view operation and owner replacement is not undone by an old dispose', () => {
  const studio = open(), calls = [], first = editors.bindSheetWatermarkEditor(studio, studio.activeWorkbookId, () => { calls.push('old'); return true }),
    second = editors.bindSheetWatermarkEditor(studio, studio.activeWorkbookId, () => { calls.push('new'); return true })
  first.dispose(); assert.equal(studio.executeCommandSync(commands.open, target(studio)), true)
  assert.deepEqual(calls, ['new']); assert.equal(history(studio), 0)
  second.dispose(); assert.equal(studio.executeCommandSync(commands.open, target(studio)), false)
})

test('a standalone confirmation publishes one detached author and restores focus after the modal closes', async () => {
  const state = host(), before = applyExcelWorkbookView(createBlankWorkbook(), state.view.value).sheets
  await state.ui.run(commands.open); await state.ui.confirm(watermark())
  assert.equal(state.view.value.watermark.config.text.content, 'Author'); assert.equal(state.calls.changed.length, 1)
  assert.deepEqual(copy(applyExcelWorkbookView(createBlankWorkbook(), state.view.value).sheets.map(sheet => sheet.cells)), copy(before.map(sheet => sheet.cells)))
  assert.equal(state.ui.request.value, null); state.ui.afterClose(); await nextTick(); assert.equal(state.calls.focused, 1)
})

test('a no-change standalone confirmation closes and restores focus without emitting history', async () => {
  const state = host(undefined, sample(true))
  await state.ui.run(commands.open); await state.ui.confirm(watermark()); state.ui.afterClose(); await nextTick()
  assert.equal(state.calls.applied, 0); assert.equal(state.calls.changed.length, 0); assert.equal(state.calls.focused, 1)
})

test('standalone deletion passes an explicit null so a receiving adapter cannot resurrect previous author content', async () => {
  const model = sample(true), state = host(undefined, model)
  await state.ui.run(commands.remove)
  assert.equal(state.view.value.watermark, null); assert.equal(applyExcelWorkbookView(model, state.view.value).watermark, undefined)
  assert.equal(state.calls.changed.length, 1)
})

test('cancel discards draft state and returning from another user or activation cannot steal focus', async () => {
  const state = host(); await state.ui.run(commands.open); state.ui.request.value.watermark = watermark('Unpublished')
  state.user.value = 'other'; assert.equal(state.ui.request.value, null); state.ui.afterClose(); await nextTick()
  assert.equal(state.calls.focused, 0); assert.equal(state.view.value.watermark, null); assert.equal(state.calls.changed.length, 0)
})

test('finishing an active input session can reject opening without overwriting the original draft', async () => {
  const state = host(); state.editable.value = false; await state.ui.run(commands.open)
  assert.equal(state.ui.request.value, null); state.editable.value = true; await state.ui.run(commands.open)
  const request = state.ui.request.value; await state.ui.run(commands.open); assert.equal(state.ui.request.value, request)
})

test('a replaced source view with the same IDs refuses a delayed standalone confirmation', async () => {
  const state = host(); await state.ui.run(commands.open); state.view.value = copy(state.view.value)
  await state.ui.confirm(watermark()); assert.match(state.ui.error.value, /宿主|改变/)
  assert.equal(state.calls.applied, 0); assert.equal(state.calls.changed.length, 0); assert.equal(state.view.value.watermark, null)
})

test('in-place observer edits during standalone publication are not sent back through the parent callback', async () => {
  const state = host()
  state.context.applyView = value => { state.view.value = value; state.calls.applied++; state.view.value.sheets[0].cells.B2 = { value: 'Observer' } }
  await state.ui.run(commands.open); await state.ui.confirm(watermark())
  assert.equal(state.calls.applied, 1); assert.equal(state.calls.changed.length, 0); assert.equal(state.view.value.sheets[0].cells.B2.value, 'Observer')
})

test('a Studio observer that performs a newer edit prevents the old controller from publishing or restoring focus', async () => {
  const studio = open(), state = host(studio)
  studio.events.addEvent('SheetWatermarkChanged', event => {
    if (event.scope === 'workbook' && event.watermark?.config.text.content === 'Author') {
      studio.executeCommandSync(commands.set, { ...target(studio), watermark: watermark('Newer') })
    }
  })
  await state.ui.run(commands.open); await state.ui.confirm(watermark()); state.ui.afterClose(); await nextTick()
  assert.equal(studio.getWorkbookModel(studio.activeWorkbookId).watermark.config.text.content, 'Newer')
  assert.equal(state.calls.applied, 0); assert.equal(state.calls.changed.length, 0); assert.equal(state.calls.focused, 0)
})

test('normal author confirmation through a bound Studio host uses exactly one content transaction', async () => {
  const studio = open(), state = host(studio), before = JSON.stringify(studio.getWorkbookModel(studio.activeWorkbookId).sheets)
  await state.ui.run(commands.open); await state.ui.confirm(watermark())
  assert.equal(history(studio), 1); assert.equal(state.calls.changed.length, 1); assert.equal(state.calls.changed[0].current(), true)
  assert.equal(JSON.stringify(studio.getWorkbookModel(studio.activeWorkbookId).sheets), before)
  state.ui.afterClose(); await nextTick(); assert.equal(state.calls.focused, 1)
})
