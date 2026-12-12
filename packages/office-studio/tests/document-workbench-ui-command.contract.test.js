// Deferred Docs view-operation contracts; run in the final unified validation phase.
import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { DOCUMENT_WORKBENCH_UI_COMMANDS as UI, getActiveDocumentListSelection, clearDocumentWorkbenchUiEditors } from '../src/api/document-workbench-ui-commands.ts'
import { DOCUMENT_REVIEW_PANEL_ACTIONS, documentReviewActionRequiresWrite } from '../src/api/document-revision-commands.ts'
import { bindWorkbookCommandGuard } from '../src/api/workbook-command-guards.ts'

const synchronous = [UI.outline, UI.focus, UI.fontAssets, UI.paragraphSettings, UI.sectionSettings, UI.pageSettings, UI.legacyPageSettings, UI.mailMerge, UI.review]
function fixture(options = {}) {
  const model = createBlankDocument(); model.id = 'docs-view-contract'
  model.blocks = [{ ...createParagraph('View operation source'), id: 'view-paragraph' }]
  if (options.rules) model.permissionRules = options.rules
  const studio = new OfficeStudio({ document: model,
    ...(options.bindIdentity ? { bindServerIdentityOnFirstLogin: true } : { currentUserId: 'member' }) })
  onTestFinished(() => studio.dispose())
  studio.activateDocument(model.id)
  const office = FOffice.newAPI(studio), document = office.getActiveDocument()
  const select = (offset = 0) => document.setInputSelection({ anchor: { blockId: 'view-paragraph', offset }, focus: { blockId: 'view-paragraph', offset } })
  select()
  return { studio, office, document, select, current: () => studio.getDocumentModel(document.id),
    history: () => studio.editor.history.units[document.id].undo.length,
    invoke: (id, params = {}) => document.executeWorkbenchUiCommand(id, params),
    invokeAsync: (id = UI.fullscreen, params = {}) => document.executeWorkbenchUiCommandAsync(id, params) }
}
function owner(state, fullscreen) {
  const requests = [], editor = { execute(request) { request.assertCurrent(); requests.push(request); return true },
    fullscreen: fullscreen ?? (async request => { request.assertCurrent(); requests.push(request); return true }) }
  const handle = state.document.bindWorkbenchUiEditor(editor)
  onTestFinished(() => handle.dispose())
  return { requests, editor, handle }
}

test('implicit view commands publish the current document target, reach its owner and preserve content/history', async () => {
  const state = fixture(), bound = owner(state), before = cloneModel(state.current()), events = []
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
    if (Object.values(UI).includes(event.id)) events.push({ id: event.id, unitId: event.unitId, kind: event.kind })
  })
  onTestFinished(() => listener.dispose())
  for (const id of synchronous) assert.equal(state.studio.executeCommandSync(id), true)
  assert.equal(await state.studio.executeCommand(UI.fullscreen), true)
  assert.deepEqual(events, [...synchronous, UI.fullscreen].map(id => ({ id, unitId: state.document.id, kind: 'document' })))
  assert.deepEqual(bound.requests.map(request => request.commandId), [...synchronous, UI.fullscreen])
  assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

test('Facade fixes the document ID and forwards an explicit view state and guarded input versions', () => {
  const state = fixture(), bound = owner(state), input = state.document.getInputState()
  assert.equal(state.invoke(UI.focus, { unitId: 'another-unit', value: false, expectedRevision: state.document.getModelRevision(),
    expectedHistoryGeneration: state.document.getHistoryGeneration(), inputGeneration: input.generation, expectedUserId: 'member' }), true)
  assert.equal(bound.requests[0].unitId, state.document.id); assert.equal(bound.requests[0].value, false)
  assert.equal(bound.requests[0].inputSession.generation, input.generation); assert.equal(state.history(), 0)
})

test('all accepted review actions reach the same document owner without performing a second content transaction', () => {
  const state = fixture(), bound = owner(state), before = cloneModel(state.current())
  assert.equal(UI.review, 'doc.operation.open-review')
  for (const action of DOCUMENT_REVIEW_PANEL_ACTIONS) {
    assert.equal(state.invoke(UI.review, { action }), true)
    const request = bound.requests.at(-1)
    assert.equal(request.action, action); assert.equal(request.unitId, state.document.id); request.assertCurrent()
  }
  assert.equal(state.invoke(UI.review, { value: false }), true)
  assert.equal(bound.requests.at(-1).value, false)
  assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

test('review action validation rejects unknown actions, misplaced actions and ambiguous closing requests', () => {
  const state = fixture(), bound = owner(state)
  for (const action of [null, 1, {}, 'accept-everything', '']) assert.throws(() => state.invoke(UI.review, { action }))
  for (const id of synchronous.filter(id => id !== UI.review)) assert.throws(() => state.invoke(id, { action: 'open' }))
  assert.throws(() => state.invoke(UI.review, { value: false, action: 'accept' }))
  assert.equal(bound.requests.length, 0); assert.equal(state.history(), 0)
})

test('readonly review actions preserve reading, navigation and previews while refusing write actions', () => {
  const state = fixture({ rules: [{ id: 'review-readonly', scope: 'document', action: 'edit', effect: 'deny', userIds: ['member'] }] }), bound = owner(state)
  for (const action of DOCUMENT_REVIEW_PANEL_ACTIONS) {
    if (documentReviewActionRequiresWrite(action)) assert.throws(() => state.invoke(UI.review, { action }))
    else {
      assert.equal(state.invoke(UI.review, { action }), true)
      assert.equal(bound.requests.at(-1).action, action)
    }
  }
  assert.equal(state.invoke(UI.review, { value: false }), true); assert.equal(state.history(), 0)
})

for (const change of ['action', 'accessor', 'guard', 'selection', 'history', 'owner', 'reopen']) {
  test(`a deferred review action keeps its original ${change} guard after the synchronous operation returns`, () => {
    const state = fixture(), bound = owner(state), params = { action: 'next' }, before = cloneModel(state.current())
    let current = true, reads = 0
    const input = bindWorkbookCommandGuard(params, () => { if (!current) throw new Error('Review owner expired') })
    assert.equal(state.invoke(UI.review, input), true)
    const request = bound.requests.at(-1)
    if (change === 'action') params.action = 'accept'
    if (change === 'accessor') Object.defineProperty(params, 'action', { enumerable: true, get() { reads++; return 'accept' } })
    if (change === 'guard') current = false
    if (change === 'selection') state.select(1)
    if (change === 'history') state.studio.editor.history.clear(state.document.id)
    if (change === 'owner') state.document.bindWorkbenchUiEditor({ execute: () => true })
    if (change === 'reopen') { state.office.disposeUnit(state.document.id); state.office.createDocument(cloneModel(before)) }
    assert.throws(() => request.assertCurrent()); assert.equal(reads, 0); assert.equal(state.history(), 0)
  })
}

test('unmounted UI and inactive units are no-ops; fullscreen is explicitly asynchronous', async () => {
  const state = fixture(), before = cloneModel(state.current())
  for (const id of synchronous) assert.equal(state.invoke(id), false)
  assert.equal(await state.invokeAsync(), false)
  assert.throws(() => state.studio.executeCommandSync(UI.fullscreen), /异步/)
  assert.throws(() => state.invoke(UI.fullscreen), /异步/)
  const bound = owner(state)
  state.office.createDocument({ ...createBlankDocument(), id: 'view-other' })
  assert.equal(state.invoke(UI.focus), false); assert.equal(await state.invokeAsync(), false)
  assert.equal(bound.requests.length, 0); assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

test('invalid parameters and accessors are refused before any owner callback or accessor read', () => {
  const state = fixture(), bound = owner(state)
  for (const input of [null, [], 'open', { value: 'false' }, { expectedRevision: -1 }, { inputGeneration: 0.5 },
    { expectedUserId: '' }, { unknown: true }, { value: Number.NaN }]) assert.throws(() => state.invoke(UI.focus, input))
  let reads = 0
  const input = {}
  Object.defineProperty(input, 'value', { enumerable: true, get() { reads++; return true } })
  assert.throws(() => state.invoke(UI.focus, input))
  assert.equal(reads, 0); assert.equal(bound.requests.length, 0); assert.equal(state.history(), 0)
})

for (const id of synchronous) test(`canceling or locking ${id} preserves the workbench and content`, () => {
  const state = fixture(), bound = owner(state), before = cloneModel(state.current())
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === id) event.cancel = true })
  onTestFinished(() => listener.dispose())
  assert.equal(state.invoke(id), false); listener.dispose()
  const lock = state.studio.acquireCommandLock([id], { id: 'view-lock', message: 'View locked' }, { unitId: state.document.id })
  onTestFinished(() => lock.dispose())
  assert.throws(() => state.invoke(id))
  assert.equal(bound.requests.length, 0); assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

test('canceling or locking fullscreen never starts the browser owner', async () => {
  const state = fixture(), bound = owner(state)
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === UI.fullscreen) event.cancel = true })
  onTestFinished(() => listener.dispose())
  assert.equal(await state.invokeAsync(), false); listener.dispose()
  const lock = state.studio.acquireCommandLock([UI.fullscreen], { id: 'fullscreen-lock', message: 'Fullscreen locked' }, { unitId: state.document.id })
  onTestFinished(() => lock.dispose())
  await assert.rejects(state.invokeAsync())
  assert.equal(bound.requests.length, 0); assert.equal(state.history(), 0)
})

for (const change of ['selection', 'parameters', 'accessor', 'owner', 'history', 'reopen', 'unit', 'model']) {
  test(`a BeforeCommandExecute ${change} change cannot redirect an accepted view request`, () => {
    const state = fixture(), bound = owner(state), before = cloneModel(state.current()); let reads = 0
    const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id !== UI.focus) return
      if (change === 'selection') state.select(2)
      if (change === 'parameters') event.params.value = false
      if (change === 'accessor') Object.defineProperty(event.params, 'value', { enumerable: true, get() { reads++; return false } })
      if (change === 'owner') state.document.bindWorkbenchUiEditor({ execute() { throw new Error('The replacement owner must not run') } })
      if (change === 'history') state.studio.editor.history.clear(state.document.id)
      if (change === 'reopen') { state.office.disposeUnit(state.document.id); state.office.createDocument(cloneModel(before)) }
      if (change === 'unit') state.office.createDocument({ ...createBlankDocument(), id: 'view-observer-unit' })
      if (change === 'model') state.document.appendParagraph('Observer content')
    })
    onTestFinished(() => listener.dispose())
    assert.throws(() => state.invoke(UI.focus, { value: true }))
    assert.equal(reads, 0); assert.equal(bound.requests.length, 0)
    if (change !== 'model') assert.equal(state.history(), 0)
  })
}

test('verified identity changes invalidate the original view owner before it opens', () => {
  const state = fixture({ bindIdentity: true }), bound = owner(state), userId = state.studio.currentUserId
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === UI.focus) state.studio.bindAuthenticatedServerIdentity('verified-member')
  })
  onTestFinished(() => listener.dispose())
  assert.throws(() => state.invoke(UI.focus, { expectedUserId: userId }))
  assert.equal(bound.requests.length, 0); assert.equal(state.history(), 0)
})

test('readonly content allows view operations and refuses font-resource editing', async () => {
  const state = fixture({ rules: [{ id: 'readonly', scope: 'document', action: 'edit', effect: 'deny', userIds: ['member'] }] }), bound = owner(state)
  assert.equal(state.invoke(UI.outline), true); assert.equal(state.invoke(UI.focus), true); assert.equal(await state.invokeAsync(), true)
  assert.throws(() => state.invoke(UI.fontAssets))
  assert.throws(() => state.invoke(UI.mailMerge))
  assert.equal(state.invoke(UI.mailMerge, { value: false }), true)
  assert.equal(bound.requests.length, 4); assert.equal(state.history(), 0)
})

test('a revoked service read grant prevents UI exposure despite unchanged local permissions', () => {
  const state = fixture(), bound = owner(state), guard = state.studio.registerContentReadGuard(state.document.id, () => { throw new Error('Service read revoked') })
  onTestFinished(() => guard.dispose())
  assert.throws(() => state.invoke(UI.focus), /Service read revoked/)
  assert.equal(bound.requests.length, 0); assert.equal(state.history(), 0)
})

test('late fullscreen completion cannot publish success after switching documents or replacing its owner', async () => {
for (const change of ['selection', 'owner', 'unit', 'reopen', 'facade']) {
    const state = fixture(), before = cloneModel(state.current())
    let resolve, started
    const running = new Promise(done => { started = done })
    owner(state, request => { request.assertCurrent(); started(); return new Promise(done => { resolve = done }) })
    const pending = state.invokeAsync()
    await running
    if (change === 'selection') state.select(3)
    if (change === 'owner') state.document.bindWorkbenchUiEditor({ execute: () => true, fullscreen: () => true })
    if (change === 'unit') state.office.createDocument({ ...createBlankDocument(), id: 'view-delayed-unit' })
    if (change === 'reopen') { state.office.disposeUnit(state.document.id); state.office.createDocument(cloneModel(before)) }
    if (change === 'facade') state.document.dispose()
    resolve(true)
    await assert.rejects(pending)
    assert.equal(state.history(), 0)
  }
})

for (const asynchronous of [false, true]) for (const change of ['value', 'accessor', 'guard']) {
  test(`${asynchronous ? 'async fullscreen' : 'sync view'} retains the original Facade ${change} guard`, async () => {
    const state = fixture(), bound = owner(state), params = asynchronous ? {} : { value: true }, before = cloneModel(state.current())
    let reads = 0, current = true
    const guarded = bindWorkbookCommandGuard(params, () => { if (!current) throw new Error('Original view guard expired') })
    const id = asynchronous ? UI.fullscreen : UI.focus
    const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id !== id) return
      if (change === 'value') params.value = false
      else if (change === 'accessor') Object.defineProperty(params, 'value', { enumerable: true, get() { reads++; return false } })
      else current = false
    })
    onTestFinished(() => listener.dispose())
    if (asynchronous) await assert.rejects(async () => state.invokeAsync(id, guarded))
    else assert.throws(() => state.invoke(id, guarded))
    assert.equal(reads, 0); assert.equal(bound.requests.length, 0); assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
  })
}

test('disposing the workbench Facade releases its view owner without releasing the live document', async () => {
  const state = fixture(), bound = owner(state), before = cloneModel(state.current())
  assert.equal(state.invoke(UI.focus), true)
  const request = bound.requests[0]
  state.document.dispose(); assert.throws(() => request.assertCurrent())
  assert.throws(() => state.document.bindWorkbenchUiEditor(bound.editor)); assert.throws(() => state.invoke(UI.focus))
  assert.equal(state.studio.executeCommandSync(UI.focus), false); assert.equal(await state.studio.executeCommand(UI.fullscreen), false)
  const replacement = state.office.getDocument(state.document.id), handle = replacement.bindWorkbenchUiEditor(bound.editor)
  onTestFinished(() => handle.dispose())
  assert.equal(replacement.executeWorkbenchUiCommand(UI.focus), true)
  assert.deepEqual(state.studio.getDocumentModel(state.document.id), before); assert.equal(state.history(), 0)
})

test('disposing an older workbench Facade preserves a newer binding with the same callbacks', async () => {
  const state = fixture(), bound = owner(state), replacement = state.office.getDocument(state.document.id), latest = replacement.bindWorkbenchUiEditor(bound.editor)
  onTestFinished(() => latest.dispose())
  state.document.dispose()
  assert.equal(replacement.executeWorkbenchUiCommand(UI.focus), true)
  assert.equal(await replacement.executeWorkbenchUiCommandAsync(UI.fullscreen), true); assert.equal(bound.requests.length, 2)
  latest.dispose(); assert.equal(replacement.executeWorkbenchUiCommand(UI.focus), false); assert.equal(state.history(), 0)
})

test('disposing a previous registration cannot release a newer binding with the same callbacks', () => {
  const state = fixture(), bound = owner(state), replacement = state.document.bindWorkbenchUiEditor(bound.editor)
  onTestFinished(() => replacement.dispose())
  bound.handle.dispose()
  assert.equal(state.invoke(UI.focus), true); assert.equal(bound.requests.length, 1)
  const request = bound.requests[0]
  clearDocumentWorkbenchUiEditors(state.studio, state.document.id)
  assert.throws(() => request.assertCurrent()); assert.equal(state.invoke(UI.focus), false); assert.equal(state.history(), 0)
})

test('class owners retain their receiver and original callbacks throughout their registration', () => {
  const state = fixture()
  class Editor {
    calls = 0
    execute(request) { request.assertCurrent(); this.calls++; return true }
  }
  const editor = new Editor(), handle = state.document.bindWorkbenchUiEditor(editor)
  onTestFinished(() => handle.dispose())
  editor.execute = () => { throw new Error('A later property replacement must not change the bound callback') }
  assert.equal(state.invoke(UI.outline), true); assert.equal(editor.calls, 1); assert.equal(state.history(), 0)
})

test('a command lock acquired while fullscreen is pending prevents publication of success', async () => {
  const state = fixture()
  let resolve, started
  const running = new Promise(done => { started = done })
  owner(state, () => { started(); return new Promise(done => { resolve = done }) })
  const pending = state.invokeAsync()
  await running
  const lock = state.studio.acquireCommandLock([UI.fullscreen], { id: 'pending-fullscreen-lock', message: 'Fullscreen locked' }, { unitId: state.document.id })
  onTestFinished(() => lock.dispose())
  resolve(true)
  assert.equal(await pending, false); assert.equal(state.history(), 0)
})

for (const id of [UI.pageSettings, UI.legacyPageSettings]) test(`${id} also respects the other page-setting alias lock`, () => {
  const state = fixture(), bound = owner(state), alias = id === UI.pageSettings ? UI.legacyPageSettings : UI.pageSettings
  const lock = state.studio.acquireCommandLock([alias], { id: 'page-ui-alias-lock', message: 'Page settings locked' }, { unitId: state.document.id })
  onTestFinished(() => lock.dispose())
  assert.equal(state.invoke(id), false); assert.equal(bound.requests.length, 0); assert.equal(state.history(), 0)
})


test('list select uses the document editor owner, validates modes and isolates published copies', () => {
  const state = fixture(), requests = []
  const snapshot = { unitId: state.document.id, markerBlockId: 'view-paragraph', mode: 'level', activeIndex: 0,
    ranges: [{ anchor: { blockId: 'view-paragraph', offset: 0 }, focus: { blockId: 'view-paragraph', offset: 4 } }] }
  const handle = state.document.bindWorkbenchUiEditor({ getListSelection: () => snapshot,
    execute(request) { request.assertCurrent(); requests.push(request); return true } })
  assert.equal(state.invoke(UI.selectList, { markerBlockId: snapshot.markerBlockId }), true)
  assert.equal(requests[0].mode, 'item')
  assert.equal(state.invoke(UI.selectList, { markerBlockId: snapshot.markerBlockId, mode: 'level' }), true)
  assert.equal(requests[1].mode, 'level')
  assert.equal(state.document.selectList({ markerBlockId: snapshot.markerBlockId, mode: 'level' }), true)
  assert.equal(requests[2].markerBlockId, snapshot.markerBlockId)
  const copy = state.document.getListSelection()
  copy.ranges[0].anchor.offset = 1
  assert.equal(state.document.getListSelection().ranges[0].anchor.offset, 0)
  assert.throws(() => state.invoke(UI.selectList, { markerBlockId: 'x', mode: 'all' }))
  assert.throws(() => state.invoke(UI.selectList, { markerBlockId: 'x', value: true }))
  assert.throws(() => state.invoke(UI.focus, { markerBlockId: 'x' }))
  getActiveDocumentListSelection(state.studio).ranges[0].focus.offset = 9
  assert.equal(getActiveDocumentListSelection(state.studio).ranges[0].focus.offset, 4)
  assert.equal(state.history(), 0)
  handle.dispose()
  assert.equal(getActiveDocumentListSelection(state.studio), undefined)
})

test('header and footer field facade preserves the exact segment and refuses invalid fields before delivery', async () => {
  const state = fixture(), bound = owner(state)
  const input = { fieldType: 'NUMPAGES', segmentId: 'header', segmentPage: 2,
    selection: { startOffset: 1, endOffset: 3 }, expectedDataStream: 'abc\r\n' }
  assert.equal(state.document.insertHeaderFooterField(input), true)
  assert.equal(await state.invokeAsync(UI.insertHeaderFooterField, input), true)
  input.selection.endOffset = 4
  assert.deepEqual(bound.requests.map(item => item.headerFooterField.selection.endOffset), [3, 3])
  assert.throws(() => state.document.insertHeaderFooterField({ fieldType: 'UNKNOWN' }))
  assert.throws(() => state.invoke(UI.outline, input))
  assert.equal(bound.requests.length, 2)
  bound.handle.dispose()
  assert.equal(state.document.insertHeaderFooterField(input), false)
})
