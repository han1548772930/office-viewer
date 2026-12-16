// Deferred 1.6.3 table UI drafts; execution belongs to the final unified queue.
import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createTable, tableForBlock } from '../src/features/document/model/document-model.ts'
import { DOCUMENT_TABLE_UI_COMMANDS as UI, DOCUMENT_TABLE_VIEWPORT_COMMANDS as VIEWPORT, clearDocumentTableEditors,
  bindDocumentTableViewport, getDocumentTableHorizontalViewport,
  resolveDocumentTableUiProperties } from '../src/api/document-table-ui-commands.ts'
import { createDocumentTableRibbon, documentTableExtraContextItems } from '../src/components/document/document-table-ribbon.ts'
import { bindWorkbookCommandGuard } from '../src/api/workbook-command-guards.ts'

const range = (startRow = 0, startColumn = 0, endRow = startRow, endColumn = startColumn) => ({ startRow, endRow, startColumn, endColumn })
function fixture(options = {}) {
  const model = createBlankDocument(); model.id = 'table-ui-contract'
  const table = createTable(3, 3)
  table.rows.forEach((row, r) => row.cells.forEach((cell, c) => {
    cell.blocks = [{ ...createParagraph(`R${r}C${c}`), id: `cell-${r}-${c}` }]
  }))
  model.blocks = [{ ...createParagraph(), id: 'table', type: 'table', runs: [], metadata: { table } },
    { ...createParagraph('Outside'), id: 'outside' }]
  if (options.rules) model.permissionRules = options.rules
  const studio = new OfficeStudio({ document: model,
    ...(options.bindIdentity ? { bindServerIdentityOnFirstLogin: true } : { currentUserId: 'member' }) })
  onTestFinished(() => studio.dispose())
  studio.activateDocument(model.id)
  const office = FOffice.newAPI(studio), document = office.getActiveDocument()
  const select = (r = 0, c = 0) => document.setInputSelection({
    anchor: { blockId: 'table', row: r, col: c, cellBlockId: `cell-${r}-${c}`, offset: 0 },
    focus: { blockId: 'table', row: r, col: c, cellBlockId: `cell-${r}-${c}`, offset: 0 },
  })
  if (!options.skipSelection) select()
  return { studio, office, document, select, current: () => document.getModel(),
    history: () => studio.editor.history.units[document.id].undo.length,
    invoke: (id, params = {}) => document.executeTableUiCommand(id, params) }
}
function owner(state) {
  const requests = [], handle = state.document.bindTableEditor(request => { request.assertCurrent(); requests.push(request); return true })
  onTestFinished(() => handle.dispose())
  return { requests, handle }
}

test('implicit table UI commands publish a document target and reach the bound owner without history', () => {
  const state = fixture(), bound = owner(state), events = [], before = cloneModel(state.current()), history = state.history()
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
    if (Object.values(UI).includes(event.id)) events.push({ id: event.id, unitId: event.unitId, kind: event.kind })
  })
  onTestFinished(() => listener.dispose())
  for (const id of Object.values(UI)) assert.equal(state.studio.executeCommandSync(id), true)
  assert.deepEqual(events, Object.values(UI).map(id => ({ id, unitId: state.document.id, kind: 'document' })))
  assert.deepEqual(bound.requests.map(request => request.kind), ['properties', 'toggle-toolbar', 'toggle-toolbar'])
  assert.equal(bound.requests[0].tableId, 'table'); assert.deepEqual(bound.requests[0].range, range())
  assert.deepEqual(state.current(), before); assert.equal(state.history(), history)
})

test('Facade table UI parameters cannot redirect its unit and preserve an explicit table range', () => {
  const state = fixture(), bound = owner(state), input = state.document.getInputState(), before = cloneModel(state.current())
  assert.equal(state.invoke(UI.properties, { unitId: 'other-document', tableId: 'table', range: range(1, 1, 2, 2), kind: 'column',
    expectedRevision: state.document.getModelRevision(), expectedHistoryGeneration: state.document.getHistoryGeneration(),
    inputGeneration: input.generation, expectedUserId: 'member' }), true)
  assert.equal(bound.requests[0].unitId, state.document.id)
  assert.equal(bound.requests[0].propertiesKind, 'column'); assert.deepEqual(bound.requests[0].range, range(1, 1, 2, 2))
  assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

test('properties resolve the whole explicit table when there is no table caret and expand merged owners', () => {
  const state = fixture(), model = state.current()
  const outside = { anchor: { blockId: 'outside', offset: 0 }, focus: { blockId: 'outside', offset: 0 } }
  assert.deepEqual(resolveDocumentTableUiProperties(model, outside, { tableId: 'table' }).range, range(0, 0, 2, 2))
  assert.equal(resolveDocumentTableUiProperties(model, outside, {}), undefined)
  state.document.executeCommand({ id: 'doc.command.table-merge-cells', tableId: 'table', range: range(0, 0, 0, 1) },
    state.document.getInputState().location.selection)
  assert.deepEqual(resolveDocumentTableUiProperties(state.current(), undefined, { tableId: 'table', range: range() }).range, range(0, 0, 0, 1))
})

test('missing UI owners, missing tables and inactive document owners are real no-ops', () => {
  const state = fixture(), before = cloneModel(state.current())
  assert.equal(state.invoke(UI.properties), false); assert.equal(state.invoke(UI.floatingToolbar), false)
  const bound = owner(state)
  assert.equal(state.invoke(UI.properties, { tableId: 'missing-table' }), false)
  const other = state.office.createDocument({ ...createBlankDocument(), id: 'table-ui-other' })
  assert.equal(other.id, 'table-ui-other'); assert.equal(state.invoke(UI.floatingToolbar), false)
  assert.equal(bound.requests.length, 0); assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

test('invalid range objects and address data are refused before the UI owner is invoked', () => {
  const state = fixture(), bound = owner(state), before = cloneModel(state.current())
  for (const params of [{ range: null }, { range: [] }, { range: '0,0' }, { range: {} }, { range: range(-1) },
    { range: range(1, 0, 0) }, { range: range(0, 1.5) }, { range: range(0, 0, 3) }, { kind: 'unknown' }, { type: 'unknown' },
    { host: null }, { host: { kind: 'unknown' } }, { expectedRevision: -1 }, { expectedUserId: ' ' }]) {
    assert.throws(() => state.invoke(UI.properties, params))
  }
  let reads = 0
  const accessor = { tableId: 'table' }
  Object.defineProperty(accessor, 'range', { enumerable: true, get() { reads++; return range() } })
  assert.throws(() => state.invoke(UI.properties, accessor))
  assert.equal(reads, 0); assert.equal(bound.requests.length, 0); assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

for (const id of Object.values(UI)) test(`canceling or locking ${id} does not open the table UI`, () => {
  const state = fixture(), bound = owner(state), before = cloneModel(state.current())
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === id) event.cancel = true })
  onTestFinished(() => listener.dispose())
  assert.equal(state.invoke(id), false); listener.dispose()
  const lock = state.studio.acquireCommandLock([id], { id: 'table-ui-lock', message: 'Table UI locked' }, { unitId: state.document.id })
  onTestFinished(() => lock.dispose())
  assert.throws(() => state.invoke(id))
  assert.equal(bound.requests.length, 0); assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

for (const id of [UI.floatingToolbar, UI.legacyFloatingToolbar]) test(`the ${id} preference checks the other registered alias lock`, () => {
  const state = fixture(), bound = owner(state), other = id === UI.floatingToolbar ? UI.legacyFloatingToolbar : UI.floatingToolbar
  const lock = state.studio.acquireCommandLock([other], { id: 'table-ui-alias-lock', message: 'Preference locked' }, { unitId: state.document.id })
  onTestFinished(() => lock.dispose())
  assert.equal(state.invoke(id), false); assert.equal(bound.requests.length, 0); assert.equal(state.history(), 0)
})

for (const change of ['selection', 'parameters', 'accessor', 'owner', 'history', 'reopen', 'unit', 'model']) {
  test(`a before-command ${change} change invalidates the original table UI target`, () => {
    const state = fixture(), bound = owner(state), before = cloneModel(state.current()); let reads = 0
    const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id !== UI.properties) return
      if (change === 'selection') state.select(2, 2)
      if (change === 'parameters') event.params.range = range(1, 1)
      if (change === 'accessor') Object.defineProperty(event.params, 'range', { enumerable: true, get() { reads++; return range(1, 1) } })
      if (change === 'owner') state.document.bindTableEditor(() => { throw new Error('The replacement UI must not be called') })
      if (change === 'history') state.studio.editor.history.clear(state.document.id)
      if (change === 'reopen') { state.office.disposeUnit(state.document.id); state.office.createDocument(cloneModel(before)) }
      if (change === 'unit') state.office.createDocument({ ...createBlankDocument(), id: 'table-ui-observer-unit' })
      if (change === 'model') state.document.appendParagraph('Observer content')
    })
    onTestFinished(() => listener.dispose())
    assert.throws(() => state.invoke(UI.properties, { tableId: 'table', range: range() }))
    assert.equal(reads, 0); assert.equal(bound.requests.length, 0)
    assert.equal(state.history(), change === 'model' ? 1 : 0)
    if (change === 'history' || change === 'reopen') {
      assert.equal(state.document.isDisposed, true)
      assert.deepEqual(state.office.getActiveDocument().getModel(), before)
    } else if (change !== 'model') assert.deepEqual(state.current(), before)
    if (change === 'selection') assert.equal(state.document.getInputState().location.selection.focus.row, 2)
    if (change === 'model') assert.equal(state.document.getText().includes('Observer content'), true)
  })
}

test('verified server identity changes invalidate a pending UI request without opening it', () => {
  const state = fixture({ bindIdentity: true }), bound = owner(state), userId = state.studio.currentUserId
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === UI.properties) assert.equal(state.studio.bindAuthenticatedServerIdentity('verified-member'), true)
  })
  onTestFinished(() => listener.dispose())
  assert.throws(() => state.invoke(UI.properties, { expectedUserId: userId }))
  assert.equal(state.studio.currentUserId, 'verified-member'); assert.equal(bound.requests.length, 0); assert.equal(state.history(), 0)
})

test('readonly documents can inspect and toggle the view preference while hidden table content cannot open properties', () => {
  const readonly = fixture({ rules: [{ id: 'readonly', scope: 'document', action: 'edit', effect: 'deny', userIds: ['member'] }] }), visible = owner(readonly)
  assert.equal(readonly.invoke(UI.properties), true); assert.equal(readonly.invoke(UI.floatingToolbar), true)
  assert.equal(visible.requests.length, 2); assert.equal(readonly.history(), 0)
  const hidden = fixture({ skipSelection: true, rules: [{ id: 'hidden', scope: 'paragraph', targetId: 'cell-0-0', action: 'view', effect: 'deny', userIds: ['member'] }] }), refused = owner(hidden)
  assert.throws(() => hidden.invoke(UI.properties, { tableId: 'table' }))
  assert.equal(refused.requests.length, 0); assert.equal(hidden.history(), 0)
  assert.equal(hidden.invoke(UI.properties, { tableId: 'table', range: range(1, 1) }), true)
  assert.deepEqual(refused.requests[0].range, range(1, 1))
})

test('captured requests expire after owner disposal, selection replacement and same-ID reopening', () => {
  for (const change of ['owner', 'selection', 'reopen']) {
    const state = fixture(), bound = owner(state)
    assert.equal(state.invoke(UI.properties), true)
    const request = bound.requests[0]; request.assertCurrent()
    if (change === 'owner') bound.handle.dispose()
    if (change === 'selection') state.select(1, 1)
    if (change === 'reopen') { const saved = cloneModel(state.current()); state.office.disposeUnit(state.document.id); state.office.createDocument(saved) }
    assert.throws(() => request.assertCurrent())
    assert.equal(state.history(), 0)
  }
})

test('disposing old bindings preserves their replacement and explicit cleanup releases the active owner', () => {
  const state = fixture(), older = owner(state), latest = owner(state)
  older.handle.dispose()
  assert.equal(state.invoke(UI.floatingToolbar), true)
  assert.equal(older.requests.length, 0); assert.equal(latest.requests.length, 1)
  clearDocumentTableEditors(state.studio, state.document.id)
  assert.equal(state.invoke(UI.floatingToolbar), false); assert.equal(state.history(), 0)
})

for (const change of ['value', 'accessor', 'guard']) test(`the table Facade preserves the original ${change} guard across Before callbacks`, () => {
  const state = fixture(), bound = owner(state), before = cloneModel(state.current()), params = { tableId: 'table', range: range() }
  let reads = 0, current = true
  const guarded = bindWorkbookCommandGuard(params, () => { if (!current) throw new Error('Original table guard expired') })
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id !== UI.properties) return
    if (change === 'value') params.range.endRow = 1
    else if (change === 'accessor') Object.defineProperty(params, 'range', { enumerable: true, get() { reads++; return range(1, 1) } })
    else current = false
  })
  onTestFinished(() => listener.dispose())
  assert.throws(() => state.invoke(UI.properties, guarded))
  assert.equal(reads, 0); assert.equal(bound.requests.length, 0); assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

test('disposing the table Facade releases its binding and permits a new Facade for the same live unit', () => {
  const state = fixture(), bound = owner(state), before = cloneModel(state.current())
  assert.equal(state.invoke(UI.properties), true)
  const request = bound.requests[0]
  state.document.dispose(); assert.throws(() => request.assertCurrent())
  assert.throws(() => state.document.bindTableEditor(() => true)); assert.throws(() => state.invoke(UI.properties))
  assert.equal(state.studio.executeCommandSync(UI.properties), false)
  const replacement = state.office.getDocument(state.document.id), handle = replacement.bindTableEditor(() => true)
  onTestFinished(() => handle.dispose())
  assert.equal(replacement.executeTableUiCommand(UI.properties), true)
  assert.deepEqual(state.studio.getDocumentModel(state.document.id), before); assert.equal(state.history(), 0)
})

test('disposing an older table Facade preserves a newer registration with the same callback', () => {
  const state = fixture(); let calls = 0
  const callback = request => { request.assertCurrent(); calls++; return true }
  const older = state.document.bindTableEditor(callback), replacement = state.office.getDocument(state.document.id), latest = replacement.bindTableEditor(callback)
  onTestFinished(() => { older.dispose(); latest.dispose() })
  state.document.dispose()
  assert.equal(replacement.executeTableUiCommand(UI.properties), true); assert.equal(calls, 1)
  latest.dispose(); assert.equal(replacement.executeTableUiCommand(UI.properties), false); assert.equal(state.history(), 0)
})

test('the 17 table Ribbon roots use the upstream preference ID and reflect UI and content command locks', () => {
  const state = fixture(), model = state.current(), selection = state.document.getInputState().location.selection
  const context = { model, selection, permission: { documentId: state.document.id, userId: 'member' },
    mode: 'traditional', floatingToolbarOpen: false, disabledUiCommands: [UI.properties, UI.legacyFloatingToolbar],
    disabledCommands: ['doc.command.table-insert-row', 'doc.command.table-set-border-width'] }
  const tab = createDocumentTableRibbon(context), items = tab.groups.flatMap(group => group.items)
  assert.deepEqual(tab.groups.map(group => group.items.length), [5, 6, 2, 4])
  const floating = items.find(item => item.id === 'doc-table-floating-toolbar')
  assert.equal(floating.commandId, UI.floatingToolbar); assert.equal(floating.disabled, true)
  assert.equal(items.find(item => item.id === 'doc-table-border-width').disabled, true)
  const inserts = items.find(item => item.id === 'doc-table-insert').children
  assert.equal(inserts.filter(item => item.commandId === 'doc.command.table-insert-row').every(item => item.disabled), true)
  assert.equal(inserts.filter(item => item.commandId === 'doc.command.table-insert-column').every(item => !item.disabled), true)
  assert.equal(documentTableExtraContextItems(context).every(item => item.disabled), true)
  assert.equal(tableForBlock(model.blocks[0]).rows.length, 3)
})

function viewportOwner(state) {
  const calls = [], viewport = { tableId: 'table', page: 1, viewportLeft: 60, viewportWidth: 260,
    leadingInsetLeft: 0, contentWidth: 500, maxScrollLeft: 240, scrollLeft: 0, isDraggingScrollbar: false }
  const handle = bindDocumentTableViewport(state.studio, state.current(), {
    read: id => id === 'table' ? viewport : null,
    apply(id, change) {
      calls.push({ id, change })
      if ('scrollLeft' in change) viewport.scrollLeft = change.scrollLeft
      return true
    },
  })
  onTestFinished(() => handle.dispose())
  return { calls, handle, read: () => getDocumentTableHorizontalViewport(state.studio, state.document.id, 'table') }
}

test('table viewport operations bind independently of dialogs and isolate same-ID documents', () => {
  const state = fixture(), other = fixture(), table = state.document.getTables()[0], input = cloneModel(state.document.getInputState())
  assert.equal(table.setScrollLeft(80), false)
  const old = viewportOwner(state), current = viewportOwner(state), second = viewportOwner(other)
  old.handle.dispose()
  assert.equal(table.setScrollLeft(80), true)
  assert.equal(table.ensureColumnRangeVisible(1, 2), true)
  assert.equal(table.getCell(0, 1).ensureColumnsVisible(), true)
  assert.deepEqual(current.calls, [{ id: 'table', change: { scrollLeft: 80 } },
    { id: 'table', change: { startColumn: 1, endColumn: 2 } }, { id: 'table', change: { startColumn: 1, endColumn: 1 } }])
  const detached = current.read(); detached.scrollLeft = 100
  assert.equal(current.read().scrollLeft, 80); assert.equal(second.read().scrollLeft, 0)
  assert.deepEqual(state.document.getInputState(), input); assert.equal(state.history(), 0)
  clearDocumentTableEditors(state.studio, state.document.id)
  assert.equal(current.read(), null); assert.equal(table.ensureColumnRangeVisible(1), false)
})

test('viewport commands reject mismatched payloads and a replacement between preflight and dispatch', () => {
  const state = fixture(), previous = viewportOwner(state), dialogs = owner(state), table = state.document.getTables()[0]
  assert.throws(() => table.setScrollLeft(Infinity))
  assert.throws(() => table.ensureColumnRangeVisible(2, 1))
  assert.throws(() => table.ensureColumnRangeVisible(0, 3))
  assert.throws(() => state.invoke(VIEWPORT.ensureColumns, { tableId: 'table', scrollLeft: 9 }))
  let replacement
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === VIEWPORT.setScrollLeft) replacement = viewportOwner(state)
  })
  onTestFinished(() => listener.dispose())
  assert.throws(() => table.setScrollLeft(90))
  assert.deepEqual(previous.calls, []); assert.deepEqual(replacement.calls, [])
  assert.deepEqual(dialogs.requests, []); assert.equal(state.history(), 0)
})
