// Drafts for the 1.6.3 SDT aliases; run with the final unified validation queue.
import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, runText } from '../src/features/document/model/document-model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS as UI, DOCUMENT_CONTENT_CONTROL_UI_COMMANDS as EDITOR,
  clearDocumentContentControlEditors } from '../src/api/document-content-control-ribbon-commands.ts'
import { SET_DOCUMENT_INPUT_SELECTION_OPERATION } from '../src/features/document/model/document-input-session.ts'
import { createDocumentRibbon } from '../src/components/document/document-ribbon.ts'
import { createRibbonTranslator } from '../src/i18n/office-i18n.ts'

function fixture({ nested = false, picture = false, rules } = {}) {
  const model = createBlankDocument(); model.id = 'sdt-ribbon-contract'
  model.blocks = [['body', 'Value'], ['checkbox', '☐'], ['date', '2026-09-03'], ['outside', 'Outside']]
    .map(([id, text]) => ({ ...createParagraph(text), id }))
  model.contentControls = [
    { id: 'text', type: 'text', blockId: 'body', startOffset: 0, endOffset: 5, lock: 'unlocked' },
    { id: 'checkbox', type: 'checkbox', blockId: 'checkbox', startOffset: 0, endOffset: 1, lock: 'unlocked', checked: false,
      checkbox: { checked: false, checkedState: { value: '2612', font: 'Segoe UI Symbol' }, uncheckedState: { value: '2610', font: 'Segoe UI Symbol' } } },
    { id: 'date', type: 'date', blockId: 'date', startOffset: 0, endOffset: 10, lock: 'unlocked', dateFormat: 'yyyy-MM-dd', dateValue: '2026-09-03', value: '2026-09-03' },
  ]
  if (nested) {
    model.contentControls[0].parentId = 'parent'
    model.contentControls.push({ id: 'parent', type: 'richText', blockId: 'body', startOffset: 0, endOffset: 5, lock: 'unlocked' })
  }
  if (picture) {
    model.blocks.push({ ...createParagraph('P'), id: 'picture' })
    model.contentControls.push({ id: 'picture', type: 'picture', blockId: 'picture', startOffset: 0, endOffset: 1,
      value: 'P', placeholder: 'Choose picture', lock: 'unlocked' })
  }
  if (rules) model.permissionRules = rules
  const studio = new OfficeStudio({ document: model, currentUserId: 'member' }); onTestFinished(() => studio.dispose())
  studio.activateDocument(model.id)
  const office = FOffice.newAPI(studio), document = office.getActiveDocument()
  const current = () => document.getModel(), info = id => document.getContentControl(id).getInfo()
  const history = () => studio.editor.history.units[document.id].undo.length
  const select = (id, start = 0, end = start) => document.setInputSelection({ anchor: { blockId: id, offset: start }, focus: { blockId: id, offset: end } })
  const invoke = (id, params = {}) => studio.executeCommandSync(id, { unitId: document.id, ...params })
  return { studio, office, document, current, info, history, select, invoke }
}

test('conditional SDT controls preserve the 1.6.3 source order across every content-control kind', () => {
  const base = { state: { marks: {}, mixedMarks: [], paragraph: {}, hasSelection: false }, canUndo: false, canRedo: false,
    outline: false, focus: false, paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true }
  const orders = { 'doc-controls-checkbox-style': 0, 'doc-controls-change-picture': 1, 'doc-controls-date-format': 2,
    'doc-controls-reset-placeholder': 3, 'doc-controls-multiline': 4, 'doc-controls-temporary': 5, 'doc-controls-appearance': 0,
    'doc-controls-lock': 1, 'doc-controls-properties': 2, 'doc-controls-remove': 3, 'doc-controls-select-parent': -1,
    'doc-controls-duplicate-item': 0, 'doc-controls-delete-item': 1 }
  const seen = new Set()
  for (const type of ['text', 'richText', 'checkbox', 'picture', 'date', 'repeatingSectionItem']) {
    const tab = createDocumentRibbon({ ...base, selectedContentControl: { id: 'selected', type, placeholder: 'Placeholder', canSelectParent: true } })
      .find(tab => tab.id === 'content-control')
    assert.equal(tab.order, 110); assert.deepEqual(tab.groups.map(group => group.order), [0, 1, 2])
    for (const item of tab.groups.flatMap(group => group.items)) { assert.equal(item.order, orders[item.id], item.id); seen.add(item.id) }
  }
  assert.deepEqual([...seen].sort(), Object.keys(orders).sort())
})

test('repeating row duplication retains its command as an extension while stock actions follow 1.6.3 placement exclusions', () => {
  const base = { state: { marks: {}, mixedMarks: [], paragraph: {}, hasSelection: false }, canUndo: false, canRedo: false,
    outline: false, focus: false, paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true }
  for (const placement of ['inline', 'block', 'row', 'cell', 'table']) {
    const selected = { id: 'selected', type: 'repeatingSectionItem', placement, canSelectParent: true, canDuplicateItem: true, canDeleteItem: true }
    const tab = createDocumentRibbon({ ...base, selectedContentControl: selected }).find(tab => tab.id === 'content-control')
    const actions = tab.groups.find(group => group.id === 'content-control-actions').items
    const extensions = tab.groups.find(group => group.id === 'content-control-extensions')?.items ?? []
    assert.equal(actions.some(item => item.id === 'doc-controls-duplicate-item'), !['row', 'cell', 'table'].includes(placement))
    assert.equal(actions.some(item => item.id === 'doc-controls-delete-item'), !['cell', 'table'].includes(placement))
    assert.equal(extensions.length, placement === 'row' ? 1 : 0)
    if (placement === 'row') {
      assert.equal(extensions[0].id, 'doc-controls-duplicate-item'); assert.equal(extensions[0].commandId, UI.duplicateItem)
      assert.deepEqual(extensions[0].gridLayout, { row: 1, column: 1, showLabel: true })
      const locked = createDocumentRibbon({ ...base, selectedContentControl: { ...selected, disabledCommands: [UI.duplicateItem] } })
        .find(tab => tab.id === 'content-control').groups.find(group => group.id === 'content-control-extensions').items[0]
      assert.equal(locked.disabled, true)
      const translated = createDocumentRibbon({ ...base, selectedContentControl: selected }, createRibbonTranslator('en-US', 'doc'))
        .find(tab => tab.id === 'content-control').groups.find(group => group.id === 'content-control-extensions')
      assert.equal(translated.title, 'Extensions')
    }
  }
})

test('an explicit headless SDT alias uses one existing content-history entry and preserves the public canonical facade', () => {
  const state = fixture(), before = cloneModel(state.current())
  assert.equal(state.invoke(UI.multiline, { controlId: 'text' }), true)
  assert.equal(state.info('text').multiLine, true); assert.equal(state.history(), 1)
  state.document.undo(); assert.deepEqual(state.current(), before)
  state.document.redo(); assert.equal(state.info('text').multiLine, true)
  assert.equal(state.document.executeContentControlCommand(UI.appearance, { controlId: 'text', value: 'tags' }), true)
  assert.equal(state.info('text').appearance, 'tags')
  state.document.getContentControl('text').update({ alias: 'Canonical facade' })
  assert.equal(state.info('text').alias, 'Canonical facade')
})

test('implicit selected-checkbox style preserves the checked value and updates the same visible glyph', () => {
  const state = fixture(); state.document.getContentControl('checkbox').setChecked(true); state.select('checkbox', 0, 1)
  const before = state.history()
  assert.equal(state.studio.executeCommandSync(UI.checkboxStyle, { value: 'Check' }), true)
  assert.equal(state.info('checkbox').checked, true); assert.equal(state.info('checkbox').metadata.checkboxStyle, 'Check')
  assert.equal(runText(state.current().blocks.find(block => block.id === 'checkbox').runs), '☑'); assert.equal(state.history(), before + 1)
})

test('date-format aliases keep the ISO value while changing the native formatted text', () => {
  const state = fixture()
  assert.equal(state.invoke(UI.dateFormat, { controlId: 'date', value: 'yyyy/MM/dd' }), true)
  assert.equal(state.info('date').dateValue, '2026-09-03'); assert.equal(state.info('date').value, '2026-09-03')
  assert.equal(runText(state.current().blocks.find(block => block.id === 'date').runs), '2026/09/03')
  assert.equal(state.history(), 1)
})

test('unknown options, incompatible kinds and missing selection are real no-ops', () => {
  const state = fixture(); state.select('outside')
  const before = cloneModel(state.current()), history = state.history()
  for (const [id, params] of [[UI.appearance, { controlId: 'text', value: 'unknown' }], [UI.multiline, { controlId: 'checkbox' }],
    [UI.checkboxStyle, { controlId: 'checkbox', value: 'Unknown' }], [UI.resetPlaceholder, { controlId: 'text' }], [UI.multiline, {}]]) {
    assert.equal(state.invoke(id, params), false)
  }
  assert.deepEqual(state.current(), before); assert.equal(state.history(), history)
})

for (const canceled of [UI.multiline, 'doc.command.update-content-control']) test(`canceling ${canceled} does not publish a partial SDT mutation`, () => {
  const state = fixture(), before = cloneModel(state.current()), history = state.history()
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === canceled) event.cancel = true })
  onTestFinished(() => listener.dispose())
  assert.equal(state.invoke(UI.multiline, { controlId: 'text' }), false)
  assert.deepEqual(state.current(), before); assert.equal(state.history(), history)
})

for (const locked of [UI.multiline, 'doc.command.update-content-control']) test(`a ${locked} lock refuses the alias without changing its history`, () => {
  const state = fixture(), before = cloneModel(state.current()), history = state.history()
  const lock = state.studio.acquireCommandLock([locked], { id: 'sdt-ribbon-lock', message: 'Locked SDT command' }, { unitId: state.document.id })
  onTestFinished(() => lock.dispose())
  assert.throws(() => state.invoke(UI.multiline, { controlId: 'text' }))
  assert.deepEqual(state.current(), before); assert.equal(state.history(), history)
})

test('an inner mutation observer cannot change the alias patch or invoke a newly inserted accessor', () => {
  const state = fixture(), before = cloneModel(state.current()); let reads = 0
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === 'doc.command.update-content-control') Object.defineProperty(event.params, 'patch', {
      enumerable: true, get() { reads++; return { temporary: true } },
    })
  })
  onTestFinished(() => listener.dispose())
  assert.throws(() => state.invoke(UI.multiline, { controlId: 'text' }))
  assert.equal(reads, 0); assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

test('an inner mutation observer selection supersedes the old command scope without being rolled back', () => {
  const state = fixture(); state.select('body', 0, 5)
  const before = cloneModel(state.current())
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'doc.command.update-content-control') state.select('outside') })
  onTestFinished(() => listener.dispose())
  assert.throws(() => state.invoke(UI.multiline, { controlId: 'text' }))
  assert.equal(state.document.getInputState().location.selection.focus.blockId, 'outside')
  assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

test('same-ID reopen and changed outer parameters invalidate captured selected-control commands', () => {
  for (const change of ['reopen', 'params']) {
    const state = fixture(), before = cloneModel(state.current())
    const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id !== UI.appearance) return
      if (change === 'params') event.params.value = 'hidden'
      else { state.office.disposeUnit(state.document.id); state.office.createDocument(cloneModel(before)) }
    })
    onTestFinished(() => listener.dispose())
    assert.throws(() => state.invoke(UI.appearance, { controlId: 'text', value: 'tags' }))
    assert.equal(state.document.isDisposed, change === 'reopen')
    assert.deepEqual(state.office.getActiveDocument().getModel(), before); assert.equal(state.history(), 0)
  }
})

test('selected-control properties and picture commands reach the public mounted UI owner without adding history', () => {
  const state = fixture({ picture: true }), requests = [], before = cloneModel(state.current()), history = state.history()
  const owner = state.document.bindContentControlEditor(request => { request.assertCurrent(); requests.push(request); return true })
  onTestFinished(() => owner.dispose())
  state.select('body', 0, 5)
  assert.equal(state.document.executeContentControlCommand(EDITOR.properties, {}), true)
  state.select('picture', 0, 1)
  assert.equal(state.document.executeContentControlCommand(EDITOR.picture, {}), true)
  assert.deepEqual(requests.map(request => [request.kind, request.controlId, request.unitId]),
    [['properties', 'text', state.document.id], ['picture', 'picture', state.document.id]])
  assert.deepEqual(state.current(), before); assert.equal(state.history(), history)
  state.select('body', 0, 5)
  assert.equal(state.invoke(EDITOR.picture, { controlId: 'text' }), false)
  owner.dispose()
  assert.equal(state.invoke(EDITOR.properties, { controlId: 'text' }), false)
})

test('select-parent uses the existing cancellable input operation and reports the parent without a content mutation', () => {
  const state = fixture({ nested: true }), requests = [], ids = []
  state.select('body', 1, 3)
  const before = cloneModel(state.current()), history = state.history(), generation = state.document.getInputState().generation
  const owner = state.document.bindContentControlEditor(request => { request.assertCurrent(); requests.push(request); return true })
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { ids.push(event.id) })
  onTestFinished(() => { owner.dispose(); listener.dispose() })
  assert.equal(state.invoke(EDITOR.selectParent, { controlId: 'text' }), true)
  assert.deepEqual(ids, [EDITOR.selectParent, SET_DOCUMENT_INPUT_SELECTION_OPERATION])
  assert.deepEqual(state.document.getInputState().location.selection,
    { anchor: { blockId: 'body', offset: 0 }, focus: { blockId: 'body', offset: 5 } })
  assert.equal(state.document.getInputState().generation, generation + 1)
  assert.deepEqual(requests.map(request => [request.kind, request.controlId]), [['select-parent', 'parent']])
  assert.deepEqual(state.current(), before); assert.equal(state.history(), history)
})

test('equal-range parent selection renews the session and notifies the editor only when accepted', () => {
  const state = fixture({ nested: true }), ids = []
  state.select('body', 0, 5)
  const input = state.document.getInputState()
  const owner = state.document.bindContentControlEditor(request => { request.assertCurrent(); ids.push(request.controlId); return true })
  onTestFinished(() => owner.dispose())
  const guard = state.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === SET_DOCUMENT_INPUT_SELECTION_OPERATION) event.cancel = true
  })
  assert.equal(state.invoke(EDITOR.selectParent, { controlId: 'text' }), false)
  assert.deepEqual(ids, [])
  guard.dispose()
  assert.equal(state.invoke(EDITOR.selectParent, { controlId: 'text' }), true)
  assert.deepEqual(ids, ['parent'])
  assert.equal(state.document.getInputState().generation, input.generation + 1)
  assert.equal(state.history(), 0)
})

test('an explicit headless parent selection works with no UI owner and retains the same public document model', () => {
  const state = fixture({ nested: true }), before = cloneModel(state.current())
  assert.equal(state.document.executeContentControlCommand(EDITOR.selectParent, { controlId: 'text' }), true)
  assert.equal(state.document.getInputState().location.selection.focus.offset, 5)
  assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

for (const canceled of [EDITOR.selectParent, SET_DOCUMENT_INPUT_SELECTION_OPERATION]) test(`canceling ${canceled} preserves the original SDT selection and history`, () => {
  const state = fixture({ nested: true }); state.select('body', 1, 3)
  const input = cloneModel(state.document.getInputState()), before = cloneModel(state.current())
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === canceled) event.cancel = true })
  onTestFinished(() => listener.dispose())
  assert.equal(state.invoke(EDITOR.selectParent, { controlId: 'text' }), false)
  assert.deepEqual(state.document.getInputState(), input); assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

test('parent selection rejects an inner observer that changes the original input or its selection parameters', () => {
  for (const change of ['input', 'params']) {
    const state = fixture({ nested: true }); state.select('body', 1, 3)
    const before = cloneModel(state.current())
    const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id !== SET_DOCUMENT_INPUT_SELECTION_OPERATION) return
      listener.dispose()
      if (change === 'input') state.select('outside')
      else event.params.selection.focus.offset = 4
    })
    onTestFinished(() => listener.dispose())
    assert.throws(() => state.invoke(EDITOR.selectParent, { controlId: 'text' }))
    assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
    if (change === 'input') assert.equal(state.document.getInputState().location.selection.focus.blockId, 'outside')
  }
})

test('a selection observer after the parent operation keeps its own caret and does not open a stale parent UI', () => {
  const state = fixture({ nested: true }); state.select('body', 1, 3)
  let requests = 0
  const owner = state.document.bindContentControlEditor(() => { requests++; return true })
  const listener = state.studio.events.addEvent('CommandExecuted', event => {
    if (event.id === SET_DOCUMENT_INPUT_SELECTION_OPERATION) { listener.dispose(); state.select('outside') }
  })
  onTestFinished(() => { owner.dispose(); listener.dispose() })
  assert.equal(state.invoke(EDITOR.selectParent, { controlId: 'text' }), true)
  assert.equal(state.document.getInputState().location.selection.focus.blockId, 'outside')
  assert.equal(requests, 0); assert.equal(state.history(), 0)
})

for (const command of [EDITOR.properties, EDITOR.picture]) test(`canceling or locking ${command} cannot open its SDT editor`, () => {
  const state = fixture({ picture: true }); state.select(command === EDITOR.picture ? 'picture' : 'body')
  let opened = 0
  const owner = state.document.bindContentControlEditor(() => { opened++; return true })
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === command) event.cancel = true })
  onTestFinished(() => { owner.dispose(); listener.dispose() })
  const controlId = command === EDITOR.picture ? 'picture' : 'text'
  assert.equal(state.invoke(command, { controlId }), false)
  listener.dispose()
  const lock = state.studio.acquireCommandLock([command], { id: 'sdt-editor-lock', message: 'Locked editor' }, { unitId: state.document.id })
  onTestFinished(() => lock.dispose())
  assert.throws(() => state.invoke(command, { controlId }))
  lock.dispose()
  assert.equal(state.invoke(command, { controlId }), true)
  assert.equal(opened, 1); assert.equal(state.history(), 0)
})

test('underlying picture and parent-selection locks refuse the matching UI action before it opens or moves', () => {
  const state = fixture({ nested: true, picture: true }); state.select('body', 1, 3)
  let opened = 0
  const owner = state.document.bindContentControlEditor(() => { opened++; return true })
  const lock = state.studio.acquireCommandLock([SET_DOCUMENT_INPUT_SELECTION_OPERATION, 'doc.command.replace-picture-content-control-image'],
    { id: 'sdt-related-command-lock', message: 'Locked underlying operation' }, { unitId: state.document.id })
  onTestFinished(() => { owner.dispose(); lock.dispose() })
  const input = cloneModel(state.document.getInputState())
  assert.equal(state.invoke(EDITOR.selectParent, { controlId: 'text' }), false)
  assert.equal(state.invoke(EDITOR.picture, { controlId: 'picture' }), false)
  assert.deepEqual(state.document.getInputState(), input); assert.equal(opened, 0); assert.equal(state.history(), 0)
})

test('replacing a UI owner in Before prevents both the old and replacement editor from opening', () => {
  const state = fixture(); let oldCalls = 0, newCalls = 0, replacement
  const owner = state.document.bindContentControlEditor(() => { oldCalls++; return true })
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === EDITOR.properties) replacement = state.document.bindContentControlEditor(() => { newCalls++; return true })
  })
  onTestFinished(() => { owner.dispose(); replacement?.dispose(); listener.dispose() })
  assert.throws(() => state.invoke(EDITOR.properties, { controlId: 'text' }))
  assert.equal(oldCalls, 0); assert.equal(newCalls, 0); assert.equal(state.history(), 0)
})

test('UI owner cleanup cannot remove a later binding, and a retained request expires on input changes or unit close', () => {
  const state = fixture(); let request
  const old = state.document.bindContentControlEditor(() => false)
  const current = state.document.bindContentControlEditor(target => { request = target; return true })
  onTestFinished(() => { old.dispose(); current.dispose() })
  old.dispose()
  assert.equal(state.invoke(EDITOR.properties, { controlId: 'text' }), true)
  request.assertCurrent(); state.select('outside'); assert.throws(() => request.assertCurrent())
  clearDocumentContentControlEditors(state.studio, state.document.id)
  assert.equal(state.invoke(EDITOR.properties, { controlId: 'text' }), false)
  state.document.bindContentControlEditor(target => { request = target; return true })
  assert.equal(state.invoke(EDITOR.properties, { controlId: 'text' }), true)
  state.office.disposeUnit(state.document.id)
  assert.throws(() => request.assertCurrent())
})

test('properties and parent navigation obey selected-control view permission before invoking an editor or moving the caret', () => {
  const state = fixture({ nested: true, rules: [
    { id: 'deny-control-view', scope: 'paragraph', targetId: 'body', action: 'view', effect: 'deny', userIds: ['member'] },
  ] })
  let opened = 0
  const owner = state.document.bindContentControlEditor(() => { opened++; return true })
  onTestFinished(() => owner.dispose())
  for (const command of [EDITOR.properties, EDITOR.selectParent]) assert.throws(() => state.invoke(command, { controlId: 'text' }))
  assert.equal(opened, 0); assert.equal(state.history(), 0)
})
