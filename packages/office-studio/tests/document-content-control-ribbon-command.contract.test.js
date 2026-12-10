// Drafts for the 1.6.3 SDT aliases; run with the final unified validation queue.
import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, runText } from '../src/features/document/model/document-model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS as UI } from '../src/api/document-content-control-ribbon-commands.ts'

function fixture() {
  const model = createBlankDocument(); model.id = 'sdt-ribbon-contract'
  model.blocks = [['body', 'Value'], ['checkbox', '☐'], ['date', '2026-09-03'], ['outside', 'Outside']]
    .map(([id, text]) => ({ ...createParagraph(text), id }))
  model.contentControls = [
    { id: 'text', type: 'text', blockId: 'body', startOffset: 0, endOffset: 5, lock: 'unlocked' },
    { id: 'checkbox', type: 'checkbox', blockId: 'checkbox', startOffset: 0, endOffset: 1, lock: 'unlocked', checked: false,
      checkbox: { checked: false, checkedState: { value: '2612', font: 'Segoe UI Symbol' }, uncheckedState: { value: '2610', font: 'Segoe UI Symbol' } } },
    { id: 'date', type: 'date', blockId: 'date', startOffset: 0, endOffset: 10, lock: 'unlocked', dateFormat: 'yyyy-MM-dd', dateValue: '2026-09-03', value: '2026-09-03' },
  ]
  const studio = new OfficeStudio({ document: model, currentUserId: 'member' }); onTestFinished(() => studio.dispose())
  studio.activateDocument(model.id)
  const office = FOffice.newAPI(studio), document = office.getActiveDocument()
  const current = () => document.getModel(), info = id => document.getContentControl(id).getInfo()
  const history = () => studio.editor.history.units[document.id].undo.length
  const select = (id, start = 0, end = start) => document.setInputSelection({ anchor: { blockId: id, offset: start }, focus: { blockId: id, offset: end } })
  const invoke = (id, params = {}) => studio.executeCommandSync(id, { unitId: document.id, ...params })
  return { studio, office, document, current, info, history, select, invoke }
}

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
    assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
  }
})
