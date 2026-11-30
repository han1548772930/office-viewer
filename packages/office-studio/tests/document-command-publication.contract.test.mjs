import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { watch } from 'vue'

let server, OfficeStudio, FDocument, domain, documentModel
const studios = new Set()
const caret = offset => ({ anchor: { blockId: 'p', offset }, focus: { blockId: 'p', offset } })
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  ;({ OfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio.ts'))
  ;({ FDocument } = await server.ssrLoadModule('/packages/office-studio/src/api/facade.ts'))
  domain = await server.ssrLoadModule('/packages/office-studio/src/domain/model.ts')
  documentModel = await server.ssrLoadModule('/packages/office-studio/src/features/document/model/document-model.ts')
})
afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear() })
afterAll(async () => { await server?.close() })
function fixture() {
  const studio = new OfficeStudio({ document: { ...domain.createBlankDocument(), id: 'atomic-input',
    blocks: [{ ...documentModel.createParagraph('AB'), id: 'p' }] } })
  studios.add(studio); studio.activateDocument('atomic-input')
  return { studio, document: new FDocument(studio, 'atomic-input') }
}

test('a synchronous mounted observer stops reading a disposed document until the reopened facade is mounted', () => {
  const { studio, document } = fixture(), observed = []
  const snapshot = document.save()
  const stop = watch(() => document.isDisposed ? undefined : document.getModelRevision(), value => observed.push(value), { flush: 'sync' })
  try {
    assert.doesNotThrow(() => studio.disposeUnit(document.id))
    assert.equal(document.isDisposed, true)
    assert.deepEqual(observed, [undefined])
    studio.createDocument(snapshot)
    const reopened = new FDocument(studio, document.id)
    assert.equal(reopened.isDisposed, false)
    assert.equal(reopened.getText(), 'AB')
    assert.equal(reopened.getModelRevision(), 0)
  } finally { stop() }
})

test('input observers see the completed content revision and caret without an invalid intermediate session', () => {
  const { studio, document } = fixture(), observed = []
  document.setInputSelection(caret(1))
  studio.events.addEvent('DocumentInputStateChanged', event => {
    observed.push({ valid: event.state?.valid, revision: event.state?.modelRevision, current: document.getModelRevision() })
    if (!event.state?.valid) document.setInputSelection(caret(0))
  })
  const result = document.executeCommand({ id: 'doc.command.insert-text', text: 'X' }, caret(1))
  assert.equal(result.changed, true); assert.equal(result.selectionCurrent, true)
  assert.equal(document.getText(), 'AXB')
  assert.deepEqual(observed, [{ valid: true, revision: 1, current: 1 }])
  assert.deepEqual(document.getInputState().location.selection, caret(2))
})

test('a toolbar structural insertion establishes a current table caret without an earlier input session', () => {
  const { document } = fixture()
  assert.equal(document.getInputState(), undefined)
  const result = document.executeCommand({ id: 'doc.command.create-table', rowCount: 2, colCount: 2 }, caret(1))
  const state = document.getInputState()
  assert.equal(result.changed, true); assert.equal(result.selectionCurrent, true)
  assert.equal(state.valid, true); assert.equal(state.modelRevision, document.getModelRevision())
  assert.deepEqual(state.location.selection, result.selection)
  assert.equal(state.location.selection.focus.row, 0); assert.equal(state.location.selection.focus.col, 0)
})

test('navigation from a completed input notification supersedes the returned caret without undoing the edit', () => {
  const { studio, document } = fixture()
  document.setInputSelection(caret(1))
  let navigated = false
  studio.events.addEvent('DocumentInputStateChanged', () => {
    if (!navigated) { navigated = true; document.setInputSelection(caret(0)) }
  })
  const result = document.executeCommand({ id: 'doc.command.insert-text', text: 'X' }, caret(1))
  assert.equal(result.changed, true); assert.equal(result.selectionCurrent, false)
  assert.equal(document.getText(), 'AXB')
  assert.deepEqual(document.getInputState().location.selection, caret(0))
})
