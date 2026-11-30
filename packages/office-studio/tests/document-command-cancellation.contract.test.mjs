import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, collapsedSelection } from '../src/features/document/model/document-model.ts'

function fixture(context) {
  const model = createBlankDocument(); model.id = 'cancel-contract'; model.blocks = [{ ...createParagraph('Before'), id: 'body' }]
  const studio = new OfficeStudio({ document: model, currentUserId: 'editor' }); studio.activateDocument(model.id)
  context.onTestFinished(() => studio.dispose())
  const document = new FDocument(studio, model.id), selection = collapsedSelection({ blockId: 'body', offset: 0 })
  document.setInputSelection(selection)
  return { studio, document, selection }
}

test('a BeforeCommand cancellation has explicit acceptance feedback and leaves the live input, model and history unchanged', context => {
  const { studio, document, selection } = fixture(context), before = cloneModel(document.getModel()), input = cloneModel(document.getInputState()), events = []
  studio.events.addEvent('CommandExecuted', event => events.push(event.id))
  const cancel = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'doc.command.insert-text') event.cancel = true })
  const result = document.executeCommand({ id: 'doc.command.insert-text', text: 'Draft' }, selection)
  assert.equal(result.accepted, false); assert.equal(result.changed, false); assert.deepEqual(result.selection, selection)
  assert.deepEqual(document.getModel(), before); assert.deepEqual(document.getInputState(), input); assert.deepEqual(events, [])
  assert.equal(studio.editor.history.units[document.id]?.undo.length ?? 0, 0)
  cancel.dispose()
  const accepted = document.executeCommand({ id: 'doc.command.insert-text', text: 'Draft' }, selection)
  assert.notEqual(accepted.accepted, false); assert.equal(accepted.changed, true); assert.equal(studio.editor.history.units[document.id].undo.length, 1)
})

test('an accepted no-op retains normal success semantics without a content history entry', context => {
  const { studio, document, selection } = fixture(context), before = cloneModel(document.getModel())
  const result = document.executeCommand({ id: 'doc.command.insert-text', text: '' }, selection)
  assert.notEqual(result.accepted, false); assert.equal(result.changed, false); assert.equal(result.modelRevision, document.getModelRevision())
  assert.deepEqual(document.getModel(), before); assert.equal(studio.editor.history.units[document.id]?.undo.length ?? 0, 0)
})
