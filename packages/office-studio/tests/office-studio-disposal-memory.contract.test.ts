import { assert, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankDocument } from '../src/domain/model.ts'

test('retaining a disposed studio releases its editor models, undo payloads and instance state', () => {
  const studio = new OfficeStudio(), api = FOffice.newAPI(studio)
  const book = api.getActiveWorkbook()!, range = book.getActiveSheet()!.getRange('A1:B2')
  range.setValues([[1, 2], [3, 4]])
  const document = createBlankDocument(); document.id = 'disposal-document'
  document.blocks[0]!.runs[0]!.text = 'retained content'
  studio.createDocument(document)
  studio.commitDocument(document.id, 'change', draft => { draft.name = 'edited' })
  const sheet = studio.editor.activeSheet, units = Object.values(studio.editor.history.units)
  const workbookModel = studio.editor.workbook.model, documentModel = studio.editor.document.model
  let callbackBook: unknown
  studio.events.addEvent('WorkbookDisposed', event => {
    if (event.workbookId === book.getId()) callbackBook = studio.editor.workbook.model
  })
  studio.dispose()
  assert.equal(callbackBook, workbookModel, 'cleanup callbacks can read content until teardown completes')
  assert.notEqual(studio.editor.workbook.model, workbookModel)
  assert.notEqual(studio.editor.document.model, documentModel)
  assert.notEqual(studio.editor.activeSheet, sheet)
  assert.equal(Object.keys(studio.editor.history.units).length, 0)
  assert.ok(units.every(unit => !unit.undo.length && !unit.redo.length))
  assert.deepEqual(studio.pinia.state.value, {})
  assert.equal(studio.editor.canUndo, false)
  assert.equal(studio.editor.canRedo, false)
  assert.doesNotThrow(() => studio.dispose())
})

test('closing a child releases local model projections and preserves the authority and other instances', () => {
  const owner = new OfficeStudio(), other = new OfficeStudio()
  const ownerBook = FOffice.newAPI(owner).getActiveWorkbook()!
  ownerBook.getActiveSheet()!.getRange('A1').setValue('owner')
  const context = owner.createWorkbenchContext(ownerBook.getId(), { workbookWindow: {} })
  const localWorkbook = context.editor.workbook.model
  context.dispose()
  assert.notEqual(context.editor.workbook.model, localWorkbook)
  assert.equal(owner.editor.workbook.model.sheets[0]!.cells['0:0']!.value, 'owner')
  assert.equal(owner.editor.canUndo, true)
  owner.dispose()
  assert.equal(Object.keys(context.editor.history.units).length, 0)
  FOffice.newAPI(other).getActiveWorkbook()!.getActiveSheet()!.getRange('A1').setValue('still alive')
  assert.equal(other.editor.workbook.model.sheets[0]!.cells['0:0']!.value, 'still alive')
  other.dispose()
})
