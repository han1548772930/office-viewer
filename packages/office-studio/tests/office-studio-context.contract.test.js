import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankDocument, createBlankWorkbook } from '../src/domain/model.ts'

function fixture() {
  const parent = createBlankDocument(); parent.id = 'parent'; parent.blocks[0].runs[0].text = 'PARENT'
  const root = new OfficeStudio({ document: parent })
  root.activateDocument(parent.id)
  const child = createBlankDocument(); child.id = 'child'; child.blocks[0].runs[0].text = 'CHILD'
  root.createDocument(child, false)
  return { root, parent, child, context: root.createWorkbenchContext(child.id) }
}
test('a child context isolates navigation while sharing one model, compute and full history authority', () => {
  const { root, context, child } = fixture()
  try {
    assert.equal(context.authority, root)
    assert.equal(context.pinia, root.pinia)
    assert.notEqual(context.workbenchPinia, root.workbenchPinia)
    assert.notEqual(context.editor, root.editor)
    assert.equal(context.editor.history.units, root.editor.history.units)
    assert.equal(context.chartStatisticsService, root.chartStatisticsService)
    assert.equal(context.numericIndexService, root.numericIndexService)
    assert.equal(context.activeDocumentId, child.id)
    assert.equal(root.activeDocumentId, 'parent')
    assert.equal(root.editor.history.activeUnit, 'parent')
    assert.equal(context.editor.history.activeUnit, child.id)
    assert.equal(context.getDocumentModel(child.id), root.getDocumentModel(child.id))
  } finally { context.dispose(); root.dispose() }
})
test('child command editing and undo keep the parent model and active unit', () => {
  const { root, context, child } = fixture()
  try {
    const point = { blockId: child.blocks[0].id, offset: 5 }
    const result = context.executeDocumentEditorCommand(child.id, { id: 'doc.command.insert-text', text: ' EDIT' }, { anchor: point, focus: point })
    assert.equal(result.changed, true)
    assert.equal(root.getDocumentModel(child.id).blocks[0].runs.map(run => run.text).join(''), 'CHILD EDIT')
    assert.equal(root.getDocumentModel('parent').blocks[0].runs[0].text, 'PARENT')
    assert.equal(root.activeDocumentId, 'parent')
    assert.equal(context.editor.document.model, root.getDocumentModel(child.id))
    assert.equal(context.undo('document', child.id), true)
    assert.equal(root.getDocumentModel(child.id).blocks[0].runs.map(run => run.text).join(''), 'CHILD')
    assert.equal(root.activeDocumentId, 'parent')
    assert.equal(context.redo('document', child.id), true)
    assert.equal(root.getDocumentModel(child.id).blocks[0].runs.map(run => run.text).join(''), 'CHILD EDIT')
  } finally { context.dispose(); root.dispose() }
})
test('closing a view leaves model history callbacks usable from another view', () => {
  const { root, context, child } = fixture()
  let replacement
  try {
    context.commitDocument(child.id, 'rename', draft => { draft.name = 'RENAMED' })
    context.dispose()
    assert.equal(root.isDisposed, false)
    replacement = root.createWorkbenchContext(child.id)
    assert.equal(replacement.undo('document', child.id), true)
    assert.equal(root.getDocumentModel(child.id).name, child.name)
    assert.equal(replacement.redo('document', child.id), true)
    assert.equal(root.getDocumentModel(child.id).name, 'RENAMED')
  } finally { replacement?.dispose(); root.dispose() }
})
test('authority adapters, guards and savepoint generations survive scoped navigation', () => {
  const { root, context, child } = fixture()
  let value = 'before'
  const releaseAdapter = root.editor.history.bindContentAdapter(child.id, {
    capture: () => value, restore: (_base, target) => { value = target },
  })
  let blocked = true
  const releaseGuard = root.editor.history.registerWriteGuard(child.id, () => { if (blocked) throw new Error('guard') })
  try {
    assert.throws(() => context.editor.history.execute(child.id, 'write', () => { value = 'after' }, () => { value = 'before' }), /guard/)
    blocked = false
    const savepoint = context.editor.history.execute(child.id, 'write', () => { value = 'after' }, () => { value = 'before' })
    assert.equal(root.editor.history.captureSavepoint(child.id).revision, savepoint.revision)
    context.editor.history.undo(); assert.equal(value, 'before')
    context.editor.history.redo(); assert.equal(value, 'after')
    assert.equal(root.editor.history.activeUnit, 'parent')
    context.editor.history.clear(child.id)
    assert.notEqual(root.editor.history.captureSavepoint(child.id).generation, savepoint.generation)
    assert.equal(root.editor.history.markSaved(child.id, savepoint), false)
  } finally { releaseGuard(); releaseAdapter(); context.dispose(); root.dispose() }
})
test('sheet commands project the shared model without replacing the shell workbook', () => {
  const { root, context } = fixture()
  const workbook = createBlankWorkbook(); workbook.id = 'child-book'
  root.createWorkbook(workbook, false)
  const sheetContext = root.createWorkbenchContext(workbook.id), rootBook = root.activeWorkbookId
  try {
    const range = FOffice.newAPI(sheetContext).getActiveWorkbook().getActiveSheet().getRange('A1')
    range.setValue('VALUE')
    assert.equal(root.getWorkbookModel(workbook.id).sheets[0].cells['0:0'].value, 'VALUE')
    assert.equal(sheetContext.editor.workbook.model, root.getWorkbookModel(workbook.id))
    assert.equal(root.activeWorkbookId, rootBook)
    assert.equal(root.editor.state.activeKind, 'document')
    assert.equal(sheetContext.undo('workbook', workbook.id), true)
    assert.equal(root.getWorkbookModel(workbook.id).sheets[0].cells['0:0']?.value ?? '', '')
  } finally { sheetContext.dispose(); context.dispose(); root.dispose() }
})
test('authority disposal releases every child context and rejects stale edits', () => {
  const { root, context, child } = fixture()
  root.dispose()
  assert.equal(context.isDisposed, true)
  assert.throws(() => context.commitDocument(child.id, 'stale', draft => { draft.name = 'STALE' }), /disposed|销毁|关闭/iu)
  context.dispose()
})

test('prepared workbook publication shares authority and cannot bypass a read-only or disposed child context', () => {
  const { root, context } = fixture(), workbook = createBlankWorkbook(); workbook.id = 'candidate-child-book'
  root.createWorkbook(workbook, false)
  const editable = root.createWorkbenchContext(workbook.id), readonly = root.createWorkbenchContext(workbook.id, { readOnly: true })
  try {
    const candidate = JSON.parse(JSON.stringify(root.getWorkbookModel(workbook.id)))
    candidate.name = 'prepared child'
    assert.throws(() => readonly.commitWorkbookCandidate(workbook.id, 'readonly write', candidate), /只读/)
    assert.equal(editable.commitWorkbookCandidate(workbook.id, 'prepared write', candidate), true)
    assert.equal(root.getWorkbookModel(workbook.id).name, 'prepared child')
    assert.equal(editable.editor.history.units, root.editor.history.units)
    assert.equal(editable.undo('workbook', workbook.id), true)
    assert.equal(root.getWorkbookModel(workbook.id).name, workbook.name)
    editable.dispose()
    assert.throws(() => editable.commitWorkbookCandidate(workbook.id, 'disposed write', candidate), /关闭/)
  } finally { editable.dispose(); readonly.dispose(); context.dispose(); root.dispose() }
})
