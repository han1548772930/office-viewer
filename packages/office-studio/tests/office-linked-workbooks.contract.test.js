import assert from 'node:assert/strict'
import { test } from 'vitest'
import { watch } from 'vue'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'

// Drafts only. Browser/Worker/native Office acceptance remains deferred.
function fixture(t) {
  const studio = new OfficeStudio()
  t.onTestFinished(() => studio.dispose())
  const books = ['source', 'target'].map(id => {
    const book = createBlankWorkbook(); book.id = id; book.name = `${id}.xlsx`; book.calculationMode = 'manual'
    book.sheets[0].cells['0:0'] = createCell(0, 0, id === 'source' ? 'move me' : 'old target')
    return studio.createWorkbook(book, false)
  })
  studio.activateWorkbook('target')
  const inputs = books.map(book => ({ unitId: book.id, candidate: cloneModel(studio.getWorkbookModel(book.id)), options: { recalculate: false } }))
  delete inputs[0].candidate.sheets[0].cells['0:0']
  inputs[1].candidate.sheets[0].cells['0:0'] = createCell(0, 0, 'move me')
  const values = () => ['source', 'target'].map(id => studio.getWorkbookModel(id).sheets[0].cells['0:0']?.value)
  return { studio, inputs, values }
}

test('joint workbook candidates retain one linked entry per document and replay through ordinary history commands', t => {
  const { studio, inputs, values } = fixture(t), observed = []
  const stop = watch(() => studio.editor.history.isApplying, applying => { if (!applying) observed.push(values()) }, { flush: 'sync' })
  t.onTestFinished(stop)
  assert.equal(studio.commitWorkbookCandidates('move between workbooks', inputs), true)
  assert.deepEqual(values(), [undefined, 'move me'])
  assert.equal(studio.editor.history.units.source.undo.length, 1)
  assert.equal(studio.editor.history.units.target.undo.length, 1)
  assert.equal(studio.executeCommandSync('sheet.command.undo', { unitId: 'source' }), true)
  assert.deepEqual(values(), ['move me', 'old target'])
  assert.equal(studio.executeCommandSync('sheet.command.redo', { unitId: 'target' }), true)
  assert.deepEqual(values(), [undefined, 'move me'])
  assert.deepEqual(observed, [[undefined, 'move me'], ['move me', 'old target'], [undefined, 'move me']])
})

test('a target validation error leaves the source, revision, history and selection untouched', t => {
  const { studio, inputs, values } = fixture(t)
  const revisions = ['source', 'target'].map(id => studio.getWorkbookRevision(id))
  const selections = ['source', 'target'].map(id => studio.getSelectionState(id, studio.getWorkbookModel(id).activeSheetId))
  const guard = studio.registerContentWriteGuard('target', candidate => { if (candidate) throw new Error('target denied') })
  t.onTestFinished(() => guard.dispose())
  assert.throws(() => studio.commitWorkbookCandidates('move', inputs), /target denied/)
  assert.deepEqual(values(), ['move me', 'old target'])
  assert.deepEqual(['source', 'target'].map(id => studio.getWorkbookRevision(id)), revisions)
  assert.deepEqual(['source', 'target'].map(id => studio.getSelectionState(id, studio.getWorkbookModel(id).activeSheetId)), selections)
  assert.equal(studio.editor.history.units.source.undo.length + studio.editor.history.units.target.undo.length, 0)
})

test('later view preparation cannot replace a source captured before the first candidate', t => {
  const { studio, inputs, values } = fixture(t)
  inputs[1].options.prepareView = () => studio.commitWorkbook('source', 'intervening edit', draft => {
    draft.sheets[0].cells['0:0'] = createCell(0, 0, 'new source')
  }, false)
  assert.throws(() => studio.commitWorkbookCandidates('move', inputs), /已更改/)
  assert.deepEqual(values(), ['new source', 'old target'])
  assert.equal(studio.editor.history.units.source.undo.length, 1)
  assert.equal(studio.editor.history.units.target.undo.length, 0)
})

test('publication failure after the second model write restores models, revisions, selections and dirty state', t => {
  const { studio, inputs, values } = fixture(t)
  const revision = ['source', 'target'].map(id => studio.getWorkbookRevision(id))
  const selections = ['source', 'target'].map(id => studio.getSelectionState(id, studio.getWorkbookModel(id).activeSheetId))
  let reject = true
  for (const id of ['source', 'target']) studio.editor.history.bindContentAdapter(id, {
    capture: () => studio.getSynchronizedContent(id),
    validate() { if (id === 'target' && reject) throw new Error('publication refused') },
    restore() { throw new Error('ordinary restore should not run') },
    prepareRestore(_base, target) { return studio.prepareSynchronizedWorkbookHistory(target, {
      modelRevision: studio.getWorkbookRevision(id), historyGeneration: studio.editor.history.captureSavepoint(id).generation,
    }) },
  })
  assert.throws(() => studio.commitWorkbookCandidates('move', inputs), /publication refused/)
  assert.deepEqual(values(), ['move me', 'old target'])
  assert.deepEqual(['source', 'target'].map(id => studio.getWorkbookRevision(id)), revision)
  assert.deepEqual(['source', 'target'].map(id => studio.getSelectionState(id, studio.getWorkbookModel(id).activeSheetId)), selections)
  assert.equal(studio.editor.history.isDirty('source'), false); assert.equal(studio.editor.history.isDirty('target'), false)
  for (const [index, documentId] of ['source', 'target'].entries()) {
    assert.equal(studio.computeClient.isCurrent({ documentId, modelRevision: revision[index] }), true)
    assert.equal(studio.chartStatisticsService.isCurrent({ documentId, modelRevision: revision[index] }), true)
    assert.equal(studio.computeClient.isCurrent({ documentId, modelRevision: revision[index] + 1 }), false)
    assert.throws(() => studio.computeClient.setDocumentRevision(documentId, revision[index] - 1))
  }
  reject = false
  assert.equal(studio.commitWorkbookCandidates('move', inputs), true)
  studio.editor.history.undo('source')
  assert.deepEqual(values(), ['move me', 'old target'])
})

test('an embedded context uses authority history and cannot bypass its read-only state', t => {
  const { studio, inputs, values } = fixture(t)
  const context = studio.createWorkbenchContext('target'), readOnly = studio.createWorkbenchContext('source', { readOnly: true })
  t.onTestFinished(() => { context.dispose(); readOnly.dispose() })
  assert.throws(() => readOnly.commitWorkbookCandidates('move', inputs), /只读/)
  assert.equal(context.commitWorkbookCandidates('move', inputs), true)
  context.editor.history.undo('target')
  assert.deepEqual(values(), ['move me', 'old target'])
})

test('async joint preparation captures all workbooks before yielding and honors cancellation', async t => {
  const { studio, inputs, values } = fixture(t)
  const cancelled = new AbortController(); cancelled.abort()
  inputs[1].options.signal = cancelled.signal
  await assert.rejects(studio.commitWorkbookCandidatesAsync('move', inputs))
  assert.deepEqual(values(), ['move me', 'old target'])
  delete inputs[1].options.signal
  const pending = studio.commitWorkbookCandidatesAsync('move', inputs)
  studio.commitWorkbook('target', 'intervening edit', draft => { draft.name = 'later.xlsx' }, false)
  await assert.rejects(pending, /已更改/)
  assert.deepEqual(values(), ['move me', 'old target'])
})

test('closing an embedded context while a joint candidate is preparing cancels publication to its live authority', async t => {
  const { studio, inputs, values } = fixture(t), context = studio.createWorkbenchContext('target')
  const pending = context.commitWorkbookCandidatesAsync('move', inputs)
  context.dispose()
  await assert.rejects(pending)
  assert.deepEqual(values(), ['move me', 'old target'])
  assert.equal(studio.editor.history.units.source.undo.length + studio.editor.history.units.target.undo.length, 0)
})
