import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankWorkbook, createBlankSheet, createCell } from '../src/domain/model.ts'
import { bindWorkbookCommandGuard } from '../src/api/workbook-command-guards.ts'
import { captureSheetLifecycleCommandTarget } from '../src/api/sheet-lifecycle-commands.ts'
import { WORKSHEET_LIFECYCLE_COMMANDS } from '../src/features/sheet-workbench/sheet-worksheet-lifecycle.ts'
import { COPY_WORKSHEET_COMMAND } from '../src/features/sheet-workbench/sheet-worksheet-copy.ts'

const copy = value => JSON.parse(JSON.stringify(value))
function model(id = 'lifecycle-guard-book') {
  const workbook = createBlankWorkbook(); workbook.id = id; workbook.calculationMode = 'manual'
  workbook.sheets = ['one', 'two', 'three', 'hidden'].map(id => ({ ...createBlankSheet(id), id,
    rowCount: 20, columnCount: 10, visible: id !== 'hidden' }))
  workbook.activeSheetId = 'one'
  workbook.sheets[0].cells['0:0'] = createCell(0, 0, 'Preserved')
  return workbook
}
function runtime(t) {
  const studio = new OfficeStudio({ workbook: model(), currentUserId: 'owner' }), office = FOffice.newAPI(studio)
  t.onTestFinished(() => studio.dispose())
  return { studio, office, book: office.getActiveWorkbook(), unitId: studio.activeWorkbookId }
}
function state(studio, unitId) {
  const savepoint = studio.editor.history.captureSavepoint(unitId), history = studio.editor.history.units[unitId]
  return { model: copy(studio.getWorkbookModel(unitId)), revision: studio.getWorkbookRevision(unitId), savepoint,
    undo: history.undo.length, redo: history.redo.length, dirty: studio.editor.history.isDirty(unitId) }
}
function observe(t, studio, name, callback) {
  const registration = studio.events.addEvent(name, callback)
  t.onTestFinished(() => registration.dispose())
}

const cases = [
  [WORKSHEET_LIFECYCLE_COMMANDS.insert, { index: 1, sheet: { id: 'created', name: 'Created', rowCount: 20, columnCount: 10 } }],
  [WORKSHEET_LIFECYCLE_COMMANDS.remove, { subUnitId: 'two' }],
  [WORKSHEET_LIFECYCLE_COMMANDS.rename, { subUnitId: 'one', name: 'Renamed' }],
  [WORKSHEET_LIFECYCLE_COMMANDS.hidden, { subUnitId: 'two', hidden: 1 }],
  [WORKSHEET_LIFECYCLE_COMMANDS.show, { subUnitId: 'hidden' }],
  [WORKSHEET_LIFECYCLE_COMMANDS.order, { subUnitId: 'one', order: 2 }],
  [WORKSHEET_LIFECYCLE_COMMANDS.tabColor, { subUnitId: 'one', value: '#112233' }],
  [COPY_WORKSHEET_COMMAND, { subUnitId: 'one', targetSheetId: 'copied' }],
  ['sheet.command.delete-sheet', { subUnitId: 'two' }],
]
for (const [commandId, input] of cases) {
  test(`${commandId} rejects a user changed by a before-command observer before it creates history`, t => {
    const { studio, unitId } = runtime(t), before = state(studio, unitId), after = []
    observe(t, studio, 'BeforeCommandExecute', event => {
      if (event.id === commandId) Object.defineProperty(studio, 'currentUserId', { configurable: true, value: 'peer' })
    })
    observe(t, studio, 'CommandExecuted', event => after.push(event.id))
    assert.throws(() => studio.executeCommandSync(commandId, { unitId, ...copy(input) }), /已更改/)
    assert.deepEqual(state(studio, unitId), before)
    assert.deepEqual(after, [])
  })
}

for (const change of ['params', 'history', 'content', 'replacement']) {
  test(`direct tab color commands reject before-command ${change} changes and keep the newer state`, t => {
    const { studio, office, book, unitId } = runtime(t), params = { unitId, subUnitId: 'one', value: '#112233' }
    let changed
    observe(t, studio, 'BeforeCommandExecute', event => {
      if (event.id !== WORKSHEET_LIFECYCLE_COMMANDS.tabColor) return
      if (change === 'params') params.subUnitId = 'two'
      if (change === 'history') studio.editor.history.clear(unitId)
      if (change === 'content') book.getSheetBySheetId('one').getRange('B1').setValue('Observer content')
      if (change === 'replacement') {
        office.disposeUnit(unitId)
        const replacement = model(unitId); replacement.sheets[0].cells['0:0'].value = 'Reopened'
        office.createWorkbook(replacement)
      }
      changed = state(studio, unitId)
    })
    assert.throws(() => studio.executeCommandSync(WORKSHEET_LIFECYCLE_COMMANDS.tabColor, params), /已更改/)
    assert.deepEqual(state(studio, unitId), changed)
    assert.equal(studio.getWorkbookModel(unitId).sheets[0].tabColor, undefined)
    assert.equal(studio.getWorkbookModel(unitId).sheets[1].tabColor, undefined)
    if (change === 'content') {
      assert.equal(book.getSheetBySheetId('one').getRange('B1').getValue(), 'Observer content')
      book.undo()
      assert.equal(book.getSheetBySheetId('one').getRange('B1').getValue(), null)
    }
  })
}

for (const commandId of [WORKSHEET_LIFECYCLE_COMMANDS.order, COPY_WORKSHEET_COMMAND, 'sheet.command.delete-sheet']) {
  test(`${commandId} keeps its implicit navigation target through a round trip to Docs`, t => {
    const { studio, unitId } = runtime(t), before = state(studio, unitId), input = copy(cases.find(item => item[0] === commandId)[1])
    observe(t, studio, 'BeforeCommandExecute', event => {
      if (event.id === commandId) { studio.activateDocument(studio.activeDocumentId); studio.activateWorkbook(unitId) }
    })
    assert.throws(() => studio.executeCommandSync(commandId, input), /已更改/)
    assert.deepEqual(state(studio, unitId), before)
  })
}

test('an explicit background lifecycle target permits unrelated global navigation and creates its first history once', t => {
  const { studio, unitId } = runtime(t)
  studio.createWorkbook(model('background-lifecycle'), false)
  observe(t, studio, 'BeforeCommandExecute', event => {
    if (event.id === WORKSHEET_LIFECYCLE_COMMANDS.tabColor) studio.activateDocument(studio.activeDocumentId)
  })
  assert.equal(studio.executeCommandSync(WORKSHEET_LIFECYCLE_COMMANDS.tabColor,
    { unitId: 'background-lifecycle', subUnitId: 'one', value: '#112233' }), true)
  assert.equal(studio.getWorkbookModel('background-lifecycle').sheets[0].tabColor, '#112233')
  assert.equal(studio.editor.history.units['background-lifecycle'].undo.length, 1)
  assert.equal(studio.getWorkbookRevision('background-lifecycle'), 1)
  assert.equal(studio.activeWorkbookId, unitId)
  assert.equal(studio.editor.state.activeKind, 'document')
})

test('a changed UI guard is preserved through the tab color command and does not consume redo', t => {
  const { studio, book, unitId } = runtime(t)
  book.getActiveSheet().getRange('B1').setValue('Undo this'); book.undo()
  const before = state(studio, unitId); let current = true
  const input = bindWorkbookCommandGuard({ unitId, subUnitId: 'one', value: '#112233' }, () => {
    if (!current) throw new Error('tab owner changed')
  })
  observe(t, studio, 'BeforeCommandExecute', event => { if (event.id === WORKSHEET_LIFECYCLE_COMMANDS.tabColor) current = false })
  assert.throws(() => studio.executeCommandSync(WORKSHEET_LIFECYCLE_COMMANDS.tabColor, input), /tab owner changed/)
  assert.deepEqual(state(studio, unitId), before)
})

test('renaming rejects parameters changed by the rename observer after preparing the original reference rewrite', t => {
  const { studio, unitId } = runtime(t), before = state(studio, unitId), input = { unitId, subUnitId: 'one', name: 'Renamed' }
  observe(t, studio, 'BeforeSheetNameChange', () => { input.name = 'Retargeted' })
  assert.throws(() => studio.executeCommandSync(WORKSHEET_LIFECYCLE_COMMANDS.rename, input), /已更改/)
  assert.deepEqual(state(studio, unitId), before)
})

for (const change of ['user', 'params']) {
  test(`worksheet order rejects a ${change} change during view preparation before publication`, t => {
    const { studio, unitId } = runtime(t), before = state(studio, unitId), input = { unitId, subUnitId: 'one', order: 2 }
    const commit = studio.commitWorkbook.bind(studio)
    studio.commitWorkbook = (id, label, update, options) => commit(id, label, update, { ...options,
      prepareView: candidate => {
        options.prepareView?.(candidate)
        if (change === 'user') Object.defineProperty(studio, 'currentUserId', { configurable: true, value: 'peer' })
        else input.order = 1
      },
    })
    assert.throws(() => studio.executeCommandSync(WORKSHEET_LIFECYCLE_COMMANDS.order, input), /已更改/)
    assert.deepEqual(state(studio, unitId), before)
  })
}

test('worksheet copy rechecks the user after a permission provider returns', t => {
  const { studio, unitId } = runtime(t), before = state(studio, unitId), assertCopy = studio.assertCanCopyContent.bind(studio)
  studio.assertCanCopyContent = id => { assertCopy(id); Object.defineProperty(studio, 'currentUserId', { configurable: true, value: 'peer' }) }
  assert.throws(() => studio.executeCommandSync(COPY_WORKSHEET_COMMAND, { unitId, subUnitId: 'one', targetSheetId: 'copied' }), /已更改/)
  assert.deepEqual(state(studio, unitId), before)
})

test('guarded tab color publication keeps one history item, undo/redo and saved state while cancellation keeps it unchanged', t => {
  const { studio, office, book, unitId } = runtime(t), before = state(studio, unitId)
  const registration = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === WORKSHEET_LIFECYCLE_COMMANDS.tabColor) event.cancel = true })
  assert.equal(studio.executeCommandSync(WORKSHEET_LIFECYCLE_COMMANDS.tabColor, { unitId, subUnitId: 'one', value: '#112233' }), false)
  registration.dispose(); assert.deepEqual(state(studio, unitId), before)
  assert.equal(studio.executeCommandSync(WORKSHEET_LIFECYCLE_COMMANDS.tabColor,
    bindWorkbookCommandGuard({ unitId, subUnitId: 'one', value: '#112233' }, () => {})), true)
  assert.equal(state(studio, unitId).undo, before.undo + 1)
  book.undo(); assert.equal(book.getActiveSheet().getTabColor(), undefined)
  book.redo(); assert.equal(book.getActiveSheet().getTabColor(), '#112233')
  const reopened = office.createWorkbook({ ...book.save(), id: 'lifecycle-guard-reopened' })
  assert.equal(reopened.getSheetBySheetId('one').getTabColor(), '#112233')
})

test('a stale explicit host keeps the false contract and unrelated commands are outside this capture', t => {
  const { studio, unitId } = runtime(t), before = state(studio, unitId)
  assert.equal(captureSheetLifecycleCommandTarget(studio, 'sheet.command.set-workbook-name', { unitId, name: 'Name' }), undefined)
  assert.equal(studio.executeCommandSync(WORKSHEET_LIFECYCLE_COMMANDS.order,
    { unitId, subUnitId: 'one', order: 2, host: { unitId, sheetId: 'two' } }), false)
  assert.deepEqual(state(studio, unitId), before)
})
