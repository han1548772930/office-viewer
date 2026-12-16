// Deferred drafts: execute during the final unified validation stage.
import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankWorkbook, createBlankSheet, createCell } from '../src/domain/model.ts'
import { createPivotTable, setPivotField, setPivotFieldSetting } from '../src/features/pivot/services/pivot-engine.ts'

const commandId = 'sheet.command.set-pivot-field'

function fixture() {
  const workbook = createBlankWorkbook(), source = workbook.sheets[0], host = createBlankSheet('Report')
  workbook.id = 'instance-book'; source.id = 'data'; source.name = 'Data'; host.id = 'report'
  workbook.sheets.push(host); workbook.activeSheetId = host.id
  const rows = [['Region', 'Amount', 'Date'], ['North', 10, '2026-01-01'], ['North', 20, '2026-01-02'], ['South', 30, '2026-01-03']]
  rows.forEach((row, index) => row.forEach((value, column) => {
    source.cells[`${index + 2}:${column + 3}`] = createCell(index + 2, column + 3, value)
  }))
  const report = createPivotTable(workbook, { unitId: workbook.id, subUnitId: source.id, sheetName: source.name,
    range: { startRow: 2, endRow: 5, startColumn: 3, endColumn: 5 } },
  { unitId: workbook.id, subUnitId: host.id, row: 12, col: 1 }, 'instance-report')
  setPivotField(workbook, report, 0, 'row'); setPivotField(workbook, report, 1, 'value')
  const first = report.fields.find(field => field.area === 'value').id
  setPivotField(workbook, report, 1, 'value', undefined, 'worksheet', null)
  const second = report.fields.find(field => field.area === 'value' && field.id !== first).id
  setPivotFieldSetting(workbook, report, second, { displayName: 'Amount average', subtotalType: 'average', format: '0.00' })
  const studio = new OfficeStudio({ workbook, currentUserId: 'local-user' })
  onTestFinished(() => studio.dispose())
  const book = FOffice.newAPI(studio).getActiveWorkbook()
  const model = () => studio.getWorkbookModel(workbook.id)
  const current = () => model().pivotTables.find(item => item.id === report.id)
  const params = extra => ({ unitId: workbook.id, hostSheetId: host.id, pivotTableId: report.id,
    fieldId: 1, area: 'value', index: 0, instanceId: second, ...extra })
  const state = () => ({ model: JSON.stringify(model()), revision: studio.getWorkbookRevision(workbook.id),
    undo: studio.editor.history.units[workbook.id].undo.length, redo: studio.editor.history.units[workbook.id].redo.length,
    generation: studio.editor.history.captureSavepoint(workbook.id).generation })
  return { studio, book, model, current, params, state, first, second, sourceId: source.id, hostId: host.id }
}
const values = f => f.current().fields.filter(field => field.area === 'value').sort((a, b) => a.position - b.position)

test('the actual command reorders the chosen measure, keeps its settings and publishes one undoable history entry', async () => {
  const f = fixture(), before = f.state(), source = JSON.stringify(f.model().sheets[0].cells), events = []
  f.studio.events.addEvent('BeforePivotTableChange', event => events.push(['before', event.commandId]))
  f.studio.events.addEvent('ContentChanged', () => events.push(['content']))
  f.studio.events.addEvent('CommandExecuted', event => events.push(['executed', event.id, event.params.instanceId]))
  assert.equal(await f.studio.executeCommand(commandId, f.params()), true)
  assert.deepEqual(values(f).map(field => field.id), [f.second, f.first])
  assert.equal(values(f)[0].aggregation, 'average'); assert.equal(values(f)[0].displayName, 'Amount average')
  assert.equal(values(f)[0].format, '0.00'); assert.equal(values(f)[1].aggregation, 'sum')
  assert.equal(f.state().revision, before.revision + 1); assert.equal(f.state().undo, before.undo + 1)
  assert.deepEqual(events, [['before', commandId], ['content'], ['executed', commandId, f.second]])
  assert.equal(JSON.stringify(f.model().sheets[0].cells), source)
  f.book.undo(); assert.deepEqual(values(f).map(field => field.id), [f.first, f.second])
  f.book.redo(); assert.deepEqual(values(f).map(field => field.id), [f.second, f.first])
  assert.equal(values(f)[0].aggregation, 'average'); assert.equal(values(f).length, 2)
})

test('moving one measure into the filter area preserves the other instance and the actual worksheet body', async () => {
  const f = fixture(), before = f.state(), source = JSON.stringify(f.model().sheets[0].cells)
  assert.equal(await f.studio.executeCommand(commandId, f.params({ area: 'filter' })), true)
  assert.deepEqual(values(f).map(field => field.id), [f.first]); assert.equal(values(f)[0].aggregation, 'sum')
  const moved = f.current().fields.find(field => field.id === f.second)
  assert.equal(moved.area, 'filter'); assert.equal(moved.aggregation, undefined)
  assert.equal(moved.sourceFieldId, values(f)[0].sourceFieldId); assert.equal(moved.displayName, 'Amount average')
  assert.equal(f.current().axisOutput.headerRows, 3)
  const { anchor } = f.current(), sheet = f.model().sheets.find(sheet => sheet.id === anchor.subUnitId)
  assert.equal(sheet.cells[`${anchor.row}:${anchor.col}`].metadata.pivotPageFieldId, f.second)
  assert.equal(sheet.cells[`${anchor.row + 3}:${anchor.col + 1}`].value, 30)
  assert.equal(JSON.stringify(f.model().sheets[0].cells), source); assert.equal(f.state().undo, before.undo + 1)
  f.book.undo(); assert.deepEqual(values(f).map(field => field.id), [f.first, f.second])
  assert.equal(f.current().fields.some(field => field.area === 'filter'), false)
})

test('a separate measure still creates a new instance through the same command', async () => {
  const f = fixture(), before = f.state(), original = values(f).map(field => field.id)
  assert.equal(await f.studio.executeCommand(commandId, f.params({ instanceId: undefined, separateInstance: true, index: 2 })), true)
  assert.deepEqual(values(f).slice(0, 2).map(field => field.id), original)
  assert.equal(values(f).length, 3); assert.ok(!original.includes(values(f)[2].id))
  assert.equal(values(f)[2].sourceFieldId, values(f)[0].sourceFieldId); assert.equal(f.state().undo, before.undo + 1)
})

test.each([null, '', ' ', 0, false, [], {}])('invalid instance ID %j cannot change any report or history', async instanceId => {
  const f = fixture(), before = f.state()
  await assert.rejects(() => f.studio.executeCommand(commandId, f.params({ instanceId })), /实例 ID/)
  assert.deepEqual(f.state(), before)
})

test.each([null, 0, 1, '', 'false', 'true', [], {}])('invalid creation flag %j is rejected independently of truthiness', async separateInstance => {
  const f = fixture(), before = f.state()
  await assert.rejects(() => f.studio.executeCommand(commandId, f.params({ separateInstance })), /布尔值/)
  assert.deepEqual(f.state(), before)
})

test.each(['missing', 'wrong-source', 'mutually-exclusive'])('%s cannot select or create a different field instance', async boundary => {
  const f = fixture(), before = f.state()
  const params = boundary === 'missing' ? f.params({ instanceId: 'deleted-instance' })
    : boundary === 'wrong-source' ? f.params({ fieldId: 0 }) : f.params({ separateInstance: true })
  await assert.rejects(() => f.studio.executeCommand(commandId, params))
  assert.deepEqual(f.state(), before)
})

test.each(['source-view', 'output-edit', 'expanded-output'])('%s permission refuses the selected instance without partial publication', async boundary => {
  const f = fixture(), sheet = f.model().sheets.find(sheet => sheet.id === (boundary === 'source-view' ? f.sourceId : f.hostId))
  const output = f.current().outputRange, range = boundary === 'source-view' ? f.current().source.range
    : boundary === 'output-edit' ? output : { startRow: output.endRow + 1, endRow: output.endRow + 2, startCol: output.startCol, endCol: output.endCol }
  sheet.rangeProtectionRules = [{ id: 'instance-permission', permissionId: 'instance-permission', description: '', ownerUserId: 'peer',
    allowedUserIds: [], editState: 'onlyMe', viewState: boundary === 'source-view' ? 'noOneElseCanView' : 'othersCanView', ranges: [structuredClone(range)] }]
  const before = f.state(), completed = []
  f.studio.events.addEvent('CommandExecuted', event => completed.push(event))
  await assert.rejects(() => f.studio.executeCommand(commandId, f.params(boundary === 'expanded-output' ? { area: 'filter' } : {})))
  assert.deepEqual(f.state(), before); assert.deepEqual(completed, [])
})

test.each(['BeforeCommandExecute', 'BeforePivotTableChange'])('%s cancellation preserves both instances and their output', async name => {
  const f = fixture(), before = f.state(), completed = []
  f.studio.events.addEvent(name, event => { event.cancel = true })
  f.studio.events.addEvent('CommandExecuted', event => completed.push(event))
  if (name === 'BeforeCommandExecute') assert.equal(await f.studio.executeCommand(commandId, f.params()), false)
  else await assert.rejects(() => f.studio.executeCommand(commandId, f.params()), /canceled/)
  assert.deepEqual(f.state(), before); assert.deepEqual(completed, [])
})

test.each(['instanceId', 'area', 'index', 'fieldId', 'pivotTableId'])('Before rewriting %s refuses the captured command target', async property => {
  const f = fixture(), before = f.state(), replacement = { instanceId: f.first, area: 'filter', index: 1, fieldId: 0, pivotTableId: 'another-report' }
  f.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === commandId) event.params[property] = replacement[property] })
  await assert.rejects(() => f.studio.executeCommand(commandId, f.params()), error => error.code === 'COMPUTE_STALE_RESULT')
  assert.deepEqual(f.state(), before)
})

test('a caller rewrite after handler cloning cannot redirect the field candidate', async () => {
  const f = fixture(), params = f.params()
  f.studio.events.addEvent('BeforePivotTableChange', () => { params.instanceId = f.first })
  assert.equal(await f.studio.executeCommand(commandId, params), true)
  assert.deepEqual(values(f).map(field => field.id), [f.second, f.first]); assert.equal(values(f).length, 2)
})

test('a real content edit during Before retains that edit and refuses the stale field candidate', async () => {
  const f = fixture(), ids = values(f).map(field => field.id), before = f.state()
  f.studio.events.addEvent('BeforePivotTableChange', () => f.book.getSheetBySheetId(f.sourceId).getRange('E4').setValue(999))
  await assert.rejects(() => f.studio.executeCommand(commandId, f.params()))
  assert.deepEqual(values(f).map(field => field.id), ids)
  assert.equal(f.model().sheets[0].cells['3:4'].value, 999); assert.equal(f.state().undo, before.undo + 1)
})

test('an unchanged chosen instance is an acknowledged command without a content revision', async () => {
  const f = fixture(), before = f.state(), events = []
  f.studio.events.addEvent('ContentChanged', () => events.push('content'))
  f.studio.events.addEvent('CommandExecuted', event => events.push(event.id))
  assert.equal(await f.studio.executeCommand(commandId, f.params({ index: 1 })), false)
  assert.deepEqual(f.state(), before); assert.deepEqual(events, [commandId])
})

test('a command lock refuses the operation before cancellable events', async () => {
  const f = fixture(), before = f.state(), events = []
  const lock = f.studio.acquireCommandLock([commandId], { id: 'instance-lock', message: 'Locked' }, { unitId: f.model().id })
  onTestFinished(() => lock.dispose())
  f.studio.events.addEvent('BeforeCommandExecute', event => events.push(event))
  await assert.rejects(() => f.studio.executeCommand(commandId, f.params()), error => error.code === 'COMMAND_DISABLED'
    && error.commandId === commandId && error.reasons.some(reason => reason.id === 'instance-lock'))
  assert.deepEqual(f.state(), before); assert.deepEqual(events, [])
})
