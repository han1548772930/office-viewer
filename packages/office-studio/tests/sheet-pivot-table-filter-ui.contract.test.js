// Deferred operation contracts; all runtime validation is in the final unified stage.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { sheetPivotTableUiInput, SHEET_PIVOT_TABLE_UI_COMMANDS as UI } from '../src/api/sheet-pivot-table-ui-commands.ts'
import { pivotTableFilterCells } from '../src/features/pivot/services/pivot-table-report-layout.ts'
import { pivotChartUIIds as ids, pivotChartUIWorkbook } from './fixtures/pivot-chart-ui-fixture.js'

function fixture(t, options = {}) {
  const root = new OfficeStudio({ workbook: pivotChartUIWorkbook(options), currentUserId: options.currentUserId ?? 'owner' })
  const studio = options.readOnly ? root.createWorkbenchContext(ids.unit, { readOnly: true }) : root
  t.onTestFinished(() => { if (studio !== root) studio.dispose(); root.dispose() })
  const book = FOffice.newAPI(studio).getActiveWorkbook(); book.setActiveSheet(ids.host)
  const report = studio.getWorkbookModel(ids.unit).pivotTables.find(report => report.id === ids.primary)
  const cell = pivotTableFilterCells(report).find(cell => cell.field.area === (options.page ? 'filter' : 'row'))
  const requests = [], registration = book.bindPivotTableUiHost({ id: 'filter-host', active: () => true, focused: () => true,
    open() { throw new Error('Filter operation must never open the settings sidebar') },
    openFilter(request) { request.assertCurrent(); requests.push(request); return true } })
  t.onTestFinished(() => registration.dispose())
  return { root, studio, book, report, cell, requests, registration,
    input: { row: cell.row, col: cell.col }, execute(input) { return book.executePivotTableUiCommand(UI.openFilter, input ?? this.input) } }
}
const state = f => ({ model: JSON.stringify(f.studio.getWorkbookModel(ids.unit)), revision: f.studio.getWorkbookRevision(ids.unit),
  selection: JSON.stringify(f.studio.getSelectionState(ids.unit, ids.host)), generation: f.studio.editor.history.captureSavepoint(ids.unit).generation })

for (const page of [false, true]) test(`${page ? 'page' : 'row'} coordinates resolve the actual field without an explicit report ID or content history`, async t => {
  const f = fixture(t, { page }), before = state(f)
  assert.equal(await f.execute(), true)
  assert.equal(f.requests.length, 1); assert.equal(f.requests[0].pivotTableId, ids.primary)
  assert.equal(f.requests[0].tableFieldId, f.cell.field.id); assert.equal(f.requests[0].row, f.cell.row); assert.equal(f.requests[0].col, f.cell.col)
  assert.deepEqual(state(f), before)
  assert.equal(await f.execute({ ...f.input, tableFieldId: 'wrong-field' }), false)
  assert.equal(await f.execute({ ...f.input, pivotTableId: 'missing' }), false)
})

test('data/member cells and old heading snapshots never open a filter at guessed coordinates', async t => {
  const f = fixture(t), initial = state(f)
  assert.equal(await f.execute({ row: f.report.outputRange.endRow, col: f.report.outputRange.endCol }), false)
  const cell = f.studio.getWorkbookModel(ids.unit).sheets.find(sheet => sheet.id === ids.host).cells[`${f.cell.row}:${f.cell.col}`]
  delete cell.metadata.pivotFilter; delete cell.metadata.pivotFieldId
  const old = state(f)
  assert.equal(await f.execute(), false); assert.equal(f.requests.length, 0)
  assert.deepEqual(state(f), old); assert.equal(old.revision, initial.revision)
})

for (const input of [{ row: 0 }, { col: 0 }, { row: -1, col: 0 }, { row: 0, col: 16_384 },
  { row: 1_048_576, col: 0 }, { row: 1.5, col: 0 }, { row: NaN, col: 0 }, { row: 0, col: Infinity },
  { row: 0, col: 0, tableFieldId: '' }, Object.create({ row: 0, col: 0 })]) test('invalid filter coordinates or nondata parameters are rejected', () => {
  assert.throws(() => sheetPivotTableUiInput(input), /参数|坐标|数据对象/)
})

test('Before cancellation and command locks refuse the UI operation and retain content history', async t => {
  const f = fixture(t), before = state(f)
  const listener = f.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === UI.openFilter) event.cancel = true })
  t.onTestFinished(() => listener.dispose())
  assert.equal(await f.execute(), false); assert.equal(f.requests.length, 0); assert.deepEqual(state(f), before)
  listener.dispose()
  const lock = f.studio.acquireCommandLock([UI.openFilter], { id: 'filter-draft', message: 'Filter locked' }, { unitId: ids.unit })
  t.onTestFinished(() => lock.dispose())
  await assert.rejects(f.execute(), /locked|禁用|锁定/); assert.equal(f.requests.length, 0); assert.deepEqual(state(f), before)
})

for (const change of ['params', 'selection', 'user', 'history', 'host', 'content']) test(`filter operation rejects ${change} reentry after Before`, async t => {
  const f = fixture(t), before = state(f), input = { ...f.input }
  const listener = f.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id !== UI.openFilter) return
    if (change === 'params') input.col++
    if (change === 'selection') f.book.getActiveSheet().getRange('B25').activate()
    if (change === 'user') Object.defineProperty(f.studio, 'currentUserId', { configurable: true, value: 'peer' })
    if (change === 'history') f.studio.editor.history.clear(ids.unit)
    if (change === 'host') f.registration.dispose()
    if (change === 'content') f.report.options.repeatRowLabels = !f.report.options.repeatRowLabels
  })
  t.onTestFinished(() => listener.dispose())
  await assert.rejects(f.execute(input), /更改|替换|释放/)
  assert.equal(f.requests.length, 0); assert.equal(f.studio.getWorkbookRevision(ids.unit), before.revision)
})

for (const options of [{ readOnly: true }, { protectedOutput: true, currentUserId: 'peer' },
  { hiddenSource: true, currentUserId: 'peer' }]) test('read-only and source/output permissions deny the actual filter operation', async t => {
  const f = fixture(t, options), before = state(f)
  assert.equal(await f.execute(), false); assert.equal(f.requests.length, 0); assert.deepEqual(state(f), before)
})
