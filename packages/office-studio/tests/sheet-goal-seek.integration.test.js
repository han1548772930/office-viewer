import assert from 'node:assert/strict'
import { beforeAll, afterAll, test } from 'vitest'
import { createServer } from 'vite'
import { nodeComputeWorkerOptions } from './fixtures/node-compute-worker.js'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { goalSeekCells } from '../src/features/sheet-workbench/sheet-goal-seek-model.ts'
import { sheetGoalSeekCommandInput } from '../src/api/sheet-goal-seek-commands.ts'

// Unrun: requires regenerated production WASM. No substitute numerical solver.
let vite, sdk, Client, FormulaService, workerOptions
beforeAll(async () => {
  workerOptions = await nodeComputeWorkerOptions()
  vite = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  sdk = await vite.ssrLoadModule('/packages/office-studio/src/index.ts')
  ;({ OfficeComputeClient: Client } = await vite.ssrLoadModule('/packages/office-studio/src/compute/client.ts'))
  ;({ FormulaRecalculationService: FormulaService } = await vite.ssrLoadModule('/packages/office-studio/src/features/formula/formula-recalculation-service.ts'))
}, 60_000)
afterAll(async () => { await vite?.close() })
function model() {
  const book = createBlankWorkbook(); book.calculationMode = 'manual'
  const sheet = book.sheets[0]
  sheet.cells = { '0:0': createCell(0, 0, 1), '0:1': { ...createCell(0, 1, 2), formula: '=A1*2' }, '0:2': { ...createCell(0, 2, 3), formula: '=B1+1' } }
  return book
}
function open(t) {
  const book = model(), client = new Client(workerOptions)
  const studio = new sdk.OfficeStudio({ workbook: book, computeClient: client, formulaServiceFactory: () => new FormulaService(workerOptions) })
  const api = sdk.FOffice.newAPI(studio), workbook = api.getActiveWorkbook()
  t.onTestFinished(() => { studio.dispose(); client.dispose() })
  return { book, studio, api, workbook }
}
test('production Worker/WASM solves, recalculates manual dependents, and commits once across undo/redo and public reopen', async t => {
  const { book, studio, api, workbook } = open(t), sheet = workbook.getActiveSheet()
  const result = await sheet.getRange('B1').goalSeek(10, 'A1')
  assert.equal(result.accepted, true); assert.equal(result.state.status, 'converged')
  assert.ok(Math.abs(sheet.getRange('A1').getValue() - 5) < 0.0001)
  assert.ok(Math.abs(sheet.getRange('C1').getValue() - 11) < 0.0001)
  assert.equal(studio.editor.history.units[book.id].undo.length, 1)
  workbook.undo(); assert.equal(sheet.getRange('A1').getValue(), 1); assert.equal(sheet.getRange('C1').getValue(), 3)
  workbook.redo(); assert.ok(Math.abs(sheet.getRange('A1').getValue() - 5) < 0.0001)
  const saved = workbook.save(), reopened = api.createWorkbook({ ...saved, id: 'goal-reopened' })
  assert.ok(Math.abs(reopened.getActiveSheet().getRange('C1').getValue() - 11) < 0.0001)
}, 60_000)
test('declining a real solution or cancelling in progress produces no author edit or history entry', async t => {
  const { book, studio, workbook } = open(t), sheet = workbook.getActiveSheet()
  const declined = await sheet.getRange('B1').goalSeek(10, 'A1', { accept: () => false })
  assert.equal(declined.accepted, false); assert.equal(sheet.getRange('A1').getValue(), 1)
  const controller = new AbortController()
  await assert.rejects(sheet.getRange('B1').goalSeek(10, 'A1', { signal: controller.signal, onProgress: () => controller.abort() }))
  assert.equal(studio.editor.history.units[book.id].undo.length, 0); assert.equal(sheet.getRange('A1').getValue(), 1)
}, 60_000)
test('revision changes during acceptance cannot publish the stale candidate', async t => {
  const { studio, workbook } = open(t), sheet = workbook.getActiveSheet()
  await assert.rejects(sheet.getRange('B1').goalSeek(10, 'A1', { accept: () => { sheet.getRange('A2').setValue(99); return true } }))
  assert.equal(sheet.getRange('A1').getValue(), 1); assert.equal(sheet.getRange('A2').getValue(), 99)
  assert.equal(studio.editor.history.units[workbook.getId()].undo.length, 1)
}, 60_000)
test('read/edit protection and BeforeCommandExecute cancellation reject before starting numerical work', async t => {
  for (const denyView of [false, true]) {
    const book = model(), sheet = book.sheets[0], client = new Client(workerOptions)
    sheet.rangeProtectionRules = [{ id: 'locked', permissionId: 'locked', ownerUserId: 'remote', allowedUserIds: [], editState: 'onlyMe',
      viewState: denyView ? 'noOneElseCanView' : 'othersCanView', ranges: [{ startRow: 0, endRow: 0, startCol: denyView ? 1 : 0, endCol: denyView ? 1 : 0 }] }]
    let submissions = 0
    client.submit = () => { submissions++; throw new Error('must reject before submitting') }
    const studio = new sdk.OfficeStudio({ workbook: book, computeClient: client }), api = sdk.FOffice.newAPI(studio)
    t.onTestFinished(() => { studio.dispose(); client.dispose() })
    await assert.rejects(api.getActiveWorkbook().getActiveSheet().getRange('B1').goalSeek(10, 'A1'))
    assert.equal(submissions, 0); assert.equal(studio.editor.history.units[book.id].undo.length, 0)
  }
  const { book, studio, api, workbook } = open(t)
  const listener = api.addEvent(api.Event.BeforeCommandExecute, event => { if (event.id === sdk.SHEET_GOAL_SEEK_COMMAND) event.cancel = true })
  t.onTestFinished(() => listener.dispose())
  assert.equal(await workbook.getActiveSheet().getRange('B1').goalSeek(10, 'A1'), false)
  assert.equal(studio.editor.history.units[book.id].undo.length, 0)
})
test('command parameter accessors, nonnumeric inputs and partial merged/spill writes fail before solving', () => {
  const book = model(), sheet = book.sheets[0], input = { unitId: book.id, formulaCell: { sheetId: sheet.id, row: 0, column: 1 },
    changingCell: { sheetId: sheet.id, row: 0, column: 0 }, targetValue: 10 }
  let calls = 0
  assert.throws(() => sheetGoalSeekCommandInput({ ...input, get tolerance() { calls++; return 0.1 } })); assert.equal(calls, 0)
  assert.throws(() => sheetGoalSeekCommandInput({ ...input, changingCell: { ...input.changingCell, get row() { calls++; return 0 } } })); assert.equal(calls, 0)
  for (const patch of [{ tolerance: null }, { targetValue: NaN }, { maxIterations: 0 }, { maxIterations: 10001 }]) assert.throws(() => sheetGoalSeekCommandInput({ ...input, ...patch }))
  const options = { ...input, tolerance: 0.0001, maxIterations: 100 }; delete options.unitId
  sheet.cells['0:0'].value = 'text'; assert.throws(() => goalSeekCells(book, options))
  sheet.cells['0:0'].value = 1
  // A normal multi-row spill child is rejected even though its cached value is numeric.
  sheet.cells['1:1'] = { ...createCell(1, 1, 4), metadata: { formulaSpillOwner: { version: 1, sheetId: sheet.id, row: 0, column: 1, rowOffset: 1, columnOffset: 0 } } }
  assert.throws(() => goalSeekCells(book, { ...options, changingCell: { sheetId: sheet.id, row: 1, column: 1 } }))
  sheet.mergedRanges = [{ startRow: 1, endRow: 1, startCol: 0, endCol: 1 }]
  assert.throws(() => goalSeekCells(book, { ...options, changingCell: { sheetId: sheet.id, row: 1, column: 1 } }))
})
test('production Worker accepts existing text-to-columns and remove-duplicates domains and result metrics', async t => {
  const client = new Client(workerOptions); t.onTestFinished(() => client.dispose())
  const context = { documentId: 'entry-book', modelRevision: 0, ownership: 'transfer' }
  const split = await client.submit({ kind: 'textToColumns', text: new Uint32Array([97, 44, 98]), offsets: new Uint32Array([0, 3]),
    params: { sourceRows: 1, textUnits: 3, delimiters: [44], qualifier: 34, collapse: false, maxColumns: 8, maxOutputCells: 4 } }, context).promise
  assert.equal(split.output.kind, 'textToColumns'); assert.deepEqual([...split.output.text], [97, 98]); assert.equal(split.metrics.transport.structuredResultMessages, 1)
  const duplicate = await client.submit({ kind: 'removeDuplicates', keys: new Uint32Array([0, 1, 0]), params: { rowCount: 3, columnCount: 1 } }, context).promise
  assert.deepEqual([...duplicate.output.indices], [0, 1]); assert.equal(duplicate.metrics.transport.structuredResultMessages, 1)
}, 60_000)
