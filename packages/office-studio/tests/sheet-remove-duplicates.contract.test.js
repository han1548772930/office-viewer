import assert from 'node:assert/strict'
import { afterAll, beforeAll, test, vi } from 'vitest'
import { createServer } from 'vite'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { sheetRemoveDuplicatesScope, sheetDuplicateDisplayText, planSheetRemoveDuplicates, applySheetRemoveDuplicates } from '../src/features/sheet-workbench/sheet-remove-duplicates.ts'
import { sheetRemoveDuplicatesCommandInput } from '../src/api/sheet-remove-duplicates-commands.ts'

// Unrun model/Facade drafts; transport fixtures return explicit expected row selections.
let vite, sdk, Client
beforeAll(async () => {
  vite = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  sdk = await vite.ssrLoadModule('/packages/office-studio/src/index.ts')
  ;({ OfficeComputeClient: Client } = await vite.ssrLoadModule('/packages/office-studio/src/compute/client.ts'))
}, 60_000)
afterAll(async () => { await vite?.close() })
const range = { startRow: 0, endRow: 3, startCol: 0, endCol: 1 }
function model() {
  const book = createBlankWorkbook(); book.calculationMode = 'manual'
  const sheet = book.sheets[0]
  for (const [row, values] of [['Key', 'Value'], ['a', 10], ['a', 20], ['b', 30]].entries()) {
    values.forEach((value, col) => { sheet.cells[`${row}:${col}`] = createCell(row, col, value) })
  }
  sheet.cells['3:2'] = createCell(3, 2, 'outside'); sheet.cells['4:0'] = createCell(4, 0, 'below')
  return book
}
function resultClient(indices, beforeReturn = () => {}) {
  return { memoryBudgetBytes: 256 * 1024 * 1024, submit: (_task, context) => { beforeReturn(_task, context); return {
    promise: Promise.resolve({ documentId: context.documentId, modelRevision: context.modelRevision,
      output: { kind: 'removeDuplicates', indices: new Uint32Array(indices) } }),
  } } }
}
test('display text honors format/date system, raw strings, case and literal object-key names', async () => {
  const book = model(), sheet = book.sheets[0]
  sheet.cells['1:0'].value = .125; sheet.cells['1:0'].style.numberFormat = '0%'
  sheet.cells['2:0'].value = '13%'; sheet.cells['3:0'].value = '__proto__'
  assert.equal(sheetDuplicateDisplayText(book, sheet, 1, 0, 'en-US'), '13%')
  const scope = sheetRemoveDuplicatesScope(book, sheet, range, { hasHeader: true, columns: [0] })
  let keys
  const plan = await planSheetRemoveDuplicates(book, sheet, scope, { unitId: book.id, revision: 0, access: {}, locale: 'en-US',
    client: resultClient([0, 2], task => { keys = [...task.keys] }) })
  assert.deepEqual(keys, [0, 0, 1]); assert.equal(plan.removedCount, 1)
  assert.equal(sheet.cells['2:0'].value, '13%')
})
test('stable row compaction carries formula/rich text/style and clears only the selected tail', async () => {
  const book = model(), sheet = book.sheets[0]
  sheet.cells['3:1'].formula = '=A4+$C$1'; sheet.cells['3:1'].hyperlink = 'https://example.test/'
  sheet.cells['3:1'].style.font.bold = true
  const scope = sheetRemoveDuplicatesScope(book, sheet, range, { hasHeader: true, columns: [0] })
  const plan = await planSheetRemoveDuplicates(book, sheet, scope, { unitId: book.id, revision: 0, access: {}, client: resultClient([0, 2]) })
  applySheetRemoveDuplicates(book, sheet.id, plan, 'local-user')
  assert.equal(sheet.cells['0:0'].value, 'Key'); assert.equal(sheet.cells['2:0'].value, 'b')
  assert.equal(sheet.cells['2:1'].formula, '=A3+$C$1'); assert.equal(sheet.cells['2:1'].style.font.bold, true)
  assert.equal(sheet.cells['2:1'].hyperlink, 'https://example.test/'); assert.equal(sheet.cells['3:1'], undefined)
  assert.equal(sheet.cells['3:2'].value, 'outside'); assert.equal(sheet.cells['4:0'].value, 'below')
})
test('table scope excludes headers/totals and moves its footer while shrinking the model', async () => {
  const book = model(), sheet = book.sheets[0]
  book.tables = [{ id: 't', name: 'Table1', sheetId: sheet.id, range: { ...range, endRow: 4 }, columns: [{ id: 'key', name: 'Key' }, { id: 'value', name: 'Value' }],
    showHeaderRow: true, showTotalsRow: true, styleName: 'table-default-0' }]
  sheet.cells['4:1'] = createCell(4, 1, 60); sheet.cells['4:1'].formula = '=SUM(B2:B4)'
  const scope = sheetRemoveDuplicatesScope(book, sheet, { startRow: 2, endRow: 2, startCol: 1, endCol: 1 }, { columns: [0] })
  assert.deepEqual(scope.data, { ...range, startRow: 1 })
  const plan = await planSheetRemoveDuplicates(book, sheet, scope, { unitId: book.id, revision: 0, access: {}, client: resultClient([0, 2]) })
  applySheetRemoveDuplicates(book, sheet.id, plan, 'local-user')
  assert.equal(book.tables[0].range.endRow, 3); assert.equal(sheet.cells['3:1'].formula, '=SUM(B2:B3)')
  assert.equal(sheet.cells['4:1'], undefined); assert.equal(sheet.cells['3:2'].value, 'outside')
})
test('resource ranges preserve outside membership and compact retained cells', async () => {
  const book = model(), sheet = book.sheets[0]
  sheet.dataValidations = [{ id: 'v', type: 'list', formula1: 'a,b', ranges: [{ ...range, startRow: 1, endCol: 2 }] }]
  sheet.rangeThemeRules = [{ id: 'theme', themeName: 'custom', range: { ...range, startRow: 1 } }]
  const scope = sheetRemoveDuplicatesScope(book, sheet, range, { hasHeader: true, columns: [0] })
  const plan = await planSheetRemoveDuplicates(book, sheet, scope, { unitId: book.id, revision: 0, access: {}, client: resultClient([0, 2]) })
  applySheetRemoveDuplicates(book, sheet.id, plan, 'local-user')
  const membership = (ranges, row, col) => ranges.some(r => row >= r.startRow && row <= r.endRow && col >= r.startCol && col <= r.endCol)
  assert.equal(membership(sheet.dataValidations[0].ranges, 3, 2), true)
  assert.equal(membership(sheet.dataValidations[0].ranges, 3, 1), false)
  assert.equal(membership(sheet.dataValidations[0].ranges, 2, 1), true)
  assert.ok(sheet.rangeThemeRules.every(rule => rule.range.endRow <= 2))
})
test('cancellation and permission revocation after compute never mutate author cells', async () => {
  for (const abort of [true, false]) {
    const book = model(), sheet = book.sheets[0], before = structuredClone(book), controller = new AbortController()
    let current = true
    const scope = sheetRemoveDuplicatesScope(book, sheet, range, { columns: [0], hasHeader: true })
    await assert.rejects(() => planSheetRemoveDuplicates(book, sheet, scope, { unitId: book.id, revision: 0, signal: controller.signal,
      client: resultClient([0, 2], () => { if (abort) controller.abort(); else current = false }),
      access: { assertCurrent: () => { if (!current) throw new Error('owner changed') } } }))
    assert.deepEqual(book, before)
  }
})
test('command DTO rejects accessors, repeated columns and disagreeing coordinates before reading values', () => {
  let calls = 0
  assert.throws(() => sheetRemoveDuplicatesCommandInput({ range, get columns() { calls++; return [0] } }))
  assert.equal(calls, 0)
  const columns = [0]
  Object.defineProperty(columns, 'extra', { enumerable: true, get() { calls++; return 1 } })
  assert.throws(() => sheetRemoveDuplicatesCommandInput({ range, columns }))
  assert.equal(calls, 0)
  for (const input of [{ range, columns: [] }, { range, columns: [0, 0] }, { range: { ...range, startColumn: 2 } }, { range, hasHeader: 1 }]) {
    assert.throws(() => sheetRemoveDuplicatesCommandInput(input))
  }
})

test('one deadline covers host preparation and does not reset when compute returns', async () => {
  let now = 0, submissions = 0
  const clock = vi.spyOn(performance, 'now').mockImplementation(() => now)
  try {
    const book = model(), sheet = book.sheets[0], before = structuredClone(book)
    const scope = sheetRemoveDuplicatesScope(book, sheet, range, { columns: [0], hasHeader: true })
    await assert.rejects(() => planSheetRemoveDuplicates(book, sheet, scope, { unitId: book.id, revision: 0, timeoutMs: 100,
      client: resultClient([0, 2], () => { submissions++ }), access: { assertReadable: () => { now = 101 } } }),
      error => error.code === 'COMPUTE_TIMEOUT')
    assert.equal(submissions, 0)
    now = 0
    await assert.rejects(() => planSheetRemoveDuplicates(book, sheet, scope, { unitId: book.id, revision: 0, timeoutMs: 100,
      client: resultClient([0, 2], (_task, context) => { submissions++; assert.equal(context.timeoutMs, 75); now = 101 }),
      access: { assertReadable: () => { now = 25 } } }), error => error.code === 'COMPUTE_TIMEOUT')
    assert.equal(submissions, 1); assert.deepEqual(book, before)
  } finally { clock.mockRestore() }
})
test('Facade enters one history record, undo/redo and public snapshot reopen preserve the result', async t => {
  const book = model(), client = new Client()
  client.submit = resultClient([0, 2]).submit
  const studio = new sdk.OfficeStudio({ workbook: book, computeClient: client }), api = sdk.FOffice.newAPI(studio), workbook = api.getActiveWorkbook()
  t.onTestFinished(() => { studio.dispose(); client.dispose() })
  const result = await workbook.getActiveSheet().getRange('A1:B4').removeDuplicates({ hasHeader: true, columns: [0] })
  assert.equal(result.removedCount, 1); assert.equal(result.remainingCount, 2)
  assert.equal(studio.editor.history.units[book.id].undo.length, 1)
  assert.equal(workbook.getActiveSheet().getRange('A3').getValue(), 'b')
  workbook.undo(); assert.equal(workbook.getActiveSheet().getRange('A3').getValue(), 'a')
  workbook.redo(); assert.equal(workbook.getActiveSheet().getRange('A3').getValue(), 'b')
  const saved = workbook.save(), reopened = api.createWorkbook({ ...saved, id: 'dedup-reopened' })
  assert.equal(reopened.getActiveSheet().getRange('A3').getValue(), 'b')
  assert.equal(reopened.getActiveSheet().getRange('C4').getValue(), 'outside')
})
test('BeforeCommandExecute cancellation and callback replacement leave no partial history', async t => {
  const book = model(), client = new Client(), studio = new sdk.OfficeStudio({ workbook: book, computeClient: client })
  const api = sdk.FOffice.newAPI(studio), workbook = api.getActiveWorkbook()
  client.submit = resultClient([0, 2]).submit
  const cancel = api.addEvent(api.Event.BeforeCommandExecute, event => { if (event.id === sdk.SHEET_REMOVE_DUPLICATES_COMMAND) event.cancel = true })
  t.onTestFinished(() => { cancel.dispose(); studio.dispose(); client.dispose() })
  const result = await workbook.getActiveSheet().getRange('A1:B4').removeDuplicates({ hasHeader: true, columns: [0] })
  assert.equal(result, false); assert.equal(studio.editor.history.units[book.id].undo.length, 0)
  assert.equal(workbook.getActiveSheet().getRange('A3').getValue(), 'a')
})
