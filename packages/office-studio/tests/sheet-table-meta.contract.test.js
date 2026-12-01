import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { normalizeSheetTableMeta } from '../src/features/sheet-tables/sheet-table-meta.ts'
import { sheetTableInfo } from '../src/features/sheet-tables/sheet-table-public-api.ts'
import { normalizeWorkbook } from '../src/parser/workbookNormalizer.ts'

// Deferred contracts; no API, business module or server is executed here.
const metadata = () => ({ title: 'A <&> 😀', count: 0, enabled: false, nullable: null, records: [{ id: 'stable', values: [1, '1', true] }] })
const table = () => ({ id: 'meta-table', name: 'Orders', sheetIndex: 0,
  range: { startRow: 0, endRow: 3, startCol: 0, endCol: 1 }, columns: [{ id: 'a', name: 'A' }, { id: 'b', name: 'B' }],
  showHeaderRow: true, showTotalsRow: false, styleName: 'table-default-0', meta: metadata() })
const envelope = () => ({ format: 'xlsx', fileName: 'meta.xlsx', parserVersion: 'draft',
  payload: { data: { sheets: [{ name: 'Data', cells: [] }], tables: [table()] } } })

test('table metadata is independent finite JSON and public info returns a detached copy', () => {
  const raw = metadata(), result = normalizeSheetTableMeta(raw)
  result.records[0].values.push(2); assert.equal(raw.records[0].values.length, 3)
  const model = table(), info = sheetTableInfo({ ...model, sheetId: 'data' }, 'book')
  assert.deepEqual(info.meta, model.meta); info.meta.records[0].id = 'different'; assert.equal(model.meta.records[0].id, 'stable')
  assert.deepEqual(sheetTableInfo({ ...model, meta: undefined, sheetId: 'data' }, 'book').meta, {})
})

test('metadata rejects values JSON cloning would otherwise erase or change', () => {
  const cycle = {}; cycle.self = cycle
  const symbol = { [Symbol('hidden')]: 1 }
  for (const value of [null, [], new Date(), { number: NaN }, { number: Infinity }, { number: 1n }, { value: undefined }, { list: Array(1) }, cycle,
    { text: '\ud800' }, symbol, { child: Object.create({ hidden: true }) }]) {
    assert.throws(() => normalizeSheetTableMeta(value), /TABLE_META_INVALID/)
  }
})

test('metadata has the shared byte, depth and node budgets without truncating valid source', () => {
  assert.throws(() => normalizeSheetTableMeta({ text: 'x'.repeat(1024 * 1024) }), /TABLE_META_LIMIT/)
  let deep = 1; for (let level = 0; level < 35; level++) deep = { child: deep }
  assert.throws(() => normalizeSheetTableMeta({ deep }), /TABLE_META_LIMIT/)
  assert.throws(() => normalizeSheetTableMeta({ list: Array.from({ length: 100_001 }, () => 0) }), /TABLE_META/)
  assert.deepEqual(normalizeSheetTableMeta({ text: 'x'.repeat(64 * 1024) }), { text: 'x'.repeat(64 * 1024) })
})

test('parser normalization preserves table metadata separately from columns and detaches all nested values', () => {
  const source = envelope(), model = normalizeWorkbook(source)
  assert.deepEqual(model.tables[0].meta, metadata()); assert.equal(model.tables[0].columns[0].publicSource, undefined)
  model.tables[0].meta.records[0].id = 'changed'; assert.equal(source.payload.data.tables[0].meta.records[0].id, 'stable')
  source.payload.data.tables[0].meta = null; assert.throws(() => normalizeWorkbook(source), /TABLE_META/)
})

let server, module
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  module = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })

test('the real creation command includes metadata in one guarded history transaction and both snapshot forms reopen it', t => {
  const model = createBlankWorkbook(); model.id = 'meta-command'
  const studio = new module.OfficeStudio({ workbook: model }); t.onTestFinished(() => studio.dispose())
  const api = module.FOffice.newAPI(studio), book = api.getActiveWorkbook(), raw = metadata()
  const initial = studio.editor.history.units[book.getId()].undo.length
  studio.executeCommandSync(module.SHEET_TABLE_COMMANDS.add, { unitId: book.getId(), sheetId: model.sheets[0].id,
    id: 'meta-table', name: 'Orders', range: 'A1:B4', meta: raw })
  assert.deepEqual(book.getTableInfoByName('Orders').meta, raw)
  raw.records[0].id = 'caller-change'; assert.equal(book.getTableInfo('meta-table').meta.records[0].id, 'stable')
  assert.equal(studio.editor.history.units[book.getId()].undo.length, initial + 1)
  book.undo(); assert.equal(book.getTableInfo('meta-table'), undefined)
  book.redo(); assert.deepEqual(book.getTableInfo('meta-table').meta, metadata())
  const internal = api.createWorkbook({ ...book.save(), id: 'meta-internal' })
  const publicBook = api.createWorkbook({ ...book.getSnapshot(), id: 'meta-public' })
  assert.deepEqual(internal.getTableInfo('meta-table').meta, metadata()); assert.deepEqual(publicBook.getTableInfo('meta-table').meta, metadata())
})

test('invalid restored metadata is rejected before internal or public input JSON cloning loses source values', t => {
  const studio = new module.OfficeStudio({ workbook: createBlankWorkbook() }); t.onTestFinished(() => studio.dispose())
  const api = module.FOffice.newAPI(studio), model = createBlankWorkbook(); model.tables = [{ ...table(), sheetId: model.sheets[0].id, meta: { lost: undefined } }]
  assert.throws(() => api.createWorkbook(model), /TABLE_META/)
  assert.throws(() => api.createWorkbook({ id: 'raw-meta-invalid', sheets: model.sheets, tables: model.tables }), /TABLE_META/)
})

test('BeforeCommand metadata mutation and invalid source refuse creation without any table or history entry', t => {
  const model = createBlankWorkbook(); model.id = 'meta-guard'
  const studio = new module.OfficeStudio({ workbook: model }); t.onTestFinished(() => studio.dispose())
  const api = module.FOffice.newAPI(studio), book = api.getActiveWorkbook(), before = cloneModel(studio.getWorkbookModel(book.getId()))
  const initial = studio.editor.history.units[book.getId()].undo.length
  const params = { unitId: book.getId(), sheetId: model.sheets[0].id, id: 'meta-table', name: 'Orders', range: 'A1:B4', meta: metadata() }
  const listener = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === module.SHEET_TABLE_COMMANDS.add) event.params.meta.title = 'changed' })
  try { assert.throws(() => studio.executeCommandSync(module.SHEET_TABLE_COMMANDS.add, params), /参数|改变|更改/) } finally { listener.dispose() }
  assert.throws(() => studio.executeCommandSync(module.SHEET_TABLE_COMMANDS.add, { ...params, meta: { number: NaN } }), /TABLE_META/)
  assert.deepEqual(studio.getWorkbookModel(book.getId()), before); assert.equal(studio.editor.history.units[book.getId()].undo.length, initial)
})
