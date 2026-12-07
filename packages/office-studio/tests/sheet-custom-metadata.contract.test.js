import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankSheet, createCell } from '../src/domain/model.ts'
import { normalizeSheetCustomMetadata, sheetCustomMetadata, sheetAxisCustomMetadata, sheetCellCustomMetadata, sheetRangeCustomMetadata,
  applySheetCustomMetadata, applySheetAxisCustomMetadata, applySheetRangeCustomMetadata, sheetPublicAxisCustomMetadata, assertWorkbookSheetCustomMetadata } from '../src/features/sheet-workbench/sheet-custom-metadata.ts'
import { normalizeSheetPublicAxisData, transformSheetPublicAxisSources } from '../src/features/sheet-workbench/sheet-public-axis.ts'
import { sheetRangeIsBlank, sheetStoredDataRange } from '../src/features/sheet-workbench/sheet-data-region.ts'
import { clearSpreadsheetCellContent } from '../src/features/sheet-workbench/sheet-clear-command.ts'
import { createSheetClipboardPastedCell } from '../src/features/sheet-workbench/sheet-clipboard-cell.ts'
import { applyCellValue, cellFromApi, ensureWorkbookId, workbookFromInput } from '../src/api/model-utils.ts'
import { SHEET_CUSTOM_METADATA_COMMANDS as commands, sheetCustomMetadataCommandInput } from '../src/api/sheet-custom-metadata-commands.ts'
import { toExcelCellView, applyExcelCellView } from '../src/services/excelViewAdapter.ts'
import { editSheetCellText } from '../src/features/sheet-workbench/sheet-cell-edit.ts'

// Deferred model/API drafts. No browser, Office or performance acceptance is inferred from these assertions.
let server, sdk
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  sdk = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
}, 60_000)
afterAll(async () => { await server?.close() })
const range = (startRow, startCol, endRow = startRow, endCol = startCol) => ({ startRow, startCol, endRow, endCol })
const sheet = () => ({ ...createBlankSheet('Custom'), rowCount: 20, columnCount: 8 })
const copy = value => structuredClone(value)
function runtime(t, workbook) {
  const model = workbook ?? sdk.createBlankWorkbook(); model.id ??= 'custom-metadata-api'; model.calculationMode = 'manual'
  if (!workbook) { model.sheets[0].rowCount = 20; model.sheets[0].columnCount = 8 }
  const studio = new sdk.OfficeStudio({ workbook: model, currentUserId: 'owner', permissionAdminUserId: 'owner' })
  t.onTestFinished(() => studio.dispose())
  const api = sdk.FOffice.newAPI(studio), book = api.getActiveWorkbook(), first = book.getActiveSheet()
  return { studio, api, book, first, depth: () => studio.editor.history.units[book.getId()]?.undo.length ?? 0 }
}

test('custom metadata detaches nested JSON values, preserves null and special keys and canonicalizes key ordering', () => {
  const special = JSON.parse('{"__proto__":{"safe":true},"constructor":{"id":"custom"},"z":[0,false,null,""],"a":{"nested":[]}}')
  const before = copy(special), normalized = normalizeSheetCustomMetadata(special)
  assert.deepEqual(normalized, special)
  assert.deepEqual(Object.keys(normalized), ['__proto__', 'a', 'constructor', 'z'])
  normalized.a.nested.push('changed'); normalized.__proto__.safe = false
  assert.deepEqual(special, before)
  assert.equal(Object.prototype.safe, undefined)
  assert.equal(normalizeSheetCustomMetadata(null), null)
  assert.equal(normalizeSheetCustomMetadata(undefined), undefined)
  assert.deepEqual(normalizeSheetCustomMetadata(Object.assign(Object.create(null), { safe: true })), { safe: true })
  assert.equal(Object.is(normalizeSheetCustomMetadata({ zero: -0 }).zero, 0), true)
})

test('custom metadata rejects lossy values, cycles, hidden properties, symbols and executable getters without invoking them', () => {
  const cycle = {}; cycle.self = cycle
  const accessor = {}; let reads = 0
  Object.defineProperty(accessor, 'value', { enumerable: true, get() { reads++; return 1 } })
  const hidden = {}; Object.defineProperty(hidden, 'value', { value: 1 })
  const symbol = { [Symbol('opaque')]: true }, sparse = new Array(2), embellished = [1]; embellished.extra = 2
  const invalid = [1, false, 'string', [], { missing: undefined }, { bad: Infinity }, { bad: NaN }, { big: 1n }, { run() {} },
    new Date(), new Map(), new Set(), new Uint8Array([1]), { nested: new Date() }, cycle, accessor, hidden, symbol, { sparse }, { embellished }]
  for (const value of invalid) assert.throws(() => normalizeSheetCustomMetadata(value), /CUSTOM_METADATA_INVALID/)
  assert.equal(reads, 0)
  const shared = { id: 'shared-but-acyclic' }
  assert.deepEqual(normalizeSheetCustomMetadata({ a: shared, b: shared }), { a: shared, b: shared })
})

test('sheet and axis metadata replacement keeps unrelated sources, distinguishes null from deletion and avoids equivalent writes', () => {
  const source = sheet(); source.metadata = { preserved: { raw: true }, publicAxisData: { rowData: { 3: { h: 42, custom: { old: 1 }, opaque: true } }, columnData: { 1: { w: 60 } } } }
  const input = { z: 2, a: [1, null] }
  assert.equal(applySheetCustomMetadata(source, input), true)
  input.a.push(3)
  assert.deepEqual(sheetCustomMetadata(source), { a: [1, null], z: 2 })
  assert.equal(applySheetCustomMetadata(source, { a: [1, null], z: 2 }), false)
  assert.equal(applySheetCustomMetadata(source, null), true); assert.equal(sheetCustomMetadata(source), null)
  assert.equal(applySheetCustomMetadata(source, undefined), true); assert.equal(sheetCustomMetadata(source), undefined)
  assert.equal(applySheetAxisCustomMetadata(source, 'row', { 3: { active: true }, 7: null }), true)
  assert.deepEqual(source.metadata.publicAxisData.rowData[3], { h: 42, opaque: true, custom: { active: true } })
  assert.equal(sheetAxisCustomMetadata(source, 'row', 7), null)
  assert.equal(sheetAxisCustomMetadata(source, 'column', 1), undefined)
  const returned = sheetAxisCustomMetadata(source, 'row', 3); returned.active = false
  assert.equal(sheetAxisCustomMetadata(source, 'row', 3).active, true)
  assert.equal(applySheetAxisCustomMetadata(source, 'row', { 3: undefined, 7: undefined }), true)
  assert.deepEqual(source.metadata.publicAxisData.rowData[3], { h: 42, opaque: true })
  assert.equal(source.metadata.publicAxisData.rowData[7], undefined)
  assert.deepEqual(source.metadata.preserved, { raw: true })
})

test('range metadata broadcast and matrices preserve values, formulas, styles, rich text and independent per-cell ownership', () => {
  const source = sheet(), original = createCell(1, 1, 'cached')
  original.formula = '=1'; original.metadata = { preserved: { native: true }, publicBody: {} }; original.richText = [{ text: 'cached' }]
  source.cells['1:1'] = original
  const before = copy(original), data = { id: 'broadcast', nested: { count: 1 } }
  assert.equal(applySheetRangeCustomMetadata(source, range(1, 1, 2, 2), { custom: data }), true)
  data.nested.count = 2
  const cell = source.cells['1:1'], stripped = copy(cell); delete stripped.metadata.publicCustomMetadata
  assert.deepEqual(stripped, before)
  assert.equal(cell.metadata.publicCustomMetadata.nested.count, 1)
  assert.notEqual(source.cells['1:1'].metadata.publicCustomMetadata, source.cells['2:2'].metadata.publicCustomMetadata)
  const values = sheetRangeCustomMetadata(source, range(1, 1, 2, 2)); values[0][0].nested.count = 7
  assert.equal(sheetCellCustomMetadata(source, 1, 1).nested.count, 1)
  assert.equal(applySheetRangeCustomMetadata(source, range(1, 1, 2, 2), { custom: { nested: { count: 1 }, id: 'broadcast' } }), false)
  assert.equal(applySheetRangeCustomMetadata(source, range(1, 1, 2, 2), [[{ custom: { slot: 1 } }, { custom: null }], [{ custom: {} }, { custom: { slot: 4 } }]]), true)
  assert.deepEqual(sheetRangeCustomMetadata(source, range(1, 1, 2, 2)), [[{ slot: 1 }, null], [{}, { slot: 4 }]])
  assert.equal(sheetCellCustomMetadata(source, 0, 0), null)
})

test('metadata-only cells stay content blank but count toward stored extents and survive content clearing', () => {
  const source = sheet()
  applySheetRangeCustomMetadata(source, range(6, 3), { custom: { external: 'id' } })
  assert.equal(sheetRangeIsBlank(source, range(6, 3)), true)
  assert.deepEqual(sheetStoredDataRange(source), range(6, 3))
  source.cells['6:3'] = clearSpreadsheetCellContent(source.cells['6:3'])
  assert.deepEqual(sheetCellCustomMetadata(source, 6, 3), { external: 'id' })
})

test('invalid range matrices and axis mappings fail atomically before any custom field changes', () => {
  const source = sheet(); source.cells['0:0'] = createCell(0, 0, 'kept')
  const before = copy(source)
  for (const value of [{}, { custom: undefined }, { custom: [], ignored: true }, [[{ custom: {} }]],
    [[{ custom: {} }, { custom: {} }], [{ custom: {} }, { custom: { invalid: undefined } }]],
    [[{ custom: {} }, { custom: {} }], [{ custom: {} }, undefined]]]) {
    assert.throws(() => applySheetRangeCustomMetadata(source, range(0, 0, 1, 1), value))
    assert.deepEqual(source, before)
  }
  for (const value of [null, [], { '01': {} }, { '-1': {} }, { '20': {} }, { 1: {}, 2: { invalid: undefined } }]) {
    assert.throws(() => applySheetAxisCustomMetadata(source, 'row', value))
    assert.deepEqual(source, before)
  }
  assert.throws(() => applySheetRangeCustomMetadata(source, range(0, 0, 19, 8), { custom: {} }), RangeError)
})

test('metadata readers validate full scopes and currentness without reading a denied field or unrelated cell', () => {
  const source = sheet(), denied = new Error('not viewable'), scopes = []
  let secretReads = 0
  Object.defineProperty(source.cells, '1:1', { enumerable: true, get() { secretReads++; return createCell(1, 1, null) } })
  const access = { assertReadable(target) { scopes.push(target); throw denied } }
  for (const read of [() => sheetCustomMetadata(source, access), () => sheetAxisCustomMetadata(source, 'row', 1, access),
    () => sheetAxisCustomMetadata(source, 'column', 1, access), () => sheetCellCustomMetadata(source, 1, 1, access),
    () => sheetRangeCustomMetadata(source, range(1, 1, 2, 2), access)]) assert.throws(read, error => error === denied)
  assert.equal(secretReads, 0)
  assert.deepEqual(scopes, [range(0, 0, 19, 7), range(1, 0, 1, 7), range(0, 1, 19, 1), range(1, 1), range(1, 1, 2, 2)])
  assert.equal(sheetCellCustomMetadata(source, 0, 0), null); assert.equal(secretReads, 0)
  const aborted = new AbortController(); aborted.abort(denied)
  assert.throws(() => sheetCustomMetadata(source, { signal: aborted.signal }), error => error === denied)
})

test('public axis imports preserve custom JSON, reject invalid values and move and copy metadata with its axis identity', () => {
  const input = { 2: { h: 35, custom: { id: 'row-2' }, unknown: { retained: true } } }
  const normalized = normalizeSheetPublicAxisData(input, 'row')
  assert.deepEqual(normalized.sources[2], input[2]); assert.notEqual(normalized.sources[2].custom, input[2].custom)
  assert.throws(() => normalizeSheetPublicAxisData({ 2: { custom: { ignored: undefined } } }, 'row'), /CUSTOM_METADATA_INVALID/)
  const source = sheet(); source.metadata = { publicAxisData: { rowData: normalized.sources } }
  transformSheetPublicAxisSources(source, { axis: 'row', kind: 'copy', start: 2, count: 1, destination: 7 })
  assert.deepEqual(sheetAxisCustomMetadata(source, 'row', 2), { id: 'row-2' })
  assert.deepEqual(sheetAxisCustomMetadata(source, 'row', 7), { id: 'row-2' })
  assert.notEqual(source.metadata.publicAxisData.rowData[2].custom, source.metadata.publicAxisData.rowData[7].custom)
  assert.deepEqual(sheetPublicAxisCustomMetadata(source, 'row'), { 2: { custom: { id: 'row-2' } }, 7: { custom: { id: 'row-2' } } })
})

test('ordinary cell clipboard copies custom metadata while content and format paste preserve the target custom owner', () => {
  const source = { ...createCell(0, 0, 'source'), metadata: { publicCustomMetadata: { id: 'source' } } }
  const target = { ...createCell(1, 1, 'target'), metadata: { publicCustomMetadata: { id: 'target' } } }
  const options = { rowDelta: 1, columnDelta: 1, date1904: false }
  const all = createSheetClipboardPastedCell(source, target, { row: 1, col: 1 }, 'all', options)
  assert.deepEqual(all.metadata.publicCustomMetadata, { id: 'source' })
  all.metadata.publicCustomMetadata.id = 'changed'
  assert.deepEqual(source.metadata.publicCustomMetadata, { id: 'source' })
  for (const mode of ['values', 'formulas', 'formats']) {
    const result = createSheetClipboardPastedCell(source, target, { row: 1, col: 1 }, mode, options)
    assert.deepEqual(result.metadata.publicCustomMetadata, { id: 'target' })
  }
})

test('model-utils public custom patches preserve canonical content and reject invalid metadata before modifying source ownership', () => {
  const original = createCell(2, 3, 'cached')
  original.formula = '=1'; original.richText = [{ text: 'cached' }]
  original.metadata = { publicBody: {}, publicSharedFormulaId: 'shared', publicCustomMetadata: { old: true }, nativeSource: { retained: true } }
  const before = copy(original), changed = applyCellValue(original, 2, 3, { custom: { id: 'updated' } })
  const content = copy(changed); delete content.metadata.publicCustomMetadata
  const expected = copy(before); delete expected.metadata.publicCustomMetadata
  assert.deepEqual(content, expected)
  assert.deepEqual(changed.metadata.publicCustomMetadata, { id: 'updated' })
  assert.equal(applyCellValue(original, 2, 3, { custom: undefined }).metadata.publicCustomMetadata, undefined)
  const scalar = applyCellValue(original, 2, 3, '')
  assert.deepEqual(scalar.metadata.publicCustomMetadata, { old: true }); assert.equal(scalar.metadata.publicSharedFormulaId, undefined)
  const imported = cellFromApi(2, 3, { v: 42, custom: { imported: true } })
  assert.equal(imported.value, 42); assert.deepEqual(imported.metadata.publicCustomMetadata, { imported: true })
  for (const invalid of [{ bad: undefined }, { bad: Infinity }, { bad: new Date() }]) {
    assert.throws(() => applyCellValue(original, 2, 3, { custom: invalid }), /CUSTOM_METADATA_INVALID/)
    assert.throws(() => cellFromApi(2, 3, { v: 42, custom: invalid }), /CUSTOM_METADATA_INVALID/)
  }
  assert.deepEqual(original, before)
})

test('canonical workbook custom fields are validated before JSON cloning can hide invalid opaque values', () => {
  const make = () => ({ ...sdk.createBlankWorkbook(), sheets: [sheet()] })
  for (const install of [
    source => { source.sheets[0].metadata = { publicCustomMetadata: { bad: undefined } } },
    source => { source.sheets[0].cells['0:0'] = { ...createCell(0, 0, 'kept'), metadata: { publicCustomMetadata: { bad: Infinity } } } },
    source => { source.sheets[0].metadata = { publicAxisData: { rowData: { 3: { custom: { bad: new Date() } } } } } },
  ]) {
    const source = make(); install(source)
    assert.throws(() => assertWorkbookSheetCustomMetadata(source), /CUSTOM_METADATA_INVALID/)
    assert.throws(() => ensureWorkbookId(source), /CUSTOM_METADATA_INVALID/)
    assert.throws(() => workbookFromInput(source), /CUSTOM_METADATA_INVALID/)
  }
})

test('ordinary cell editing and value paste clear shared-formula source identities while retaining custom author metadata', () => {
  const original = { ...createCell(0, 0, null), metadata: { publicSharedFormulaId: 'old-shared', publicCustomMetadata: { id: 'author' } } }
  const edited = applyExcelCellView({ row: 0, col: 0 }, { ...editSheetCellText(toExcelCellView(original), ''), richText: null }, original)
  assert.equal(edited.metadata.publicSharedFormulaId, undefined)
  assert.deepEqual(edited.metadata.publicCustomMetadata, { id: 'author' })
  const pasted = createSheetClipboardPastedCell(createCell(1, 1, null), original, { row: 0, col: 0 }, 'values', { rowDelta: -1, columnDelta: -1, date1904: false })
  assert.equal(pasted.metadata.publicSharedFormulaId, undefined)
  assert.deepEqual(pasted.metadata.publicCustomMetadata, { id: 'author' })
  assert.equal(original.metadata.publicSharedFormulaId, 'old-shared')
})

test('custom command preflight rejects executable nested payloads before observer signatures can invoke their getters', () => {
  const context = { unitId: 'book', subUnitId: 'sheet' }, opaque = {}, matrix = [], extra = {}
  let reads = 0
  Object.defineProperty(opaque, 'value', { enumerable: true, get() { reads++; return true } })
  Object.defineProperty(matrix, '0', { enumerable: true, get() { reads++; return [{ custom: {} }] } })
  Object.defineProperty(extra, 'value', { enumerable: true, get() { reads++; return 'unrelated' } })
  for (const [command, input] of [
    [commands.worksheet, { ...context, custom: opaque }],
    [commands.row, { ...context, index: 0, custom: opaque }],
    [commands.range, { ...context, range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }, customMetadata: matrix }],
    [commands.worksheet, { ...context, custom: {}, extra }],
  ]) assert.throws(() => sheetCustomMetadataCommandInput(command, input), /访问器/)
  assert.equal(reads, 0)
})

test('Facade cell metadata shares the fixed registered command, batches history and persists canonical and public snapshots', t => {
  const h = runtime(t), target = h.first.getRange('B2:C3'), beforeSelection = h.studio.getSelectionState()
  target.setValues([['kept', 2], [3, 4]]); h.studio.editor.history.clear(h.book.getId())
  const calls = [], event = h.api.addEvent(h.api.Event.BeforeCommandExecute, value => calls.push(value.id))
  target.setCustomMetaData({ source: 'broadcast' }); event.dispose()
  assert.deepEqual(calls, [commands.range]); assert.equal(h.depth(), 1)
  assert.deepEqual(target.getCustomMetaDatas(), [[{ source: 'broadcast' }, { source: 'broadcast' }], [{ source: 'broadcast' }, { source: 'broadcast' }]])
  assert.deepEqual(target.getValues(), [['kept', 2], [3, 4]])
  const first = target.getCustomMetaData(); first.source = 'caller mutation'
  assert.deepEqual(target.getCustomMetaData(), { source: 'broadcast' })
  h.book.undo(); assert.deepEqual(target.getCustomMetaDatas(), [[null, null], [null, null]])
  h.book.redo(); assert.equal(h.depth(), 1)
  const matrix = [[{ id: 1 }, null], [{ id: 3 }, { id: 4 }]]
  target.setCustomMetaDatas(matrix); matrix[0][0].id = 99
  assert.deepEqual(target.getCustomMetaDatas(), [[{ id: 1 }, null], [{ id: 3 }, { id: 4 }]])
  const publicSnapshot = h.book.savePublicSnapshot()
  assert.deepEqual(publicSnapshot.sheets[h.first.getSheetId()].cellData[1][1].custom, { id: 1 })
  for (const [id, input] of [['custom-canonical', h.book.save()], ['custom-public', publicSnapshot]]) {
    const reopened = h.api.createWorkbook({ ...input, id }, { makeCurrent: false }).getActiveSheet()
    assert.deepEqual(reopened.getRange('B2:C3').getCustomMetaDatas(), [[{ id: 1 }, null], [{ id: 3 }, { id: 4 }]])
    assert.deepEqual(reopened.getRange('B2:C3').getValues(), [['kept', 2], [3, 4]])
  }
  assert.deepEqual(h.studio.getSelectionState(), beforeSelection)
})

test('Facade sheet, row and column custom methods replace or clear values through one history transaction per batch', t => {
  const h = runtime(t), first = h.first
  assert.equal(first.getCustomMetadata(), undefined); assert.equal(first.getRowCustomMetadata(2), undefined)
  first.setCustomMetadata({ sheet: 1 }); first.setRowCustomMetadata(2, { row: 2 }); first.setColumnCustomMetadata(3, { col: 3 })
  assert.equal(h.depth(), 3)
  first.setRowCustom({ 2: { updated: true }, 4: null }); assert.equal(h.depth(), 4)
  first.setColumnCustom({ 1: { id: 'B' }, 5: { id: 'F' } }); assert.equal(h.depth(), 5)
  assert.deepEqual(first.getCustomMetadata(), { sheet: 1 }); assert.deepEqual(first.getRowCustomMetadata(2), { updated: true })
  assert.equal(first.getRowCustomMetadata(4), null); assert.deepEqual(first.getColumnCustomMetadata(5), { id: 'F' })
  h.book.undo(); assert.equal(first.getColumnCustomMetadata(5), undefined); h.book.redo()
  const before = h.depth()
  first.setRowCustom({ 2: { updated: true }, 4: null }); first.setCustomMetadata({ sheet: 1 })
  assert.equal(h.depth(), before)
  first.setCustomMetadata(undefined); first.setRowCustomMetadata(2, undefined); first.setColumnCustomMetadata(5, undefined)
  assert.equal(first.getCustomMetadata(), undefined); assert.equal(first.getRowCustomMetadata(2), undefined); assert.equal(first.getColumnCustomMetadata(5), undefined)
  const publicSnapshot = h.book.savePublicSnapshot().sheets[first.getSheetId()]
  assert.equal(publicSnapshot.custom, undefined)
  assert.equal(publicSnapshot.rowData[2]?.custom, undefined); assert.equal(publicSnapshot.columnData[5]?.custom, undefined)
  assert.equal(publicSnapshot.rowData[4].custom, null)
})

test('public custom input replaces canonical projections without losing value and legacy custom-only cell patches preserve content', t => {
  const h = runtime(t), publicBook = h.api.createWorkbook({ id: 'custom-input', sheetOrder: ['input'], sheets: { input: {
    id: 'input', name: 'Input', rowCount: 20, columnCount: 8, custom: { sheet: 'external' },
    rowData: { 3: { h: 39, custom: { row: 3 } } }, columnData: { 2: { w: 120, custom: { col: 2 } } },
    cellData: { 1: { 1: { v: 42, custom: { cell: 'external' } } } },
  } } })
  const first = publicBook.getActiveSheet()
  assert.deepEqual(first.getCustomMetadata(), { sheet: 'external' }); assert.deepEqual(first.getRowCustomMetadata(3), { row: 3 })
  assert.deepEqual(first.getColumnCustomMetadata(2), { col: 2 }); assert.deepEqual(first.getRange('B2').getCustomMetaData(), { cell: 'external' })
  first.getRange('B2').setValue({ custom: { changed: true } })
  assert.equal(first.getRange('B2').getValue(), 42); assert.deepEqual(first.getRange('B2').getCustomMetaData(), { changed: true })
  first.getRange('B2').setValue('new content')
  assert.deepEqual(first.getRange('B2').getCustomMetaData(), { changed: true })
  const snapshot = publicBook.savePublicSnapshot(), reopened = h.api.createWorkbook({ ...snapshot, id: 'custom-input-reopen' })
  assert.equal(reopened.getActiveSheet().getRange('B2').getValue(), 'new content')
  assert.deepEqual(reopened.getActiveSheet().getRowCustomMetadata(3), { row: 3 })
})

test('metadata command validation rejects partial matrices and mismatched identities without changing revisions or history', t => {
  const h = runtime(t), before = h.book.save(), revision = h.studio.getWorkbookRevision(h.book.getId()), context = { unitId: h.book.getId(), sheetId: h.first.getSheetId() }
  for (const invoke of [() => h.first.getRange('B2:C3').setCustomMetaDatas([[{ id: 1 }]]),
    () => h.first.setRowCustom({ 2: { good: true }, 20: { bad: true } }), () => h.first.setColumnCustomMetadata(8, {}),
    () => h.first.setCustomMetadata({ bad: undefined }), () => h.first.getRange('A1').setCustomMetaData({ bad: new Date() }),
    () => h.api.executeCommandSync(commands.row, { ...context, subUnitId: 'mismatched', index: 1, custom: {} }),
    () => h.api.executeCommandSync(commands.worksheet, { ...context }),
    () => h.api.executeCommandSync(commands.range, { ...context, ranges: [{ startRow: 0, startColumn: 0, endRow: 0, endColumn: 0 }], customMetadata: { custom: {} } })]) {
    assert.throws(invoke)
    assert.deepEqual(h.book.save(), before); assert.equal(h.depth(), 0); assert.equal(h.studio.getWorkbookRevision(h.book.getId()), revision)
  }
})

test('custom commands and readers authorize all rows, columns and merged ranges rather than permitting a protected tail', t => {
  const h = runtime(t), source = h.book.save()
  source.sheets[0].rangeProtectionRules = [{ id: 'custom-private', permissionId: 'custom-private-p', ownerUserId: 'someone-else',
    ranges: [range(3, 3)], editState: 'onlyMe', viewState: 'noOneElseCanView', allowedUserIds: [] }]
  h.studio.editor.workbook.replace(source)
  // The range is now unreadable: public export must not be used to snapshot
  // the fixture. Inspect trusted test state to prove rejected edits are atomic.
  assert.throws(() => h.book.save())
  const before = JSON.parse(JSON.stringify(h.studio.getWorkbookModel(h.book.getId()))), revision = h.studio.getWorkbookRevision(h.book.getId()), selection = h.studio.getSelectionState()
  for (const invoke of [() => h.first.setCustomMetadata({ blocked: true }), () => h.first.getCustomMetadata(),
    () => h.first.setRowCustom({ 1: { valid: true }, 3: { blocked: true } }), () => h.first.getRowCustomMetadata(3),
    () => h.first.setColumnCustomMetadata(3, { blocked: true }), () => h.first.getColumnCustomMetadata(3),
    () => h.first.getRange('C3:D4').setCustomMetaData({ blocked: true }), () => h.first.getRange('C3:D4').getCustomMetaDatas()]) assert.throws(invoke, /查看权限|编辑权限/)
  assert.deepEqual(JSON.parse(JSON.stringify(h.studio.getWorkbookModel(h.book.getId()))), before); assert.equal(h.studio.getWorkbookRevision(h.book.getId()), revision)
  assert.deepEqual(h.studio.getSelectionState(), selection)
  h.first.getRange('A1').setCustomMetaData({ permitted: true })
  assert.deepEqual(h.first.getRange('A1').getCustomMetaData(), { permitted: true })
})

test('custom metadata follows row insertion, duplication, content clear and undo through internal and public persistence', t => {
  const h = runtime(t), context = { unitId: h.book.getId(), sheetId: h.first.getSheetId() }
  h.first.getRange('B3').setValue('source'); h.first.getRange('B3').setCustomMetaData({ id: 'cell-row-2' })
  h.first.setRowCustomMetadata(2, { id: 'row-2' }); h.first.setColumnCustomMetadata(1, { id: 'column-1' })
  h.studio.editor.history.clear(h.book.getId())
  h.api.executeCommandSync('sheet.command.insert-row', { ...context, index: 1, count: 1 })
  assert.deepEqual(h.first.getRowCustomMetadata(3), { id: 'row-2' }); assert.deepEqual(h.first.getRange('B4').getCustomMetaData(), { id: 'cell-row-2' })
  h.book.undo(); assert.deepEqual(h.first.getRowCustomMetadata(2), { id: 'row-2' })
  h.book.redo()
  h.api.executeCommandSync('sheet.command.copy-rows', { ...context, index: 3, count: 1, destinationIndex: 8 })
  assert.deepEqual(h.first.getRowCustomMetadata(8), { id: 'row-2' }); assert.deepEqual(h.first.getRange('B9').getCustomMetaData(), { id: 'cell-row-2' })
  h.first.getRange('B9').clearContent()
  assert.equal(h.first.getRange('B9').getValue(), null); assert.deepEqual(h.first.getRange('B9').getCustomMetaData(), { id: 'cell-row-2' })
  for (const [id, input] of [['custom-structure-canonical', h.book.save()], ['custom-structure-public', h.book.savePublicSnapshot()]]) {
    const first = h.api.createWorkbook({ ...input, id }, { makeCurrent: false }).getActiveSheet()
    assert.deepEqual(first.getRowCustomMetadata(8), { id: 'row-2' }); assert.deepEqual(first.getColumnCustomMetadata(1), { id: 'column-1' })
    assert.deepEqual(first.getRange('B9').getCustomMetaData(), { id: 'cell-row-2' })
  }
})

test('custom commands honor BeforeCommandExecute cancellation without changing metadata or content history', t => {
  const h = runtime(t), calls = [], before = h.book.save()
  const subscription = h.api.addEvent(h.api.Event.BeforeCommandExecute, event => { if (Object.values(commands).includes(event.id)) { calls.push(event.id); event.cancel = true } })
  h.first.setCustomMetadata({ ignored: true }); h.first.setRowCustomMetadata(1, { ignored: true })
  h.first.setColumnCustom({ 1: { ignored: true } }); h.first.getRange('B2').setCustomMetaData({ ignored: true })
  subscription.dispose()
  assert.deepEqual(calls, [commands.worksheet, commands.row, commands.column, commands.range])
  assert.deepEqual(h.book.save(), before); assert.equal(h.depth(), 0)
})
