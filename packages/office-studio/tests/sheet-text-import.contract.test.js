import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { readSheetTextImportSource, sheetTextImportSettings, sheetTextImportDestination, sheetTextImportPreview } from '../src/features/sheet-workbench/sheet-text-import.ts'
import { sheetTextImportCommandInput, SHEET_TEXT_IMPORT_COMMANDS } from '../src/api/sheet-text-import-commands.ts'
import { readTextToColumnsOutput, validateTextToColumnsTask } from '../src/compute/text-to-columns-protocol.ts'

// Implementation drafts. Worker/Rust parsing is covered separately by native,
// WASM and production browser drafts; this injected result tests transactions.
let server, sdk
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  sdk = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
}, 60_000)
afterAll(async () => { await server?.close() })
const area = (row, col) => ({ startRow: row, endRow: row, startCol: col, endCol: col })
function goldenOutput() {
  // a,b / c,d -- independently specified, not a second CSV parser.
  return { kind: 'textToColumns', text: new Uint32Array([97, 98, 99, 100]), fields: new Uint32Array([0, 1, 2, 3, 4]), rows: new Uint32Array([0, 2, 4]) }
}
function runtime(t, beforeResult) {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.calculationMode = 'manual'; sheet.cells['0:0'] = createCell(0, 0, 'original')
  const revisions = new Map()
  const client = { memoryBudgetBytes: 128 * 1024 * 1024,
    setDocumentRevision(id, revision) { revisions.set(id, revision) },
    isCurrent(context) { return revisions.get(context.documentId) === context.modelRevision },
    forgetDocument(id) { revisions.delete(id) }, dispose() { revisions.clear() }, submit(task, context) {
    assert.equal(task.kind, 'textToColumns'); assert.equal(task.params.sourceRows, 1); assert.ok(task.params.recordRows)
    return { promise: Promise.resolve().then(() => {
      beforeResult?.()
      context.signal?.throwIfAborted()
      return { documentId: context.documentId, modelRevision: context.modelRevision, output: goldenOutput() }
    }), cancel() {} }
  } }
  const studio = new sdk.OfficeStudio({ workbook, computeClient: client, currentUserId: 'owner', permissionAdminUserId: 'owner' })
  t.onTestFinished(() => studio.dispose())
  const book = sdk.FOffice.newAPI(studio).getActiveWorkbook(), first = book.getActiveSheet()
  return { studio, book, first, depth: () => studio.editor.history.units[book.getId()].undo.length }
}

test('file decoding honors UTF BOM and explicit legacy encodings and rejects malformed bytes', async () => {
  assert.equal(await readSheetTextImportSource(new Blob([new Uint8Array([0xff, 0xfe, 0x2d, 0x4e, 44, 0, 97, 0])])), '中,a')
  assert.equal(await readSheetTextImportSource(new Blob([new Uint8Array([0xfe, 0xff, 0x4e, 0x2d, 0, 44])])), '中,')
  assert.equal(await readSheetTextImportSource(new Blob([new Uint8Array([0xe9, 44, 97])]), { encoding: 'windows-1252' }), 'é,a')
  await assert.rejects(readSheetTextImportSource(new Blob([new Uint8Array([0xc3, 0x28])]), { encoding: 'utf-8' }))
})

test('streamed UTF-8 split characters survive chunk boundaries and pre-cancel does not read the source', async () => {
  const source = { size: 5, stream: () => new ReadableStream({ start(controller) {
    for (const byte of [0xe4, 0xb8, 0xad, 44, 97]) controller.enqueue(new Uint8Array([byte]))
    controller.close()
  } }) }
  assert.equal(await readSheetTextImportSource(source), '中,a')
  const controller = new AbortController(); controller.abort()
  await assert.rejects(readSheetTextImportSource({ size: 0, stream() { throw new Error('must not read') } }, { signal: controller.signal }), /abort/i)
})

test('UTF-32 automatic selection waits for the complete BOM across stream chunks', async () => {
  const bytes = [0xff, 0xfe, 0, 0, 0x2d, 0x4e, 0, 0, 44, 0, 0, 0]
  const source = { size: bytes.length, stream: () => new ReadableStream({ start(controller) {
    for (const byte of bytes) controller.enqueue(new Uint8Array([byte]))
    controller.close()
  } }) }
  assert.equal(await readSheetTextImportSource(source), '中,')
  assert.equal(await readSheetTextImportSource(new Blob([new Uint8Array([0x82, 44, 97])]), { encoding: 'IBM437' }), 'é,a')
})

test('URL sources honor HTTP failures, byte budgets and cancellation of a pending stream', async t => {
  const original = globalThis.fetch; t.onTestFinished(() => { globalThis.fetch = original })
  let options, cancelled = false
  globalThis.fetch = async (_url, input) => { options = input; return new Response('é,a', { headers: { 'content-type': 'text/csv' } }) }
  assert.equal(await readSheetTextImportSource('https://example.test/data.csv'), 'é,a')
  assert.equal(options.credentials, 'omit'); assert.equal(options.referrerPolicy, 'no-referrer')
  globalThis.fetch = async () => new Response('denied', { status: 403 })
  await assert.rejects(readSheetTextImportSource('https://example.test/data.csv'), /403/)
  globalThis.fetch = async () => new Response('small', { headers: { 'content-length': String(65 * 1024 * 1024) } })
  await assert.rejects(readSheetTextImportSource('https://example.test/data.csv'), /64 MiB/)
  const controller = new AbortController()
  globalThis.fetch = async () => new Response(new ReadableStream({ start() { queueMicrotask(() => controller.abort()) }, cancel() { cancelled = true } }))
  await assert.rejects(readSheetTextImportSource('https://example.test/data.csv', { signal: controller.signal }))
  assert.equal(cancelled, true)
  // Protocol and embedded credentials are rejected before fetch.
  globalThis.fetch = async () => { throw new Error('fetch must not run') }
  await assert.rejects(readSheetTextImportSource('file:///data.csv'), /HTTP/)
  await assert.rejects(readSheetTextImportSource('https://user:secret@example.test/data.csv'), /HTTP/)
})

test('source declaration and destination keep exact bounds without applying formula semantics', () => {
  const parsed = sheetTextImportSettings('\ufeffsep=;\r\na;"b\nc"', { delimiter: undefined, textQualifier: undefined, detectNumbers: undefined })
  assert.equal(parsed.text, 'a;"b\nc"'); assert.equal(parsed.settings.customDelimiter, ';'); assert.equal(parsed.settings.delimiter, 16)
  assert.equal(parsed.settings.textQualifier, '"'); assert.equal(parsed.settings.detectNumbers, true)
  assert.deepEqual(sheetTextImportDestination('$XFD$1048576'), area(1_048_575, 16_383))
  for (const address of ['A0', 'XFE1', 'A1048577', 'A1:B1', 'Sheet2!A1']) assert.throws(() => sheetTextImportDestination(address))
})

test('automatic file detection ignores quoted punctuation and embedded newlines, and includes colon', () => {
  const options = text => sheetTextImportSettings(text).settings
  assert.equal(options('name;amount\n"north,west";"1,234"\n"south,east";"5,678"').delimiter, 4)
  assert.equal(options('"north,west";"line 1\nline 2"\n"a,b";"line 3\nline 4"').delimiter, 4)
  assert.equal(options('"a,b"\r\n"c,d"').delimiter, 0)
  assert.equal(options('"a:b":7\n"c:d":9').colonDelimiter, true)
  assert.equal(options('name\tlabel\n"a,b"\t"x;y"').delimiter, 1)
  assert.equal(sheetTextImportSettings('a,b\nc,d', { delimiter: 0 }).settings.delimiter, 0)
  assert.equal(sheetTextImportSettings('sep=;\na;b', { delimiter: 2 }).settings.delimiter, 2)
  assert.equal(sheetTextImportSettings("'a,b';x\n'c,d';y", { textQualifier: "'" }).settings.delimiter, 4)
})

test('interactive CSV accepts quoted separator directives without consuming ordinary text', () => {
  for (const line of ['"sep=;"\r\n', '"SeP=;"\n', 'sep=;\r']) {
    const result = sheetTextImportSettings(`\ufeff${line}name;amount\n"a;b";7`)
    assert.equal(result.text, 'name;amount\n"a;b";7')
    assert.equal(result.settings.customDelimiter, ';')
    assert.equal(result.settings.delimiter, 16)
  }
  const explicit = sheetTextImportSettings('"sep=;"\na,b', { delimiter: 2 })
  assert.equal(explicit.text, 'a,b'); assert.equal(explicit.settings.delimiter, 2)
  for (const source of ['"sep=;"extra\na;b', 'sep=;notes\na;b', 'name\n"sep=;"', 'sep=\0\na;b', 'sep="\na;b']) {
    assert.equal(sheetTextImportSettings(source).text, source)
  }
  assert.equal(sheetTextImportSettings('"sep=;"').text, '')
})

test('large sparse overwrite previews can be cancelled without publishing the counted prefix', async () => {
  const sheet = createBlankWorkbook().sheets[0]
  for (let row = 0; row < 9000; row++) sheet.cells[`${row}:0`] = createCell(row, 0, 'old')
  const plan = { source: area(0, 0), destination: { ...area(0, 0), endRow: 8999 }, rows: [], delimiter: 2, outputCellCount: 9000, affected: [] }
  const controller = new AbortController()
  const pending = sheetTextImportPreview(sheet, plan, () => controller.signal.throwIfAborted())
  controller.abort()
  await assert.rejects(pending)
  assert.equal(sheet.cells['8999:0'].value, 'old')
  const preview = await sheetTextImportPreview(sheet, plan, () => {})
  assert.equal(preview.overwriteCount, 9000)
})

test('command DTO rejects getters and non-cell destinations before observers can redirect it', () => {
  let read = 0
  assert.throws(() => sheetTextImportCommandInput({ unitId: 'book', sheetId: 'sheet', range: area(0, 0), get text() { read++; return 'x' } }))
  assert.equal(read, 0)
  assert.throws(() => sheetTextImportCommandInput({ unitId: 'book', sheetId: 'sheet', range: { ...area(0, 0), endRow: 1 }, text: 'x' }))
})

test('record results require independent complete buffers, ordered row slices and declared limits', () => {
  const params = { sourceRows: 1, textUnits: 8, delimiters: [44], qualifier: 34, collapse: false, maxColumns: 2, maxOutputCells: 4, recordRows: 2 }
  const task = { kind: 'textToColumns', params, text: new Uint32Array(8), offsets: new Uint32Array([0, 8]) }
  validateTextToColumnsTask(task)
  assert.ok(readTextToColumnsOutput(goldenOutput(), params))
  assert.equal(readTextToColumnsOutput(goldenOutput(), { ...params, recordRows: 1 }), null)
  assert.equal(readTextToColumnsOutput({ ...goldenOutput(), rows: new Uint32Array([0, 3, 4]) }, params), null)
  assert.throws(() => validateTextToColumnsTask({ ...task, params: { ...params, delimiters: [10] } }))
})

test('preview is read-only; overwrite confirmation and one content transaction share Facade and command', async t => {
  const { studio, book, first, depth } = runtime(t), before = structuredClone(studio.getWorkbookModel(book.getId())), initial = depth()
  const target = first.getRange('A1'), preview = await target.previewTextImport('a,b\nc,d')
  assert.equal(preview.overwriteCount, 1); assert.deepEqual(preview.rows, [['a', 'b'], ['c', 'd']])
  assert.deepEqual(studio.getWorkbookModel(book.getId()), before); assert.equal(depth(), initial)
  await assert.rejects(target.importText('a,b\nc,d'), error => error.code === 'SHEET_TEXT_IMPORT_OVERWRITE')
  assert.equal(depth(), initial)
  const result = await target.importText('a,b\nc,d', { allowOverwrite: true })
  assert.equal(result.changed, true); assert.equal(depth(), initial + 1)
  assert.deepEqual(first.getRange('A1:B2').getValues(), [['a', 'b'], ['c', 'd']])
  book.undo()
  assert.deepEqual(studio.getWorkbookModel(book.getId()).sheets[0].cells, before.sheets[0].cells)
  book.redo()
  assert.deepEqual(first.getRange('A1:B2').getValues(), [['a', 'b'], ['c', 'd']])
})

test('cancellation and a changed worksheet never commit prepared import data', async t => {
  const controller = new AbortController(), firstRuntime = runtime(t, () => controller.abort()), initial = firstRuntime.depth()
  await assert.rejects(firstRuntime.first.getRange('C1').importText('a,b\nc,d', { signal: controller.signal }))
  assert.equal(firstRuntime.depth(), initial)
  let secondRuntime
  secondRuntime = runtime(t, () => secondRuntime.first.getRange('E1').setValue('new'))
  await assert.rejects(secondRuntime.first.getRange('C1').importText('a,b\nc,d'))
  assert.equal(secondRuntime.first.getRange('C1').getValue(), null)
  assert.equal(secondRuntime.first.getRange('E1').getValue(), 'new')
})

test('changed prototypes, symbols and nested getters cannot redirect an asynchronous import', async t => {
  let getterCalls = 0
  for (const change of [input => { input[Symbol('extra')] = 1 }, input => Object.setPrototypeOf(input, { injected: true }),
    input => Object.defineProperty(input.range, 'startRow', { get() { getterCalls++; return 8 }, enumerable: true })]) {
    let input
    const h = runtime(t, () => change(input)), initial = h.depth()
    input = { unitId: h.book.getId(), sheetId: h.first.getSheetId(), range: area(0, 2), text: 'a,b\nc,d' }
    await assert.rejects(h.studio.executeCommand(SHEET_TEXT_IMPORT_COMMANDS.apply, input))
    assert.equal(h.depth(), initial); assert.equal(h.first.getRange('C1').getValue(), null)
  }
  assert.equal(getterCalls, 0)
})

test('file import validates destinations before reading and forwards initial dialog settings', async t => {
  const h = runtime(t), source = { size: 4, stream() { throw new Error('source must not be read') } }
  await assert.rejects(h.first.getRange('A1:B2').importTextFile(source), /单元格/)
  let received
  const host = sdk.registerSheetTextImportEditor(h.studio, h.book.getId(), { open(input) { received = input; return true }, release() {} })
  t.onTestFinished(() => host.dispose())
  assert.equal(h.first.getRange('C4').openTextImportDialog({ text: 'a;b', delimiter: 4, detectNumbers: false }), true)
  assert.equal(received.text, 'a;b'); assert.equal(received.delimiter, 4); assert.equal(received.detectNumbers, false)
  assert.deepEqual(received.range, area(3, 2))
})

test('import has real disposable editor ownership and validates operation parameters', t => {
  const { studio, book, first } = runtime(t), calls = []
  const a = sdk.registerSheetTextImportEditor(studio, book.getId(), { open() { calls.push('a'); return true }, release() { calls.push('release-a') } })
  const b = sdk.registerSheetTextImportEditor(studio, book.getId(), { open() { calls.push('b'); return true }, release() { calls.push('release-b') } })
  assert.equal(first.getRange('A1').openTextImportDialog(), true); b.dispose()
  assert.equal(first.getRange('A1').openTextImportDialog(), true); a.dispose()
  assert.deepEqual(calls, ['b', 'release-b', 'a', 'release-a'])
  assert.equal(first.getRange('A1').openTextImportDialog(), false)
  assert.throws(() => studio.executeCommandSync(SHEET_TEXT_IMPORT_COMMANDS.open, { unitId: book.getId(), sheetId: first.getSheetId(), range: area(0, 0), unexpected: true }))
})

test('destination permissions include every output cell and a rejected preview publishes no content', async t => {
  const { studio, book, first, depth } = runtime(t)
  studio.getWorkbookModel(book.getId()).sheets[0].rangeProtectionRules = [{ id: 'locked', permissionId: 'locked', ownerUserId: 'remote',
    allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView', ranges: [area(1, 1)] }]
  const before = structuredClone(studio.getWorkbookModel(book.getId())), initial = depth()
  await assert.rejects(first.getRange('A1').previewTextImport('a,b\nc,d'))
  assert.deepEqual(studio.getWorkbookModel(book.getId()), before); assert.equal(depth(), initial)
})
