import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createBlankSheet, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { planSheetXmlImport, applySheetXmlImport } from '../src/features/sheet-workbench/sheet-xml-import.ts'
import { sheetXmlImportCommandInput, sheetXmlImportParamsSignature, registerSheetXmlImportCommands, bindSheetXmlImportRuntime, SHEET_XML_IMPORT_COMMANDS } from '../src/api/sheet-xml-import-commands.ts'

// Deferred command contracts. Browser drafts use the actual Worker and history.
const origin = { startRow: 2, endRow: 2, startCol: 3, endCol: 3 }
function parsedSheet() {
  const sheet = createBlankSheet('XML')
  sheet.metadata = { xmlDataExtent: { rows: 3, columns: 2 }, xmlDataSource: '<data/>' }
  sheet.cells = { '0:0': createCell(0, 0, 'value'), '0:1': createCell(0, 1, 'ok'),
    '1:0': createCell(1, 0, 42), '1:1': createCell(1, 1, true), '2:0': createCell(2, 0, '=1+1') }
  return sheet
}
test('XML plan covers exact authored bounds, preserves holes and typed values without replacing target formatting', async () => {
  const target = createBlankSheet('Target'), old = createCell(4, 4, 'clear me')
  old.style.fill = '#123456'; target.cells['4:4'] = old
  const plan = await planSheetXmlImport(target, parsedSheet(), origin, () => {})
  assert.deepEqual(plan.range, { startRow: 2, endRow: 4, startCol: 3, endCol: 4 })
  assert.equal(plan.preview.overwriteCount, 1); assert.equal(target.cells['4:4'].value, 'clear me')
  applySheetXmlImport(target, plan, 'local-user')
  assert.equal(target.cells['3:3'].value, 42); assert.equal(target.cells['3:4'].value, true)
  assert.equal(target.cells['4:3'].value, '=1+1'); assert.equal(target.cells['4:3'].formula, null)
  assert.equal(target.cells['4:4'].value, null); assert.equal(target.cells['4:4'].style.fill, '#123456')
})
test('XML destination rejects overflow, merge and cancellation before any writes', async () => {
  const target = createBlankSheet('Target'), source = parsedSheet()
  await assert.rejects(planSheetXmlImport(target, source, { ...origin, startRow: 1_048_575 }, () => {}))
  target.mergedRanges.push({ startRow: 2, endRow: 2, startCol: 3, endCol: 4 })
  await assert.rejects(planSheetXmlImport(target, source, origin, () => {}), /合并/)
  await assert.rejects(planSheetXmlImport(target, source, origin, () => { throw new Error('cancelled') }), /cancelled/)
  assert.deepEqual(target.cells, {})
})

test('XML inferred number formats preserve target fills and dates follow the destination calendar', async () => {
  for (const date1904 of [false, true]) {
    const target = createBlankSheet('Target'), source = parsedSheet()
    source.cells['1:0'] = { ...createCell(1, 0, 1462.5), metadata: { xmlDataDate1900: true },
      authoredStyle: { numberFormat: 'yyyy-mm-dd hh:mm' }, display: '1904-01-01 12:00' }
    source.cells['1:1'] = { ...createCell(1, 1, 12.5), authoredStyle: { numberFormat: '"$"#,##0.00' } }
    target.cells['3:3'] = createCell(3, 3, 'old'); target.cells['3:3'].style.fill = '#123456'
    const plan = await planSheetXmlImport(target, source, origin, () => {})
    applySheetXmlImport(target, plan, 'local-user', date1904)
    assert.equal(target.cells['3:3'].value, date1904 ? 0.5 : 1462.5)
    assert.equal(target.cells['3:3'].style.fill, '#123456')
    assert.equal(target.cells['3:3'].style.numberFormat, 'yyyy-mm-dd hh:mm')
    assert.equal(target.cells['3:4'].style.numberFormat, '"$"#,##0.00')
    assert.equal(source.cells['1:0'].value, 1462.5)
  }
})

test('successive XML imports retain each source and reject source budgets before writing', async () => {
  const target = createBlankSheet('Target'), source = parsedSheet()
  const first = await planSheetXmlImport(target, source, origin, () => {})
  applySheetXmlImport(target, first, 'local-user')
  const secondSource = parsedSheet(); secondSource.metadata.xmlDataSource = '<second/>'
  const second = await planSheetXmlImport(target, secondSource, origin, () => {})
  applySheetXmlImport(target, second, 'local-user')
  assert.deepEqual(target.metadata.xmlDataImports.map(entry => entry.source), ['<data/>', '<second/>'])
  assert.equal(target.metadata.xmlDataImport.source, '<second/>')
  target.metadata.xmlDataImports = Array(4096).fill(target.metadata.xmlDataImport)
  const before = structuredClone(target)
  assert.throws(() => applySheetXmlImport(target, first, 'local-user'), /预算/)
  assert.deepEqual(target, before)
})

test('importing into a directly opened XML sheet preserves its original source', async () => {
  const target = parsedSheet(), source = parsedSheet(); source.metadata.xmlDataSource = '<added/>'
  const plan = await planSheetXmlImport(target, source, origin, () => {})
  applySheetXmlImport(target, plan, 'local-user')
  assert.deepEqual(target.metadata.xmlDataImports.map(entry => entry.source), ['<data/>', '<added/>'])
  assert.deepEqual(target.metadata.xmlDataImports[0].range, { startRow: 0, startCol: 0, endRow: 2, endCol: 1 })
})
test('XML DTO rejects getters, unknown fields and invalid names while source identity stays outside the small signature', () => {
  const input = { unitId: 'book', sheetId: 'sheet', range: origin, text: '<r/>' }
  let touched = false
  assert.throws(() => sheetXmlImportCommandInput({ ...input, get name() { touched = true; return 'bad' } })); assert.equal(touched, false)
  assert.throws(() => sheetXmlImportCommandInput({ ...input, name: 'bad/name' }))
  assert.throws(() => sheetXmlImportCommandInput({ ...input, unsafe: true }))
  assert.equal(sheetXmlImportParamsSignature(input), sheetXmlImportParamsSignature({ ...input, text: '<changed/>' }))
})
function commandHost(t, beforeResult, capabilities = ['xmlData']) {
  let workbook = { ...createBlankWorkbook(), id: 'xml-import-book' }, revision = 0, releases = 0, editable = true
  workbook.calculationMode = 'manual'
  const sheetId = workbook.sheets[0].id, unitId = workbook.id, handlers = new Map(), snapshots = []
  const history = { captureSavepoint: () => ({ generation: 1, revision }), units: { [unitId]: {} } }
  const api = { currentUserId: 'local-user', editor: { history }, regionalSettings: { region: { value: 'en-US' } },
    getWorkbookModel: () => workbook, getWorkbookRevision: () => revision,
    assertCanViewWorksheet() {}, assertCanViewRange() {},
    assertCanEditWorksheet() { if (!editable) throw new Error('permission revoked') },
    assertCanEditRange() { if (!editable) throw new Error('permission revoked') },
    registerCommand(id, handler) { handlers.set(id, handler); return { dispose: () => handlers.delete(id) } },
    publishObserverEvent() {},
    commitWorkbook(_id, _label, mutate, options) {
      assert.equal(options.expectedRevision, revision); options.assertCurrent()
      const next = cloneModel(workbook); mutate(next); options.assertCurrent()
      snapshots.push(workbook); workbook = next; revision++; return true
    },
  }
  const registration = registerSheetXmlImportCommands(api, () => ({ dispose() { releases++ }, async parse(_file, options) {
    await beforeResult?.(); options.signal.throwIfAborted(); options.isCurrent()
    return { kind: 'workbook', format: 'xml', capabilities, model: { ...createBlankWorkbook(), sheets: [parsedSheet()] } }
  } }))
  t.onTestFinished(() => registration.dispose())
  return { input: { unitId, sheetId, range: origin, text: '<data/>' }, run: (kind, input) => handlers.get(SHEET_XML_IMPORT_COMMANDS[kind])(input),
    model: () => workbook, depth: () => snapshots.length, releases: () => releases, revoke: () => { editable = false },
    undo() { workbook = snapshots.pop(); revision++ } }
}
test('an Excel 2003 XML workbook is opened intact, never flattened through the XML data command', async t => {
  const host = commandHost(t, undefined, ['typedCells', 'spreadsheetMl2003']), before = cloneModel(host.model())
  await assert.rejects(host.run('preview', host.input), /Excel 2003 XML 工作簿.*打开文件/)
  await assert.rejects(host.run('apply', host.input), /Excel 2003 XML 工作簿.*打开文件/)
  assert.deepEqual(host.model(), before); assert.equal(host.depth(), 0); assert.equal(host.releases(), 2)
})

test('regional XML dates use the selected order and calendar with no guessing or formula execution', async () => {
  const source = parsedSheet(), target = createBlankSheet('Regional XML')
  source.metadata.xmlDataExtent = { rows: 4, columns: 2 }
  const set = (row, col, text) => { source.cells[`${row}:${col}`] = createCell(row, col, text) }
  set(1, 0, '01/02/2024 12:30:45.250'); set(1, 1, '29/02/2023')
  set(2, 0, '=01/02/2024'); set(2, 1, '29/02/2024 12:30Z')
  set(3, 0, '01.02.24'); set(3, 1, '2024.02.29')
  const date = (year, month, day) => (Date.UTC(year, month - 1, day) - Date.UTC(1899, 11, 30)) / 86_400_000
  const instant = (12 * 3600 + 30 * 60 + 45.25) / 86400
  const iso = await planSheetXmlImport(target, source, origin, () => {})
  assert.equal(iso.source.cells['1:0'].value, '01/02/2024 12:30:45.250')
  const dmy = await planSheetXmlImport(target, source, origin, () => {}, 'dmy')
  assert.equal(dmy.source.cells['1:0'].value, date(2024, 2, 1) + instant)
  assert.equal(dmy.preview.rows[1][0], '01/02/2024 12:30:45.250')
  const mdy = await planSheetXmlImport(target, source, origin, () => {}, 'mdy')
  assert.equal(mdy.source.cells['1:0'].value, date(2024, 1, 2) + instant)
  const ymd = await planSheetXmlImport(target, source, origin, () => {}, 'ymd')
  assert.equal(ymd.source.cells['3:1'].value, date(2024, 2, 29))
  applySheetXmlImport(target, dmy, 'local-user', true)
  assert.equal(target.cells['3:3'].value, date(2024, 2, 1) + instant - 1462)
  assert.equal(target.cells['3:3'].style.numberFormat, 'dd/mm/yyyy hh:mm:ss.000')
  assert.equal(target.cells['3:4'].value, '29/02/2023')
  assert.equal(target.cells['4:3'].formula, null); assert.equal(target.cells['4:3'].value, '=01/02/2024')
  assert.equal(target.cells['4:4'].value, '29/02/2024 12:30Z')
  assert.equal(target.cells['5:3'].value, '01.02.24')
  assert.equal(source.cells['1:0'].value, '01/02/2024 12:30:45.250')
  const input = { unitId: 'book', sheetId: 'sheet', range: origin, text: '<r/>' }
  assert.throws(() => sheetXmlImportCommandInput({ ...input, dateOrder: 'today' }), /日期顺序/)
  assert.notEqual(sheetXmlImportParamsSignature({ ...input, dateOrder: 'dmy' }), sheetXmlImportParamsSignature({ ...input, dateOrder: 'mdy' }))
})
test('XML new worksheet is one atomic insertion with data and undo removes the entire candidate', async t => {
  const host = commandHost(t), before = cloneModel(host.model()), input = { ...host.input, newWorksheet: true, name: 'Imported' }
  const preview = await host.run('preview', input); assert.equal(preview.rowCount, 3); assert.equal(host.depth(), 0)
  const result = await host.run('apply', input)
  assert.equal(host.depth(), 1); assert.equal(host.model().sheets.length, before.sheets.length + 1)
  const sheet = host.model().sheets.find(sheet => sheet.id === result.sheetId)
  assert.equal(sheet.name, 'Imported'); assert.equal(sheet.cells['1:1'].value, true); assert.equal(host.model().activeSheetId, sheet.id)
  host.undo(); assert.deepEqual(host.model(), before); assert.equal(host.releases(), 2)
})
test('XML overwrite confirmation, permission loss and cancellation leave the workbook untouched and release parser owners', async t => {
  const host = commandHost(t)
  host.model().sheets[0].cells['2:3'] = createCell(2, 3, 'existing')
  const before = cloneModel(host.model())
  await assert.rejects(host.run('apply', host.input), /覆盖/)
  assert.deepEqual(host.model(), before); assert.equal(host.depth(), 0)
  const controller = new AbortController(), cancelled = commandHost(t, () => controller.abort())
  await assert.rejects(cancelled.run('apply', bindSheetXmlImportRuntime(cancelled.input, { signal: controller.signal })))
  assert.equal(cancelled.depth(), 0); assert.equal(cancelled.releases(), 1)
  let revoked; revoked = commandHost(t, () => revoked.revoke())
  await assert.rejects(revoked.run('apply', revoked.input), /permission/)
  assert.equal(revoked.depth(), 0); assert.equal(revoked.releases(), 1)
})

test('XML source and destination mutation during parsing cannot publish into a different target', async t => {
  for (const change of [input => { input.text = '<changed/>' }, input => { input.range = { startRow: 0, endRow: 0, startCol: 0, endCol: 0 } }]) {
    let host; host = commandHost(t, () => change(host.input))
    const before = cloneModel(host.model())
    await assert.rejects(host.run('apply', host.input), /更改/)
    assert.deepEqual(host.model(), before); assert.equal(host.depth(), 0); assert.equal(host.releases(), 1)
  }
})
