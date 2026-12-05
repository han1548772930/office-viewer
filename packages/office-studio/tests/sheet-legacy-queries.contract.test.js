import assert from 'node:assert/strict'
import { resolve } from 'node:path'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

let server, api, views, input
beforeAll(async () => {
  server = await createServer({ configFile: resolve('vite.config.ts'), root: process.cwd(), server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  api = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  views = await server.ssrLoadModule('/packages/office-studio/src/services/excelViewAdapter.ts')
  input = await server.ssrLoadModule('/packages/office-studio/src/api/model-utils.ts')
})
afterAll(async () => { await server?.close() })

const queries = [{ name: 'InventoryQuery', hasHeaders: true, policy: 'fixedOverwrite' }]
const bounds = { startRow: 1, startCol: 0, endRow: 3, endCol: 1 }
const hint = { orientation: 'topToBottom', keys: [{ label: 'Item', direction: 'ascending' }], caseSensitive: true }
const sort = { orientation: 'leftToRight', range: { startRow: 0, startCol: 1, endRow: 2, endCol: 3 },
  criteria: [{ column: 1, direction: 'descending' }], caseSensitive: false }
function seed() {
  return { id: 'legacy-book', sheetOrder: ['data'], metadata: {
    definedNames: [{ name: 'InventoryQuery', refersTo: '=Other!$J$1:$K$4' }],
    localDefinedNames: [{ name: 'inventoryquery', sheet: 'Data', refersTo: '=$A$1:$B$4' }],
  }, sheets: { data: { id: 'data', name: 'Data', rowCount: 4, columnCount: 3, legacyQueryTables: queries,
    legacySortHint: hint, cellData: { 0: { 0: { v: 'Item' }, 1: { v: 'Count' } }, 1: { 0: { v: 'old' }, 1: { v: 1 }, 2: { v: 'neighbor' } },
      2: { 0: { v: 'retired' }, 1: { v: 2 } } } } } }
}
function owner(studio, workbook, sheet) {
  return { unitId: workbook.getId(), sheetId: sheet.getSheetId(), expectedRevision: studio.getWorkbookRevision(workbook.getId()) }
}

test('legacy state survives detached public save and a source-less WorkbookView conversion', () => {
  const workbook = input.workbookFromInput(seed()), view = views.toExcelWorkbookView(workbook)
  view.sheets[0].legacyQueryTables[0].name = 'independent'
  assert.equal(workbook.sheets[0].legacyQueryTables[0].name, 'InventoryQuery')
  const reconstructed = views.applyExcelWorkbookView(input.workbookFromInput(), views.toExcelWorkbookView(workbook))
  assert.deepEqual(reconstructed.sheets[0].legacyQueryTables, queries)
  assert.deepEqual(reconstructed.sheets[0].legacySortHint, hint)
  const snapshot = seed(); snapshot.sheets.data.sortInfo = sort; delete snapshot.sheets.data.legacySortHint
  snapshot.sheets.data.autoFilter = { range: { ...bounds, startRow: 0 }, columns: {}, filteredRows: [] }
  const studio = new api.OfficeStudio({ workbook: snapshot })
  try {
    const book = api.FOffice.newAPI(studio).getActiveWorkbook(), saved = book.save()
    const copy = input.workbookFromInput(JSON.parse(JSON.stringify(saved)))
    assert.deepEqual(copy.sheets[0].legacyQueryTables, queries)
    assert.deepEqual(copy.sheets[0].sortInfo, sort)
    assert.ok(copy.sheets[0].autoFilter)
    assert.equal(copy.sheets[0].columnCount, 4)
    assert.equal(copy.sheets[0].cells['1:0'].value, 'old', 'opening a snapshot does not perform a sort')
    const changed = views.toExcelWorkbookView(copy); changed.sheets[0].sortInfo = undefined
    assert.equal(views.applyExcelWorkbookView(copy, changed).sheets[0].sortInfo, undefined)
  } finally { studio.dispose() }
})

test('explicit refresh uses only the allowed named data rectangle and history; formula-looking text remains literal', async () => {
  const requests = [], studio = new api.OfficeStudio({ workbook: seed(), sheetLegacyQueryProvider: async request => {
    requests.push(request)
    return [['=2+2', 27]]
  } })
  try {
    const workbook = api.FOffice.newAPI(studio).getActiveWorkbook(), sheet = workbook.getActiveSheet()
    assert.equal(requests.length, 0)
    assert.deepEqual(sheet.getLegacyQueryTables(), [{ ...queries[0], range: bounds }])
    const before = sheet.getRange('A1:C4').getValues(), expected = owner(studio, workbook, sheet).expectedRevision
    assert.equal(await sheet.refreshLegacyQueryTable('inventoryquery'), true)
    assert.equal(requests.length, 1)
    assert.deepEqual(Object.keys(requests[0]).sort(), ['columnCount', 'name', 'rowLimit', 'sheetId', 'signal', 'unitId', 'userId'])
    assert.equal(requests[0].rowLimit, 3); assert.equal(requests[0].columnCount, 2)
    assert.equal(studio.getWorkbookRevision(workbook.getId()), expected + 1)
    assert.deepEqual(sheet.getRange('A1:C4').getValues(), [['Item', 'Count', null], ['=2+2', 27, 'neighbor'], [null, null, null], [null, null, null]])
    assert.equal(sheet.getRange('A2').getFormula(), '')
    const after = sheet.getRange('A1:C4').getValues()
    await workbook.undo(); assert.deepEqual(sheet.getRange('A1:C4').getValues(), before)
    await workbook.redo(); assert.deepEqual(sheet.getRange('A1:C4').getValues(), after)
    const reopened = new api.OfficeStudio({ workbook: JSON.parse(JSON.stringify(workbook.save())) })
    try {
      const current = api.FOffice.newAPI(reopened).getActiveWorkbook().getActiveSheet()
      assert.deepEqual(current.getLegacyQueryTables(), [{ ...queries[0], range: bounds }])
      assert.equal(current.getRange('A2').getValue(), '=2+2')
      await assert.rejects(current.refreshLegacyQueryTable('InventoryQuery'))
    } finally { reopened.dispose() }
  } finally { studio.dispose() }
})

test('entry permissions, cancellation and stale responses never write a provider payload', async () => {
  let complete, providerStarted, providerCalls = 0, activeSignal
  let started = new Promise(resolve => { providerStarted = resolve })
  const studio = new api.OfficeStudio({ workbook: seed(), sheetLegacyQueryProvider: request => {
    providerCalls++; activeSignal = request.signal; providerStarted()
    return new Promise(resolve => { complete = resolve })
  } })
  try {
    const workbook = api.FOffice.newAPI(studio).getActiveWorkbook(), sheet = workbook.getActiveSheet()
    const target = owner(studio, workbook, sheet)
    const denied = studio.registerContentWriteGuard(target.unitId, () => { throw new Error('permission denied by host') })
    await assert.rejects(sheet.refreshLegacyQueryTable('InventoryQuery'), /permission denied by host/u)
    denied.dispose(); assert.equal(providerCalls, 0)
    const controller = new AbortController(), aborted = sheet.refreshLegacyQueryTable('InventoryQuery', controller.signal)
    await started; controller.abort(); await assert.rejects(aborted)
    assert.equal(activeSignal.aborted, true)
    complete([['not applied', 75]])
    assert.equal(studio.getWorkbookRevision(target.unitId), target.expectedRevision)
    started = new Promise(resolve => { providerStarted = resolve })
    const stale = studio.executeCommand(api.SHEET_LEGACY_QUERY_COMMANDS.refresh, { ...target, name: 'InventoryQuery' })
    await started
    sheet.getRange('C2').setValue('new edit')
    complete([['not applied', 90]])
    await assert.rejects(stale)
    assert.deepEqual(sheet.getRange('A2:C2').getValues(), [['old', 1, 'new edit']])
    assert.equal(studio.getWorkbookRevision(target.unitId), target.expectedRevision + 1)
  } finally { studio.dispose() }
})


test('an instance-scoped provider override cannot publish after uninstall, and the host provider is restored', async () => {
  let release, start
  const entered = new Promise(resolve => { start = resolve })
  const studio = new api.OfficeStudio({ workbook: seed(), sheetLegacyQueryProvider: async () => [['host', 31]] })
  const other = new api.OfficeStudio({ workbook: seed() })
  try {
    const sheet = api.FOffice.newAPI(studio).getActiveWorkbook().getActiveSheet()
    const detached = api.FOffice.newAPI(other).getActiveWorkbook().getActiveSheet()
    const key = api.OFFICE_DATA_SOURCE_SERVICES.sheetLegacyQueries
    const handle = await studio.registerPlugin({ id: 'data-provider', install(ctx) {
      ctx.provide(key, () => { start(); return new Promise(resolve => { release = resolve }) })
    } })
    await assert.rejects(detached.refreshLegacyQueryTable('InventoryQuery'))
    const pending = sheet.refreshLegacyQueryTable('InventoryQuery')
    const rejected = assert.rejects(pending)
    await entered
    handle.dispose(); release([['uninstalled', 99]])
    await rejected
    assert.equal(sheet.getRange('A2').getValue(), 'old')
    assert.equal(await sheet.refreshLegacyQueryTable('InventoryQuery'), true)
    assert.deepEqual(sheet.getRange('A2:B2').getValues(), [['host', 31]])
  } finally { other.dispose(); studio.dispose() }
})
