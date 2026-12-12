import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createCell, createBlankDocument, createBlankWorkbook } from '../src/domain/model.ts'
import { drawingAffineFromFrame } from '../src/domain/drawing-affine.ts'
import { createDocumentChartGridWorkbook, readDocumentChartGridWorkbook } from '../src/features/document/charts/document-chart-grid.ts'
import { normalizeDocumentCharts, setDocumentChartAtom } from '../src/features/document/charts/document-chart-model.ts'
import { documentChartReplacementPatch } from '../src/features/document/charts/document-chart-settings.ts'
import { canRefreshDocumentChartFromEmbeddedWorkbook, loadDocumentChartEmbeddedWorkbookData, refreshDocumentChartFromWorkbook } from '../src/features/document/charts/document-chart-workbook-refresh.ts'
import { planWorkbookAxisStructureCommand } from '../src/features/sheet-workbench/sheet-axis-structure-command.ts'
import { recalculateWorkbookFormulas } from '../src/features/formula/formula-engine.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'

function chartAndDocument() {
  const model = createBlankDocument()
  model.id = 'grid-document'
  const block = model.blocks[0], run = block.runs[0]
  setDocumentChartAtom(run, 'grid-chart')
  const [chart] = normalizeDocumentCharts([{
    id: 'grid-chart', type: 'column', revision: 0, categoryField: 0, valueFields: [1],
    data: { fields: ['Date', 'Total', 'Source'], records: [[1, 0.25, 0.125], [null, null, null], [3, false, '']],
      formattedRecords: [['1904-01-02', '25,0 %', null], [null, null, null], [null, null, null]], date1904: true,
      cells: { '1:0': { numberFormat: 'yyyy-mm-dd' }, '1:1': { formula: '=C2*2', cachedDataType: 'number', numberFormat: '0.0%' } } },
    geometry: drawingAffineFromFrame({ left: 0, top: 0, width: 360, height: 220 }),
    placement: { anchor: { paragraphId: block.id, runId: run.id }, wrappingStyle: 'inline' },
    seriesToCategory: { 1: [0] }, options: { series: { 1: { nameField: 2, dataPoints: { 2: { color: '#ff0000' } } } } },
    legend: { visible: true, position: 'bottom' }, xAxis: { scaleType: 'linear' }, yAxis: { scaleType: 'linear' },
  }], model)
  model.charts = [chart]
  return { model, chart }
}

function refreshFixture() {
  const { chart, model } = chartAndDocument()
  chart.metadata = { officeDocumentChartSource: { dataReferences: [
    { kind: 'header', seriesField: 1, fields: [1], formula: "'[Metrics.xlsx]Data'!$B$1" },
    { kind: 'points', seriesField: 1, fields: [1], formula: 'Metrics.xlsx!LiveValues' },
    { kind: 'points', seriesField: 1, fields: [0], formula: "Data!$A$2:$A$3" },
  ] } }
  const workbook = createBlankWorkbook()
  workbook.date1904 = true
  const [sheet] = workbook.sheets
  sheet.name = 'Data'
  workbook.metadata = { definedNames: [{ name: 'LiveValues', refersTo: '=OFFSET(Data!$B$2,0,0,COUNTA(Data!$A$2:$A$4),1)' }] }
  sheet.cells['0:1'] = createCell(0, 1, 'Current values')
  sheet.cells['1:0'] = createCell(1, 0, 'East')
  sheet.cells['2:0'] = createCell(2, 0, 'West')
  Object.assign(sheet.cells, {
    '1:1': createCell(1, 1, 0.75), '2:1': createCell(2, 1, 0.5), '3:1': createCell(3, 1, 100),
  })
  sheet.cells['1:1'].style.numberFormat = '0.0%'
  return { chart, model, workbook }
}

test('native document chart refresh resolves workbook-qualified and dynamic names against the selected workbook', async () => {
  const { chart, workbook } = refreshFixture()
  const reads = []
  const data = await refreshDocumentChartFromWorkbook(chart, workbook, 'Metrics.xlsx', 'en-US',
    { assertNativeSourceRead(sheetId, range) { reads.push({ sheetId, range }) } })
  assert.deepEqual(data.fields, ['Date', 'Current values', 'Source'])
  assert.deepEqual(data.records, [['East', 0.75, 0.125], ['West', 0.5, null]])
  assert.equal(data.formattedRecords[0][1], '75.0%')
  assert.deepEqual(data.cells, { '1:1': { numberFormat: '0.0%' } })
  assert.equal(data.date1904, true)
  assert.ok(reads.some(({ range }) => range.startCol === 0 && range.endRow === 3), 'named range parameters use the source permission hook')
  assert.deepEqual(chart.data.records[0], [1, 0.25, 0.125])
  await assert.rejects(refreshDocumentChartFromWorkbook(chart, workbook, 'Other.xlsx', 'en-US'), /无法解析/)
  await assert.rejects(refreshDocumentChartFromWorkbook(chart, workbook, 'Metrics.xlsx', 'en-US',
    { assertNativeSourceRead() { throw new Error('Source permission changed') } }), /Source permission changed/)
})

test('the chart Facade publishes one refresh and rejects a parser response for an old revision', async () => {
  const { chart, model, workbook } = refreshFixture()
  let parsing = Promise.withResolvers(), disposed = 0
  const studio = new OfficeStudio({ document: model, parserFactory: () => ({
    parse: (file, context) => new Promise(resolve => parsing.resolve(() => resolve({
      kind: 'workbook', model: { ...workbook, id: context.unitId }, fileName: file.name, size: file.size,
      format: 'xlsx', parserVersion: 'draft', capabilities: [], diagnostics: [], stats: {},
    }))),
    dispose: () => { disposed++ },
  }) })
  studio.activateDocument(model.id)
  const document = FOffice.newAPI(studio).getDocument(model.id)
  assert.ok(document)
  const native = document.getChart(chart.id)
  assert.ok(native?.canRefreshDataFromWorkbook())
  const file = { name: 'Metrics.xlsx', size: 1, arrayBuffer: async () => new ArrayBuffer(1) }
  try {
    const result = native.refreshDataFromWorkbook(file)
    const publish = await parsing.promise
    publish()
    assert.equal(await result, true)
    assert.equal(studio.editor.history.units[model.id].undo.length, 1)
    assert.equal(document.getModel().charts[0].data.records[0][1], 0.75)
    studio.undo('document', model.id)
    parsing = Promise.withResolvers()
    const stale = native.refreshDataFromWorkbook(file)
    const release = await parsing.promise
    studio.redo('document', model.id)
    release()
    await assert.rejects(stale, error => error.code === 'PARSE_STALE_RESULT')
    assert.equal(disposed, 2)
  } finally { studio.dispose() }
})

test('a chart grid keeps sparse scalars, source display, date system and trailing blank records', () => {
  const { chart } = chartAndDocument()
  const workbook = createDocumentChartGridWorkbook(chart.data, 'temp-chart')
  const [sheet] = workbook.sheets
  assert.equal(sheet.rowCount, 4)
  assert.equal(sheet.cells['2:1'], undefined)
  assert.equal(sheet.cells['3:2'].value, '')
  assert.equal(sheet.cells['1:1'].formula, '=C2*2')
  assert.equal(sheet.cells['1:1'].display, '25,0 %')
  assert.deepEqual(readDocumentChartGridWorkbook(chart, workbook, sheet.id, 'en-US').data, chart.data)

  sheet.cells['1:2'] = createCell(1, 2, 0.2)
  const result = recalculateWorkbookFormulas(workbook).workbook
  const edited = readDocumentChartGridWorkbook(chart, result, sheet.id, 'en-US').data
  assert.equal(edited.records[0][1], 0.4)
  assert.equal(edited.formattedRecords[0][1], '40.0%')
  assert.equal(edited.formattedRecords[0][0], '1904-01-02')
  assert.deepEqual(edited.cells['1:1'], chart.data.cells['1:1'])
  assert.deepEqual(chart.data.records[0], [1, 0.25, 0.125])
})

test('normal Sheet axis edits move chart bindings and retain empty rows and columns', () => {
  const { chart } = chartAndDocument()
  const workbook = createDocumentChartGridWorkbook(chart.data, 'temp-axis')
  const sheetId = workbook.activeSheetId
  const result = planWorkbookAxisStructureCommand(workbook, sheetId, [
    { axis: 'column', kind: 'move', start: 2, count: 1, destination: 0 },
    { axis: 'column', kind: 'insert', start: 1, count: 1 },
    { axis: 'row', kind: 'move', start: 3, count: 1, destination: 1 },
  ])
  const edited = readDocumentChartGridWorkbook(chart, result.workbook, sheetId, 'en-US')
  assert.deepEqual(edited.data.fields, ['Source', '', 'Date', 'Total'])
  assert.deepEqual(edited.data.records, [['', null, 3, false], [0.125, null, 1, 0.25], [null, null, null, null]])
  assert.equal(edited.categoryField, 2)
  assert.deepEqual(edited.valueFields, [3])
  assert.deepEqual(edited.seriesToCategory, { 3: [2] })
  assert.deepEqual(edited.options.series[3], { nameField: 0, dataPoints: { 0: { color: '#ff0000' } } })
  assert.equal(edited.data.cells['2:3'].formula, '=A3*2')
  const removed = planWorkbookAxisStructureCommand(result.workbook, sheetId, [{ axis: 'column', kind: 'delete', start: 3, count: 1 }])
  const withoutSeries = readDocumentChartGridWorkbook(chart, removed.workbook, sheetId, 'en-US')
  assert.deepEqual(withoutSeries.valueFields, [])
  assert.deepEqual(withoutSeries.options.series, {})
  assert.deepEqual(withoutSeries.seriesToCategory, {})
})

test('a changed grid commits via one document transaction and follows edit permissions', () => {
  const { model, chart } = chartAndDocument()
  const studio = new OfficeStudio({ document: model })
  const document = FOffice.newAPI(studio).getDocument(model.id)
  assert.ok(document)
  const workbook = createDocumentChartGridWorkbook(chart.data, 'grid-detached')
  const point = { blockId: model.blocks[0].id, offset: 0 }
  const selection = { anchor: point, focus: point }
  try {
    workbook.sheets[0].cells['1:2'] = createCell(1, 2, 0.5)
    const recalculated = recalculateWorkbookFormulas(workbook).workbook
    const edited = readDocumentChartGridWorkbook(chart, recalculated, workbook.activeSheetId, 'en-US')
    const pending = documentChartReplacementPatch(chart, edited)
    assert.equal(studio.editor.history.units[model.id]?.undo.length ?? 0, 0)
    assert.deepEqual(document.getModel().charts[0].data, chart.data)
    assert.equal(document.executeCommand({ id: 'doc.command.update-chart', chartId: chart.id, patch: pending }, selection).changed, true)
    const history = studio.editor.history.units[model.id]
    assert.equal(history.undo.length, 1)
    assert.equal(document.getModel().charts[0].data.records[0][1], 1)
    document.undo()
    assert.deepEqual(document.getModel().charts[0].data, chart.data)
    document.redo()
    assert.deepEqual(document.getModel().charts[0].data.cells, edited.data.cells)
    document.setPermissionRules([{ id: 'no-edit', scope: 'entity', targetId: chart.id, action: 'edit', effect: 'deny',
      userIds: [document.getCurrentUserId()] }])
    const baseline = history.undo.length
    assert.throws(() => document.executeCommand({ id: 'doc.command.update-chart', chartId: chart.id, patch: { data: chart.data } }, selection))
    assert.equal(history.undo.length, baseline)
    assert.equal(document.getModel().charts[0].data.records[0][1], 1)
  } finally { studio.dispose() }
})


test('refresh reads only the active embedded package into a draft and releases the worker on error', async () => {
  const { chart, workbook } = refreshFixture()
  const source = chart.metadata.officeDocumentChartSource
  const part = { partName: 'word/embeddings/Metrics.xlsx', dataBase64: 'AQIDBA==',
    contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }
  Object.assign(source, { version: 1, package: { version: 1, parts: [{ ...part, partName: 'word/embeddings/older.xlsx', dataBase64: 'AA==' }, part] } })
  assert.equal(canRefreshDocumentChartFromEmbeddedWorkbook(chart), false)
  source.embeddedWorkbookPartName = part.partName
  let disposed = 0
  const factory = () => ({ async parse(file) {
    assert.equal(file.name, 'Metrics.xlsx')
    assert.equal(file.size, 4)
    assert.deepEqual([...new Uint8Array(await file.arrayBuffer())], [1, 2, 3, 4])
    return { kind: 'workbook', model: workbook, fileName: file.name }
  }, dispose() { disposed++ } })
  const data = await loadDocumentChartEmbeddedWorkbookData(chart, factory, 'en-US')
  assert.equal(data.records[0][1], 0.75)
  assert.equal(chart.data.records[0][1], 0.25)
  await assert.rejects(loadDocumentChartEmbeddedWorkbookData(chart, factory, 'en-US', { memoryBudgetBytes: 2 }))
  part.dataBase64 = 'AQI!BA=='
  await assert.rejects(loadDocumentChartEmbeddedWorkbookData(chart, factory, 'en-US'))
  await assert.rejects(loadDocumentChartEmbeddedWorkbookData(chart, factory, 'en-US', { signal: AbortSignal.abort() }))
  assert.equal(disposed, 3)
  source.package.parts.push({ ...part })
  assert.equal(canRefreshDocumentChartFromEmbeddedWorkbook(chart), false)
  source.embeddedWorkbookPartName = 'https://example.invalid/Metrics.xlsx'
  assert.equal(canRefreshDocumentChartFromEmbeddedWorkbook(chart), false)
})


function embeddedChartSession({ ambiguous = false } = {}) {
  const { chart, model, workbook } = refreshFixture()
  const part = { partName: 'word/embeddings/Metrics.xlsx', dataBase64: 'AQIDBA==',
    contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }
  const older = { ...part, partName: ambiguous ? part.partName : 'word/embeddings/obsolete.xlsx', dataBase64: 'AA==' }
  Object.assign(chart.metadata.officeDocumentChartSource, { version: 1, embeddedWorkbookPartName: part.partName,
    package: { version: 1, parts: [older, part] } })
  const started = Promise.withResolvers(), release = Promise.withResolvers()
  const calls = { opened: 0, disposed: 0 }
  const studio = new OfficeStudio({ document: model, parserFactory: () => {
    calls.opened++
    return {
      async parse(file, context) {
        const bytes = [...new Uint8Array(await file.arrayBuffer())]
        started.resolve({ name: file.name, bytes, context })
        await release.promise
        // Simulate a late reply even if the caller already cancelled the request.
        return { kind: 'workbook', model: { ...workbook, id: context.unitId }, fileName: file.name, size: file.size,
          format: 'xlsx', parserVersion: 'draft', capabilities: [], diagnostics: [], stats: {} }
      },
      dispose() { calls.disposed++ },
    }
  } })
  studio.activateDocument(model.id)
  const document = FOffice.newAPI(studio).getDocument(model.id), native = document.getChart(chart.id)
  const waitForRead = pending => Promise.race([started.promise, pending.then(() => assert.fail('published before parse completed'))])
  return { document, native, waitForRead, release: release.resolve, calls,
    history: () => studio.editor.history.units[model.id]?.undo.length ?? 0,
    current: () => document.getModel().charts[0], dispose() { release.resolve(); studio.dispose() } }
}

test('FDocumentChart refreshes the bound embedded workbook in a single undoable edit', async () => {
  const session = embeddedChartSession(), { native, document, calls, current, history } = session
  try {
    const initial = current().data, revision = document.getModelRevision()
    assert.equal(native.canRefreshDataFromEmbeddedWorkbook(), true)
    assert.equal(calls.opened, 0)
    const pending = native.refreshDataFromEmbeddedWorkbook()
    const { name, bytes, context } = await session.waitForRead(pending)
    assert.equal(name, 'Metrics.xlsx')
    assert.deepEqual(bytes, [1, 2, 3, 4])
    assert.equal(context.unitId, document.id)
    assert.equal(context.baseRevision, revision)
    assert.equal(history(), 0)
    assert.equal(current().data.records[0][1], 0.25)
    session.release()
    assert.equal(await pending, true)
    assert.deepEqual(calls, { opened: 1, disposed: 1 })
    assert.equal(history(), 1)
    const refreshed = current().data
    assert.equal(refreshed.fields[1], 'Current values')
    assert.deepEqual(refreshed.records, [['East', 0.75, 0.125], ['West', 0.5, null]])
    assert.equal(refreshed.cells['1:1'].numberFormat, '0.0%')
    document.undo()
    assert.equal(history(), 0)
    assert.deepEqual(current().data, initial)
    assert.equal(native.canRefreshDataFromEmbeddedWorkbook(), true)
    document.redo()
    assert.deepEqual(current().data, refreshed)
    assert.equal(history(), 1)
    assert.equal(calls.opened, 1)
  } finally { session.dispose() }
})

test('FDocumentChart rejects an ambiguous workbook before starting the parser', async () => {
  const session = embeddedChartSession({ ambiguous: true })
  try {
    assert.equal(session.native.canRefreshDataFromEmbeddedWorkbook(), false)
    assert.equal(session.native.canRefreshDataFromWorkbook(), true)
    await assert.rejects(session.native.refreshDataFromEmbeddedWorkbook(), /嵌入工作簿/)
    assert.equal(session.calls.opened, 0)
    assert.equal(session.history(), 0)
  } finally { session.dispose() }
})

test('FDocumentChart cancels an embedded refresh before dispatch or during parsing without appending history', async () => {
  const session = embeddedChartSession(), controller = new AbortController()
  try {
    const before = session.document.getModelRevision()
    await assert.rejects(session.native.refreshDataFromEmbeddedWorkbook({ signal: AbortSignal.abort() }))
    assert.equal(session.calls.opened, 0)
    const pending = session.native.refreshDataFromEmbeddedWorkbook({ signal: controller.signal })
    const { context } = await session.waitForRead(pending)
    const rejection = assert.rejects(pending, error => error.code === 'CANCELLED')
    controller.abort()
    await rejection
    assert.equal(context.signal.aborted, true)
    session.release()
    await Promise.resolve()
    assert.deepEqual(session.calls, { opened: 1, disposed: 1 })
    assert.equal(session.document.getModelRevision(), before)
    assert.equal(session.current().data.records[0][1], 0.25)
    assert.equal(session.history(), 0)
  } finally { session.dispose() }
})

test('FDocumentChart discards stale embedded data and preserves the intervening chart command', async () => {
  const session = embeddedChartSession(), { native, document, current, history } = session
  try {
    const pending = native.refreshDataFromEmbeddedWorkbook({ mode: 'duplicateIfShared' })
    const { context } = await session.waitForRead(pending)
    await native.setSize(412, 250)
    assert.notEqual(document.getModelRevision(), context.baseRevision)
    const rejection = assert.rejects(pending, error => error.code === 'PARSE_STALE_RESULT')
    session.release()
    await rejection
    assert.equal(session.calls.disposed, 1)
    assert.equal(history(), 1)
    assert.equal(current().geometry.width, 412)
    assert.equal(current().data.records[0][1], 0.25)
    document.undo()
    assert.equal(current().geometry.width, 360)
    assert.equal(history(), 0)
  } finally { session.dispose() }
})


test('embedded refresh follows the currently bound relationship and rejects switched owners and aliased workbook paths', () => {
  const { chart } = refreshFixture()
  const source = chart.metadata.officeDocumentChartSource
  const book = { partName: 'word/embeddings/Metrics.xlsx', dataBase64: 'AQIDBA==',
    contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }
  const binding = { id: 'active', external: false, target: '../embeddings/Metrics.xlsx',
    kind: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package' }
  const root = { partName: 'word/charts/chart.xml', contentType: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
    relationships: [binding] }
  Object.assign(source, { version: 1, chartPartName: root.partName, embeddedWorkbookPartName: book.partName,
    embeddedWorkbookRelationshipId: binding.id, package: { version: 1, parts: [root, book] } })
  const can = () => canRefreshDocumentChartFromEmbeddedWorkbook(chart)
  assert.equal(can(), true)
  for (const patch of [{ external: true }, { id: 'old' }, { kind: 'image' }, { target: '../embeddings/old.xlsx' },
    { target: '../../../word/embeddings/Metrics.xlsx' }, { target: '../embeddings/%2fMetrics.xlsx' }]) {
    root.relationships = [{ ...binding, ...patch }]
    assert.equal(can(), false)
  }
  root.relationships = [binding, { ...binding }]
  assert.equal(can(), false)
  root.relationships = [{ ...binding, target: '/word/embeddings/%4Detrics.xlsx',
    kind: 'http://purl.oclc.org/ooxml/officeDocument/relationships/package' }]
  assert.equal(can(), true)
  source.package.parts.push({ ...book, partName: 'word/embeddings/%4Detrics.xlsx' })
  assert.equal(can(), false)
})
