import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createCell, createBlankDocument, createBlankSheet, createBlankWorkbook } from '../src/domain/model.ts'
import { drawingAffineFromFrame } from '../src/domain/drawing-affine.ts'
import { createDocumentChartGridWorkbook, readDocumentChartGridWorkbook } from '../src/features/document/charts/document-chart-grid.ts'
import { normalizeDocumentCharts, setDocumentChartAtom } from '../src/features/document/charts/document-chart-model.ts'
import { documentChartReplacementPatch } from '../src/features/document/charts/document-chart-settings.ts'
import { canEditDocumentChartEmbeddedWorkbook, openDocumentChartEmbeddedWorkbook, applyDocumentChartEmbeddedWorkbook, canRefreshDocumentChartFromEmbeddedWorkbook, loadDocumentChartEmbeddedWorkbookData, refreshDocumentChartFromWorkbook } from '../src/features/document/charts/document-chart-workbook-refresh.ts'
import { planWorkbookAxisStructureCommand } from '../src/features/sheet-workbench/sheet-axis-structure-command.ts'
import { recalculateWorkbookFormulas } from '../src/features/formula/formula-engine.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'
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

function bubbleRefreshFixture() {
  const { chart, workbook } = refreshFixture()
  const first = 'native-series-1', last = 'native-series-2'
  chart.type = 'bubble'
  chart.seriesToCategory = {}
  chart.data = {
    fields: ['X', 'Y', 'Size', 'Series', 'First', 'Last', 'Error +', 'Error -'], date1904: true,
    records: [[1, 2, 1, first, null, null, 15, 17], [3, 4, 6, last, null, null, null, null]],
    formattedRecords: [Array(8).fill(null), [null, null, '6.0', null, null, null, null, null]],
    cells: { '2:2': { numberFormat: '0.0' }, '1:6': { numberFormat: '0%' } },
  }
  chart.options = {
    mapping: { bubble: { xIndex: 0, yIndex: 1, sizeIndex: 2, seriesIndex: 3 } },
    namedSeries: [{ name: first, style: { nameField: 4 } }, { name: last, style: { nameField: 5 } }],
    errorBars: [{ seriesIndex: 1, seriesName: first, direction: 'y', valueType: 'cust', type: 'both', plusIndex: 6, minusIndex: 7 }],
  }
  const point = (seriesName, field, formula) => ({ seriesName, seriesField: 1, fields: [field], formula,
    kind: field === 4 || field === 5 ? 'header' : 'points', ...(seriesName === first ? { implicitSize: true } : {}) })
  const refs = chart.metadata.officeDocumentChartSource.dataReferences = [
    point(last, 5, 'Data!B1'), point(last, 0, 'Data!B4'), point(last, 1, 'Data!B3'),
    point(first, 4, 'Data!B1'), point(first, 0, 'Data!C2:D2'), point(first, 1, 'Data!B2:B3'), point(first, 6, 'Data!B2:B4'),
  ]
  workbook.sheets[0].cells['1:2'] = createCell(1, 2, 8)
  workbook.sheets[0].cells['1:3'] = createCell(1, 3, 9)
  return { chart, workbook, first, last, refs }
}

test('native bubble refresh keeps duplicate captions independent and remaps literals, custom errors and sparse cells', async () => {
  const { chart, workbook, first, last, refs } = bubbleRefreshFixture()
  const refresh = () => refreshDocumentChartFromWorkbook(chart, workbook, 'Metrics.xlsx', 'en-US')
  const data = await refresh()
  assert.deepEqual(data.fields.slice(4, 6), ['Current values', 'Current values'])
  assert.deepEqual(data.records, [
    [8, 0.75, 1, first, null, null, 0.75, 17],
    [9, 0.5, 1, first, null, null, 0.5, null],
    [100, 0.5, 6, last, null, null, null, null],
  ])
  assert.equal(data.formattedRecords[2][2], '6.0')
  assert.deepEqual(data.cells, { '1:1': { numberFormat: '0.0%' }, '1:6': { numberFormat: '0.0%' }, '3:2': { numberFormat: '0.0' } })
  chart.data = data
  refs[4].formula = 'Data!C2'
  refs[5].formula = 'Data!B3'
  const reduced = await refresh()
  assert.deepEqual(reduced.records.map(row => row[3]), [first, last])
  assert.equal(reduced.cells['2:2'].numberFormat, '0.0')
  assert.equal(reduced.cells['3:2'], undefined)
  assert.equal(reduced.records[1][6], null)
})

test('native bubble refresh rejects stale identities, duplicate fields and cross-series custom errors', async () => {
  for (const change of [
    ({ refs }) => { delete refs[0].seriesName },
    ({ refs }) => { refs[0].fields = [4] },
    ({ refs }) => { refs.push({ ...refs[1] }) },
    ({ refs, last }) => { refs[6] = { ...refs[6], seriesName: last, implicitSize: false } },
    ({ refs }) => { refs[4].fields = [3] },
    ({ chart }) => { chart.data.records[0][3] = 'stale' },
  ]) {
    const fixture = bubbleRefreshFixture()
    change(fixture)
    await assert.rejects(refreshDocumentChartFromWorkbook(fixture.chart, fixture.workbook, 'Metrics.xlsx', 'en-US'), /图表/)
  }
})

function linkedPrices(target = 'file:///D:/Sales/Prices.xlsx') {
  return { relationshipId: 'source', relationships: [{ id: 'source', target,
    kind: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath' }],
    sheetNames: ['Data'], definedNames: [], sheets: [{ sheetId: 0, cells: [
      { row: 1, col: 1, kind: 'n', value: '41' }, { row: 2, col: 1, kind: 'n', value: '57' },
    ] }] }
}

test('cached document chart link slots resolve the requested file and respect external source permissions', async () => {
  const { chart, workbook } = refreshFixture()
  const points = chart.metadata.officeDocumentChartSource.dataReferences[1]
  workbook.externalLinks = { links: [linkedPrices()] }
  const read = context => refreshDocumentChartFromWorkbook(chart, workbook, 'Metrics.xlsx', 'en-US', context)
  for (const caption of ['[Prices.xlsx]Data', '[1]Data', "'D:\\Sales\\[Prices.xlsx]Data'"]) {
    points.formula = caption + '!$B$2:$B$3'
    assert.deepEqual((await read()).records.map(row => row[1]), [41, 57])
    await assert.rejects(read({ assertNativeSourceRead(id) {
      if (id !== workbook.sheets[0].id) throw new Error('linked access denied')
    } }), /linked access denied/)
  }
  workbook.externalLinks = { links: [linkedPrices(), linkedPrices('file:///D:/Reports/Prices.xlsx')] }
  assert.deepEqual((await read()).records.map(row => row[1]), [41, 57])
  for (const caption of ['[Prices.xlsx]Data', '[3]Data', "'D:\\Unknown\\[Prices.xlsx]Data'"]) {
    points.formula = caption + '!$B$2:$B$3'
    await assert.rejects(read(), /无法解析/)
  }
})

test('chart names with an explicit path never borrow a namesake from the selected file', async () => {
  const { chart, workbook } = refreshFixture()
  const points = chart.metadata.officeDocumentChartSource.dataReferences[1]
  const read = file => refreshDocumentChartFromWorkbook(chart, workbook, file, 'en-US')
  const prices = linkedPrices('file:///D:/Sales/Metrics.xlsx')
  prices.definedNames = [{ name: 'LiveValues', refersTo: 'Data!$B$2:$B$3' }]
  for (const caption of ["'D:\\Sales\\Metrics.xlsx'", "'D:\\Sales\\[Metrics.xlsx]'"]) {
    points.formula = caption + '!LiveValues'
    delete workbook.externalLinks
    await assert.rejects(read('Metrics.xlsx'), /无法解析/)
    assert.deepEqual((await read('file:///D:/Sales/Metrics.xlsx')).records.map(row => row[1]), [0.75, 0.5])
    workbook.externalLinks = { links: [prices] }
    assert.deepEqual((await read('D:/Other/Metrics.xlsx')).records.map(row => row[1]), [41, 57])
    workbook.externalLinks.links.push(structuredClone(prices))
    await assert.rejects(read('Metrics.xlsx'), /无法解析/)
  }
})

test('3-D aggregate arguments include intervening sheets in formula reads without rewriting native source', async () => {
  const { chart, workbook } = refreshFixture()
  const points = chart.metadata.officeDocumentChartSource.dataReferences[1]
  const middle = createBlankSheet('Middle'), last = createBlankSheet("O'Brien")
  workbook.sheets.push(middle, last)
  middle.cells['1:0'] = createCell(1, 0, 'M')
  last.cells['1:0'] = createCell(1, 0, 'L')
  const read = context => refreshDocumentChartFromWorkbook(chart, workbook, 'Metrics.xlsx', 'en-US', context)
  const original = "OFFSET(Data!$B$2,0,0,COUNTA('[Metrics.xlsx]Data:O''Brien'!$A$2),1)"
  points.formula = original
  assert.deepEqual((await read()).records.map(row => row[1]), [0.75, 0.5, 100])
  assert.equal(points.formula, original)
  await assert.rejects(read({ assertNativeSourceRead(id) {
    if (id === middle.id) throw new Error('middle sheet denied')
  } }), /middle sheet denied/)
  for (const bad of [original.replace("O''Brien", 'Gone'), original.replace('$A$2', '$A$2+1'), original.replace('COUNTA', 'ROWS')]) {
    points.formula = bad
    await assert.rejects(read(), /三维引用/)
  }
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

test('pre-ID workbook refresh honours both the story and chart edges when present', async () => {
  const { chart } = refreshFixture()
  const source = chart.metadata.officeDocumentChartSource
  const ns = 'http://purl.oclc.org/ooxml/officeDocument/relationships'
  const book = { partName: 'word/embeddings/Metrics.xlsx', dataBase64: 'AQIDBA==',
    contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }
  const active = { id: 'active', external: false, kind: `${ns}/package`, target: '../embeddings/Metrics.xlsx' }
  const root = { partName: 'word/charts/chart1.xml', contentType: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
    relationships: [active] }
  const story = { id: 'story', external: false, kind: `${ns}/chart`, target: 'charts/%63hart1.xml' }
  const packet = { version: 1, ownerPart: 'word/header1.xml', relationships: [story], parts: [book, root] }
  Object.assign(source, { version: 1, chartPartName: root.partName, embeddedWorkbookPartName: book.partName, package: packet })
  const can = () => canRefreshDocumentChartFromEmbeddedWorkbook(chart)
  assert.equal(can(), true)
  for (const patch of [{ external: true }, { target: 'charts/other.xml' }, { kind: `${ns}/image` }]) {
    packet.relationships = [{ ...story, ...patch }]
    assert.equal(can(), false)
  }
  packet.relationships = [story]
  for (const patch of [{ external: true }, { target: '../embeddings/old.xlsx' }, { kind: `${ns}/image` }, { id: '' }]) {
    root.relationships = [{ ...active, ...patch }]
    assert.equal(can(), false)
  }
  root.relationships = [active, { ...active, id: 'duplicate', target: '/word/embeddings/%4Detrics.xlsx' }]
  assert.equal(can(), false)
  let opened = false
  await assert.rejects(loadDocumentChartEmbeddedWorkbookData(chart, () => { opened = true }, 'en-US'), RangeError)
  assert.equal(opened, false)
  source.embeddedWorkbookRelationshipId = 'active'
  assert.equal(can(), true)
  root.relationships = [active, { ...active, kind: `${ns}/image` }]
  assert.equal(can(), false)
  delete source.embeddedWorkbookRelationshipId
  delete source.chartPartName
  delete packet.relationships
  delete packet.ownerPart
  assert.equal(can(), false)
  packet.parts = [book]
  assert.equal(can(), true)
})

import { linkedDocumentChartWorkbook, loadDocumentChartLinkedWorkbookData } from '../src/features/document/charts/document-chart-workbook-refresh.ts'

function editableEmbeddedBook() {
  const { chart, model, workbook } = refreshFixture()
  const source = chart.metadata.officeDocumentChartSource
  const base = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
  const book = { partName: 'word/embeddings/Metrics.xlsx', dataBase64: 'AQIDBA==',
    contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }
  const root = { partName: 'word/charts/chart.xml', contentType: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
    relationships: [{ id: 'book', external: false, kind: base + 'package', target: '../embeddings/Metrics.xlsx' }] }
  Object.assign(source, { version: 1, baseline: { data: chart.data }, nativeChartXml: '<chartSpace/>',
    chartPartName: root.partName, embeddedWorkbookPartName: book.partName, embeddedWorkbookRelationshipId: 'book',
    package: { version: 1, ownerPart: 'word/document.xml', parts: [root, book],
      relationships: [{ id: 'chart', external: false, kind: base + 'chart', target: 'charts/chart.xml' }] } })
  return { chart, model, workbook, source, root, book }
}

test('linked chart updates require the exact externalData edge and a current authorized host reader', async () => {
  const { chart, workbook, source, root } = editableEmbeddedBook()
  const target = 'https://office.example.test/data/Metrics.xlsx'
  const edge = root.relationships[0]
  edge.target = target
  edge.external = true
  delete source.embeddedWorkbookPartName
  delete source.embeddedWorkbookRelationshipId
  assert.equal(linkedDocumentChartWorkbook(chart), undefined)
  source.linkedWorkbookRelationshipId = edge.id
  const file = { name: 'Metrics.xlsx', size: 4, async arrayBuffer() { return Uint8Array.of(1, 2, 3, 4).buffer } }
  const calls = []
  const reader = async request => {
    assert.equal(request.target, target)
    assert.equal(request.chartId, chart.id)
    calls.push('host')
    return file
  }
  const parser = () => ({ async parse(input) {
    calls.push('parse')
    assert.deepEqual([...new Uint8Array(await input.arrayBuffer())], [1, 2, 3, 4])
    return { kind: 'workbook', fileName: input.name, model: workbook }
  }, dispose() { calls.push('dispose') } })
  const read = (resolve = reader, options) => loadDocumentChartLinkedWorkbookData(chart, resolve, parser, 'en-US', options)
  assert.equal((await read()).records[0][1], 0.75)
  assert.deepEqual(calls, ['host', 'parse', 'dispose'])
  root.relationships.push({ ...edge })
  await assert.rejects(read(), /绑定无效/)
  root.relationships.pop()
  await assert.rejects(read(reader, { signal: AbortSignal.abort() }))
  const controller = new AbortController()
  const blocked = read(async () => {
    controller.abort(new Error('source cancelled'))
    return new Promise(() => {})
  }, { signal: controller.signal })
  await assert.rejects(blocked, /source cancelled/)
  const waiting = new AbortController()
  const staleFile = { ...file, arrayBuffer() {
    waiting.abort(new Error('cancelled during file read'))
    return new Promise(() => {})
  } }
  await assert.rejects(read(async () => staleFile, { signal: waiting.signal }), /cancelled during file read/)
  await assert.rejects(read(reader, { assertCurrent() { throw new Error('revoked') } }), /revoked/)
  await assert.rejects(read(async () => { edge.target += '?new'; return file }), /已变化/)
  edge.target = target
  assert.deepEqual(calls, ['host', 'parse', 'dispose', 'parse', 'dispose'])
  await assert.rejects(read(async () => ({ ...file, size: 5 })), /长度/)
  assert.equal(calls.at(-1), 'dispose')
  edge.target = 'file:///D:/Metrics.xlsx'
  assert.equal(linkedDocumentChartWorkbook(chart), undefined)
})

test('editing an actual XLSX refreshes from the exported bytes and retains original relationship identity', async () => {
  const { chart, workbook, source, book } = editableEmbeddedBook()
  const reads = [], released = []
  const parser = () => ({ async parse(file) {
    reads.push([...new Uint8Array(await file.arrayBuffer())])
    return { kind: 'workbook', model: workbook, fileName: file.name }
  }, dispose() { released.push('parser') } })
  const writer = () => ({ async exportModel(kind, model, options) {
    assert.equal(kind, 'workbook'); assert.equal(model, workbook); assert.equal(options.format, 'xlsx')
    return { bytes: Uint8Array.of(5, 6, 7, 8), warnings: [] }
  }, dispose() { released.push('writer') } })
  assert.equal(canEditDocumentChartEmbeddedWorkbook(chart), true)
  const actual = await openDocumentChartEmbeddedWorkbook(chart, parser)
  actual.sheets[0].cells['1:1'] = createCell(1, 1, 0.875)
  const edited = await applyDocumentChartEmbeddedWorkbook(chart, actual, parser, writer, 'en-US')
  assert.equal(edited.data.records[0][1], 0.875)
  const next = edited.metadata.officeDocumentChartSource
  assert.equal(next.package.parts[1].dataBase64, 'BQYHCA==')
  assert.equal(next.embeddedWorkbookEdit.partName, book.partName)
  assert.equal(next.embeddedWorkbookRelationshipId, source.embeddedWorkbookRelationshipId)
  assert.equal(book.dataBase64, 'AQIDBA==')
  assert.deepEqual(reads, [[1, 2, 3, 4], [5, 6, 7, 8]])
  assert.deepEqual(released, ['parser', 'parser', 'writer'])
})

test('workbook editing rejects shared bindings, abort, warnings and loss of edit permission before readback', async () => {
  const { chart, workbook, root, book } = editableEmbeddedBook()
  root.relationships.push({ ...root.relationships[0], id: 'duplicate' })
  assert.equal(canEditDocumentChartEmbeddedWorkbook(chart), false)
  root.relationships.pop()
  let released = 0, allowed = true
  const parser = () => assert.fail('must not parse')
  await assert.rejects(openDocumentChartEmbeddedWorkbook(chart, parser, { signal: AbortSignal.abort() }))
  for (const warn of [true, false]) {
    const writer = () => ({ async exportModel() { allowed = warn; return { warnings: warn ? [{ message: 'lossy' }] : [], bytes: Uint8Array.of(1) } },
      dispose() { released++ } })
    await assert.rejects(applyDocumentChartEmbeddedWorkbook(chart, workbook, parser, writer, 'en-US',
      { assertCurrent() { if (!allowed) throw new Error('access revoked') } }), warn ? /lossy/ : /access revoked/)
  }
  assert.equal(released, 2)
  assert.equal(book.dataBase64, 'AQIDBA==')
})

function embeddedEditSession({ shared = false, beforeExport, pointsFormula, legacyId = false } = {}) {
  const { model, chart, workbook, root } = editableEmbeddedBook()
  if (legacyId) delete chart.metadata.officeDocumentChartSource.embeddedWorkbookRelationshipId
  if (pointsFormula) chart.metadata.officeDocumentChartSource.dataReferences[1].formula = pointsFormula
  if (shared) root.relationships.push({ ...root.relationships[0], id: 'other' })
  const calls = { reads: [], writes: [], disposed: [] }
  let exported
  const studio = new OfficeStudio({ document: model,
    parserFactory: () => ({
      async parse(file, context) {
        const bytes = [...new Uint8Array(await file.arrayBuffer())]
        calls.reads.push(bytes)
        assert.equal(file.name, 'Metrics.xlsx')
        assert.equal(context.unitId, model.id)
        const parsed = structuredClone(bytes[0] === 1 ? workbook : exported)
        return { kind: 'workbook', model: { ...parsed, id: context.unitId }, fileName: file.name, size: file.size,
          format: 'xlsx', parserVersion: 'draft', capabilities: [], diagnostics: [], stats: {} }
      },
      dispose() { calls.disposed.push('parser') },
    }),
    writerFactory: () => ({
      async exportModel(kind, draft, options) {
        assert.equal(kind, 'workbook')
        assert.equal(options.format, 'xlsx')
        calls.writes.push(options.modelRevision)
        exported = structuredClone(draft)
        await beforeExport?.(options)
        return { bytes: Uint8Array.of(5, 6, 7, 8), warnings: [],
          context: createWasmTaskControl('export', crypto.randomUUID(), draft.id, options.modelRevision, options.budget),
          metrics: { elapsedMs: 0,
            boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0, rustBufferClones: 0, controlDtoConversions: 0, jsonConversions: 0 },
            transport: { inputTransfers: 0, inputBytes: 0, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 0 } } }
      },
      dispose() { calls.disposed.push('writer') },
    }),
  })
  studio.activateDocument(model.id)
  const document = FOffice.newAPI(studio).getDocument(model.id)
  const current = () => document.getModel().charts[0]
  return { document, native: document.getChart(chart.id), current, calls,
    bytes: () => current().metadata.officeDocumentChartSource.package.parts[1].dataBase64,
    history: () => studio.editor.history.units[model.id]?.undo.length ?? 0, dispose: () => studio.dispose() }
}

test('FDocumentChart edits a detached embedded workbook through the host writer in one undoable transaction', async () => {
  const session = embeddedEditSession(), controller = new AbortController()
  const { native, document, current, history, calls, bytes } = session
  try {
    const revision = document.getModelRevision()
    assert.equal(native.canEditEmbeddedWorkbook(), true)
    assert.deepEqual(calls.reads, [])
    let draft
    const applied = await native.editEmbeddedWorkbook(async workbook => {
      draft = workbook
      assert.equal(workbook.sheets[0].name, 'Data')
      assert.equal(workbook.metadata.definedNames[0].name, 'LiveValues')
      workbook.sheets[0].cells['1:1'] = createCell(1, 1, 0.875)
      await Promise.resolve()
      assert.equal(history(), 0)
      assert.equal(current().data.records[0][1], 0.25)
      assert.equal(bytes(), 'AQIDBA==')
    }, { signal: controller.signal })
    assert.equal(applied, true)
    draft.sheets[0].cells['1:1'] = createCell(1, 1, 42)
    assert.equal(history(), 1)
    assert.equal(current().data.records[0][1], 0.875)
    assert.equal(bytes(), 'BQYHCA==')
    assert.equal(current().metadata.officeDocumentChartSource.embeddedWorkbookRelationshipId, 'book')
    assert.deepEqual(calls.disposed, ['parser', 'writer', 'parser'])
    document.undo()
    assert.equal(history(), 0)
    assert.equal(bytes(), 'AQIDBA==')
    assert.equal(current().data.records[0][1], 0.25)
    document.redo()
    assert.equal(history(), 1)
    assert.equal(bytes(), 'BQYHCA==')
    assert.equal(current().data.records[0][1], 0.875)
    assert.deepEqual(calls.writes, [revision])
    assert.deepEqual(calls.reads, [[1, 2, 3, 4], [5, 6, 7, 8]])
  } finally { session.dispose() }
})

test('FDocumentChart refuses shared XLSX edits and legacy unproven owners before opening a draft', async () => {
  for (const session of [embeddedEditSession({ shared: true }), embeddedChartSession()]) {
    try {
      assert.equal(session.native.canEditEmbeddedWorkbook(), false)
      await assert.rejects(session.native.editEmbeddedWorkbook(() => assert.fail('unbound callback')), /嵌入工作簿/)
      assert.equal(session.calls.opened ?? session.calls.reads.length, 0)
      assert.equal(session.history(), 0)
    } finally { session.dispose() }
  }
})

test('FDocumentChart discards false, throwing, aborted and stale callbacks before dispatching the writer', async () => {
  const session = embeddedEditSession(), { native, document, current, calls, history } = session
  try {
    const revision = document.getModelRevision()
    await assert.rejects(native.editEmbeddedWorkbook(() => assert.fail('aborted callback'), { signal: AbortSignal.abort() }))
    assert.equal(calls.reads.length, 0)
    assert.equal(await native.editEmbeddedWorkbook(async workbook => {
      workbook.sheets[0].cells['1:1'] = createCell(1, 1, 123)
      return false
    }), false)
    await assert.rejects(native.editEmbeddedWorkbook(async () => { throw new Error('discard draft') }), /discard draft/)
    const abort = new AbortController()
    await assert.rejects(native.editEmbeddedWorkbook(async () => {
      await Promise.resolve()
      abort.abort()
    }, { signal: abort.signal }), error => error.name === 'AbortError')
    assert.equal(document.getModelRevision(), revision)
    assert.equal(history(), 0)
    await assert.rejects(native.editEmbeddedWorkbook(async () => { await native.setSize(412, 250) }), /版本已变化/)
    assert.equal(current().geometry.width, 412)
    assert.equal(history(), 1)
    assert.equal(session.bytes(), 'AQIDBA==')
    assert.equal(current().data.records[0][1], 0.25)
    assert.deepEqual(calls.writes, [])
    assert.deepEqual(calls.disposed, Array(4).fill('parser'))
  } finally { session.dispose() }
})

test('FDocumentChart abort during host export discards a late XLSX response without parsing or committing it', async () => {
  const start = Promise.withResolvers(), finish = Promise.withResolvers(), abort = new AbortController()
  const session = embeddedEditSession({ beforeExport(options) { start.resolve(options.signal); return finish.promise } })
  try {
    const pending = session.native.editEmbeddedWorkbook(async workbook => {
      workbook.sheets[0].cells['1:1'] = createCell(1, 1, 123)
    }, { signal: abort.signal })
    const backend = await Promise.race([start.promise, pending.then(() => assert.fail('early commit'))])
    const cancelled = assert.rejects(pending, error => error.code === 'CANCELLED')
    abort.abort()
    finish.resolve()
    await cancelled
    assert.equal(backend.aborted, true)
    assert.deepEqual(session.calls.disposed, ['parser', 'writer'])
    assert.equal(session.calls.reads.length, 1)
    assert.equal(session.history(), 0)
    assert.equal(session.bytes(), 'AQIDBA==')
  } finally { finish.resolve(); session.dispose() }
})

test('FDocumentChart drops an exported workbook when the document changes while writing', async () => {
  const start = Promise.withResolvers(), finish = Promise.withResolvers()
  const session = embeddedEditSession({ beforeExport() { start.resolve(); return finish.promise } })
  try {
    const pending = session.native.editEmbeddedWorkbook(async workbook => {
      workbook.sheets[0].cells['1:1'] = createCell(1, 1, 12)
    })
    await Promise.race([start.promise, pending.then(() => assert.fail('early commit'))])
    await session.native.setSize(412, 250)
    const rejected = assert.rejects(pending, error => error.code === 'EXPORT_STALE_RESULT')
    finish.resolve()
    await rejected
    assert.equal(session.current().geometry.width, 412)
    assert.equal(session.current().data.records[0][1], 0.25)
    assert.equal(session.history(), 1)
    assert.equal(session.bytes(), 'AQIDBA==')
    assert.equal(session.calls.reads.length, 1)
    assert.deepEqual(session.calls.disposed, ['parser', 'writer'])
  } finally { finish.resolve(); session.dispose() }
})


test('embedded chart rename follows the original sheet id, including workbook qualifiers and escaped names', async () => {
  const session = embeddedEditSession()
  const { native, document, current, history } = session
  try {
    const original = current().metadata.officeDocumentChartSource.dataReferences.map(item => item.formula)
    assert.equal(await native.editEmbeddedWorkbook(async workbook => {
      const [sheet] = workbook.sheets
      sheet.name = "Q1 O'Brien"
      // The callback controls formulas and defined names in the workbook itself.
      workbook.metadata.definedNames[0].refersTo = "='Q1 O''Brien'!$B$2:$B$3"
      const replacement = structuredClone(sheet)
      replacement.id = 'different-owner'
      replacement.name = 'Data'
      replacement.cells['1:0'] = createCell(1, 0, 'wrong sheet')
      workbook.sheets.push(replacement)
    }), true)
    const source = current().metadata.officeDocumentChartSource
    assert.equal(history(), 1)
    assert.equal(current().data.records[0][0], 'East')
    assert.deepEqual(source.dataReferences.map(item => item.formula), [
      "'[Metrics.xlsx]Q1 O''Brien'!$B$1", 'Metrics.xlsx!LiveValues', "'Q1 O''Brien'!$A$2:$A$3",
    ])
    assert.deepEqual(source.embeddedWorkbookEdit.formulaRenames.map(item => item.original), [original[0], original[2]])
    document.undo()
    assert.deepEqual(current().metadata.officeDocumentChartSource.dataReferences.map(item => item.formula), original)
    document.redo()
    assert.deepEqual(current().metadata.officeDocumentChartSource.dataReferences, source.dataReferences)
  } finally { session.dispose() }
})

test('an identically named replacement cannot take ownership of native chart references', async () => {
  const session = embeddedEditSession()
  try {
    await assert.rejects(session.native.editEmbeddedWorkbook(workbook => {
      workbook.sheets[0].id = 'replacement'
      workbook.activeSheetId = 'replacement'
    }), /工作表已删除/)
    assert.deepEqual(session.calls.writes, [])
    assert.equal(session.history(), 0)
    assert.equal(session.bytes(), 'AQIDBA==')
  } finally { session.dispose() }
})


test('embedded chart replays every OFFSET operand and recovers native spelling on a second rename', async () => {
  const pointsFormula = 'OFFSET(Data!$B$2,0,0,COUNTA(Data!$A$2:$A$4),1)'
  const renamed = "OFFSET('Q1 O''Brien'!$B$2,0,0,COUNTA('Q1 O''Brien'!$A$2:$A$4),1)"
  const session = embeddedEditSession({ pointsFormula })
  const { native, current, document, history } = session
  const source = () => current().metadata.officeDocumentChartSource
  const edit = (name, formula) => native.editEmbeddedWorkbook(workbook => {
    workbook.sheets[0].name = name
    workbook.metadata.definedNames[0].refersTo = '=' + formula
  })
  try {
    assert.equal(await edit("Q1 O'Brien", renamed), true)
    assert.equal(history(), 1)
    assert.equal(source().dataReferences[1].formula, renamed)
    assert.deepEqual(source().embeddedWorkbookEdit.formulaRenames[1], { original: pointsFormula, formula: renamed })
    assert.equal(current().data.records[0][1], 0.75)
    assert.equal(await edit('Data', pointsFormula), true)
    assert.equal(history(), 2)
    assert.equal(source().dataReferences[1].formula, pointsFormula)
    assert.equal(source().embeddedWorkbookEdit.formulaRenames, undefined)
    document.undo()
    assert.equal(source().dataReferences[1].formula, renamed)
    document.redo()
    assert.equal(source().dataReferences[1].formula, pointsFormula)
  } finally { session.dispose() }
})

test('a forged compound rename cannot redirect an operand before XLSX export', async () => {
  const { chart, source, workbook } = editableEmbeddedBook()
  const formula = 'OFFSET(Data!$B$2,0,0,COUNTA(Data!$A$2:$A$4),1)'
  source.dataReferences[1].formula = formula
  source.embeddedWorkbookEdit = { version: 1, partName: source.embeddedWorkbookPartName,
    formulaRenames: [{ original: formula.replace('$B$2', '$B$9'), formula }] }
  const unexpected = () => assert.fail('no worker for an invalid binding')
  await assert.rejects(applyDocumentChartEmbeddedWorkbook(chart, workbook, unexpected, unexpected, 'en-US'), /图表公式/)
})


for (const head of ['[Metrics.xlsx]Data', 'Data']) test(`compound embedded references retain their exact file qualifiers: ${head}`, async () => {
  const pointsFormula = `OFFSET(${head}!$B$2,0,0,COUNTA('[Metrics.xlsx]Data'!$A$2:$A$4),1)`
  const session = embeddedEditSession({ pointsFormula })
  const source = () => session.current().metadata.officeDocumentChartSource
  const rename = name => session.native.editEmbeddedWorkbook(workbook => {
    workbook.sheets[0].name = name
    workbook.metadata.definedNames[0].refersTo = `='${name.replaceAll("'", "''")}'!$B$2:$B$3`
  })
  try {
    assert.equal(await rename("Q1 O'Brien"), true)
    const target = "'[Metrics.xlsx]Q1 O''Brien'"
    const first = head === 'Data' ? "'Q1 O''Brien'" : target
    const formula = `OFFSET(${first}!$B$2,0,0,COUNTA(${target}!$A$2:$A$4),1)`
    assert.equal(source().dataReferences[1].formula, formula)
    assert.deepEqual(source().embeddedWorkbookEdit.formulaRenames[1], { original: pointsFormula, formula })
    assert.equal(session.current().data.records[0][1], 0.75)
    assert.equal(await rename('Data'), true)
    assert.equal(source().dataReferences[1].formula, pointsFormula)
    assert.equal(source().embeddedWorkbookEdit.formulaRenames, undefined)
    assert.equal(session.history(), 2)
    session.document.undo()
    assert.equal(source().dataReferences[1].formula, formula)
  } finally { session.dispose() }
})

test('embedded chart renames a 3-D endpoint without redirecting a foreign namesake', async () => {
  const pointsFormula = 'OFFSET(Data!$B$2,0,0,COUNTA(Data:Last!A2)+COUNT([Prices.xlsx]Data!A2),1)'
  const session = embeddedEditSession({ pointsFormula })
  const current = () => session.current().metadata.officeDocumentChartSource.dataReferences[1].formula
  try {
    assert.equal(await session.native.editEmbeddedWorkbook(workbook => {
      const last = createBlankSheet('Last')
      last.cells['1:0'] = createCell(1, 0, 1)
      workbook.sheets.push(last)
      workbook.externalLinks = { links: [linkedPrices()] }
      workbook.sheets[0].name = 'East'
      workbook.metadata.definedNames[0].refersTo = '=East!$B$2:$B$3'
    }), true)
    assert.equal(current(), "OFFSET('East'!$B$2,0,0,COUNTA('East:Last'!A2)+COUNT([Prices.xlsx]Data!A2),1)")
    assert.deepEqual(session.current().data.records.map(row => row[1]), [0.75, 0.5])
    assert.equal(session.history(), 1)
    session.document.undo()
    assert.equal(current(), pointsFormula)
  } finally { session.dispose() }
})

test('stale, redirected, conflicting or oversized caption evidence is rejected before creating a worker', async () => {
  const { chart, source, workbook } = editableEmbeddedBook()
  const formula = "OFFSET(Data!$B$2,0,0,COUNTA('[Metrics.xlsx]Data'!$A$2:$A$4),1)"
  source.dataReferences[1].formula = formula
  const unexpected = () => assert.fail('invalid evidence cannot create a worker')
  for (const formulaRenames of [
    [{ original: 'Old!A1', formula: "'West'!A1" }],
    [{ original: formula.replace('Metrics', 'Foreign'), formula }],
    [{ original: formula.replace('[Metrics.xlsx]Data', '[Metrics.xlsx]Other'), formula }],
    [{ original: formula + '\0', formula }],
    Array.from({ length: source.dataReferences.length + 1 }, () => ({ original: 'Old!A1', formula })),
  ]) {
    source.embeddedWorkbookEdit = { version: 1, partName: source.embeddedWorkbookPartName, formulaRenames }
    await assert.rejects(applyDocumentChartEmbeddedWorkbook(chart, workbook, unexpected, unexpected, 'en-US'), /公式/)
  }
})

test('FDocumentChart promotes only an exclusive legacy workbook edge and undo restores absent identity', async () => {
  const session = embeddedEditSession({ legacyId: true })
  const source = () => session.current().metadata.officeDocumentChartSource
  try {
    assert.equal(session.native.canEditEmbeddedWorkbook(), true)
    assert.equal(source().embeddedWorkbookRelationshipId, undefined)
    assert.equal(await session.native.editEmbeddedWorkbook(() => false), false)
    assert.equal(source().embeddedWorkbookRelationshipId, undefined)
    assert.equal(await session.native.editEmbeddedWorkbook(workbook => {
      workbook.sheets[0].cells['1:1'] = createCell(1, 1, 0.875)
    }), true)
    assert.equal(session.history(), 1)
    assert.equal(source().embeddedWorkbookRelationshipId, 'book')
    await session.document.undo()
    assert.equal(source().embeddedWorkbookRelationshipId, undefined)
    assert.equal(session.bytes(), 'AQIDBA==')
    await session.document.redo()
    assert.equal(source().embeddedWorkbookRelationshipId, 'book')
  } finally { session.dispose() }
})

test('retired or linked package edges prevent guessing a legacy active workbook', async () => {
  const { chart, root, source } = editableEmbeddedBook()
  delete source.embeddedWorkbookRelationshipId
  const original = root.relationships[0]
  for (const extra of [{ target: '../embeddings/other.xlsx' }, { external: true, target: 'https://example.invalid/book.xlsx' },
    { target: '/word/embeddings/%4Detrics.xlsx' }]) {
    root.relationships = [original, { ...original, id: 'other', ...extra }]
    assert.equal(canEditDocumentChartEmbeddedWorkbook(chart), false)
    await assert.rejects(openDocumentChartEmbeddedWorkbook(chart, () => assert.fail('unexpected open')), RangeError)
  }
  root.relationships = [original]
  source.embeddedWorkbookRelationshipId = 'retired'
  assert.equal(canEditDocumentChartEmbeddedWorkbook(chart), false)
})
