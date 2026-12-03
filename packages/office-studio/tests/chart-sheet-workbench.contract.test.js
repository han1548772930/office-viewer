import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { resolve } from 'node:path'
import { createServer } from 'vite'

// Implementation-phase drafts: these contracts have not been run.
let server, model, plans, page, snapshot, scenes, geometry, presentation, facade
beforeAll(async () => {
  server = await createServer({ configFile: resolve(process.cwd(), 'vite.config.ts'), root: process.cwd(),
    server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  model = await server.ssrLoadModule('/packages/office-studio/src/domain/model.ts')
  plans = await server.ssrLoadModule('/packages/office-studio/src/features/charts/chart-sheet-plan.ts')
  page = await server.ssrLoadModule('/packages/office-studio/src/features/charts/chart-sheet-model.ts')
  presentation = await server.ssrLoadModule('/packages/office-studio/src/features/charts/chart-sheet-presentation.ts')
  geometry = await server.ssrLoadModule('/packages/office-studio/src/rendering/spreadsheet/layout.ts')
  scenes = await server.ssrLoadModule('/packages/office-studio/src/rendering/spreadsheet/scene.ts')
  snapshot = await server.ssrLoadModule('/packages/office-studio/src/api/workbook-snapshot.ts')
  facade = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })

function fixture() {
  const book = model.createBlankWorkbook(), source = book.sheets[0]
  source.name = 'Data'
  source.cells['0:0'] = model.createCell(0, 0, 'Category'); source.cells['0:1'] = model.createCell(0, 1, 'Amount')
  source.cells['1:0'] = model.createCell(1, 0, 'A'); source.cells['1:1'] = model.createCell(1, 1, 7)
  book.charts = [{ id: 'chart', sheetId: source.id, type: 'bar',
    source: { range: { startRow: 0, endRow: 1, startCol: 0, endCol: 1 }, orientation: 'columns' },
    position: { x: 84, y: 66 }, size: { width: 480, height: 300 }, title: 'Author', categoryField: 0, valueFields: [1],
    legend: { visible: true, position: 'bottom' }, xAxis: { scaleType: 'linear' }, yAxis: { scaleType: 'linear' }, revision: 1 }]
  return { book, source }
}

test('conversion moves the existing chart identity, preserves source cells and leaves the input untouched', () => {
  const { book, source } = fixture(), original = JSON.stringify(book)
  const plan = plans.planChartSheetMove(book, 'chart', source.id, { type: 1, name: 'Report', sheetId: 'report' }, 'local-user')
  assert.equal(JSON.stringify(book), original)
  assert.equal(plan.workbook.sheets.length, 2); assert.equal(plan.workbook.activeSheetId, 'report')
  assert.equal(plan.workbook.charts[0].id, 'chart'); assert.equal(plan.workbook.charts[0].source.sheetId, source.id)
  assert.deepEqual(plan.workbook.sheets.find(sheet => sheet.id === source.id).cells, source.cells)
  assert.equal(page.primaryChartForSheet(plan.workbook, 'report').id, 'chart')
  assert.equal(page.readChartSheet(plan.workbook.sheets.find(sheet => sheet.id === 'report')).zoomToFit, true)
})

test('moving a primary back removes its page in the same candidate and preserves its data-source identity', () => {
  const { book, source } = fixture()
  const report = plans.planChartSheetMove(book, 'chart', source.id, { type: 1, name: 'Report', sheetId: 'report' }, 'local-user')
  const back = plans.planChartSheetMove(report.workbook, 'chart', 'report', { type: 2, subUnitId: source.id }, 'local-user')
  assert.equal(back.removedSheetId, 'report'); assert.equal(back.workbook.sheets.length, 1)
  assert.equal(back.workbook.charts[0].sheetId, source.id); assert.equal(back.workbook.charts[0].source.sheetId, source.id)
  assert.equal(page.primaryChartForSheet(back.workbook, source.id), undefined)
})

test('a child fits inside its existing page without replacing the primary, and prevents premature primary removal', () => {
  const { book, source } = fixture()
  const report = plans.planChartSheetMove(book, 'chart', source.id, { type: 1, name: 'Report', sheetId: 'report' }, 'local-user').workbook
  report.charts.push({ ...structuredClone(report.charts[0]), id: 'child', sheetId: source.id, drawingGeometry: undefined,
    position: { x: 5000, y: 5000 }, size: { width: 4000, height: 3000 } })
  const child = plans.planChartSheetMove(report, 'child', source.id, { type: 2, subUnitId: 'report' }, 'local-user').workbook
  assert.equal(page.primaryChartForSheet(child, 'report').id, 'chart')
  const hosted = child.charts.find(chart => chart.id === 'child'), primary = child.charts.find(chart => chart.id === 'chart')
  assert.ok(hosted.position.x >= primary.position.x && hosted.position.y >= primary.position.y)
  assert.ok(hosted.position.x + hosted.size.width <= primary.position.x + primary.size.width)
  assert.ok(hosted.position.y + hosted.size.height <= primary.position.y + primary.size.height)
  assert.throws(() => plans.planChartSheetMove(child, 'chart', 'report', { type: 2, subUnitId: source.id }, 'local-user'), /子图表/)
})

test('invalid names, missing destinations and protected hosts reject without publishing partial moves', () => {
  const { book, source } = fixture(), before = JSON.stringify(book)
  assert.throws(() => plans.planChartSheetMove(book, 'chart', source.id, { type: 1, name: 'Data' }, 'local-user'))
  assert.throws(() => plans.planChartSheetMove(book, 'chart', source.id, { type: 2, subUnitId: 'missing' }, 'local-user'))
  assert.equal(JSON.stringify(book), before)
})

test('fit ratios include eight screen pixels and centered layout shares the actual chart origin at fractional zoom', () => {
  const { book } = fixture(), chart = book.charts[0]
  assert.equal(presentation.chartSheetFitRatio(chart, 960, 608), 2)
  assert.equal(presentation.chartSheetFitRatio(chart, 0, 608), undefined)
  const layout = presentation.chartSheetPageLayout(chart, 701.5, 503.25, 0.75)
  assert.equal(layout.originX, 40); assert.equal(layout.originY, 40)
  assert.equal(layout.paddingX, (701.5 - 360) / 2); assert.equal(layout.paddingY, (503.25 - 225) / 2)
})

test('both renderer backends consume the same themed page and drawing transform, with no grid or cell hit', () => {
  const { book } = fixture(), chart = book.charts[0]
  const view = { id: 'page', name: 'Page', cells: {}, rowCount: 1000, columnCount: 20,
    chartSheet: { version: 1, primaryChartId: chart.id } }
  const layout = presentation.chartSheetPageLayout(chart, 701.5, 503.25, 0.75), geo = new geometry.SpreadsheetGeometry(view, layout)
  const viewport = { width: 701.5, height: 503.25, scrollLeft: 0, scrollTop: 0, zoom: 0.75 }
  assert.equal(geo.hitTest(300, 200, viewport), undefined)
  const scene = scenes.createSpreadsheetScene(geo, viewport, { activeCell: 'A1', selectedCells: [],
    chartPageTheme: { canvas: 'canvas-token', paper: 'paper-token', border: 'border-token' },
    overlayCommands: [{ kind: 'rect', x: chart.position.x, y: chart.position.y, ...chart.size, fill: 'author', drawingRef: { kind: 'chart', id: chart.id } }] })
  assert.equal(scene.background, 'canvas-token'); assert.equal(scene.commands.length, 2)
  assert.equal(scene.commands[0].fill, 'paper-token'); assert.equal(scene.commands[0].pixelSnap, true)
  assert.equal(scene.commands[1].x, layout.paddingX); assert.equal(scene.commands[1].y, layout.paddingY)
  assert.deepEqual(scene.commands[1].clip, { x: layout.paddingX, y: layout.paddingY, width: 360, height: 225 })
})

test('a chart-sheet snapshot keeps the fixed type, primary descriptor and fitted zoom outside toolbar limits', () => {
  const { book, source } = fixture()
  const report = plans.planChartSheetMove(book, 'chart', source.id, { type: 1, name: 'Report', sheetId: 'report' }, 'local-user').workbook
  const sheet = report.sheets.find(sheet => sheet.id === 'report'); sheet.zoom = 0.03; sheet.zoomToFit = true
  const output = snapshot.workbookToPublicSnapshot(report)
  assert.equal(output.sheets.report.type, 3); assert.equal(output.sheets.report.zoomToFit, 1)
  assert.equal(output.sheets.report.zoomRatio, 0.03); assert.equal(output.sheets.report.metadata.officeChartSheet.primaryChartId, 'chart')
})

test('Facade creation/move uses one history entry and refuses targets from another runtime', async () => {
  const { book } = fixture(), studio = new facade.OfficeStudio(), api = facade.FOffice.newAPI(studio)
  const current = api.createWorkbook(book), source = current.getActiveSheet(), info = structuredClone(book.charts[0])
  info.source.sheetId = source.id
  const before = studio.editor.history.units[current.id]?.undo.length ?? 0
  const report = await current.insertChartSheet(info, { name: 'Facade report', index: 0 })
  assert.equal(report.getSheetType(), api.Enum.SheetTypes.CHART)
  const primary = report.getPrimaryChart(); assert.equal(primary.isPrimary(), true)
  assert.equal(primary.getWorksheet().id, report.id)
  assert.equal(studio.editor.history.units[current.id].undo.length, before + 1)
  await current.undo(); assert.equal(current.getSheetBySheetId(report.id), null)
  await current.redo(); assert.equal(current.getSheetBySheetId(report.id).getPrimaryChart().getChartId(), primary.getChartId())
  const other = new facade.OfficeStudio(), otherApi = facade.FOffice.newAPI(other)
  await assert.rejects(primary.moveTo(otherApi.getActiveWorkbook().getActiveSheet()), /同一实例/)
  await primary.moveTo(source); assert.equal(primary.getWorksheet().id, source.id)
  assert.equal(current.getSheetBySheetId(report.id), null)
  studio.dispose(); other.dispose()
})
