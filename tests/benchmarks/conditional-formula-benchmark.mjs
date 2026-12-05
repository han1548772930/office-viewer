import assert from 'node:assert/strict'
import { chromium } from '@playwright/test'
import { createServer } from 'vite'
import { createHash } from 'node:crypto'
import { cpus, totalmem } from 'node:os'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

// Deferred benchmark draft. Compares synchronous scene evaluation and retained
// Worker preparation with the same workbook/viewports, then checks scene output.
// Run on both revisions with --label=before/after and --baseline=<report>.
const root = fileURLToPath(new URL('../..', import.meta.url)), args = process.argv.slice(2)
const label = args.find(value => value.startsWith('--label='))?.slice(8) ?? 'current'
assert.match(label, /^[a-zA-Z0-9_-]+$/)
const baseline = args.find(value => value.startsWith('--baseline='))?.slice(11)
const dataset = { rows: 20_000, columns: 2, viewports: 64, width: 1000, height: 600, seed: 41, scenarios: ['expressions', 'statistics'] }
const fixtureHash = createHash('sha256').update(JSON.stringify(dataset)).digest('hex')
const server = await createServer({ configFile: resolve(root, 'tests/benchmarks/vite.config.ts'), server: { host: '127.0.0.1', port: 0 } })
let browser
try {
  await server.listen()
  browser = await chromium.launch({ channel: 'msedge', headless: true, args: ['--enable-precise-memory-info'] })
  const samples = []
  for (const scenario of dataset.scenarios) for (const backend of ['canvas2d', 'webgpu']) for (const mode of ['inline', 'prepared']) {
    const page = await browser.newPage({ viewport: { width: 1200, height: 800 }, deviceScaleFactor: 1 })
    const target = `http://127.0.0.1:${server.httpServer.address().port}/conditional-formula-benchmark`
    await page.route(target, route => route.fulfill({ contentType: 'text/html', body: '<div id="host" style="position:relative;width:1000px;height:600px"></div>' }))
    await page.goto(target)
    samples.push(await page.evaluate(async ({ mode, backend, dataset, scenario }) => {
      const { createBlankWorkbook, createBlankSheet, createCell } = await import('/packages/office-studio/src/domain/model.ts')
      const { toExcelWorkbookView } = await import('/packages/office-studio/src/services/excelViewAdapter.ts')
      const { SpreadsheetGeometry } = await import('/packages/office-studio/src/rendering/spreadsheet/layout.ts')
      const { createSpreadsheetScene } = await import('/packages/office-studio/src/rendering/spreadsheet/scene.ts')
      const { createRenderSurface } = await import('/packages/office-studio/src/rendering/createRenderSurface.ts')
      const { ConditionalFormatExpressions } = await import('/packages/office-studio/src/features/conditional-formatting/conditional-format-expressions.ts')
      const { FormulaExpressionSource } = await import('/packages/office-studio/src/compute/formula-expression-source.ts')
      const { conditionalViewportAreas } = await import('/packages/office-studio/src/rendering/spreadsheet/conditional-areas.ts')
      const { prepareConditionalFormatStatistics } = await import('/packages/office-studio/src/features/conditional-formatting/conditional-format-statistics.ts')
      const { OfficeComputeClient } = await import('/packages/office-studio/src/compute/client.ts')
      const workbook = createBlankWorkbook(); workbook.id = 'conditional-benchmark'; workbook.sheets[0].name = 'Data'
      const data = workbook.sheets[0], other = createBlankSheet('Other'); workbook.sheets.push(other)
      workbook.metadata = { definedNames: [{ name: 'Threshold', refersTo: '=50' }] }
      for (let row = 0; row < dataset.rows; row++) {
        data.cells[row + ':0'] = createCell(row, 0, scenario === 'statistics' ? (row * dataset.seed) % 101 : row)
        other.cells[row + ':0'] = createCell(row, 0, (row * dataset.seed) % 101)
      }
      data.conditionalFormats = [{ id: 'cross-sheet', type: 'expression', formula1: '=Other!A1>Threshold', operator: '', priority: 1,
        ranges: [{ startRow: 0, endRow: dataset.rows - 1, startCol: 0, endCol: 0 }], style: { fill: '#abc123' } }]
      if (scenario === 'statistics') data.conditionalFormats = [
        { ...data.conditionalFormats[0], id: 'deviation', type: 'average', formula1: '', operator: 'greaterThan', stdDev: 1 },
        { ...data.conditionalFormats[0], id: 'rank', type: 'top10', formula1: '', value: 10, isPercent: true, priority: 2 },
      ]
      const view = toExcelWorkbookView(workbook).sheets[0], geometry = new SpreadsheetGeometry(view)
      const surface = await createRenderSurface(document.querySelector('#host'), { preferredBackend: backend })
      const actualBackend = surface.backend, controller = new AbortController(), frames = [], paintMs = [], readyMs = [], fingerprints = [], longTasks = []
      let source, cache, statistics, compute, peakHeap = performance.memory?.usedJSHeapSize ?? null, previous, frame
      const tick = now => { if (previous !== undefined) frames.push(now - previous); previous = now; frame = requestAnimationFrame(tick) }
      const observer = new PerformanceObserver(list => longTasks.push(...list.getEntries().map(item => ({ start: item.startTime, duration: item.duration }))))
      observer.observe({ type: 'longtask' }); frame = requestAnimationFrame(tick)
      const started = performance.now()
      try {
        if (mode === 'prepared' && scenario === 'expressions') cache = new ConditionalFormatExpressions(workbook, data.id, view.conditionalFormats, {
          documentId: workbook.id, modelRevision: 1, userId: 'local-user', signal: controller.signal, assertCurrent() {}, canViewCell: () => true,
          sourceFactory: (book, options) => source = new FormulaExpressionSource(book, options),
        })
        surface.resize(dataset.width, dataset.height, 1)
        for (let index = 0; index < dataset.viewports; index++) {
          const row = index < 32 ? index * 4 : (63 - index) * 4
          const viewport = { width: dataset.width, height: dataset.height, zoom: 1, scrollLeft: 0, scrollTop: geometry.rows.offset(row) }
          const readyStarted = performance.now()
          if (mode === 'prepared' && scenario === 'statistics' && !statistics) statistics = await prepareConditionalFormatStatistics(view, {
            documentId: workbook.id, modelRevision: 1, signal: controller.signal, assertCurrent() {}, canViewCell: () => true,
            compute: () => compute ??= new OfficeComputeClient(),
          })
          if (cache) await cache.prepare(conditionalViewportAreas(geometry, viewport))
          readyMs.push(performance.now() - readyStarted)
          const paintStarted = performance.now(), scene = createSpreadsheetScene(geometry, viewport, { activeCell: '', selectedCells: [],
            conditionalFormatFormulas: cache?.read, conditionalFormatScopes: statistics?.read, sparklineContext: { formulaWorkbook: workbook, userId: 'local-user' } })
          surface.render(scene); paintMs.push(performance.now() - paintStarted)
          fingerprints.push(scene.commands.filter(command => command.kind === 'rect' && command.fill === '#abc123').map(command => [command.x, command.y, command.width, command.height]))
          if (performance.memory) peakHeap = Math.max(peakHeap ?? 0, performance.memory.usedJSHeapSize)
          await new Promise(resolve => requestAnimationFrame(resolve))
        }
        await new Promise(resolve => setTimeout(resolve, 0))
        return { mode, scenario, requestedBackend: backend, actualBackend, totalMs: performance.now() - started, firstReadyMs: readyMs[0],
          readyMs, paintMs, frames, fingerprints, longTasks, peakHeapBytes: peakHeap, worker: source?.metrics ?? null,
          statistics: statistics?.metrics ?? null, cacheBytes: cache?.retainedBytes ?? 0, userAgent: navigator.userAgent }
      } finally { controller.abort(); cache?.dispose(); compute?.dispose(); surface.dispose(); cancelAnimationFrame(frame); observer.disconnect() }
    }, { mode, backend, dataset, scenario }))
    await page.close()
  }
  for (const scenario of dataset.scenarios) for (const backend of ['canvas2d', 'webgpu']) {
    const pair = samples.filter(sample => sample.requestedBackend === backend && sample.scenario === scenario)
    assert.deepEqual(pair[0].fingerprints, pair[1].fingerprints, `${backend}: prepared conditional appearance changed`)
    assert.ok(pair[0].fingerprints.some(frame => frame.length > 0), 'fixture must exercise visible conditional styling')
    if (scenario === 'expressions') assert.equal(pair[1].worker.sourceTransfers, 6)
    else assert.equal(pair[1].statistics.tasks.length, 2)
  }
  const report = { label, fixtureHash, dataset, device: { cpu: cpus()[0]?.model, cores: cpus().length, memoryBytes: totalmem() }, browser: browser.version(),
    scope: 'Real scenes and backend; conditional source preparation measured separately. Heap is main realm only; Worker WASM pages/encoded source and transfer ledger are separate.', samples }
  if (baseline) {
    const before = JSON.parse(await readFile(resolve(root, baseline), 'utf8'))
    assert.equal(before.fixtureHash, fixtureHash); assert.deepEqual(before.device, report.device); assert.equal(before.browser, report.browser)
    report.baseline = baseline
    for (const sample of samples) {
      const prior = before.samples.find(item => item.mode === sample.mode && item.scenario === sample.scenario && item.actualBackend === sample.actualBackend)
      if (prior) sample.totalRatio = sample.totalMs / prior.totalMs
    }
  }
  const folder = resolve(root, 'test-results/conditional-formula-benchmark'); await mkdir(folder, { recursive: true })
  await writeFile(resolve(folder, `${label}.json`), JSON.stringify(report, null, 2))
} finally { await browser?.close(); await server.close() }
