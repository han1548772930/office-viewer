import { mkdir, writeFile } from 'node:fs/promises'
import { createWriteStream } from 'node:fs'
import assert from 'node:assert/strict'
import { cpus, totalmem } from 'node:os'
import { resolve } from 'node:path'
import { chromium } from '@playwright/test'

// Reuse the workbench development server. Run the same command before/after a change.
const label = process.argv[2] ?? 'current'
const mode = process.argv[3] === 'studio' ? 'studio' : 'standalone'
const profile = process.argv.includes('--profile')
const channel = process.argv.find(argument => argument.startsWith('--channel='))?.slice(10) ?? 'msedge'
assert.ok(['msedge', 'chrome'].includes(channel), 'channel must be msedge or chrome')
const cycles = Number(process.argv.find(argument => argument.startsWith('--cycles='))?.slice(9) ?? 1)
assert.ok(Number.isInteger(cycles) && cycles >= 1 && cycles <= 3, 'cycles must be between 1 and 3')
const root = process.cwd().replaceAll('\\', '/')
const directory = resolve('.codex-artifacts/validation-20261208')
await mkdir(directory, { recursive: true })
const browser = await chromium.launch({ channel, headless: true })
const report = { label, mode, profile, cycles, channel, browser: browser.version(), backend: 'Canvas2D',
  device: { cpu: cpus()[0].model, logicalProcessors: cpus().length, memoryBytes: totalmem() },
  viewport: { width: 1800, height: 900 }, cells: 100_001, samples: [], errors: [], stages: [] }
report.measurement = 'CDP main-thread JS heap; Worker protocol estimated peak and boundary copies, not measured Worker/WASM/GPU peak'
const started = performance.now()
const watchdog = setTimeout(() => { report.errors.push('240 second watchdog'); void browser.close() }, 240_000)
let timer
try {
  const page = await browser.newPage({ viewport: report.viewport })
  page.on('pageerror', error => report.errors.push(error.message))
  page.on('console', message => {
    if (message.text().startsWith('painter-memory:')) {
      const stage = JSON.parse(message.text().slice('painter-memory:'.length))
      report.stages.push({ elapsed: performance.now() - started, ...stage })
      console.log('stage', stage)
    }
  })
  await page.addInitScript(() => {
    Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined })
    const NativeWorker = globalThis.Worker
    const workers = window.painterWorkerProbe = { created: 0, terminated: 0, active: 0 }
    globalThis.Worker = class extends NativeWorker {
      constructor(...args) {
        super(...args)
        workers.created++; workers.active++
        this.tasks = new Map()
        this.addEventListener('message', ({ data }) => {
          const id = data?.context?.requestId
          if (!this.tasks.has(id)) return
          const phase = data.type === 'progress' ? data.phase : data.type
          if (phase === this.tasks.get(id)) return
          this.tasks.set(id, phase)
          console.info('painter-memory:' + JSON.stringify({ phase, heap: performance.memory?.usedJSHeapSize,
            requestId: id, metrics: data.metrics }))
          if (['result', 'error', 'cancelled'].includes(data.type)) this.tasks.delete(id)
        })
      }
      postMessage(message, ...args) {
        if (message.task?.kind === 'sheetRange') {
          this.tasks.set(message.context.requestId, 'submitted')
          const buffers = Array.isArray(args[0]) ? args[0] : args[0]?.transfer ?? []
          console.info('painter-memory:' + JSON.stringify({ phase: 'submitted', requestId: message.context.requestId,
            transferBytes: buffers.reduce((sum, buffer) => sum + (buffer.byteLength ?? 0), 0) }))
        }
        return super.postMessage(message, ...args)
      }
      terminate() {
        if (!this.closed) { this.closed = true; workers.terminated++; workers.active-- }
        this.tasks.clear(); return super.terminate()
      }
    }
  })
  await page.goto(`http://127.0.0.1:4193/@fs/${root}/packages/office-studio/tests/fixtures/sheet-format-painter-workbench.html${mode === 'standalone' ? '?standalone' : ''}`)
  await page.getByRole('grid', { name: '工作表画布', exact: true }).waitFor({ timeout: 30_000 })
  await page.evaluate(() => window.painterFixture.seed('large-range'))
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('A1'); await name.press('Enter')
  await page.locator('.ribbon-visible-groups [data-ribbon-item="sheet.operation.format-painter"]:visible').first().getByRole('button').click()
  const session = await page.context().newCDPSession(page)
  await session.send('Performance.enable')
  const sample = async phase => {
    const heap = await session.send('Runtime.getHeapUsage')
    const dom = await session.send('Memory.getDOMCounters')
    report.samples.push({ elapsed: performance.now() - started, phase, ...heap, dom })
  }
  await session.send('HeapProfiler.collectGarbage')
  await sample('before')
  if (profile) { await session.send('HeapProfiler.startSampling', { samplingInterval: 131072 }); await session.send('Profiler.enable'); await session.send('Profiler.start') }
  await page.evaluate(() => {
    const probe = window.painterMemoryProbe = { frames: [], tasks: [], running: true }
    let last = performance.now()
    const frame = now => { probe.frames.push(now - last); last = now; if (probe.running) requestAnimationFrame(frame) }
    requestAnimationFrame(frame)
    probe.observer = new PerformanceObserver(list => probe.tasks.push(...list.getEntries().map(entry => entry.duration)))
    probe.observer.observe({ type: 'longtask' })
  })
  let pending = false
  timer = setInterval(() => { if (!pending) { pending = true; void sample('running').catch(() => {}).finally(() => { pending = false }) } }, 500)
  const operationStart = performance.now()
  await page.evaluate(() => window.painterFixture.uiPaint([{ startRow: 5, endRow: 100_005, startCol: 1, endCol: 1 }]))
  report.operationMs = performance.now() - operationStart
  await sample('published')
  // Only inspect the rendered view here: fixture.cell() reconstructs a second full author model.
  report.result = await page.evaluate(() => {
    const element = document.querySelector('.excel-workbench') ?? document.querySelector('.spreadsheet-canvas')
    let instance = element?.__vueParentComponent
    while (instance && instance.type.__name !== 'ExcelWorkbench') instance = instance.parent
    const view = instance?.setupState.workbook
    return { last: view?.sheets[0]?.cells.B100006?.background, cells: Object.keys(view?.sheets[0]?.cells ?? {}).length,
      history: window.painterFixture.history(), notifications: window.painterFixture.notifications(), dpr: devicePixelRatio }
  })
  assert.equal(report.result.last, '#abcdef', 'the final target retains the source fill')
  assert.equal(report.result.cells, 100_010, 'the complete range was published')
  assert.equal(report.result.notifications.length, 0)
  assert.equal(mode === 'standalone' ? report.result.history.emits : report.result.history.undo, 1)
  await page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))))
  report.interaction = await page.evaluate(() => {
    const p = window.painterMemoryProbe; p.running = false; p.observer.disconnect()
    const sorted = p.frames.slice().sort((a, b) => a - b)
    return { frames: sorted.length, p50: sorted[Math.floor(sorted.length * .5)], p95: sorted[Math.floor(sorted.length * .95)], max: sorted.at(-1), longTasks: p.tasks }
  })
  clearInterval(timer)
  await sample('settled')
  await session.send('HeapProfiler.collectGarbage')
  await sample('retained')
  if (profile) {
    const { profile: heap } = await session.send('HeapProfiler.stopSampling')
    await writeFile(resolve(directory, `painter-memory-${label}-${mode}.heapprofile.json`), JSON.stringify(heap))
    const { profile: cpu } = await session.send('Profiler.stop')
    await writeFile(resolve(directory, `painter-memory-${label}-${mode}.cpuprofile`), JSON.stringify(cpu))
  }
  // Repeat from the identical sparse source to detect obsolete view/model
  // retention. The first operation is the profiled before/after comparison;
  // subsequent cycles are lifecycle probes and do not include profiler cost.
  report.repeated = []
  for (let cycle = 2; cycle <= cycles; cycle++) {
    await page.evaluate(async () => {
      window.painterFixture.seed('large-range')
      await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))
    })
    await session.send('HeapProfiler.collectGarbage'); await sample(`replacement-${cycle}`)
    await name.fill('A1'); await name.press('Enter')
    await page.locator('.ribbon-visible-groups [data-ribbon-item="sheet.operation.format-painter"]:visible').first().getByRole('button').click()
    const cycleStarted = performance.now()
    await page.evaluate(() => window.painterFixture.uiPaint([{ startRow: 5, endRow: 100_005, startCol: 1, endCol: 1 }]))
    report.repeated.push({ cycle, operationMs: performance.now() - cycleStarted })
    await page.evaluate(async () => {
      await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))
      const element = document.querySelector('.excel-workbench') ?? document.querySelector('.spreadsheet-canvas')
      let instance = element?.__vueParentComponent
      while (instance && instance.type.__name !== 'ExcelWorkbench') instance = instance.parent
      if (instance?.setupState.workbook.sheets[0]?.cells.B100006?.background !== '#abcdef') throw new Error('Repeated publication is incomplete')
    })
    await session.send('HeapProfiler.collectGarbage'); await sample(`retained-${cycle}`)
  }
  // Unmount while the same page/realm is alive; navigation alone may preserve
  // the old realm in the browser back-forward cache and is not a disposal test.
  await page.evaluate(async () => {
    const element = document.querySelector('.excel-workbench') ?? document.querySelector('.spreadsheet-canvas')
    let instance = element?.__vueParentComponent
    while (instance && instance.type.__name !== 'ExcelWorkbench') instance = instance.parent
    window.painterReleaseProbe = { element: new WeakRef(element), instance: new WeakRef(instance), view: new WeakRef(instance.setupState.workbook) }
    window.painterFixture.dispose()
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))
  })
  // Development warnings include component props. CDP keeps console argument
  // handles alive independently of the application; release those handles
  // before checking the component's own lifetime. This never clears app state.
  await session.send('Runtime.discardConsoleEntries')
  await session.send('HeapProfiler.collectGarbage')
  await sample('unmounted')
  for (const delay of [250, 1000, 3000]) {
    await page.waitForTimeout(delay)
    await session.send('HeapProfiler.collectGarbage')
    await sample(`unmounted-after-${delay}`)
  }
  report.released = await page.evaluate(() => Object.fromEntries(Object.entries(window.painterReleaseProbe).map(([key, value]) => [key, !value.deref()])))
  if (process.argv.includes('--heap-after-unmount')) {
    const output = createWriteStream(resolve(directory, `painter-memory-${label}-${mode}.heapsnapshot`))
    session.on('HeapProfiler.addHeapSnapshotChunk', ({ chunk }) => output.write(chunk))
    await session.send('HeapProfiler.takeHeapSnapshot', { reportProgress: false })
    await new Promise((resolve, reject) => { output.on('error', reject); output.end(resolve) })
  }
  report.workers = await page.evaluate(() => window.painterWorkerProbe)
  assert.equal(report.workers.active, 0, 'all workbench Workers are terminated on disposal')
  assert.deepEqual(report.released, { element: true, instance: true, view: true }, 'the detached workbench and its view must be collectable without navigation')
  await page.goto('about:blank')
  await session.send('HeapProfiler.collectGarbage')
  await sample('unloaded')
  assert.deepEqual(report.errors, [])
  await session.detach()
} catch (error) { report.errors.push(String(error)); process.exitCode = 1 }
finally {
  clearInterval(timer); clearTimeout(watchdog)
  await browser.close()
  await writeFile(resolve(directory, `painter-memory-${label}-${mode}.json`), JSON.stringify(report, null, 2))
  console.log(JSON.stringify({ operationMs: report.operationMs, samples: report.samples.filter(sample => sample.phase !== 'running'), result: report.result, errors: report.errors }, null, 2))
}
