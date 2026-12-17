import { chromium } from '@playwright/test'
import { mkdir, writeFile } from 'node:fs/promises'
import { cpus, totalmem } from 'node:os'
import { resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createServer } from 'vite'

const root = fileURLToPath(new URL('../..', import.meta.url))
const output = resolve(root, 'test-results', 'sheet-canvas-benchmark', `${process.argv[2] ?? 'current'}.json`)
process.env.OFFICE_BROWSER_TEST = '1'
const server = await createServer({ configFile: resolve(root, 'vite.config.ts'), root,
  cacheDir: resolve(root, 'test-results/vite-cache/benchmarks/sheet-canvas'),
  optimizeDeps: { entries: ['packages/office-studio/tests/fixtures/sheet-selection-input.html'] },
  logLevel: 'error', server: { host: '127.0.0.1', port: 0, watch: null } })
await server.listen()
const address = server.httpServer.address()
if (!address || typeof address === 'string') throw new Error('Benchmark server did not bind')

const browser = await chromium.launch({ channel: 'msedge', headless: true })
const samples = []
try {
  for (const forceCanvas2d of [false, true]) {
    const page = await browser.newPage({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1 })
    if (forceCanvas2d) await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { value: undefined }))
    await page.goto(`http://127.0.0.1:${address.port}/packages/office-studio/tests/fixtures/sheet-selection-input.html`, { timeout: 120_000 })
    const rootLocator = page.getByRole('grid', { name: '工作表画布' })
    await rootLocator.locator('canvas').first().waitFor()
    await page.evaluate(() => {
      const entries = Array.from({ length: 250 * 26 }, (_, index) => ({
        row: Math.floor(index / 26), column: index % 26, value: index % 4 === 0 ? `Item ${index}` : index / 7,
      }))
      window.selectionInputFixture.seed({ entries, freeze: { rows: 2, columns: 2 } })
    })
    const box = await rootLocator.boundingBox()
    if (!box) throw new Error('Sheet canvas has no viewport')
    const backend = await page.evaluate(() => document.querySelector('.canvas-surface canvas').getContext('webgpu') ? 'webgpu' : 'canvas2d')
    const frame = () => page.evaluate(() => new Promise(resolveFrame => requestAnimationFrame(() => requestAnimationFrame(resolveFrame))))
    await frame()
    for (const workload of process.argv.includes('--wheel-only') ? ['wheel'] : ['drag', 'scroll', 'wheel']) {
      const profile = process.argv.includes('--profile') && !forceCanvas2d && workload === 'drag'
        ? await page.context().newCDPSession(page) : undefined
      if (profile) {
        await profile.send('Profiler.enable')
        await profile.send('Profiler.start')
      }
      await page.evaluate(kind => {
        const grid = document.querySelector('.spreadsheet-canvas')
        const scroll = grid.querySelector('.canvas-scroll')
        const latency = [], frames = [], longTasks = []
        let pending, raf, previous
        const eventTarget = kind === 'scroll' ? scroll : grid
        const eventType = kind === 'drag' ? 'pointermove' : kind
        let lastTop = scroll.scrollTop, lastLeft = scroll.scrollLeft
        const input = event => { pending ??= kind === 'wheel' ? event.timeStamp : performance.now() }
        const rendered = event => {
          if (event.target !== grid || pending === undefined
            || kind === 'wheel' && lastTop === scroll.scrollTop && lastLeft === scroll.scrollLeft) return
          lastTop = scroll.scrollTop; lastLeft = scroll.scrollLeft
          latency.push(performance.now() - pending)
          pending = undefined
        }
        const tick = time => {
          if (previous !== undefined) frames.push(time - previous)
          previous = time
          raf = requestAnimationFrame(tick)
        }
        const observer = new PerformanceObserver(list => longTasks.push(...list.getEntries().map(entry => entry.duration)))
        observer.observe({ type: 'longtask' })
        eventTarget.addEventListener(eventType, input, { capture: true, passive: true })
        grid.addEventListener('office-canvas-rendered', rendered)
        raf = requestAnimationFrame(tick)
        window.finishSheetCanvasBenchmark = () => {
          cancelAnimationFrame(raf)
          observer.disconnect()
          eventTarget.removeEventListener(eventType, input, true)
          grid.removeEventListener('office-canvas-rendered', rendered)
          return { latency, frames, longTasks, jsHeapBytes: performance.memory?.usedJSHeapSize ?? null }
        }
      }, workload)
      if (workload === 'drag') {
        await page.mouse.move(box.x + 260, box.y + 115)
        await page.mouse.down()
        for (let index = 0; index < 42; index++) {
          await page.mouse.move(box.x + 300 + index % 9 * 75, box.y + 145 + index % 11 * 34)
        }
        await page.mouse.up()
      } else if (workload === 'scroll') {
        await page.evaluate(async () => {
          const scroll = document.querySelector('.spreadsheet-canvas .canvas-scroll')
          for (let index = 0; index < 42; index++) await new Promise(next => requestAnimationFrame(() => {
            scroll.scrollTo((index % 17) * 13, (index + 1) * 21)
            next()
          }))
        })
      } else {
        await page.mouse.move(box.x + 280, box.y + 180)
        for (let index = 0; index < 42; index++) {
          await page.mouse.wheel(index % 4 === 0 ? 19 : 0, 42)
          await frame()
        }
      }
      await frame()
      const measurements = await page.evaluate(() => window.finishSheetCanvasBenchmark())
      if (profile) {
        const result = await profile.send('Profiler.stop')
        await mkdir(resolve(output, '..'), { recursive: true })
        await writeFile(output.replace(/\.json$/, '.cpuprofile'), JSON.stringify(result.profile))
        await profile.detach()
      }
      if (measurements.latency.length < 15) throw new Error(`Only ${measurements.latency.length} rendered ${workload} samples`)
      samples.push({ backend, requestedBackend: forceCanvas2d ? 'canvas2d' : 'default', workload, ...measurements })
    }
    await page.close()
  }
  const result = { browser: browser.version(), cpu: cpus()[0]?.model, systemMemoryBytes: totalmem(), viewport: '1440 × 900 @ DPR 1',
    dataset: '250 dense rows × 26 mixed text/numeric columns, two frozen rows and columns', samples }
  await mkdir(resolve(output, '..'), { recursive: true })
  await writeFile(output, JSON.stringify(result, null, 2) + '\n')
  const percentile = (values, fraction) => [...values].sort((a, b) => a - b)[Math.ceil(fraction * values.length) - 1]
  for (const sample of samples) process.stdout.write(JSON.stringify({ backend: sample.backend, workload: sample.workload,
    samples: sample.latency.length, p50Ms: percentile(sample.latency, 0.5), p95Ms: percentile(sample.latency, 0.95),
    frameP95Ms: percentile(sample.frames, 0.95), longTasks: sample.longTasks.length, jsHeapBytes: sample.jsHeapBytes }) + '\n')
  process.stdout.write(output + '\n')
} finally {
  await browser.close()
  await server.close()
}
