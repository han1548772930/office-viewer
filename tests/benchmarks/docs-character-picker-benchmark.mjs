import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { cpus, totalmem } from 'node:os'
import { resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { chromium } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

// Deferred measurement draft. Run the same script/dataset before and after a
// change with --label=before/after; --baseline=<json> compares only matching runs.
const root = fileURLToPath(new URL('../..', import.meta.url)), args = process.argv.slice(2)
const label = args.find(value => value.startsWith('--label='))?.slice(8) ?? 'current'
assert.match(label, /^[a-zA-Z0-9_-]+$/)
const baselinePath = args.find(value => value.startsWith('--baseline='))?.slice(11)
const routePath = '/__docs-character-picker-benchmark__'
const fixture = `<!doctype html><html><head><meta charset="UTF-8"><style>body{margin:24px}</style></head><body><div id="app"></div><script type="module">
import 'antdv-next/dist/antd.css'
import { createApp, h, nextTick, provide, ref } from 'vue'
import { createPinia } from 'pinia'
import { ConfigProvider } from 'antdv-next'
import Picker from '/packages/office-studio/src/components/document/DocumentCharacterPicker.vue'
import { OfficeLocaleKey } from '/packages/office-studio/src/i18n/office-i18n'
import { documentEmojiFamilies, documentEmojiVariants } from '/packages/office-studio/src/features/document/services/document-special-characters'
const visible=ref(false)
createApp({setup(){provide(OfficeLocaleKey,ref('en-US'));return()=>h(ConfigProvider,null,{default:()=>visible.value?h(Picker,{mode:'emoji',open:true,onInsert:value=>value.onResult?.(true)}):null})}}).use(createPinia()).mount('#app')
window.characterBenchmark={families:documentEmojiFamilies().length,sequences:documentEmojiVariants().length,open:async()=>{visible.value=true;await nextTick()}}
</script></body></html>`
const fixtureHash = createHash('sha256').update(fixture).digest('hex')
const server = await createServer({ root, configFile: false,
  cacheDir: resolve(root, 'test-results/vite-cache/benchmarks/docs-character-picker'),
  optimizeDeps: { entries: ['packages/office-studio/src/components/document/DocumentCharacterPicker.vue'] },
  plugins: [vue(), {
  name: 'docs-character-picker-benchmark', configureServer(server) {
    server.middlewares.use(routePath, async (_request, response) => {
      response.setHeader('Content-Type', 'text/html'); response.end(await server.transformIndexHtml(routePath, fixture))
    })
  },
}], server: { host: '127.0.0.1', port: 0, watch: null, hmr: false } })
let browser
try {
  await server.listen()
  browser = await chromium.launch({ channel: 'msedge', headless: true, args: ['--enable-precise-memory-info'] })
  const page = await browser.newPage({ viewport: { width: 1280, height: 800 } })
  await page.goto(`http://127.0.0.1:${server.httpServer.address().port}${routePath}`, { timeout: 120_000 })
  await page.waitForFunction(() => !!window.characterBenchmark)
  const samples = await page.evaluate(async () => {
    const raf = () => new Promise(resolve => requestAnimationFrame(resolve)), longTasks = []
    const observer = PerformanceObserver.supportedEntryTypes.includes('longtask') ? new PerformanceObserver(entries => {
      longTasks.push(...entries.getEntries().map(entry => ({ start: entry.startTime, duration: entry.duration })))
    }) : undefined
    observer?.observe({ type: 'longtask' })
    const started = performance.now(); await window.characterBenchmark.open()
    for (let frame = 0; frame < 600 && (!document.querySelector('button[data-character-key]') || document.querySelector('.document-character-picker__search .ant-spin')); frame++) await raf()
    if (document.querySelector('.document-character-picker .ant-alert')) throw new Error('Locale failed to load')
    await raf(); await raf()
    const openMs = performance.now() - started, picker = document.querySelector('.document-character-picker'), list = picker.querySelector('.document-character-picker__list')
    // Listy clips the native scrollbar and moves its holder programmatically.
    const scroller = [list, ...list.querySelectorAll('*')].find(element => element.clientHeight > 0 &&
      element.scrollHeight > element.clientHeight + 1 && /auto|scroll|hidden/.test(getComputedStyle(element).overflowY))
    if (!scroller) throw new Error('Missing virtual scroll owner')
    const initialHeapBytes = performance.memory?.usedJSHeapSize ?? null, frameMs = [], observedKeys = new Set()
    let last = await raf(), peakHeapBytes = initialHeapBytes, maxButtons = 0, maxRows = 0
    const scrollStarted = performance.now()
    for (let frame = 0; frame < 240; frame++) {
      const progress = frame < 120 ? frame / 119 : 1 - (frame - 120) / 119
      scroller.scrollTop = (scroller.scrollHeight - scroller.clientHeight) * progress
      const now = await raf(); frameMs.push(now - last); last = now
      maxButtons = Math.max(maxButtons, picker.querySelectorAll('button[data-character-key]').length)
      maxRows = Math.max(maxRows, picker.querySelectorAll('.document-character-picker__row').length)
      for (const button of picker.querySelectorAll('button[data-character-key]')) observedKeys.add(button.dataset.characterKey)
      if (performance.memory) peakHeapBytes = Math.max(peakHeapBytes, performance.memory.usedJSHeapSize)
    }
    const scrollEnded = performance.now(); await raf(); observer?.disconnect()
    return { openMs, scrollMs: scrollEnded - scrollStarted, frameMs, maxButtons, maxRows, observedKeys: observedKeys.size,
      catalog: { families: window.characterBenchmark.families, sequences: window.characterBenchmark.sequences },
      initialHeapBytes, peakHeapBytes, longTasks: longTasks.filter(task => task.start >= started && task.start < scrollEnded),
      viewport: { width: innerWidth, height: innerHeight, dpr: devicePixelRatio }, userAgent: navigator.userAgent }
  })
  assert.equal(samples.catalog.families, 1644); assert.equal(samples.catalog.sequences, 3674)
  assert.ok(samples.observedKeys > samples.maxButtons, 'Scrolling must expose entries beyond the initial virtual window')
  const sorted = [...samples.frameMs].sort((a, b) => a - b), percentile = fraction => sorted[Math.min(sorted.length - 1, Math.floor(sorted.length * fraction))]
  const summary = { openMs: samples.openMs, scrollMs: samples.scrollMs, frameMedianMs: percentile(.5), frameP95Ms: percentile(.95),
    maxButtons: samples.maxButtons, maxRows: samples.maxRows, longTaskMs: samples.longTasks.reduce((total, task) => total + task.duration, 0), peakHeapBytes: samples.peakHeapBytes }
  const report = { label, fixtureHash, at: new Date().toISOString(), device: { cpu: cpus()[0]?.model, cores: cpus().length, memoryBytes: totalmem() },
    browser: browser.version(), backend: 'Vue/antdv-next DOM popup', scope: 'Isolated picker UI; no document, Worker/WASM or Canvas timing is claimed', summary, samples }
  if (baselinePath) {
    const baseline = JSON.parse(await readFile(resolve(root, baselinePath), 'utf8'))
    assert.equal(baseline.fixtureHash, fixtureHash); assert.deepEqual(baseline.device, report.device); assert.equal(baseline.browser, report.browser)
    assert.deepEqual(baseline.samples.viewport, samples.viewport); assert.deepEqual(baseline.samples.catalog, samples.catalog)
    report.comparison = { baseline: baseline.label, delta: Object.fromEntries(Object.entries(summary).map(([key, value]) => [key,
      value === null || baseline.summary[key] === null ? null : value - baseline.summary[key]])) }
  }
  const output = resolve(root, 'test-results', 'docs-character-picker-benchmark')
  await mkdir(output, { recursive: true }); await writeFile(resolve(output, `${label}.json`), JSON.stringify(report, null, 2))
  console.log(JSON.stringify({ output: resolve(output, `${label}.json`), summary, comparison: report.comparison }))
} finally { await browser?.close(); await server.close() }
