import { chromium } from '@playwright/test'
import { createHash } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { cpus, totalmem } from 'node:os'
import { resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createServer } from 'vite'

// Run from the repository after building both release parser WASMs in
// test-results/parser-formula-scan/{before,after} and the normal XLSX writer.
const root = fileURLToPath(new URL('../..', import.meta.url))
const resultDirectory = 'test-results/parser-formula-scan'
const rows = 8192
const columns = 16
const repetitions = 9
const budget = { maxInputBytes: 256 * 1024 ** 2, maxOutputBytes: 256 * 1024 ** 2, maxWorkingBytes: 768 * 1024 ** 2 }
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex')
const entries = ['before', 'after']
const paths = Object.fromEntries(entries.map(key => [key, '/' + resultDirectory + '/' + key + '/office_parser.js']))
const artifacts = Object.fromEntries(await Promise.all(entries.map(async key => {
  const wasm = await readFile(resolve(root, resultDirectory, key, 'office_parser_bg.wasm'))
  return [key, { bytes: wasm.length, sha256: sha256(wasm) }]
})))
if (artifacts.before.sha256 === artifacts.after.sha256) throw new Error('Both parser WASMs are identical')

function installParserWorker() {
  let parser, memory
  self.onmessage = async ({ data }) => {
    try {
      if (data.moduleUrl) {
        const started = performance.now()
        parser = await import(data.moduleUrl)
        memory = (await parser.default()).memory
        if (parser.parser_protocol_version() !== 2) throw new Error('Parser protocol must be 2')
        self.postMessage({ initializationMs: performance.now() - started })
        return
      }
      const memoryBeforeBytes = memory.buffer.byteLength
      const started = performance.now()
      const result = await parser.parse_office(new Uint8Array(data.input), 'formula-scan.xlsx', data.context)
      const parserMs = performance.now() - started
      const memoryAfterBytes = memory.buffer.byteLength
      const cells = result.envelope.payload.data.sheets[0].cells
      const summary = { parserMs, memoryBeforeBytes, memoryAfterBytes, boundary: result.transfer, cells: cells.length }
      if (data.verify) {
        const bytes = new TextEncoder().encode(JSON.stringify(result.envelope))
        const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))
        summary.envelopeSha256 = Array.from(digest, byte => byte.toString(16).padStart(2, '0')).join('')
      }
      self.postMessage(summary)
    } catch (error) {
      self.postMessage({ error: error?.error ?? String(error) })
    }
  }
}

const server = await createServer({ configFile: resolve(root, 'tests/benchmarks/vite.config.ts'),
  server: { host: '127.0.0.1', port: 0, strictPort: true } })
let browser
try {
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Benchmark server did not bind')
  const origin = 'http://127.0.0.1:' + address.port
  const url = origin + '/xlsx-formula-scan-benchmark'
  browser = await chromium.launch({ channel: 'chrome', headless: true })
  const page = await browser.newPage()
  await page.route(url, route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><title>XLSX benchmark</title>' }))
  await page.goto(url)
  const fixtureBase64 = await page.evaluate(async ({ rows, columns, budget }) => {
    const writer = await import('/wasm-writer/office_writer.js')
    await writer.default()
    const cells = {}
    for (let row = 0; row < rows; row++) for (let col = 0; col < columns; col++) {
      const value = row * columns + col
      cells[row + ':' + col] = { row, col, value, ...(col % 4 === 0 ? { formula: '=' + value,
        cachedDataType: 'number' } : {}) }
    }
    cells[rows + ':0'] = { row: rows, col: 0, value: 1, formula: '=SEQUENCE(2)', cachedDataType: 'number',
      metadata: { formulaSpill: { version: 1, rows: 2, columns: 1 } } }
    cells[rows + 1 + ':0'] = { row: rows + 1, col: 0, value: 2 }
    const snapshot = { kind: 'workbook', name: 'Dense workbook', sheets: [{ id: 'dense', name: 'Dense', cells }] }
    const input = new TextEncoder().encode(JSON.stringify(snapshot))
    const result = await writer.write_office_utf8('workbook', input,
      { protocolVersion: 2, requestId: 'xlsx-scan-fixture', unitId: 'xlsx-scan', baseRevision: 1, kind: 'export', budget },
      { format: 'xlsx' })
    try { return result.copy_bytes().toBase64() }
    finally { result.free() }
  }, { rows, columns, budget })
  const fixture = Buffer.from(fixtureBase64, 'base64')
  const fixtureRelativePath = '/' + resultDirectory + '/formula-scan.xlsx'
  await mkdir(resolve(root, resultDirectory), { recursive: true })
  await writeFile(resolve(root, '.' + fixtureRelativePath), fixture)
  await page.close()

  const benchmark = await browser.newPage()
  await benchmark.route(url, route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><title>XLSX benchmark</title>' }))
  await benchmark.goto(url)
  const session = await benchmark.context().newCDPSession(benchmark)
  const browserVersion = await session.send('Browser.getVersion')
  const result = await benchmark.evaluate(async ({ paths, fixtureRelativePath, budget, repetitions, workerSource }) => {
    const fixture = await (await fetch(fixtureRelativePath)).arrayBuffer()
    const taskUrl = URL.createObjectURL(new Blob([workerSource], { type: 'text/javascript' }))
    const workers = Object.fromEntries(Object.keys(paths).map(key => [key, new Worker(taskUrl, { type: 'module' })]))
    const longTasks = []
    const observer = new PerformanceObserver(list => longTasks.push(...list.getEntries().map(entry => entry.duration)))
    observer.observe({ type: 'longtask' })
    const request = (worker, data, transfer = []) => new Promise((resolve, reject) => {
      worker.onmessage = ({ data }) => data.error ? reject(new Error(JSON.stringify(data.error))) : resolve(data)
      worker.onerror = event => reject(new Error(event.message))
      worker.postMessage(data, transfer)
    })
    let sampleId = 0
    async function sample(key, verify = false) {
      // The reusable benchmark fixture is cloned before timing and transferred once.
      const input = fixture.slice(0)
      const context = { protocolVersion: 2, requestId: 'xlsx-scan-' + ++sampleId, unitId: 'xlsx-scan',
        baseRevision: 1, kind: 'parse', budget }
      const started = performance.now()
      const measurement = await request(workers[key], { input, context, verify }, [input])
      return { ...measurement, workerRoundTripMs: performance.now() - started, inputTransfers: 1,
        transferBytes: fixture.byteLength, fixtureCopyBytes: fixture.byteLength }
    }
    const initialization = {}, cold = {}, warm = { before: [], after: [] }, parity = {}
    try {
      for (const key of Object.keys(paths)) {
        initialization[key] = await request(workers[key], { moduleUrl: new URL(paths[key], location.origin).href })
        cold[key] = await sample(key)
      }
      for (let index = 0; index < repetitions; index++) {
        for (const key of (index % 2 ? ['after', 'before'] : ['before', 'after'])) warm[key].push(await sample(key))
      }
      for (const key of Object.keys(paths)) parity[key] = (await sample(key, true)).envelopeSha256
      await new Promise(resolve => setTimeout(resolve, 0))
      return { initialization, cold, warm, parity, longTasks, hardwareConcurrency: navigator.hardwareConcurrency }
    } finally {
      observer.disconnect()
      Object.values(workers).forEach(worker => worker.terminate())
      URL.revokeObjectURL(taskUrl)
    }
  }, { paths, fixtureRelativePath, budget, repetitions, workerSource: '(' + installParserWorker.toString() + ')()' })
  const quantile = (samples, field, q) => samples.map(sample => sample[field]).sort((a, b) => a - b)[Math.ceil(samples.length * q) - 1]
  const summary = Object.fromEntries(entries.map(key => [key, {
    parserP50Ms: quantile(result.warm[key], 'parserMs', 0.5), parserP95Ms: quantile(result.warm[key], 'parserMs', 0.95),
    workerRoundTripP50Ms: quantile(result.warm[key], 'workerRoundTripMs', 0.5),
    workerRoundTripP95Ms: quantile(result.warm[key], 'workerRoundTripMs', 0.95),
    wasmMemoryBytes: Math.max(...result.warm[key].map(sample => sample.memoryAfterBytes)),
  }]))
  const output = resolve(root, resultDirectory, 'benchmark.json')
  const cellCount = rows * columns + 2
  const matches = result.parity.before === result.parity.after
    && entries.every(key => [result.cold[key], ...result.warm[key]].every(sample => sample.cells === cellCount))
  await writeFile(output, JSON.stringify({ matches, environment: { cpu: cpus()[0]?.model, hostMemoryBytes: totalmem(), browserVersion },
    dataset: { rows, columns, cellCount, regularFormulas: rows * columns / 4, dynamicAnchors: 1, sha256: sha256(fixture), bytes: fixture.length },
    artifacts, summary, ...result }, null, 2) + '\n')
  if (!matches) throw new Error('Parser result differs across builds: ' + output)
  process.stdout.write(JSON.stringify({ output, matches, summary }) + '\n')
} finally {
  await browser?.close()
  await server.close()
}
