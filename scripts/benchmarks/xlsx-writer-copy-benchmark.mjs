import { chromium } from '@playwright/test'
import { createHash } from 'node:crypto'
import { readFile, writeFile } from 'node:fs/promises'
import { cpus, totalmem } from 'node:os'
import { resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createServer } from 'vite'

// Build the two release writer WASMs in test-results/parser-formula-scan/writer-{before,after}.
const root = fileURLToPath(new URL('../..', import.meta.url))
const directory = 'test-results/parser-formula-scan'
const versions = ['before', 'after']
const rows = 12288
const columns = 8
const repetitions = 7
const budget = { maxInputBytes: 256 * 1024 ** 2, maxOutputBytes: 256 * 1024 ** 2, maxWorkingBytes: 768 * 1024 ** 2 }
const hash = bytes => createHash('sha256').update(bytes).digest('hex')
const artifacts = Object.fromEntries(await Promise.all(versions.map(async version => {
  const file = await readFile(resolve(root, directory, 'writer-' + version, 'office_writer_bg.wasm'))
  return [version, { bytes: file.length, sha256: hash(file) }]
})))
if (artifacts.before.sha256 === artifacts.after.sha256) throw new Error('Both writer WASMs are identical')

const cells = {}
for (let col = 0; col < columns; col++) cells['0:' + col] = { row: 0, col, value: 'Field ' + col }
for (let row = 1; row <= rows; row++) for (let col = 0; col < columns; col++) {
  const value = col ? row * (col + 1) : 'Group ' + row % 64
  cells[row + ':' + col] = { row, col, value, ...(col === 1 ? { formula: '=' + value, cachedDataType: 'number' } : {}) }
}
const state = {
  kind: 'workbook', name: 'Pivot benchmark',
  sheets: [{ id: 'data', name: 'Data', cells }, { id: 'report', name: 'Report', cells: {} }],
  pivotTables: [{
    id: 'pivot-1',
    source: { unitId: 'writer-benchmark', subUnitId: 'data', sheetName: 'Data',
      range: { startRow: 0, startCol: 0, endRow: rows, endCol: columns - 1 } },
    anchor: { unitId: 'writer-benchmark', subUnitId: 'report', row: 0, col: 0 },
    outputRange: { startRow: 0, startCol: 0, endRow: 65, endCol: 1 },
    fields: [
      { id: 'group', sourceColumn: 0, name: 'Field 0', area: 'row', position: 0 },
      { id: 'amount', sourceColumn: 1, name: 'Field 1', area: 'value', position: 0, aggregation: 'sum' },
    ],
    options: { repeatRowLabels: true, showRowGrandTotal: true, showColGrandTotal: true, valuePosition: 'column' }, revision: 1,
  }],
}
const snapshot = Buffer.from(JSON.stringify(state))
await writeFile(resolve(root, directory, 'writer-snapshot.json'), snapshot)

function initializeWorker() {
  let writer, memory
  self.onmessage = async ({ data }) => {
    try {
      if (data.module) {
        writer = await import(data.module)
        memory = (await writer.default()).memory
        if (writer.writer_protocol_version() !== 2) throw new Error('Unexpected writer protocol')
        self.postMessage({ memoryBytes: memory.buffer.byteLength })
        return
      }
      const beforeBytes = memory.buffer.byteLength
      const started = performance.now()
      const output = await writer.write_office_utf8('workbook', new Uint8Array(data.input), data.context, { format: 'xlsx' })
      try {
        const transfer = output.copy_bytes()
        const wallMs = performance.now() - started
        const afterBytes = memory.buffer.byteLength
        const details = output.metadata()
        const summary = { wallMs, beforeBytes, afterBytes, outputBytes: transfer.byteLength, copies: details.transfer,
          warnings: details.warnings }
        if (data.verify) {
          const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', transfer))
          summary.sha256 = Array.from(digest, value => value.toString(16).padStart(2, '0')).join('')
        }
        self.postMessage(summary)
      } finally { output.free() }
    } catch (error) { self.postMessage({ error: error?.error ?? String(error) }) }
  }
}

const server = await createServer({ configFile: resolve(root, 'tests/benchmarks/vite.config.ts'),
  server: { host: '127.0.0.1', port: 0, strictPort: true } })
let browser
try {
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Benchmark server did not bind')
  const url = 'http://127.0.0.1:' + address.port + '/xlsx-writer-copy-benchmark'
  browser = await chromium.launch({ channel: 'chrome', headless: true })
  const page = await browser.newPage()
  await page.route(url, route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><title>XLSX writer benchmark</title>' }))
  await page.goto(url)
  const client = await page.context().newCDPSession(page)
  const browserVersion = await client.send('Browser.getVersion')
  const result = await page.evaluate(async ({ directory, versions, repetitions, budget, workerSource }) => {
    const snapshot = await (await fetch('/' + directory + '/writer-snapshot.json')).arrayBuffer()
    const url = URL.createObjectURL(new Blob([workerSource], { type: 'text/javascript' }))
    const workers = Object.fromEntries(versions.map(key => [key, new Worker(url, { type: 'module' })]))
    const longTasks = []
    const observer = new PerformanceObserver(list => longTasks.push(...list.getEntries().map(entry => entry.duration)))
    observer.observe({ type: 'longtask' })
    const request = (key, data, transfer = []) => new Promise((resolve, reject) => {
      const worker = workers[key]
      worker.onmessage = ({ data }) => data.error ? reject(new Error(JSON.stringify(data.error))) : resolve(data)
      worker.onerror = event => reject(new Error(event.message))
      worker.postMessage(data, transfer)
    })
    let id = 0
    const sample = async (key, verify = false) => {
      const input = snapshot.slice(0)
      const context = { protocolVersion: 2, requestId: 'xlsx-write-' + ++id, unitId: 'writer-benchmark',
        baseRevision: 1, kind: 'export', budget }
      const start = performance.now()
      const measured = await request(key, { input, context, verify }, [input])
      return { roundTripMs: performance.now() - start, inputTransfers: 1, inputTransferBytes: snapshot.byteLength, ...measured }
    }
    const cold = {}, warm = { before: [], after: [] }, parity = {}
    try {
      for (const key of versions) {
        const module = new URL('/' + directory + '/writer-' + key + '/office_writer.js', location.origin).href
        await request(key, { module })
        cold[key] = await sample(key)
      }
      for (let index = 0; index < repetitions; index++) {
        for (const key of (index % 2 ? ['after', 'before'] : versions)) warm[key].push(await sample(key))
      }
      for (const key of versions) parity[key] = await sample(key, true)
      await new Promise(resolve => setTimeout(resolve, 0))
      return { cold, warm, parity, longTasks }
    } finally {
      observer.disconnect()
      Object.values(workers).forEach(worker => worker.terminate())
      URL.revokeObjectURL(url)
    }
  }, { directory, versions, repetitions, budget, workerSource: '(' + initializeWorker.toString() + ')()' })
  const quantile = (samples, field, q) => samples.map(sample => sample[field]).sort((a, b) => a - b)[Math.ceil(samples.length * q) - 1]
  const summary = Object.fromEntries(versions.map(key => [key, {
    writerP50Ms: quantile(result.warm[key], 'wallMs', 0.5), writerP95Ms: quantile(result.warm[key], 'wallMs', 0.95),
    workerRoundTripP50Ms: quantile(result.warm[key], 'roundTripMs', 0.5),
    wasmMemoryBytes: Math.max(...result.warm[key].map(sample => sample.afterBytes)),
  }]))
  const matches = result.parity.before.sha256 === result.parity.after.sha256
  const output = resolve(root, directory, 'writer-benchmark.json')
  await writeFile(output, JSON.stringify({ matches, environment: { cpu: cpus()[0]?.model, hostMemoryBytes: totalmem(), browserVersion },
    dataset: { dataRows: rows, columns, dataCells: (rows + 1) * columns, pivotCount: 1, bytes: snapshot.length, sha256: hash(snapshot) },
    artifacts, summary, ...result }, null, 2) + '\n')
  if (!matches) throw new Error('Writer output differs across builds: ' + output)
  process.stdout.write(JSON.stringify({ output, matches, summary }) + '\n')
} finally {
  await browser?.close()
  await server.close()
}
