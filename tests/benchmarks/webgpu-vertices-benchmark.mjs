import { chromium } from '@playwright/test'
import { mkdir, writeFile } from 'node:fs/promises'
import { cpus, totalmem } from 'node:os'
import { resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createServer } from 'vite'

const root = fileURLToPath(new URL('../..', import.meta.url))
const folder = resolve(root, 'test-results', 'sheet-canvas-benchmark')
const server = await createServer({ configFile: resolve(root, 'tests/benchmarks/vite.config.ts'),
  server: { host: '127.0.0.1', port: 0 } })
let browser
try {
  await server.listen()
  const target = `http://127.0.0.1:${server.httpServer.address().port}/webgpu-vertices-benchmark`
  browser = await chromium.launch({ channel: 'msedge', headless: true, args: ['--enable-precise-memory-info'] })
  const samples = {}
  for (const mode of ['js', 'wasm']) {
    const page = await browser.newPage({ viewport: { width: 1440, height: 900 } })
    try {
      await page.route(target, route => route.fulfill({ contentType: 'text/html', body: '<canvas></canvas>' }))
      if (mode === 'js') await page.route('**/wasm-bridge/office_wasm_bridge.js', route => route.abort())
      await page.goto(target)
      samples[mode] = await page.evaluate(async mode => {
        const bridgeUrl = new URL('/wasm-bridge/office_wasm_bridge.js', location.href).href
        const memory = mode === 'wasm' ? (await (await import(bridgeUrl)).default()).memory : undefined
        const writeBuffer = GPUQueue.prototype.writeBuffer
        let queue, verify = false, lastVertexData, uploadBytes = 0, nativeUploads = 0
        GPUQueue.prototype.writeBuffer = function (buffer, offset, data, ...range) {
          queue = this
          uploadBytes += data.byteLength
          if (data.buffer === memory?.buffer) nativeUploads++
          if (verify && data instanceof Float32Array) lastVertexData = new Float32Array(data)
          return writeBuffer.call(this, buffer, offset, data, ...range)
        }
        const { createWebGPUDriver } = await import('/packages/office-studio/src/rendering/webgpu.ts')
        const driver = await createWebGPUDriver(document.querySelector('canvas'), reason => { throw new Error(reason) })
        const width = 1440, height = 900, workloads = {}, longTasks = []
        const observer = new PerformanceObserver(list => longTasks.push(...list.getEntries().map(entry => entry.duration)))
        observer.observe({ type: 'longtask' })
        driver.resize(width, height, devicePixelRatio)
        try {
          for (const kind of ['sheet-grid', 'doc-page']) {
            const commands = kind === 'sheet-grid'
              ? Array.from({ length: 60 * 24 }, (_, index) => ({ kind: 'rect', x: index % 24 * 60, y: Math.floor(index / 24) * 15,
                  width: 60, height: 15, fill: index % 11 ? '#fff' : '#dbe9ff', stroke: '#ccc', strokeWidth: 1,
                  physicalPixelWidth: true, pixelSnap: true }))
              : Array.from({ length: 460 }, (_, index) => index % 5 === 0
                ? { kind: 'polygon', points: [{ x: 400, y: index }, { x: 402.5, y: index + 3 }, { x: 396, y: index + 3 }], fill: '#4d638f',
                    matrix: { a: 1, b: .1, c: 0, d: 1, e: 2, f: 0 }, localClip: { x: 396, y: 0, width: 7, height: 471 } }
                : { kind: 'line', x1: 50, x2: 550, y1: index * 1.7, y2: index * 1.7, color: '#444', width: .6 })
            const scene = { width, height, commands }, cpuMs = []
            for (let i = 0; i < 10; i++) {
              driver.render(scene)
              await queue.onSubmittedWorkDone()
              if (i >= 2 && (!memory || nativeUploads)) break
              await new Promise(resolve => setTimeout(resolve, 10))
            }
            const initialUploads = nativeUploads, initialBytes = uploadBytes
            let peakWasmBytes = memory?.buffer.byteLength ?? 0
            const initialHeapBytes = performance.memory?.usedJSHeapSize ?? null
            let peakHeapBytes = initialHeapBytes
            for (let i = 0; i < 21; i++) {
              const started = performance.now()
              driver.render(scene)
              cpuMs.push(performance.now() - started)
              await queue.onSubmittedWorkDone()
              peakWasmBytes = Math.max(peakWasmBytes, memory?.buffer.byteLength ?? 0)
              if (performance.memory) peakHeapBytes = Math.max(peakHeapBytes, performance.memory.usedJSHeapSize)
            }
            const measuredBytes = uploadBytes - initialBytes
            verify = true
            driver.render(scene)
            await queue.onSubmittedWorkDone()
            const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', lastVertexData))
            verify = false; lastVertexData = undefined
            workloads[kind] = { commands: commands.length, cpuMs, initialHeapBytes, peakHeapBytes, peakWasmBytes, uploadBytes: measuredBytes,
              nativeUploads: nativeUploads - initialUploads - Number(mode === 'wasm'),
              hash: Array.from(digest, value => value.toString(16).padStart(2, '0')).join('') }
          }
          return { workloads, longTasks }
        } finally { observer.disconnect(); driver.dispose(); GPUQueue.prototype.writeBuffer = writeBuffer }
      }, mode)
    } finally { await page.close() }
  }
  const percentile = (values, p) => [...values].sort((a, b) => a - b)[Math.ceil(p * values.length) - 1]
  const summary = {}
  for (const [kind, js] of Object.entries(samples.js.workloads)) {
    const wasm = samples.wasm.workloads[kind]
    if (js.hash !== wasm.hash || js.uploadBytes !== wasm.uploadBytes || wasm.nativeUploads !== wasm.cpuMs.length) {
      throw new Error(`WebGPU vertex verification failed for ${kind}`)
    }
    summary[kind] = { jsP50Ms: percentile(js.cpuMs, .5), wasmP50Ms: percentile(wasm.cpuMs, .5),
      jsP95Ms: percentile(js.cpuMs, .95), wasmP95Ms: percentile(wasm.cpuMs, .95), uploadBytes: wasm.uploadBytes,
      peakWasmBytes: wasm.peakWasmBytes, jsHeapGrowthBytes: js.peakHeapBytes - js.initialHeapBytes,
      wasmJsHeapGrowthBytes: wasm.peakHeapBytes - wasm.initialHeapBytes }
  }
  const output = resolve(folder, 'webgpu-vertices.json')
  await mkdir(folder, { recursive: true })
  await writeFile(output, JSON.stringify({ browser: browser.version(), cpu: cpus()[0]?.model, hostMemoryBytes: totalmem(),
    viewport: '1440 × 900 @ DPR 1', summary, samples }, null, 2) + '\n')
  process.stdout.write(JSON.stringify({ output, summary }) + '\n')
} finally { await browser?.close(); await server.close() }
