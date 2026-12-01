import { Worker as ThreadWorker } from 'node:worker_threads'
import { resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import { build } from 'vite'

let bundledWorker

/** Execute the production compute Worker and numeric WASM in a Node thread.
 * Only host APIs are adapted here; this supplies no formula or numeric results.
 * Browser DOM/Worker bindings are covered by the separate browser contracts.
 */
export async function nodeComputeWorkerOptions() {
  bundledWorker ??= build({
    configFile: false, publicDir: false, logLevel: 'silent',
    build: {
      ssr: resolve('packages/office-studio/src/compute/compute.worker.ts'),
      target: 'node22', write: false, minify: false,
      rollupOptions: { output: { format: 'es', codeSplitting: false } },
    },
  }).then(result => {
    const chunk = result.output.find(item => item.type === 'chunk' && item.isEntry)
    if (!chunk) throw new Error('The production compute Worker has no bundled entry')
    return 'data:text/javascript;base64,' + Buffer.from(chunk.code).toString('base64')
  })
  const workerUrl = await bundledWorker
  const bootstrap = `
    import { parentPort } from 'node:worker_threads'
    import { readFile } from 'node:fs/promises'
    const nodeFetch = globalThis.fetch
    globalThis.fetch = async (input, options) => {
      const url = input instanceof URL ? input : typeof input === 'string' ? new URL(input) : undefined
      return url?.protocol === 'file:'
        ? new Response(await readFile(url), { headers: { 'Content-Type': 'application/wasm' } })
        : nodeFetch(input, options)
    }
    globalThis.WorkerGlobalScope = class WorkerGlobalScope {
      static [Symbol.hasInstance](value) { return value === globalThis }
    }
    globalThis.self = globalThis
    const nativeSetTimeout = globalThis.setTimeout, nativeClearTimeout = globalThis.clearTimeout
    const timers = new Map()
    let timerSequence = 0
    globalThis.setTimeout = (callback, delay, ...args) => {
      const id = ++timerSequence
      timers.set(id, nativeSetTimeout(() => { timers.delete(id); callback(...args) }, delay))
      return id
    }
    globalThis.clearTimeout = id => { nativeClearTimeout(timers.get(id)); timers.delete(id) }
    globalThis.postMessage = (value, options = {}) => parentPort.postMessage(value, Array.isArray(options) ? options : options.transfer ?? [])
    globalThis.addEventListener = (type, callback) => {
      if (type !== 'message') throw new Error('Unexpected Worker event: ' + type)
      parentPort.on('message', data => callback({ data }))
    }
    await import(${JSON.stringify(workerUrl)})
  `
  const bootstrapUrl = new URL('data:text/javascript;base64,' + Buffer.from(bootstrap).toString('base64'))
  return {
    wasmModuleUrl: pathToFileURL(resolve('public/compute/office_compute.js')).href,
    workerFactory() {
      const thread = new ThreadWorker(bootstrapUrl)
      const port = {
        onmessage: null, onerror: null, onmessageerror: null,
        postMessage(value, transfer = []) { thread.postMessage(value, transfer) },
        terminate() { void thread.terminate() },
      }
      thread.on('message', data => port.onmessage?.({ data }))
      thread.on('error', error => port.onerror?.({ message: error.message, error, preventDefault() {} }))
      thread.on('messageerror', error => port.onmessageerror?.({ error }))
      return port
    },
  }
}
