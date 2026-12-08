import { createReadStream } from 'node:fs'
import { readFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import type { Plugin } from 'vite'

const resolve = createRequire(import.meta.url).resolve
const assets = new Map([
  ['worker.min.js', 'tesseract.js/dist/worker.min.js'],
  ['worker.min.js.LICENSE.txt', 'tesseract.js/dist/worker.min.js.LICENSE.txt'],
  ['tesseract.js.LICENSE.md', 'tesseract.js/LICENSE.md'],
  ['LICENSE', 'tesseract.js-core/LICENSE'],
  ['tesseract-core-lstm.wasm.js', 'tesseract.js-core/tesseract-core-lstm.wasm.js'],
  ['tesseract-core-simd-lstm.wasm.js', 'tesseract.js-core/tesseract-core-simd-lstm.wasm.js'],
  ['tesseract-core-relaxedsimd-lstm.wasm.js', 'tesseract.js-core/tesseract-core-relaxedsimd-lstm.wasm.js'],
  ['eng.traineddata.gz', '@tesseract.js-data/eng/4.0.0_best_int/eng.traineddata.gz'],
  ['chi_sim.traineddata.gz', '@tesseract.js-data/chi_sim/4.0.0_best_int/chi_sim.traineddata.gz'],
])

// Unmodified Tesseract.js 7.0.0 Apache-2.0 worker/core and tessdata language assets.
export function pdfOcrAssets(): Plugin {
  return {
    name: 'workbench-pdf-ocr-assets',
    configureServer(server) {
      const base = new URL(server.config.base, 'http://localhost').pathname
      server.middlewares.use(base + 'pdf-ocr/', (request, response, next) => {
        if (request.method !== 'GET') return next()
        const name = (request.url ?? '').split('?')[0]!.replace(/^\//, '')
        const dependency = assets.get(name)
        if (!dependency) return next()
        response.setHeader('Content-Type', name.endsWith('.js') ? 'text/javascript' : 'application/octet-stream')
        const stream = createReadStream(resolve(dependency))
        response.on('close', () => stream.destroy())
        stream.on('error', next)
        stream.pipe(response)
      })
    },
    async generateBundle() {
      for (const [name, dependency] of assets) {
        this.emitFile({ type: 'asset', fileName: 'pdf-ocr/' + name, source: await readFile(resolve(dependency)) })
      }
    },
  }
}
