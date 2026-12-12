import type { PdfOcrServiceFactory, PdfOcrSpan } from '@office-studio/office-studio'

// OCR holds its model in linear memory across pages, so admit one job per host.
const queued = new Set<() => void>()
let active = false
function release(): void {
  const next = queued.values().next().value
  if (!next) { active = false; return }
  queued.delete(next)
  next()
}

function admit(signal: AbortSignal): Promise<void> {
  signal.throwIfAborted()
  if (!active) {
    active = true
    return Promise.resolve()
  }
  return new Promise((resolve, reject) => {
    const grant = () => { signal.removeEventListener('abort', cancel); resolve() }
    const cancel = () => { queued.delete(grant); reject(signal.reason) }
    queued.add(grant)
    signal.addEventListener('abort', cancel, { once: true })
  })
}

export const createWorkbenchPdfOcr: PdfOcrServiceFactory = ({ languages, dpi }) => {
  if (!languages.every(language => language === 'eng' || language === 'chi_sim')) throw new Error('Unsupported PDF recognition language.')
  const assetRoot = new URL(import.meta.env.BASE_URL + 'pdf-ocr', window.location.href).href
  const lifetime = new AbortController()
  let worker: Worker | undefined
  let admitted = false, busy = false
  const retire = () => {
    const transport = worker
    worker = undefined
    try { transport?.terminate() }
    finally { if (admitted) { admitted = false; release() } }
  }
  return {
    async recognize(png, signal) {
      if (busy) throw new Error('PDF recognition is already running for this job.')
      busy = true
      try {
        const deadline = AbortSignal.timeout(120_000)
        const task = AbortSignal.any([signal, lifetime.signal, deadline])
        if (!worker) {
          await admit(task)
          admitted = true
          task.throwIfAborted()
          worker = new Worker(new URL('./pdf-ocr.worker.ts', import.meta.url), { type: 'module', name: 'pdf-ocr' })
        }
        const transport = worker
        return await new Promise<readonly PdfOcrSpan[]>((resolve, reject) => {
          const finish = () => {
            task.removeEventListener('abort', abort)
            transport.onmessage = transport.onerror = transport.onmessageerror = null
          }
          const abort = () => { finish(); reject(task.reason) }
          if (task.aborted) { abort(); return }
          task.addEventListener('abort', abort, { once: true })
          transport.onmessage = ({ data }) => {
            finish()
            if (typeof data?.error === 'string') reject(new Error(data.error))
            else if (Array.isArray(data?.spans)) resolve(data.spans)
            else reject(new Error('Invalid PDF recognition response.'))
          }
          transport.onerror = event => { finish(); reject(new Error(event.message || 'PDF recognition worker failed.')) }
          transport.onmessageerror = () => { finish(); reject(new Error('PDF recognition response could not be read.')) }
          try { transport.postMessage({ png, languages, dpi, assetRoot }) }
          catch (error) { finish(); reject(error) }
        })
      } catch (error) {
        // A cancelled worker may still deliver a previous page. Never install
        // another page's message handlers on that transport.
        retire()
        throw error
      } finally { busy = false }
    },
    dispose() {
      lifetime.abort()
      retire()
    },
  }
}
