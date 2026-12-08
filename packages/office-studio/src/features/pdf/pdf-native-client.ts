import {
  createWasmTaskControl, isWasmErrorData, isWasmRecord, isWasmTaskMetrics, matchesWasmTaskControl, WasmProtocolError,
} from '../../platform/wasm/task-protocol.ts'
import type { WasmTaskBudget, WasmTaskMetrics } from '../../platform/wasm/task-protocol.ts'
import type { PdfPage } from './pdf-page-plan.ts'

export type PdfGeometry = Pick<PdfPage, 'width' | 'height' | 'rotation'>
type PdfWritePage = Omit<PdfPage, 'id'>
export type NativePdfRequest =
  | { type: 'inspect'; source: Blob }
  | { type: 'write'; source: Blob | null; plan: readonly PdfWritePage[] }

export interface NativePdfTaskOptions {
  signal?: AbortSignal
  budget?: Partial<WasmTaskBudget>
  onMetrics?(metrics: WasmTaskMetrics): void
}

const nativeModule = () => new URL(import.meta.env.BASE_URL + 'wasm-pdf/office_pdf.js', globalThis.location?.href ?? import.meta.url).href
let taskSequence = 0

function pageGeometry(value: unknown): value is PdfGeometry {
  return isWasmRecord(value) && typeof value.width === 'number' && Number.isFinite(value.width) && value.width > 0
    && typeof value.height === 'number' && Number.isFinite(value.height) && value.height > 0
    && [0, 90, 180, 270].some(rotation => rotation === value.rotation)
}

export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'inspect' }>, options: NativePdfTaskOptions,
): Promise<PdfGeometry[]>
export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'write' }>, options: NativePdfTaskOptions,
): Promise<Uint8Array<ArrayBuffer>>
export function runNativePdf(
  createWorker: () => Worker,
  unitId: string,
  baseRevision: number,
  request: NativePdfRequest,
  options: NativePdfTaskOptions,
): Promise<PdfGeometry[] | Uint8Array<ArrayBuffer>> {
  options.signal?.throwIfAborted()
  const context = createWasmTaskControl(request.type === 'inspect' ? 'parse' : 'export',
    `pdf-${++taskSequence}`, unitId, baseRevision, options.budget)
  if (request.source && request.source.size > Math.min(context.budget.maxInputBytes, context.budget.maxWorkingBytes / 6)) {
    throw new WasmProtocolError('WASM_MEMORY_LIMIT', 'PDF source exceeds the input budget.')
  }
  const moduleUrl = nativeModule()
  const worker = createWorker()
  return new Promise((resolve, reject) => {
    let settled = false
    const finish = (operation: () => void) => {
      if (settled) return
      settled = true
      clearTimeout(timeout)
      options.signal?.removeEventListener('abort', abort)
      worker.onmessage = null
      worker.onerror = null
      worker.onmessageerror = null
      try { worker.terminate() } finally { operation() }
    }
    const fail = (error: unknown) => finish(() => reject(error))
    const abort = () => fail(options.signal?.reason ?? new DOMException('PDF task cancelled.', 'AbortError'))
    const timeout = setTimeout(() => fail(new WasmProtocolError('PDF_TIMEOUT', 'PDF task exceeded its deadline.')), 60_000)
    options.signal?.addEventListener('abort', abort, { once: true })
    worker.onerror = event => fail(new WasmProtocolError('PDF_WORKER_FAILED', 'PDF Worker failed.', event.message))
    worker.onmessageerror = () => fail(new WasmProtocolError('PDF_WORKER_FAILED', 'PDF result could not be transferred.'))
    worker.onmessage = ({ data }: MessageEvent<unknown>) => {
      try {
        if (!isWasmRecord(data) || !matchesWasmTaskControl(data.context, context)) {
          throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'PDF Worker returned a stale result.')
        }
        if (isWasmErrorData(data.error)) throw new WasmProtocolError(data.error.code, data.error.message, data.error.details ?? undefined)
        if (!isWasmTaskMetrics(data.metrics)) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF task metrics.')
        let result: PdfGeometry[] | Uint8Array<ArrayBuffer>
        if (request.type === 'inspect') {
          if (!Array.isArray(data.pages) || !data.pages.length || data.pages.length > 4000 || !data.pages.every(pageGeometry)) {
            throw new WasmProtocolError('PDF_INVALID', 'Invalid page information returned by the PDF reader.')
          }
          result = data.pages
        } else {
          const bytes = data.bytes
          if (!(bytes instanceof Uint8Array) || !(bytes.buffer instanceof ArrayBuffer)
            || bytes.byteOffset !== 0 || bytes.byteLength !== bytes.buffer.byteLength
            || bytes.byteLength > context.budget.maxOutputBytes
            || bytes[0] !== 0x25 || bytes[1] !== 0x50 || bytes[2] !== 0x44 || bytes[3] !== 0x46 || bytes[4] !== 0x2d) {
            throw new WasmProtocolError('PDF_INVALID', 'Invalid native PDF output.')
          }
          result = bytes as Uint8Array<ArrayBuffer>
        }
        options.onMetrics?.(data.metrics)
        options.signal?.throwIfAborted()
        finish(() => resolve(result))
      } catch (error) { fail(error) }
    }
    try {
      options.signal?.throwIfAborted()
      worker.postMessage({ ...request, context, moduleUrl })
    } catch (error) { fail(error) }
  })
}
