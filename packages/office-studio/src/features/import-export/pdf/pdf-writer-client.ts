import { isWasmErrorData, isWasmTaskMetrics, matchesWasmTaskControl, requireWasmTaskControl, WasmProtocolError, type WasmTaskControl } from '../../../platform/wasm/task-protocol.ts'
import type { ExportOutcome } from '../../../parser/export-contracts.ts'
import type { PdfPageGeometry, PdfWriterProgress, PdfWriterRequest } from './pdf-protocol.ts'
import { isPdfPageGeometry, isPdfPlainRecord, isPdfWriterProgress } from './pdf-protocol.ts'
import { pdfTitleInputBytes } from './pdf-title-input.ts'

export interface PdfWriterClientOptions { signal?: AbortSignal; workerFactory?: () => Worker; deadline: number; check(): void; onProgress?(pages: number): void }
/** One Worker and one retained WASM stream belong to one export. Cancel,
 * timeout, stale revision and completion all release that same owner. */
export class OfficePdfWriterClient {
  private worker: Worker
  private pending?: { type: string; resolve(value: Record<string, unknown>): void; reject(error: unknown): void }
  private disposed = false; private pages = 0; private inputBytes: number; private retained = 0; private peak = 0
  private readonly timeout: ReturnType<typeof setTimeout>
  private readonly abort = () => this.dispose(new WasmProtocolError('CANCELLED', 'PDF 写出已取消。'))
  private readonly started = performance.now()
  private readonly context: WasmTaskControl
  private readonly titleBytes: number
  private readonly options: PdfWriterClientOptions
  private constructor(context: WasmTaskControl, titleBytes: number, options: PdfWriterClientOptions) {
    this.context = context; this.titleBytes = titleBytes; this.options = options
    this.inputBytes = titleBytes
    this.worker = options.workerFactory?.() ?? new Worker(new URL('../../../parser/pdf.worker.ts', import.meta.url), { type: 'module', name: 'office-pdf-writer' })
    this.worker.onmessage = ({ data }: MessageEvent<unknown>) => this.accept(data)
    this.worker.onerror = event => this.dispose(new WasmProtocolError('EXPORT_WORKER_FAILED', 'PDF Worker 异常。', event.message))
    this.worker.onmessageerror = () => this.dispose(new WasmProtocolError('EXPORT_MESSAGE_FAILED', 'PDF Worker 结果无法传输。'))
    this.timeout = setTimeout(() => this.dispose(new WasmProtocolError('EXPORT_TIMEOUT', 'PDF 超过整体转换截止时间。')), Math.max(0, options.deadline - performance.now()))
    options.signal?.addEventListener('abort', this.abort, { once: true })
  }
  static async create(context: WasmTaskControl, title: string, options: PdfWriterClientOptions): Promise<OfficePdfWriterClient> {
    options.check()
    requireWasmTaskControl(context, 'export')
    const titleBytes = pdfTitleInputBytes(title, context.budget)
    if (!Number.isFinite(options.deadline) || performance.now() >= options.deadline) {
      throw new WasmProtocolError('EXPORT_TIMEOUT', 'PDF 转换截止时间无效。')
    }
    const client = new OfficePdfWriterClient(context, titleBytes, options)
    try {
      const response = await client.request({ type: 'begin', context, title,
        moduleUrl: new URL(import.meta.env.BASE_URL + 'wasm-writer/office_writer.js', window.location.href).href }, 'ready')
      if (!isPdfWriterProgress(response.progress, context.budget.maxWorkingBytes) || response.progress.pages !== 0
        || response.progress.inputBytes !== titleBytes) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'PDF 初始所有者计量无效。')
      client.retained = response.progress.retainedBytes; client.peak = response.progress.peakWorkingBytes; client.check()
      return client
    } catch (error) { client.dispose(error); throw error }
  }
  private check(): void {
    this.options.check()
    if (this.disposed || this.options.signal?.aborted) throw new WasmProtocolError('CANCELLED', 'PDF 写出所有者已释放。')
    if (performance.now() >= this.options.deadline) throw new WasmProtocolError('EXPORT_TIMEOUT', 'PDF 超过整体转换截止时间。')
  }
  private accept(value: unknown): void {
    if (!this.pending || this.disposed) return
    try {
      this.check()
      if (!isPdfPlainRecord(value) || !matchesWasmTaskControl(value.context, this.context)) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'PDF 结果身份或版本不匹配。')
      if (value.type === 'error') {
        if (!isWasmErrorData(value.error)) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'PDF 错误结果无效。')
        throw new WasmProtocolError(value.error.code, value.error.message, value.error.details ?? undefined)
      }
      if (value.type !== this.pending.type) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'PDF 页结果与等待阶段不一致。')
      const pending = this.pending; this.pending = undefined; pending.resolve(value)
    } catch (error) { this.dispose(error) }
  }
  private request(value: PdfWriterRequest, expected: string, transfer: Transferable[] = []): Promise<Record<string, unknown>> {
    this.check()
    if (this.pending) throw new WasmProtocolError('EXPORT_BUSY', 'PDF 页必须顺序写出。')
    return new Promise((resolve, reject) => {
      this.pending = { type: expected, resolve, reject }
      try { this.worker.postMessage(value, transfer) } catch (error) { this.dispose(error) }
    })
  }
  get retainedBytes(): number { return this.retained }
  get peakWorkingBytes(): number { return this.peak }
  async append(page: Omit<PdfPageGeometry, 'version' | 'index'>, bytes: Uint8Array<ArrayBuffer>): Promise<PdfWriterProgress> {
    try {
      this.check()
      if (!isPdfPlainRecord(page) || Object.keys(page).length !== 4
        || !isPdfPageGeometry({ ...page, version: 1, index: this.pages })) throw new WasmProtocolError('EXPORT_INVALID_INPUT', 'PDF 页面尺寸无效。')
      if (!(bytes instanceof Uint8Array) || !(bytes.buffer instanceof ArrayBuffer) || !bytes.byteLength
        || bytes.byteOffset !== 0 || bytes.byteLength !== bytes.buffer.byteLength
        || this.inputBytes + bytes.byteLength > this.context.budget.maxInputBytes) throw new WasmProtocolError('WASM_MEMORY_LIMIT', 'PDF 页面编码超过输入预算。')
      const nextBytes = this.inputBytes + bytes.byteLength
      const response = await this.request({ type: 'page', context: this.context, page: { ...page, version: 1, index: this.pages }, bytes }, 'page', [bytes.buffer])
      if (!isPdfWriterProgress(response.progress, this.context.budget.maxWorkingBytes) || response.progress.pages !== this.pages + 1
        || response.progress.inputBytes !== nextBytes || response.progress.peakWorkingBytes < this.peak) {
        throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'PDF 页进度包含无效的工作内存计量。')
      }
      this.pages++; this.inputBytes = nextBytes; this.retained = response.progress.retainedBytes; this.peak = response.progress.peakWorkingBytes
      this.options.onProgress?.(this.pages); this.check()
      return { pages: this.pages, inputBytes: this.inputBytes, retainedBytes: this.retained, peakWorkingBytes: this.peak }
    } catch (error) {
      this.dispose(error); throw error
    }
  }
  async finish(): Promise<ExportOutcome> {
    try {
      const value = await this.request({ type: 'finish', context: this.context }, 'success')
      this.check()
      if (!(value.bytes instanceof Uint8Array) || !(value.bytes.buffer instanceof ArrayBuffer) || value.bytes.byteOffset !== 0
        || value.bytes.byteLength !== value.bytes.buffer.byteLength || !value.bytes.byteLength || value.bytes.byteLength > this.context.budget.maxOutputBytes
        || !isWasmTaskMetrics(value.metrics) || value.metrics.boundary.inputCopies !== this.pages + (this.titleBytes > 0 ? 1 : 0) || value.metrics.boundary.inputBytes !== this.inputBytes
        || value.metrics.encoding?.utf8Conversions !== 1 || value.metrics.encoding.utf8Bytes !== this.titleBytes
        || value.metrics.boundary.outputCopies !== 1 || value.metrics.boundary.outputBytes !== value.bytes.byteLength
        || value.metrics.transport.inputTransfers !== this.pages || value.metrics.transport.inputBytes !== this.inputBytes - this.titleBytes
        || value.metrics.transport.outputTransfers !== 1 || value.metrics.transport.outputBytes !== value.bytes.byteLength) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'PDF 输出或传输计量不匹配。')
      return { bytes: value.bytes, warnings: [], context: this.context, metrics: { ...value.metrics, totalMs: performance.now() - this.started } }
    } finally { this.dispose() }
  }
  dispose(reason: unknown = new WasmProtocolError('CANCELLED', 'PDF 写出所有者已释放。')): void {
    if (this.disposed) return
    this.disposed = true; clearTimeout(this.timeout); this.options.signal?.removeEventListener('abort', this.abort)
    this.worker.onmessage = this.worker.onerror = this.worker.onmessageerror = null; this.worker.terminate()
    const pending = this.pending; this.pending = undefined; pending?.reject(reason)
  }
}
