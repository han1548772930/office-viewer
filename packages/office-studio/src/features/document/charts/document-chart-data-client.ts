import type { DocumentChartData } from '../../../domain/document-charts.ts'
import { assertDocumentChartData } from './document-chart-model.ts'
import { createWasmTaskControl, isWasmErrorData, isWasmRecord, isWasmTaskMetrics, matchesWasmTaskControl,
  WasmProtocolError, type WasmTaskBudget, type WasmTaskControl, type WasmTaskMetrics } from '../../../platform/wasm/task-protocol.ts'
import type { DocumentChartDataRequest } from './document-chart-data-packet.ts'

/** Local dispatch threshold; its performance remains subject to the shared
 * same-dataset benchmark. It does not change the accepted data/model budget. */
export const DOCUMENT_CHART_UI_WORKER_TEXT_THRESHOLD = 64 * 1024
export interface DocumentChartDataPreparationOptions {
  signal?: AbortSignal
  assertCurrent(): void
  timeoutMs?: number
  budget?: Partial<WasmTaskBudget>
}
export interface PreparedDocumentChartData {
  data: DocumentChartData
  task: { context: WasmTaskControl; metrics: WasmTaskMetrics }
}
interface Pending {
  worker: Worker
  release(): void
  reject(error: Error): void
}
export class DocumentChartDataPreparation {
  private pending?: Pending
  private generation = 0
  private disposed = false
  private readonly workerFactory: () => Worker
  constructor(workerFactory: () => Worker = () => new Worker(new URL('./document-chart-data.worker.ts', import.meta.url),
    { type: 'module', name: 'office-document-chart-data' })) { this.workerFactory = workerFactory }
  cancel(error: Error = new DOMException('图表默认数据读取已取消。', 'AbortError')): void {
    this.generation++
    const pending = this.pending
    if (!pending) return
    this.pending = undefined; pending.release(); pending.reject(error)
  }
  dispose(): void { this.disposed = true; this.cancel() }
  async prepare(text: string, unitId: string, baseRevision: number,
    options: DocumentChartDataPreparationOptions): Promise<PreparedDocumentChartData> {
    if (this.disposed) throw new WasmProtocolError('WORKER_OWNER_CLOSED', '图表数据宿主已释放。')
    if (typeof text !== 'string') throw new TypeError('图表默认数据必须为文字。')
    this.cancel(new DOMException('图表默认数据读取已被替代。', 'AbortError'))
    const generation = this.generation, started = performance.now(),
      context = createWasmTaskControl('parse', crypto.randomUUID(), unitId, baseRevision, options.budget), timeoutMs = options.timeoutMs ?? 120_000
    if (!Number.isFinite(timeoutMs) || timeoutMs <= 0 || timeoutMs > 2_147_483_647) throw new RangeError('图表数据读取超时设置无效。')
    const assertCurrent = () => {
      if (this.disposed || generation !== this.generation || options.signal?.aborted) throw new DOMException('图表默认数据读取已取消。', 'AbortError')
      options.assertCurrent()
    }
    assertCurrent()
    // Opening remains a synchronous boolean operation. Yield after its draft
    // has opened before allocating and transferring the large input buffer.
    await new Promise<void>(resolve => setTimeout(resolve, 0))
    assertCurrent()
    if (/[\uD800-\uDFFF]/u.test(text)) throw new TypeError('图表默认文字含无效 UTF-16。')
    const bytes = new TextEncoder().encode(text), inputBytes = bytes.byteLength
    if (inputBytes > context.budget.maxInputBytes || inputBytes + text.length * 2 > context.budget.maxWorkingBytes) {
      throw new WasmProtocolError('WASM_MEMORY_LIMIT', '图表默认数据超过读取预算。')
    }
    assertCurrent()
    return new Promise((resolve, reject) => {
      let worker: Worker | undefined, timer: ReturnType<typeof setTimeout> | undefined
      const release = () => {
        if (timer !== undefined) clearTimeout(timer)
        options.signal?.removeEventListener('abort', abort)
        if (worker) {
          worker.onmessage = null; worker.onerror = null; worker.onmessageerror = null
          try { worker.terminate() } catch { /* Preserve the task outcome if a retired transport throws. */ }
        }
      }
      const fail = (error: unknown) => {
        if (this.pending !== pending) return
        this.pending = undefined; release(); reject(error instanceof Error ? error : new Error(String(error)))
      }
      const abort = () => fail(new DOMException('图表默认数据读取已取消。', 'AbortError'))
      let pending: Pending | undefined
      try {
        worker = this.workerFactory()
        pending = { worker, release, reject }; this.pending = pending
        timer = setTimeout(() => fail(new WasmProtocolError('PARSE_TIMEOUT', '图表默认数据读取超时。')), timeoutMs)
        options.signal?.addEventListener('abort', abort, { once: true })
        assertCurrent()
        worker.onerror = event => fail(new WasmProtocolError('WORKER_FAILED', '图表数据任务异常：' + event.message))
        worker.onmessageerror = () => fail(new WasmProtocolError('WORKER_MESSAGE_FAILED', '图表数据结果无法传输。'))
        worker.onmessage = ({ data }: MessageEvent<unknown>) => {
          if (this.pending !== pending) return
          try {
            assertCurrent()
            if (!isWasmRecord(data) || !matchesWasmTaskControl(data.context, context)) {
              throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', '图表数据任务身份或版本不匹配。')
            }
            if (data.type === 'error') {
              if (!isWasmErrorData(data.error)) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', '图表数据错误无效。')
              throw new WasmProtocolError(data.error.code, data.error.details ?? data.error.message)
            }
            const result = data.bytes, metrics = data.metrics
            if (data.type !== 'success' || !(result instanceof ArrayBuffer) || !result.byteLength
              || result.byteLength > context.budget.maxOutputBytes || result.byteLength > context.budget.maxWorkingBytes
              || !isWasmTaskMetrics(metrics) || metrics.boundary.inputCopies !== 0 || metrics.boundary.inputBytes !== 0
              || metrics.boundary.outputCopies !== 0 || metrics.boundary.outputBytes !== 0 || metrics.boundary.rustBufferClones !== 0
              || metrics.boundary.controlDtoConversions !== 0 || metrics.boundary.jsonConversions !== 4
              || metrics.transport.inputTransfers !== 1 || metrics.transport.inputBytes !== inputBytes
              || metrics.transport.outputTransfers !== 1 || metrics.transport.outputBytes !== result.byteLength
              || metrics.transport.structuredResultMessages !== 0 || metrics.encoding?.utf8Conversions !== 3
              || metrics.encoding.utf8Bytes !== inputBytes + result.byteLength * 2) {
              throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', '图表数据结果或传输计量无效。')
            }
            const json = new TextDecoder('utf-8', { fatal: true }).decode(result)
            if (result.byteLength + json.length * 2 > context.budget.maxWorkingBytes) {
              throw new WasmProtocolError('WASM_MEMORY_LIMIT', '图表数据结果超过接收缓冲区预算。')
            }
            const matrix: unknown = JSON.parse(json)
            assertDocumentChartData(matrix); assertCurrent()
            this.pending = undefined; release()
            resolve({ data: matrix, task: { context, metrics: { ...metrics,
              boundary: { ...metrics.boundary, jsonConversions: metrics.boundary.jsonConversions + 2 },
              encoding: { utf8Conversions: metrics.encoding.utf8Conversions + 3,
                utf8Bytes: metrics.encoding.utf8Bytes + inputBytes + result.byteLength * 2 }, totalMs: performance.now() - started } } })
          } catch (error) { fail(error) }
        }
        const request: DocumentChartDataRequest = { type: 'prepare-document-chart-data', context, bytes: bytes.buffer as ArrayBuffer }
        worker.postMessage(request, [request.bytes])
      } catch (error) {
        if (pending && this.pending === pending) fail(error)
        else { release(); reject(error instanceof Error ? error : new Error(String(error))) }
      }
    })
  }
}
