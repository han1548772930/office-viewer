import { createWasmTaskControl, isWasmErrorData, isWasmRecord, matchesWasmTaskControl, type WasmTaskBudget } from '../../../platform/wasm/task-protocol'
import type { DocumentTextMatchingOptions } from './document-text-matcher'
import { documentTextSearchCount, isDocumentTextSearchMetrics, prepareDocumentTextSearchBuffers,
  type DocumentTextSearchProgress, type DocumentTextSearchRequest, type DocumentTextSearchResult, type DocumentTextSearchScope } from './document-text-search-protocol'

export interface DocumentTextSearchTaskOptions extends DocumentTextMatchingOptions {
  unitId: string; revision?: number; maxResults?: number; signal?: AbortSignal; deadline?: number; budget?: Partial<WasmTaskBudget>
  assertCurrent?: () => void; onProgress?: (progress: DocumentTextSearchProgress) => void
}
export class DocumentTextSearchTaskError extends Error {
  readonly code: string;
  constructor(code: string, message: string) { super(message);
    this.code = code;
     this.name = 'DocumentTextSearchTaskError' }
}

/** Each call owns its Worker and buffers. Releasing a live editor cannot cancel
 * a separately created history or API owner. Queue admission is explicit. */
export class DocumentTextSearchComputeService {
  private readonly pending = new Set<{ cancel(): void }>()
  private disposed = false
  private readonly workerFactory: () => Worker;
  constructor(workerFactory: () => Worker = () => new Worker(new URL('./document-text-search.worker.ts', import.meta.url), { type: 'module', name: 'office-document-search' })) {
    this.workerFactory = workerFactory;
    }

  async run(scopes: readonly DocumentTextSearchScope[], query: string, options: DocumentTextSearchTaskOptions): Promise<DocumentTextSearchResult> {
    if (this.disposed) throw new DocumentTextSearchTaskError('DOCUMENT_SEARCH_DISPOSED', '查找计算宿主已释放。')
    if (this.pending.size >= 2) throw new DocumentTextSearchTaskError('DOCUMENT_SEARCH_BACKPRESSURE', '查找宿主同时任务超过两个。')
    options.assertCurrent?.()
    if (options.signal?.aborted) throw options.signal.reason ?? new DOMException('查找已取消。', 'AbortError')
    if (typeof query !== 'string' || query.length > 32768) throw new TypeError('查找文本无效。')
    const maxResults = options.maxResults ?? 1000000, deadline = options.deadline ?? Date.now() + 60_000
    if (!Number.isSafeInteger(maxResults) || maxResults < 1 || maxResults > 1000000 || !Number.isFinite(deadline)
      || deadline <= Date.now() || deadline - Date.now() > 2_147_483_647) throw new RangeError('查找截止时间或结果预算无效。')
    const context = createWasmTaskControl('documentSearch', crypto.randomUUID(), options.unitId, options.revision ?? 0,
      { maxInputBytes: 64 * 1024 * 1024, maxOutputBytes: 16 * 1024 * 1024, maxWorkingBytes: 256 * 1024 * 1024, ...options.budget })
    const prepared = prepareDocumentTextSearchBuffers(scopes, context, maxResults)
    options.assertCurrent?.()
    const inputBytes = prepared.text.byteLength + prepared.scopes.byteLength, started = performance.now()
    return new Promise((resolve, reject) => {
      let worker: Worker | undefined, settled = false, timer: ReturnType<typeof setTimeout> | undefined, processed = 0, scanned = 0
      const cleanup = () => {
        worker?.terminate(); if (worker) { worker.onmessage = null; worker.onerror = null; worker.onmessageerror = null }
        options.signal?.removeEventListener('abort', cancel); if (timer !== undefined) clearTimeout(timer); this.pending.delete(job)
      }
      const finish = (error?: unknown, result?: DocumentTextSearchResult) => {
        if (settled) return; settled = true; cleanup(); if (error !== undefined) reject(error); else resolve(result!)
      }
      const cancel = () => finish(options.signal?.reason ?? new DOMException('查找已取消。', 'AbortError')), job = { cancel }
      this.pending.add(job)
      try {
        worker = this.workerFactory()
        worker.onerror = event => finish(new DocumentTextSearchTaskError('DOCUMENT_SEARCH_WORKER_FAILED', '查找 Worker 异常：' + event.message))
        worker.onmessageerror = () => finish(new DocumentTextSearchTaskError('DOCUMENT_SEARCH_PROTOCOL', '查找 Worker 结果无法传输。'))
        worker.onmessage = ({ data }: MessageEvent<unknown>) => {
          if (settled) return
          try {
            if (!isWasmRecord(data)) throw new DocumentTextSearchTaskError('DOCUMENT_SEARCH_PROTOCOL', '查找 Worker 消息无效。')
            if (data.type === 'protocol-error') { if (!isWasmErrorData(data.error)) throw new TypeError('查找错误 DTO 无效。'); throw new DocumentTextSearchTaskError(data.error.code, data.error.message) }
            if (!matchesWasmTaskControl(data.context, context)) throw new DocumentTextSearchTaskError('DOCUMENT_SEARCH_PROTOCOL', '查找 Worker 宿主、版本或预算不匹配。')
            options.assertCurrent?.(); if (options.signal?.aborted) { cancel(); return }
            if (Date.now() > deadline) throw new DocumentTextSearchTaskError('DOCUMENT_SEARCH_TIMEOUT', '查找任务已超过截止时间。')
            if (data.type === 'error') { if (!isWasmErrorData(data.error)) throw new TypeError('查找错误 DTO 无效。'); throw new DocumentTextSearchTaskError(data.error.code, data.error.message) }
            if (data.type === 'progress') {
              const value = data.progress
              if (!isWasmRecord(value) || !documentTextSearchCount(value.processedTargets) || value.processedTargets < processed || value.processedTargets > scopes.length
                || value.totalTargets !== scopes.length || !documentTextSearchCount(value.scannedTextUnits) || value.scannedTextUnits < scanned
                || value.scannedTextUnits > scopes.reduce((sum, scope) => sum + scope.to - scope.from, 0)) throw new TypeError('查找进度无效。')
              processed = value.processedTargets; scanned = value.scannedTextUnits
              options.onProgress?.({ processedTargets: processed, totalTargets: scopes.length, scannedTextUnits: scanned }); return
            }
            if (data.type !== 'success' || !(data.ranges instanceof Uint32Array) || !(data.ranges.buffer instanceof ArrayBuffer)
              || data.ranges.byteOffset !== 0 || data.ranges.byteLength !== data.ranges.buffer.byteLength || data.ranges.length % 3 !== 0
              || data.ranges.length / 3 > maxResults || !isDocumentTextSearchMetrics(data.metrics)) throw new TypeError('查找结果或计量无效。')
            const metrics = data.metrics, outputBytes = data.ranges.byteLength
            if (metrics.transport.inputTransfers !== 2 || metrics.transport.inputBytes !== inputBytes || metrics.transport.outputTransfers !== 1
              || metrics.transport.outputBytes !== outputBytes || metrics.transport.structuredResultMessages !== 0
              || metrics.preparation.textBufferCopyBytes + metrics.preparation.descriptorBufferCopyBytes !== inputBytes
              || metrics.worker.decodedTextCopyBytes !== metrics.preparation.textBufferCopyBytes || metrics.worker.resultAssemblyCopyBytes !== outputBytes
              || metrics.worker.estimatedPeakBytes !== prepared.estimatedPeakBytes
              || Object.values(metrics.boundary).some(value => value !== 0)) throw new TypeError('查找传输或复制计量不匹配。')
            let previousScope = -1, previousEnd = 0
            for (let offset = 0; offset < data.ranges.length; offset += 3) {
              const [index, start, end] = data.ranges.subarray(offset, offset + 3), scope = scopes[index]
              if (!scope || index < previousScope || start < scope.from || end <= start || end > scope.to
                || index === previousScope && start < previousEnd) throw new RangeError('查找结果顺序或范围无效。')
              previousScope = index; previousEnd = end
            }
            options.assertCurrent?.()
            finish(undefined, { ranges: data.ranges, metrics: { ...metrics, totalMs: performance.now() - started } })
          } catch (error) { finish(error) }
        }
        timer = setTimeout(() => finish(new DocumentTextSearchTaskError('DOCUMENT_SEARCH_TIMEOUT', '查找任务已超过截止时间。')), Math.max(1, deadline - Date.now()))
        options.signal?.addEventListener('abort', cancel, { once: true })
        if (options.signal?.aborted) { cancel(); return }
        const request: DocumentTextSearchRequest = { type: 'document-text-search', context, query,
          options: { caseSensitive: options.caseSensitive, wholeWord: options.wholeWord, locale: options.locale },
          text: prepared.text, scopes: prepared.scopes, maxResults, deadline }
        worker.postMessage(request, [prepared.text.buffer, prepared.scopes.buffer])
      } catch (error) { finish(error) }
    })
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; for (const job of [...this.pending]) job.cancel() }
}
