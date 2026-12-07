import { cachedDocumentMath, DOCUMENT_MATH_CACHE_BYTES, validateDocumentMathVector } from './latex-mathjax'
import { LatexFormulaError } from './latex-parser'
import type { DocumentMathRequestItem, DocumentMathWorkerReply, DocumentMathWorkerRequest } from './latex-math-protocol'
import type { DocumentMathVector } from './latex-mathjax-types'

export interface DocumentMathPreparationOptions {
  documentId: string; modelRevision: number; signal?: AbortSignal; isCurrent?(): boolean; deadline?: number
  onMathMetrics?(metrics: DocumentMathWorkerReply['metrics']): void
  onProgress?(completed: number, total: number): void
}
type MathError = { message: string; offset: number }
type PreparedMath = { bytes: number } & ({ vector: DocumentMathVector } | { error: MathError })

/** TeX compilation is synchronous inside one reusable, owned Worker. Cancel
 * terminates it, since postMessage cannot interrupt the TeX execution stack. */
export class DocumentMathPreparation {
  private readonly pending = new Map<string, DocumentMathRequestItem>()
  private readonly cache = new Map<string, PreparedMath>()
  private active?: { worker: Worker; cancel(): void }
  private worker?: Worker
  private request = 0
  private disposed = false
  private residentBytes = 0
  private readonly activeKeys = new Set<string>()

  private readonly maximumBytes: number;
  private readonly workerFactory?: () => Worker
  constructor(maximumBytes = DOCUMENT_MATH_CACHE_BYTES, workerFactory?: () => Worker) {
    this.workerFactory = workerFactory

    this.maximumBytes = maximumBytes;
  }

  begin(): void {
    this.active?.cancel()
    this.activeKeys.clear()
    this.nextPass()
  }

  nextPass(): void { this.pending.clear() }

  resolve(source: string, display: boolean): DocumentMathVector | undefined {
    if (this.disposed) throw new Error('DOC_MATH_DISPOSED: 数学排版宿主已释放。')
    const key = `${display ? 1 : 0}\0${source}`
    this.activeKeys.add(key)
    const entry = this.cache.get(key)
    if (entry) {
      this.cache.delete(key)
      this.cache.set(key, entry)
      if ('error' in entry) throw new LatexFormulaError(entry.error.message, entry.error.offset)
      return entry.vector
    }
    const value = cachedDocumentMath(source, display)
    if (value) this.retain(key, { bytes: value.byteLength + key.length * 2, vector: value })
    if (!value) this.pending.set(key, { key, source, display })
    return value
  }

  private retain(key: string, entry: PreparedMath): void {
    const previous = this.cache.get(key)
    if (previous) this.residentBytes -= previous.bytes
    for (const [candidate, value] of this.cache) {
      if (this.residentBytes + entry.bytes <= this.maximumBytes) break
      if (this.activeKeys.has(candidate)) continue
      this.cache.delete(candidate)
      this.residentBytes -= value.bytes
    }
    if (this.residentBytes + entry.bytes > this.maximumBytes) {
      if (previous) this.residentBytes += previous.bytes
      throw new Error('DOC_MATH_MEMORY_LIMIT: 当前文档公式超过布局缓存预算。')
    }
    this.cache.set(key, entry)
    this.residentBytes += entry.bytes
  }

  get hasPending(): boolean { return this.pending.size > 0 }
  private current(options: DocumentMathPreparationOptions): void {
    if (this.disposed || options.signal?.aborted) throw new Error('DOC_MATH_CANCELLED: 数学排版已取消。')
    if (options.isCurrent?.() === false) throw new Error('DOC_MATH_STALE: 数学排版上下文已失效。')
    if (options.deadline !== undefined && performance.now() >= options.deadline) throw new Error('DOC_MATH_TIMEOUT: 数学排版已超时。')
  }
  async prepare(options: DocumentMathPreparationOptions): Promise<void> {
    this.current(options)
    const items = [...this.pending.values()]
    if (items.length) options.onProgress?.(0, items.length)
    for (let start = 0; start < items.length;) {
      this.current(options)
      let end = start, bytes = 0
      while (end < items.length && end - start < 16 && (end === start || bytes + items[end]!.source.length * 2 <= 131_072)) bytes += items[end++]!.source.length * 2
      const batch = items.slice(start, end), response = await this.submit(batch, options)
      this.current(options)
      const matched = new Set<string>()
      if (!Array.isArray(response.results) || response.results.length !== batch.length) throw new Error('DOC_MATH_PROTOCOL: 数学结果数量不匹配。')
      const metrics = response.metrics
      if (!metrics || metrics.processed !== batch.length || metrics.structuredConversions !== 2
        || !Number.isSafeInteger(metrics.inputBytes) || metrics.inputBytes !== bytes
        || !Number.isSafeInteger(metrics.outputBytes) || metrics.outputBytes < 0
        || !Number.isFinite(metrics.elapsedMs) || metrics.elapsedMs < 0) throw new Error('DOC_MATH_PROTOCOL: 数学任务计量无效。')
      for (const result of response.results) {
        if (!result || typeof result !== 'object') throw new Error('DOC_MATH_PROTOCOL: 数学结果格式无效。')
        const item = batch.find(item => item.key === result.key)
        if (!item || matched.has(item.key) || result.source !== item.source || result.display !== item.display || (!!result.error === !!result.vector)) throw new Error('DOC_MATH_PROTOCOL: 数学结果身份不匹配。')
        matched.add(item.key)
        if (result.error) {
          if (typeof result.error.message !== 'string' || !Number.isSafeInteger(result.error.offset) || result.error.offset < 0 || result.error.offset > result.source.length) throw new Error('DOC_MATH_PROTOCOL: 数学错误位置无效。')
          this.retain(item.key, { bytes: (item.key.length + result.error.message.length) * 2 + 64, error: result.error })
        } else {
          const vector = validateDocumentMathVector(item.source, result.vector!)
          this.retain(item.key, { bytes: vector.byteLength + item.key.length * 2, vector })
        }
        this.pending.delete(item.key)
      }
      options.onMathMetrics?.(response.metrics)
      start = end
      options.onProgress?.(start, items.length)
      await new Promise<void>(resolve => setTimeout(resolve, 0)); this.current(options)
    }
  }
  private submit(items: DocumentMathRequestItem[], options: DocumentMathPreparationOptions): Promise<DocumentMathWorkerReply> {
    this.active?.cancel()
    if (!this.worker) this.worker = this.workerFactory?.() ?? new Worker(new URL('./latex-math.worker.ts', import.meta.url), { type: 'module', name: 'office-document-math' })
    const worker = this.worker, requestId = `document-math:${++this.request}`, request: DocumentMathWorkerRequest = {
      protocolVersion: 2, requestId, unitId: options.documentId, baseRevision: options.modelRevision, kind: 'documentMath', items, maximumBytes: 16 * 1024 * 1024 }
    return new Promise((resolve, reject) => {
      let done = false
      const clean = (): void => { clearTimeout(timeout); options.signal?.removeEventListener('abort', cancel); worker.removeEventListener('message', receive); worker.removeEventListener('error', failure); worker.removeEventListener('messageerror', failure); if (this.active?.worker === worker) this.active = undefined }
      const finish = (error?: Error, value?: DocumentMathWorkerReply): void => {
        if (done) return
        done = true; clean()
        if (error) { worker.terminate(); if (this.worker === worker) this.worker = undefined; reject(error) } else resolve(value!)
      }
      const cancel = (): void => finish(new Error('DOC_MATH_CANCELLED: 数学排版已取消。'))
      const failure = (): void => finish(new Error('DOC_MATH_WORKER_FAILED: 数学排版线程失败。'))
      const receive = (event: MessageEvent<DocumentMathWorkerReply>): void => {
        const value = event.data
        if (!value || value.protocolVersion !== 2 || value.requestId !== requestId || value.unitId !== options.documentId || value.baseRevision !== options.modelRevision || value.kind !== 'documentMath') return finish(new Error('DOC_MATH_PROTOCOL: 数学线程响应不匹配。'))
        if (value.error) return finish(new Error(`${value.error.code}: ${value.error.message}`))
        finish(undefined, value)
      }
      const timeout = setTimeout(() => finish(new Error('DOC_MATH_TIMEOUT: 数学排版已超时。')), options.deadline === undefined ? 30_000 : Math.max(1, options.deadline - performance.now()))
      this.active = { worker, cancel }; options.signal?.addEventListener('abort', cancel, { once: true })
      worker.addEventListener('message', receive); worker.addEventListener('error', failure); worker.addEventListener('messageerror', failure)
      if (options.signal?.aborted) { cancel(); return }
      try { worker.postMessage(request) } catch (error) { finish(error instanceof Error ? error : new Error(String(error))) }
    })
  }
  clear(): void {
    this.active?.cancel()
    this.worker?.terminate()
    this.worker = undefined
    this.pending.clear()
    this.cache.clear()
    this.activeKeys.clear()
    this.residentBytes = 0
  }
  dispose(): void { this.disposed = true; this.clear() }
}
