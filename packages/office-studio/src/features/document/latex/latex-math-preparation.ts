import { cachedDocumentMath, DOCUMENT_MATH_CACHE_BYTES, retainDocumentMath } from './latex-mathjax'
import { LatexFormulaError } from './latex-parser'
import type { DocumentMathRequestItem, DocumentMathWorkerReply, DocumentMathWorkerRequest } from './latex-math-protocol'
import type { DocumentMathVector } from './latex-mathjax-types'

export interface DocumentMathPreparationOptions {
  documentId: string; modelRevision: number; signal?: AbortSignal; isCurrent?(): boolean; deadline?: number
  onMathMetrics?(metrics: DocumentMathWorkerReply['metrics']): void
}
/** TeX compilation is synchronous inside one reusable, owned Worker. Cancel
 * terminates it, since postMessage cannot interrupt the TeX execution stack. */
export class DocumentMathPreparation {
  private readonly pending = new Map<string, DocumentMathRequestItem>()
  private readonly errors = new Map<string, { message: string; offset: number }>()
  private active?: { worker: Worker; cancel(): void }
  private worker?: Worker
  private request = 0
  private disposed = false
  private activeBytes = 0
  private readonly activeKeys = new Set<string>()
  begin(): void { this.pending.clear(); this.activeKeys.clear(); this.activeBytes = 0 }
  resolve(source: string, display: boolean): DocumentMathVector | undefined {
    if (this.disposed) throw new Error('DOC_MATH_DISPOSED: 数学排版宿主已释放。')
    const key = `${display ? 1 : 0}\0${source}`, error = this.errors.get(key)
    if (error) throw new LatexFormulaError(error.message, error.offset)
    const value = cachedDocumentMath(source, display)
    if (value && !this.activeKeys.has(key)) {
      this.activeKeys.add(key); this.activeBytes += value.byteLength + key.length * 2
      if (this.activeBytes > DOCUMENT_MATH_CACHE_BYTES) throw new Error('DOC_MATH_MEMORY_LIMIT: 当前文档公式超过布局缓存预算。')
    }
    if (!value) this.pending.set(key, { key, source, display })
    return value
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
    for (let start = 0; start < items.length;) {
      this.current(options)
      let end = start, bytes = 0
      while (end < items.length && end - start < 16 && (end === start || bytes + items[end]!.source.length * 2 <= 131_072)) bytes += items[end++]!.source.length * 2
      const batch = items.slice(start, end), response = await this.submit(batch, options)
      this.current(options)
      const matched = new Set<string>()
      if (!Array.isArray(response.results) || response.results.length !== batch.length) throw new Error('DOC_MATH_PROTOCOL: 数学结果数量不匹配。')
      for (const result of response.results) {
        const item = batch.find(item => item.key === result.key)
        if (!item || matched.has(item.key) || result.source !== item.source || result.display !== item.display || (!!result.error === !!result.vector)) throw new Error('DOC_MATH_PROTOCOL: 数学结果身份不匹配。')
        matched.add(item.key)
        if (result.error) {
          if (typeof result.error.message !== 'string' || !Number.isSafeInteger(result.error.offset) || result.error.offset < 0 || result.error.offset > result.source.length) throw new Error('DOC_MATH_PROTOCOL: 数学错误位置无效。')
          this.errors.set(item.key, result.error)
        } else {
          retainDocumentMath(item.source, item.display, result.vector!)
          this.activeBytes += result.vector!.byteLength + item.key.length * 2
          if (this.activeBytes > DOCUMENT_MATH_CACHE_BYTES) throw new Error('DOC_MATH_MEMORY_LIMIT: 当前文档公式超过布局缓存预算。')
        }
      }
      while (this.errors.size > 512) this.errors.delete(this.errors.keys().next().value!)
      options.onMathMetrics?.(response.metrics)
      start = end
      await new Promise<void>(resolve => setTimeout(resolve, 0)); this.current(options)
    }
  }
  private submit(items: DocumentMathRequestItem[], options: DocumentMathPreparationOptions): Promise<DocumentMathWorkerReply> {
    this.active?.cancel()
    if (!this.worker) this.worker = new Worker(new URL('./latex-math.worker.ts', import.meta.url), { type: 'module', name: 'office-document-math' })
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
  clear(): void { this.active?.cancel(); this.worker?.terminate(); this.worker = undefined; this.pending.clear(); this.errors.clear(); this.activeKeys.clear(); this.activeBytes = 0 }
  dispose(): void { this.disposed = true; this.clear() }
}
