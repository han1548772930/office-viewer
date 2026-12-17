import { toRaw } from 'vue'
import { LatexFormulaError } from '../latex/latex-parser'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentLayout, LayoutMeasurer } from './document-layout-types'
import type { DocumentTextPreparationOptions } from './document-text-preparation'
import { captureDocumentGraph } from './document-pagination-graph'
import { DOCUMENT_PAGINATION_PROTOCOL, DOCUMENT_PAGINATION_MAX_BYTES, DocumentPaginationError,
  assertDocumentPaginationContext, assertDocumentPaginationInput, assertDocumentPaginationAnswer, assertDocumentPaginationMetrics,
  type DocumentPaginationRequest, type DocumentPaginationResponse, type DocumentPaginationInput,
  type DocumentPaginationAnswer, type DocumentPaginationMetrics } from './document-pagination-protocol'

interface Pending { context: DocumentPaginationRequest; resolve(value: DocumentPaginationResponse): void; reject(error: unknown): void; timer: ReturnType<typeof setTimeout> }
let nextOwner = 0

/** One owner retains the immutable author graph and measurements across all
 * provisional text-preparation passes. Termination implements cancellation
 * even when a layout step or structured clone cannot handle a posted message. */
export class DocumentPaginationClient {
  private readonly worker: Worker
  private readonly ownerId = `document-pagination-${++nextOwner}`
  private requestId = 0
  private epoch = 0
  private disposed = false
  private pending?: Pending
  private workerFailure?: DocumentPaginationError
  private measurer?: LayoutMeasurer
  private externalPending?: () => boolean
  private answering?: { pending: Pending; batch: number }
  private lastBatch = 0
  private readonly deadline: number
  private readonly maximumBytes: number
  private readonly options: DocumentTextPreparationOptions
  constructor(options: DocumentTextPreparationOptions, createWorker: () => Worker = () =>
    new Worker(new URL('./document-pagination.worker.ts', import.meta.url), { type: 'module' })) {
    this.options = options
    this.deadline = options.deadline ?? performance.now() + 120_000
    this.maximumBytes = options.maximumPaginationBytes ?? DOCUMENT_PAGINATION_MAX_BYTES
    if (!Number.isFinite(this.deadline) || !Number.isSafeInteger(this.maximumBytes) || this.maximumBytes <= 0 || this.maximumBytes > DOCUMENT_PAGINATION_MAX_BYTES)
      throw new DocumentPaginationError('DOC_PAGINATION_MEMORY_LIMIT', '文档分页超时或内存预算无效。')
    try { this.worker = createWorker() }
    catch (error) {
      throw new DocumentPaginationError('DOC_PAGINATION_WORKER_FAILED', error instanceof Error ? error.message : '文档分页 Worker 无法启动。')
    }
    this.worker.addEventListener('message', this.onMessage)
    this.worker.addEventListener('error', this.onError)
    this.worker.addEventListener('messageerror', this.onMessageError)
    options.signal?.addEventListener('abort', this.onAbort, { once: true })
  }
  private readonly onAbort = () => this.fail(new DocumentPaginationError('DOC_TEXT_CANCELLED', '文档分页已取消。'))
  // A worker can fail while begin() is still capturing the document graph.
  // Preserve that failure even before there is a request waiting for a reply.
  private reportWorkerFailure(error: DocumentPaginationError): void {
    if (this.disposed) return
    this.workerFailure = error
    this.fail(error)
  }
  private readonly onError = (event: ErrorEvent) => this.reportWorkerFailure(new DocumentPaginationError('DOC_PAGINATION_WORKER_FAILED', event.message || '文档分页 Worker 异常。'))
  private readonly onMessageError = () => this.reportWorkerFailure(new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '文档分页结果无法反序列化。'))
  private checkCurrent = (): void => {
    if (this.workerFailure) throw this.workerFailure
    if (this.disposed || this.options.signal?.aborted) throw new DocumentPaginationError('DOC_TEXT_CANCELLED', '文档分页已释放或取消。')
    if (this.options.isCurrent?.() === false) throw new DocumentPaginationError('DOC_TEXT_STALE', '文档或字体已改变，旧分页结果已失效。')
    if (performance.now() >= this.deadline) throw new DocumentPaginationError('DOC_TEXT_TIMEOUT', '文档分页超时。')
  }
  private fail(error: unknown): void { const pending = this.pending; this.pending = undefined; if (pending) { clearTimeout(pending.timer); pending.reject(error) } this.dispose() }
  private readonly onMessage = (event: MessageEvent<DocumentPaginationResponse>): void => {
    const response = event.data, pending = this.pending
    if (this.disposed || !pending) return
    try {
      this.checkCurrent()
      assertDocumentPaginationContext(response)
      if (response.ownerId !== this.ownerId
        || response.documentId !== this.options.documentId || response.modelRevision !== this.options.modelRevision)
        throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '文档分页返回了不匹配的上下文。')
      if (response.requestId < pending.context.requestId) return
      if (response.requestId !== pending.context.requestId) throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '文档分页请求序号不匹配。')
      if (response.type === 'progress') {
        if (pending.context.type !== 'run' || !response.progress || !Number.isSafeInteger(response.progress.completed)
          || !Number.isSafeInteger(response.progress.total) || response.progress.completed < 0 || response.progress.total < response.progress.completed)
          throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '文档分页进度无效。')
        this.options.onProgress?.({ ...response.progress, phase: response.progress.phase ?? 'pagination' }); return
      }
      if (response.type === 'inputs') {
        if (this.answering || response.batch <= this.lastBatch) throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '文档度量批次重复或重入。')
        const answering = { pending, batch: response.batch }; this.answering = answering; this.lastBatch = response.batch
        void this.answer(response, pending).catch(error => this.fail(error)).finally(() => { if (this.answering === answering) this.answering = undefined }); return
      }
      if (response.type === 'error') throw new DocumentPaginationError(response.code, response.message)
      if (pending.context.type === 'begin' && response.type !== 'ready' || pending.context.type === 'run' && response.type !== 'result' && response.type !== 'provisional')
        throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '分页返回阶段不匹配。')
      if (this.answering) throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '文档分页在度量批次完成前发布了结果。')
      this.pending = undefined; clearTimeout(pending.timer); pending.resolve(response)
    } catch (error) { this.fail(error) }
  }
  private resolve(input: DocumentPaginationInput): DocumentPaginationAnswer {
    const measurer = this.measurer
    if (!measurer) throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '分页缺少当前度量所有者。')
    let value: DocumentPaginationAnswer['value'] | undefined
    switch (input.kind) {
      case 'measure': value = measurer.measure(input.text, input.font, input.direction); break
      case 'font': value = measurer.font?.(input.font) ?? input.font; break
      case 'bidi': value = measurer.bidi?.(input.text, input.direction); break
      case 'shape': value = measurer.shape?.(input.text, input.font, input.direction, input.context); break
      case 'nativeShape': value = measurer.nativeShape?.(input.text, input.font, input.direction); break
      case 'math':
        try { value = measurer.math?.(input.source, input.display) }
        catch (error) {
          if (!(error instanceof LatexFormulaError)) throw error
          const answer: DocumentPaginationAnswer = { key: input.key, value: null, error: { message: error.message, offset: error.offset } }
          assertDocumentPaginationAnswer(input, answer)
          return answer
        }
        break
      default: throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '文档度量请求种类无效。')
    }
    const answer = { key: input.key, value: value ?? null }
    assertDocumentPaginationAnswer(input, answer)
    return answer
  }
  private async answer(response: Extract<DocumentPaginationResponse, { type: 'inputs' }>, pending: Pending): Promise<void> {
    if (pending.context.type !== 'run' || response.epoch !== this.epoch || !Number.isSafeInteger(response.batch) || response.batch <= 0
      || !Array.isArray(response.inputs) || !response.inputs.length || response.inputs.length > 4096)
      throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '文档度量请求批次无效。')
    const answers: DocumentPaginationAnswer[] = []
    const keys = new Set<string>()
    let limit = performance.now() + 8
    for (const input of response.inputs) {
      this.checkCurrent(); assertDocumentPaginationInput(input)
      if (keys.has(input.key)) throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '文档度量输入身份重复。')
      keys.add(input.key); answers.push(this.resolve(input))
      if (performance.now() >= limit) { await new Promise<void>(resolve => setTimeout(resolve, 0)); this.checkCurrent(); limit = performance.now() + 8 }
    }
    const capture = await captureDocumentGraph(answers, { maximumBytes: Math.floor(this.maximumBytes / 2), checkCurrent: this.checkCurrent })
    this.checkCurrent()
    if (this.pending !== pending) throw new DocumentPaginationError('DOC_TEXT_STALE', '文档分页度量所有者已替换。')
    this.answering = undefined
    this.worker.postMessage({ ...pending.context, type: 'answers', epoch: response.epoch, batch: response.batch,
      answers: capture.value, externalPending: this.externalPending?.() ?? false, metrics: capture.metrics } satisfies DocumentPaginationRequest, capture.buffers)
  }
  private request(context: DocumentPaginationRequest, buffers: ArrayBuffer[] = []): Promise<DocumentPaginationResponse> {
    this.checkCurrent()
    if (this.pending) throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '同一分页所有者不能重入。')
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => this.fail(new DocumentPaginationError('DOC_TEXT_TIMEOUT', '文档分页超时。')), Math.max(1, this.deadline - performance.now()))
      this.pending = { context, resolve, reject, timer }
      try { this.worker.postMessage(context, buffers) } catch (error) { this.fail(error) }
    })
  }
  private context() { return { protocol: DOCUMENT_PAGINATION_PROTOCOL, ownerId: this.ownerId, documentId: this.options.documentId,
    modelRevision: this.options.modelRevision, requestId: ++this.requestId } }
  async begin(model: DocumentModel, measurer: LayoutMeasurer): Promise<void> {
    try {
      this.checkCurrent()
      // A standalone editor may have no persisted ID. Its worker snapshot uses
      // the current compute identity while the author graph stays unchanged.
      const snapshot = model.id === undefined ? { ...model, id: this.options.documentId } : model
      const captured = await captureDocumentGraph(snapshot, { maximumBytes: Math.floor(this.maximumBytes / 2), checkCurrent: this.checkCurrent, unwrap: toRaw })
      const capabilities: DocumentPaginationInput['kind'][] = ['measure']
      for (const kind of ['font', 'bidi', 'shape', 'nativeShape', 'math'] as const) if (measurer[kind]) capabilities.push(kind)
      await this.request({ ...this.context(), type: 'begin', model: captured.value, maximumBytes: this.maximumBytes, capabilities, input: captured.metrics }, captured.buffers)
    } catch (error) { this.fail(error); throw error }
  }
  async layout(measurer: LayoutMeasurer, externalPending: () => boolean): Promise<{ layout?: DocumentLayout; metrics?: DocumentPaginationMetrics }> {
    this.measurer = measurer; this.externalPending = externalPending
    try {
      const response = await this.request({ ...this.context(), type: 'run', epoch: ++this.epoch })
      this.checkCurrent()
      if (response.type === 'provisional') return {}
      if (response.type !== 'result' || !response.layout || !Array.isArray(response.layout.pages) || !Array.isArray(response.layout.lines))
        throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '分页没有返回完整布局图。')
      assertDocumentPaginationMetrics(response.metrics, this.maximumBytes)
      this.options.onPaginationMetrics?.(response.metrics)
      this.checkCurrent()
      return { layout: response.layout, metrics: response.metrics }
    } catch (error) { this.fail(error); throw error }
    finally { this.measurer = undefined; this.externalPending = undefined }
  }
  dispose(): void {
    if (this.disposed) return
    this.disposed = true
    this.answering = undefined
    const pending = this.pending; this.pending = undefined
    if (pending) { clearTimeout(pending.timer); pending.reject(new DocumentPaginationError('DOC_TEXT_CANCELLED', '文档分页已释放。')) }
    this.options.signal?.removeEventListener('abort', this.onAbort)
    this.worker.removeEventListener('message', this.onMessage); this.worker.removeEventListener('error', this.onError); this.worker.removeEventListener('messageerror', this.onMessageError)
    this.worker.terminate()
  }
}
