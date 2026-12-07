/// <reference lib="webworker" />
import { layoutDocumentCooperatively } from './document-layout'
import { LatexFormulaError } from '../latex/latex-parser'
import type { LayoutMeasurer } from './document-layout-types'
import { captureDocumentGraph } from './document-pagination-graph'
import { DOCUMENT_PAGINATION_PROTOCOL, DOCUMENT_PAGINATION_MAX_INPUTS, DocumentPaginationError,
  assertDocumentPaginationAnswer, assertDocumentPaginationRequest,
  type DocumentPaginationRequest, type DocumentPaginationResponse, type DocumentPaginationInput,
  type DocumentPaginationAnswer, type DocumentPaginationInputSpec, type DocumentPaginationMetrics, type DocumentPaginationGraphMetrics } from './document-pagination-protocol'

/** Production and protocol tests use the same owner and complete engine. */
export function createDocumentPaginationWorker(sendResponse: (response: DocumentPaginationResponse, buffers: ArrayBuffer[]) => void,
  close: () => void = () => {}): { handle(data: unknown): void; dispose(): void } {
const scope = { postMessage: sendResponse, close }
const emptyMetrics = (): DocumentPaginationGraphMetrics => ({ estimatedBytes: 0, controlBytes: 0, bufferBytes: 0, bufferCopies: 0 })
let owner: Extract<DocumentPaginationRequest, { type: 'begin' }> | undefined
let epoch = 0, active = false, cacheBytes = 0, batch = 0
let disposed = false, lastRequestId = 0
let started = 0, totalPasses = 0, totalRequests = 0, peakBytes = 0
let totalMeasurements = emptyMetrics()
const cache = new Map<string, DocumentPaginationAnswer>()
let waiting: { context: DocumentPaginationRequest; batch: number; resolve(value: Extract<DocumentPaginationRequest, { type: 'answers' }>): void; reject(error: unknown): void } | undefined
const envelope = (context: DocumentPaginationRequest) => ({ protocol: DOCUMENT_PAGINATION_PROTOCOL, ownerId: context.ownerId, documentId: context.documentId, modelRevision: context.modelRevision, requestId: context.requestId })
const send = (response: DocumentPaginationResponse, buffers: ArrayBuffer[] = []) => scope.postMessage(response, buffers)
function current(context: DocumentPaginationRequest): void {
  if (disposed || !owner || owner.ownerId !== context.ownerId || owner.documentId !== context.documentId || owner.modelRevision !== context.modelRevision)
    throw new DocumentPaginationError('DOC_PAGINATION_STALE', '文档分页所有者已释放或替换。')
}
function dispose(): void {
  if (disposed) return
  disposed = true; owner = undefined; cache.clear(); cacheBytes = 0
  const pending = waiting; waiting = undefined
  pending?.reject(new DocumentPaginationError('DOC_TEXT_CANCELLED', '文档分页所有者已释放。'))
  scope.close()
}
async function run(context: Extract<DocumentPaginationRequest, { type: 'run' }>): Promise<void> {
  current(context)
  if (active || context.epoch <= epoch || context.requestId <= lastRequestId) throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '分页任务发生重入或轮次失效。')
  active = true; epoch = context.epoch; lastRequestId = context.requestId
  // Reclaim a conservative minimum for optional pending preparations.
  for (const [key, entry] of cache) if (entry.value === null && !entry.error) { cache.delete(key); cacheBytes = Math.max(0, cacheBytes - key.length * 2 - 24) }
  const metrics: DocumentPaginationMetrics = { engine: 'shared-typescript-pagination', passes: totalPasses, elapsedMs: 0, measurementRequests: totalRequests,
    input: owner!.input, measurements: totalMeasurements, output: emptyMetrics(), estimatedPeakBytes: peakBytes }
  const maximum = owner!.maximumBytes
  let externalPending = false
  try {
    for (let pass = 0; pass < 256; pass++) {
      current(context); metrics.passes = ++totalPasses
      const missing = new Map<string, DocumentPaginationInput>()
      let discoveryBytes = 0
      const request = (input: DocumentPaginationInputSpec, fallback: unknown): unknown => {
        const key = JSON.stringify(input), existing = cache.get(key)
        if (existing) {
          // Reconstruct the typed error inside this realm so the shared text
          // layout produces its ordinary error glyph without aborting pagination.
          if (existing.error) throw new LatexFormulaError(existing.error.message, existing.error.offset)
          return existing.value === null ? undefined : existing.value
        }
        if (!missing.has(key)) {
          const bytes = key.length * 4 + 128
          if (owner!.input.estimatedBytes + cacheBytes + bytes * 2 > maximum)
            throw new DocumentPaginationError('DOC_PAGINATION_MEMORY_LIMIT', '单次文档度量输入超过预算。')
          missing.set(key, { ...input, key } as DocumentPaginationInput); discoveryBytes += bytes
        }
        if (missing.size >= DOCUMENT_PAGINATION_MAX_INPUTS || discoveryBytes * 2 >= maximum - owner!.input.estimatedBytes - cacheBytes) throw needInputs
        return fallback
      }
      const needInputs = new DocumentPaginationError('DOC_PAGINATION_INPUTS', '分页等待真实度量。')
      // Discovery geometry stays private. A finite text estimate lets a whole
      // batch be discovered; final publication requires every real measurement.
      const measurer: LayoutMeasurer = { measure: (text, font, direction) => request({ kind: 'measure', text, font, ...(direction ? { direction } : {}) },
        text.length * Math.max(1, Number(/([\d.]+)px/u.exec(font)?.[1]) || 16) * 0.6) as number }
      const capabilities = owner!.capabilities
      if (capabilities.includes('font')) measurer.font = font => request({ kind: 'font', font }, font) as string
      if (capabilities.includes('bidi')) measurer.bidi = (text, direction) => request({ kind: 'bidi', text, ...(direction ? { direction } : {}) }, undefined) as ReturnType<NonNullable<LayoutMeasurer['bidi']>>
      if (capabilities.includes('shape')) measurer.shape = (text, font, direction, shaping) => request({ kind: 'shape', text, font, direction, ...(shaping ? { context: shaping } : {}) }, undefined) as ReturnType<NonNullable<LayoutMeasurer['shape']>>
      if (capabilities.includes('math')) measurer.math = (source, display) => request({ kind: 'math', source, display }, undefined) as ReturnType<NonNullable<LayoutMeasurer['math']>>
      if (capabilities.includes('nativeShape')) measurer.nativeShape = (text, font, direction) => request({ kind: 'nativeShape', text, font, direction },
        { text, direction, width: 0, clusters: [], byteLength: 0 }) as ReturnType<NonNullable<LayoutMeasurer['nativeShape']>>
      let candidate
      try { candidate = await layoutDocumentCooperatively(owner!.model, measurer, {
        checkCurrent: () => current(context), onProgress: progress => send({ ...envelope(context), type: 'progress', progress }), sliceBudgetMs: 8,
      }) } catch (error) { if (error !== needInputs) throw error }
      current(context)
      if (!missing.size) {
        if (!candidate) throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '分页没有产生完整结果。')
        if (externalPending) { send({ ...envelope(context), type: 'provisional' }); return }
        const captured = await captureDocumentGraph(candidate, { maximumBytes: Math.floor((maximum - owner!.input.estimatedBytes - cacheBytes) / 2), checkCurrent: () => current(context) })
        metrics.output = captured.metrics; metrics.elapsedMs = performance.now() - started
        peakBytes = Math.max(peakBytes, owner!.input.estimatedBytes + cacheBytes + captured.metrics.estimatedBytes * 2)
        metrics.estimatedPeakBytes = peakBytes
        send({ ...envelope(context), type: 'result', layout: captured.value, metrics }, captured.buffers); return
      }
      const inputs = [...missing.values()], currentBatch = ++batch
      const response = await new Promise<Extract<DocumentPaginationRequest, { type: 'answers' }>>((resolve, reject) => {
        waiting = { context, batch: currentBatch, resolve, reject }; send({ ...envelope(context), type: 'inputs', epoch, batch: currentBatch, inputs })
      })
      current(context)
      if (response.answers.length !== inputs.length) throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '分页度量批次不完整。')
      if (owner!.input.estimatedBytes + cacheBytes + response.metrics.estimatedBytes > maximum) throw new DocumentPaginationError('DOC_PAGINATION_MEMORY_LIMIT', '文档分页度量缓存超过预算。')
      for (let index = 0; index < inputs.length; index++) { assertDocumentPaginationAnswer(inputs[index]!, response.answers[index]!); cache.set(inputs[index]!.key, response.answers[index]!) }
      cacheBytes += response.metrics.estimatedBytes
      externalPending ||= response.externalPending
      for (const key of ['estimatedBytes', 'controlBytes', 'bufferBytes', 'bufferCopies'] as const) metrics.measurements[key] += response.metrics[key]
      metrics.measurementRequests = totalRequests += inputs.length
      peakBytes = Math.max(peakBytes, owner!.input.estimatedBytes + cacheBytes)
      metrics.estimatedPeakBytes = peakBytes
    }
    throw new DocumentPaginationError('DOC_PAGINATION_UNSTABLE', '真实度量与完整分页未在预算内收敛。')
  } finally { active = false; waiting = undefined }
}
function handle(data: unknown): void {
  if (disposed) return
  let context: DocumentPaginationRequest = { protocol: DOCUMENT_PAGINATION_PROTOCOL, ownerId: 'invalid', documentId: 'invalid', modelRevision: 0, requestId: 0, type: 'dispose' }
  const fail = (error: unknown) => {
    if (disposed) return
    send({ ...envelope(context), type: 'error', code: error instanceof DocumentPaginationError ? error.code : 'DOC_PAGINATION_FAILED', message: error instanceof Error ? error.message : String(error) })
    dispose()
  }
  try {
    assertDocumentPaginationRequest(data); context = data
    if (context.type === 'begin') {
      if (owner) throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '分页所有者已初始化。')
      owner = context; started = performance.now(); totalPasses = 0; totalRequests = 0; totalMeasurements = emptyMetrics(); peakBytes = context.input.estimatedBytes * 2; lastRequestId = context.requestId
      send({ ...envelope(context), type: 'ready' })
    } else if (context.type === 'dispose') { current(context); dispose() }
    else if (context.type === 'run') { void run(context).catch(fail) }
    else if (context.type === 'answers') {
      current(context)
      if (!waiting || waiting.context.requestId !== context.requestId || waiting.batch !== context.batch || context.epoch !== epoch)
        throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '分页度量结果已过期。')
      const resolve = waiting.resolve; waiting = undefined; resolve(context)
    } else throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', '分页操作无效。')
  } catch (error) { fail(error) }
}
return { handle, dispose }
}

if (typeof WorkerGlobalScope !== 'undefined' && self instanceof WorkerGlobalScope) {
  const scope = self as DedicatedWorkerGlobalScope
  const owner = createDocumentPaginationWorker((response, buffers) => scope.postMessage(response, buffers), () => scope.close())
  scope.onmessage = event => owner.handle(event.data)
}
