import { OfficeComputeClient, type ComputeClientOptions } from '../../../compute/client'
import { COMPUTE_LIMITS, type ComputeResult } from '../../../compute/protocol'
import { DOCUMENT_BIDI_UNICODE_VERSION } from '../../../compute/document-bidi-protocol'
import { DOCUMENT_SHAPING_NO_PATH, documentShapingSegmentStride, type DocumentShapingOutput, type DocumentShapingParams, type DocumentShapingTask } from '../../../compute/document-shaping-protocol'
import { estimateDocumentShapingMemory } from '../../../compute/document-text-tasks'
import type { DocumentBidiParagraph, DocumentTextDirection } from './document-bidi-line'
import type { LayoutMeasurer } from './document-layout-types'
import type { DocumentModel } from '../../../domain/model'
import { layoutDocumentCooperatively, type DocumentLayoutScheduling } from './document-layout'
import type { DocumentLayout, DocumentPaginationProgress } from './document-layout-types'
import { documentShapedText, documentShapingOutlines, type DocumentShapedText, type DocumentShapingContext } from './document-shaped-text'
import type { DocumentLoadedFont, DocumentLoadedFontSet } from '../fonts/document-font-registry'
import { DocumentMathPreparation } from '../latex/latex-math-preparation'
import { DocumentPaginationClient } from './document-pagination-client'
import type { DocumentPaginationMetrics } from './document-pagination-protocol'

export interface DocumentPreparationProgress {
  phase: 'fonts' | 'math' | 'bidi' | 'shaping' | 'pagination' | NonNullable<DocumentPaginationProgress['phase']>
  completed: number
  total: number
}

export interface DocumentTextWorkerFactories {
  computeClientFactory?: (options?: ComputeClientOptions) => OfficeComputeClient
  mathWorkerFactory?: () => Worker
  paginationWorkerFactory?: () => Worker
}
export interface DocumentTextPreparationOptions extends DocumentTextWorkerFactories {
  documentId: string
  modelRevision: number
  signal?: AbortSignal
  isCurrent?(): boolean
  deadline?: number
  maximumPaginationBytes?: number
  onMetrics?(result: DocumentTextPreparationResult): void
  onPaginationMetrics?(result: DocumentPaginationMetrics): void
  onProgress?(progress?: DocumentPreparationProgress): void
  fonts?: DocumentLoadedFontSet
}
/** Host packing/cache materialization only. Worker transport and JS/Rust
 * boundary copies remain exclusively in ComputeResult.metrics. */
export interface DocumentTextPreparationCopyMetrics {
  inputCopies: number
  inputBytes: number
  outputCopies: number
  outputBytes: number
}
export interface DocumentTextPreparationResult extends ComputeResult {
  preparation: DocumentTextPreparationCopyMetrics
}
export class DocumentTextPreparationError extends Error {
  readonly code: string;
  constructor(code: string, message: string) { super(message);
    this.code = code;
     this.name = 'DocumentTextPreparationError' }
}
interface BidiRequest { key: string; text: string; direction: DocumentTextDirection }
interface ShapingRequest { key: string; text: string; font: string; direction: 'ltr' | 'rtl'; context: DocumentShapingContext; loaded: DocumentLoadedFont }
interface ShapingBatch { requests: ShapingRequest[]; params: DocumentShapingParams }
interface ShapingOutlineOwner { bytes: number; references: number }
interface CachedShape { shape: DocumentShapedText | null; bytes: number; outlines?: ShapingOutlineOwner }
const directionCode = (value: DocumentTextDirection) => value === 'ltr' ? 1 : value === 'rtl' ? 2 : 0
const bidiKey = (text: string, direction: DocumentTextDirection) => `${direction}\0${text}`

function* documentShapingBatches(requests: Iterable<ShapingRequest>, budget: number): Generator<ShapingBatch> {
  const groups = new Map<DocumentLoadedFont, Map<number, ShapingRequest[]>>()
  for (const request of requests) {
    const fontSize = Number(/([\d.]+)px/u.exec(request.font)?.[1])
    const sizes = groups.get(request.loaded) ?? new Map<number, ShapingRequest[]>()
    const group = sizes.get(fontSize) ?? []
    group.push(request); sizes.set(fontSize, group); groups.set(request.loaded, sizes)
  }
  for (const [loaded, sizes] of groups) for (const [fontSizePx, group] of sizes) {
    const asset = loaded.asset
    for (let start = 0; start < group.length;) {
      const params: DocumentShapingParams = { textUnits: 0, segmentCount: 0, fontBytesLength: loaded.bytes.byteLength, faceIndex: 0, fontSizePx,
        ...(asset.language ? { language: asset.language } : {}), ...(asset.features ? { features: asset.features } : {}),
        ...(asset.variations ? { variations: asset.variations } : {}) }
      let end = start
      while (end < group.length && end - start < 32) {
        const request = group[end]!
        const units = params.textUnits + Number(end > start) + request.context.before.length + request.text.length + request.context.after.length
        const candidate = { ...params, textUnits: units, segmentCount: end - start + 1, isolatedContexts: end > start }
        if (end > start && units > 32_768) break
        if (estimateDocumentShapingMemory(candidate).estimatedPeakBytes > budget) {
          if (end === start) throw new DocumentTextPreparationError('DOC_TEXT_MEMORY_LIMIT', '单段字体塑形超过计算内存预算。')
          break
        }
        params.textUnits = units; params.segmentCount = candidate.segmentCount; end++
      }
      if (params.segmentCount > 1) params.isolatedContexts = true
      yield { requests: group.slice(start, end), params }
      start = end
    }
  }
}

function packDocumentShapingBatch(batch: ShapingBatch): { task: DocumentShapingTask; starts: number[] } {
  const { requests, params } = batch, stride = documentShapingSegmentStride(params)
  const text = new Uint16Array(params.textUnits), segments = new Uint32Array(requests.length * stride)
  const starts: number[] = []
  let offset = 0
  for (const [index, request] of requests.entries()) {
    // An unpaired surrogate at either independent edge must stay unpaired.
    if (index > 0) offset++
    const first = offset, start = first + request.context.before.length
    starts.push(start)
    for (const source of [request.context.before, request.text, request.context.after])
      for (let unit = 0; unit < source.length; unit++) text[offset++] = source.charCodeAt(unit)
    const row = index * stride
    segments[row] = start; segments[row + 1] = request.text.length; segments[row + 2] = request.direction === 'rtl' ? 1 : 0
    if (params.isolatedContexts) { segments[row + 3] = first; segments[row + 4] = offset }
  }
  // The FontFace registry keeps the original for future batches and renders.
  return { task: { kind: 'documentShaping', text, segments, fontBytes: requests[0]!.loaded.bytes.slice(), params }, starts }
}

function documentShapingCacheEntries(output: DocumentShapingOutput, batch: ShapingBatch, starts: readonly number[], base: LayoutMeasurer): CachedShape[] {
  const owner: ShapingOutlineOwner = { bytes: 0, references: 0 }
  let first = 0, outlines: ReturnType<typeof documentShapingOutlines> | undefined
  const legacyFallback = batch.requests.length === 1 && (output.missingGlyphs > 0 || output.missingOutlines > 0)
  return batch.requests.map((request, segment) => {
    let last = first, unsupported = legacyFallback
    while (!legacyFallback && last < output.glyphCount && output.glyphs[last * 5 + 3] === segment) {
      unsupported ||= output.glyphs[last * 5] === 0 || output.glyphs[last * 5 + 4] === DOCUMENT_SHAPING_NO_PATH
      last++
    }
    let shape: DocumentShapedText | null = null
    let referencesOutlines = false
    if (!unsupported) {
      outlines ??= documentShapingOutlines(output)
      shape = documentShapedText(output, request.text, starts[segment]!, request.font, request.direction, base, outlines, first, last)
      referencesOutlines = shape.clusters.some(cluster => cluster.paths.length > 0)
    }
    first = last
    if (referencesOutlines) {
      owner.bytes = output.pathCommands.byteLength + output.pathCoordinates.byteLength + output.pathCount * 64
      owner.references++
    }
    return { shape, bytes: (shape?.byteLength ?? 16) + request.key.length * 2, ...(referencesOutlines ? { outlines: owner } : {}) }
  })
}

/** Owns bounded reusable results, not a second paragraph engine. Provisional
 * layouts only discover missing inputs and are discarded before publication. */
export class DocumentTextPreparation {
  private readonly client: OfficeComputeClient
  private readonly ownsClient: boolean
  private readonly bidi = new Map<string, DocumentBidiParagraph>()
  private readonly pending = new Map<string, BidiRequest>()
  private readonly activeKeys = new Set<string>()
  private readonly shapes = new Map<string, CachedShape>()
  private readonly pendingShapes = new Map<string, ShapingRequest>()
  private readonly activeShapeKeys = new Set<string>()
  private readonly math: DocumentMathPreparation
  private fonts?: DocumentLoadedFontSet
  private residentBytes = 0
  private generation = 0
  private disposed = false
  private pagination?: DocumentPaginationClient
  private readonly maximumCacheBytes: number;
  private readonly workers: DocumentTextWorkerFactories
  constructor(client?: OfficeComputeClient, maximumCacheBytes = 64 * 1024 * 1024, workers: DocumentTextWorkerFactories = {}) {
    this.workers = workers

    if (!Number.isSafeInteger(maximumCacheBytes) || maximumCacheBytes <= 0) throw new RangeError('文档文本缓存预算必须是正整数。')
    this.maximumCacheBytes = maximumCacheBytes;
    this.math = new DocumentMathPreparation(undefined, workers.mathWorkerFactory)

    this.client = client ?? workers.computeClientFactory?.() ?? new OfficeComputeClient()
    this.ownsClient = !client
  }
  measurer(base: LayoutMeasurer): LayoutMeasurer {
    return { ...base, font: font => this.fonts?.resolveFont(font) ?? base.font?.(font) ?? font,
      measure: (text, font, direction) => base.measure(text, this.fonts?.resolveFont(font) ?? font, direction),
      bidi: (text, direction = 'auto') => this.paragraph(text, direction), math: (source, display) => this.math.resolve(source, display),
      shape: (text, font, direction, context = { before: '', after: '' }) => this.shape(text, font, direction, context) }
  }
  private shape(text: string, font: string, direction: 'ltr' | 'rtl', context: DocumentShapingContext): DocumentShapedText | undefined {
    if (this.disposed) throw new DocumentTextPreparationError('DOC_TEXT_DISPOSED', '文档文本准备已释放。')
    const loaded = this.fonts?.find(font)
    if (!loaded || !text.length) return undefined
    const asset = loaded.asset, key = `${asset.id}\0${asset.sha256}\0${JSON.stringify([asset.features, asset.variations, asset.language])}\0${font}\0${direction}\0${context.before}\0${text}\0${context.after}`
    this.activeShapeKeys.add(key)
    const cached = this.shapes.get(key)
    if (cached) return cached.shape ?? undefined
    this.pendingShapes.set(key, { key, text, font, direction, context, loaded })
    return undefined
  }
  private paragraph(text: string, direction: DocumentTextDirection): DocumentBidiParagraph | undefined {
    if (this.disposed) throw new DocumentTextPreparationError('DOC_TEXT_DISPOSED', '文档文本准备已释放。')
    const key = bidiKey(text, direction), ready = this.bidi.get(key)
    this.activeKeys.add(key)
    if (ready) return ready
    if (!text.length) return { text, levels: new Uint8Array(), baseLevels: new Uint8Array(), paragraphLevel: direction === 'rtl' ? 1 : 0 }
    if (!this.pending.has(key)) this.pending.set(key, { key, text, direction })
    return undefined
  }
  private assertCurrent(options: DocumentTextPreparationOptions): void {
    if (this.disposed || options.signal?.aborted) throw new DocumentTextPreparationError('DOC_TEXT_CANCELLED', '文档文本准备已取消。')
    if (options.isCurrent?.() === false) throw new DocumentTextPreparationError('DOC_TEXT_STALE', '文档或输入会话已改变，旧排版结果已失效。')
    if (options.deadline !== undefined && performance.now() >= options.deadline) throw new DocumentTextPreparationError('DOC_TEXT_TIMEOUT', '文档文本准备超时。')
  }
  private reserve(bytes: number): void {
    for (const [key, cached] of this.bidi) {
      if (this.residentBytes + bytes <= this.maximumCacheBytes) break
      if (this.activeKeys.has(key)) continue
      this.bidi.delete(key); this.residentBytes -= cached.text.length * 4 + key.length * 2 + 64
    }
    for (const [key, cached] of this.shapes) {
      if (this.residentBytes + bytes <= this.maximumCacheBytes) break
      if (this.activeShapeKeys.has(key)) continue
      this.shapes.delete(key); this.residentBytes -= cached.bytes
      if (cached.outlines && --cached.outlines.references === 0) this.residentBytes -= cached.outlines.bytes
    }
    if (this.residentBytes + bytes > this.maximumCacheBytes) throw new DocumentTextPreparationError('DOC_TEXT_MEMORY_LIMIT', '当前文档文本与字体塑形超过布局缓存预算。')
  }
  async layoutModel(model: DocumentModel, base: LayoutMeasurer, options: DocumentTextPreparationOptions): Promise<DocumentLayout> {
    this.assertCurrent(options)
    if (!this.workers.paginationWorkerFactory && typeof Worker === 'undefined') return this.layout((measurer, scheduling) => layoutDocumentCooperatively(model, measurer, scheduling), base, options)
    this.pagination?.dispose()
    const ownerCurrent = options.isCurrent
    const pagination: DocumentPaginationClient = new DocumentPaginationClient({ ...options, isCurrent: (): boolean => !this.disposed && this.pagination === pagination && ownerCurrent?.() !== false }, this.workers.paginationWorkerFactory)
    this.pagination = pagination
    try {
      await pagination.begin(model, this.measurer(base))
      const result = await this.layout(async measurer => (await pagination.layout(measurer,
        () => this.pending.size > 0 || this.pendingShapes.size > 0 || this.math.hasPending)).layout, base, options)
      if (!result) throw new DocumentTextPreparationError('DOC_PAGINATION_PROTOCOL', '文档分页只产生了临时结果。')
      return result
    } finally { pagination.dispose(); if (this.pagination === pagination) this.pagination = undefined }
  }
  async layout<T>(create: (measurer: LayoutMeasurer, scheduling: DocumentLayoutScheduling) => T | Promise<T>,
    base: LayoutMeasurer, options: DocumentTextPreparationOptions): Promise<T> {
    this.assertCurrent(options)
    const generation = ++this.generation, ownerCurrent = options.isCurrent
    options = { ...options, isCurrent: () => this.generation === generation && ownerCurrent?.() !== false }
    this.activeKeys.clear()
    this.activeShapeKeys.clear(); this.fonts = options.fonts
    this.math.begin()
    const measurer = this.measurer(base)
    const scheduling: DocumentLayoutScheduling = {
      checkCurrent: () => this.assertCurrent(options),
      onProgress: progress => options.onProgress?.({ ...progress, phase: progress.phase ?? 'pagination' }),
    }
    // Generated fields/notes can discover new display paragraphs after pagination.
    for (let pass = 0; pass < 32; pass++) {
      options.onProgress?.()
      this.pending.clear()
      this.pendingShapes.clear()
      this.math.nextPass()
      const created = create(measurer, scheduling)
      const candidate = created instanceof Promise ? await created : created
      this.assertCurrent(options)
      if (!this.pending.size && !this.pendingShapes.size && !this.math.hasPending) return candidate
      if (this.math.hasPending) {
        await this.math.prepare({ ...options, onProgress: (completed, total) => options.onProgress?.({ phase: 'math', completed, total }) })
        this.assertCurrent(options)
      }
      const requests = [...this.pending.values()]
      if (requests.length) options.onProgress?.({ phase: 'bidi', completed: 0, total: requests.length })
      for (let start = 0; start < requests.length;) {
        this.assertCurrent(options)
        let end = start, units = 0
        while (end < requests.length && end - start < 4096 && (units === 0 || units + requests[end]!.text.length <= 262_144)) units += requests[end++]!.text.length
        const batch = requests.slice(start, end)
        // Reject an oversized paragraph/batch before allocating a packed task
        // or waiting for WASM output that cannot fit the pinned layout cache.
        this.reserve(batch.reduce((bytes, request) => bytes + request.text.length * 4 + request.key.length * 2 + 64, 0))
        const text = new Uint16Array(units), paragraphs = new Uint32Array(batch.length * 2), directions = new Uint8Array(batch.length)
        const preparation: DocumentTextPreparationCopyMetrics = { inputCopies: 3,
          inputBytes: text.byteLength + paragraphs.byteLength + directions.byteLength, outputCopies: 0, outputBytes: 0 }
        let offset = 0
        for (const [index, request] of batch.entries()) {
          for (let unit = 0; unit < request.text.length; unit++) text[offset + unit] = request.text.charCodeAt(unit)
          paragraphs[index * 2] = offset; paragraphs[index * 2 + 1] = request.text.length
          directions[index] = directionCode(request.direction); offset += request.text.length
        }
        const result = await this.client.submit({ kind: 'documentBidi', text, paragraphs, directions,
          params: { unicodeVersion: DOCUMENT_BIDI_UNICODE_VERSION, textUnits: units, paragraphCount: batch.length } },
        { documentId: options.documentId, modelRevision: options.modelRevision, ownership: 'transfer', priority: 'interactive', signal: options.signal,
          timeoutMs: options.deadline === undefined ? 30_000 : Math.max(1, options.deadline - performance.now()) }).promise
        this.assertCurrent(options)
        if (result.documentId !== options.documentId || result.modelRevision !== options.modelRevision || result.output.kind !== 'documentBidi') throw new DocumentTextPreparationError('DOC_TEXT_PROTOCOL', '双向文本结果上下文不匹配。')
        offset = 0
        for (const [index, request] of batch.entries()) {
          const length = request.text.length
          const bytes = length * 4 + request.key.length * 2 + 64
          if (bytes > this.maximumCacheBytes) throw new DocumentTextPreparationError('DOC_TEXT_MEMORY_LIMIT', '单段双向文本超过布局缓存预算。')
          // Active inputs are pinned, so eviction cannot cycle this layout.
          this.reserve(bytes)
          const entry: DocumentBidiParagraph = { text: request.text, levels: result.output.levels.slice(offset, offset + length),
            baseLevels: result.output.baseLevels.slice(offset, offset + length), paragraphLevel: result.output.paragraphLevels[index]! }
          if (length) { preparation.outputCopies += 2; preparation.outputBytes += length * 2 }
          this.bidi.set(request.key, entry); this.residentBytes += bytes; offset += length
        }
        options.onMetrics?.({ ...result, preparation }); this.assertCurrent(options)
        start = end
        options.onProgress?.({ phase: 'bidi', completed: start, total: requests.length })
        await new Promise<void>(resolve => setTimeout(resolve, 0)); this.assertCurrent(options)
      }
      const totalShapes = this.pendingShapes.size
      let completedShapes = 0
      if (totalShapes) options.onProgress?.({ phase: 'shaping', completed: 0, total: totalShapes })
      for (const batch of documentShapingBatches(this.pendingShapes.values(), this.client.memoryBudgetBytes ?? COMPUTE_LIMITS.defaultMemoryBudget)) {
        this.assertCurrent(options)
        const { task, starts } = packDocumentShapingBatch(batch)
        const preparation: DocumentTextPreparationCopyMetrics = { inputCopies: 3,
          inputBytes: task.text.byteLength + task.segments.byteLength + task.fontBytes.byteLength, outputCopies: 0, outputBytes: 0 }
        const result = await this.client.submit(task,
        { documentId: options.documentId, modelRevision: options.modelRevision, ownership: 'transfer', priority: 'interactive', signal: options.signal,
          timeoutMs: options.deadline === undefined ? 30_000 : Math.max(1, options.deadline - performance.now()) }).promise
        this.assertCurrent(options)
        if (result.documentId !== options.documentId || result.modelRevision !== options.modelRevision || result.output.kind !== 'documentShaping') throw new DocumentTextPreparationError('DOC_TEXT_PROTOCOL', '字体塑形结果上下文不匹配。')
        // A missing glyph or outline falls back only for its own directional run.
        const entries = documentShapingCacheEntries(result.output, batch, starts, base)
        const bytes = entries.reduce((total, cached) => total + cached.bytes, entries.find(cached => cached.outlines)?.outlines?.bytes ?? 0)
        this.reserve(bytes)
        for (const [index, cached] of entries.entries()) this.shapes.set(batch.requests[index]!.key, cached)
        this.residentBytes += bytes
        options.onMetrics?.({ ...result, preparation }); this.assertCurrent(options)
        completedShapes += batch.requests.length
        options.onProgress?.({ phase: 'shaping', completed: completedShapes, total: totalShapes })
        await new Promise<void>(resolve => setTimeout(resolve, 0)); this.assertCurrent(options)
      }
    }
    throw new DocumentTextPreparationError('DOC_TEXT_LAYOUT_UNSTABLE', '动态字段与双向排版未在32轮内收敛。')
  }
  clear(): void { this.generation++; this.pagination?.dispose(); this.pagination = undefined; this.math.clear(); this.bidi.clear(); this.pending.clear(); this.activeKeys.clear(); this.shapes.clear(); this.pendingShapes.clear(); this.activeShapeKeys.clear(); this.fonts = undefined; this.residentBytes = 0 }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.clear(); this.math.dispose(); if (this.ownsClient) this.client.dispose() }
}

export async function prepareDocumentTextLayout(model: DocumentModel, base: LayoutMeasurer,
  options: DocumentTextPreparationOptions): Promise<DocumentLayout> {
  const preparation = new DocumentTextPreparation(undefined, undefined, options)
  try {
    return await preparation.layoutModel(model, base, options)
  }
  finally { preparation.dispose() }
}
