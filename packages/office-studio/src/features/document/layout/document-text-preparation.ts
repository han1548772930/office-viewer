import { OfficeComputeClient } from '../../../compute/client'
import type { ComputeResult } from '../../../compute/protocol'
import { DOCUMENT_BIDI_UNICODE_VERSION } from '../../../compute/document-bidi-protocol'
import type { DocumentBidiParagraph, DocumentTextDirection } from './document-bidi-line'
import type { LayoutMeasurer } from './document-layout-types'
import type { DocumentModel } from '../../../domain/model'
import { layoutDocumentCooperatively, type DocumentLayoutScheduling } from './document-layout'
import type { DocumentLayout, DocumentPaginationProgress } from './document-layout-types'
import { documentShapedText, type DocumentShapedText, type DocumentShapingContext } from './document-shaped-text'
import type { DocumentLoadedFont, DocumentLoadedFontSet } from '../fonts/document-font-registry'
import { DocumentMathPreparation } from '../latex/latex-math-preparation'
import { DocumentPaginationClient } from './document-pagination-client'
import type { DocumentPaginationMetrics } from './document-pagination-protocol'

export interface DocumentPreparationProgress {
  phase: 'fonts' | 'math' | 'bidi' | 'shaping' | 'pagination' | NonNullable<DocumentPaginationProgress['phase']>
  completed: number
  total: number
}

export interface DocumentTextPreparationOptions {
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
const directionCode = (value: DocumentTextDirection) => value === 'ltr' ? 1 : value === 'rtl' ? 2 : 0
const bidiKey = (text: string, direction: DocumentTextDirection) => `${direction}\0${text}`
const utf16 = (text: string) => { const data = new Uint16Array(text.length); for (let index = 0; index < text.length; index++) data[index] = text.charCodeAt(index); return data }

/** Owns bounded reusable results, not a second paragraph engine. Provisional
 * layouts only discover missing inputs and are discarded before publication. */
export class DocumentTextPreparation {
  private readonly client: OfficeComputeClient
  private readonly ownsClient: boolean
  private readonly bidi = new Map<string, DocumentBidiParagraph>()
  private readonly pending = new Map<string, BidiRequest>()
  private readonly activeKeys = new Set<string>()
  private readonly shapes = new Map<string, DocumentShapedText | null>()
  private readonly pendingShapes = new Map<string, ShapingRequest>()
  private readonly activeShapeKeys = new Set<string>()
  private readonly math = new DocumentMathPreparation()
  private fonts?: DocumentLoadedFontSet
  private residentBytes = 0
  private generation = 0
  private disposed = false
  private pagination?: DocumentPaginationClient
  private readonly maximumCacheBytes: number;
  constructor(client?: OfficeComputeClient, maximumCacheBytes = 64 * 1024 * 1024) {
    if (!Number.isSafeInteger(maximumCacheBytes) || maximumCacheBytes <= 0) throw new RangeError('文档文本缓存预算必须是正整数。')
    this.maximumCacheBytes = maximumCacheBytes;

    this.client = client ?? new OfficeComputeClient()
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
    if (this.shapes.has(key)) return this.shapes.get(key) ?? undefined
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
      this.shapes.delete(key); this.residentBytes -= (cached?.byteLength ?? 16) + key.length * 2
    }
    if (this.residentBytes + bytes > this.maximumCacheBytes) throw new DocumentTextPreparationError('DOC_TEXT_MEMORY_LIMIT', '当前文档文本与字体塑形超过布局缓存预算。')
  }
  async layoutModel(model: DocumentModel, base: LayoutMeasurer, options: DocumentTextPreparationOptions): Promise<DocumentLayout> {
    this.assertCurrent(options)
    if (typeof Worker === 'undefined') return this.layout((measurer, scheduling) => layoutDocumentCooperatively(model, measurer, scheduling), base, options)
    this.pagination?.dispose()
    const ownerCurrent = options.isCurrent
    const pagination: DocumentPaginationClient = new DocumentPaginationClient({ ...options, isCurrent: (): boolean => !this.disposed && this.pagination === pagination && ownerCurrent?.() !== false })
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
      for (const request of this.pendingShapes.values()) {
        this.assertCurrent(options)
        const fontSize = Number(/([\d.]+)px/u.exec(request.font)?.[1]), source = request.context.before + request.text + request.context.after,
          text = utf16(source), segments = new Uint32Array([request.context.before.length, request.text.length, request.direction === 'rtl' ? 1 : 0]),
          fontBytes = request.loaded.bytes.slice(), asset = request.loaded.asset
        const preparation: DocumentTextPreparationCopyMetrics = { inputCopies: 3,
          inputBytes: text.byteLength + segments.byteLength + fontBytes.byteLength, outputCopies: 0, outputBytes: 0 }
        const result = await this.client.submit({ kind: 'documentShaping', text, segments, fontBytes,
          params: { textUnits: source.length, segmentCount: 1, fontBytesLength: fontBytes.length, faceIndex: 0, fontSizePx: fontSize,
            ...(asset.language ? { language: asset.language } : {}), ...(asset.features ? { features: asset.features } : {}),
            ...(asset.variations ? { variations: asset.variations } : {}) } },
        { documentId: options.documentId, modelRevision: options.modelRevision, ownership: 'transfer', priority: 'interactive', signal: options.signal,
          timeoutMs: options.deadline === undefined ? 30_000 : Math.max(1, options.deadline - performance.now()) }).promise
        this.assertCurrent(options)
        if (result.documentId !== options.documentId || result.modelRevision !== options.modelRevision || result.output.kind !== 'documentShaping') throw new DocumentTextPreparationError('DOC_TEXT_PROTOCOL', '字体塑形结果上下文不匹配。')
        // A font without the requested glyph or an outline is rendered by the
        // browser as a complete directional run, including native color fonts.
        const shaped = result.output.missingGlyphs || result.output.missingOutlines ? null
          : documentShapedText(result.output, request.text, request.context.before.length, request.font, request.direction, base)
        const bytes = (shaped?.byteLength ?? 16) + request.key.length * 2
        if (bytes > this.maximumCacheBytes) throw new DocumentTextPreparationError('DOC_TEXT_MEMORY_LIMIT', '单段字体塑形超过布局缓存预算。')
        this.reserve(bytes)
        this.shapes.set(request.key, shaped); this.residentBytes += bytes
        options.onMetrics?.({ ...result, preparation }); this.assertCurrent(options)
        options.onProgress?.({ phase: 'shaping', completed: ++completedShapes, total: totalShapes })
        await new Promise<void>(resolve => setTimeout(resolve, 0)); this.assertCurrent(options)
      }
    }
    throw new DocumentTextPreparationError('DOC_TEXT_LAYOUT_UNSTABLE', '动态字段与双向排版未在32轮内收敛。')
  }
  clear(): void { this.generation++; this.pagination?.dispose(); this.pagination = undefined; this.math.clear(); this.bidi.clear(); this.pending.clear(); this.activeKeys.clear(); this.shapes.clear(); this.pendingShapes.clear(); this.activeShapeKeys.clear(); this.residentBytes = 0 }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.clear(); this.math.dispose(); if (this.ownsClient) this.client.dispose() }
}

export async function prepareDocumentTextLayout(model: DocumentModel, base: LayoutMeasurer,
  options: DocumentTextPreparationOptions): Promise<DocumentLayout> {
  const preparation = new DocumentTextPreparation()
  try {
    return await preparation.layoutModel(model, base, options)
  }
  finally { preparation.dispose() }
}
