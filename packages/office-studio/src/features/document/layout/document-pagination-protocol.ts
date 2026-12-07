import type { DocumentModel } from '../../../domain/model'
import type { DocumentBidiParagraph, DocumentTextDirection } from './document-bidi-line'
import type { DocumentLayout, DocumentPaginationProgress } from './document-layout-types'
import type { DocumentShapedText, DocumentShapingContext } from './document-shaped-text'
import type { DocumentMathVector } from '../latex/latex-mathjax-types'

export const DOCUMENT_PAGINATION_PROTOCOL = 2 as const
export const DOCUMENT_PAGINATION_MAX_BYTES = 256 * 1024 * 1024
export const DOCUMENT_PAGINATION_MAX_INPUTS = 4096
export type DocumentPaginationInput =
  | { key: string; kind: 'measure'; text: string; font: string; direction?: 'ltr' | 'rtl' }
  | { key: string; kind: 'font'; font: string }
  | { key: string; kind: 'bidi'; text: string; direction?: DocumentTextDirection }
  | { key: string; kind: 'shape'; text: string; font: string; direction: 'ltr' | 'rtl'; context?: DocumentShapingContext }
  | { key: string; kind: 'nativeShape'; text: string; font: string; direction: 'ltr' | 'rtl' }
  | { key: string; kind: 'math'; source: string; display: boolean }
export type DocumentPaginationValue = number | string | DocumentBidiParagraph | DocumentShapedText | DocumentMathVector | null
export type DocumentPaginationInputSpec = {
  [Kind in DocumentPaginationInput['kind']]: Omit<Extract<DocumentPaginationInput, { kind: Kind }>, 'key'>
}[DocumentPaginationInput['kind']]
export interface DocumentPaginationAnswer {
  key: string; value: DocumentPaginationValue
  /** A persisted formula may be invalid; retain its selectable error glyph. */
  error?: { message: string; offset: number }
}
export interface DocumentPaginationContext { protocol: 2; ownerId: string; documentId: string; modelRevision: number; requestId: number }
export interface DocumentPaginationGraphMetrics { estimatedBytes: number; controlBytes: number; bufferBytes: number; bufferCopies: number }
export interface DocumentPaginationMetrics {
  engine: 'shared-typescript-pagination'; passes: number; elapsedMs: number; measurementRequests: number
  input: DocumentPaginationGraphMetrics; measurements: DocumentPaginationGraphMetrics; output: DocumentPaginationGraphMetrics
  estimatedPeakBytes: number
}
export type DocumentPaginationRequest = DocumentPaginationContext & (
  | { type: 'begin'; model: DocumentModel; maximumBytes: number; capabilities: Array<DocumentPaginationInput['kind']>; input: DocumentPaginationGraphMetrics }
  | { type: 'run'; epoch: number }
  | { type: 'answers'; epoch: number; batch: number; answers: DocumentPaginationAnswer[]; externalPending: boolean; metrics: DocumentPaginationGraphMetrics }
  | { type: 'dispose' }
)
export type DocumentPaginationResponse = DocumentPaginationContext & (
  | { type: 'ready' }
  | { type: 'progress'; progress: DocumentPaginationProgress }
  | { type: 'inputs'; epoch: number; batch: number; inputs: DocumentPaginationInput[] }
  | { type: 'provisional' }
  | { type: 'result'; layout: DocumentLayout; metrics: DocumentPaginationMetrics }
  | { type: 'error'; code: string; message: string }
)
export class DocumentPaginationError extends Error {
  readonly code: string
  constructor(code: string, message: string) { super(message); this.code = code; this.name = 'DocumentPaginationError' }
}

const record = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)
const integer = (value: unknown, minimum = 0): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value >= minimum
const finite = (value: unknown): value is number => typeof value === 'number' && Number.isFinite(value) && value >= 0
const identity = (value: unknown): value is string => typeof value === 'string' && value.length > 0 && value.length <= 4096 && !value.includes('\0')
const kinds = new Set<DocumentPaginationInput['kind']>(['measure', 'font', 'bidi', 'shape', 'nativeShape', 'math'])
function invalid(message: string): never { throw new DocumentPaginationError('DOC_PAGINATION_PROTOCOL', message) }

export function assertDocumentPaginationContext(value: unknown): asserts value is DocumentPaginationContext {
  if (!record(value) || value.protocol !== DOCUMENT_PAGINATION_PROTOCOL || !identity(value.ownerId) || !identity(value.documentId)
    || !integer(value.modelRevision) || !integer(value.requestId, 1)) invalid('文档分页协议或上下文无效。')
}

export function assertDocumentPaginationGraphMetrics(value: unknown, maximum = DOCUMENT_PAGINATION_MAX_BYTES): asserts value is DocumentPaginationGraphMetrics {
  if (!record(value) || !integer(value.estimatedBytes) || !integer(value.controlBytes) || !integer(value.bufferBytes)
    || !integer(value.bufferCopies) || value.estimatedBytes !== value.controlBytes + value.bufferBytes || value.estimatedBytes > maximum
    || value.bufferCopies > maximum) invalid('文档分页传输计量无效。')
}

export function assertDocumentPaginationInput(value: unknown): asserts value is DocumentPaginationInput {
  if (!record(value) || !identity(value.kind) || !kinds.has(value.kind as DocumentPaginationInput['kind'])
    || typeof value.key !== 'string' || !value.key.length || value.key.length > 32 * 1024 * 1024) invalid('文档度量请求无效。')
  if (value.kind === 'math') {
    if (typeof value.source !== 'string' || value.source.length > 16 * 1024 * 1024 || typeof value.display !== 'boolean') invalid('文档数学度量请求无效。')
  } else {
    if (value.kind !== 'font' && (typeof value.text !== 'string' || value.text.length > 16 * 1024 * 1024)) invalid('文档度量文字无效。')
    if (value.kind !== 'bidi' && (typeof value.font !== 'string' || value.font.length > 4096)) invalid('文档度量字体无效。')
    if (value.direction !== undefined && value.direction !== 'ltr' && value.direction !== 'rtl' && !(value.kind === 'bidi' && value.direction === 'auto')) invalid('文档度量方向无效。')
    if ((value.kind === 'shape' || value.kind === 'nativeShape') && value.direction === undefined) invalid('文档塑形缺少方向。')
    if (value.context !== undefined && (value.kind !== 'shape' || !record(value.context)
      || typeof value.context.before !== 'string' || typeof value.context.after !== 'string'
      || value.context.before.length > 32 || value.context.after.length > 32)) invalid('文档塑形上下文无效。')
  }
}

export function assertDocumentPaginationAnswer(input: DocumentPaginationInput, answer: unknown): asserts answer is DocumentPaginationAnswer {
  if (!record(answer) || answer.key !== input.key) invalid('文档度量结果身份不匹配。')
  if (answer.error !== undefined) {
    if (input.kind !== 'math' || answer.value !== null || !record(answer.error)
      || typeof answer.error.message !== 'string' || answer.error.message.length > 65_536
      || !integer(answer.error.offset) || answer.error.offset > input.source.length) invalid('文档数学错误结果无效。')
    return
  }
  const value = answer.value
  if (input.kind === 'measure') { if (!finite(value)) invalid('文档文字宽度无效。'); return }
  if (input.kind === 'font') { if (typeof value !== 'string' || value.length > 4096) invalid('文档字体结果无效。'); return }
  if (value === null && input.kind !== 'nativeShape') return
  if (!record(value)) invalid('文档度量结果类型不匹配。')
  if (input.kind === 'bidi') {
    if (value.text !== input.text || !(value.levels instanceof Uint8Array) || !(value.baseLevels instanceof Uint8Array)
      || value.levels.length !== input.text.length || value.baseLevels.length !== input.text.length
      || !integer(value.paragraphLevel) || value.paragraphLevel > 125) invalid('文档双向文字结果无效。')
    return
  }
  if (!finite(value.width) || !integer(value.byteLength) || value.byteLength > DOCUMENT_PAGINATION_MAX_BYTES) invalid('文档度量结果大小无效。')
  if (input.kind === 'math') {
    if (!finite(value.height) || !finite(value.baseline) || typeof value.mathml !== 'string' || !Array.isArray(value.paints)) invalid('文档数学布局结果无效。')
    return
  }
  if (value.text !== input.text || value.direction !== input.direction || !Array.isArray(value.clusters)
    || value.clusters.length > input.text.length + 1) invalid('文档塑形结果无效。')
  for (const cluster of value.clusters) {
    if (!record(cluster) || !integer(cluster.start) || !integer(cluster.end) || cluster.end < cluster.start || cluster.end > input.text.length
      || !finite(cluster.width) || !Array.isArray(cluster.paths) || !Array.isArray(cluster.carets)) invalid('文档塑形字符簇无效。')
    for (const caret of cluster.carets) if (!record(caret) || !integer(caret.offset) || caret.offset > cluster.end - cluster.start
      || typeof caret.x !== 'number' || !Number.isFinite(caret.x)) invalid('文档塑形光标位置无效。')
    for (const path of cluster.paths) {
      if (!record(path) || !record(path.outline) || !(path.outline.commands instanceof Uint8Array) || !(path.outline.coordinates instanceof Float64Array)
        || path.outline.coordinates.length !== path.outline.commands.length * 6 || !integer(path.outline.start) || !integer(path.outline.end)
        || path.outline.end < path.outline.start || path.outline.end > path.outline.commands.length) invalid('文档字形轮廓无效。')
    }
  }
}

export function assertDocumentPaginationRequest(value: unknown): asserts value is DocumentPaginationRequest {
  assertDocumentPaginationContext(value)
  if (!record(value)) invalid('文档分页操作无效。')
  switch (value.type) {
    case 'begin': {
      if (!integer(value.maximumBytes, 1) || value.maximumBytes > DOCUMENT_PAGINATION_MAX_BYTES) invalid('文档分页内存预算无效。')
      assertDocumentPaginationGraphMetrics(value.input, value.maximumBytes / 2)
      if (!record(value.model) || value.model.kind !== 'document' || value.model.id !== value.documentId || !Array.isArray(value.model.blocks)
        || !Array.isArray(value.capabilities) || !value.capabilities.includes('measure') || new Set(value.capabilities).size !== value.capabilities.length
        || value.capabilities.some(kind => typeof kind !== 'string' || !kinds.has(kind as DocumentPaginationInput['kind']))) invalid('文档分页模型或度量能力无效。')
      return
    }
    case 'run': if (!integer(value.epoch, 1)) invalid('文档分页轮次无效。'); return
    case 'answers':
      if (!integer(value.epoch, 1) || !integer(value.batch, 1) || typeof value.externalPending !== 'boolean'
        || !Array.isArray(value.answers) || !value.answers.length || value.answers.length > DOCUMENT_PAGINATION_MAX_INPUTS) invalid('文档分页度量批次无效。')
      assertDocumentPaginationGraphMetrics(value.metrics)
      return
    case 'dispose': return
    default: invalid('文档分页操作无效。')
  }
}

export function assertDocumentPaginationMetrics(value: unknown, maximum = DOCUMENT_PAGINATION_MAX_BYTES): asserts value is DocumentPaginationMetrics {
  if (!record(value) || value.engine !== 'shared-typescript-pagination' || !integer(value.passes, 1) || !integer(value.measurementRequests)
    || !finite(value.elapsedMs) || !integer(value.estimatedPeakBytes) || value.estimatedPeakBytes > maximum) invalid('文档分页结果计量无效。')
  assertDocumentPaginationGraphMetrics(value.input, maximum)
  assertDocumentPaginationGraphMetrics(value.output, maximum)
  // Measurements accumulate over the owner's provisional passes; unlike live
  // resident bytes their total may exceed the simultaneous memory budget.
  assertDocumentPaginationGraphMetrics(value.measurements, Number.MAX_SAFE_INTEGER)
}
