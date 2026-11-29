import { isWasmRecord, isWasmTaskMetrics, requireWasmTaskControl, type WasmTaskControl, type WasmTaskMetrics } from '../../../platform/wasm/task-protocol'
import { assertDocumentTextSearchScope, type DocumentTextMatchingOptions } from './document-text-matcher'

export interface DocumentTextSearchScope { text: string; from: number; to: number }
export interface DocumentTextSearchProgress { processedTargets: number; totalTargets: number; scannedTextUnits: number }
export interface DocumentTextSearchMetrics extends WasmTaskMetrics {
  execution: 'worker-js'
  preparation: { textBufferCopies: 1; textBufferCopyBytes: number; descriptorBufferCopies: 1; descriptorBufferCopyBytes: number }
  worker: { decodedTextCopyBytes: number; resultAssemblyCopyBytes: number; estimatedPeakBytes: number }
}
export interface DocumentTextSearchRequest {
  type: 'document-text-search'; context: WasmTaskControl; query: string; options: DocumentTextMatchingOptions
  text: Uint16Array; scopes: Uint32Array; maxResults: number; deadline: number
}
export interface DocumentTextSearchResult { ranges: Uint32Array; metrics: DocumentTextSearchMetrics }

/** A declared admission estimate covers strings, Segmenter sets and result chunks;
 * it is not a measurement or a hard bound on the JavaScript heap. */
export function documentTextSearchEstimatedPeak(textUnits: number, scopeCount: number, largestTarget: number, maxResults: number): number {
  return 8 * 1024 * 1024 + textUnits * 2 + scopeCount * 16 + largestTarget * 80 + maxResults * 24
}

export function prepareDocumentTextSearchBuffers(scopes: readonly DocumentTextSearchScope[], context: WasmTaskControl, maxResults: number) {
  let units = 0, largest = 0
  for (const scope of scopes) {
    assertDocumentTextSearchScope(scope.text, scope.from, scope.to)
    units += scope.text.length; largest = Math.max(largest, scope.text.length)
  }
  if (!Number.isSafeInteger(units) || units > 0xffff_ffff || scopes.length > 0xffff_ffff / 4) throw new RangeError('查找源文字超过索引范围。')
  const inputBytes = units * 2 + scopes.length * 16
  const estimatedPeakBytes = documentTextSearchEstimatedPeak(units, scopes.length, largest, maxResults)
  if (inputBytes > context.budget.maxInputBytes || maxResults * 12 > context.budget.maxOutputBytes
    || estimatedPeakBytes > context.budget.maxWorkingBytes) throw new RangeError('查找源文字或结果超过任务内存预算，请缩小范围或调整预算。')
  const text = new Uint16Array(units), descriptors = new Uint32Array(scopes.length * 4)
  let start = 0
  for (const [index, scope] of scopes.entries()) {
    descriptors.set([start, scope.text.length, scope.from, scope.to], index * 4)
    for (let offset = 0; offset < scope.text.length; offset++) text[start + offset] = scope.text.charCodeAt(offset)
    start += scope.text.length
  }
  return { text, scopes: descriptors, estimatedPeakBytes }
}

export function documentTextSearchString(text: Uint16Array, start: number, length: number): string {
  const chunks: string[] = []
  for (let offset = start; offset < start + length; offset += 16384) chunks.push(String.fromCharCode(...text.subarray(offset, Math.min(offset + 16384, start + length))))
  return chunks.join('')
}

export function requireDocumentTextSearchRequest(value: unknown): DocumentTextSearchRequest {
  if (!isWasmRecord(value) || value.type !== 'document-text-search') throw new TypeError('查找 Worker 请求类型无效。')
  const context = requireWasmTaskControl(value.context, 'documentSearch')
  if (typeof value.query !== 'string' || value.query.length > 32768 || !isWasmRecord(value.options)
    || value.options.caseSensitive !== undefined && typeof value.options.caseSensitive !== 'boolean'
    || value.options.wholeWord !== undefined && typeof value.options.wholeWord !== 'boolean'
    || value.options.locale !== undefined && typeof value.options.locale !== 'string'
    || !(value.text instanceof Uint16Array) || !(value.scopes instanceof Uint32Array)
    || !(value.text.buffer instanceof ArrayBuffer) || !(value.scopes.buffer instanceof ArrayBuffer)
    || value.text.byteOffset !== 0 || value.text.byteLength !== value.text.buffer.byteLength
    || value.scopes.byteOffset !== 0 || value.scopes.byteLength !== value.scopes.buffer.byteLength || value.scopes.length % 4 !== 0
    || !Number.isSafeInteger(value.maxResults) || Number(value.maxResults) < 1 || Number(value.maxResults) > 1000000
    || typeof value.deadline !== 'number' || !Number.isFinite(value.deadline) || value.deadline < 0) throw new TypeError('查找 Worker 文字、选项或预算无效。')
  let start = 0, largest = 0
  for (let index = 0; index < value.scopes.length; index += 4) {
    const [offset, length, from, to] = value.scopes.subarray(index, index + 4)
    if (offset !== start || length > value.text.length - start || from > to || to > length) throw new RangeError('查找 Worker 段落索引无效。')
    start += length; largest = Math.max(largest, length)
  }
  if (start !== value.text.length || value.text.byteLength + value.scopes.byteLength > context.budget.maxInputBytes
    || Number(value.maxResults) * 12 > context.budget.maxOutputBytes
    || documentTextSearchEstimatedPeak(value.text.length, value.scopes.length / 4, largest, Number(value.maxResults)) > context.budget.maxWorkingBytes) {
    throw new RangeError('查找 Worker 输入或结果超过内存预算。')
  }
  return value as unknown as DocumentTextSearchRequest
}

export function isDocumentTextSearchMetrics(value: unknown): value is DocumentTextSearchMetrics {
  return isWasmTaskMetrics(value) && isWasmRecord(value) && value.execution === 'worker-js'
    && isWasmRecord(value.preparation) && value.preparation.textBufferCopies === 1 && value.preparation.descriptorBufferCopies === 1
    && [value.preparation.textBufferCopyBytes, value.preparation.descriptorBufferCopyBytes].every(count)
    && isWasmRecord(value.worker) && [value.worker.decodedTextCopyBytes, value.worker.resultAssemblyCopyBytes, value.worker.estimatedPeakBytes].every(count)
}
export const documentTextSearchCount = (value: unknown): value is number => count(value)
function count(value: unknown): value is number { return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 }
