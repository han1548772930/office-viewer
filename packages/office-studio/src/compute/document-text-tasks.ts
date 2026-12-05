import { ComputeError } from './errors.ts'
import { isLiveArrayBufferView } from '../platform/wasm/task-protocol.ts'
import { isRecord, COMPUTE_LIMITS } from './protocol.ts'
import { DOCUMENT_BIDI_UNICODE_VERSION, type DocumentBidiParams, type DocumentBidiTask } from './document-bidi-protocol.ts'
import { documentShapingSegmentStride, type DocumentShapingParams, type DocumentShapingTask } from './document-shaping-protocol.ts'

const count = (value: unknown, maximum: number) => Number.isSafeInteger(value) && Number(value) >= 0 && Number(value) <= maximum
const allowed = (value: Record<string, unknown>, keys: string[]) => Object.keys(value).every(key => keys.includes(key))
export function validDocumentBidiParams(value: unknown): value is DocumentBidiParams {
  return isRecord(value) && value.unicodeVersion === DOCUMENT_BIDI_UNICODE_VERSION
    && count(value.textUnits, COMPUTE_LIMITS.maxElements) && count(value.paragraphCount, 250_000)
    && (value.paragraphCount !== 0 || value.textUnits === 0) && allowed(value, ['unicodeVersion', 'textUnits', 'paragraphCount'])
}
export function validDocumentShapingParams(value: unknown): value is DocumentShapingParams {
  if (!isRecord(value) || !allowed(value, ['textUnits', 'segmentCount', 'fontBytesLength', 'faceIndex', 'fontSizePx', 'language', 'features', 'variations', 'isolatedContexts'])
    || !count(value.textUnits, COMPUTE_LIMITS.maxElements) || !count(value.segmentCount, 250_000)
    || !count(value.fontBytesLength, 64 * 1024 * 1024) || Number(value.fontBytesLength) === 0 || !count(value.faceIndex, 0xffff_ffff)
    || typeof value.fontSizePx !== 'number' || !Number.isFinite(value.fontSizePx) || value.fontSizePx <= 0 || value.fontSizePx > 4096
    || value.isolatedContexts !== undefined && typeof value.isolatedContexts !== 'boolean'
    || value.language !== undefined && (typeof value.language !== 'string' || !/^[\x00-\x7f]{1,128}$/.test(value.language))) return false
  // The Rust parser is the authority for the full HarfBuzz feature grammar.
  if (value.features !== undefined && (!Array.isArray(value.features) || value.features.length > 128
    || value.features.some(feature => typeof feature !== 'string' || feature.length > 256))) return false
  if (value.variations !== undefined && (!Array.isArray(value.variations) || value.variations.length > 64
    || value.variations.some(variation => !isRecord(variation) || !allowed(variation, ['tag', 'value'])
      || typeof variation.tag !== 'string' || !/^[\x20-\x7e]{4}$/.test(variation.tag)
      || typeof variation.value !== 'number' || !Number.isFinite(variation.value) || !Number.isFinite(Math.fround(variation.value))))) return false
  return true
}
export function estimateDocumentBidiMemory(params: DocumentBidiParams) {
  const inputBytes = params.textUnits * 2 + params.paragraphCount * 9
  const outputBytes = params.textUnits * 2 + params.paragraphCount
  return { inputBytes, outputBytes, estimatedPeakBytes: inputBytes * 2 + outputBytes * 2 + params.textUnits * 96 + 8 * 1024 * 1024 }
}
export function estimateDocumentShapingMemory(params: DocumentShapingParams) {
  const inputBytes = params.textUnits * 2 + params.segmentCount * documentShapingSegmentStride(params) * 4 + params.fontBytesLength
  const outputBytes = params.textUnits * 104 + params.fontBytesLength * 2 + params.segmentCount * 8 + 4
  return { inputBytes, outputBytes, estimatedPeakBytes: inputBytes * 2 + outputBytes * 2 + params.textUnits * 256 + 128 * 1024 * 1024 }
}
function requireLive(views: Array<Uint16Array | Uint32Array | Uint8Array>): void {
  for (const view of views) {
    if (!isLiveArrayBufferView(view)) throw new ComputeError('COMPUTE_INVALID_INPUT', '文档文字计算缓冲区已转移或超出范围')
  }
}
function splitsPair(text: Uint16Array, boundary: number): boolean {
  return boundary > 0 && boundary < text.length && text[boundary - 1]! >= 0xd800 && text[boundary - 1]! <= 0xdbff
    && text[boundary]! >= 0xdc00 && text[boundary]! <= 0xdfff
}
export function validateDocumentBidiTask(value: unknown): asserts value is DocumentBidiTask {
  if (!isRecord(value) || value.kind !== 'documentBidi' || !(value.text instanceof Uint16Array)
    || !(value.paragraphs instanceof Uint32Array) || !(value.directions instanceof Uint8Array) || !validDocumentBidiParams(value.params)) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '文档双向文本任务的版本或维度无效')
  }
  requireLive([value.text, value.paragraphs, value.directions])
  if (value.text.length !== value.params.textUnits || value.paragraphs.length !== value.params.paragraphCount * 2
    || value.directions.length !== value.params.paragraphCount) throw new ComputeError('COMPUTE_INVALID_INPUT', '双向文本输入块与维度不一致')
  let end = 0
  for (let index = 0; index < value.directions.length; index++) {
    const start = value.paragraphs[index * 2]!, length = value.paragraphs[index * 2 + 1]!
    if (start !== end || start + length > value.text.length || value.directions[index]! > 2
      || splitsPair(value.text, start) || splitsPair(value.text, start + length)) throw new ComputeError('COMPUTE_INVALID_INPUT', '双向文本段落覆盖或 UTF16 边界无效')
    end = start + length
  }
  if (end !== value.text.length) throw new ComputeError('COMPUTE_INVALID_INPUT', '双向文本段落未覆盖全部输入')
}
export function validateDocumentShapingTask(value: unknown): asserts value is DocumentShapingTask {
  if (!isRecord(value) || value.kind !== 'documentShaping' || !(value.text instanceof Uint16Array)
    || !(value.segments instanceof Uint32Array) || !(value.fontBytes instanceof Uint8Array) || !validDocumentShapingParams(value.params)) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '文档字体塑形任务的字体或维度无效')
  }
  requireLive([value.text, value.segments, value.fontBytes])
  const stride = documentShapingSegmentStride(value.params)
  if (value.text.length !== value.params.textUnits || value.segments.length !== value.params.segmentCount * stride
    || value.fontBytes.length !== value.params.fontBytesLength) throw new ComputeError('COMPUTE_INVALID_INPUT', '字体塑形输入块与维度不一致')
  let end = 0
  for (let index = 0; index < value.params.segmentCount; index++) {
    const row = index * stride, start = value.segments[row]!, length = value.segments[row + 1]!, direction = value.segments[row + 2]!
    if (start < end || start + length > value.text.length || direction > 1 || splitsPair(value.text, start) || splitsPair(value.text, start + length)) {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '字体塑形区段重叠或 UTF16 边界无效')
    }
    if (stride === 5) {
      const from = value.segments[row + 3]!, to = value.segments[row + 4]!
      if (from < end || from > start || to < start + length || to > value.text.length || splitsPair(value.text, from) || splitsPair(value.text, to)) {
        throw new ComputeError('COMPUTE_INVALID_INPUT', '字体塑形的独立上下文边界无效')
      }
      end = to
    } else end = start + length
  }
}

