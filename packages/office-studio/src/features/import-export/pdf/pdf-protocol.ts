import type { WasmTaskControl, WasmTaskMetrics, WasmErrorData } from '../../../platform/wasm/task-protocol.ts'
import { WasmProtocolError } from '../../../platform/wasm/task-protocol.ts'

export interface PdfPageGeometry { version: 1; index: number; width: number; height: number; pixelWidth: number; pixelHeight: number }
export interface PdfWriterProgress { pages: number; retainedBytes: number; peakWorkingBytes: number; inputBytes: number }
export type PdfWriterRequest =
  | { type: 'begin'; context: WasmTaskControl; moduleUrl: string; title: string }
  | { type: 'page'; context: WasmTaskControl; page: PdfPageGeometry; bytes: Uint8Array }
  | { type: 'finish'; context: WasmTaskControl }
export type PdfWriterResponse =
  | { type: 'ready'; context: WasmTaskControl; progress: PdfWriterProgress }
  | { type: 'page'; context: WasmTaskControl; progress: PdfWriterProgress }
  | { type: 'success'; context: WasmTaskControl; bytes: Uint8Array; metrics: WasmTaskMetrics }
  | { type: 'error'; context?: WasmTaskControl; error: WasmErrorData }

export function isPdfPlainRecord(value: unknown): value is Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false
  const prototype = Object.getPrototypeOf(value)
  return (prototype === Object.prototype || prototype === null) && !Object.getOwnPropertySymbols(value).length
    && Object.values(Object.getOwnPropertyDescriptors(value)).every(field => field.enumerable && 'value' in field)
}

/** Match wasm-bindgen's UTF-8 String input without allocating a second encoded
 * title. Reject malformed UTF-16 before it crosses the public boundary. */
export function pdfTitleByteLength(title: string): number {
  if (typeof title !== 'string') throw new WasmProtocolError('EXPORT_INVALID_INPUT', 'PDF 标题须为文本。')
  let bytes = 0
  for (let index = 0; index < title.length; index++) {
    const unit = title.charCodeAt(index)
    if (unit < 0x80) bytes++
    else if (unit < 0x800) bytes += 2
    else if (unit >= 0xd800 && unit <= 0xdbff) {
      const next = title.charCodeAt(++index)
      if (!(next >= 0xdc00 && next <= 0xdfff)) throw new WasmProtocolError('EXPORT_INVALID_INPUT', 'PDF 标题包含无效 UTF-16。')
      bytes += 4
    } else {
      if (unit >= 0xdc00 && unit <= 0xdfff) throw new WasmProtocolError('EXPORT_INVALID_INPUT', 'PDF 标题包含无效 UTF-16。')
      bytes += 3
    }
    if (bytes > 65_536) throw new WasmProtocolError('EXPORT_INVALID_INPUT', 'PDF 标题超过 UTF-8 字节预算。')
  }
  return bytes
}

export function isPdfWriterProgress(value: unknown, maximumWorking: number): value is PdfWriterProgress {
  return isPdfPlainRecord(value) && Object.keys(value).length === 4
    && typeof value.pages === 'number' && Number.isSafeInteger(value.pages) && value.pages >= 0 && value.pages <= 40_000
    && typeof value.inputBytes === 'number' && Number.isSafeInteger(value.inputBytes) && value.inputBytes >= 0
    && typeof value.retainedBytes === 'number' && Number.isSafeInteger(value.retainedBytes) && value.retainedBytes >= 0
    && typeof value.peakWorkingBytes === 'number' && Number.isSafeInteger(value.peakWorkingBytes)
    && value.peakWorkingBytes >= value.retainedBytes && value.peakWorkingBytes <= maximumWorking
}

export function isPdfPageGeometry(value: unknown): value is PdfPageGeometry {
  if (!isPdfPlainRecord(value)) return false
  const page = value
  return Object.keys(page).length === 6 && page.version === 1 && Number.isSafeInteger(page.index) && Number(page.index) >= 0 && Number(page.index) < 40_000
    && typeof page.width === 'number' && Number.isFinite(page.width) && page.width >= 1 && page.width <= 20_000
    && typeof page.height === 'number' && Number.isFinite(page.height) && page.height >= 1 && page.height <= 20_000
    && Number.isSafeInteger(page.pixelWidth) && Number(page.pixelWidth) > 0 && Number(page.pixelWidth) <= 65_535
    && Number.isSafeInteger(page.pixelHeight) && Number(page.pixelHeight) > 0 && Number(page.pixelHeight) <= 65_535
}
