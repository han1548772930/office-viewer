import type { WorkbookModel } from '../../domain/model.ts'
import type { SheetWatermarkModel, SheetWatermarkUser } from '../../domain/sheet-watermark.ts'
import { normalizeSheetWatermark } from './sheet-watermark-model.ts'
import { prepareSheetWatermarkOfficeTile, type SheetWatermarkOfficeTile } from './sheet-watermark-raster.ts'
import type { DocumentTextWorkerFactories } from '../document/layout/document-text-preparation.ts'

export class SheetWatermarkExportError extends Error {
  readonly code: string;
  constructor(code: string, message: string) { super(message);
    this.code = code;
     this.name = 'SheetWatermarkExportError' }
}
export interface SheetWatermarkExportOptions extends DocumentTextWorkerFactories {
  signal?: AbortSignal; deadline: number; isCurrent?: () => boolean; maxWorkingBytes: number
  user?: SheetWatermarkUser
}
export interface SheetWatermarkExportWorkbook extends WorkbookModel {
  /** Derived writer input only. Never store this on the document or in history. */
  officeSheetWatermarkTile?: SheetWatermarkOfficeTile & { authorFingerprint: string }
}
function check(options: SheetWatermarkExportOptions): void {
  if (options.signal?.aborted) throw new SheetWatermarkExportError('CANCELLED', '水印导出准备已取消。')
  if (options.isCurrent?.() === false) throw new SheetWatermarkExportError('EXPORT_STALE_RESULT', '水印已变化，旧导出准备已丢弃。')
  if (performance.now() >= options.deadline) throw new SheetWatermarkExportError('EXPORT_TIMEOUT', 'Office 水印导出准备超时。')
}

/** Typed JSON FNV64, shared with office-io-common/sheet_watermark.rs. Keys sort
 * by UTF-16 code units; string lengths count UTF-8 bytes, numbers use f64 LE.
 * Zero is canonicalized because JSON serialization changes -0 into +0.
 * This binds preparation to author content; it is not a security signature. */
export async function sheetWatermarkAuthorFingerprint(watermark: SheetWatermarkModel, checkpoint: () => void = () => {}): Promise<string> {
  const encoder = new TextEncoder(), numberBytes = new ArrayBuffer(8), numberView = new DataView(numberBytes)
  let low = 0x84222325, high = 0xcbf29ce4, processed = 0
  const feed = (byte: number) => {
    low = (low ^ byte) >>> 0
    high = (Math.imul(high, 0x1b3) + Math.floor(low * 0x1b3 / 0x1_0000_0000) + Math.imul(low, 0x100)) >>> 0
    low = Math.imul(low, 0x1b3) >>> 0
  }
  function* fragments(value: unknown): Generator<Uint8Array> {
    if (value === null) { yield encoder.encode('n'); return }
    if (typeof value === 'boolean') { yield encoder.encode(value ? 't' : 'f'); return }
    if (typeof value === 'number') {
      yield encoder.encode('d'); numberView.setFloat64(0, value === 0 ? 0 : value, true); yield new Uint8Array(numberBytes); return
    }
    if (typeof value === 'string') {
      const bytes = encoder.encode(value)
      yield encoder.encode('s'); numberView.setBigUint64(0, BigInt(bytes.byteLength), true); yield new Uint8Array(numberBytes)
      for (let offset = 0; offset < bytes.byteLength; offset += 32_768) yield bytes.subarray(offset, offset + 32_768)
      return
    }
    if (Array.isArray(value)) {
      yield encoder.encode('['); for (const item of value) yield* fragments(item); yield encoder.encode(']'); return
    }
    if (typeof value !== 'object' || !value) throw new SheetWatermarkExportError('EXPORT_INVALID_INPUT', '水印指纹需要有限 JSON。')
    yield encoder.encode('{')
    const record = value as Record<string, unknown>
    for (const key of Object.keys(record).sort()) { yield* fragments(key); yield* fragments(record[key]) }
    yield encoder.encode('}')
  }
  // The caller passes a normalized, owned DTO. Bound recursion/strings/media
  // are checked by the author normalizer, before any asynchronous work.
  checkpoint()
  for (const bytes of fragments(watermark)) {
    for (const byte of bytes) feed(byte)
    processed += bytes.byteLength
    if (processed >= 65_536) {
      processed = 0; await new Promise<void>(resolve => setTimeout(resolve, 0)); checkpoint()
    }
  }
  checkpoint()
  return high.toString(16).padStart(8, '0') + low.toString(16).padStart(8, '0')
}

/** Resolve the current Canvas tile into a detached export candidate. A caller
 * owns the workbook snapshot across awaits; decoded/raster handles stay in the
 * shared raster adapter and are released there on every exit path. */
export async function prepareSheetWatermarkExport(model: WorkbookModel, options: SheetWatermarkExportOptions): Promise<SheetWatermarkExportWorkbook> {
  check(options)
  const { officeSheetWatermarkTile: _old, ...candidate } = model as WorkbookModel & { officeSheetWatermarkTile?: unknown }
  if (model.watermark === undefined) return candidate
  const watermark = normalizeSheetWatermark(model.watermark)
  const authorBytes = new TextEncoder().encode(JSON.stringify(watermark)).byteLength
  if (authorBytes * 4 > options.maxWorkingBytes) throw new SheetWatermarkExportError('WASM_MEMORY_LIMIT', '水印来源超过导出工作内存预算。')
  const prepared = await prepareSheetWatermarkOfficeTile(watermark, { ...options, signal: options.signal, user: options.user,
    current: () => { check(options); return true }, maxWorkingBytes: options.maxWorkingBytes })
  check(options)
  const preparedAuthorBytes = new TextEncoder().encode(JSON.stringify(prepared.watermark)).byteLength
  if ((authorBytes + preparedAuthorBytes + prepared.tile.source.length) * 4 > options.maxWorkingBytes) throw new SheetWatermarkExportError('WASM_MEMORY_LIMIT', '水印来源和 PNG 超过导出工作内存预算。')
  const authorFingerprint = await sheetWatermarkAuthorFingerprint(prepared.watermark, () => check(options))
  check(options)
  return { ...candidate, watermark: prepared.watermark, officeSheetWatermarkTile: { ...prepared.tile, authorFingerprint } }
}
