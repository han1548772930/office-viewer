import { isCompleteArrayBufferView, isWasmTaskMetrics, type WasmTaskMetrics } from '../../platform/wasm/task-protocol.ts'

const rasterTypes = ['image/bmp', 'image/gif', 'image/emf', 'image/x-emf', 'image/wmf', 'image/x-wmf'] as const
export type OleRasterType = typeof rasterTypes[number]
export function isOleRasterType(value: unknown): value is OleRasterType {
  return rasterTypes.some(type => type === value)
}
export const OLE_RASTER_LIMIT = 3 * 1024 * 1024
export const OLE_RASTER_BUDGET = { maxInputBytes: OLE_RASTER_LIMIT, maxOutputBytes: OLE_RASTER_LIMIT, maxWorkingBytes: 64 * 1024 * 1024 }

type PreviewSize = { width: number; height: number }
export function olePngSize(bytes: Uint8Array): PreviewSize {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (bytes.length < 33 || view.getUint32(0) !== 0x89504e47 || view.getUint32(4) !== 0x0d0a1a0a
    || view.getUint32(8) !== 13 || view.getUint32(12) !== 0x49484452) throw new Error('附件预览 PNG 文件头无效。')
  const width = view.getUint32(16), height = view.getUint32(20)
  if (!validDimensions(width, height)) throw new Error('附件预览尺寸超出范围。')
  return { width, height }
}

function validDimensions(width: number, height: number) {
  return width > 0 && height > 0 && width <= 8192 && height <= 8192 && width * height <= 3 * 1024 * 1024
}

export function validOleRaster(bytes: unknown, mime: OleRasterType, source?: PreviewSize): bytes is Uint8Array<ArrayBuffer> {
  if (!(bytes instanceof Uint8Array) || !isCompleteArrayBufferView(bytes) || bytes.length > OLE_RASTER_LIMIT) return false
  const view = new DataView(bytes.buffer)
  const dimensions = (width: number, height: number) => validDimensions(width, height)
    && (!source || source.width === width && source.height === height)
  if (mime === 'image/emf' || mime === 'image/x-emf' || mime === 'image/wmf' || mime === 'image/x-wmf') {
    // Accept only the single-DIB records emitted by our writer. Never treat an
    // arbitrary input metafile as a generated preview, even for a custom Worker.
    const emf = mime.endsWith('emf'), dib = emf ? 168 : 96, tail = bytes.length - (emf ? 20 : 6)
    if (tail < dib + 44) return false
    const u32 = (at: number) => view.getUint32(at, true), u16 = (at: number) => view.getUint16(at, true)
    const width = u32(dib + 4), height = u32(dib + 8), size = Math.ceil(width * 3 / 4) * 4 * height
    if (!dimensions(width, height) || tail !== dib + 40 + size || u32(dib) !== 40 || u32(dib + 12) !== 0x00180001
      || u32(dib + 16) !== 0 || u32(dib + 20) !== size || u32(dib + 24) !== 3780 || u32(dib + 28) !== 3780
      || u32(dib + 32) || u32(dib + 36)) return false
    const match32 = (start: number, ...fields: number[]) => fields.every((value, i) => u32(start + i * 4) === value)
    if (emf) return match32(0, 1, 88, 0, 0, width - 1, height - 1, 0, 0, Math.round(width * 2540 / 96), Math.round(height * 2540 / 96),
      0x464d4520, 0x10000, bytes.length, 3, 1, 0, 0, 0, 960, 960, 254, 254)
      && match32(88, 0x51, size + 120, 0, 0, width - 1, height - 1, 0, 0, 0, 0, width, height, 80, 40, 120, size, 0, 0xcc0020, width, height)
      && match32(tail, 14, 20, 0, 0, 20)
    const match16 = (start: number, ...fields: number[]) => fields.every((value, i) => u16(start + i * 2) === value)
    let checksum = 0
    for (let pos = 0; pos < 22; pos += 2) checksum ^= u16(pos)
    return !checksum && match16(0, 0xcdd7, 0x9ac6, 0, 0, 0, width, height, 96, 0, 0)
      && match16(22, 1, 9, 0x300) && u32(28) * 2 === bytes.length - 22 && !u16(32) && u32(34) === u32(68)
      && match16(38, 0, 4, 0, 0x103, 8, 5, 0, 0x20b, 0, 0, 5, 0, 0x20c, height, width)
      && u32(68) * 2 === tail - 68 && u16(72) === 0xf43 && u32(74) === 0xcc0020
      && match16(78, 0, height, width, 0, 0, height, width, 0, 0) && match16(tail, 3, 0, 0)
  }
  if (mime === 'image/gif') {
    if (bytes.length < 27 || !/^GIF8[79]a$/u.test(String.fromCharCode(...bytes.subarray(0, 6))) || bytes.at(-1) !== 0x3b) return false
    const width = view.getUint16(6, true), height = view.getUint16(8, true)
    if (!dimensions(width, height)) return false
    // The encoder emits one full frame. Walk extension and data sub-blocks
    // without decoding pixels or accepting an early trailer as frame data.
    const palette = (packed: number) => packed & 128 ? 6 << (packed & 7) : 0
    let offset = 13 + palette(bytes[10]!)
    const blocks = () => {
      while (offset < bytes.length) {
        const size = bytes[offset++]!
        if (!size) return true
        offset += size
      }
      return false
    }
    while (bytes[offset] === 0x21) {
      offset += 2
      if (!blocks()) return false
    }
    if (bytes[offset] !== 0x2c || offset + 12 >= bytes.length || view.getUint32(offset + 1, true) !== 0
      || view.getUint16(offset + 5, true) !== width || view.getUint16(offset + 7, true) !== height) return false
    offset += 10 + palette(bytes[offset + 9]!)
    const codeSize = bytes[offset++]
    return !!codeSize && codeSize >= 2 && codeSize <= 8 && !!bytes[offset] && blocks() && offset === bytes.length - 1
  }
  if (mime !== 'image/bmp' || bytes.length < 54 || bytes[0] !== 66 || bytes[1] !== 77) return false
  const width = view.getInt32(18, true), height = view.getInt32(22, true)
  return dimensions(width, height) && view.getUint32(2, true) === bytes.length && view.getUint32(10, true) === 54
    && view.getUint32(14, true) === 40 && view.getUint16(26, true) === 1 && view.getUint16(28, true) === 24
    && view.getUint32(30, true) === 0 && 54 + Math.ceil(width * 3 / 4) * 4 * height === bytes.length
}

export function validOleRasterMetrics(value: unknown, input: number, output: number): value is WasmTaskMetrics {
  if (!isWasmTaskMetrics(value)) return false
  const { boundary, transport } = value
  return boundary.inputCopies === 1 && boundary.inputBytes === input && boundary.outputCopies === 1 && boundary.outputBytes === output
    && boundary.jsonConversions === 0 && transport.inputTransfers === 1 && transport.outputTransfers === 1
    && transport.inputBytes === input && transport.outputBytes === output && transport.structuredResultMessages === 0
}
