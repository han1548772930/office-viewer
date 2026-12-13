import { isCompleteArrayBufferView, isWasmTaskMetrics, type WasmTaskMetrics } from '../../platform/wasm/task-protocol.ts'

export type OleRasterType = 'image/bmp' | 'image/gif'
export const OLE_RASTER_LIMIT = 3 * 1024 * 1024
export const OLE_RASTER_BUDGET = { maxInputBytes: OLE_RASTER_LIMIT, maxOutputBytes: OLE_RASTER_LIMIT, maxWorkingBytes: 64 * 1024 * 1024 }

export function validOleRaster(bytes: unknown, mime: OleRasterType): bytes is Uint8Array<ArrayBuffer> {
  if (!(bytes instanceof Uint8Array) || !isCompleteArrayBufferView(bytes) || bytes.length > OLE_RASTER_LIMIT) return false
  const view = new DataView(bytes.buffer)
  const dimensions = (width: number, height: number) => width > 0 && height > 0 && width <= 8192 && height <= 8192 && width * height <= 3 * 1024 * 1024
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
