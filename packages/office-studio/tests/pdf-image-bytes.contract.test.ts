// Deferred image-header and browser-boundary drafts. These synthetic headers
// are protocol fixtures; real encoded images are covered by the browser suite.
import { afterEach, expect, test, vi } from 'vitest'
import { DEFAULT_WASM_TASK_BUDGET, isWasmTaskMetrics } from '../src/platform/wasm/task-protocol.ts'
import { detectPdfImageFormat, inspectPdfBrowserImageBytes, PDF_IMAGE_MAX_PIXELS } from '../src/features/pdf/pdf-image-bytes.ts'
import { createPdfImagePreparationMetrics, preparePdfNativeImage } from '../src/features/pdf/pdf-image-browser-preparation.ts'

afterEach(() => vi.unstubAllGlobals())
const ascii = (value: string) => Uint8Array.from(value, character => character.charCodeAt(0))
const join = (...values: Uint8Array[]) => {
  const result = new Uint8Array(values.reduce((count, value) => count + value.length, 0))
  let offset = 0
  for (const value of values) { result.set(value, offset); offset += value.length }
  return result
}
function box(name: string, payload: Uint8Array, extended = false): Uint8Array<ArrayBuffer> {
  const header = new Uint8Array(extended ? 16 : 8), view = new DataView(header.buffer)
  view.setUint32(0, extended ? 1 : header.length + payload.length); header.set(ascii(name), 4)
  if (extended) view.setUint32(12, header.length + payload.length)
  return join(header, payload)
}
function spatial(width: number, height: number): Uint8Array<ArrayBuffer> {
  const payload = new Uint8Array(12), view = new DataView(payload.buffer)
  view.setUint32(4, width); view.setUint32(8, height)
  return box('ispe', payload)
}
function avif(...dimensions: Array<[number, number]>): Uint8Array<ArrayBuffer> {
  return join(box('ftyp', join(ascii('avif'), new Uint8Array(4), ascii('mif1avif'))),
    box('meta', join(new Uint8Array(4), box('iprp', box('ipco', join(...dimensions.map(([width, height]) => spatial(width, height))))))))
}
function gif(width = 2, height = 1): Uint8Array<ArrayBuffer> {
  const bytes = new Uint8Array(13); bytes.set(ascii('GIF89a'))
  const view = new DataView(bytes.buffer); view.setUint16(6, width, true); view.setUint16(8, height, true)
  return bytes
}
function bmp(width = 2, height = -1, dib = 40): Uint8Array<ArrayBuffer> {
  const bytes = new Uint8Array(14 + dib), view = new DataView(bytes.buffer)
  bytes.set(ascii('BM')); view.setUint32(14, dib, true)
  if (dib === 12) { view.setUint16(18, width, true); view.setUint16(20, Math.abs(height), true) }
  else { view.setInt32(18, width, true); view.setInt32(22, height, true) }
  return bytes
}
function webp(kind: 'VP8X' | 'VP8L' | 'VP8 ' = 'VP8X', width = 2, height = 1): Uint8Array<ArrayBuffer> {
  const payload = new Uint8Array(kind === 'VP8L' ? 5 : 10), view = new DataView(payload.buffer)
  if (kind === 'VP8X') {
    const a = width - 1, b = height - 1
    payload.set([a & 255, a >> 8 & 255, a >> 16 & 255], 4); payload.set([b & 255, b >> 8 & 255, b >> 16 & 255], 7)
  } else if (kind === 'VP8 ') { payload.set([157, 1, 42], 3); view.setUint16(6, width, true); view.setUint16(8, height, true) }
  else {
    const a = width - 1, b = height - 1
    payload.set([0x2f, a & 255, a >> 8 | (b & 3) << 6, b >> 2 & 255, b >> 10 & 15])
  }
  const chunk = new Uint8Array(8 + payload.length + (payload.length & 1)), chunkView = new DataView(chunk.buffer)
  chunk.set(ascii(kind)); chunkView.setUint32(4, payload.length, true); chunk.set(payload, 8)
  const bytes = join(ascii('RIFF'), new Uint8Array(4), ascii('WEBP'), chunk)
  new DataView(bytes.buffer).setUint32(4, bytes.length - 8, true)
  return bytes
}

test.each([
  ['jpeg', new Uint8Array([255, 216])], ['png', new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10])],
  ['gif', gif()], ['bmp', bmp()], ['webp', webp()], ['avif', avif([2, 1])],
] as const)('identifies %s from encoded content', (format, bytes) => expect(detectPdfImageFormat(bytes)).toBe(format))

test.each([
  ['gif', gif(240, 120)], ['bmp', bmp(240, -120)], ['bmp', bmp(240, 120, 12)],
  ['webp', webp('VP8X', 240, 120)], ['webp', webp('VP8L', 240, 120)], ['webp', webp('VP8 ', 240, 120)],
] as const)('establishes dimensions before decoding %s', (format, bytes) => {
  expect(inspectPdfBrowserImageBytes(bytes, format)).toEqual({ width: 240, height: 120 })
})

test('AVIF retains a conservative envelope for primary grids and multiple image properties', () => {
  expect(inspectPdfBrowserImageBytes(avif([48, 32], [96, 48]), 'avif')).toEqual({ width: 96, height: 48 })
  const sequence = new Uint8Array(78), view = new DataView(sequence.buffer)
  view.setUint16(24, 96); view.setUint16(26, 48)
  const data = join(box('ftyp', join(ascii('avis'), new Uint8Array(4), ascii('msf1avis'))),
    box('moov', box('trak', box('mdia', box('minf', box('stbl', box('stsd', join(new Uint8Array(8), box('av01', sequence, true)))))))))
  expect(inspectPdfBrowserImageBytes(data, 'avif')).toEqual({ width: 96, height: 48 })
})

test('rejects malformed boxes, absent spatial properties and untrusted format claims', () => {
  const malformed = avif([2, 1]); new DataView(malformed.buffer).setUint32(0, malformed.length + 1)
  expect(() => inspectPdfBrowserImageBytes(malformed, 'avif')).toThrow(TypeError)
  expect(() => inspectPdfBrowserImageBytes(avif(), 'avif')).toThrow(TypeError)
  expect(() => inspectPdfBrowserImageBytes(gif(), 'webp')).toThrow(TypeError)
  expect(() => inspectPdfBrowserImageBytes(webp().subarray(0, 24), 'webp')).toThrow(TypeError)
  expect(() => inspectPdfBrowserImageBytes(bmp().subarray(0, 26), 'bmp')).toThrow(TypeError)
})

test('dimension bombs are rejected before a browser decoder is allocated', async () => {
  const decode = vi.fn(); vi.stubGlobal('createImageBitmap', decode)
  await expect(preparePdfNativeImage(new Blob([gif(4000, 4000)]), 'gif', DEFAULT_WASM_TASK_BUDGET,
    createPdfImagePreparationMetrics())).rejects.toThrow(RangeError)
  expect(decode).not.toHaveBeenCalled()
  expect(() => inspectPdfBrowserImageBytes(avif([PDF_IMAGE_MAX_PIXELS, 1]), 'avif')).toThrow(RangeError)
})

function browserFixture(output = new Blob(['normalized PNG fixture'], { type: 'image/png' }), dimensions = { width: 2, height: 1 }) {
  const bitmap = { ...dimensions, close: vi.fn() }, draw = vi.fn(), encode = vi.fn().mockResolvedValue(output)
  const canvases: Array<{ width: number; height: number }> = []
  const decode = vi.fn().mockResolvedValue(bitmap)
  vi.stubGlobal('createImageBitmap', decode)
  vi.stubGlobal('OffscreenCanvas', class {
    width: number
    height: number
    constructor(width: number, height: number) { this.width = width; this.height = height; canvases.push(this) }
    getContext(kind: string) { expect(kind).toBe('2d'); return { drawImage: draw } }
    convertToBlob(options: unknown) { return encode(options) }
  })
  return { bitmap, draw, encode, canvases, decode }
}

test.each(['gif', 'bmp', 'webp', 'avif'] as const)('adapts %s through the default browser decode while retaining the source', async format => {
  const browser = browserFixture(), encoded = { gif: gif(), bmp: bmp(), webp: webp(), avif: avif([2, 1]) }[format]
  const source = new Blob([encoded], { type: `image/${format}` }), metrics = createPdfImagePreparationMetrics()
  const result = await preparePdfNativeImage(source, format, DEFAULT_WASM_TASK_BUDGET, metrics)
  expect(browser.decode).toHaveBeenCalledWith(source)
  expect(browser.draw).toHaveBeenCalledWith(browser.bitmap, 0, 0)
  expect(browser.encode).toHaveBeenCalledWith({ type: 'image/png' })
  expect(result).toMatchObject({ format: 'png', width: 2, height: 1 })
  expect(result.blob).not.toBe(source)
  expect(new Uint8Array(await source.arrayBuffer())).toEqual(encoded)
  expect(metrics).toMatchObject({ browserDecodes: 1, browserDecodeInputBytes: source.size, sourceBufferReads: 1,
    sourceBufferReadBytes: source.size, normalizedImages: 1, normalizedBytes: result.blob.size, decodedPixels: 2, maxLogicalRasterBytes: 16 })
  expect(browser.bitmap.close).toHaveBeenCalledTimes(1)
  expect(browser.canvases).toEqual([{ width: 0, height: 0 }])
})

test.each(['jpeg', 'png'] as const)('existing %s stays in the native decoder', async format => {
  const browser = browserFixture(), source = new Blob(['native codec fixture']), metrics = createPdfImagePreparationMetrics()
  expect(await preparePdfNativeImage(source, format, DEFAULT_WASM_TASK_BUDGET, metrics)).toEqual({ blob: source, format })
  expect(browser.decode).not.toHaveBeenCalled()
  expect(metrics.browserDecodes).toBe(0)
})

test('browser failures and invalid decoded or encoded results release temporary rasters', async () => {
  const browser = browserFixture(new Blob(['bad'], { type: 'image/jpeg' }))
  await expect(preparePdfNativeImage(new Blob([gif()]), 'gif', DEFAULT_WASM_TASK_BUDGET,
    createPdfImagePreparationMetrics())).rejects.toThrow(TypeError)
  expect(browser.bitmap.close).toHaveBeenCalledTimes(1)
  expect(browser.canvases[0]).toEqual({ width: 0, height: 0 })
  const oversized = browserFixture(undefined, { width: 3, height: 1 })
  await expect(preparePdfNativeImage(new Blob([gif()]), 'gif', DEFAULT_WASM_TASK_BUDGET,
    createPdfImagePreparationMetrics())).rejects.toThrow(TypeError)
  expect(oversized.bitmap.close).toHaveBeenCalledTimes(1)
  expect(oversized.encode).not.toHaveBeenCalled()
})

test('PNG adaptation and reduced working budgets remain bounded', async () => {
  const browser = browserFixture(new Blob([new Uint8Array(1024)], { type: 'image/png' }))
  await expect(preparePdfNativeImage(new Blob([gif()]), 'gif', { ...DEFAULT_WASM_TASK_BUDGET, maxInputBytes: 512 },
    createPdfImagePreparationMetrics())).rejects.toThrow(RangeError)
  expect(browser.bitmap.close).toHaveBeenCalledTimes(1)
  const decode = vi.fn(); vi.stubGlobal('createImageBitmap', decode)
  await expect(preparePdfNativeImage(new Blob([gif(16, 16)]), 'gif', { ...DEFAULT_WASM_TASK_BUDGET, maxWorkingBytes: 1024 },
    createPdfImagePreparationMetrics())).rejects.toThrow(RangeError)
  expect(decode).not.toHaveBeenCalled()
})

test('old task metrics remain valid and extra image metrics must contain finite nonnegative counts', () => {
  const base = { elapsedMs: 1, boundary: { inputCopies: 1, inputBytes: 13, outputCopies: 0, outputBytes: 0,
    rustBufferClones: 0, controlDtoConversions: 3, jsonConversions: 0 },
    transport: { inputTransfers: 0, inputBytes: 0, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 1 } }
  expect(isWasmTaskMetrics(base)).toBe(true)
  expect(isWasmTaskMetrics({ ...base, imagePreparation: createPdfImagePreparationMetrics() })).toBe(true)
  expect(isWasmTaskMetrics({ ...base, imagePreparation: { ...createPdfImagePreparationMetrics(), nativeBufferReadBytes: -1 } })).toBe(false)
  expect(isWasmTaskMetrics({ ...base, imagePreparation: { ...createPdfImagePreparationMetrics(), decodedPixels: NaN } })).toBe(false)
})
