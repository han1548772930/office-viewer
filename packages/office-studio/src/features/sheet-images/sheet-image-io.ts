import type { SheetImageResource } from '../../domain/sheet-images.ts'
import { normalizeSheetImageResource, SHEET_IMAGE_MAX_BATCH_BYTES, SHEET_IMAGE_MAX_FILE_BYTES, SHEET_IMAGE_MAX_PIXELS } from './sheet-image-model.ts'

import { decodeSheetImageDataUrl, inspectSheetImageBytes } from './sheet-image-bytes.ts'
export { inspectSheetImageBytes, decodeSheetImageDataUrl, type SheetImageHeader } from './sheet-image-bytes.ts'

function abortError(): DOMException { return new DOMException('图片读取已取消。', 'AbortError') }
function assertLive(signal?: AbortSignal, current?: () => boolean): void {
  if (signal?.aborted || current && !current()) throw abortError()
}
export class SheetImageLoadError extends Error {
  readonly code: 'NETWORK' | 'DECODE' | 'TIMEOUT';
  constructor(code: 'NETWORK' | 'DECODE' | 'TIMEOUT', message: string) { super(message);
    this.code = code;
     this.name = 'SheetImageLoadError' }
}
function readImageFile(file: Blob, signal?: AbortSignal): Promise<ArrayBuffer> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    const dispose = () => { reader.onload = null; reader.onerror = null; reader.onabort = null; signal?.removeEventListener('abort', cancel) }
    const cancel = () => { reader.abort(); dispose(); reject(abortError()) }
    reader.onload = () => { const value = reader.result; dispose(); value instanceof ArrayBuffer ? resolve(value) : reject(new TypeError('无法读取图片数据。')) }
    reader.onerror = () => { const error = reader.error; dispose(); reject(error ?? new Error('图片读取失败。')) }
    reader.onabort = () => { dispose(); reject(abortError()) }
    signal?.addEventListener('abort', cancel, { once: true })
    if (signal?.aborted) { cancel(); return }
    reader.readAsArrayBuffer(file)
  })
}
function imageDataUrl(bytes: Uint8Array, mimeType: string): string {
  const chunks: string[] = []
  for (let offset = 0; offset < bytes.length; offset += 32_768) chunks.push(String.fromCharCode(...bytes.subarray(offset, offset + 32_768)))
  return `data:${mimeType};base64,${btoa(chunks.join(''))}`
}
export function decodeSheetImageSource(source: string, signal?: AbortSignal): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const image = new Image(), remote = /^https?:/i.test(source)
    const dispose = () => { image.onload = null; image.onerror = null; signal?.removeEventListener('abort', cancel) }
    const cancel = () => { dispose(); image.src = ''; reject(abortError()) }
    image.onload = () => {
      dispose()
      if (!image.naturalWidth || !image.naturalHeight || image.naturalWidth * image.naturalHeight > SHEET_IMAGE_MAX_PIXELS) {
        image.src = ''; reject(new RangeError('图片解码失败或超过内存预算。')); return
      }
      resolve(image)
    }
    image.onerror = () => { dispose(); image.src = ''; reject(new SheetImageLoadError('DECODE', '图片无法解码或读取。')) }
    if (remote) image.crossOrigin = 'anonymous'
    signal?.addEventListener('abort', cancel, { once: true })
    if (signal?.aborted) { cancel(); return }
    image.src = source
  })
}
export async function prepareSheetImageFiles(files: readonly File[], options: {
  signal?: AbortSignal; current?: () => boolean; progress?: (completed: number, total: number) => void
} = {}): Promise<SheetImageResource[]> {
  if (files.length > 1000) throw new RangeError('一次最多插入 1000 张图片。')
  if (files.some(file => !(file instanceof File) || file.size <= 0 || file.size > SHEET_IMAGE_MAX_FILE_BYTES)) throw new RangeError('请选择非空且不超过 8 MiB 的图片。')
  if (files.reduce((sum, file) => sum + file.size, 0) > SHEET_IMAGE_MAX_BATCH_BYTES) throw new RangeError('本次图片总大小超过 32 MiB。')
  const resources: SheetImageResource[] = []
  for (const file of files) {
    assertLive(options.signal, options.current)
    const bytes = new Uint8Array(await readImageFile(file, options.signal)), header = inspectSheetImageBytes(bytes)
    assertLive(options.signal, options.current)
    const source = imageDataUrl(bytes, header.mimeType), decoded = await decodeSheetImageSource(source, options.signal)
    try {
      assertLive(options.signal, options.current)
      resources.push(normalizeSheetImageResource({ id: crypto.randomUUID(), name: file.name, source, byteLength: file.size,
        ...header, width: header.mimeType === 'image/svg+xml' ? header.width : decoded.naturalWidth,
        height: header.mimeType === 'image/svg+xml' ? header.height : decoded.naturalHeight }))
    } finally { decoded.src = '' }
    options.progress?.(resources.length, files.length)
  }
  return resources
}

/** Transport and encoded-header validation. The caller owns the one browser decode and its budget. */
export async function readSheetImageUrl(source: string, options: { signal?: AbortSignal; name?: string; current?: () => boolean } = {}): Promise<SheetImageResource> {
  assertLive(options.signal, options.current)
  if (!/^(?:https?:\/\/|data:image\/(?:png|jpeg|jpg|gif|bmp|webp|svg\+xml);base64,)/i.test(source)) throw new TypeError('图片来源无效。')
  if (/^data:/i.test(source)) {
    const actual = decodeSheetImageDataUrl(source)
    return { id: crypto.randomUUID(), name: options.name ?? 'image', source, ...actual.header, byteLength: actual.bytes.byteLength }
  }
  let response: Response
  try { response = await fetch(source, { signal: options.signal, mode: 'cors', credentials: 'omit' }) }
  catch (reason) { assertLive(options.signal, options.current); throw new SheetImageLoadError('NETWORK', reason instanceof Error ? `图片下载失败：${reason.message}` : '图片下载失败。') }
  if (!response.ok) { await response.body?.cancel(); throw new SheetImageLoadError('NETWORK', `图片下载失败（HTTP ${response.status}）。`) }
  const declared = response.headers.get('content-length')
  if (declared && /^\d+$/.test(declared) && Number(declared) > SHEET_IMAGE_MAX_FILE_BYTES) {
    await response.body?.cancel(); throw new RangeError('图片超过 8 MiB 限制。')
  }
  const reader = response.body?.getReader(), chunks: Uint8Array[] = []
  let length = 0
  if (!reader) throw new SheetImageLoadError('NETWORK', '无法读取图片响应。')
  try {
    for (;;) {
      const part = await reader.read()
      assertLive(options.signal, options.current)
      if (part.done) break
      length += part.value.byteLength
      if (length > SHEET_IMAGE_MAX_FILE_BYTES) throw new RangeError('图片超过 8 MiB 限制。')
      chunks.push(part.value)
    }
  } finally {
    // Cancelling an already aborted response may reject; it must not replace the task's original error.
    await reader.cancel().catch(() => undefined); reader.releaseLock()
  }
  assertLive(options.signal, options.current)
  const bytes = new Uint8Array(length)
  let offset = 0
  for (const chunk of chunks) { bytes.set(chunk, offset); offset += chunk.byteLength }
  const header = inspectSheetImageBytes(bytes)
  return { id: crypto.randomUUID(), name: options.name ?? 'image', source: imageDataUrl(bytes, header.mimeType), ...header, byteLength: length }
}

/** Programmatic insertion embeds fetched bytes and verifies that the browser can decode them. */
export async function prepareSheetImageUrl(source: string, options: { signal?: AbortSignal; name?: string; current?: () => boolean } = {}): Promise<SheetImageResource> {
  const resource = await readSheetImageUrl(source, options), decoded = await decodeSheetImageSource(resource.source, options.signal)
  try {
    assertLive(options.signal, options.current)
    if (resource.mimeType !== 'image/svg+xml' && (decoded.naturalWidth !== resource.width || decoded.naturalHeight !== resource.height)) throw new TypeError('图片解码尺寸与编码内容不一致。')
    return resource
  } finally { decoded.src = '' }
}

/** Prepared bytes remain serializable. No image, object URL, or bitmap lifetime is hidden in this result. */
export async function readSheetImageResources(resources: readonly SheetImageResource[], options: {
  signal?: AbortSignal; current?: () => boolean
} = {}): Promise<SheetImageResource[]> {
  if (resources.length > 1000) throw new RangeError('一次最多准备 1000 张图片。')
  const result: SheetImageResource[] = [], fetched = new Map<string, SheetImageResource>()
  let totalBytes = 0
  for (const value of resources) {
    assertLive(options.signal, options.current)
    const linked = value.metadata?.formulaLinkedImage === true || /^https?:/i.test(value.source)
    let resource: SheetImageResource
    if (linked) {
      let actual = fetched.get(value.source)
      if (!actual) {
        actual = await readSheetImageUrl(value.source, { ...options, name: value.name }); fetched.set(value.source, actual)
        totalBytes += actual.byteLength
      }
      resource = { ...value, ...actual, id: value.id, name: value.name, metadata: value.metadata }
    } else { resource = normalizeSheetImageResource(value); totalBytes += resource.byteLength }
    if (totalBytes > SHEET_IMAGE_MAX_BATCH_BYTES) throw new RangeError('本次图片总大小超过 32 MiB。')
    assertLive(options.signal, options.current); result.push(resource)
  }
  return result
}

export async function prepareSheetImageResources(resources: readonly SheetImageResource[], options: {
  signal?: AbortSignal; current?: () => boolean
} = {}): Promise<SheetImageResource[]> {
  const result = await readSheetImageResources(resources, options), validated = new Set<string>()
  for (let index = 0; index < result.length; index++) {
    const resource = result[index]!, original = resources[index]!
    if (!/^https?:/i.test(original.source) && original.metadata?.formulaLinkedImage !== true) continue
    if (validated.has(resource.source)) continue
    const decoded = await decodeSheetImageSource(resource.source, options.signal)
    try {
      assertLive(options.signal, options.current)
      if (resource.mimeType !== 'image/svg+xml' && (decoded.naturalWidth !== resource.width || decoded.naturalHeight !== resource.height)) throw new TypeError('图片解码尺寸与编码内容不一致。')
      validated.add(resource.source)
    } finally { decoded.src = '' }
  }
  return result
}
