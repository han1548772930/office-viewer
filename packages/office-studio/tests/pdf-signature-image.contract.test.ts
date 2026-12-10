// Deferred drafts: synthetic headers test the native boundary, not codec acceptance.
import { afterEach, expect, test, vi } from 'vitest'
import { decodePdfSignatureImagePreview, inspectPdfSignatureImage, PDF_SIGNATURE_MAX_FILE_BYTES } from '../src/features/pdf/pdf-signature-image.ts'

afterEach(() => { vi.unstubAllGlobals(); vi.restoreAllMocks() })
const headers = [
  ['jpeg', [255, 216]], ['png', [137, 80, 78, 71, 13, 10, 26, 10]], ['gif', [71, 73, 70, 56, 57, 97]],
  ['bmp', [66, 77]], ['webp', [82, 73, 70, 70, 20, 0, 0, 0, 87, 69, 66, 80]],
  ['avif', [0, 0, 0, 24, 102, 116, 121, 112, 97, 118, 105, 102, 0, 0, 0, 0, 97, 118, 105, 102, 109, 105, 102, 49]],
] as const

test.each(headers)('signature %s uses encoded content and the original Blob in the native inspector', async (format, header) => {
  const file = new Blob([new Uint8Array(header), new Uint8Array(1024)], { type: 'application/octet-stream' })
  const slice = vi.spyOn(file, 'slice'), whole = vi.spyOn(file, 'arrayBuffer')
  const signal = new AbortController().signal, inspect = vi.fn().mockResolvedValue({ width: 160, height: 60 })
  expect(await inspectPdfSignatureImage(file, inspect, signal)).toEqual({ width: 160, height: 60 })
  expect(slice).toHaveBeenCalledExactlyOnceWith(0, 256)
  expect(whole).not.toHaveBeenCalled()
  expect(inspect).toHaveBeenCalledExactlyOnceWith(file, format, signal)
})

test('signature source budget rejects empty, over-8-MiB and unrecognized inputs before Worker inspection', async () => {
  const inspect = vi.fn(), signal = new AbortController().signal
  for (const file of [new Blob(), new Blob([new Uint8Array(PDF_SIGNATURE_MAX_FILE_BYTES + 1)])]) {
    await expect(inspectPdfSignatureImage(file, inspect, signal)).rejects.toThrow(RangeError)
  }
  await expect(inspectPdfSignatureImage(new Blob(['wrong image']), inspect, signal)).rejects.toThrow(TypeError)
  expect(inspect).not.toHaveBeenCalled()
})

test.each([{ width: 4000, height: 4000 }, { width: 16_385, height: 1 }, { width: 0, height: 60 },
  { width: 160.5, height: 60 }])('signature inspection rejects invalid native dimensions %j', async dimensions => {
  const file = new Blob([new Uint8Array(headers[1][1])])
  await expect(inspectPdfSignatureImage(file, vi.fn().mockResolvedValue(dimensions), new AbortController().signal)).rejects.toThrow()
})

test('cancellation before and during inspection rejects the result before preview allocation', async () => {
  const source = new Blob([new Uint8Array(headers[1][1])]), early = new AbortController(), inspect = vi.fn()
  early.abort()
  await expect(inspectPdfSignatureImage(source, inspect, early.signal)).rejects.toMatchObject({ name: 'AbortError' })
  expect(inspect).not.toHaveBeenCalled()
  const controller = new AbortController()
  await expect(inspectPdfSignatureImage(source, async () => {
    controller.abort(); return { width: 160, height: 60 }
  }, controller.signal)).rejects.toMatchObject({ name: 'AbortError' })
})

test('preview keeps browser-default decode, accepts axis orientation, and releases a bitmap once', async () => {
  const bitmap = { width: 60, height: 160, close: vi.fn() }, decode = vi.fn().mockResolvedValue(bitmap)
  vi.stubGlobal('createImageBitmap', decode)
  const file = new Blob(['native-inspected source']), signal = new AbortController().signal
  const preview = await decodePdfSignatureImagePreview({} as Document, file, { width: 160, height: 60 }, signal)
  expect(decode).toHaveBeenCalledExactlyOnceWith(file)
  expect(preview).toMatchObject({ image: bitmap, width: 60, height: 160 })
  preview.dispose(); preview.dispose()
  expect(bitmap.close).toHaveBeenCalledTimes(1)
})

test('preview rejects an invalid encoded size before decoding and releases mismatched or cancelled decoded images', async () => {
  const bitmap = { width: 161, height: 60, close: vi.fn() }, decode = vi.fn().mockResolvedValue(bitmap)
  vi.stubGlobal('createImageBitmap', decode)
  const file = new Blob(['native-inspected source']), controller = new AbortController()
  await expect(decodePdfSignatureImagePreview({} as Document, file, { width: 4000, height: 4000 }, controller.signal)).rejects.toThrow(RangeError)
  expect(decode).not.toHaveBeenCalled()
  await expect(decodePdfSignatureImagePreview({} as Document, file, { width: 160, height: 60 }, controller.signal)).rejects.toThrow(TypeError)
  expect(bitmap.close).toHaveBeenCalledTimes(1)
  decode.mockImplementation(async () => { controller.abort(); return bitmap })
  await expect(decodePdfSignatureImagePreview({} as Document, file, { width: 160, height: 60 }, controller.signal)).rejects.toMatchObject({ name: 'AbortError' })
  expect(bitmap.close).toHaveBeenCalledTimes(2)
})

test('HTML fallback cleans the URL and event handlers while retaining only the loaded preview', async () => {
  vi.stubGlobal('createImageBitmap', undefined)
  const create = vi.spyOn(URL, 'createObjectURL').mockReturnValue('blob:signature-preview'), revoke = vi.spyOn(URL, 'revokeObjectURL')
  let source = ''
  const image = { naturalWidth: 160, naturalHeight: 60, onload: null as (() => void) | null, onerror: null as (() => void) | null,
    get src() { return source }, set src(value: string) { source = value; if (value) queueMicrotask(() => image.onload?.()) } }
  const owner = { createElement: (tag: string) => { expect(tag).toBe('img'); return image } } as unknown as Document
  const file = new Blob(['native-inspected source'])
  const preview = await decodePdfSignatureImagePreview(owner, file, { width: 160, height: 60 }, new AbortController().signal)
  expect(create).toHaveBeenCalledExactlyOnceWith(file)
  expect(revoke).toHaveBeenCalledExactlyOnceWith('blob:signature-preview')
  expect(image.onload).toBeNull(); expect(image.onerror).toBeNull()
  expect(source).toBe('blob:signature-preview')
  preview.dispose()
  expect(source).toBe('')
})
