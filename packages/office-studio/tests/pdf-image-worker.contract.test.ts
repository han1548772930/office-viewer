// Deferred transport contracts: actual Worker orchestration, a bounded browser
// codec fixture, and a typed WASM fixture; no claim of native codec acceptance.
import { afterEach, expect, test, vi } from 'vitest'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

afterEach(() => { vi.unstubAllGlobals(); vi.resetModules() })
const gif = () => new Blob([new Uint8Array([71, 73, 70, 56, 57, 97, 2, 0, 1, 0, 0, 0, 0])], { type: 'image/gif' })
const png = () => {
  const bytes = new Uint8Array(33); bytes.set([137, 80, 78, 71, 13, 10, 26, 10]); bytes.set([73, 72, 68, 82], 12)
  const view = new DataView(bytes.buffer); view.setUint32(16, 2); view.setUint32(20, 1)
  return new Blob([bytes], { type: 'image/png' })
}
interface Reply { data: Record<string, any>; transfer: Transferable[] }

async function workerFixture(type: 'inspectImage' | 'write', fault?: string): Promise<Reply & { calls: any[]; bitmap: { close: ReturnType<typeof vi.fn> } }> {
  const calls: any[] = [], bitmap = { width: 2, height: 1, close: vi.fn() }
  vi.stubGlobal('pdfImageNativeWasmCalls', calls)
  vi.stubGlobal('pdfImageNativeWasmFault', fault)
  vi.stubGlobal('createImageBitmap', vi.fn().mockResolvedValue(bitmap))
  vi.stubGlobal('OffscreenCanvas', class {
    constructor(public width: number, public height: number) {}
    getContext() { return { drawImage: vi.fn() } }
    convertToBlob() { return Promise.resolve(png()) }
  })
  let complete!: (value: Reply) => void
  const result = new Promise<Reply>(resolve => { complete = resolve })
  const scope = { onmessage: null as ((event: MessageEvent) => void) | null,
    postMessage: (data: Record<string, any>, transfer: Transferable[] = []) => complete({ data, transfer }) }
  vi.stubGlobal('self', scope)
  await import('../src/features/pdf/pdf-native.worker.ts')
  const context = createWasmTaskControl(type === 'inspectImage' ? 'parse' : 'export', 'image-worker', 'pdf-images', 4)
  const moduleUrl = new URL('./fixtures/pdf-image-native-wasm.mjs', import.meta.url).href
  scope.onmessage!({ data: { type, context, moduleUrl,
    ...(type === 'inspectImage' ? { source: gif(), format: 'gif' }
      : { source: null, plan: [{ sourceIndex: null, width: 200, height: 300, rotation: 0 }], images: [{ id: 'image', format: 'gif', blob: gif() }] }) } } as MessageEvent)
  return { ...await result, calls, bitmap }
}

test('browser image inspection uses normalized native bytes and accounts for both Blob reads', async () => {
  const { data, calls, bitmap, transfer } = await workerFixture('inspectImage')
  expect(data.error).toBeUndefined()
  expect(data).toMatchObject({ width: 2, height: 1, metrics: {
    boundary: { inputCopies: 1, inputBytes: 33, outputCopies: 0, outputBytes: 0 },
    imagePreparation: { sourceBufferReads: 1, sourceBufferReadBytes: 13, nativeBufferReads: 1,
      nativeBufferReadBytes: 33, browserDecodes: 1, normalizedImages: 1, normalizedBytes: 33, decodedPixels: 2 },
  } })
  expect(calls[0].format).toBe('png')
  expect(calls[0].bytes.slice(0, 8)).toEqual([137, 80, 78, 71, 13, 10, 26, 10])
  expect(bitmap.close).toHaveBeenCalledTimes(1)
  expect(transfer).toHaveLength(0)
})

test('writer resources use a normalized JPEG/PNG manifest while source media remains outside the native DTO', async () => {
  const { data, calls, transfer } = await workerFixture('write')
  expect(data.error).toBeUndefined()
  expect(calls[0]).toMatchObject({ type: 'write', manifest: [{ id: 'image', format: 'png', offset: 0, length: 33 }] })
  expect(data.metrics.boundary).toMatchObject({ inputCopies: 1, inputBytes: 33, outputCopies: 1, outputBytes: 4 })
  expect(data.metrics.imagePreparation.nativeBufferReadBytes).toBe(33)
  expect(transfer).toEqual([data.bytes.buffer])
})

test.each(['dimensions', 'input'])('rejects a native %s mismatch after browser preparation', async fault => {
  const { data, bitmap } = await workerFixture('inspectImage', fault)
  expect(data.error).toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
  expect(bitmap.close).toHaveBeenCalledTimes(1)
})
