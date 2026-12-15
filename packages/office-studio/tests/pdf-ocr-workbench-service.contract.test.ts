import { expect, it, vi } from 'vitest'
import { createWorkbenchPdfOcr } from '../../../examples/workbench/src/pdf-ocr-service.ts'
import { recognizePdfPage, type PdfOcrSpan } from '../src/features/pdf/pdf-ocr-model.ts'

it('stops awaiting a host which ignores cancellation and discards its late result', async () => {
  const controller = new AbortController()
  let finish!: (spans: readonly PdfOcrSpan[]) => void
  const host = { recognize: vi.fn(() => new Promise<readonly PdfOcrSpan[]>(resolve => { finish = resolve })), dispose: vi.fn() }
  const publish = vi.fn()
  const result = recognizePdfPage(host, new Blob(), controller.signal).then(publish).finally(host.dispose)
  await Promise.resolve()
  controller.abort()
  await expect(result).rejects.toMatchObject({ name: 'AbortError' })
  expect(host.dispose).toHaveBeenCalledTimes(1)
  finish([])
  await expect(recognizePdfPage(host, new Blob(), controller.signal)).rejects.toMatchObject({ name: 'AbortError' })
  expect(host.recognize).toHaveBeenCalledTimes(1)
  expect(publish).not.toHaveBeenCalled()
})

it('isolates cancelled pages, keeps FIFO admission and releases the slot after failed recognition', async () => {
  const transports: Transport[] = []
  class Transport {
    onmessage?: (e: { data: unknown }) => void
    terminate = vi.fn()
    postMessage() { transports.push(this) }
  }
  vi.stubGlobal('Worker', Transport)
  vi.stubGlobal('window', { location: { href: 'https://example.invalid/app/' } })
  const create = (unitId: string) => createWorkbenchPdfOcr({ unitId, languages: ['eng'], dpi: 150 })
  const a = create('first'), b = create('second'), c = create('third'), controller = new AbortController()
  const signal = new AbortController().signal, image = new Blob(['png'])
  try {
    const first = a.recognize(image, controller.signal)
    await Promise.resolve()
    const stale = transports[0]!.onmessage!
    await expect(a.recognize(image, signal)).rejects.toThrow(/already running/)
    const queued = b.recognize(image, signal), waiting = c.recognize(image, signal)
    expect(transports).toHaveLength(1)
    b.dispose()
    await expect(queued).rejects.toMatchObject({ name: 'AbortError' })
    controller.abort()
    await expect(first).rejects.toMatchObject({ name: 'AbortError' })
    expect(transports[0]!.terminate).toHaveBeenCalledTimes(1)
    stale({ data: { spans: [{ text: 'stale' }] } })
    transports[1]!.onmessage!({ data: { error: 'Recognition failed' } })
    await expect(waiting).rejects.toThrow('Recognition failed')
    const retry = a.recognize(image, signal)
    await Promise.resolve()
    transports[2]!.onmessage!({ data: { spans: [] } })
    await expect(retry).resolves.toEqual([])
    expect(transports[1]!.terminate).toHaveBeenCalledTimes(1)
  } finally { a.dispose(); b.dispose(); c.dispose(); vi.unstubAllGlobals() }
})
