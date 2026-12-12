// Unified-validation drafts. Browser coverage exercises both thumbnail surfaces separately.
import { expect, test, vi } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { pdfUnitsFor } from '../src/api/pdf-facade.ts'
import type { WasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

type Request = { context: WasmTaskControl; retainedSourceKey?: string }
const metrics = { elapsedMs: 1, boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
  rustBufferClones: 0, controlDtoConversions: 3, jsonConversions: 0 }, transport: { inputTransfers: 0, inputBytes: 0,
  outputTransfers: 1, outputBytes: 4, structuredResultMessages: 1 } }

class Transport extends EventTarget {
  onmessage: ((event: MessageEvent) => void) | null = null
  onerror = null
  onmessageerror = null
  terminate = vi.fn()
  requests: Request[] = []
  auto = true
  postMessage(value: Request) {
    this.requests.push(value)
    if (this.auto) queueMicrotask(() => this.reply(value))
  }
  reply(request: Request, value = 7) {
    const event = new MessageEvent('message', { data: { context: request.context, bytes: new Uint8Array([value, 2, 3, 255]),
      width: 1, height: 1, metrics, reusable: true } })
    this.dispatchEvent(event)
    this.onmessage?.(event)
  }
}

test('configured URL is snapshotted, reused only by thumbnail requests and released on close', async () => {
  const url = new URL('https://example.test/custom.js'), studio = new OfficeStudio({ pdfEditor: { thumbnailWorkerURL: url } })
  url.pathname = '/different.js'
  const units = pdfUnitsFor(studio), pdf = units.create(), page = pdf.getPageById(pdf.getPages()[0]!.id)!
  const transports: Transport[] = []
  const factory = vi.spyOn(studio, 'createAuxiliaryWorker').mockImplementation(() => {
    const worker = new Transport()
    transports.push(worker)
    return worker as unknown as Worker
  })
  try {
    await page.render({ dpi: 20 })
    expect(factory).toHaveBeenCalledWith('pdfNative', pdf.getId())
    await page.render({ thumbnail: true, dpi: 20 })
    await page.render({ thumbnail: true, dpi: 24 })
    expect(factory).toHaveBeenCalledTimes(2)
    expect(factory.mock.calls[1]![0]).toMatchObject({ kind: 'pdfNative', url: new URL('https://example.test/custom.js'),
      unitId: pdf.getId(), options: { type: 'module', name: 'office-pdf-thumbnail' } })
    expect(transports[0]!.terminate).toHaveBeenCalledOnce()
    expect(transports[1]!.requests).toHaveLength(2)
    expect(transports[1]!.terminate).not.toHaveBeenCalled()
    units.close(pdf.getId())
    expect(transports[1]!.terminate).toHaveBeenCalledOnce()
  } finally { studio.dispose() }
})

test('host Worker keeps host handlers, drains late results and is never terminated by close or disposal', async () => {
  const host = new Transport(), listener = vi.fn()
  host.onmessage = listener
  host.auto = false
  const studio = new OfficeStudio({ pdfEditor: { enabled: false, thumbnailWorkerURL: host as unknown as Worker } })
  const units = pdfUnitsFor(studio), pdf = units.create(), id = pdf.getPages()[0]!.id
  const fallback = new Transport()
  const factory = vi.spyOn(studio, 'createAuxiliaryWorker').mockReturnValue(fallback as unknown as Worker)
  try {
    const abort = new AbortController()
    const pending = pdf.renderPage(id, { thumbnail: true, signal: abort.signal })
    await vi.waitFor(() => expect(host.requests).toHaveLength(1))
    abort.abort()
    await expect(pending).rejects.toThrow()
    await pdf.renderPage(id, { thumbnail: true })
    expect(factory).toHaveBeenCalledWith('pdfNative', pdf.getId())
    host.reply(host.requests[0]!)
    const next = pdf.renderPage(id, { thumbnail: true })
    await vi.waitFor(() => expect(host.requests).toHaveLength(2))
    host.reply(host.requests[0]!, 11)
    host.reply(host.requests[1]!, 19)
    expect((await next).pixels[0]).toBe(19)
    expect(listener).toHaveBeenCalledTimes(3)
    const final = pdf.renderPage(id, { thumbnail: true })
    await vi.waitFor(() => expect(host.requests).toHaveLength(3))
    units.close(pdf.getId())
    await expect(final).rejects.toThrow()
    host.reply(host.requests[2]!)
  } finally { studio.dispose() }
  expect(host.onmessage).toBe(listener)
  expect(host.terminate).not.toHaveBeenCalled()
})
