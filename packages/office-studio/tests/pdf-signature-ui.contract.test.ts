// Deferred ownership contracts with the real native client and isolated document history.
import { effectScope, nextTick, ref } from 'vue'
import { expect, test, vi } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { PDF_COMMANDS, pdfUnitsFor } from '../src/api/pdf-facade.ts'
import { usePdfSignature } from '../src/components/pdf/use-pdf-signature.ts'
import { createPdfRasterQueue } from '../src/components/pdf/pdf-raster-queue.ts'
import type { NativePdfRequest } from '../src/features/pdf/pdf-native-client.ts'
import type { WasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

type Request = NativePdfRequest & { context: WasmTaskControl }
interface Pending {
  request: Request
  worker: { onmessage: ((event: MessageEvent) => void) | null; terminated: number }
}
const metrics = { elapsedMs: 1, boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
  rustBufferClones: 0, controlDtoConversions: 3, jsonConversions: 0 }, transport: { inputTransfers: 0, inputBytes: 0,
  outputTransfers: 0, outputBytes: 0, structuredResultMessages: 1 } }

function fixture(cleanup: (callback: () => void) => void) {
  const studio = new OfficeStudio({ currentUserId: 'signature-owner' }), units = pdfUnitsFor(studio)
  const pdf = units.create({ width: 240, height: 320, rotation: 0 }), page = ref(pdf.getPages()[0]!)
  const revision = ref(pdf.getRevision()), editable = ref(true), visible = ref(true), selected = vi.fn(), restored = vi.fn()
  const stop = pdf.subscribe(() => { revision.value = pdf.getRevision() })
  const scope = effectScope(), queue = createPdfRasterQueue(), pending: Pending[] = [], waiting: ((value: Pending) => void)[] = []
  const workerSpy = vi.spyOn(studio, 'createAuxiliaryWorker').mockImplementation(() => {
    const worker = { onmessage: null as ((event: MessageEvent) => void) | null, onerror: null, onmessageerror: null, terminated: 0,
      postMessage(request: Request) { const value = { request, worker }, next = waiting.shift(); if (next) next(value); else pending.push(value) },
      terminate() { worker.terminated++ } }
    return worker as unknown as Worker
  })
  const signature = scope.run(() => usePdfSignature({ pdf: () => pdf, studio: () => studio, page: () => page.value, revision, editable,
    visible: () => visible.value, queue, select: selected, captureFocus: action => () => { restored(); action?.() } }))!
  cleanup(() => { scope.stop(); stop.dispose(); studio.dispose(); workerSpy.mockRestore() })
  return { studio, units, pdf, page, revision, editable, visible, scope, signature, selected, restored,
    source: new Blob([new Uint8Array([71, 73, 70, 56, 57, 97])], { type: 'application/octet-stream' }),
    next: () => new Promise<Pending>(resolve => { const value = pending.shift(); if (value) resolve(value); else waiting.push(resolve) }),
    reply: (value: Pending) => value.worker.onmessage?.({ data: { context: value.request.context, metrics, width: 160, height: 60 } } as MessageEvent),
  }
}

test('image preview is read-only and final signature reuses the image command, original asset and one history item', async context => {
  const f = fixture(context.onTestFinished), initial = f.pdf.getRevision()
  expect(f.signature.open([.5, .5])).toBe(true)
  const preview = f.signature.inspectImage(f.source, new AbortController().signal), inspection = await f.next()
  expect(inspection.request).toMatchObject({ type: 'inspectImage', format: 'gif', context: { unitId: f.pdf.getId(), baseRevision: initial } })
  expect(inspection.request.source).toBe(f.source)
  f.reply(inspection)
  expect(await preview).toEqual({ width: 160, height: 60 })
  expect(f.pdf.getRevision()).toBe(initial)
  expect(f.pdf.canUndo()).toBe(false)
  expect(f.pdf.save().imageAssets ?? []).toHaveLength(0)
  const submitted = f.signature.submit({ file: f.source, method: 'image', width: 160, height: 60 }), native = await f.next()
  f.reply(native); await submitted; await nextTick()
  expect(f.pdf.getRevision()).toBe(initial + 1)
  expect(f.signature.request.value).toBeUndefined()
  expect(f.pdf.save().imageAssets?.[0]).toMatchObject({ format: 'gif', blob: f.source })
  expect(f.pdf.getContentObjects(f.page.value.id)[0]?.image?.visualSignature).toBe('image')
  f.signature.closed()
  expect(f.selected).toHaveBeenCalledTimes(1)
  expect(f.restored).toHaveBeenCalledTimes(1)
  expect(f.pdf.undo()).toBe(true)
  expect(f.pdf.getContentObjects(f.page.value.id)).toHaveLength(0)
  expect(f.pdf.canUndo()).toBe(false)
  expect(f.pdf.redo()).toBe(true)
  expect(f.pdf.save().imageAssets?.[0]?.blob).toBe(f.source)
  expect(inspection.worker.terminated).toBe(1); expect(native.worker.terminated).toBe(1)
})

test.each(['cancel', 'hide', 'permission', 'page', 'revision', 'user', 'lock', 'dispose'] as const)('pending signature inspection cannot publish or restore focus after %s', async (change, context) => {
  const f = fixture(context.onTestFinished)
  expect(f.signature.open([.5, .5])).toBe(true)
  const inspected = f.signature.inspectImage(f.source, new AbortController().signal), rejected = expect(inspected).rejects.toMatchObject({ name: 'AbortError' })
  const pending = await f.next(), late = pending.worker.onmessage!
  if (change === 'cancel') f.signature.close(false)
  else if (change === 'hide') f.visible.value = false
  else if (change === 'permission') f.editable.value = false
  else if (change === 'page') f.page.value = { ...f.page.value, id: 'other-page' }
  else if (change === 'revision') f.pdf.insertPage(1)
  else if (change === 'user') Object.defineProperty(f.studio, 'currentUserId', { configurable: true, value: 'other-signature-owner' })
  else if (change === 'lock') {
    const lock = f.studio.acquireCommandLock([PDF_COMMANDS.addVisualSignature], { id: 'signature-lock', message: 'Locked' }, { unitId: f.pdf.getId() })
    context.onTestFinished(() => lock.dispose())
  } else f.scope.stop()
  await nextTick()
  late({ data: { context: pending.request.context, metrics, width: 160, height: 60 } } as MessageEvent)
  await rejected
  f.signature.closed()
  expect(f.signature.request.value).toBeUndefined()
  expect(f.pdf.save().imageAssets ?? []).toHaveLength(0)
  expect(f.pdf.getContentObjects(f.pdf.getPages()[0]!.id)).toHaveLength(0)
  expect(f.selected).not.toHaveBeenCalled(); expect(f.restored).not.toHaveBeenCalled()
  expect(pending.worker.terminated).toBe(1)
})

test('external preview cancellation permits retry without resetting the signature dialog or history', async context => {
  const f = fixture(context.onTestFinished), controller = new AbortController()
  f.signature.open([.5, .5])
  const cancelled = f.signature.inspectImage(f.source, controller.signal), rejected = expect(cancelled).rejects.toMatchObject({ name: 'AbortError' })
  const first = await f.next(); controller.abort(); await rejected
  expect(first.worker.terminated).toBe(1)
  expect(f.signature.request.value).toBeDefined()
  const retry = f.signature.inspectImage(f.source, new AbortController().signal), second = await f.next()
  f.reply(second)
  expect(await retry).toEqual({ width: 160, height: 60 })
  expect(f.pdf.canUndo()).toBe(false)
})
