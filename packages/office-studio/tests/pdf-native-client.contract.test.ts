import { afterEach, describe, expect, it, vi } from 'vitest'
import { createNativePdfWorkerFactory, disposeNativePdfWorkerFactory, runNativePdf } from '../src/features/pdf/pdf-native-client.ts'
import type { NativePdfTaskOptions } from '../src/features/pdf/pdf-native-client.ts'
import { normalizeContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import type { WasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

// Unified-validation drafts: controlled transport replies exercise ownership,
// cancellation and bounded retention without executing the native PDF kernel.
const factories = new Set<() => Worker>(), activeTasks = new Set<AbortController>()
afterEach(() => {
  for (const controller of activeTasks) controller.abort()
  activeTasks.clear()
  for (const factory of factories) disposeNativePdfWorkerFactory(factory)
  factories.clear()
  vi.useRealTimers(); vi.unstubAllGlobals()
})

const object = { ...normalizeContentObject({ kind: 'paragraph', bounds: [0, 0, 1, 1],
  body: { kind: 'paragraph', blocks: [{ id: 'record', text: 'Retained input' }] } }), id: 'object', basisRotation: 0 as const }
const request = { type: 'contentLayout' as const, source: null, input: { object, width: 200, height: 80 } }
const records = [{ id: 'record', bounds: [0, 0, 1, 1] }]
const metrics = { elapsedMs: 1,
  boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0, rustBufferClones: 0, controlDtoConversions: 1, jsonConversions: 0 },
  transport: { inputTransfers: 0, inputBytes: 0, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 1 } }
interface Posted { context: WasmTaskControl; moduleUrl: string }
interface Transport {
  onmessage: ((event: MessageEvent<unknown>) => void) | null
  onerror: ((event: ErrorEvent) => void) | null
  onmessageerror: ((event: MessageEvent<unknown>) => void) | null
  postMessage(message: Posted): void
  terminate: ReturnType<typeof vi.fn>
}
interface Delivery { worker: Transport; message: Posted }

function harness(marked = true, postError?: Error) {
  const workers: Transport[] = [], deliveries: Delivery[] = [], waiters = new Map<number, (value: Delivery) => void>()
  const create = vi.fn(() => {
    const worker: Transport = {
      onmessage: null, onerror: null, onmessageerror: null, terminate: vi.fn(),
      postMessage(message) {
        const value = { worker, message }, index = deliveries.push(value) - 1
        waiters.get(index)?.(value); waiters.delete(index)
        if (postError) throw postError
      },
    }
    workers.push(worker)
    return worker as unknown as Worker
  })
  if (marked) createNativePdfWorkerFactory(create)
  factories.add(create)
  const sent = (index = 0) => deliveries[index] ? Promise.resolve(deliveries[index]!)
    : new Promise<Delivery>(resolve => waiters.set(index, resolve))
  const reply = (delivery: Delivery, patch: Record<string, unknown> = {}) => delivery.worker.onmessage?.({
    data: { context: delivery.message.context, records, metrics, reusable: true, ...patch },
  } as MessageEvent<unknown>)
  return { create, workers, deliveries, sent, reply }
}

function task(h: ReturnType<typeof harness>, unitId = 'pdf', revision = 4, options: Omit<NativePdfTaskOptions, 'signal'> = {}) {
  const controller = new AbortController()
  activeTasks.add(controller)
  const result = runNativePdf(h.create, unitId, revision, request, { ...options, signal: controller.signal })
  void result.then(() => activeTasks.delete(controller), () => activeTasks.delete(controller))
  return { result, controller }
}

describe('PDF native Worker bounded transport reuse', () => {
  it('reuses one explicitly registered transport after a valid handshake and gives each revision a new request identity', async () => {
    const h = harness(), onMetrics = vi.fn()
    const first = task(h, 'pdf', 4, { onMetrics }), a = await h.sent()
    h.reply(a); expect(await first.result).toEqual(records)
    expect(a.worker.terminate).not.toHaveBeenCalled()
    expect(a.worker.onmessage).toBeNull()
    const second = task(h, 'pdf', 5, { onMetrics }), b = await h.sent(1)
    expect(b.worker).toBe(a.worker)
    expect(h.create).toHaveBeenCalledTimes(1)
    expect(b.message.context.requestId).not.toBe(a.message.context.requestId)
    expect([a.message.context.baseRevision, b.message.context.baseRevision]).toEqual([4, 5])
    h.reply(b); expect(await second.result).toEqual(records)
    expect(onMetrics).toHaveBeenCalledTimes(2)
    disposeNativePdfWorkerFactory(h.create)
    expect(a.worker.terminate).toHaveBeenCalledTimes(1)
    expect([a.worker.onmessage, a.worker.onerror, a.worker.onmessageerror]).toEqual([null, null, null])
  })

  it.each([undefined, false, null, 'true', 1, {}])('does not retain a registered Worker without reusable:true (%j)', async reusable => {
    const h = harness(), first = task(h), a = await h.sent()
    h.reply(a, { reusable }); expect(await first.result).toEqual(records)
    expect(a.worker.terminate).toHaveBeenCalledTimes(1)
    const second = task(h), b = await h.sent(1)
    expect(b.worker).not.toBe(a.worker)
    h.reply(b, { reusable }); await second.result
    expect(h.create).toHaveBeenCalledTimes(2)
    expect(b.worker.terminate).toHaveBeenCalledTimes(1)
  })

  it('preserves the one-task contract of an unregistered custom Worker even if it sends a reusable handshake', async () => {
    const h = harness(false), first = task(h), a = await h.sent()
    h.reply(a); await first.result
    const second = task(h), b = await h.sent(1)
    h.reply(b); await second.result
    expect(h.create).toHaveBeenCalledTimes(2)
    for (const worker of h.workers) expect(worker.terminate).toHaveBeenCalledTimes(1)
  })

  it('does not reuse a marked stable factory across document identities', async () => {
    const h = harness(), first = task(h, 'document-a'), a = await h.sent()
    h.reply(a); await first.result
    const second = task(h, 'document-b'), b = await h.sent(1)
    expect(a.worker.terminate).toHaveBeenCalledTimes(1)
    expect(b.worker).not.toBe(a.worker)
    expect([a.message.context.unitId, b.message.context.unitId]).toEqual(['document-a', 'document-b'])
    h.reply(b); await second.result
    expect(h.create).toHaveBeenCalledTimes(2)
  })

  it('retains at most one idle transport globally when document factories alternate', async () => {
    const a = harness(), b = harness(), first = task(a, 'document-a'), one = await a.sent()
    a.reply(one); await first.result
    const second = task(b, 'document-b'), two = await b.sent()
    expect(one.worker.terminate).toHaveBeenCalledTimes(1)
    b.reply(two); await second.result
    expect(two.worker.terminate).not.toHaveBeenCalled()
    const third = task(a, 'document-a'), three = await a.sent(1)
    expect(two.worker.terminate).toHaveBeenCalledTimes(1)
    expect(three.worker).not.toBe(one.worker)
    a.reply(three); await third.result
    expect([a.create.mock.calls.length, b.create.mock.calls.length]).toEqual([2, 1])
  })

  it('discards an idle transport when the resolved native module URL changes', async () => {
    vi.stubGlobal('location', { href: 'https://first.example/editor/' })
    const h = harness(), first = task(h), a = await h.sent()
    h.reply(a); await first.result
    vi.stubGlobal('location', { href: 'https://second.example/editor/' })
    const second = task(h), b = await h.sent(1)
    expect(b.message.moduleUrl).not.toBe(a.message.moduleUrl)
    expect(b.worker).not.toBe(a.worker)
    expect(a.worker.terminate).toHaveBeenCalledTimes(1)
    h.reply(b); await second.result
  })

  it('expires the idle lease and creates a fresh transport for a later request', async () => {
    vi.useFakeTimers()
    const h = harness(), first = task(h), a = await h.sent()
    h.reply(a); await first.result
    await vi.advanceTimersByTimeAsync(29_999)
    expect(a.worker.terminate).not.toHaveBeenCalled()
    await vi.advanceTimersByTimeAsync(1)
    expect(a.worker.terminate).toHaveBeenCalledTimes(1)
    const second = task(h), b = await h.sent(1)
    expect(b.worker).not.toBe(a.worker)
    h.reply(b); await second.result
  })

  it.each(['error', 'messageerror'] as const)('discards an idle transport after %s', async failure => {
    const h = harness(), first = task(h), a = await h.sent()
    h.reply(a); await first.result
    if (failure === 'error') a.worker.onerror?.({ message: 'Idle worker failed' } as ErrorEvent)
    else a.worker.onmessageerror?.({ data: undefined } as MessageEvent<unknown>)
    expect(a.worker.terminate).toHaveBeenCalledTimes(1)
    const second = task(h), b = await h.sent(1)
    expect(b.worker).not.toBe(a.worker)
    h.reply(b); await second.result
  })

  it.each(['error', 'messageerror', 'native-error', 'stale-context', 'invalid-metrics'] as const)
  ('releases a reused transport after %s and accepts a later fresh request', async failure => {
    const h = harness(), first = task(h), a = await h.sent()
    h.reply(a); await first.result
    const second = task(h), b = await h.sent(1)
    expect(b.worker).toBe(a.worker)
    const rejected = expect(second.result).rejects.toMatchObject({ code: failure === 'native-error' ? 'PDF_FAILED'
      : failure === 'error' || failure === 'messageerror' ? 'PDF_WORKER_FAILED' : 'WASM_PROTOCOL_MISMATCH' })
    if (failure === 'error') b.worker.onerror?.({ message: 'Active worker failed' } as ErrorEvent)
    else if (failure === 'messageerror') b.worker.onmessageerror?.({ data: undefined } as MessageEvent<unknown>)
    else if (failure === 'native-error') h.reply(b, { error: { code: 'PDF_FAILED', message: 'Native parsing failed' } })
    else if (failure === 'stale-context') h.reply(b, { context: a.message.context })
    else h.reply(b, { metrics: undefined })
    await rejected
    expect(b.worker.terminate).toHaveBeenCalledTimes(1)
    expect([b.worker.onmessage, b.worker.onerror, b.worker.onmessageerror]).toEqual([null, null, null])
    const third = task(h), c = await h.sent(2)
    expect(c.worker).not.toBe(b.worker)
    h.reply(c); await third.result
    expect(h.create).toHaveBeenCalledTimes(2)
  })

  it('releases a reused active transport on abort and rejects its late successful reply', async () => {
    const h = harness(), first = task(h), a = await h.sent()
    h.reply(a); await first.result
    const second = task(h), b = await h.sent(1), late = b.worker.onmessage!
    const rejected = expect(second.result).rejects.toMatchObject({ name: 'AbortError' })
    second.controller.abort(); await rejected
    late({ data: { context: b.message.context, records, metrics, reusable: true } } as MessageEvent<unknown>)
    expect(b.worker.terminate).toHaveBeenCalledTimes(1)
    const third = task(h), c = await h.sent(2)
    expect(c.worker).not.toBe(b.worker)
    h.reply(c); await third.result
  })

  it('terminates an active transport at its deadline and frees the admission slot', async () => {
    vi.useFakeTimers()
    const h = harness(), first = task(h), a = await h.sent()
    const rejected = expect(first.result).rejects.toMatchObject({ code: 'PDF_TIMEOUT' })
    await vi.advanceTimersByTimeAsync(60_000); await rejected
    expect(a.worker.terminate).toHaveBeenCalledTimes(1)
    const second = task(h), b = await h.sent(1)
    expect(b.worker).not.toBe(a.worker)
    h.reply(b); await second.result
  })

  it('disposes the idle factory lease and prevents later unregistered reuse', async () => {
    const h = harness(), first = task(h), a = await h.sent()
    h.reply(a); await first.result
    disposeNativePdfWorkerFactory(h.create); disposeNativePdfWorkerFactory(h.create)
    expect(a.worker.terminate).toHaveBeenCalledTimes(1)
    const second = task(h), b = await h.sent(1)
    expect(b.worker).not.toBe(a.worker)
    h.reply(b); await second.result
    expect(b.worker.terminate).toHaveBeenCalledTimes(1)
  })

  it('does not retain a late successful result after its factory is disposed', async () => {
    const h = harness(), current = task(h), a = await h.sent()
    disposeNativePdfWorkerFactory(h.create)
    h.reply(a); expect(await current.result).toEqual(records)
    expect(a.worker.terminate).toHaveBeenCalledTimes(1)
    expect([a.worker.onmessage, a.worker.onerror, a.worker.onmessageerror]).toEqual([null, null, null])
  })

  it('cancels an admitted document task when close aborts its signal and disposes its factory', async () => {
    const h = harness(), current = task(h), a = await h.sent()
    const rejected = expect(current.result).rejects.toMatchObject({ name: 'AbortError' })
    disposeNativePdfWorkerFactory(h.create); current.controller.abort(); await rejected
    expect(a.worker.terminate).toHaveBeenCalledTimes(1)
  })

  it('removes a cancelled queued request without creating its Worker or blocking the next document', async () => {
    const a = harness(), b = harness(), first = task(a, 'document-a'), one = await a.sent()
    const queued = task(b, 'document-b'), rejected = expect(queued.result).rejects.toMatchObject({ name: 'AbortError' })
    queued.controller.abort(); await rejected
    expect(b.create).not.toHaveBeenCalled()
    a.reply(one); await first.result
    const next = task(b, 'document-b'), two = await b.sent()
    b.reply(two); await next.result
    expect(b.create).toHaveBeenCalledTimes(1)
  })

  it('does not create a transport for a signal aborted before admission', async () => {
    const h = harness(), controller = new AbortController()
    controller.abort()
    await expect(runNativePdf(h.create, 'pdf', 4, request, { signal: controller.signal })).rejects.toMatchObject({ name: 'AbortError' })
    expect(h.create).not.toHaveBeenCalled()
  })

  it('terminates a transport after postMessage throws and releases its admission slot', async () => {
    const reason = new Error('Transport could not clone the request'), a = harness(true, reason), failed = task(a)
    await expect(failed.result).rejects.toBe(reason)
    expect(a.workers[0]!.terminate).toHaveBeenCalledTimes(1)
    const b = harness(), next = task(b), sent = await b.sent()
    b.reply(sent); await next.result
  })

  it('does not retain a transport when the metrics callback rejects an otherwise valid reply', async () => {
    const reason = new Error('Metrics observer failed'), h = harness(), current = task(h, 'pdf', 4, { onMetrics: () => { throw reason } })
    const sent = await h.sent(), rejected = expect(current.result).rejects.toBe(reason)
    h.reply(sent); await rejected
    expect(sent.worker.terminate).toHaveBeenCalledTimes(1)
  })

  it('terminates exactly once when the metrics callback cancels its own valid reply', async () => {
    const h = harness()
    const current: ReturnType<typeof task> = task(h, 'pdf', 4, { onMetrics: () => current.controller.abort() })
    const sent = await h.sent(), rejected = expect(current.result).rejects.toMatchObject({ name: 'AbortError' })
    h.reply(sent); await rejected
    expect(sent.worker.terminate).toHaveBeenCalledTimes(1)
    const next = task(h), following = await h.sent(1)
    expect(following.worker).not.toBe(sent.worker)
    h.reply(following); await next.result
  })
})
