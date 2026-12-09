import { describe, expect, it } from 'vitest'
import { runNativePdf } from '../src/features/pdf/pdf-native-client.ts'
import { normalizeContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import type { WasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

const object = { ...normalizeContentObject({ kind: 'paragraph', bounds: [0, 0, 1, 1],
  body: { kind: 'paragraph', blocks: [{ id: 'first', text: 'First' }, { id: 'last', text: 'Last' }] } }), id: 'object', basisRotation: 0 as const }
const metrics = { elapsedMs: 1, boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
  rustBufferClones: 0, controlDtoConversions: 3, jsonConversions: 1 },
  transport: { inputTransfers: 0, inputBytes: 0, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 1 } }

function workerHarness() {
  let deliver!: (context: WasmTaskControl) => void
  const sent = new Promise<WasmTaskControl>(resolve => { deliver = resolve })
  const worker = {
    onmessage: null as ((event: MessageEvent) => void) | null,
    onerror: null, onmessageerror: null, terminated: 0,
    postMessage(data: { context: WasmTaskControl }) { deliver(data.context) },
    terminate() { this.terminated++ },
  }
  return { worker, sent, create: () => worker as unknown as Worker,
    reply: (context: WasmTaskControl, records: unknown) => worker.onmessage?.({ data: { context, records, metrics } } as MessageEvent) }
}

describe('PDF content layout Worker boundary', () => {
  it('accepts bounded visible records without binary copies and releases its Worker', async () => {
    const h = workerHarness(), reported: unknown[] = []
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } },
      { onMetrics: value => reported.push(value) })
    const context = await h.sent
    expect(context).toMatchObject({ kind: 'layout', protocolVersion: 2, unitId: 'pdf', baseRevision: 4 })
    const records = [{ id: 'first', bounds: [0, 0, 1, .5], textBounds: [.1, .1, .9, .4], textColor: [1, 0, 0], fill: null }]
    h.reply(context, records)
    expect(await result).toEqual(records)
    expect(reported).toEqual([metrics])
    expect(h.worker.terminated).toBe(1)
    expect(h.worker.onmessage).toBeNull()
  })
  it.each([
    [{ id: 'foreign', bounds: [0, 0, 1, 1] }],
    [{ id: 'first', bounds: [0, 0, 1, .5] }, { id: 'first', bounds: [0, .5, 1, 1] }],
    [{ id: 'first', bounds: [0, 0, Infinity, 1] }],
    [{ id: 'first', bounds: [0, .5, 1, .4] }],
    [{ id: 'first', bounds: [0, 0, 1, .5], textBounds: [0, .1, 1, .8] }],
    [{ id: 'first', bounds: [0, 0, 1, .5], textColor: [1, -1, 0] }],
    [{ id: 'first', bounds: [0, 0, 1, .5], fill: '#fff' }],
  ].map(records => ({ records })))('rejects invalid record layouts and releases the failed task: %j', async ({ records }) => {
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, {})
    const rejected = expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
    h.reply(await h.sent, records)
    await rejected
    expect(h.worker.terminated).toBe(1)
  })
  it('rejects another revision and terminates a cancelled layout', async () => {
    const stale = workerHarness()
    const result = runNativePdf(stale.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, {})
    const rejected = expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
    stale.reply({ ...await stale.sent, baseRevision: 5 }, [])
    await rejected
    const h = workerHarness(), controller = new AbortController()
    const cancelled = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, { signal: controller.signal })
    const aborted = expect(cancelled).rejects.toMatchObject({ name: 'AbortError' })
    await h.sent
    controller.abort()
    await aborted
    expect(h.worker.terminated).toBe(1)
  })
})
