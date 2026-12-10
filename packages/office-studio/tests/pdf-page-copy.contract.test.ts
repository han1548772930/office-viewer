import { expect, test, vi } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { PDF_COMMANDS, pdfUnitsFor } from '../src/api/pdf-facade.ts'
import { pdfPageCopyCommandParts } from '../src/features/pdf/pdf-page-copy.ts'
import { runNativePdf } from '../src/features/pdf/pdf-native-client.ts'
import type { NativePdfRequest } from '../src/features/pdf/pdf-native-client.ts'
import type { WasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

// Drafts for unified validation. Native graph fidelity is covered separately
// by Rust roundtrip fixtures and browser tests using the production Worker.
type Request = NativePdfRequest & { context: WasmTaskControl }
interface FakePdfWorker {
  onmessage: ((event: MessageEvent) => void) | null
  onerror: null
  onmessageerror: null
  terminated: number
  postMessage(request: Request): void
  terminate(): void
}
interface Entry { worker: FakePdfWorker; request: Request }
const metrics = { elapsedMs: 1, boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
  rustBufferClones: 0, controlDtoConversions: 3, jsonConversions: 0 },
  transport: { inputTransfers: 0, inputBytes: 0, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 1 } }
const bytes = () => new TextEncoder().encode('%PDF-1.7\n%%EOF\n')

function workerHarness() {
  const sent: Entry[] = []
  const waiting: ((entry: Entry) => void)[] = []
  const workers: FakePdfWorker[] = []
  function create(): FakePdfWorker {
    const worker: FakePdfWorker = {
      onmessage: null,
      onerror: null, onmessageerror: null, terminated: 0,
      postMessage(request: Request) {
        const next = waiting.shift(), entry = { worker, request }
        if (next) next(entry)
        else sent.push(entry)
      },
      terminate() { worker.terminated++ },
    }
    workers.push(worker)
    return worker
  }
  return { create: () => create() as unknown as Worker, workers,
    next: () => new Promise<Entry>(resolve => { const entry = sent.shift(); if (entry) resolve(entry); else waiting.push(resolve) }),
    reply: (entry: Entry, data: Record<string, unknown>) => entry.worker.onmessage?.({ data: { context: entry.request.context, metrics, ...data } } as MessageEvent),
  }
}

function inspection(source: Blob, count = 3) {
  return { pages: Array.from({ length: count }, () => ({ width: 200, height: 300, rotation: 0 })),
    information: { version: '1.7', byteLength: source.size, title: null, subject: null, author: null, keywords: null,
      creator: null, producer: null, creationDate: null, modificationDate: null, tagged: false, fastWebView: false, signed: false, permissions: null },
    outline: [], links: [], annotations: [], fields: [], contentObjects: [] }
}

function setup(cleanup: (callback: () => void) => void) {
  const studio = new OfficeStudio({ currentUserId: 'copy-author' }), units = pdfUnitsFor(studio), pdf = units.create({ width: 200, height: 300 })
  pdf.insertPage(1)
  const h = workerHarness(), spy = vi.spyOn(studio, 'createAuxiliaryWorker').mockImplementation(h.create)
  cleanup(() => { studio.dispose(); spy.mockRestore() })
  return { studio, units, pdf, h, first: pdf.getPages()[0]!.id, before: pdf.getPages(), revision: pdf.getRevision() }
}

test('page copy inserts after the source and publishes one reversible native content history', async context => {
  const { pdf, h, first, before, revision } = setup(context.onTestFinished)
  const operation = pdf.getPageById(first)!.copyAsync()
  const copying = await h.next()
  expect(copying.request).toMatchObject({ type: 'copyPage', index: 0, context: { kind: 'export', baseRevision: revision } })
  if (copying.request.type !== 'copyPage') throw new Error('Expected the native copy request')
  expect(copying.request.plan).toHaveLength(2)
  const output = bytes()
  h.reply(copying, { bytes: output, warnings: ['COPY_TAG_STRUCTURE_REQUIRES_REVIEW'] })
  const reading = await h.next()
  expect(reading.request.type).toBe('inspect')
  h.reply(reading, inspection(reading.request.source!))
  const result = await operation
  expect(result).toEqual({ pageId: expect.any(String), warnings: ['COPY_TAG_STRUCTURE_REQUIRES_REVIEW'] })
  expect(pdf.getPages().map(page => page.id)).toEqual([first, result!.pageId, before[1]!.id])
  expect(pdf.getPages().map(page => page.sourceIndex)).toEqual([0, 1, 2])
  expect(pdf.getRevision()).toBe(revision + 1)
  expect(await pdf.save().source!.arrayBuffer()).toEqual(output.buffer)
  expect(pdf.undo()).toBe(true)
  expect(pdf.getPages()).toBe(before)
  expect(pdf.save().source).toBeNull()
  expect(pdf.redo()).toBe(true)
  expect(pdf.getPages()[1]!.id).toBe(result!.pageId)
  expect(h.workers.every(worker => worker.terminated === 1 && worker.onmessage === null)).toBe(true)
})

test('Before veto returns null through the Facade and false through the stable command', async context => {
  const { studio, pdf, h, first, before, revision } = setup(context.onTestFinished)
  const veto = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === PDF_COMMANDS.copyPage) event.cancel = true })
  context.onTestFinished(() => veto.dispose())
  expect(await pdf.copyPageAsync(first)).toBeNull()
  expect(await studio.executeCommand(PDF_COMMANDS.copyPage, { unitId: pdf.getId(), pageId: first })).toBe(false)
  expect(h.workers).toHaveLength(0)
  expect(pdf.getPages()).toBe(before)
  expect(pdf.getRevision()).toBe(revision)
})

test.each(['pageId', 'unitId', 'options'] as const)('Before cannot replace the original %s request', async (field, context) => {
  const { studio, pdf, h, first, before, revision } = setup(context.onTestFinished)
  const other = pdfUnitsFor(studio).create()
  const rewrite = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id !== PDF_COMMANDS.copyPage) return
    const params = event.params as Record<string, unknown>
    params[field] = field === 'pageId' ? before[1]!.id : field === 'unitId' ? other.getId() : {}
  })
  context.onTestFinished(() => rewrite.dispose())
  await expect(pdf.copyPageAsync(first)).rejects.toMatchObject({ name: 'AbortError' })
  expect(h.workers).toHaveLength(0)
  expect(pdf.getPages()).toBe(before)
  expect(pdf.getRevision()).toBe(revision)
  expect(other.getPageCount()).toBe(1)
})

test.each(['copy', 'assemble'] as const)('copy requires the independent %s permission before dispatch', async (operation, context) => {
  const { units, pdf, h, first, before } = setup(context.onTestFinished)
  const permission = units.providePermission(pdf.getId(), ({ action, operation: capability }) => action !== operation && capability !== operation)
  context.onTestFinished(() => permission.dispose())
  await expect(pdf.copyPageAsync(first)).rejects.toThrow(/permission/)
  expect(pdf.getPages()).toBe(before)
  expect(h.workers).toHaveLength(0)
})

test.each(['cancel', 'revision', 'close', 'permission'] as const)('a pending %s invalidates native work without publishing the old copy', async (reason, context) => {
  const { units, pdf, h, first, before, revision } = setup(context.onTestFinished)
  const controller = new AbortController()
  const operation = pdf.copyPageAsync(first, { signal: controller.signal })
  const rejected = expect(operation).rejects.toMatchObject({ name: 'AbortError' })
  const entry = await h.next(), late = entry.worker.onmessage!
  if (reason === 'cancel') controller.abort()
  else if (reason === 'revision') pdf.insertPage(2)
  else if (reason === 'close') units.close(pdf.getId())
  if (reason === 'permission') {
    const permission = units.providePermission(pdf.getId(), ({ action }) => action !== 'copy')
    context.onTestFinished(() => permission.dispose())
  }
  late({ data: { context: entry.request.context, metrics, bytes: bytes(), warnings: [] } } as MessageEvent)
  await rejected
  expect(h.workers).toHaveLength(1)
  expect(entry.worker.terminated).toBe(1)
  if (reason !== 'close') {
    expect(pdf.getRevision()).toBe(revision + (reason === 'revision' ? 1 : 0))
    if (reason !== 'revision') expect(pdf.getPages()).toBe(before)
  }
})

test.each(['pending', 'write-guard'] as const)('a command lock acquired during %s preserves source and history', async (stage, context) => {
  const { studio, units, pdf, h, first, before, revision } = setup(context.onTestFinished)
  let release: { dispose(): void } | undefined
  context.onTestFinished(() => release?.dispose())
  const lock = () => { release = studio.acquireCommandLock([PDF_COMMANDS.copyPage], { id: 'hold-copy', message: 'Hold copy' }, { unitId: pdf.getId() }) }
  if (stage === 'write-guard') {
    const guard = units.captureSynchronizedUnit(pdf.getId()).guardWrite(lock)
    context.onTestFinished(() => guard.dispose())
  }
  const operation = pdf.copyPageAsync(first), rejected = expect(operation).rejects.toThrow(/Hold copy/)
  const copying = await h.next()
  if (stage === 'pending') lock()
  h.reply(copying, { bytes: bytes(), warnings: [] })
  if (stage === 'write-guard') {
    const reading = await h.next()
    h.reply(reading, inspection(reading.request.source!))
  }
  await rejected
  expect(pdf.getPages()).toBe(before)
  expect(pdf.getRevision()).toBe(revision)
  expect(pdf.save().source).toBeNull()
})

test('copy rejects a wrong native page count and does not apply a partial candidate', async context => {
  const { pdf, h, first, before, revision } = setup(context.onTestFinished)
  const operation = pdf.copyPageAsync(first), rejected = expect(operation).rejects.toThrow(/page tree/)
  h.reply(await h.next(), { bytes: bytes(), warnings: [] })
  const reading = await h.next()
  h.reply(reading, inspection(reading.request.source!, 2))
  await rejected
  expect(pdf.getPages()).toBe(before)
  expect(pdf.getRevision()).toBe(revision)
})

test('a post-commit observer may close the unit without retrospectively cancelling a successful copy', async context => {
  const { studio, units, pdf, h, first } = setup(context.onTestFinished)
  const observer = studio.events.addEvent('CommandExecuted', event => { if (event.id === PDF_COMMANDS.copyPage) units.close(pdf.getId()) })
  context.onTestFinished(() => observer.dispose())
  const operation = pdf.copyPageAsync(first)
  h.reply(await h.next(), { bytes: bytes(), warnings: [] })
  const reading = await h.next()
  h.reply(reading, inspection(reading.request.source!))
  expect(await operation).toMatchObject({ pageId: expect.any(String), warnings: [] })
  expect(units.hasId(pdf.getId())).toBe(false)
})

test.each([undefined, {}, { index: 0 }, { signal: 'cancel' }, { budget: 2 }, { budget: { maxWorkingBytes: 0 } }])(
  'copy parameter validation rejects malformed targets and options %j without invoking accessors', input => {
    const params = input === undefined || !Object.keys(input).length || 'index' in input ? input : { unitId: 'pdf', pageId: 'page', options: input }
    expect(() => pdfPageCopyCommandParts(params)).toThrow()
    let reads = 0
    const accessor = Object.defineProperty({ unitId: 'pdf' }, 'pageId', { enumerable: true, get() { reads++; return 'page' } })
    expect(() => pdfPageCopyCommandParts(accessor)).toThrow(/accessors/)
    expect(reads).toBe(0)
  })

test.each([undefined, [1], ['x'.repeat(257)], Array(257).fill('review')])('the Worker rejects malformed copy warnings %j', async warnings => {
  const h = workerHarness()
  const operation = runNativePdf(h.create, 'pdf', 2, { type: 'copyPage', source: null, plan: [{ sourceIndex: null, width: 200, height: 300, rotation: 0 }], index: 0 }, {})
  const rejected = expect(operation).rejects.toMatchObject({ code: 'PDF_INVALID' })
  h.reply(await h.next(), { bytes: bytes(), warnings })
  await rejected
  expect(h.workers[0]!.terminated).toBe(1)
})

test('late Worker callbacks after cancellation do not report stale metrics', async () => {
  const h = workerHarness(), controller = new AbortController(), onMetrics = vi.fn()
  const operation = runNativePdf(h.create, 'pdf', 2, { type: 'copyPage', source: null, plan: [{ sourceIndex: null, width: 200, height: 300, rotation: 0 }], index: 0 }, { signal: controller.signal, onMetrics })
  const rejected = expect(operation).rejects.toMatchObject({ name: 'AbortError' }), entry = await h.next(), late = entry.worker.onmessage!
  controller.abort()
  late({ data: { context: entry.request.context, metrics, bytes: bytes(), warnings: [] } } as MessageEvent)
  await rejected
  expect(onMetrics).not.toHaveBeenCalled()
  expect(entry.worker.terminated).toBe(1)
})
