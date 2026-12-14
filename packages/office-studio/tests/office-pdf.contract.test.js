import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { documentPrintSelectionPlan, projectDocumentPrintSelection } from '../src/features/document/printing/document-print-selection.ts'
import assert from 'node:assert/strict'
import { afterEach, beforeEach, test, vi } from 'vitest'
import { OfficePdfWriterClient } from '../src/features/import-export/pdf/pdf-writer-client.ts'
import { isPdfPageGeometry, pdfTitleByteLength } from '../src/features/import-export/pdf/pdf-protocol.ts'
import { normalizeOfficePdfOptions } from '../src/features/import-export/pdf/pdf-options.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

// Drafts: execute together with the final implementation checks.
const ports = []
class WorkerPort {
  onmessage = null; onerror = null; onmessageerror = null; terminated = false; messages = []
  constructor() { ports.push(this) }
  postMessage(message, transfer = []) { this.messages.push(structuredClone(message, { transfer })) }
  send(data) { this.onmessage?.({ data }) }
  terminate() { this.terminated = true }
}
const context = () => createWasmTaskControl('export', 'pdf-1', 'book', 7)
const geometry = { width: 794, height: 1124, pixelWidth: 16, pixelHeight: 24 }
const progress = (pages, inputBytes) => ({ pages, inputBytes, retainedBytes: 256 + pages * 1000, peakWorkingBytes: 512 + pages * 2000 })
const options = extra => ({ deadline: performance.now() + 60_000, check() {}, ...extra })
async function opened(title = '中文 😀', extra) {
  const control = context(), promise = OfficePdfWriterClient.create(control, title, options(extra)), port = ports.at(-1)
  port.send({ type: 'ready', context: control, progress: progress(0, pdfTitleByteLength(title)) })
  return { client: await promise, port, control, titleBytes: pdfTitleByteLength(title) }
}
beforeEach(() => {
  ports.length = 0; vi.stubGlobal('Worker', WorkerPort)
  vi.stubGlobal('window', { location: { href: 'https://office.test/' } })
})
afterEach(() => { vi.unstubAllGlobals(); vi.useRealTimers() })

test('plain PDF DTOs reject getters, hidden fields and inherited dimensions', () => {
  const page = { ...geometry, version: 1, index: 0 }
  assert.equal(isPdfPageGeometry(page), true)
  for (const value of [Object.create(page), Object.assign(new Date(), page), { ...page, extra: true },
    { ...page, width: Infinity }, { ...page, pixelWidth: 1.5 }]) assert.equal(isPdfPageGeometry(value), false)
  const accessor = { ...page }; Object.defineProperty(accessor, 'width', { enumerable: true, get() { throw new Error('must not run') } })
  assert.equal(isPdfPageGeometry(accessor), false)
  const hidden = { ...page }; Object.defineProperty(hidden, 'extra', { value: true })
  assert.equal(isPdfPageGeometry(hidden), false)
  assert.equal(pdfTitleByteLength('中文 😀'), new TextEncoder().encode('中文 😀').byteLength)
  for (const title of ['\ud800', '\udc00', '中'.repeat(30_000)]) assert.throws(() => pdfTitleByteLength(title))
})

test('PDF settings use the existing print semantics and reject invalid selections before allocation', () => {
  assert.equal(normalizeOfficePdfOptions({ documentSettings: { copies: 2, reverse: true } }, 'document').documentSettings.copies, 2)
  assert.deepEqual(normalizeOfficePdfOptions({ selections: [{ sheetId: 'sheet', ranges: [{ startRow: 1, endRow: 3, startCol: 2, endCol: 4 }] }] }, 'workbook').selections[0].ranges[0],
    { startRow: 1, endRow: 3, startCol: 2, endCol: 4 })
  for (const value of [{ documentSettings: { copies: 0 } }, { dpr: 5 }, { selections: [] }, Object.assign(new Date(), { dpr: 2 })]) {
    assert.throws(() => normalizeOfficePdfOptions(value, 'document'), error => error.code === 'EXPORT_INVALID_INPUT')
  }
  for (const value of [{ selections: [{ sheetId: 'sheet', ranges: [{ startRow: -1, endRow: 3, startCol: 0, endCol: 0 }] }] },
    { selections: [{ sheetId: 'sheet', ranges: new Array(1) }] }, { sheetSettings: { version: 2 } }]) {
    assert.throws(() => normalizeOfficePdfOptions(value, 'workbook'), error => error.code === 'EXPORT_INVALID_INPUT')
  }
})

test('title UTF-8 and page buffer copies have distinct transfer accounting', async () => {
  const { client, port, control, titleBytes } = await opened()
  const input = new Uint8Array(738), promise = client.append(geometry, input)
  assert.equal(input.byteLength, 0)
  port.send({ type: 'page', context: control, progress: progress(1, titleBytes + 738) })
  assert.equal((await promise).inputBytes, titleBytes + 738)
  const finishing = client.finish(), bytes = new TextEncoder().encode('%PDF-1.7\n%%EOF\n')
  port.send({ type: 'success', context: control, bytes, metrics: { elapsedMs: 2,
    encoding: { utf8Conversions: 1, utf8Bytes: titleBytes },
    boundary: { inputCopies: 2, inputBytes: titleBytes + 738, outputCopies: 1, outputBytes: bytes.length,
      rustBufferClones: 0, controlDtoConversions: 5, jsonConversions: 0 },
    transport: { inputTransfers: 1, inputBytes: 738, outputTransfers: 1, outputBytes: bytes.length, structuredResultMessages: 2 } } })
  const output = await finishing
  assert.equal(output.bytes, bytes); assert.equal(port.terminated, true)
})

test('title working budget rejects before a Worker is created', async () => {
  const control = context()
  control.budget.maxInputBytes = 6; control.budget.maxWorkingBytes = 15
  await assert.rejects(OfficePdfWriterClient.create(control, '中文', options()), error => error.code === 'WASM_MEMORY_LIMIT')
  assert.equal(ports.length, 0)
})

test('PDF success must include the actual single UTF-8 encoding count', async () => {
  for (const encoding of [undefined, { utf8Conversions: 0, utf8Bytes: 0 }, { utf8Conversions: 1, utf8Bytes: 7 }]) {
    const { client, port, control, titleBytes } = await opened('中文')
    const append = client.append(geometry, new Uint8Array(738))
    port.send({ type: 'page', context: control, progress: progress(1, titleBytes + 738) }); await append
    const finish = client.finish(), bytes = new Uint8Array(1)
    port.send({ type: 'success', context: control, bytes, metrics: { elapsedMs: 1, ...(encoding ? { encoding } : {}),
      boundary: { inputCopies: 2, inputBytes: titleBytes + 738, outputCopies: 1, outputBytes: 1,
        rustBufferClones: 0, controlDtoConversions: 5, jsonConversions: 0 },
      transport: { inputTransfers: 1, inputBytes: 738, outputTransfers: 1, outputBytes: 1, structuredResultMessages: 2 } } })
    await assert.rejects(finish, error => error.code === 'WASM_PROTOCOL_MISMATCH')
    assert.equal(port.terminated, true)
  }
})

test('standalone finish releases on stale checks and worker rejection', async () => {
  let stale = false
  const first = await opened('', { check() { if (stale) throw new Error('stale') } })
  stale = true
  await assert.rejects(() => first.client.finish(), /stale/)
  assert.equal(first.port.terminated, true)
  const second = await opened()
  const failure = second.client.finish()
  second.port.send({ type: 'error', context: second.control, error: { code: 'PDF_INVALID_INPUT', message: 'empty output' } })
  await assert.rejects(() => failure, error => error.code === 'PDF_INVALID_INPUT')
  assert.equal(second.port.terminated, true)
})

test('progress callback failures and invalid input release the same owner', async () => {
  const first = await opened('', { onProgress() { throw new Error('callback') } })
  const appending = first.client.append(geometry, new Uint8Array(738))
  first.port.send({ type: 'page', context: first.control, progress: progress(1, 738) })
  await assert.rejects(() => appending, /callback/); assert.equal(first.port.terminated, true)
  const second = await opened()
  await assert.rejects(() => second.client.append(geometry, new Uint8Array(new ArrayBuffer(10), 1, 2)), error => error.code === 'WASM_MEMORY_LIMIT')
  assert.equal(second.port.terminated, true)
})

test('an altered page identity or title copy metric cannot complete an export', async () => {
  const { client, port, control, titleBytes } = await opened()
  const first = client.append(geometry, new Uint8Array(738))
  port.send({ type: 'page', context: { ...control, baseRevision: 8 }, progress: progress(1, titleBytes + 738) })
  await assert.rejects(() => first, error => error.code === 'WASM_PROTOCOL_MISMATCH')
  assert.equal(port.terminated, true)
  const other = await opened()
  const append = other.client.append(geometry, new Uint8Array(738))
  other.port.send({ type: 'page', context: other.control, progress: progress(1, other.titleBytes + 738) }); await append
  const finishing = other.client.finish(), bytes = new Uint8Array([1])
  other.port.send({ type: 'success', context: other.control, bytes, metrics: { elapsedMs: 1,
    boundary: { inputCopies: 1, inputBytes: other.titleBytes + 738, outputCopies: 1, outputBytes: 1,
      rustBufferClones: 0, controlDtoConversions: 5, jsonConversions: 0 },
    transport: { inputTransfers: 1, inputBytes: 738, outputTransfers: 1, outputBytes: 1, structuredResultMessages: 2 } } })
  await assert.rejects(() => finishing, error => error.code === 'WASM_PROTOCOL_MISMATCH')
  assert.equal(other.port.terminated, true)
})


test('Docs PDF selection snapshots distinguish text, drawing, and page-dependent hosts', () => {
  const settings = { scope: 'selection', currentPage: 2 }
  const selection = { anchor: { blockId: 'p', offset: 1 }, focus: { blockId: 'p', offset: 3 } }
  const host = { kind: 'story', sectionId: 's', story: 'header' }
  const member = (blockId, offset) => ({ anchor: { blockId, offset: 0 }, focus: { blockId, offset } })
  const ranges = [member('p', 3), member('p3', 0)]
  const list = { documentSettings: settings, listSelectionRanges: ranges, selectionHost: host }
  const copy = normalizeOfficePdfOptions(list, 'document')
  assert.deepEqual(copy.listSelectionRanges, ranges)
  assert.notEqual(copy.listSelectionRanges[0].anchor, ranges[0].anchor)
  for (const bad of [{ ...list, listSelectionRanges: [] }, { ...list, listSelectionRanges: [selection] },
    { ...list, documentSelection: selection }, { ...list, drawingSelection: [{ kind: 'image', id: 'x' }] }]) {
    assert.throws(() => normalizeOfficePdfOptions(bad, 'document'), error => error.code === 'EXPORT_INVALID_INPUT')
  }
  const text = { documentSettings: settings, documentSelection: selection, selectionHost: host }
  const normalized = normalizeOfficePdfOptions(text, 'document')
  assert.deepEqual(normalized.documentSelection, selection)
  assert.notEqual(normalized.documentSelection.anchor, selection.anchor)
  assert.deepEqual(normalized.selectionHost, host)
  const drawings = [{ kind: 'group', id: 'g' }]
  assert.deepEqual(normalizeOfficePdfOptions({ documentSettings: settings, drawingSelection: drawings }, 'document').drawingSelection, drawings)
  for (const value of [{ documentSettings: settings }, { ...text, drawingSelection: drawings }, { ...text, documentSettings: { scope: 'selection' } },
    { documentSelection: selection }, { ...text, documentSelection: { ...selection, focus: selection.anchor } },
    { documentSettings: settings, drawingSelection: [...drawings, ...drawings] }]) {
    assert.throws(() => normalizeOfficePdfOptions(value, 'document'), error => error.code === 'EXPORT_INVALID_INPUT')
  }
  assert.throws(() => normalizeOfficePdfOptions(text, 'workbook'), error => error.code === 'EXPORT_INVALID_INPUT')
})


test('Docs PDF selection projects the requested paragraphs without the intervening text', () => {
  const model = { ...createBlankDocument(), blocks: ['one', 'confidential', 'end'].map((text, i) => ({ ...createParagraph(text), id: `p${i+1}` })) }
  const ranges = ['p1', 'p3'].map(blockId => ({ anchor: { blockId, offset: 0 }, focus: { blockId, offset: 3 } }))
  const pdf = normalizeOfficePdfOptions({ documentSettings: { scope: 'selection', currentPage: 1 }, listSelectionRanges: ranges }, 'document')
  ranges[0].anchor.blockId = 'p2'
  const plan = () => documentPrintSelectionPlan(model, pdf.documentSelection, pdf.selectionHost, pdf.documentSettings.currentPage,
    pdf.drawingSelection, pdf.listSelectionRanges)
  const output = projectDocumentPrintSelection(layoutDocument(model, { measure: text => text.length * 8 }), plan())
  assert.deepEqual(output.pageContent.flatMap(page => page.lines.map(line => line.target.blockId)), ['p1', 'p3'])
  model.blocks[2].runs = createParagraph('changed').runs
  assert.throws(plan)
})

import { PdfPrintSemantics } from '../src/features/import-export/pdf/pdf-print-semantics.ts'

test('Office PDF targets the physical output order and rejects lossy archive combinations', () => {
  const output = new PdfPrintSemantics()
  const fields = [{ id: 'answer', name: 'answer', kind: 'text', widgets: [{ pageId: '1', bounds: [.1, .2, .3, .4] }] }]
  const options = normalizeOfficePdfOptions({ bookmarks: [{ page: 2, title: '第二页' }], formFields: fields }, 'document')
  fields[0].widgets[0].pageId = '3'
  output.collect({ commands: [] }, 100, 200, options)
  assert.throws(() => output.outputPlan(options), /target/)
  output.collect({ commands: [] }, 200, 100, options)
  const { edits, design, plan } = output.outputPlan(options)
  assert.equal(edits[0].pageIndex, 1)
  assert.equal(design.fields[0].widgets[0].pageIndex, 0)
  assert.deepEqual(plan.map(page => page.width), [75, 150])
  assert.throws(() => normalizeOfficePdfOptions({ archive: true, formFields: fields }, 'document'))
  assert.throws(() => normalizeOfficePdfOptions({ archive: true, hyperlinks: true }, 'workbook'))
  const archive = output.outputPlan(normalizeOfficePdfOptions({ archive: true, searchableText: true }, 'workbook'))
  assert.equal(archive.archive.format, 'pdfa')
  assert.deepEqual(archive.archive.pages.map(page => page.pageNumber), [1, 2])
})

test('print semantics only includes complete printed fragments after pane projection', () => {
  const options = normalizeOfficePdfOptions({ searchableText: true, hyperlinks: true }, 'workbook')
  const run = { kind: 'text', printedRun: { x: 5, y: 10, width: 20, height: 10, text: '可见', href: 'https://example.org/' },
    matrix: { a: 1, b: 0, c: 0, d: 1, e: 20, f: 10 }, clip: { x: 25, y: 20, width: 30, height: 15 } }
  const clipped = { ...run, printedRun: { ...run.printedRun, text: 'hidden', width: 31 } }
  const scene = { commands: [run, clipped, { ...run, printedRun: { ...run.printedRun, text: 'second', href: '#local' } }] }
  const output = new PdfPrintSemantics()
  output.collect(scene, 100, 100, {})
  assert.equal(output.plan.length, 0)
  output.collect({ commands: [] }, 100, 100, options)
  output.collect(scene, 100, 100, options)
  assert.deepEqual(output.pages.map(item => item.sourceIndex), [1])
  assert.deepEqual(output.pages[0].spans.map(item => item.text), ['可见', 'second'])
  assert.equal(output.plan[1].links.length, 1)
  assert.deepEqual(output.plan[1].links[0].bounds, [0.25, 0.7, 0.45, 0.8])
  assert.throws(() => normalizeOfficePdfOptions({ searchableText: 'yes' }, 'document'))
})


test('positive print scale uses identical page coordinates for visibility, text and links', () => {
  const run = (text, x) => ({ kind: 'text', printedRun: { text, x, y: 10, width: 10, height: 5, href: 'https://example.org/' + text },
    matrix: { a: 2, b: 0, c: 0, d: 3, e: 5, f: 10 }, clip: { x: 0, y: 0, width: 80, height: 60 } })
  const output = new PdfPrintSemantics()
  output.collect({ retainedBackground: { commands: [run('covered', 5), run('visible', 20), run('clipped', 30)] },
    commands: [{ kind: 'rect', fill: '#000', x: 32, y: 53, width: 4, height: 2 }] }, 100, 100,
  { searchableText: true, hyperlinks: true })
  assert.deepEqual(output.pages[0].spans.map(item => item.text), ['visible'])
  assert.deepEqual(output.plan[0].links.map(item => item.bounds), [[.45, 1 - .55, .65, .6]])
})

test('later clipped overlays suppress both searchable data and links, even across retained layers', () => {
  const run = (text, x) => ({ kind: 'text', printedRun: { x, y: 5, width: 20, height: 10, text, href: 'https://example.org/' + text } })
  const mask = { kind: 'rect', fill: '#fff', x: 0, y: 0, width: 100, height: 20, clip: { x: 20, y: 2, width: 20, height: 15 } }
  const output = new PdfPrintSemantics()
  output.collect({ retainedBackground: { commands: [run('hidden', 5), run('visible', 40)] }, commands: [mask, run('above', 15)] },
    100, 100, { searchableText: true, hyperlinks: true })
  assert.deepEqual(output.pages[0].spans.map(value => value.text), ['visible', 'above'])
  assert.deepEqual(output.plan[0].links.map(link => link.target.url), ['https://example.org/visible', 'https://example.org/above'])
})

test('Docs PDF output snapshots physical drawing occurrences and rejects ambiguous roots', () => {
  const instance = { page: 2, key: 'shape:s:header:2' }
  const ref = { kind: 'shape', id: 's', instance }
  const options = drawingSelection => normalizeOfficePdfOptions({ documentSettings: { scope: 'selection', currentPage: 2 }, drawingSelection }, 'document')
  const saved = options([ref])
  instance.page = 5
  assert.equal(saved.drawingSelection[0].instance.page, 2)
  for (const bad of [new Array(1), [ref, { ...ref, instance: { page: 1 } }], ...[null, { page: -1 }, { page: 1.5 },
    { page: Number.MAX_SAFE_INTEGER + 1 }, { page: 2, key: ' ' }, { page: 2, index: 1 }].map(instance => [{ ...ref, instance }])]) {
    assert.throws(() => options(bad), error => error.code === 'EXPORT_INVALID_INPUT')
  }
})
