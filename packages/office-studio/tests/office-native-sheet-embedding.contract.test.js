import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { bindSheetPrintEditor } from '../src/api/sheet-print-editors.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankDocument, createBlankWorkbook } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { FEmbedHostSurface } from '../src/domain/office-embed.ts'
import { OFFICE_EMBEDDED_SHEET_DRAWING, readOfficeEmbeddedSheetDrawing } from '../src/domain/office-embedded-anchor.ts'
import { readOfficeEmbedResource } from '../src/features/embedding/office-embed-model.ts'
import { readOfficeOleResource } from '../src/features/attachments/office-ole-resource.ts'
import { OFFICE_OLE_DOCX_MIME, OFFICE_OLE_XLSX_MIME, restoreOfficeOleNativeBytes } from '../src/features/attachments/office-ole-native.ts'
import { OFFICE_OLE_COMMANDS } from '../src/features/attachments/office-ole-commands.ts'
import { officeOleFor } from '../src/features/attachments/office-ole-runtime.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'
import { readOfficeOleOccurrence } from '../src/domain/office-ole-attachment.ts'
import { officeEmbedStoredAnchor } from '../src/features/embedding/office-embed-storage.ts'
import { openLocalOfficeEmbedding } from '../src/features/embedding/office-embed-view.ts'
import { createSheetShape } from '../src/features/sheet-shapes/sheet-shape-authoring.ts'
import { planWorksheetCopy } from '../src/features/sheet-workbench/sheet-worksheet-copy.ts'
import { runText } from '../src/features/document/model/document-model.ts'
import { normalizeWorkbook } from '../src/parser/workbookNormalizer.ts'
import { normalizeDocument } from '../src/parser/documentNormalizer.ts'
import { hydrateNativeSheetOfficeEmbeds } from '../src/parser/office-native-sheet-embedding.ts'
import { OFFICE_NATIVE_EMBED_SOURCE } from '../src/parser/office-native-embedding.ts'

// Declared native parser DTO drafts. These do not exercise actual OPC/OLE
// decoding or independent Office reopening; both await unified validation.
function envelope(model, data, fileName = model === 'document' ? 'child.docx' : 'parent.xlsx') {
  return { schemaVersion: 1, parserVersion: 'contract-v1', model,
    format: model === 'document' ? 'docx' : 'xlsx', fileName, size: 42,
    payload: { modelType: model, data }, diagnostics: { errors: [], warnings: [], stats: {}, capabilities: [] } }
}
function childEnvelope(kind) {
  return kind === 'document'
    ? envelope('document', { documentId: 'old-document-id', blocks: [{ type: 'paragraph', content: 'Native child text' }] })
    : envelope('spreadsheet', { embeddedUnitId: 'old-workbook-id', sheets: [{ name: 'Child', cells: [
      { row: 0, col: 0, value: 3, style: { font: { bold: true } } },
      { row: 1, col: 0, value: 6, formula: '=A1*2' },
    ] }] }, 'child.xlsx')
}
function source(child = childEnvelope('document'), extra = {}) {
  return { version: 1, program: 'Word.Document.12', nativeShapeId: 7, partName: '/xl/worksheets/sheet1.xml',
    objectXml: '<oleObject xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdOle" shapeId="7"/>',
    package: { version: 1, ownerPart: '/xl/worksheets/sheet1.xml', relationships: [
      { id: 'rIdOle', kind: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject',
        target: '../embeddings/oleObject1.bin', external: false },
    ], parts: [{ partName: '/xl/embeddings/oleObject1.bin', contentType: 'application/vnd.openxmlformats-officedocument.oleObject',
      dataBase64: '0M8R4KGxGuE=', relationships: [] }] },
    ...(child === undefined ? {} : { childEnvelope: child }), ...extra }
}
function authoredSource(kind = 'document', extra = {}) {
  const child = kind === 'document' ? createBlankDocument() : createBlankWorkbook()
  child.id = `restored-${kind}-child`
  const anchor = { version: 1, embeddingId: `authored-${kind}-embed`, childId: child.id,
    source: { unitType: kind === 'document' ? 1 : 2,
      ref: { file: { kind: 'self' }, unit: { selector: child.id, type: kind === 'document' ? 'doc' : 'sheet' } } },
    snapshot: { revision: 0, model: cloneModel(child) } }
  return source(childEnvelope(kind), { anchor, ...extra })
}
function shape(id = 'native-carrier', native = authoredSource()) {
  const result = createSheetShape('native-sheet', { id, preset: 'rect', width: 320, height: 128,
    placement: { kind: 'position', from: { row: 2, column: 3, rowOffset: 4, columnOffset: 5 }, width: 320, height: 128 } })
  result.metadata = { [OFFICE_NATIVE_EMBED_SOURCE]: native, officeShapeSource: { nativeId: 7, opaque: 'retained' } }
  return result
}
function parent(shapes = [shape()]) {
  return envelope('spreadsheet', { embeddedUnitId: 'native-parent', sheets: [{ name: 'Parent', cells: [], shapes }] })
}
const normalize = value => value.model === 'spreadsheet' ? normalizeWorkbook(value) : normalizeDocument(value)

function editableOleWorkbook(id, data, contentType = OFFICE_OLE_XLSX_MIME, rawData = data) {
  const native = source(null)
  delete native.childEnvelope
  native.program = 'Excel.Sheet.12'
  native.package.relationships[0].target = '../embeddings/workbook.xlsx'
  native.package.parts[0] = { partName: '/xl/embeddings/workbook.xlsx', contentType,
    dataBase64: Buffer.from(rawData).toString('base64'), relationships: [] }
  native.attachment = { name: 'data.xlsx', mimeType: OFFICE_OLE_XLSX_MIME, size: data.length,
    sha256: createHash('sha256').update(data).digest('hex'), dataBase64: Buffer.from(data).toString('base64') }
  return shape(id, native)
}

test('an editable XLSX attachment replaces its actual OPC bytes once and preserves siblings and host undo', async t => {
  const before = new Uint8Array([80, 75, 3, 4, 1]), after = new Uint8Array([80, 75, 3, 4, 2])
  const workbook = normalizeWorkbook(parent([editableOleWorkbook('carrier-a', before), editableOleWorkbook('carrier-b', before)]))
  const studio = new OfficeStudio({ workbook, ole: { convertOffice: async (_file, options) => {
    const model = createBlankWorkbook()
    return { kind: 'workbook', model: { ...model, id: options.unitId } }
  } }, writerFactory: () => ({
    async exportModel(_kind, model, options) {
      assert.equal(model.sheets[0].name, 'Edited child')
      return { bytes: after, warnings: [], context: createWasmTaskControl('export', crypto.randomUUID(), model.id, options.modelRevision, options.budget),
        metrics: { elapsedMs: 0, boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0, rustBufferClones: 0, controlDtoConversions: 0, jsonConversions: 0 },
          transport: { inputTransfers: 0, inputBytes: 0, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 0 } } }
    },
    dispose() {},
  }) })
  t.onTestFinished(() => studio.dispose())
  const unitId = studio.activeWorkbookId, target = { unitId, carrierId: 'carrier-a' }, runtime = officeOleFor(studio)
  const current = () => studio.getWorkbookModel(unitId)
  const nativeBytes = () => {
    const portable = cloneModel(current())
    restoreOfficeOleNativeBytes(portable, readOfficeOleResource(portable))
    return portable.sheets[0].shapes.map(item => item.metadata[OFFICE_NATIVE_EMBED_SOURCE].package.parts[0].dataBase64)
  }
  const originalBytes = Buffer.from(before).toString('base64'), savedBytes = Buffer.from(after).toString('base64')
  assert.equal(runtime.capabilities(target).editWorkbook, true)
  await studio.executeCommand(OFFICE_OLE_COMMANDS.editWorkbook, target)
  const editor = runtime.previewState.value
  assert.equal(editor.kind, 'edit-workbook')
  editor.studio.commitWorkbook(editor.unitId, 'Edit child', draft => { draft.sheets[0].name = 'Edited child' })
  assert.deepEqual(nativeBytes(), [originalBytes, originalBytes])
  assert.equal(await studio.executeCommand(OFFICE_OLE_COMMANDS.saveWorkbook, target), true)
  assert.deepEqual(nativeBytes(), [savedBytes, originalBytes])
  assert.equal(runtime.previewState.value, undefined)
  studio.undo('workbook', unitId)
  assert.deepEqual(nativeBytes(), [originalBytes, originalBytes])
  studio.redo('workbook', unitId)
  assert.deepEqual(nativeBytes(), [savedBytes, originalBytes])
})

const previewFixtures = {
  png: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/a30AAAAASUVORK5CYII=',
  gif: 'R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==',
  bmp: 'Qk06AAAAAAAAADYAAAAoAAAAAQAAAAEAAAABABgAAAAAAAQAAAAAAAAAAAAAAAAAAAAAAAAAAAD/AA==',
}
function previewReply({ context, input, mime }) {
  const bytes = Uint8Array.from(Buffer.from(previewFixtures[mime.slice(6)], 'base64'))
  const inputBytes = input.length, outputBytes = bytes.length
  return { type: 'success', context, bytes, mime, metrics: { elapsedMs: 1,
    boundary: { inputCopies: 1, inputBytes, outputCopies: 1, outputBytes, rustBufferClones: 0, controlDtoConversions: 2, jsonConversions: 0 },
    transport: { inputBytes, outputBytes, inputTransfers: 1, outputTransfers: 1, structuredResultMessages: 0 } } }
}
for (const mode of ['success', 'native', 'stale', 'cancel']) test(`saving embedded workbook with PNG, GIF and BMP parts: ${mode}`, async t => {
  const previous = Object.getOwnPropertyDescriptor(globalThis, 'window')
  if (!globalThis.window) Object.defineProperty(globalThis, 'window', { configurable: true, value: { location: { href: 'http://localhost/' } } })
  t.onTestFinished(() => { if (previous) Object.defineProperty(globalThis, 'window', previous); else delete globalThis.window })
  const before = Uint8Array.of(80, 75, 3, 4, 1), after = Uint8Array.of(80, 75, 3, 4, 2)
  const carrier = editableOleWorkbook('editable', before), source = carrier.metadata[OFFICE_NATIVE_EMBED_SOURCE].package
  for (const ext of ['gif', 'bmp', 'png']) {
    source.relationships.push({ id: `rId${ext}`, kind: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', target: `../media/preview.${ext}`, external: false })
    source.parts.push({ partName: `/xl/media/preview.${ext}`, contentType: `image/${ext}`, dataBase64: Buffer.from(ext).toString('base64'), relationships: [] })
  }
  const originalGif = 'R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUQAOw=='
  source.parts[1].dataBase64 = originalGif
  const displayed = mode === 'stale' ? previewFixtures.gif : originalGif
  carrier.shapeData.fill = { kind: 'picture', picture: { mode: 'stretch', resource: { id: 'ole-preview-1-7', name: 'preview',
    mimeType: 'image/gif', source: 'data:image/gif;base64,' + displayed, byteLength: Buffer.from(displayed, 'base64').length, width: 1, height: 1 } } }
  if (mode === 'native') {
    carrier.shapeData.fill.picture.resource.id = 'original-picture-7'
    carrier.metadata.nativePresentationImage = { resource: structuredClone(carrier.shapeData.fill.picture.resource) }
  }
  let captures = 0, writes = 0, terminated = 0
  const requests = []
  const studio = new OfficeStudio({ workbook: normalizeWorkbook(parent([carrier])), ole: { convertOffice: async (_, options) =>
    ({ kind: 'workbook', model: { ...createBlankWorkbook(), id: options.unitId } }) },
    auxiliaryWorkerFactory(request) {
      requests.push(request.kind)
      return new class extends EventTarget {
        postMessage(packet, transfer) {
          assert.deepEqual(transfer, [packet.input.buffer])
          const data = previewReply(packet), deliver = this.onmessage
          if (mode === 'stale' && packet.mime === 'image/bmp') data.context = { ...data.context, baseRevision: data.context.baseRevision + 1 }
          if (mode === 'cancel') runtime.cancel(target)
          queueMicrotask(() => deliver({ data }))
        }
        terminate() { terminated++ }
      }()
    }, writerFactory: () => ({
      async exportModel(_kind, model, options) {
        writes++
        return { ...previewReply({ context: createWasmTaskControl('export', crypto.randomUUID(), model.id, options.modelRevision, options.budget), input: before, mime: 'image/png' }), bytes: after, warnings: [] }
      }, dispose() {},
    }) })
  t.onTestFinished(() => studio.dispose())
  const unitId = studio.activeWorkbookId, target = { unitId, carrierId: 'editable' }, runtime = officeOleFor(studio)
  const current = () => {
    const model = cloneModel(studio.getWorkbookModel(unitId))
    restoreOfficeOleNativeBytes(model, readOfficeOleResource(model))
    return model.sheets[0].shapes[0].metadata[OFFICE_NATIVE_EMBED_SOURCE].package
  }
  const original = current()
  const paint = () => studio.getWorkbookModel(unitId).sheets[0].shapes[0].shapeData.fill.picture.resource.source
  const oldPaint = paint()
  await studio.executeCommand(OFFICE_OLE_COMMANDS.editWorkbook, target)
  const editor = runtime.previewState.value
  editor.studio.commitWorkbook(editor.unitId, 'Edit', draft => { draft.sheets[0].name = 'Edited' })
  bindSheetPrintEditor(editor.studio, editor.unitId, { execute() { return false }, getScreenshot(options) {
    captures++
    assert.equal(options.presentationType, 'image/png')
    return 'data:image/png;base64,' + previewFixtures.png
  } })
  const pending = studio.executeCommand(OFFICE_OLE_COMMANDS.saveWorkbook, target)
  if (mode === 'cancel') {
    await assert.rejects(pending)
    assert.deepEqual(current(), original)
    assert.equal(paint(), oldPaint)
    assert.equal(writes, 0)
    assert.equal(terminated, 1)
    assert.equal(runtime.previewState.value, undefined)
    return
  }
  assert.equal(await pending, true)
  assert.equal(captures, 1)
  assert.equal(writes, 1)
  assert.deepEqual(requests, ['officeOlePreview', 'officeOlePreview'])
  assert.equal(terminated, 2)
  const saved = current()
  const newPaint = paint()
  assert.equal(newPaint, 'data:image/gif;base64,' + previewFixtures.gif)
  if (mode === 'native') {
    const updated = studio.getWorkbookModel(unitId).sheets[0].shapes[0]
    assert.equal(updated.metadata.nativePresentationImage.resource.source, newPaint)
    assert.equal(updated.shapeData.fill.picture.resource.id, 'original-picture-7')
  }
  assert.deepEqual(saved.relationships, original.relationships)
  assert.deepEqual(saved.parts.map(part => part.dataBase64), [Buffer.from(after).toString('base64'), previewFixtures.gif,
    mode === 'stale' ? original.parts[2].dataBase64 : previewFixtures.bmp, previewFixtures.png])
  studio.undo('workbook', unitId)
  assert.deepEqual(current(), original)
  assert.equal(paint(), oldPaint)
  studio.redo('workbook', unitId)
  assert.deepEqual(current(), saved)
  assert.equal(paint(), newPaint)
})

test('embedded XLSX editing checks the original OLE envelope and current host edit permission', async t => {
  const payload = new Uint8Array([80, 75, 3, 4, 1]), broken = new Uint8Array([0, 1, 2, 3])
  const workbook = normalizeWorkbook(parent([editableOleWorkbook('wrapped', payload, 'application/vnd.openxmlformats-officedocument.oleObject', broken),
    editableOleWorkbook('direct', payload)]))
  const studio = new OfficeStudio({ workbook })
  t.onTestFinished(() => studio.dispose())
  const unitId = studio.activeWorkbookId, runtime = officeOleFor(studio)
  assert.equal(runtime.capabilities({ unitId, carrierId: 'wrapped' }).editWorkbook, true)
  await assert.rejects(studio.executeCommand(OFFICE_OLE_COMMANDS.editWorkbook, { unitId, carrierId: 'wrapped' }), error => error.code === 'OLE_INVALID_BYTES')
  const context = studio.createWorkbenchContext(unitId, { readOnly: true })
  t.onTestFinished(() => context.dispose())
  assert.equal(officeOleFor(context).capabilities({ unitId, carrierId: 'direct' }).editWorkbook, false)
  await assert.rejects(context.executeCommand(OFFICE_OLE_COMMANDS.editWorkbook, { unitId, carrierId: 'direct' }), error => error.code === 'OLE_READONLY')
})

test('a DOCX attachment opens an isolated document and commits only its actual native part', async t => {
  const before = new Uint8Array([80, 75, 3, 4, 3]), after = new Uint8Array([80, 75, 3, 4, 4])
  const fixture = () => {
    const native = source(null)
    delete native.childEnvelope
    native.program = 'Word.Document.12'
    native.package.relationships[0].target = '../embeddings/child.docx'
    native.package.parts[0] = { partName: '/xl/embeddings/child.docx', contentType: OFFICE_OLE_DOCX_MIME,
      dataBase64: Buffer.from(before).toString('base64'), relationships: [] }
    native.attachment = { name: 'child.docx', mimeType: OFFICE_OLE_DOCX_MIME, size: before.length,
      sha256: createHash('sha256').update(before).digest('hex'), dataBase64: Buffer.from(before).toString('base64') }
    return native
  }
  const workbook = normalizeWorkbook(parent([shape('child-a', fixture()), shape('child-b', fixture())]))
  const studio = new OfficeStudio({ workbook, ole: { convertOffice: async (_file, options) => {
    return { kind: 'document', model: { ...createBlankDocument(), id: options.unitId } }
  } }, writerFactory: () => ({
    async exportModel(kind, model, options) {
      assert.equal(kind, 'document')
      assert.equal(options.format, 'docx')
      assert.equal(model.name, 'Changed Word document')
      return { bytes: after, warnings: [], context: createWasmTaskControl('export', crypto.randomUUID(), model.id, options.modelRevision, options.budget),
        metrics: { elapsedMs: 0, boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0, rustBufferClones: 0, controlDtoConversions: 0, jsonConversions: 0 },
          transport: { inputTransfers: 0, inputBytes: 0, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 0 } } }
    },
    dispose() {},
  }) })
  t.onTestFinished(() => studio.dispose())
  const unitId = studio.activeWorkbookId, target = { unitId, carrierId: 'child-a' }, runtime = officeOleFor(studio)
  const portableAttachments = () => {
    const portable = cloneModel(studio.getWorkbookModel(unitId))
    restoreOfficeOleNativeBytes(portable, readOfficeOleResource(portable))
    return portable.sheets[0].shapes.map(shape => shape.metadata[OFFICE_NATIVE_EMBED_SOURCE].package.parts[0].dataBase64)
  }
  assert.equal(runtime.capabilities(target).editDocument, true)
  assert.equal(runtime.capabilities(target).editWorkbook, false)
  const api = FOffice.newAPI(studio)
  await api.openEmbeddedDocument(unitId, target.carrierId)
  const editor = runtime.previewState.value
  assert.equal(editor.kind, 'edit-document')
  editor.studio.commitDocument(editor.unitId, 'Edit child', draft => { draft.name = 'Changed Word document' })
  const oldPart = Buffer.from(before).toString('base64'), newPart = Buffer.from(after).toString('base64')
  assert.deepEqual(portableAttachments(), [oldPart, oldPart])
  assert.equal(await api.saveEmbeddedDocument(unitId, target.carrierId), true)
  assert.deepEqual(portableAttachments(), [newPart, oldPart])
  studio.undo('workbook', unitId)
  assert.deepEqual(portableAttachments(), [oldPart, oldPart])
  studio.redo('workbook', unitId)
  assert.deepEqual(portableAttachments(), [newPart, oldPart])
})

function assertNativePackageRetained(model, carrier, expectedPackage) {
  const source = carrier.metadata[OFFICE_NATIVE_EMBED_SOURCE], resource = readOfficeOleResource(model)
  const graph = cloneModel(expectedPackage)
  for (const part of graph.parts) {
    const expectedBytes = part.dataBase64, name = part.partName.replace(/^\//u, '')
    const id = source.packageFileIds[name], file = resource.files[id]
    assert.equal(id, createHash('sha256').update(Buffer.from(expectedBytes, 'base64')).digest('hex'))
    assert.equal(file.dataBase64, expectedBytes)
    assert.equal(file.size, Buffer.from(expectedBytes, 'base64').length)
    assert.equal(file.mimeType, part.contentType)
    delete part.dataBase64
  }
  assert.deepEqual(source.package, graph)
  const before = JSON.stringify(model), portable = cloneModel(model)
  restoreOfficeOleNativeBytes(portable, resource)
  const portableCarrier = portable.sheets.flatMap(sheet => sheet.shapes ?? []).find(shape => shape.id === carrier.id)
  assert.deepEqual(portableCarrier.metadata[OFFICE_NATIVE_EMBED_SOURCE].package, expectedPackage)
  assert.equal(JSON.stringify(model), before, 'export restoration only writes the detached portable model')
}

for (const kind of ['document', 'workbook']) test(`authored COMMON-10 worksheet ${kind} child restores its floating carrier and canonical relationship`, () => {
  const raw = shape('native-carrier', authoredSource(kind)), placement = cloneModel(raw.placement), geometry = cloneModel(raw.geometry)
  const nativeSource = cloneModel(raw.metadata[OFFICE_NATIVE_EMBED_SOURCE])
  const model = normalizeWorkbook(parent([raw])), carrier = model.sheets[0].shapes[0]
  const anchor = readOfficeEmbeddedSheetDrawing(carrier.metadata)
  assert.ok(anchor?.snapshot)
  assert.equal(anchor.snapshot.model.kind, kind)
  assert.equal(anchor.snapshot.model.id, anchor.childId)
  assert.notEqual(anchor.childId, kind === 'document' ? 'old-document-id' : 'old-workbook-id')
  assert.equal(anchor.snapshot.model.modified, false)
  assert.deepEqual(anchor.source, { unitType: kind === 'document' ? 1 : 2,
    ref: { file: { kind: 'self' }, unit: { selector: anchor.childId, type: kind === 'document' ? 'doc' : 'sheet' } } })
  assert.deepEqual(carrier.placement, placement)
  assert.deepEqual(carrier.geometry, geometry)
  assert.equal(model.sheets[0].shapes.length, 1, 'native preview remains the actual carrier')
  const descriptor = readOfficeEmbedResource(model).embeds[anchor.embeddingId]
  assert.deepEqual([descriptor.hostUnitId, descriptor.hostType, descriptor.entry, descriptor.hostAnchorId, descriptor.childType],
    [model.id, 2, FEmbedHostSurface.SheetFloating, carrier.id, kind === 'document' ? 1 : 2])
  assert.deepEqual(officeEmbedStoredAnchor(model, descriptor), anchor)
  const retained = carrier.metadata[OFFICE_NATIVE_EMBED_SOURCE]
  assertNativePackageRetained(model, carrier, nativeSource.package)
  assert.equal(retained.objectXml, nativeSource.objectXml)
  assert.equal(retained.childEnvelope, undefined)
  assert.equal(retained.anchor, undefined)
  assert.equal(model.sheets[0].metadata.source.shapes[0].metadata[OFFICE_NATIVE_EMBED_SOURCE], undefined)
  if (kind === 'document') assert.equal(runText(anchor.snapshot.model.blocks[0].runs), 'Native child text')
  else {
    const sheet = anchor.snapshot.model.sheets[0]
    assert.equal(sheet.id, anchor.childId + '-sheet-0')
    assert.equal(sheet.cells['1:0'].formula, '=A1*2')
    assert.equal(sheet.cells['0:0'].style.font.bold, true)
  }
  const before = cloneModel(model)
  hydrateNativeSheetOfficeEmbeds(model, () => { throw new Error('import-only envelope must be consumed once') })
  assert.deepEqual(cloneModel(model), before)
})

test('native reimport keeps the attachment baseline, revision and readonly author settings', () => {
  const child = createBlankDocument(); child.id = 'stable-child'; child.blocks[0].runs[0].text = 'Attachment baseline'
  const prior = { version: 1, embeddingId: 'stable-embed', childId: child.id, interaction: 'readonly',
    source: { unitType: 1, ref: { file: { kind: 'self' }, unit: { selector: child.id, type: 'doc' } } },
    sourceMeta: { verticalWheelMode: 'host', floating: { enabled: true } },
    snapshot: { revision: 4, model: cloneModel(child) }, originalSnapshot: { revision: 0, model: cloneModel(child) } }
  const raw = shape('stable-carrier', source(childEnvelope('document'), { anchor: cloneModel(prior) }))
  raw.metadata[OFFICE_EMBEDDED_SHEET_DRAWING] = cloneModel(prior)
  const model = normalizeWorkbook(parent([raw])), anchor = readOfficeEmbeddedSheetDrawing(model.sheets[0].shapes[0].metadata)
  assert.equal(anchor.childId, prior.childId)
  assert.equal(anchor.embeddingId, prior.embeddingId)
  assert.equal(anchor.snapshot.revision, 4)
  assert.equal(runText(anchor.snapshot.model.blocks[0].runs), 'Native child text')
  assert.deepEqual(anchor.originalSnapshot, prior.originalSnapshot)
  assert.deepEqual(anchor.sourceMeta, prior.sourceMeta)
  assert.equal(readOfficeEmbedResource(model).embeds[prior.embeddingId].mode, 'readonly')
})

test('an unprojectable authored COMMON-10 child retains the native package and a projection diagnostic', () => {
  const native = authoredSource('document')
  native.childEnvelope.schemaVersion = 2
  const model = normalizeWorkbook(parent([shape('invalid-child', native)])), carrier = model.sheets[0].shapes[0]
  assert.equal(readOfficeEmbeddedSheetDrawing(carrier.metadata), undefined)
  assert.equal(Object.keys(readOfficeEmbedResource(model).embeds).length, 0)
  assertNativePackageRetained(model, carrier, native.package)
  assert.ok(carrier.metadata[OFFICE_NATIVE_EMBED_SOURCE].projectionDiagnostic)
  assert.equal(carrier.metadata[OFFICE_NATIVE_EMBED_SOURCE].childEnvelope, undefined)
  assert.equal(model.diagnostics[0].code, 'OFFICE_NATIVE_EMBED_UNPROJECTED')
})

test('a fresh OLE attachment hydrates its original file once and does not create an editable child unit', () => {
  const bytes = Buffer.from('original native attachment')
  const file = { name: 'original.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    size: bytes.length, sha256: createHash('sha256').update(bytes).digest('hex'), dataBase64: bytes.toString('base64') }
  const native = source(childEnvelope('document'), { attachment: cloneModel(file) })
  const model = normalizeWorkbook(parent([shape('attachment-carrier', native)])), carrier = model.sheets[0].shapes[0]
  assert.equal(readOfficeEmbeddedSheetDrawing(carrier.metadata), undefined)
  assert.equal(Object.keys(readOfficeEmbedResource(model).embeds).length, 0)
  assert.deepEqual(readOfficeOleResource(model).files[file.sha256], file)
  assert.deepEqual(readOfficeOleOccurrence(carrier.metadata), { version: 1, attachmentId: file.sha256,
    fileName: file.name, status: 'ready' })
  assertNativePackageRetained(model, carrier, native.package)
  assert.equal(carrier.metadata[OFFICE_NATIVE_EMBED_SOURCE].attachment, undefined)
  assert.equal(carrier.metadata[OFFICE_NATIVE_EMBED_SOURCE].childEnvelope, undefined)
  const before = cloneModel(model)
  hydrateNativeSheetOfficeEmbeds(model, () => { throw new Error('ordinary OLE never normalizes a child') })
  assert.deepEqual(cloneModel(model), before)
})

test('linked native objects keep the declared external relationship without eagerly loading a child', () => {
  const native = source(undefined, { linkedTarget: 'https://example.test/linked.docx' })
  delete native.childEnvelope
  native.package.relationships[0] = { ...native.package.relationships[0], target: native.linkedTarget, external: true }
  native.package.parts = []
  const model = normalizeWorkbook(parent([shape('linked-carrier', native)])), retained = model.sheets[0].shapes[0].metadata[OFFICE_NATIVE_EMBED_SOURCE]
  assert.equal(retained.linkedTarget, native.linkedTarget)
  assert.deepEqual(retained.package, native.package)
  assert.equal(Object.keys(readOfficeEmbedResource(model).embeds).length, 0)
  assert.equal(readOfficeOleOccurrence(model.sheets[0].shapes[0].metadata).status, 'external-unavailable')
})

test('duplicate embedding identities across worksheets cannot bind to an ambiguous stored carrier', () => {
  const child = createBlankDocument(); child.id = 'child'
  const anchor = { version: 1, embeddingId: 'duplicate', childId: child.id,
    source: { unitType: 1, ref: { file: { kind: 'self' }, unit: { selector: child.id, type: 'doc' } } },
    snapshot: { revision: 0, model: cloneModel(child) } }
  const first = shape('first'), second = shape('second')
  first.metadata = { [OFFICE_EMBEDDED_SHEET_DRAWING]: cloneModel(anchor) }
  second.metadata = { [OFFICE_EMBEDDED_SHEET_DRAWING]: cloneModel(anchor) }
  const input = parent([first]); input.payload.data.sheets.push({ name: 'Other', shapes: [second], cells: [] })
  assert.throws(() => normalizeWorkbook(input), /多个工作表对象共享/)
  second.metadata[OFFICE_EMBEDDED_SHEET_DRAWING].embeddingId = 'another-embed'
  second.id = first.id
  assert.throws(() => normalizeWorkbook(input), /多个工作表对象共享/)
})

test('native carriers copy through the real worksheet planner with a fresh relation and retained Office source', () => {
  const original = normalizeWorkbook(parent()), sourceSheet = original.sheets[0], originalAnchor = readOfficeEmbeddedSheetDrawing(sourceSheet.shapes[0].metadata)
  const plan = planWorksheetCopy(original, sourceSheet.id, { userId: 'local-user', targetSheetId: 'copied-sheet', targetSheetName: 'Copy' })
  const copy = plan.workbook.sheets.find(sheet => sheet.id === plan.targetSheetId), copied = readOfficeEmbeddedSheetDrawing(copy.shapes[0].metadata)
  assert.notEqual(copy.shapes[0].id, sourceSheet.shapes[0].id)
  assert.notEqual(copied.embeddingId, originalAnchor.embeddingId)
  assert.deepEqual(copied.source, originalAnchor.source)
  assert.deepEqual(copied.snapshot, originalAnchor.snapshot)
  assert.deepEqual(copy.shapes[0].metadata[OFFICE_NATIVE_EMBED_SOURCE], sourceSheet.shapes[0].metadata[OFFICE_NATIVE_EMBED_SOURCE])
  assertNativePackageRetained(plan.workbook, copy.shapes[0], source().package)
  assert.equal(readOfficeEmbedResource(plan.workbook).embeds[copied.embeddingId].hostAnchorId, copy.shapes[0].id)
  assert.equal(original.sheets.length, 1)
})

test('a restored COMMON-10 child opens in the shared workbench, edits independently and persists in the parent snapshot', async () => {
  const model = normalizeWorkbook(parent()), root = new OfficeStudio({ workbook: model })
  let view, reopened
  try {
    const host = root.getWorkbookModel(model.id), anchor = readOfficeEmbeddedSheetDrawing(host.sheets[0].shapes[0].metadata)
    const api = FOffice.newAPI(root), embed = api.getEmbed({ hostUnitId: model.id, embedId: anchor.embeddingId })
    assert.equal(embed.getDescriptor().context.resolved, true)
    const parentSavepoint = root.editor.history.captureSavepoint(model.id)
    view = await openLocalOfficeEmbedding(root, model.id, anchor)
    assert.equal(view.kind, 'document')
    assert.equal(view.studio.authority, root)
    root.commitDocument(anchor.childId, 'Native child edit', child => { child.blocks[0].runs[0].text = 'Edited native child' })
    assert.equal(runText(view.studio.getDocumentModel(anchor.childId).blocks[0].runs), 'Edited native child')
    assert.deepEqual(root.editor.history.captureSavepoint(model.id), parentSavepoint)
    assert.equal(root.undo('document', anchor.childId), true)
    assert.equal(runText(view.studio.getDocumentModel(anchor.childId).blocks[0].runs), 'Native child text')
    assert.equal(root.redo('document', anchor.childId), true)
    const childSavepoint = root.editor.history.captureSavepoint(anchor.childId)
    const saved = api.getWorkbook(model.id).save()
    assert.deepEqual(root.editor.history.captureSavepoint(anchor.childId), childSavepoint)
    reopened = new OfficeStudio({ workbook: saved })
    const reopenedAnchor = readOfficeEmbeddedSheetDrawing(reopened.getWorkbookModel(model.id).sheets[0].shapes[0].metadata)
    const reopenedView = await openLocalOfficeEmbedding(reopened, model.id, reopenedAnchor)
    try { assert.equal(runText(reopenedView.studio.getDocumentModel(anchor.childId).blocks[0].runs), 'Edited native child') }
    finally { reopenedView.dispose() }
    assert.equal(embed.remove(), true)
    assert.equal(view.active.value, false)
    assert.ok(root.getDocumentModel(anchor.childId), 'removing a host must not destroy the child unit')
    assert.equal(root.undo('workbook', model.id), true)
    assert.ok(FOffice.newAPI(root).getEmbed({ hostUnitId: model.id, embedId: anchor.embeddingId }))
  } finally { view?.dispose(); reopened?.dispose(); root.dispose() }
})
