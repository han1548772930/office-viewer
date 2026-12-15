import { expect, test, vi } from 'vitest'
import { readFile } from 'node:fs/promises'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { PDF_COMMANDS, pdfUnitsFor } from '../src/api/pdf-facade.ts'
import { normalizeContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import type { NativePdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import type { NativePdfRequest, PdfInspection } from '../src/features/pdf/pdf-native-client.ts'
import type { WasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

test('PDF startup editor configuration is scoped to the instance and guards native commands', () => {
  const reader = new OfficeStudio({ pdfEditor: { enabled: false } }), editor = new OfficeStudio()
  try {
    const readOnly = pdfUnitsFor(reader).create(), editable = pdfUnitsFor(editor).create()
    expect(reader.pdfEditorEnabled).toBe(false)
    expect(editor.pdfEditorEnabled).toBe(true)
    expect((['view', 'print', 'export', 'copy'] as const).map(action => readOnly.can(action)))
      .toEqual([true, true, true, true])
    expect((['edit', 'assemble', 'annotate', 'fill'] as const).map(action => readOnly.can(action)))
      .toEqual([false, false, false, false])
    expect(() => readOnly.insertPage()).toThrow('PDF editing is disabled')
    expect(readOnly.getPageCount()).toBe(1)
    expect(readOnly.canUndo()).toBe(false)
    expect(editable.insertPage()).not.toBeNull()
    expect(editable.getPageCount()).toBe(2)
  } finally { reader.dispose(); editor.dispose() }
})

// Unified-validation drafts. The input is an ordinary, hand-authored PDF with
// native Tj/TJ/Do operations, not an officeAPI.createPdf() output. Mock inspection
// establishes the model/command/permission boundary only. Native parsing, source
// instance suppression and file fidelity require the Rust and production-browser
// fixture tests; passing this mock suite cannot establish those properties.
type Request = NativePdfRequest & { context: WasmTaskControl }
interface FakeWorker {
  onmessage: ((event: MessageEvent) => void) | null
  onerror: null
  onmessageerror: null
  terminated: number
  postMessage(request: Request): void
  terminate(): void
}
interface Entry { worker: FakeWorker; request: Request }
const metrics = { elapsedMs: 1,
  boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
    rustBufferClones: 0, controlDtoConversions: 1, jsonConversions: 0 },
  transport: { inputTransfers: 0, inputBytes: 0, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 1 } }

function workerHarness() {
  const pending: Entry[] = [], waiting: ((entry: Entry) => void)[] = [], workers: FakeWorker[] = []
  return { workers,
    create: () => {
      const worker: FakeWorker = { onmessage: null, onerror: null, onmessageerror: null, terminated: 0,
        postMessage(request) {
          const resolve = waiting.shift(), entry = { worker, request }
          if (resolve) resolve(entry)
          else pending.push(entry)
        },
        terminate() { worker.terminated++ },
      }
      workers.push(worker)
      return worker as unknown as Worker
    },
    next: () => new Promise<Entry>(resolve => {
      const entry = pending.shift()
      if (entry) resolve(entry)
      else waiting.push(resolve)
    }),
    reply: (entry: Entry, inspection: PdfInspection) => entry.worker.onmessage?.({
      data: { context: entry.request.context, metrics, ...inspection },
    } as MessageEvent),
  }
}

function targets(): NativePdfContentObject[] {
  return [0, 1].flatMap(sourceIndex => {
    const common = { sourceIndex, rotation: sourceIndex === 0 ? 0 as const : 90 as const, basisRotation: 0 as const }
    const text = (slot: string, value: string, bounds: readonly [number, number, number, number]): NativePdfContentObject => ({
      ...normalizeContentObject({ kind: 'text', bounds, text: value, fontName: 'Helvetica', fontSize: 18 }),
      ...common, id: `fixture-${sourceIndex}-${slot}`,
    })
    const image = (slot: string, bounds: readonly [number, number, number, number]): NativePdfContentObject => ({
      ...normalizeContentObject({ kind: 'image', bounds,
        image: { assetId: 'fixture-jpeg-resource', crop: [0, 0, 1, 1], width: 16, height: 24 } }),
      ...common, id: `fixture-${sourceIndex}-${slot}`,
    })
    // The geometry is an explicit synthetic inspection DTO. The fixture's
    // actual font measurement and operator paths are verified in production.
    return [text('Tj', `Native Tj page ${sourceIndex + 1}`, [.12, .13, .6, .18]),
      text('TJ', `Native TJ page ${sourceIndex + 1}`, [.12, .21, .6, .25]),
      image('page-image', [.1167, .3222, .2833, .3963]),
      text('form-first-text', 'Shared form text', [.13, .54, .48, .57]),
      image('form-first-image', [.4556, .5, .5056, .5333]),
      text('form-second-text', 'Shared form text', [.13, .69, .48, .72]),
      image('form-second-image', [.4556, .6481, .5056, .6815])]
  })
}

function inspection(source: Blob, information: Partial<PdfInspection['information']> = {}): PdfInspection {
  return { pages: [{ width: 360, height: 540, rotation: 0 }, { width: 360, height: 540, rotation: 90 }],
    information: { version: '1.7', byteLength: source.size, title: null, subject: null, author: null, keywords: null,
      creator: null, producer: null, creationDate: null, modificationDate: null, tagged: false, fastWebView: false,
      signed: false, permissions: null, ...information },
    outline: [], links: [], annotations: [], fields: [], contentObjects: targets() }
}

async function fixtureFile() {
  const bytes = new Uint8Array(await readFile(new URL('../../../tests/fixtures/pdf-native-import-editing/native-import.pdf', import.meta.url)))
  expect(new TextDecoder('latin1').decode(bytes)).not.toContain('OfficeViewerObjects')
  return new File([bytes], 'native-import.pdf', { type: 'application/pdf' })
}

async function setup(cleanup: (callback: () => void) => void, information: Partial<PdfInspection['information']> = {}, fields: PdfInspection['fields'] = []) {
  const studio = new OfficeStudio({ currentUserId: 'native-import-author' }), units = pdfUnitsFor(studio), h = workerHarness()
  const spy = vi.spyOn(studio, 'createAuxiliaryWorker').mockImplementation(h.create)
  cleanup(() => { studio.dispose(); spy.mockRestore() })
  const file = await fixtureFile(), operation = units.open(file, { id: 'ordinary-native-import' }), reading = await h.next()
  expect(reading.request.type).toBe('inspect')
  h.reply(reading, { ...inspection(file, information), fields })
  return { studio, units, h, file, reading, pdf: await operation }
}

test('field permission changes recheck previously authorized history and release independently', async context => {
  const { pdf } = await setup(context.onTestFinished, {}, [{
    id: 'widget-1-0', fieldId: 'field-2-0', designId: null, sourceIndex: 0, ordinal: 0, rotation: 0,
    bounds: [.1, .1, .5, .5], kind: 'text', name: 'name', label: 'Name', value: { kind: 'text', text: '' },
    defaultValue: null, readOnly: false, required: false, multiline: false, password: false, maxLength: 12,
    editable: false, multiSelect: false, noToggleToOff: false, options: [], onValue: null,
  }])
  let role = 'editor'
  const lease = pdf.registerFormFieldPermissionProvider(({ userId, fieldId, pageIds }) =>
    role === 'editor' && userId === 'native-import-author' && fieldId === 'field-2-0' && pageIds[0] === pdf.getPages()[0]?.id)
  expect(pdf.setFormFieldValue('field-2-0', { kind: 'text', text: 'Alice' })).toBe(true)
  role = 'reader'
  pdf.refreshFormFieldPermissions()
  expect(pdf.getFormFields()[0]?.readOnly).toBe(true)
  expect(() => pdf.undo()).toThrow()
  expect(pdf.getFormFields()[0]?.value).toEqual({ kind: 'text', text: 'Alice' })
  lease.dispose()
  expect(pdf.undo()).toBe(true)
  expect(pdf.getFormFields()[0]?.value).toEqual({ kind: 'text', text: '' })
  let stale = false
  const refreshed = pdf.registerFormFieldPermissionProvider(() => {
    if (stale) {
      stale = false
      pdf.refreshFormFieldPermissions()
    }
    return true
  })
  stale = true
  expect(() => pdf.setFormFieldValue('field-2-0', { kind: 'text', text: 'stale' })).toThrow()
  expect(pdf.getFormFields()[0]?.value).toEqual({ kind: 'text', text: '' })
  refreshed.dispose()
  expect(pdf.redo()).toBe(true)
})

test('ordinary native inspection exposes text and real-image targets without authoring content or history', async context => {
  const { pdf, file, h, reading } = await setup(context.onTestFinished)
  expect(reading.request).toMatchObject({ type: 'inspect', context: { baseRevision: 0 } })
  expect(reading.request.source).toBe(file)
  expect(pdf.getPages().map(({ width, height, rotation }) => [width, height, rotation])).toEqual([[360, 540, 0], [360, 540, 90]])
  for (const index of [0, 1]) {
    const objects = pdf.getPageByIndex(index)!.getContentObjects()
    expect(objects.filter(object => object.kind === 'text').map(object => object.text).sort()).toEqual([
      `Native TJ page ${index + 1}`, `Native Tj page ${index + 1}`, 'Shared form text', 'Shared form text',
    ].sort())
    expect(objects.filter(object => object.kind === 'image')).toHaveLength(3)
    expect(new Set(objects.map(object => object.id)).size).toBe(objects.length)
    expect(pdf.save().pages[index]!.contentObjects).toBeUndefined()
  }
  expect(pdf.save().source).toBe(file)
  expect([pdf.getRevision(), pdf.canUndo(), pdf.canRedo()]).toEqual([0, false, false])
  expect(h.workers).toHaveLength(1)
  expect(h.workers[0]!.terminated).toBe(1)
  expect(h.workers[0]!.onmessage).toBeNull()
})

test.for([0, 1])('native text edit uses the shared stable command and exactly one history: page %i', async (index, context) => {
  const { studio, pdf, file } = await setup(context.onTestFinished), page = pdf.getPageByIndex(index)!
  const before = page.getContentObjects(), revision = pdf.getRevision(), target = before.find(object => object.text === `Native Tj page ${index + 1}`)!
  const commands: string[] = []
  const observer = studio.events.addEvent('CommandExecuted', event => { commands.push(event.id) })
  context.onTestFinished(() => observer.dispose())
  expect(page.updateContentObject(target.id, { text: 'Edited native text' })).toBe(true)
  expect(commands).toEqual([PDF_COMMANDS.updateContentObject])
  expect(pdf.getRevision()).toBe(revision + 1)
  expect(page.getContentObjects().find(object => object.id === target.id)?.text).toBe('Edited native text')
  expect(page.getContentObjects().filter(object => object.id !== target.id)).toEqual(before.filter(object => object.id !== target.id))
  expect(pdf.save().source).toBe(file)
  expect(pdf.undo()).toBe(true)
  expect(page.getContentObjects()).toEqual(before)
  expect(pdf.save().pages[index]!.contentObjects).toBeUndefined()
  expect([pdf.canUndo(), pdf.canRedo()]).toEqual([false, true])
  expect(pdf.redo()).toBe(true)
  expect(page.getContentObjects().find(object => object.id === target.id)?.text).toBe('Edited native text')
})

test.for([0, 1])('a no-op patch on an imported target does not materialize content or history: page %i', async (index, context) => {
  const { pdf, h, file } = await setup(context.onTestFinished), page = pdf.getPageByIndex(index)!
  const before = pdf.getPages(), objects = page.getContentObjects(), target = objects.find(object => object.text === `Native TJ page ${index + 1}`)!
  expect(page.updateContentObject(target.id, { text: target.text })).toBe(false)
  expect(pdf.getPages()).toBe(before)
  expect(page.getContentObjects()).toEqual(objects)
  expect(pdf.save().source).toBe(file)
  expect([pdf.getRevision(), pdf.canUndo(), pdf.canRedo()]).toEqual([0, false, false])
  expect(h.workers).toHaveLength(1)
})

test.for([0, 1])('repeated Form targets remain distinct through model edit, undo and redo: page %i', async (index, context) => {
  const { pdf } = await setup(context.onTestFinished), page = pdf.getPageByIndex(index)!, before = page.getContentObjects()
  const forms = before.filter(object => object.text === 'Shared form text')
  expect(forms).toHaveLength(2)
  expect(forms[0]!.id).not.toBe(forms[1]!.id)
  expect(forms[0]!.bounds).not.toEqual(forms[1]!.bounds)
  expect(page.updateContentObject(forms[0]!.id, { text: 'One form invocation' })).toBe(true)
  expect(page.getContentObjects().find(object => object.id === forms[1]!.id)).toEqual(forms[1])
  expect(page.getContentObjects().filter(object => object.kind === 'image')).toEqual(before.filter(object => object.kind === 'image'))
  expect(pdf.getRevision()).toBe(1)
  expect(pdf.undo()).toBe(true)
  expect(page.getContentObjects()).toEqual(before)
  expect(pdf.canUndo()).toBe(false)
  expect(pdf.redo()).toBe(true)
  expect(page.getContentObjects().filter(object => object.text === 'One form invocation')).toHaveLength(1)
  expect(page.getContentObjects().filter(object => object.text === 'Shared form text')).toHaveLength(1)
})

test.for(['provider', 'file', 'signature'] as const)('%s denial preserves imported native objects, source and history', async (reason, context) => {
  const information: Partial<PdfInspection['information']> = reason === 'signature' ? { signed: true } : reason === 'file' ? {
    permissions: { owner: false, modify: false, assemble: true, annotate: true, fill: true, copy: true, print: true, highQualityPrint: true },
  } : {}
  const { pdf, units, file } = await setup(context.onTestFinished, information), page = pdf.getPageByIndex(0)!
  if (reason === 'provider') {
    const permission = units.providePermission(pdf.getId(), ({ action }) => action !== 'edit')
    context.onTestFinished(() => permission.dispose())
  }
  const before = pdf.getPages(), objects = page.getContentObjects(), target = objects.find(object => object.text === 'Native Tj page 1')!
  expect(pdf.can('view')).toBe(true)
  expect(pdf.can('edit')).toBe(false)
  expect(() => page.updateContentObject(target.id, { text: 'Rejected edit' })).toThrow(reason === 'signature' ? /digital signature/ : /permission/i)
  expect(pdf.getPages()).toBe(before)
  expect(page.getContentObjects()).toEqual(objects)
  expect(pdf.save().source).toBe(file)
  expect([pdf.getRevision(), pdf.canUndo(), pdf.canRedo()]).toEqual([0, false, false])
})

test('Before veto of a native-target edit does not author a layer or history', async context => {
  const { studio, pdf, file } = await setup(context.onTestFinished), page = pdf.getPageByIndex(0)!
  const before = pdf.getPages(), objects = page.getContentObjects(), target = objects.find(object => object.text === 'Native Tj page 1')!
  const veto = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === PDF_COMMANDS.updateContentObject) event.cancel = true
  })
  context.onTestFinished(() => veto.dispose())
  expect(page.updateContentObject(target.id, { text: 'Vetoed edit' })).toBe(false)
  expect(pdf.getPages()).toBe(before)
  expect(page.getContentObjects()).toEqual(objects)
  expect(pdf.save().source).toBe(file)
  expect([pdf.getRevision(), pdf.canUndo(), pdf.canRedo()]).toEqual([0, false, false])
})

test.for(['duplicate-target', 'wrong-page', 'invalid-rotation'] as const)('malformed %s inspection rejects the unit without publishing partial native targets', async (reason, context) => {
  const studio = new OfficeStudio({ currentUserId: 'native-import-author' }), units = pdfUnitsFor(studio), h = workerHarness()
  const spy = vi.spyOn(studio, 'createAuxiliaryWorker').mockImplementation(h.create)
  context.onTestFinished(() => { studio.dispose(); spy.mockRestore() })
  const file = await fixtureFile(), operation = units.open(file, { id: 'invalid-native-import' })
  const rejected = expect(operation).rejects.toMatchObject({ code: 'PDF_INVALID' }), reading = await h.next()
  const candidate = inspection(file)
  candidate.contentObjects = reason === 'duplicate-target' ? [candidate.contentObjects[0]!, candidate.contentObjects[0]!] : [
    { ...candidate.contentObjects[0]!, ...(reason === 'wrong-page' ? { sourceIndex: 2 } : { rotation: 45 as 0 }) },
  ]
  h.reply(reading, candidate)
  await rejected
  expect(units.hasId('invalid-native-import')).toBe(false)
  expect(h.workers[0]!.terminated).toBe(1)
  expect(h.workers[0]!.onmessage).toBeNull()
})
