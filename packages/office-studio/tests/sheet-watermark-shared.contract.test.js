// Deferred real Facade/instance/save/view contracts. No runtime acceptance yet.
import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { createPinia } from 'pinia'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createSheetWatermark } from '../src/features/sheet-watermark/sheet-watermark-model.ts'
import { initialSheetWatermark, useSheetWatermarkInstance, SHEET_INSTANCE_WATERMARK_STORAGE_KEY as key } from '../src/features/sheet-watermark/sheet-watermark-instance.ts'
import { sheetWatermarkAuthorFingerprint } from '../src/features/sheet-watermark/sheet-watermark-export.ts'
import { toExcelWorkbookView, applyExcelWorkbookView } from '../src/services/excelViewAdapter.ts'

let server, module
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  module = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })
const author = () => createSheetWatermark('text', { content: '作者 A <&> 😀', rotate: -30 })
function host(t, id = 'watermark-shared') {
  const model = createBlankWorkbook(); model.id = id; model.watermark = author()
  const studio = new module.OfficeStudio({ workbook: model }), api = module.FOffice.newAPI(studio)
  t.onTestFinished(() => studio.dispose())
  return { studio, api, book: api.getActiveWorkbook(), model: () => studio.getWorkbookModel(id),
    history: () => { const { undo, redo, generation } = studio.editor.history.units[id]; return cloneModel({ undo, redo, generation }) }, revision: () => studio.getWorkbookRevision(id) }
}
const storage = () => {
  const data = new Map()
  return { data, getItem: name => data.get(name) ?? null, setItem: (name, value) => data.set(name, value), removeItem: name => data.delete(name) }
}

test('fixed global add/delete facade chains and overlays existing/future workbooks without content edits', t => {
  const state = host(t), before = state.history(), revision = state.revision()
  const peer = state.api.createWorkbook({ id: 'watermark-peer', name: 'Peer' })
  assert.equal(state.api.addWatermark('text', { content: 'GLOBAL' }), state.api)
  assert.deepEqual(state.api.Enum.IWatermarkTypeEnum, { UserInfo: 'userInfo', Text: 'text', Image: 'image' })
  assert.equal(state.revision(), revision)
  for (const book of [state.book, peer, state.api.createWorkbook({ id: 'watermark-later', name: 'Later' })]) {
    assert.equal(book.save().watermark.config.text.content, 'GLOBAL')
  }
  assert.deepEqual(state.model().watermark, author())
  assert.equal(state.history().undo.length, before.undo.length); assert.equal(state.history().redo.length, before.redo.length)
  assert.equal(state.history().generation, before.generation)
  assert.throws(() => state.api.addWatermark('userInfo', {}), /Unknown watermark type/)
})

test('deleting the global layer and returning to author configuration preserve per-document content and history', t => {
  const state = host(t), before = state.history()
  state.api.addWatermark('text', { content: 'GLOBAL' }); state.api.deleteWatermark()
  assert.equal(state.studio.getInstanceSheetWatermark(), null); assert.equal(state.book.save().watermark, undefined)
  assert.deepEqual(state.book.getWatermark(), author())
  state.api.useWorkbookWatermark()
  assert.equal(state.studio.getInstanceSheetWatermark(), undefined); assert.deepEqual(state.book.save().watermark, author())
  assert.deepEqual(state.history(), before)
})

test('separate studios keep independent runtime overrides and dispose without affecting the other owner', t => {
  const first = host(t, 'watermark-owner-a'), second = host(t, 'watermark-owner-b')
  first.api.addWatermark('text', { content: 'FIRST' }); second.api.addWatermark('text', { content: 'SECOND' })
  first.studio.dispose()
  assert.equal(second.studio.getInstanceSheetWatermark().config.text.content, 'SECOND')
  assert.equal(second.book.getWatermark().config.text.content, author().config.text.content)
})

test('instance storage restores all three override states and keeps failures observable without losing runtime edits', () => {
  const source = storage(), first = useSheetWatermarkInstance(createPinia())
  first.set(author(), source); const second = useSheetWatermarkInstance(createPinia()); second.load(source)
  assert.deepEqual(second.snapshot(), author())
  second.set(null, source); first.load(source); assert.equal(first.snapshot(), null)
  first.set(undefined, source); assert.equal(source.data.has(key), false)
  const broken = { ...source, setItem() { throw new Error('quota denied') } }
  first.set(author(), broken); assert.deepEqual(first.snapshot(), author()); assert.match(first.storageError, /quota denied/)
})

test('corrupt or oversized storage never replaces the current admitted instance configuration', () => {
  const state = useSheetWatermarkInstance(createPinia()), source = storage(); state.set(author(), source)
  const generation = state.generation
  source.data.set(key, '{'); state.load(source); assert.deepEqual(state.snapshot(), author()); assert.equal(state.generation, generation)
  source.data.set(key, ' '.repeat(16 * 1024 * 1024 + 1)); state.load(source)
  assert.match(state.storageError, /SHEET_WATERMARK_LIMIT/); assert.deepEqual(state.snapshot(), author())
})

test('fixed startup config gives user settings precedence over text and image with the real profile defaults', () => {
  const config = { userWatermarkSettings: { name: true }, textWatermarkSettings: { content: 'TEXT' }, imageWatermarkSettings: { url: 'https://example.test/wm.png' } }
  const value = initialSheetWatermark(config); assert.equal(value.type, 'userInfo'); assert.equal(value.config.userInfo.y, 60)
  assert.equal(value.config.userInfo.rotate, -30); assert.equal(value.config.userInfo.opacity, .15)
  delete config.userWatermarkSettings; assert.equal(initialSheetWatermark(config).type, 'text')
  delete config.textWatermarkSettings; assert.equal(initialSheetWatermark(config).type, 'image')
  assert.equal(initialSheetWatermark({}), undefined)
})

test('startup restores saved text/image but requires current host settings to re-enable a saved userInfo layer', () => {
  const source = storage(), first = useSheetWatermarkInstance(createPinia())
  first.set(createSheetWatermark('userInfo', {}), source)
  const second = useSheetWatermarkInstance(createPinia()); second.initialize({}, source)
  assert.equal(second.snapshot(), undefined); assert.equal(source.data.has(key), false)
  second.initialize({ userWatermarkSettings: { uid: true } }, source); assert.equal(second.snapshot().type, 'userInfo')
  second.set(author(), source); const restored = useSheetWatermarkInstance(createPinia()); restored.initialize({}, source)
  assert.deepEqual(restored.snapshot(), author())
})

test('OfficeStudio startup options initialize the shared layer without creating author content or history', t => {
  const model = createBlankWorkbook(); model.id = 'watermark-startup'; const settings = { textWatermarkSettings: { content: 'HOST' } }
  const studio = new module.OfficeStudio({ workbook: model, watermark: settings }); t.onTestFinished(() => studio.dispose())
  settings.textWatermarkSettings.content = 'later host edit'
  assert.equal(studio.getInstanceSheetWatermark().config.text.content, 'HOST')
  assert.equal(studio.getWorkbookModel(model.id).watermark, undefined); assert.equal(studio.editor.history.units[model.id].undo.length, 0)
})

test('BeforeCommand cannot overwrite a newer reentrant instance update or retarget its frozen config', t => {
  for (const mutation of ['params', 'reentrant']) {
    const state = host(t, `watermark-reentry-${mutation}`); let entered = false
    state.api.addEvent(state.api.Event.BeforeCommandExecute, event => {
      if (event.id !== module.SHEET_INSTANCE_WATERMARK_COMMANDS.set || entered) return
      entered = true
      if (mutation === 'params') event.params.watermark.config.text.content = 'redirected'
      else state.api.addWatermark('text', { content: 'INNER' })
    })
    assert.throws(() => state.api.addWatermark('text', { content: 'OUTER' }), /水印或参数已改变/)
    assert.equal(state.studio.getInstanceSheetWatermark()?.config.text.content, mutation === 'reentrant' ? 'INNER' : undefined)
    assert.deepEqual(state.model().watermark, author())
  }
})

test('cancelled instance operations leave the author, generation and overlay untouched', t => {
  const state = host(t), generation = state.studio.instanceSheetWatermarkGeneration
  state.api.addEvent(state.api.Event.BeforeCommandExecute, event => {
    if (event.id === module.SHEET_INSTANCE_WATERMARK_COMMANDS.set) event.cancel = true
  })
  assert.doesNotThrow(() => state.api.addWatermark('text', { content: 'cancelled' }))
  assert.equal(state.studio.instanceSheetWatermarkGeneration, generation); assert.equal(state.studio.getInstanceSheetWatermark(), undefined)
  assert.deepEqual(state.model().watermark, author())
})

test('watermark command descriptors are validated before getters can run, including hook replacement', t => {
  const state = host(t); let reads = 0
  for (const command of [module.SHEET_INSTANCE_WATERMARK_COMMANDS.set, module.SHEET_WATERMARK_COMMANDS.set]) {
    const params = command === module.SHEET_WATERMARK_COMMANDS.set ? { unitId: state.book.getId() } : {}
    Object.defineProperty(params, 'watermark', { enumerable: true, get() { reads++; return author() } })
    assert.throws(() => state.studio.executeCommandSync(command, params), /参数/); assert.equal(reads, 0)
  }
  const params = { watermark: author() }
  state.api.addEvent(state.api.Event.BeforeCommandExecute, event => {
    if (event.id === module.SHEET_INSTANCE_WATERMARK_COMMANDS.set) Object.defineProperty(event.params, 'watermark', {
      enumerable: true, configurable: true, get() { reads++; return author() },
    })
  })
  assert.throws(() => state.studio.executeCommandSync(module.SHEET_INSTANCE_WATERMARK_COMMANDS.set, params), /参数/)
  assert.equal(reads, 0); assert.equal(state.studio.getInstanceSheetWatermark(), undefined)
})

test('Docs observes the same global layer through a detached bridge without adding document content or history', t => {
  const state = host(t), document = state.api.getActiveDocument(), model = cloneModel(document.saveModel())
  const generation = document.instanceWatermarkGeneration, history = state.studio.editor.history.units[document.getId()].undo.length
  state.api.addWatermark('text', { content: 'BOTH PRODUCTS' })
  const overlay = document.getInstanceWatermark(); assert.equal(overlay.config.text.content, 'BOTH PRODUCTS')
  overlay.config.text.content = 'detached'; assert.equal(document.getInstanceWatermark().config.text.content, 'BOTH PRODUCTS')
  assert.equal(document.instanceWatermarkGeneration, generation + 1); assert.deepEqual(document.saveModel(), model)
  assert.equal(state.studio.editor.history.units[document.getId()].undo.length, history)
  state.api.deleteWatermark(); assert.equal(document.getInstanceWatermark(), null)
  state.api.useWorkbookWatermark(); assert.equal(document.getInstanceWatermark(), undefined)
})

test('instance observations are detached, report the correct scope and do not forge value-change events', t => {
  const state = host(t), events = [], commands = []; let cells = 0
  state.api.setActiveKind('document')
  state.api.addEvent(state.api.Event.BeforeCommandExecute, event => { commands.push({ kind: event.kind, unitId: event.unitId }) })
  state.api.addEvent(state.api.Event.SheetValueChanged, () => cells++)
  state.api.addEvent(state.api.Event.SheetWatermarkChanged, event => {
    events.push(cloneModel(event)); if (event.watermark) event.watermark.config.text.content = 'observer edit'
  })
  state.api.addWatermark('text', { content: 'GLOBAL' }); state.api.deleteWatermark(); state.api.useWorkbookWatermark()
  assert.deepEqual(events.map(event => event.scope), ['instance', 'instance', 'instance'])
  assert.equal(events[0].watermark.config.text.content, 'GLOBAL'); assert.equal(events[1].watermark, null)
  assert.ok(commands.every(event => event.kind === undefined && event.unitId === undefined))
  assert.equal(cells, 0); assert.equal(state.studio.getInstanceSheetWatermark(), undefined)
})

test('public snapshots roundtrip watermark author data while effective save snapshots cannot mutate their owner', t => {
  const state = host(t), publicSnapshot = state.book.getSnapshot()
  const reopened = state.api.createWorkbook({ ...publicSnapshot, id: 'watermark-public-reopen' })
  assert.deepEqual(reopened.getWatermark(), author())
  state.api.addWatermark('text', { content: 'GLOBAL' })
  const snapshot = state.book.getSnapshot(); snapshot.watermark.config.text.content = 'detached edit'
  assert.equal(state.studio.getInstanceSheetWatermark().config.text.content, 'GLOBAL')
  assert.deepEqual(state.model().watermark, author())
})

test('view omission preserves author data, explicit null clears it and a generated empty view carries deletion intent', () => {
  const model = createBlankWorkbook(); model.watermark = author()
  const view = toExcelWorkbookView(model); delete view.watermark
  assert.deepEqual(applyExcelWorkbookView(model, view).watermark, author())
  view.watermark = null; assert.equal(applyExcelWorkbookView(model, view).watermark, undefined)
  const empty = cloneModel(model); delete empty.watermark
  assert.equal(toExcelWorkbookView(empty).watermark, null)
  assert.equal(applyExcelWorkbookView(model, toExcelWorkbookView(empty)).watermark, undefined)
  assert.deepEqual(model.watermark, author())
})

// Independent BigInt reference exercises the two-word production hash and the
// shared Rust protocol's UTF-16 ordering/UTF-8 lengths, including negative zero.
function reference(value) {
  const parts = [], put = text => parts.push(Buffer.from(text)), visit = item => {
    if (item === null) put('n')
    else if (typeof item === 'boolean') put(item ? 't' : 'f')
    else if (typeof item === 'number') { put('d'); const bytes = Buffer.alloc(8); bytes.writeDoubleLE(item === 0 ? 0 : item); parts.push(bytes) }
    else if (typeof item === 'string') { put('s'); const bytes = Buffer.from(item), length = Buffer.alloc(8); length.writeBigUInt64LE(BigInt(bytes.length)); parts.push(length, bytes) }
    else if (Array.isArray(item)) { put('['); item.forEach(visit); put(']') }
    else { put('{'); Object.keys(item).sort().forEach(key => { visit(key); visit(item[key]) }); put('}') }
  }
  visit(value); let hash = 0xcbf29ce484222325n
  for (const byte of Buffer.concat(parts)) hash = BigInt.asUintN(64, (hash ^ BigInt(byte)) * 0x100000001b3n)
  return hash.toString(16).padStart(16, '0')
}

test('the author binding is independent of key insertion/number spelling and distinguishes real author changes', async () => {
  const value = author(), reordered = JSON.parse(JSON.stringify(value))
  reordered.config.text = Object.fromEntries(Object.entries(reordered.config.text).reverse())
  value.config.text.x = -0; reordered.config.text.x = 0
  assert.equal(await sheetWatermarkAuthorFingerprint(value), reference(value))
  assert.equal(await sheetWatermarkAuthorFingerprint(value), await sheetWatermarkAuthorFingerprint(reordered))
  reordered.config.text.content += '!'
  assert.notEqual(await sheetWatermarkAuthorFingerprint(value), await sheetWatermarkAuthorFingerprint(reordered))
})

test('large Unicode author bindings yield cancellable chunks and count actual UTF-8 bytes', async () => {
  const value = createSheetWatermark('text', { content: '界'.repeat(32_768) }); let checks = 0
  await assert.rejects(sheetWatermarkAuthorFingerprint(value, () => { if (++checks === 2) throw new Error('cancel hash') }), /cancel hash/)
  assert.equal(await sheetWatermarkAuthorFingerprint(value), reference(value))
})

test('inactive media metadata participates in the author binding using UTF-16 key order and UTF-8 string lengths', async () => {
  const value = author(), url = 'https://example.test/watermark.png'
  value.config.image = createSheetWatermark('image', { url, resource: { id: 'linked', name: 'watermark', source: url,
    mimeType: 'image/png', width: 1, height: 1, byteLength: 0, metadata: { '\ue000': 'bmp', '𐀀': 'astral', negativeZero: -0, unknown: [null, false, '😀'] } } }).config.image
  assert.equal(await sheetWatermarkAuthorFingerprint(value), reference(value))
  assert.equal(await sheetWatermarkAuthorFingerprint(value), await sheetWatermarkAuthorFingerprint(JSON.parse(JSON.stringify(value))))
})
