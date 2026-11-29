// Deferred global Docs presentation contracts; no execution or backend acceptance.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { watch } from 'vue'
import { createBlankDocument } from '../../src/domain/model.ts'
import { OfficeStudio } from '../../src/api/office-studio.ts'
import { FDocument, FOffice } from '../../src/api/facade.ts'
import { createParagraph } from '../../src/features/document/model/document-model.ts'
import { layoutDocument } from '../../src/features/document/layout/document-layout.ts'
import { sceneFromDocument } from '../../src/features/document/rendering/document-scene.ts'
import { appendDocumentWatermarkScene } from '../../src/features/document/rendering/document-watermark-scene.ts'

const measurer = { measure: text => [...text].length * 8 }
function model(id = 'watermark-doc') { const doc = createBlankDocument(); doc.id = id; doc.blocks = [createParagraph('中文😀 editable text')]; return doc }
function scene(viewport = { width: 620, height: 440, scrollLeft: 0, scrollTop: 0, zoom: 100 }) {
  const doc = model(), layout = layoutDocument(doc, measurer), point = { blockId: doc.blocks[0].id, offset: 2 }
  return sceneFromDocument(doc, layout, viewport, { selection: { anchor: point, focus: point }, focused: true, caretVisible: true, composing: false, images: new Map() })
}
const state = (studio, doc) => ({ model: JSON.parse(JSON.stringify(doc.getModel())), revision: doc.getModelRevision(), undo: studio.editor.history.units[doc.id]?.undo.length ?? 0,
  redo: studio.editor.history.units[doc.id]?.redo.length ?? 0, dirty: studio.editor.history.isDirty(doc.id) })

test('the global watermark is appended above document content, caret and content-control decorations', () => {
  const result = scene(), content = structuredClone(result.commands), decoration = { kind: 'rect', x: 20, y: 20, width: 80, height: 20, fill: '#123456' }, source = {}
  result.commands.push(decoration); appendDocumentWatermarkScene(result, { watermarkImageSource: source, watermarkImageVersion: 7 })
  assert.deepEqual(result.commands.slice(0, content.length), content); assert.equal(result.commands.at(-2), decoration)
  assert.deepEqual(result.commands.at(-1), { kind: 'image', x: 0, y: 0, width: 620, height: 440, source, sourceVersion: 7 })
  assert.equal('rotation' in result.commands.at(-1), false); assert.equal('opacity' in result.commands.at(-1), false)
})

test.each([[50, 300, 200], [100, 120, 70], [200, 450, 350]])('document zoom %s and scrolling %s/%s retain one viewport watermark origin', (zoom, scrollLeft, scrollTop) => {
  const result = scene({ width: 620, height: 440, zoom, scrollLeft, scrollTop }), before = structuredClone(result.commands), source = {}
  appendDocumentWatermarkScene(result, { watermarkImageSource: source, watermarkImageVersion: 3 })
  assert.deepEqual(result.commands.slice(0, -1), before); assert.deepEqual([result.commands.at(-1).x, result.commands.at(-1).y], [0, 0])
  assert.equal(result.commands.at(-1).width, 620); assert.equal(result.commands.at(-1).height, 440)
})

test.each([undefined, null])('a missing effective raster %s leaves all document scene commands intact', source => {
  const result = scene(), before = structuredClone(result)
  appendDocumentWatermarkScene(result, { watermarkImageSource: source })
  assert.deepEqual(result, before)
})

test('resized scenes carry the actual viewport dimensions and new source version without modifying source content', () => {
  const source = {}, result = { width: 375.5, height: 200.25, background: '#fff', commands: [] }
  appendDocumentWatermarkScene(result, { watermarkImageSource: source, watermarkImageVersion: 4 })
  assert.deepEqual(result.commands[0], { kind: 'image', x: 0, y: 0, width: 375.5, height: 200.25, source, sourceVersion: 4 })
  const empty = { ...result, width: 0, commands: [] }; appendDocumentWatermarkScene(empty, { watermarkImageSource: source }); assert.equal(empty.commands.length, 0)
})

test('the document bridge reacts to set, hide and delegate generations through the shared instance operation', () => {
  const studio = new OfficeStudio({ document: model() }), doc = new FDocument(studio, 'watermark-doc'), api = FOffice.newAPI(studio), changes = []
  studio.activateDocument(doc.id)
  const stop = watch(() => doc.instanceWatermarkGeneration, value => changes.push(value), { flush: 'sync' })
  try {
    assert.equal(doc.getInstanceWatermark(), undefined)
    api.addWatermark('text', { content: 'Instance', rotate: -20 }); assert.equal(doc.getInstanceWatermark().config.text.content, 'Instance')
    api.deleteWatermark(); assert.equal(doc.getInstanceWatermark(), null)
    api.useWorkbookWatermark(); assert.equal(doc.getInstanceWatermark(), undefined)
    assert.equal(changes.length, 3); assert.ok(changes[0] < changes[1] && changes[1] < changes[2])
  } finally { stop(); studio.dispose() }
})

test('global watermark operations apply across documents without entering either content history or model revision', () => {
  const studio = new OfficeStudio({ document: model() }), first = new FDocument(studio, 'watermark-doc')
  studio.createDocument(model('other-doc'), false); const second = new FDocument(studio, 'other-doc'), api = FOffice.newAPI(studio), before = [state(studio, first), state(studio, second)]
  try {
    api.addWatermark('text', { content: 'Shared' }); studio.activateDocument(second.id)
    assert.deepEqual(first.getInstanceWatermark(), second.getInstanceWatermark())
    api.deleteWatermark(); assert.equal(first.getInstanceWatermark(), null); assert.equal(second.getInstanceWatermark(), null)
    assert.deepEqual([state(studio, first), state(studio, second)], before)
  } finally { studio.dispose() }
})

test('detached presentation reads and a second studio cannot modify another instance watermark', () => {
  const first = new OfficeStudio({ document: model() }), second = new OfficeStudio({ document: model('second-studio-doc') })
  try {
    FOffice.newAPI(first).addWatermark('text', { content: 'First' }); FOffice.newAPI(second).addWatermark('text', { content: 'Second' })
    const a = new FDocument(first, 'watermark-doc'), b = new FDocument(second, 'second-studio-doc'), detached = a.getInstanceWatermark()
    detached.config.text.content = 'Changed detached'
    assert.equal(a.getInstanceWatermark().config.text.content, 'First'); assert.equal(b.getInstanceWatermark().config.text.content, 'Second')
  } finally { first.dispose(); second.dispose() }
})

test('a closed document facade rejects presentation reads instead of retaining a stale owner', () => {
  const studio = new OfficeStudio({ document: model() }), doc = new FDocument(studio, 'watermark-doc')
  try {
    assert.equal(FOffice.newAPI(studio).disposeUnit(doc.id), true)
    assert.throws(() => doc.getInstanceWatermark()); assert.throws(() => doc.instanceWatermarkGeneration)
  } finally { studio.dispose() }
})
