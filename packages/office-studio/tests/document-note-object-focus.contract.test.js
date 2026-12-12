import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createPinia } from 'pinia'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { documentNoteImageLabel } from '../src/features/document/layout/document-note-image-label.ts'
import { hitTestDocumentNoteGlyph } from '../src/features/document/layout/document-note-hit.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, textTargets } from '../src/features/document/model/document-model.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-notes.ts'
import { documentNoteObjectPosition, documentNoteNavigationPosition, resolveDocumentNoteObjectFocus } from '../src/features/document/controllers/document-note-navigation.ts'
import { documentNoteArrivalCurrent, documentNoteCanvasRequestCurrent } from '../src/features/document/controllers/document-note-canvas.ts'
import { captureDocumentImageCanvasTarget, documentImageCanvasTargetCurrent } from '../src/features/document/controllers/document-image-canvas.ts'
import { captureDocumentDrawingUiTarget, documentDrawingUiTargetCurrent } from '../src/features/document/controllers/document-drawing-interaction.ts'
import { useDocumentInputStore } from '../src/features/document/stores/document-input-store.ts'
import { applyDocumentBlockHostModel, documentModelForBlockHost } from '../src/features/document/services/document-block-host.ts'
import { applyDocumentNoteImageCommand } from '../src/features/document/commands/document-image-commands.ts'

const permission = { documentId: 'illustrations', userId: 'reader' }
function fixture(kind = 'footnote') {
  const source = createBlankDocument(); source.id = permission.documentId
  source.blocks[0].runs[0].text = 'ABC'
  const point = { blockId: source.blocks[0].id, offset: 1 }, selection = { anchor: point, focus: point }
  const { host } = insertDocumentNote(source, selection, kind)
  const blocks = ['first', 'second'].map(id => ({ ...createParagraph(), type: 'image', id, runs: [], metadata: {
    image: { src: 'data:image/png;base64,AA==', width: 40, height: 30, alt: id, wrappingStyle: 'inline' } } }))
  const note = source[kind + 's'][host.noteId]
  note.content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks }).content
  const focus = { host, imageId: 'second' }, store = useDocumentInputStore(createPinia())
  const location = { kind: 'body', selection }
  store.select(source.id, location, 4)
  return { source, host, selection, note, focus, store, location }
}

for (const kind of ['footnote', 'endnote']) test(`${kind} block images are accessible without changing the authored tree`, () => {
  const { source, host, note, focus } = fixture(kind), original = structuredClone(source)
  assert.equal(documentNoteNavigationPosition(source, kind, host.noteId), undefined)
  assert.equal(documentNoteNavigationPosition(source, kind, host.noteId, true).selection.anchor.blockId, source.blocks[0].id)
  assert.equal(documentNoteObjectPosition(source, host, permission).imageId, 'first')
  assert.deepEqual(resolveDocumentNoteObjectFocus(source, focus, permission), focus)
  assert.equal(resolveDocumentNoteObjectFocus(source, focus, { ...permission, defaultAllow: false }), undefined)
  assert.equal(resolveDocumentNoteObjectFocus(source, { ...focus, imageId: 'gone' }, permission), undefined)
  assert.deepEqual(source, original)
  const model = documentModelForBlockHost(source, host, true)
  const command = { id: 'doc.command.update-image', imageId: 'second', patch: { alt: 'edited' } }
  assert.throws(() => applyDocumentNoteImageCommand(model, command, { ...permission, readOnly: true }))
  assert.equal(model.blocks[1].metadata.image.alt, 'second')
  applyDocumentNoteImageCommand(model, command, permission)
  applyDocumentBlockHostModel(source, host, model)
  assert.deepEqual(textTargets(model), [])
  assert.equal(source[kind + 's'][host.noteId].content.blocks[1].metadata.image.alt, 'edited')
  assert.deepEqual(source.blocks, original.blocks)
  source[kind + 's'][host.noteId].content.blocks.push(createParagraph('real'))
  assert.equal(resolveDocumentNoteObjectFocus(source, focus, permission), undefined)
  assert.ok(note.id)
})

test('only the matching object can renew after a single content revision and no text input can advance', () => {
  const { source: { id }, store, location, focus } = fixture()
  const before = store.get(id)
  assert.equal(store.selectNoteObject(id, focus, 4), true)
  const object = store.get(id)
  assert.equal(object.valid, false)
  assert.deepEqual(object.location, before.location)
  assert.deepEqual(object.marks, {})
  assert.equal(documentNoteArrivalCurrent(focus.host, before, object, 'second'), true)
  assert.equal(documentNoteArrivalCurrent(focus.host, before, object, 'first'), false)
  assert.equal(store.allowAdvance(id, location, 5, object.generation), false)
  assert.equal(store.completeInput(id, location, {}, 5, object.generation), false)
  object.noteObject.host.noteId = 'mutated'
  assert.deepEqual(store.get(id).noteObject, focus)
  store.invalidate(id)
  assert.equal(store.get(id).noteObject, undefined)
  assert.equal(store.allowAdvance(id, location, 5, object.generation), false)
  assert.equal(store.completeInput(id, location, {}, 5, object.generation), false)
  assert.equal(store.completeUnchangedSelection(id, { ...before, generation: object.generation }, 5), false)
  assert.equal(store.format(id, location, { bold: true }, 5), false)
  assert.equal(store.renewNoteObject(id, focus, 6, object.generation), false)
  assert.equal(store.renewNoteObject(id, { ...focus, imageId: 'first' }, 5, object.generation), false)
  assert.equal(store.renewNoteObject(id, focus, 5, object.generation), true)
  assert.equal(store.renewNoteObject(id, focus, 5, object.generation), false)
  const renewed = store.get(id)
  store.invalidate(id); store.select(id, location, 5)
  assert.equal(store.renewNoteObject(id, focus, 6, renewed.generation), false)
  assert.equal(store.get(id).valid, true)
})

test('switching objects rejects stale right click, toolbar, and delayed body navigation', () => {
  const { store, source, focus, host, selection } = fixture()
  store.selectNoteObject(source.id, focus, 4)
  const before = store.get(source.id), owner = {}, refs = [{ kind: 'image', id: 'second' }]
  const target = captureDocumentImageCanvasTarget(source, 'second', selection, host, before)
  const toolbar = captureDocumentDrawingUiTarget(owner, source, refs, selection, permission.userId, host, before)
  const request = { type: 'body', source, originHost: host, inputSession: before, point: selection.focus }
  const current = () => {
    const context = { source, host, owner, selection, refs, permission, userId: permission.userId, model: documentModelForBlockHost(source, host),
      session: store.get(source.id), requireSession: true }
    return [documentNoteCanvasRequestCurrent(request, context), documentImageCanvasTargetCurrent(target, context), documentDrawingUiTargetCurrent(toolbar, context)]
  }
  assert.deepEqual(current(), [true, true, true])
  store.selectNoteObject(source.id, { host, imageId: 'first' }, 4)
  assert.deepEqual(current(), [false, false, false])
  store.selectNoteObject(source.id, focus, 4)
  assert.deepEqual(current(), [false, false, false])
})

for (const kind of ['footnote', 'endnote']) test(`${kind} removal reconciles the graph and keeps the body drawing root`, () => {
  const { source, host, note } = fixture(kind)
  const other = { ...structuredClone(note.content.blocks[0]), id: 'body-image' }
  source.blocks.push(other)
  const ref = id => ({ kind: 'image', id })
  source.drawingState = { version: 1, revision: 8, rootOrder: ['body-image', 'first', 'second'].map(ref), groups: [] }
  for (const imageId of ['second', 'first']) {
    const scoped = documentModelForBlockHost(source, host, true)
    applyDocumentNoteImageCommand(scoped, { id: 'doc.command.remove-image', imageId }, permission)
    applyDocumentBlockHostModel(source, host, scoped)
    assert.equal(source.drawingState.rootOrder.some(entry => entry.id === imageId), false)
    assert.equal(resolveDocumentNoteObjectFocus(source, { host, imageId }, permission), undefined)
    if (imageId === 'second') assert.equal(documentNoteObjectPosition(source, host, permission).imageId, 'first')
  }
  assert.deepEqual(source.drawingState.rootOrder, [ref('body-image')])
  assert.equal(source.blocks.at(-1), other)
  assert.ok(documentNoteNavigationPosition(source, kind, host.noteId))
})

test('an intervening focus reset revokes a pending note renewal even with unchanged revision', () => {
  const { source: { id }, store, focus } = fixture()
  store.selectNoteObject(id, focus, 4)
  const { generation } = store.get(id)
  store.invalidate(id)
  store.clearMarks(id)
  assert.equal(store.renewNoteObject(id, focus, 5, generation), false)
  assert.equal(store.get(id).noteObject, undefined)
})

for (const kind of ['footnote', 'endnote']) test(`${kind} leading image label belongs to the first picture and does not create a caret`, () => {
  const { source, note, host } = fixture(kind)
  note.showBodyReference = true
  const before = structuredClone(source), measure = { measure: text => [...text].length * 6 }
  const fragments = layout => layout.auxiliaryContent.filter(item => item.host.kind === 'note' && item.host.noteId === host.noteId)
  const layout = layoutDocument(source, measure), content = fragments(layout)
  assert.deepEqual(content.flatMap(item => item.lines), [])
  const images = content.flatMap(item => item.images), marked = images.filter(image => image.noteBodyLabel)
  assert.deepEqual(marked.map(image => image.blockId), ['first'])
  const image = marked[0], { glyph } = documentNoteImageLabel(image)
  assert.ok(glyph.x + glyph.width <= image.x + 1e-6)
  const hit = hitTestDocumentNoteGlyph(layout, glyph.x + glyph.width / 2, glyph.y + glyph.height / 2)
  assert.equal(hit.noteId, host.noteId)
  assert.equal(hit.noteKind, kind)
  assert.equal(hit.role, 'bodyLabel')
  assert.equal(hitTestDocumentNoteGlyph(layout, image.x + image.width / 2, image.y + image.height / 2), undefined)
  assert.deepEqual(source, before)
  note.showBodyReference = false
  assert.equal(fragments(layoutDocument(source, measure)).flatMap(item => item.images).some(item => item.noteBodyLabel), false)
})
