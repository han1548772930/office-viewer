import { expect, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-notes.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { resolveDocumentImageEditorTarget } from '../src/api/document-image-commands.ts'
import { EDIT_DOCUMENT_NOTE_IMAGE_COMMAND } from '../src/api/document-note-object.ts'

for (const kind of ['footnote', 'endnote']) test(`focus and edit a textless ${kind} without borrowing the body selection`, t => {
  const model = createBlankDocument(); model.id = 'note-focus'
  model.blocks[0].runs[0].text = 'Body'
  const at = { blockId: model.blocks[0].id, offset: 1 }, body = { anchor: at, focus: at }
  const { host } = insertDocumentNote(model, body, kind)
  const content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [{ ...createParagraph(''), id: 'photo', type: 'image', runs: [],
    metadata: { image: { src: 'data:image/png;base64,AA==', alt: 'before', width: 50, height: 40, wrappingStyle: 'inFrontOfText' } } }] }).content
  model[kind + 's'][host.noteId].content = content
  const studio = new OfficeStudio({ document: model }); t.onTestFinished(() => studio.dispose())
  studio.activateDocument(model.id)
  const doc = new FDocument(studio, model.id), focus = { host, imageId: 'photo' }
  doc.setInputSelection(body)
  expect(doc.setNoteObjectFocus({ ...focus, imageId: 'absent' })).toBe(false)
  expect(doc.setNoteObjectFocus(focus)).toBe(true)
  expect(doc.getInputState()).toMatchObject({ valid: false, marks: {}, noteObject: focus })
  const target = resolveDocumentImageEditorTarget(doc, {}, 'crop')
  expect(target.selection).toBeUndefined()
  expect(target.noteObject).toEqual(focus)
  expect(() => resolveDocumentImageEditorTarget(doc, {}, 'insert')).toThrow()
  const picture = doc.getImage('photo', target.segmentId)
  const replace = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === EDIT_DOCUMENT_NOTE_IMAGE_COMMAND) event.params.command.imageId = 'elsewhere'
  })
  expect(() => picture.update({ alt: 'invalid' })).toThrow()
  replace.dispose()
  expect(picture.update({ alt: 'after' })).toBe(true)
  expect(picture.getImage().alt).toBe('after')
  expect(doc.getInputState().noteObject).toEqual(focus)
  const move = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === EDIT_DOCUMENT_NOTE_IMAGE_COMMAND) doc.setInputSelection(body)
  })
  expect(() => picture.update({ alt: 'stale' })).toThrow()
  move.dispose()
  expect(doc.getInputState().noteObject).toBeUndefined()
  expect(doc.undo()).toBe(true)
  expect(picture.getImage().alt).toBe('before')
  expect(doc.redo()).toBe(true)
  expect(picture.getImage().alt).toBe('after')
})
