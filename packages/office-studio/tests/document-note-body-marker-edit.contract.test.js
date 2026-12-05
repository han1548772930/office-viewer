import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun, runText } from '../src/features/document/model/document-model.ts'
import { documentNoteBodyMarkers } from '../src/features/document/model/document-note-body-marker.ts'
import { replaceSelectionText } from '../src/features/document/services/document-text-replacement.ts'

const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
function fixture() {
  const model = createBlankDocument(), block = createParagraph('A🙂BC'); block.id = 'note-body'
  block.metadata.officeNoteBodyMarkers = { version: 1, kind: 'footnote', markers: [
    { id: 'middle', offset: 3, noteReferenceCount: 0, source: { version: 1, sourceXml: `<w:footnoteRef xmlns:w="${word}"/>`,
      sourceFormat: { version: 1, propertiesXml: '<w:rPr/>', namespaces: { w: word } } } },
  ] }
  model.blocks = [block]
  return model
}
const selection = (start, end = start) => ({ anchor: { blockId: 'note-body', offset: start }, focus: { blockId: 'note-body', offset: end } })

test('ordinary text replacement moves native body marker coordinates even without fields or bookmarks', () => {
  const model = fixture()
  replaceSelectionText(model, selection(0), 'Prefix ')
  assert.equal(runText(model.blocks[0].runs), 'Prefix A🙂BC')
  assert.equal(documentNoteBodyMarkers(model.blocks[0])[0].offset, 10)
  replaceSelectionText(model, selection(10), 'X')
  assert.equal(documentNoteBodyMarkers(model.blocks[0])[0].offset, 10, 'typing at the mark enters text after it')
  replaceSelectionText(model, selection(8, 12), '')
  assert.deepEqual(documentNoteBodyMarkers(model.blocks[0]), [], 'removing surrounding content removes an interior decoration point')
  assert.equal(model.blocks[0].metadata.officeNoteBodyMarkers.version, 1, 'explicit empty ownership suppresses legacy regeneration')
})

test('paragraph splitting and joining preserve the actual body mark rather than copying it into both paragraphs', () => {
  const model = fixture()
  replaceSelectionText(model, selection(1), '\n')
  assert.equal(model.blocks.length, 2)
  assert.deepEqual(documentNoteBodyMarkers(model.blocks[0]), [])
  assert.equal(documentNoteBodyMarkers(model.blocks[1])[0].offset, 2)
  replaceSelectionText(model, { anchor: { blockId: model.blocks[0].id, offset: 1 }, focus: { blockId: model.blocks[1].id, offset: 0 } }, '')
  assert.equal(model.blocks.length, 1); assert.equal(runText(model.blocks[0].runs), 'A🙂BC')
  assert.deepEqual(documentNoteBodyMarkers(model.blocks[0]).map(marker => [marker.id, marker.offset]), [['middle', 3]])
})

test('inserting an empty note reference keeps a body marker at its side of the same UTF-16 offset', () => {
  const model = fixture(), block = model.blocks[0]
  const reference = { ...createRun(''), metadata: { note: { type: 'endnote', noteId: 'nested' } } }
  replaceSelectionText(model, selection(3), '', undefined, {}, [reference])
  assert.equal(documentNoteBodyMarkers(block)[0].offset, 3)
  assert.equal(documentNoteBodyMarkers(block)[0].noteReferenceCount, 0)
  assert.equal(block.runs.filter(run => run.metadata?.note?.noteId === 'nested').length, 1)
})
