import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { insertDocumentNote, noteReferencePoint } from '../src/features/document/notes/document-notes.ts'
import { resolveDocumentNoteNavigationRequest as request, documentNoteNavigationPosition as position } from '../src/features/document/controllers/document-note-navigation.ts'

for (const kind of ['footnote', 'endnote']) test(`navigate-footnote resolves ${kind} from the body and returns from the active story`, () => {
  const model = createBlankDocument(); model.id = 'notes'
  model.blocks[0].runs[0].text = 'ab'
  const point = { blockId: model.blocks[0].id, offset: 1 }
  const { note, host } = insertDocumentNote(model, { anchor: point, focus: point }, kind)
  const noteId = note.id, explicit = { unitId: model.id, noteId }
  assert.deepEqual(request(model, explicit), { kind, noteId, toReference: false })
  assert.deepEqual(request(model, undefined, host), { kind, noteId, toReference: true })
  assert.deepEqual(request(model, { toReference: false }, host), { kind, noteId, toReference: false })
  assert.deepEqual(position(model, kind, noteId, true).selection.focus, noteReferencePoint(model, note))
  assert.equal(position(model, kind, noteId).selection.focus.offset, 0)
  for (const patch of [{ unitId: 'other' }, { kind: kind === 'footnote' ? 'endnote' : 'footnote' }, { noteId: '' },
    { noteId: 'gone' }, { noteId: null }, { toReference: 1 }]) assert.equal(request(model, { ...explicit, ...patch }, host), undefined)
  model.metadata = { univerDocumentSource: { snapshot: { documentStyle: { documentFlavor: 2 } } } }
  assert.equal(request(model, explicit), undefined)
  model.metadata = {}; model.blocks[0].runs = []
  assert.equal(request(model, explicit), undefined)
  assert.deepEqual(position(model, kind, noteId).host, host)
})
