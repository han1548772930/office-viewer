import { adjacentDocumentNote, DocumentNoteNavigationMemory } from '../src/features/document/controllers/document-note-navigation.ts'
import { getDocumentNotesInReferenceOrder } from '../src/features/document/notes/document-note-references.ts'
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { insertDocumentNote, noteReferencePoint } from '../src/features/document/notes/document-notes.ts'
import { resolveDocumentNoteNavigationRequest as request, documentNoteNavigationPosition as position } from '../src/features/document/controllers/document-note-navigation.ts'
import { documentEditingBlockHost, documentBlockHostId, sameDocumentBlockHost } from '../src/features/document/model/document-block-host.ts'

test('shared native note IDs need an explicit kind and resolve to the correct reference', () => {
  const model = createBlankDocument(), paragraph = model.blocks[0], template = paragraph.runs[0]
  const marker = kind => ({ ...template, text: '', id: kind, metadata: { noteReference: { kind, noteId: '7' } } })
  paragraph.runs = [marker('footnote'), { ...template, text: 'ab' }, marker('endnote')]
  model.footnotes = { 7: { id: '7', text: 'Footnote', referenceRunId: 'footnote' } }
  model.endnotes = { 7: { id: '7', text: 'Endnote', referenceRunId: 'endnote' } }
  assert.equal(request(model, { noteId: '7' }), undefined)
  assert.equal(request(model, { noteId: '7', kind: 'footnotes' }), undefined)
  for (const [kind, offset] of [['footnote', 0], ['endnote', 2]]) {
    assert.deepEqual(request(model, { noteId: '7', kind }), { kind, noteId: '7', toReference: false })
    assert.equal(position(model, kind, '7', true).selection.focus.offset, offset)
  }
})

test('stored editing hosts distinguish dormant note decorations from active ones and reject invalid addresses', () => {
  const model = createBlankDocument()
  const read = host => {
    model.metadata = { documentEditingBlockHost: JSON.parse(JSON.stringify(host)) }
    return documentEditingBlockHost(model)
  }
  const active = { kind: 'noteDecoration', noteKind: 'footnote', decoration: 'separator' }
  const dormant = { ...active, dormantIndex: 0 }
  assert.equal(documentBlockHostId(read(active)), 'noteDecoration:footnote:separator:active')
  assert.equal(documentBlockHostId(read(dormant)), 'noteDecoration:footnote:separator:0')
  assert.equal(sameDocumentBlockHost(read(active), read(dormant)), false)
  assert.equal(sameDocumentBlockHost(read(dormant), dormant), true)
  for (const invalid of [{ kind: 'body' }, { noteKind: 'footnotes' }, { decoration: 'other' },
    { dormantIndex: -1 }, { dormantIndex: 0.5 }, { dormantIndex: '0' }]) {
    assert.equal(read({ ...active, ...invalid }), undefined)
  }
})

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

for (const kind of ['footnote', 'endnote']) test(`${kind} navigation retains native run order at a shared zero-width boundary`, () => {
  const model = createBlankDocument(), paragraph = model.blocks[0], template = paragraph.runs[0]
  const notes = {}, memory = new DocumentNoteNavigationMemory()
  model[kind + 's'] = notes
  const marker = id => ({ ...template, text: '', id: `ref-${id}`, metadata: { noteReference: { kind, noteId: id } } })
  paragraph.runs = [{ ...template, text: 'A' }, marker('9'), marker('2'), marker('4'), { ...template, id: 'tail', text: 'B' }]
  for (const id of ['4', '2', '9']) notes[id] = { id, text: id, referenceRunId: `ref-${id}` }
  const at = offset => ({ anchor: { blockId: paragraph.id, offset }, focus: { blockId: paragraph.id, offset } })
  const jump = (noteId, direction) => adjacentDocumentNote(model, kind, direction,
    { selection: at(0), host: { kind: 'note', noteKind: kind, noteId } }, memory)
  assert.deepEqual(getDocumentNotesInReferenceOrder(model, kind).map(item => item.id), ['9', '2', '4'])
  assert.equal(jump('2', 'previous'), '9'); assert.equal(jump('2', 'next'), '4')
  assert.equal(jump('9', 'previous'), undefined); assert.equal(jump('4', 'next'), undefined)
  assert.equal(adjacentDocumentNote(model, kind, 'previous', { selection: at(2) }, memory), '4')
  assert.equal(adjacentDocumentNote(model, kind, 'next', { selection: at(1) }, memory), undefined)
  assert.equal(adjacentDocumentNote(model, kind, 'next', { selection: at(0) }, memory), '9')
})

test('returning to body resets both note origins before switching note kind', () => {
  const model = createBlankDocument(), paragraph = model.blocks[0], template = paragraph.runs[0]
  model.id = 'note-origin'
  const marker = (kind, id) => ({ ...template, text: '', id: `ref-${id}`, metadata: { noteReference: { kind, noteId: id } } })
  paragraph.runs = [{ ...template, text: 'A' }, marker('footnote', 'a'), { ...template, id: 'b1', text: 'B' },
    marker('endnote', 'end'), { ...template, id: 'c1', text: 'C' }, marker('footnote', 'b')]
  const note = id => ({ id, text: id, referenceRunId: `ref-${id}` })
  model.footnotes = { a: note('a'), b: note('b') }; model.endnotes = { end: note('end') }
  const memory = new DocumentNoteNavigationMemory(), point = { blockId: paragraph.id, offset: 0 }
  const selection = { anchor: point, focus: point }
  const visit = (noteKind, noteId) => ({ selection, host: { kind: 'note', noteKind, noteId } })
  const end = visit('endnote', 'end')
  memory.observe(model, visit('footnote', 'a')); memory.observe(model, end)
  assert.equal(adjacentDocumentNote(model, 'footnote', 'next', end, memory), 'b')
  memory.observe(model, { selection }); memory.observe(model, end)
  assert.equal(adjacentDocumentNote(model, 'footnote', 'next', end, memory), 'a')
  assert.equal(memory.get(model).footnote, undefined)
})
