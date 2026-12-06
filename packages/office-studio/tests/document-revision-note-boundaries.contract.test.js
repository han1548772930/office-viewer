import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, marksAtPoint, runText } from '../src/features/document/model/document-model.ts'
import { documentRevisionState, rebaseDocumentRevisionsForEdit, reconcileDocumentRevisionsAfterEdit, setDocumentRevisionState,
  splitDocumentRevisionsAtBodyMarkers } from '../src/features/document/model/document-revisions.ts'
import { documentNoteReferenceOffsets } from '../src/features/document/model/document-note-boundary.ts'
import { createDocumentRevisionPreview, resolveDocumentRevisions } from '../src/features/document/services/document-review.ts'
import { replaceSelectionText } from '../src/features/document/services/document-text-replacement.ts'
import { nativeDocumentRevisionBoundaries } from '../src/parser/document-native-revision-boundaries.ts'
import { applyImportedDocumentRevisions } from '../src/parser/document-native-revisions.ts'
import { deleteDocumentNote, insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { documentRunStyleAt } from '../src/features/document/model/document-run-range.ts'

// Implementation drafts only. Browser and native file acceptance are deferred.
const actor = { documentId: 'notes', userId: 'author', author: 'Mira', date: '2026-12-05T01:02:00Z' }
const selection = (start, end = start) => ({ anchor: { blockId: 'p', offset: start }, focus: { blockId: 'p', offset: end } })
const markerSource = { version: 1, sourceXml: '<w:footnoteRef/>', sourceFormat: { version: 1, propertiesXml: '<w:rPr/>',
  namespaces: { w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main' } } }
function fixture() {
  const model = createBlankDocument(); model.id = actor.documentId
  const block = createParagraph(''); block.id = 'p'
  block.runs = [createRun('L'), { ...createRun(''), id: 'note-reference', metadata: { note: { type: 'footnote', noteId: 'n' } } }, createRun('R')]
  model.blocks = [block]; model.footnotes = { n: { id: 'n', text: 'Note', customMark: '', referenceBlockId: 'p', referenceRunId: 'note-reference' } }
  return model
}

test('rejecting adjacent insertions keeps an empty note between the restored left and right text', () => {
  const model = fixture()
  setDocumentRevisionState(model, { version: 1, tracking: false, unresolved: [], changes: [
    { id: 'left', blockId: 'p', kind: 'insertion', author: 'Mira', startOffset: 0, endOffset: 1, startNoteReferenceCount: 0, endNoteReferenceCount: 0 },
    { id: 'right', blockId: 'p', kind: 'insertion', author: 'Mira', startOffset: 1, endOffset: 2, startNoteReferenceCount: 1, endNoteReferenceCount: 1 },
    { id: 'old-left', blockId: 'p', kind: 'deletion', author: 'Mira', startOffset: 0, endOffset: 0,
      startNoteReferenceCount: 0, endNoteReferenceCount: 0, runs: [createRun('Before')] },
    { id: 'old-right', blockId: 'p', kind: 'deletion', author: 'Mira', startOffset: 1, endOffset: 1,
      startNoteReferenceCount: 1, endNoteReferenceCount: 1, runs: [createRun('After')] },
  ] })
  const expected = [{ runId: 'note-reference', startOffset: 6, endOffset: 6 }]
  const preview = createDocumentRevisionPreview(model, 'original')
  assert.equal(runText(preview.blocks[0].runs), 'BeforeAfter')
  assert.deepEqual(documentNoteReferenceOffsets(preview.blocks[0].runs), expected)
  resolveDocumentRevisions(model, 'reject', { all: true }, actor)
  assert.equal(runText(model.blocks[0].runs), 'BeforeAfter')
  assert.deepEqual(documentNoteReferenceOffsets(model.blocks[0].runs), expected)
  assert.equal(documentRevisionState(model).changes.length, 0)
})

test('typing explicitly after an empty note produces a rejectable revision and preserves an older change before it', () => {
  const before = fixture()
  setDocumentRevisionState(before, { version: 1, tracking: true, unresolved: [], changes: [
    { id: 'left-deleted', kind: 'deletion', blockId: 'p', startOffset: 1, endOffset: 1,
      startNoteReferenceCount: 0, endNoteReferenceCount: 0, author: 'Alix', runs: [createRun('old')] },
  ] })
  const after = cloneModel(before)
  replaceSelectionText(after, selection(1), 'new', undefined, { sourceNoteRanks: { start: 1, end: 1 } })
  reconcileDocumentRevisionsAfterEdit(before, after, actor)
  assert.deepEqual(documentNoteReferenceOffsets(after.blocks[0].runs), [{ runId: 'note-reference', startOffset: 1, endOffset: 1 }])
  const pending = documentRevisionState(after).changes
  assert.equal(pending.find(change => change.id === 'left-deleted').startOffset, 1)
  assert.deepEqual(pending.filter(change => change.kind === 'insertion').map(change => [change.startOffset, change.endOffset, change.startNoteReferenceCount]), [[1, 4, 1]])
  resolveDocumentRevisions(after, 'reject', { id: pending.find(change => change.kind === 'insertion').id }, actor)
  assert.equal(runText(after.blocks[0].runs), 'LR')
  assert.equal(documentRevisionState(after).changes[0].startNoteReferenceCount, 0)
})

test('removing a zero-width marker rebases pending changes by the removed marker count', () => {
  const model = createBlankDocument(); model.blocks = [{ ...createParagraph('AB'), id: 'p' }]
  model.blocks[0].metadata.officeNoteBodyMarkers = { version: 1, kind: 'footnote', markers: [
    { id: 'first', offset: 1, noteReferenceCount: 0, source: markerSource },
    { id: 'second', offset: 1, noteReferenceCount: 0, source: markerSource },
  ] }
  replaceSelectionText(model, selection(1), '', undefined, { sourceBodyMarkerCounts: { start: 0, end: 1 } })
  assert.deepEqual(model.blocks[0].metadata.officeNoteBodyMarkers.markers.map(marker => marker.id), ['second'])
  assert.equal(runText(model.blocks[0].runs), 'AB')
  const changes = rebaseDocumentRevisionsForEdit([
    { id: 'middle', kind: 'deletion', blockId: 'p', author: 'Mira', startOffset: 1, endOffset: 1,
      startBodyMarkerCount: 1, endBodyMarkerCount: 1, runs: [createRun('middle')] },
    { id: 'after', kind: 'insertion', blockId: 'p', author: 'Mira', startOffset: 1, endOffset: 2,
      startBodyMarkerCount: 2, endBodyMarkerCount: 2 },
  ], { beforeStart: 1, beforeEnd: 1, afterStart: 1, afterEnd: 1, startBodyMarkerCount: 0, endBodyMarkerCount: 1,
    afterEndBodyMarkerCount: 0 })
  assert.deepEqual(changes.map(change => [change.id, change.startBodyMarkerCount, change.endBodyMarkerCount]),
    [['middle', 0, 0], ['after', 1, 1]])
})

test('splitting a pending addition around duplicate decorations preserves every text unit and rejects without removing markers', () => {
  const model = createBlankDocument(); model.id = actor.documentId
  const block = { ...createParagraph('A😀B'), id: 'p' }; model.blocks = [block]
  block.metadata.officeNoteBodyMarkers = { version: 1, kind: 'footnote', markers: [
    { id: 'first', offset: 1, noteReferenceCount: 0, source: markerSource },
    { id: 'second', offset: 1, noteReferenceCount: 0, source: markerSource },
  ] }
  const changes = splitDocumentRevisionsAtBodyMarkers(block, [{ id: 'addition', kind: 'insertion', blockId: 'p', author: 'Mira',
    startOffset: 0, endOffset: 4 }])
  assert.deepEqual(changes.map(change => [change.startOffset, change.endOffset, change.startBodyMarkerCount, change.endBodyMarkerCount]),
    [[0, 1, 0, 0], [1, 4, 2, 2]])
  assert.equal(changes[0].id, 'addition'); assert.notEqual(changes[1].id, 'addition')
  setDocumentRevisionState(model, { version: 1, tracking: false, unresolved: [], changes })
  resolveDocumentRevisions(model, 'reject', { all: true }, actor)
  assert.equal(runText(model.blocks[0].runs), '')
  assert.deepEqual(model.blocks[0].metadata.officeNoteBodyMarkers.markers.map(marker => [marker.id, marker.offset]), [['first', 0], ['second', 0]])
})

test('note insertion transfers its atomic edit journal and rebases pending text through full automatic labels', () => {
  const before = createBlankDocument(); before.id = actor.documentId
  before.blocks = [{ ...createParagraph(''), id: 'p', runs: [] }]; before.footnotes = {}
  for (let number = 1; number <= 10; number++) {
    const id = 'n' + number, run = { ...createRun(String(number)), id: 'ref-' + id, metadata: { note: { type: 'footnote', noteId: id } } }
    before.blocks[0].runs.push(run)
    before.footnotes[id] = { id, text: 'Note ' + number, referenceBlockId: 'p', referenceRunId: run.id }
  }
  before.blocks[0].runs.push(createRun('TAIL'))
  setDocumentRevisionState(before, { version: 1, tracking: false, unresolved: [], changes: [{ id: 'tail', kind: 'insertion',
    blockId: 'p', author: 'Mira', startOffset: 11, endOffset: 15, startNoteReferenceCount: 10, endNoteReferenceCount: 10 }] })
  const after = cloneModel(before)
  insertDocumentNote(after, selection(0), 'footnote', { noteId: 'new-note', text: 'New note' })
  reconcileDocumentRevisionsAfterEdit(before, after, actor)
  assert.deepEqual(documentRevisionState(after).changes.map(change => [change.id, change.startOffset, change.endOffset, change.startNoteReferenceCount]),
    [['tail', 13, 17, 11]])
  assert.equal(after.blocks[0].runs.find(run => run.id === 'ref-n10').text, '11')
  resolveDocumentRevisions(after, 'reject', { id: 'tail' }, actor)
  assert.equal(runText(after.blocks[0].runs), '1234567891011')
  assert.equal(Object.keys(after.footnotes).length, 11)
})

test('deleting an empty reference rebases its two sides even when paragraph text is unchanged', () => {
  const before = fixture()
  setDocumentRevisionState(before, { version: 1, tracking: false, unresolved: [], changes: [
    { id: 'left', kind: 'deletion', blockId: 'p', author: 'Mira', startOffset: 1, endOffset: 1,
      startNoteReferenceCount: 0, endNoteReferenceCount: 0, runs: [createRun('x')] },
    { id: 'right', kind: 'insertion', blockId: 'p', author: 'Mira', startOffset: 1, endOffset: 2,
      startNoteReferenceCount: 1, endNoteReferenceCount: 1 },
  ] })
  const after = cloneModel(before)
  deleteDocumentNote(after, 'footnote', 'n')
  reconcileDocumentRevisionsAfterEdit(before, after, actor)
  assert.equal(runText(after.blocks[0].runs), 'LR')
  assert.deepEqual(documentRevisionState(after).changes.map(change => [change.id, change.startNoteReferenceCount, change.endNoteReferenceCount]),
    [['left', 0, 0], ['right', 0, 0]])
  resolveDocumentRevisions(after, 'reject', { all: true }, actor)
  assert.equal(runText(after.blocks[0].runs), 'Lx')
  assert.equal(after.footnotes.n, undefined)
})

test('typing and note insertion styles never inherit another note or body marker identity', () => {
  const model = createBlankDocument(); model.blocks = [{ ...createParagraph('X'), id: 'p' }]
  model.blocks[0].runs[0].metadata = { note: { type: 'footnote', noteId: 'n' }, footnoteId: 'n', endnoteId: 'e',
    noteBodyMarker: 'footnote', officeNoteBodyMarkerSource: { version: 1 }, authoredDecoration: 'keep' }
  for (const style of [marksAtPoint(model, { blockId: 'p', offset: 1 }), documentRunStyleAt(model.blocks[0].runs, 1)]) {
    assert.deepEqual(style.metadata, { authoredDecoration: 'keep' })
  }
})

function nativeFixture() {
  const model = fixture(), block = model.blocks[0]
  block.runs[1].text = '1'; delete model.footnotes.n.customMark
  block.runs.forEach((run, index) => { run.metadata = { ...run.metadata, officeParsedRunSource: { version: 1, index } } })
  block.metadata.source = { details: { inlines: [
    { type: 'text', text: 'L' }, { type: 'text', text: '', noteReference: { kind: 'footnote', nativeId: 7 } }, { type: 'text', text: 'R' },
  ] } }
  return model
}

test('native child positions prove either side of an empty source reference before expanding its automatic label', () => {
  const block = nativeFixture().blocks[0]
  assert.deepEqual(nativeDocumentRevisionBoundaries(block, { childStart: 1, childEnd: 1 }, { start: 1, end: 1 }),
    { startOffset: 1, endOffset: 1, startNoteReferenceCount: 0, endNoteReferenceCount: 0 })
  assert.deepEqual(nativeDocumentRevisionBoundaries(block, { childStart: 2, childEnd: 2 }, { start: 1, end: 1 }),
    { startOffset: 2, endOffset: 2, startNoteReferenceCount: 1, endNoteReferenceCount: 1 })
  assert.equal(nativeDocumentRevisionBoundaries(block, {}, { start: 1, end: 1 }), undefined)
  assert.equal(nativeDocumentRevisionBoundaries(block, { childStart: 99, childEnd: 99 }, { start: 1, end: 1 }), undefined)
})

test('native insertion promotion uses the verified source projection rather than display offsets', () => {
  const model = nativeFixture()
  applyImportedDocumentRevisions(model, { version: 1, tracking: false, revisions: [{
    id: 'native', kind: 'insertion', scope: 'text', author: 'Mira', text: 'R', childStart: 2, childEnd: 3,
    sourceRefs: [{ nodeId: 'p', partName: 'word/document.xml', story: 'body', start: 1, end: 2, offsetEncoding: 'utf-16' }],
  }] }, (run, id) => ({ ...run, id }))
  assert.equal(documentRevisionState(model).unresolved.length, 0)
  assert.deepEqual(documentRevisionState(model).changes.map(change => [change.startOffset, change.endOffset, change.startNoteReferenceCount]), [[2, 3, 1]])
  resolveDocumentRevisions(model, 'reject', { all: true }, actor)
  assert.equal(runText(model.blocks[0].runs), 'L1')
  assert.equal(model.blocks[0].runs.find(run => run.id === 'note-reference').metadata.note.noteId, 'n')
})

test('native body-marker witnesses distinguish a deletion before decoration from one after it', () => {
  const block = createParagraph('AB'); block.id = 'p'
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  block.metadata.officeNoteBodyMarkers = { version: 1, kind: 'footnote', markers: [{ id: 'mark', offset: 1, noteReferenceCount: 0,
    source: { version: 1, sourceXml: `<w:footnoteRef xmlns:w="${word}"/>`, sourceFormat: { version: 1, propertiesXml: '<w:rPr/>', namespaces: { w: word } } } }] }
  const witness = { id: 'r', startOffset: 1, endOffset: 1, startNoteReferenceCount: 0, endNoteReferenceCount: 0, bodyMarkerTotal: 1 }
  assert.equal(nativeDocumentRevisionBoundaries(block, { id: 'r' }, { start: 1, end: 1 }), undefined)
  for (const count of [0, 1]) assert.equal(nativeDocumentRevisionBoundaries(block, { id: 'r' }, { start: 1, end: 1 }, {
    ...witness, startBodyMarkerCount: count, endBodyMarkerCount: count,
  }).startBodyMarkerCount, count)
  assert.equal(nativeDocumentRevisionBoundaries(block, { id: 'r' }, { start: 1, end: 1 }, {
    ...witness, bodyMarkerTotal: 2, startBodyMarkerCount: 0, endBodyMarkerCount: 0,
  }), undefined)
})
