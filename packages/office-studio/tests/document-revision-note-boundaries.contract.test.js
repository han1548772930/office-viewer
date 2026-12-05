import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, runText } from '../src/features/document/model/document-model.ts'
import { documentRevisionState, reconcileDocumentRevisionsAfterEdit, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { documentNoteReferenceOffsets } from '../src/features/document/model/document-note-boundary.ts'
import { createDocumentRevisionPreview, resolveDocumentRevisions } from '../src/features/document/services/document-review.ts'
import { replaceSelectionText } from '../src/features/document/services/document-text-replacement.ts'
import { nativeDocumentRevisionBoundaries } from '../src/parser/document-native-revision-boundaries.ts'
import { applyImportedDocumentRevisions } from '../src/parser/document-native-revisions.ts'

// Implementation drafts only. Browser and native file acceptance are deferred.
const actor = { documentId: 'notes', userId: 'author', author: 'Mira', date: '2026-12-05T01:02:00Z' }
const selection = (start, end = start) => ({ anchor: { blockId: 'p', offset: start }, focus: { blockId: 'p', offset: end } })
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
