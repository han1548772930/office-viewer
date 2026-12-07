import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, runText } from '../src/features/document/model/document-model.ts'
import { documentRevisionState, reconcileDocumentRevisionsAfterEdit, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { documentRevisionParagraphBoundaries, documentRevisionParagraphBoundary, mapDocumentRevisionBlockBoundary } from '../src/features/document/model/document-revision-block-boundaries.ts'
import { documentNoteBodyMarkerCollection } from '../src/features/document/model/document-note-body-marker.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { documentNoteReferenceRecords } from '../src/features/document/notes/document-note-references.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { prepareDocumentNoteMutation } from '../src/features/document/notes/document-note-mutations.ts'
import { applyDocumentBlockHostModel, documentModelForStoredBlockHost } from '../src/features/document/services/document-block-host.ts'
import { deleteDocumentPublicRangePlan } from '../src/features/document/services/document-public-range-mutation.ts'
import { replaceSelectionText } from '../src/features/document/services/document-text-replacement.ts'
import { createDocumentRevisionPreview, readDocumentReview, resolveDocumentRevisions } from '../src/features/document/services/document-review.ts'

// Deferred contracts: model/review and native roundtrip run in unified validation.
const actor = { documentId: 'note-source-deletion', userId: 'author', author: 'Mira', date: '2026-12-06T08:00:00Z' }
const headerHost = { kind: 'story', sectionId: 'first', story: 'header' }
const at = (blockId, offset) => ({ anchor: { blockId, offset }, focus: { blockId, offset } })
const reference = (model, kind = 'footnote') => documentNoteReferenceRecords(model).find(entry => entry.kind === kind && entry.note.id === 'n')
const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const markerSource = { version: 1, sourceXml: `<w:footnoteRef xmlns:w="${word}"/>`,
  sourceFormat: { version: 1, propertiesXml: '<w:rPr><w:b/></w:rPr>', namespaces: { w: word } } }
const marker = (id, offset = 0, noteReferenceCount = 0) => ({ id, offset, noteReferenceCount, source: cloneModel(markerSource) })

function fixture(kind = 'footnote', customMark = '') {
  const model = createBlankDocument(); model.id = actor.documentId
  model.blocks = [{ ...createParagraph('abcdef'), id: 'source' }, { ...createParagraph('🙂target'), id: 'target' }]
  insertDocumentNote(model, at('source', 3), kind, { noteId: 'n', text: 'Owned note', customMark })
  const header = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [{ ...createParagraph('Header'), id: 'header' }] }).content
  model.sectionHeaderFooters = { first: { header: 'Header', storyContent: { header }, linkToPrevious: false } }
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  const plan = prepareDocumentNoteMutation(model, { type: 'move', kind, noteId: 'n', destination: { blockId: 'header', offset: 2, host: headerHost } }, actor)
  reconcileDocumentRevisionsAfterEdit(model, plan.model, actor)
  return plan.model
}

function edit(before, mutate) {
  const after = cloneModel(before); mutate(after)
  reconcileDocumentRevisionsAfterEdit(before, after, { ...actor, trackingOverride: false })
  return after
}

for (const [kind, mark] of [['footnote', ''], ['endnote', '※']]) {
  for (const preserveEndParagraph of [false, true]) test(`${kind} rejects its move after ${preserveEndParagraph ? 'public CR' : 'keyboard'} source deletion`, () => {
    const before = fixture(kind, mark), noteBody = cloneModel(before[kind + 's'].n.content)
    const after = edit(before, draft => replaceSelectionText(draft,
      { anchor: { blockId: 'source', offset: 0 }, focus: { blockId: 'target', offset: 0 } }, '', undefined, { preserveEndParagraph }))
    // Whole-paragraph tracked deletion retains the unselected final paragraph
    // for both keyboard and public-CR paths. The move origin follows that owner.
    const expectedId = 'target', change = documentRevisionState(after).noteMoves[0]
    assert.deepEqual(after.blocks.map(block => block.id), [expectedId])
    assert.deepEqual(change.from, { blockId: expectedId, offset: 0, noteReferenceCount: 0, bodyMarkerCount: 0 })
    assert.equal(readDocumentReview(after, actor, true).items.find(item => item.id === change.id).moveOrigin.anchor.blockId, expectedId)
    const saved = JSON.parse(JSON.stringify(after))
    resolveDocumentRevisions(saved, 'reject', { id: change.id }, actor)
    assert.equal(reference(saved, kind).block.id, expectedId)
    assert.equal(reference(saved, kind).offset, 0)
    assert.deepEqual(saved[kind + 's'].n.content, noteBody)
    assert.equal(runText(saved.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'Header')
    assert.equal(runText(saved.blocks[0].runs), mark + '🙂target', 'rejecting the move retains the independently accepted source deletion')
  })
}

test('complete source-block removal keeps a snapshot-rejectable move at the next surviving paragraph', () => {
  const before = fixture(), after = edit(before, draft => deleteDocumentPublicRangePlan(draft,
    { textRanges: [], removeBlockIds: ['source'], merges: [], emptyNotes: [] }, at('source', 0), actor))
  const change = documentRevisionState(after).noteMoves[0]
  assert.equal(change.from.blockId, 'target')
  assert.equal(change.from.offset, 0)
  const original = createDocumentRevisionPreview(after, 'original')
  assert.equal(reference(original).block.id, 'target')
  assert.equal(runText(original.blocks[0].runs), '🙂target')
  resolveDocumentRevisions(after, 'accept', { id: change.id }, actor)
  assert.equal(reference(after).block.id, 'header')
  assert.equal(after.footnotes.n.text, 'Owned note')
})

test('text clipping, right-CR merge and later typing replay in one transaction before movement rejection', () => {
  const before = fixture(), after = edit(before, draft => {
    deleteDocumentPublicRangePlan(draft, { textRanges: [{ paragraphId: 'source', startOffset: 0, endOffset: 1 }],
      removeBlockIds: [], merges: [{ leftParagraphId: 'source', rightParagraphId: 'target' }], emptyNotes: [] }, at('source', 0), actor)
    replaceSelectionText(draft, at('target', 0), '🙂')
  })
  const change = documentRevisionState(after).noteMoves[0]
  assert.equal(change.from.blockId, 'target')
  assert.equal(change.from.offset, 4)
  assert.equal(runText(after.blocks[0].runs), '🙂bcdef🙂target')
  resolveDocumentRevisions(after, 'reject', { id: change.id }, actor)
  assert.equal(reference(after).offset, 4)
  assert.equal(after.footnotes.n.text, 'Owned note')
})

test('empty references and tied automatic symbols keep the same original side after a right-CR merge', () => {
  const empty = id => createRun('', { metadata: { note: { type: 'footnote', noteId: id } } })
  const left = { ...createParagraph(''), id: 'left', runs: [empty('a')] }, right = { ...createParagraph(''), id: 'right', runs: [empty('b')] }
  left.metadata.officeNoteBodyMarkers = { version: 1, kind: 'footnote', markers: [marker('left-symbol', 0, 1)] }
  right.metadata.officeNoteBodyMarkers = { version: 1, kind: 'footnote', markers: [marker('right-symbol', 0, 1)] }
  const before = documentRevisionParagraphBoundaries([left, right])
  const merged = { ...right, metadata: { ...right.metadata }, runs: [...left.runs, ...right.runs] }
  merged.metadata.officeNoteBodyMarkers = { version: 1, kind: 'footnote', markers: [marker('left-symbol', 0, 1), marker('right-symbol', 0, 2)] }
  const change = { kind: 'range', before, after: documentRevisionParagraphBoundaries([merged]),
    start: documentRevisionParagraphBoundary(before[0], 0, 1, 1), end: documentRevisionParagraphBoundary(before[1], 0, 0, 0) }
  for (const point of [documentRevisionParagraphBoundary(before[0], 0, 1, 1), documentRevisionParagraphBoundary(before[1], 0, 0, 0)]) {
    assert.deepEqual(mapDocumentRevisionBlockBoundary(point, change), { blockId: 'right', offset: 0, noteReferenceCount: 1, bodyMarkerCount: 1 })
  }
})

test('a moved body symbol remains independently rejectable when its source paragraph is removed', () => {
  const before = fixture(), host = { kind: 'note', noteKind: 'footnote', noteId: 'n' }, note = before.footnotes.n
  const first = { ...createParagraph('AB'), id: 'note-source' }, second = { ...createParagraph('🙂CD'), id: 'note-target' }
  first.metadata.officeNoteBodyMarkers = { version: 1, kind: 'footnote', markers: [marker('moved-symbol', 1)] }
  second.metadata.officeNoteBodyMarkers = { version: 1, kind: 'footnote', markers: [marker('retained-symbol', 0)] }
  note.content = projectDocumentStoryBlocks({ ...note.content, blocks: [first, second] }, 'display').content
  note.text = runText(note.content.runs)
  // The symbol action is unrelated to the existing whole-note movement.
  const plan = prepareDocumentNoteMutation(before, { type: 'edit-body-marker', kind: 'footnote', noteId: 'n', markerId: 'moved-symbol',
    destination: { blockId: 'note-target', offset: 2, noteReferenceCount: 0, bodyMarkerCount: 1 } }, actor)
  reconcileDocumentRevisionsAfterEdit(before, plan.model, actor)
  const after = edit(plan.model, draft => {
    const scoped = documentModelForStoredBlockHost(draft, host)
    deleteDocumentPublicRangePlan(scoped, { textRanges: [], removeBlockIds: ['note-source'], merges: [], emptyNotes: [] }, at('note-source', 0), actor)
    applyDocumentBlockHostModel(draft, host, scoped, { stored: true })
  })
  const changes = documentRevisionState(after).bodyMarkers, deletion = changes.find(change => change.kind === 'deletion')
  assert.deepEqual(deletion.anchor, { blockId: 'note-target', offset: 0, noteReferenceCount: 0, bodyMarkerCount: 0 })
  const restored = JSON.parse(JSON.stringify(after))
  for (const change of [...changes].reverse()) resolveDocumentRevisions(restored, 'reject', { id: change.id }, actor)
  const symbols = documentNoteBodyMarkerCollection(restored.footnotes.n.content.blocks[0]).markers
  assert.deepEqual(symbols.map(symbol => [symbol.id, symbol.offset]), [['moved-symbol', 0], ['retained-symbol', 0]])
  assert.deepEqual(symbols[0].source, markerSource)
  assert.equal(runText(restored.footnotes.n.content.blocks[0].runs), '🙂CD')
  assert.equal(documentRevisionState(restored).noteMoves.length, 1, 'symbol review retains the independent whole-note move')
})
