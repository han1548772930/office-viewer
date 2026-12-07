import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, runText } from '../src/features/document/model/document-model.ts'
import { documentRevisionState, reconcileDocumentRevisionsAfterEdit, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { documentRevisionParagraphBoundaries, documentRevisionParagraphBoundary } from '../src/features/document/model/document-revision-block-boundaries.ts'
import { replayDocumentRevisionBoundaryJournal } from '../src/features/document/model/document-revision-journal.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { documentNoteReferenceRecords } from '../src/features/document/notes/document-note-references.ts'
import { replaceSelectionText } from '../src/features/document/services/document-text-replacement.ts'
import { deleteDocumentPublicRangePlan } from '../src/features/document/services/document-public-range-mutation.ts'
import { createDocumentRevisionPreview, resolveDocumentRevisions } from '../src/features/document/services/document-review.ts'

// Draft contracts. Execution and independent DOCX acceptance are deferred.
// Reference: ONLYOFFICE core/OOXML/DocxFormat/Logic/Paragraph.cpp and Run.cpp
// retain independent ins/del runs, authors and paragraph boundaries.
const mira = { userId: 'mira', author: 'Mira', date: '2026-12-06T08:00:00Z' }
const alix = { userId: 'alix', author: 'Alix', date: '2026-12-06T08:01:00Z' }
const at = (blockId, offset, end = offset) => ({ anchor: { blockId, offset }, focus: { blockId, offset: end } })
const text = model => model.blocks.map(block => runText(block.runs))
const changes = model => documentRevisionState(model).changes
const insertion = (blockId, startOffset, endOffset) => ({ id: 'old-insertion', kind: 'insertion', blockId,
  startOffset, endOffset, author: mira.author, authorId: mira.userId })

function fixture(values, pending = []) {
  const model = createBlankDocument(); model.id = 'journal'
  model.blocks = values.map((value, index) => ({ ...createParagraph(value), id: `p${index}` }))
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: pending, unresolved: [] })
  return model
}

function edit(before, mutate, actor = alix) {
  const after = cloneModel(before); mutate(after)
  reconcileDocumentRevisionsAfterEdit(before, after, actor)
  return after
}

function merge(model, preserveEndParagraph = true) {
  const [first, second] = model.blocks
  replaceSelectionText(model, { anchor: { blockId: first.id, offset: runText(first.runs).length },
    focus: { blockId: second.id, offset: 0 } }, '', undefined, { preserveEndParagraph })
}

function reviewText(model) {
  return changes(model).map(change => [change.author, change.kind,
    change.kind === 'deletion' ? runText(change.runs)
      : runText(model.blocks.find(block => block.id === change.blockId).runs).slice(change.startOffset, change.endOffset),
    change.blockId, change.startOffset, change.endOffset])
}

for (const right of [false, true]) test(`typing before and after a ${right ? 'right CR' : 'left editor'} merge keeps separate authors`, () => {
  const before = fixture(['AxyB', 'CD'], [insertion('p0', 1, 3)])
  const after = edit(before, draft => {
    replaceSelectionText(draft, at('p0', 2), 'Z')
    merge(draft, right)
    replaceSelectionText(draft, at(draft.blocks[0].id, 0), '!')
  })
  const id = right ? 'p1' : 'p0'
  assert.deepEqual(text(after), ['!AxZyBCD'])
  assert.deepEqual(reviewText(after), [
    ['Alix', 'insertion', '!', id, 0, 1], ['Mira', 'insertion', 'x', id, 2, 3],
    ['Alix', 'insertion', 'Z', id, 3, 4], ['Mira', 'insertion', 'y', id, 4, 5],
  ])
  const restored = JSON.parse(JSON.stringify(after))
  for (const change of changes(restored).filter(change => change.authorId === alix.userId)) {
    resolveDocumentRevisions(restored, 'reject', { id: change.id }, alix)
  }
  assert.deepEqual(text(restored), ['AxyBCD'])
  assert.deepEqual(reviewText(restored).map(row => row.slice(0, 3)), [['Mira', 'insertion', 'x'], ['Mira', 'insertion', 'y']])
  assert.deepEqual(text(createDocumentRevisionPreview(restored, 'original')), ['ABCD'])
  assert.deepEqual(text(before), ['AxyB', 'CD'])
})

test('a new tracked insertion survives a merge even when no revision existed at transaction start', () => {
  const after = edit(fixture(['AB', 'CD']), draft => {
    replaceSelectionText(draft, at('p0', 1), 'X')
    merge(draft)
    replaceSelectionText(draft, at('p1', 5), '!')
  })
  assert.deepEqual(reviewText(after).map(row => row.slice(0, 3)), [['Alix', 'insertion', 'X'], ['Alix', 'insertion', '!']])
  resolveDocumentRevisions(after, 'reject', { all: true }, alix)
  assert.deepEqual(text(after), ['ABCD'], 'the independent paragraph merge is retained')
})

test('splitting an older insertion does not assign subsequent typing to its original author', () => {
  const after = edit(fixture(['AxyB'], [insertion('p0', 1, 3)]), draft => {
    replaceSelectionText(draft, at('p0', 2), '\n')
    replaceSelectionText(draft, at(draft.blocks[1].id, 0), 'Z')
  })
  assert.deepEqual(text(after), ['Ax', 'ZyB'])
  assert.deepEqual(reviewText(after).map(row => row.slice(0, 3)), [
    ['Mira', 'insertion', 'x'], ['Alix', 'insertion', 'Z'], ['Mira', 'insertion', 'y'],
  ])
  resolveDocumentRevisions(after, 'reject', { all: true }, alix)
  assert.deepEqual(text(after), ['A', 'B'])
})

test('tracking disabled still rebases old text while accepting the new author text', () => {
  const after = edit(fixture(['AxyB', 'CD'], [insertion('p0', 1, 3)]), draft => {
    replaceSelectionText(draft, at('p0', 2), 'Z'); merge(draft)
  }, { ...alix, trackingOverride: false })
  assert.deepEqual(reviewText(after).map(row => row.slice(0, 3)), [['Mira', 'insertion', 'x'], ['Mira', 'insertion', 'y']])
  resolveDocumentRevisions(after, 'reject', { all: true }, alix)
  assert.deepEqual(text(after), ['AZBCD'])
})

test('deletions introduced before a merge retain formatting and order beside an older deletion', () => {
  const before = fixture(['AB', 'CD'], [{ id: 'old-deletion', kind: 'deletion', blockId: 'p0',
    startOffset: 1, endOffset: 1, author: mira.author, authorId: mira.userId, runs: [createRun('ghost', { italic: true })] }])
  before.blocks[0].runs[0].bold = true
  const after = edit(before, draft => {
    replaceSelectionText(draft, at('p0', 0, 1), '')
    merge(draft)
  })
  assert.deepEqual(reviewText(after).map(row => row.slice(0, 3)), [['Alix', 'deletion', 'A'], ['Mira', 'deletion', 'ghost']])
  assert.equal(changes(after)[0].runs[0].bold, true)
  resolveDocumentRevisions(after, 'reject', { all: true }, alix)
  assert.deepEqual(text(after), ['AghostBCD'])
  assert.equal(after.blocks[0].runs.find(run => run.text.includes('ghost')).italic, true)
})

test('derived cache updates within a structural transaction do not acquire an author', () => {
  const after = edit(fixture(['AxyB', 'CD'], [insertion('p0', 1, 3)]), draft => {
    replaceSelectionText(draft, at('p0', 0, 1), 'Cache', undefined, { cacheUpdate: true })
    merge(draft)
    replaceSelectionText(draft, at('p1', 9), '!')
  })
  assert.deepEqual(reviewText(after).map(row => row.slice(0, 3)), [['Mira', 'insertion', 'xy'], ['Alix', 'insertion', '!']])
  assert.deepEqual(text(createDocumentRevisionPreview(after, 'original')), ['CacheBCD'])
})

test('zero-width note references keep both sides when tracked typing follows a merge', () => {
  const before = fixture(['AB', 'CD'])
  setDocumentRevisionState(before, { version: 1, tracking: false, changes: [], unresolved: [] })
  insertDocumentNote(before, at('p0', 1), 'footnote', { noteId: 'note', text: 'Body', customMark: '' })
  setDocumentRevisionState(before, { version: 1, tracking: true, changes: [], unresolved: [] })
  const after = edit(before, draft => {
    merge(draft)
    replaceSelectionText(draft, at('p1', 1), '🙂', undefined, { sourceNoteRanks: { start: 1, end: 1 } })
  })
  const change = changes(after)[0]
  assert.equal(change.startNoteReferenceCount, 1)
  assert.equal(change.endNoteReferenceCount, 1)
  assert.equal(change.endOffset - change.startOffset, 2)
  resolveDocumentRevisions(after, 'reject', { id: change.id }, alix)
  assert.deepEqual(text(after), ['ABCD'])
  assert.equal(documentNoteReferenceRecords(after).find(entry => entry.note.id === 'note').offset, 1)
})

test('an unknown equal-length write cannot masquerade as the recorded structural mutation', () => {
  const before = fixture(['AxyB', 'CD'], [insertion('p0', 1, 3)]), saved = cloneModel(before), after = cloneModel(before)
  merge(after)
  after.blocks[0].runs[0].text = after.blocks[0].runs[0].text.replace('A', 'Q')
  assert.throws(() => reconcileDocumentRevisionsAfterEdit(before, after, alix), /日志/)
  assert.deepEqual(before, saved)
})

test('structural replay refuses a destination in another stored content host', () => {
  const before = fixture(['AxyB', 'CD'], [insertion('p0', 1, 3)])
  const source = documentRevisionParagraphBoundaries(before.blocks)
  const merged = { ...before.blocks[1], runs: [...before.blocks[0].runs, ...before.blocks[1].runs] }
  const entry = { kind: 'blocks', edit: { kind: 'range', before: source, after: documentRevisionParagraphBoundaries([merged]),
    start: documentRevisionParagraphBoundary(source[0], 4), end: documentRevisionParagraphBoundary(source[1], 0) } }
  assert.throws(() => replayDocumentRevisionBoundaryJournal(new Map(before.blocks.map(block => [block.id, { block }])),
    new Map([['p1', { block: merged, host: { kind: 'story', sectionId: 'first', story: 'header' } }]]),
    changes(before), [entry]), /日志/)
})

test('removing the final paragraph retains an old deletion at the new empty caret paragraph', () => {
  const before = fixture([''], [{ id: 'old-deletion', kind: 'deletion', blockId: 'p0', startOffset: 0, endOffset: 0,
    author: mira.author, authorId: mira.userId, runs: [createRun('retained')] }])
  const after = edit(before, draft => deleteDocumentPublicRangePlan(draft,
    { textRanges: [], removeBlockIds: ['p0'], merges: [], emptyNotes: [] }, at('p0', 0), { documentId: draft.id, ...alix }))
  assert.equal(after.blocks.length, 1)
  assert.notEqual(after.blocks[0].id, 'p0')
  assert.equal(changes(after)[0].blockId, after.blocks[0].id)
  assert.deepEqual(text(after), [''])
  resolveDocumentRevisions(after, 'reject', { id: 'old-deletion' }, alix)
  assert.deepEqual(text(after), ['retained'])
})


test('a zero body-marker journal rank is valid without markers while nonzero and cross-paragraph ranks reject atomically', () => {
  const value = fixture(['AB', 'CD'])
  replaceSelectionText(value, at('p0', 1), 'X', undefined, { sourceBodyMarkerCounts: { start: 0, end: 0 } })
  assert.deepEqual(text(value), ['AXB', 'CD'])
  const before = cloneModel(value)
  assert.throws(() => replaceSelectionText(value, at('p0', 1), 'Y', undefined,
    { sourceBodyMarkerCounts: { start: 1, end: 1 } }), RangeError)
  assert.throws(() => replaceSelectionText(value, { anchor: { blockId: 'p0', offset: 1 }, focus: { blockId: 'p1', offset: 0 } }, '', undefined,
    { sourceBodyMarkerCounts: { start: 0, end: 0 } }), RangeError)
  assert.deepEqual(value, before)
})
