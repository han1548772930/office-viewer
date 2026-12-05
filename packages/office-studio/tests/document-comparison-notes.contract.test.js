import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, runText } from '../src/features/document/model/document-model.ts'
import { documentRevisionState, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { documentNoteReferenceRecords } from '../src/features/document/notes/document-note-references.ts'
import { applyDocumentComparison } from '../src/features/document/services/document-review-comparison.ts'
import { createDocumentRevisionPreview, resolveDocumentRevisions } from '../src/features/document/services/document-review.ts'
import { documentFromPublicInput } from '../src/api/document-input.ts'
import { documentToPublicSnapshot } from '../src/api/document-output.ts'

// Deferred integration drafts. Native Office files and browser interaction
// remain unverified until the unified acceptance phase.
const context = { documentId: 'original', userId: 'reviewer' }, date = '2026-12-05T00:00:00Z'
function fixture(id, { prefix = 'Lead draft ', middle = ' after old ', footnote = 'Footnote draft', endnote = 'Endnote draft', mark = '1' } = {}) {
  const model = createBlankDocument(); model.id = id
  const body = createParagraph(''), end = createParagraph('End'); body.id = `${id}-body`; end.id = `${id}-end`
  const footnoteId = `${id}-footnote`, endnoteId = `${id}-endnote`
  const reference = (kind, noteId, text) => ({ ...createRun(text), metadata: { note: { type: kind, noteId } } })
  body.runs = [createRun(prefix), reference('footnote', footnoteId, mark), createRun(middle), reference('endnote', endnoteId, 'i'), createRun(' tail')]
  model.blocks = [body, end]
  // Legacy contents exercise the production host migration as well as pairing.
  model.footnotes = { [footnoteId]: { id: footnoteId, text: footnote, referenceBlockId: body.id, referenceRunId: body.runs[1].id } }
  model.endnotes = { [endnoteId]: { id: endnoteId, text: endnote, referenceBlockId: body.id, referenceRunId: body.runs[3].id } }
  return model
}
const bodyText = model => runText(model.blocks[0].runs)
const noteText = (model, kind) => Object.values(kind === 'footnote' ? model.footnotes : model.endnotes)
  .map(note => note.content?.blocks?.map(block => runText(block.runs)).join('\n') ?? note.text)

test('independent note IDs pair through references while surrounding text and both note stories acquire real revisions', () => {
  const original = fixture('original'), revised = fixture('foreign', { prefix: 'Lead final ', middle: ' after new ', footnote: 'Footnote final', endnote: 'Endnote final' })
  const before = cloneModel(original), source = cloneModel(revised)
  const result = applyDocumentComparison(original, revised, 'compare', { reviewer: 'Mira' }, context, date)
  assert.equal(result.changed, true); assert.deepEqual(revised, source)
  assert.equal(bodyText(original), bodyText(revised)); assert.deepEqual(noteText(original, 'footnote'), ['Footnote final'])
  assert.deepEqual(noteText(original, 'endnote'), ['Endnote final'])
  assert.deepEqual(Object.keys(original.footnotes), ['original-footnote']); assert.deepEqual(Object.keys(original.endnotes), ['original-endnote'])
  const references = documentNoteReferenceRecords(original)
  assert.equal(references.find(record => record.kind === 'footnote').run.id, before.blocks[0].runs[1].id)
  assert.equal(references.find(record => record.kind === 'endnote').run.id, before.blocks[0].runs[3].id)
  const state = documentRevisionState(original)
  assert.ok(state.changes.some(change => change.blockId === 'original-body'))
  for (const reference of references) for (const change of state.changes.filter(change => change.blockId === reference.block.id && change.kind === 'insertion')) {
    assert.ok(change.endOffset <= reference.offset || change.startOffset >= reference.offset + reference.run.text.length)
  }
  const reopened = documentFromPublicInput(documentToPublicSnapshot(original), createBlankDocument())
  const prior = createDocumentRevisionPreview(reopened, 'original')
  assert.equal(bodyText(prior), bodyText(before)); assert.deepEqual(noteText(prior, 'footnote'), ['Footnote draft'])
  const accepted = cloneModel(reopened); resolveDocumentRevisions(accepted, 'accept', { all: true }, context)
  assert.equal(bodyText(accepted), bodyText(revised)); assert.equal(documentRevisionState(accepted).changes.length, 0)
  resolveDocumentRevisions(reopened, 'reject', { all: true }, context)
  assert.equal(bodyText(reopened), bodyText(before)); assert.deepEqual(noteText(reopened, 'endnote'), ['Endnote draft'])
  assert.equal(documentNoteReferenceRecords(reopened).length, 2)
})

test('combining independent edits on opposite sides of a note reference retains both authors and the original reference owner', () => {
  const original = fixture('original'), revised = fixture('foreign')
  applyDocumentComparison(original, fixture('first-edited', { prefix: 'Lead reviewed ' }), 'compare', { reviewer: 'Alice' }, context, date)
  applyDocumentComparison(revised, fixture('second-edited', { middle: ' after accepted ' }), 'compare', { reviewer: 'Bob' }, context, date)
  const referenceId = original.blocks[0].runs.find(run => run.metadata?.note?.type === 'footnote').id
  applyDocumentComparison(original, revised, 'combine', {}, context, date)
  assert.equal(bodyText(original), 'Lead reviewed 1 after accepted i tail')
  assert.deepEqual(new Set(documentRevisionState(original).changes.map(change => change.author)), new Set(['Alice', 'Bob']))
  assert.equal(documentNoteReferenceRecords(original).find(record => record.kind === 'footnote').run.id, referenceId)
  resolveDocumentRevisions(original, 'reject', { all: true }, context)
  assert.equal(bodyText(original), bodyText(fixture('baseline')))
})

test('ambiguous owners, note kind changes and hidden target notes reject without partial body updates', () => {
  for (const alter of [
    model => { model.blocks[0].runs.push({ ...createRun('1'), metadata: cloneModel(model.blocks[0].runs[1].metadata) }) },
    model => { delete model.footnotes },
    model => { model.footnotes[Object.keys(model.footnotes)[0]].customMark = '*' },
  ]) {
    const original = fixture('original'), revised = fixture('foreign', { prefix: 'Changed ', footnote: 'Changed note' }), before = cloneModel(original)
    alter(revised)
    assert.throws(() => applyDocumentComparison(original, revised, 'compare', {}, context, date))
    assert.deepEqual(original, before)
  }
  const original = fixture('original'), revised = fixture('foreign', { prefix: 'Changed ', footnote: 'Changed note' })
  original.permissionRules = [{ id: 'locked-note', scope: 'entity', targetId: 'footnote:original-footnote', action: 'edit', effect: 'deny', userIds: [context.userId] }]
  const before = cloneModel(original)
  assert.throws(() => applyDocumentComparison(original, revised, 'compare', {}, context, date), /permission denied/)
  assert.deepEqual(original, before)
})

test('pending text revisions cannot consume a note reference and empty custom marks require explicit affinity for adjacent edits', () => {
  const original = fixture('original'), revised = fixture('foreign'), before = cloneModel(original)
  setDocumentRevisionState(revised, { version: 1, tracking: false, paragraphs: [], unresolved: [], changes: [{
    id: 'invalid-anchor-insertion', kind: 'insertion', blockId: revised.blocks[0].id, startOffset: 0, endOffset: bodyText(revised).length, author: 'Other', date }] })
  assert.throws(() => applyDocumentComparison(original, revised, 'combine', {}, context, date), /跨越注释引用/)
  assert.deepEqual(original, before)
  const empty = fixture('original', { mark: '' }), edited = fixture('foreign', { mark: '', prefix: 'Changed ' }), emptyBefore = cloneModel(empty)
  assert.throws(() => applyDocumentComparison(empty, edited, 'compare', {}, context, date), /引用边界信息/)
  assert.deepEqual(empty, emptyBefore)
  const noteOnly = fixture('foreign', { mark: '', footnote: 'A changed footnote' })
  assert.equal(applyDocumentComparison(empty, noteOnly, 'compare', {}, context, date).changed, true)
  assert.equal(bodyText(empty), bodyText(emptyBefore))
})
