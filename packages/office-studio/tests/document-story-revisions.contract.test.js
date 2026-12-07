import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { documentFromPublicInput } from '../src/api/document-input.ts'
import { documentToPublicSnapshot } from '../src/api/document-output.ts'
import { createParagraph, createRun, runText } from '../src/features/document/model/document-model.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { documentRevisionState, documentRevisionTargets, reconcileDocumentRevisionsAfterEdit, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { documentNoteReferenceRecords } from '../src/features/document/notes/document-note-references.ts'
import { documentRevisionMarkers, documentRevisionOnLine } from '../src/features/document/rendering/document-revision-markers.ts'
import { applyDocumentBlockHostModel, documentModelForStoredBlockHost } from '../src/features/document/services/document-block-host.ts'
import { applyDocumentComparison } from '../src/features/document/services/document-review-comparison.ts'
import { createDocumentRevisionPreview, readDocumentReview, resolveDocumentRevisions, setDocumentRevisionTracking } from '../src/features/document/services/document-review.ts'
import { replaceSelectionText } from '../src/features/document/services/document-text-replacement.ts'
import { DEFAULT_DOCUMENT_SECTION_ID, EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'
import { applyImportedDocumentRevisions } from '../src/parser/document-native-revisions.ts'

// Deferred contracts; native DOCX/browser/IME acceptance remains separate.
const permission = { documentId: 'original', userId: 'Mira' }, now = '2026-12-05T00:00:00Z'
const host = { kind: 'story', sectionId: DEFAULT_DOCUMENT_SECTION_ID, story: 'header' }
function fixture(id, header = 'Draft 🙂', body = 'Body') {
  const model = createBlankDocument(); model.id = id
  model.blocks = [{ ...createParagraph(body), id: id + '-body' }]
  const content = projectDocumentStoryBlocks({ blocks: [{ ...createParagraph(header), id: id + '-header' }], runs: [], paragraphs: [] }).content
  model.sectionHeaderFooters = { [host.sectionId]: { ...EMPTY_SECTION_HEADER_FOOTER, header, storyContent: { header: content } } }
  return model
}
const text = model => runText(documentModelForStoredBlockHost(model, host).blocks[0].runs)
const selected = (id, start, end = start) => ({ anchor: { blockId: id, offset: start }, focus: { blockId: id, offset: end } })

test('stored header comparison retains body IDs, host navigation and independent decisions across public reopening', () => {
  const model = fixture('original'), revised = fixture('source', 'Final 🙂')
  const result = applyDocumentComparison(model, revised, 'compare', { reviewer: 'Rae' }, permission, now)
  assert.equal(result.changed, true); assert.equal(result.insertions, 1); assert.equal(result.deletions, 1)
  assert.equal(model.blocks[0].id, 'original-body'); assert.equal(text(model), 'Final 🙂')
  assert.equal(model.sectionHeaderFooters[host.sectionId].header, 'Final 🙂')
  const review = readDocumentReview(model, permission, true)
  assert.equal(review.items.length, 2)
  assert.ok(review.items.every(item => item.selection.anchor.blockId === 'original-header' && item.author === 'Rae'))
  assert.deepEqual(review.items.map(item => item.host), [host, host])
  assert.equal(text(createDocumentRevisionPreview(model, 'original')), 'Draft 🙂')
  const markers = documentRevisionMarkers(model, permission)
  assert.equal(documentRevisionOnLine(markers, 'original-header', 0, 8), true)
  const reopened = documentFromPublicInput(documentToPublicSnapshot(model), createBlankDocument())
  assert.equal(text(createDocumentRevisionPreview(reopened, 'original')), 'Draft 🙂')
  resolveDocumentRevisions(reopened, 'reject', { selection: selected('original-header', 0, 'Final 🙂'.length), host }, permission)
  assert.equal(text(reopened), 'Draft 🙂'); assert.equal(readDocumentReview(reopened, permission, true).items.length, 0)
  resolveDocumentRevisions(model, 'accept', { all: true }, permission)
  assert.equal(text(model), 'Final 🙂'); assert.equal(documentRevisionState(model).changes.length, 0)
})

test('header tracking rebases edits and host permissions prevent a partial body comparison', () => {
  const before = fixture('original')
  setDocumentRevisionTracking(before, true, permission)
  const after = cloneModel(before), scoped = documentModelForStoredBlockHost(after, host)
  replaceSelectionText(scoped, selected('original-header', 0, 5), 'Final')
  applyDocumentBlockHostModel(after, host, scoped, { stored: true })
  reconcileDocumentRevisionsAfterEdit(before, after, { ...permission, author: 'Mira', date: now })
  assert.equal(readDocumentReview(after, permission, true).items.length, 2)
  assert.equal(text(createDocumentRevisionPreview(after, 'original')), 'Draft 🙂')
  assert.equal(documentRevisionTargets(after).get('original-header').host.story, 'header')
  const guarded = fixture('original'), revised = fixture('source', 'Final 🙂', 'Changed body')
  guarded.permissionRules = [{ id: 'header-edit', scope: 'entity', targetId: host.sectionId + ':header', action: 'edit', effect: 'deny', userIds: [permission.userId] }]
  const prior = cloneModel(guarded)
  assert.throws(() => applyDocumentComparison(guarded, revised, 'compare', {}, permission, now), /permission denied/i)
  assert.deepEqual(guarded, prior)
})

test('native header revisions promote by the actual stored owner and reject as regular text edits', () => {
  const model = fixture('original', 'Final 🙂')
  applyImportedDocumentRevisions(model, { version: 1, tracking: true, revisions: [{ id: 'h1', kind: 'insertion', scope: 'text', author: 'Rae', date: now,
    text: 'Final', sourceRefs: [{ nodeId: 'original-header', story: 'header', partName: 'word/header1.xml', offsetEncoding: 'utf-16', start: 0, end: 5 }] }] },
  value => createRun(value.text ?? ''))
  assert.equal(documentRevisionState(model).unresolved.length, 0)
  assert.deepEqual(readDocumentReview(model, permission, true).items[0].host, host)
  resolveDocumentRevisions(model, 'reject', { id: 'h1' }, permission)
  assert.equal(text(model), ' 🙂')
})

test('revision indexing rejects shared paragraph IDs instead of selecting a body paragraph for a story change', () => {
  const model = fixture('original')
  model.sectionHeaderFooters[host.sectionId].storyContent.header.blocks[0].id = model.blocks[0].id
  assert.throws(() => documentRevisionTargets(model), /多个内容区/)
})

test('a legacy footer participates alongside a stored header and remains editable after comparison', () => {
  const model = fixture('original'), revised = fixture('source')
  model.sectionHeaderFooters[host.sectionId].footer = 'Old footer'
  revised.sectionHeaderFooters[host.sectionId].footer = 'New footer'
  applyDocumentComparison(model, revised, 'compare', {}, permission, now)
  const footer = { ...host, story: 'footer' }
  assert.equal(model.sectionHeaderFooters[host.sectionId].footer, 'New footer')
  assert.ok(readDocumentReview(model, permission, true).items.every(item => item.host.story === 'footer'))
  resolveDocumentRevisions(model, 'reject', { all: true }, permission)
  assert.equal(model.sectionHeaderFooters[host.sectionId].footer, 'Old footer')
  assert.equal(runText(documentModelForStoredBlockHost(model, footer).blocks[0].runs), 'Old footer')
})

test('native story promotion binds the complete part/story/node provenance and retains evidence after accepting', () => {
  const model = fixture('original', 'Final 🙂'), content = model.sectionHeaderFooters[host.sectionId].storyContent.header
  const reference = { nodeId: 'docx:sample/word/header1.xml/story/0', story: 'header', partName: 'word/header1.xml', offsetEncoding: 'utf-16' }
  content.blocks[0].metadata.sourceRefs = [reference]
  content.metadata = { officeStoryBlockSource: { version: 1, partName: reference.partName } }
  const native = { id: 'native-h1', sourceId: '2', kind: 'insertion', scope: 'text', text: 'Final', author: 'Rae', date: now,
    sourceRefs: [{ ...reference, start: 0, end: 5 }] }
  applyImportedDocumentRevisions(model, { version: 1, tracking: false, revisions: [native] }, value => createRun(value.text ?? ''))
  assert.equal(documentRevisionState(model).changes[0].blockId, 'original-header')
  assert.deepEqual(content.metadata.officeStoryRevisionSource.revisions, [{ blockId: 'original-header', ownerRefs: [reference], revision: native }])
  resolveDocumentRevisions(model, 'accept', { all: true }, permission)
  assert.equal(content.metadata.officeStoryRevisionSource.revisions.length, 1)
  const conflicting = fixture('original', 'Final 🙂')
  conflicting.sectionHeaderFooters[host.sectionId].storyContent.header.blocks[0].metadata.sourceRefs = [{ ...reference, nodeId: 'original-header' }]
  applyImportedDocumentRevisions(conflicting, { version: 1, tracking: false,
    revisions: [{ ...native, sourceRefs: [{ ...reference, nodeId: 'original-header', partName: 'word/header2.xml', start: 0, end: 5 }] }] }, value => createRun(value.text ?? ''))
  assert.equal(documentRevisionState(conflicting).changes.length, 0)
  assert.equal(documentRevisionState(conflicting).unresolved.length, 1)
})

test('markup preview projects story insertion formatting into both blocks and compatibility runs', () => {
  const model = fixture('original'), revised = fixture('source', 'Final 🙂')
  applyDocumentComparison(model, revised, 'compare', {}, permission, now)
  const preview = createDocumentRevisionPreview(model, 'markup'), content = preview.sectionHeaderFooters[host.sectionId].storyContent.header
  assert.ok(content.blocks[0].runs.some(run => run.underline && run.text.includes('Final')))
  assert.ok(content.runs.some(run => run.underline && run.text.includes('Final')))
  assert.equal(model.sectionHeaderFooters[host.sectionId].header, 'Final 🙂')
})

test('whole header paragraphs share compare, original preview, host decisions and public reopening', () => {
  const model = fixture('original'), revised = fixture('source')
  for (const [document, paragraphs] of [[model, ['Cover', 'Retired', 'End']], [revised, ['Cover', 'Added', 'Extra', 'End']]]) {
    const content = projectDocumentStoryBlocks({ blocks: paragraphs.map((value, index) => ({ ...createParagraph(value), id: document.id + '-h-' + index })), runs: [], paragraphs: [] }).content
    document.sectionHeaderFooters[host.sectionId].storyContent.header = content
    document.sectionHeaderFooters[host.sectionId].header = runText(content.runs)
  }
  applyDocumentComparison(model, revised, 'compare', {}, permission, now)
  assert.equal(documentRevisionState(model).paragraphs.length, 1)
  assert.ok(readDocumentReview(model, permission, true).items.every(item => item.host.story === 'header'))
  const original = createDocumentRevisionPreview(model, 'original')
  assert.deepEqual(documentModelForStoredBlockHost(original, host).blocks.map(block => runText(block.runs)), ['Cover', 'Retired', 'End'])
  const reopened = documentFromPublicInput(documentToPublicSnapshot(model), createBlankDocument())
  resolveDocumentRevisions(reopened, 'reject', { all: true }, permission)
  assert.deepEqual(documentModelForStoredBlockHost(reopened, host).blocks.map(block => runText(block.runs)), ['Cover', 'Retired', 'End'])
  assert.equal(runText(reopened.blocks[0].runs), 'Body')
  resolveDocumentRevisions(model, 'accept', { all: true }, permission)
  assert.deepEqual(documentModelForStoredBlockHost(model, host).blocks.map(block => runText(block.runs)), ['Cover', 'Added', 'Extra', 'End'])
})

test('native whole story revisions promote their mark and run together and retain source evidence', () => {
  const model = fixture('original', 'Added'), content = model.sectionHeaderFooters[host.sectionId].storyContent.header
  const ref = { nodeId: 'docx:sample/word/header1.xml/story/0', partName: 'word/header1.xml', story: 'header', offsetEncoding: 'utf-16' }
  content.blocks.push({ ...createParagraph('End'), id: 'header-end' })
  content.blocks[0].metadata = { sourceRefs: [ref], source: { details: { officeWholeParagraphRevision: {
    markSourceId: '7', textSourceId: '8', runs: [{ text: 'Added' }],
  } } } }
  content.metadata = { officeStoryBlockSource: { version: 1, partName: ref.partName } }
  const revisions = [{ id: 'mark', kind: 'insertion', scope: 'paragraph_mark', author: 'Rae', sourceId: '7', sourceRefs: [{ ...ref, start: 5, end: 5 }] },
    { id: 'inline', kind: 'insertion', scope: 'text', author: 'Rae', sourceId: '8', text: 'Added', sourceRefs: [{ ...ref, start: 0, end: 5 }] }]
  applyImportedDocumentRevisions(model, { version: 1, tracking: false, revisions }, value => createRun(value.text ?? ''))
  assert.equal(documentRevisionState(model).paragraphs.length, 1)
  assert.equal(documentRevisionState(model).unresolved.length, 0)
  assert.equal(model.sectionHeaderFooters[host.sectionId].storyContent.header.metadata.officeStoryRevisionSource.revisions.length, 2)
  resolveDocumentRevisions(model, 'reject', { all: true }, permission)
  assert.deepEqual(documentModelForStoredBlockHost(model, host).blocks.map(block => runText(block.runs)), ['End'])
})

for (const noteKind of ['footnote', 'endnote']) test(`an unrelated ${noteKind} does not block native whole header paragraph decisions`, () => {
  const model = fixture('original', 'Added')
  insertDocumentNote(model, selected('original-body', 2), noteKind, { noteId: 'kept', text: 'Kept note', customMark: '' })
  const content = model.sectionHeaderFooters[host.sectionId].storyContent.header
  const originalNote = cloneModel(model[noteKind + 's'].kept)
  const ref = { nodeId: 'native-header/0', partName: 'word/header1.xml', story: 'header', offsetEncoding: 'utf-16' }
  content.blocks.push({ ...createParagraph('End'), id: 'header-end' })
  content.blocks[0].metadata = { sourceRefs: [ref], source: { details: { officeWholeParagraphRevision: {
    markSourceId: '7', textSourceId: '8', runs: [{ text: 'Added' }],
  } } } }
  const native = [{ id: 'mark', kind: 'insertion', scope: 'paragraph_mark', author: 'Rae', sourceId: '7', sourceRefs: [{ ...ref, start: 5, end: 5 }] },
    { id: 'inline', kind: 'insertion', scope: 'text', author: 'Rae', sourceId: '8', text: 'Added', sourceRefs: [{ ...ref, start: 0, end: 5 }] }]
  applyImportedDocumentRevisions(model, { version: 1, tracking: false, revisions: native }, value => createRun(value.text ?? ''))
  assert.equal(documentRevisionState(model).unresolved.length, 0)
  assert.equal(documentRevisionState(model).paragraphs[0].id, 'mark')
  resolveDocumentRevisions(model, 'reject', { id: 'mark' }, permission)
  assert.deepEqual(documentModelForStoredBlockHost(model, host).blocks.map(block => runText(block.runs)), ['End'])
  assert.deepEqual(model[noteKind + 's'].kept, originalNote)
  assert.equal(documentNoteReferenceRecords(model).find(entry => entry.note.id === 'kept').block.id, 'original-body')
})

for (const noteKind of ['footnote', 'endnote']) test(`a whole inserted paragraph can be rejected before an unchanged ${noteKind} reference`, () => {
  const model = createBlankDocument(); model.id = permission.documentId
  model.blocks = [{ ...createParagraph('Added'), id: 'added' }, { ...createParagraph('Body'), id: 'body' }, { ...createParagraph('End'), id: 'end' }]
  insertDocumentNote(model, selected('body', 2), noteKind, { noteId: 'kept', text: 'Kept note', customMark: '' })
  const original = cloneModel(model[noteKind + 's'].kept)
  setDocumentRevisionState(model, { version: 1, tracking: false, changes: [], unresolved: [], paragraphs: [
    { id: 'whole-added', kind: 'insertion', blockId: 'added', author: 'Rae' },
  ] })
  const reopened = documentFromPublicInput(documentToPublicSnapshot(model), createBlankDocument())
  const beforeDecision = cloneModel(reopened[noteKind + 's'].kept.content)
  assert.equal(runText(beforeDecision.runs), runText(original.content.runs))
  assert.deepEqual(beforeDecision.blocks.map(block => block.id), original.content.blocks.map(block => block.id))
  resolveDocumentRevisions(reopened, 'reject', { id: 'whole-added' }, permission)
  assert.deepEqual(reopened.blocks.map(block => block.id), ['body', 'end'])
  assert.equal(documentNoteReferenceRecords(reopened).find(entry => entry.note.id === 'kept').offset, 2)
  assert.deepEqual(reopened[noteKind + 's'].kept.content, beforeDecision)
})


for (const kind of ['unknown', 'missing-note', 'unowned-range']) test(`paragraph decisions still reject ${kind} retained ranges atomically`, () => {
  const model = createBlankDocument(); model.id = permission.documentId
  model.blocks = [{ ...createParagraph('Added'), id: 'added' }, { ...createParagraph('End'), id: 'end' }]
  setDocumentRevisionState(model, { version: 1, tracking: false, changes: [], unresolved: [], paragraphs: [
    { id: 'whole-added', kind: 'insertion', blockId: 'added', author: 'Rae' },
  ] })
  if (kind === 'unowned-range') insertDocumentNote(model, selected('end', 1), 'footnote', { noteId: 'kept', text: 'Kept' })
  model.metadata.univerBodySource = { body: { customRanges: [{ rangeId: 'unowned', rangeType: kind === 'unknown' ? 99 : 8,
    startIndex: 0, endIndex: 0, properties: { noteId: kind === 'missing-note' ? 'missing' : 'kept' } }] } }
  const before = cloneModel(model)
  assert.throws(() => resolveDocumentRevisions(model, 'reject', { id: 'whole-added' }, permission))
  assert.deepEqual(model, before)
})
