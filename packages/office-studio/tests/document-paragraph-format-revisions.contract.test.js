import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, runText } from '../src/features/document/model/document-model.ts'
import { documentParagraphFormat } from '../src/features/document/model/document-paragraph-format-revisions.ts'
import { documentRevisionState, documentRevisionTargets, documentRevisionTargetBlock, reconcileDocumentRevisionsAfterEdit, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { setNativeDocumentReviewProtection } from '../src/features/document/model/document-review-protection.ts'
import { createDocumentRevisionPreview, readDocumentReview, resolveDocumentRevisions } from '../src/features/document/services/document-review.ts'
import { replaceSelectionText } from '../src/features/document/services/document-text-replacement.ts'
import { applyImportedDocumentRevisions } from '../src/parser/document-native-revisions.ts'
import { normalizeDocument } from '../src/parser/documentNormalizer.ts'
import { documentRevisionMarkers, documentRevisionOnLine } from '../src/features/document/rendering/document-revision-markers.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { applyDocumentBlockHostModel, documentModelForStoredBlockHost } from '../src/features/document/services/document-block-host.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { prepareDocumentNoteMutation } from '../src/features/document/notes/document-note-mutations.ts'
import { applyDocumentComparison } from '../src/features/document/services/document-review-comparison.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'

// Implementation drafts only; execution and independent Office roundtrip are deferred.
const actor = { documentId: 'paragraph-format', userId: 'reviewer', author: 'Mira', date: '2026-12-06T00:00:00Z' }
const host = { kind: 'story', sectionId: 'first', story: 'header' }
const point = offset => ({ anchor: { blockId: 'p', offset }, focus: { blockId: 'p', offset } })
const paragraph = model => documentRevisionTargetBlock(model, documentRevisionTargets(model).get('p'))
function fixture(story = false) {
  const model = createBlankDocument(); model.id = actor.documentId
  const block = { ...createParagraph('Text 🙂'), id: 'p', style: { ...createParagraph('').style, align: 'left', keepNext: false } }
  model.blocks = [block]
  if (story) {
    model.blocks = [{ ...createParagraph('Body'), id: 'body' }]
    const content = projectDocumentStoryBlocks({ blocks: [block], runs: [], paragraphs: [] }, 'display').content
    model.sectionHeaderFooters = { first: { header: 'Text 🙂', storyContent: { header: content } } }
  }
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  return model
}
function format(before, patch, story = false, editor = actor) {
  const after = cloneModel(before), scoped = story ? documentModelForStoredBlockHost(after, host) : after
  scoped.blocks[0].style = { ...scoped.blocks[0].style, ...patch }
  delete scoped.blocks[0].metadata.html
  if (story) applyDocumentBlockHostModel(after, host, scoped, { stored: true })
  reconcileDocumentRevisionsAfterEdit(before, after, editor)
  return after
}

for (const story of [false, true]) test(`paragraph format history preserves later typing and restores only properties (story=${story})`, () => {
  const before = fixture(story), original = documentParagraphFormat(paragraph(before))
  const first = format(before, { align: 'center', keepNext: true }, story)
  const second = format(first, { align: 'right' }, story, { ...actor, userId: 'second', author: 'Rae' })
  const [change] = documentRevisionState(second).paragraphFormats
  assert.equal(change.author, 'Mira'); assert.deepEqual(change.before, original)
  const edited = cloneModel(second), scoped = story ? documentModelForStoredBlockHost(edited, host) : edited
  replaceSelectionText(scoped, point(0), 'New ')
  if (story) applyDocumentBlockHostModel(edited, host, scoped, { stored: true })
  reconcileDocumentRevisionsAfterEdit(second, edited, actor)
  assert.equal(readDocumentReview(edited, actor, true).items.find(item => item.kind === 'formatting').scope, 'paragraphFormat')
  const originalView = createDocumentRevisionPreview(edited, 'original')
  assert.equal(paragraph(originalView).style.align, 'left')
  assert.equal(runText(paragraph(originalView).runs), 'Text 🙂')
  resolveDocumentRevisions(edited, 'reject', { id: change.id }, actor)
  assert.deepEqual(documentParagraphFormat(paragraph(edited)), original)
  assert.equal(runText(paragraph(edited).runs), 'New Text 🙂')
  assert.equal(documentRevisionState(edited).changes.length, 1)
  if (story) assert.equal(runText(edited.blocks[0].runs), 'Body')
})

test('accept retains current properties and returning to original retires only the format record', () => {
  const before = fixture(), changed = format(before, { align: 'right' })
  const reverted = format(changed, { align: 'left' })
  assert.equal(documentRevisionState(reverted).paragraphFormats?.length ?? 0, 0)
  resolveDocumentRevisions(changed, 'accept', { all: true }, actor)
  assert.equal(paragraph(changed).style.align, 'right')
  assert.equal(documentRevisionState(changed).paragraphFormats?.length ?? 0, 0)
})

test('native tabs restore independently of newer text provenance and anchors', () => {
  const before = fixture()
  paragraph(before).metadata.source = { details: { sourceFormat: { version: 1, propertiesXml: '<w:pPr/>', namespaces: {} },
    officeParagraphTabs: { version: 1, direction: 'rtl', tabs: [{ position: 24 }] }, inlines: ['old source'] } }
  const after = format(before, { align: 'right' })
  paragraph(after).metadata.source.details.officeParagraphTabs = { version: 1, direction: 'ltr', tabs: [] }
  paragraph(after).metadata.source.details.inlines = ['new source']
  paragraph(after).metadata.unrelatedAnchor = { offset: 5 }
  resolveDocumentRevisions(after, 'reject', { all: true }, actor)
  assert.deepEqual(paragraph(after).metadata.source.details.officeParagraphTabs, paragraph(before).metadata.source.details.officeParagraphTabs)
  assert.deepEqual(paragraph(after).metadata.source.details.inlines, ['new source'])
  assert.deepEqual(paragraph(after).metadata.unrelatedAnchor, { offset: 5 })
})

test('tracked-only protection permits recorded paragraph formatting but enforces formatting locks and other content', () => {
  const before = fixture(); setNativeDocumentReviewProtection(before, { edit: 'trackedChanges', enforcement: '1' })
  const after = format(before, { align: 'right' })
  assert.equal(documentRevisionState(after).paragraphFormats.length, 1)
  const tampered = cloneModel(before); tampered.blocks[0].style.align = 'right'; tampered.blocks[0].metadata.unknownObject = 'injected'
  assert.throws(() => reconcileDocumentRevisionsAfterEdit(before, tampered, actor))
  const locked = cloneModel(before); setNativeDocumentReviewProtection(locked, { edit: 'trackedChanges', enforcement: '1', formatting: '1' })
  assert.throws(() => format(locked, { align: 'right' }))
  assert.throws(() => format(after, { align: 'center' }, false, { ...actor, userId: 'other' }))
})

test('paragraph format decisions respect permission and keep whole-line Canvas markers beside text revisions', () => {
  const changed = format(fixture(), { align: 'right' }), id = documentRevisionState(changed).paragraphFormats[0].id
  const index = documentRevisionMarkers(changed, actor)
  assert.equal(documentRevisionOnLine(index, 'p', 0, 3), true)
  assert.equal(documentRevisionOnLine(index, 'p', 3, 7), true)
  changed.permissionRules = [{ id: 'deny', scope: 'paragraph', targetId: 'p', action: 'edit', effect: 'deny', userIds: [actor.userId] }]
  assert.equal(readDocumentReview(changed, actor, true).items[0].editable, false)
  assert.throws(() => resolveDocumentRevisions(changed, 'reject', { id }, actor))
  assert.equal(paragraph(changed).style.align, 'right')
})

function nativeFixture(story = false) {
  const model = fixture(story), block = paragraph(model)
  const ref = { nodeId: `docx:sample/word/${story ? 'header1.xml/story' : 'document.xml'}/0`,
    partName: `word/${story ? 'header1.xml' : 'document.xml'}`, story: story ? 'header' : 'body', offsetEncoding: 'utf-16', start: 0, end: 7 }
  const properties = { before: [{ name: 'w:jc', attributes: { 'w:val': 'left' }, children: [] }], after: [{ name: 'w:jc', attributes: { 'w:val': 'right' }, children: [] }] }
  const current = '<w:pPr><w:jc w:val="right"/><w:pPrChange w:id="4" w:author="Mira" oouserid="reviewer"><w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange></w:pPr>'
  const clean = '<w:pPr><w:jc w:val="right"/></w:pPr>'
  block.style.align = 'right'
  block.metadata.sourceRefs = [ref]
  block.metadata.source = { details: { sourceFormat: { version: 1, propertiesXml: current, namespaces: {} }, officeParagraphFormatRevision: {
    version: 1, sourceId: '4', author: 'Mira', sourceAuthorId: 'reviewer', properties, currentPropertiesXml: current, cleanPropertiesXml: clean,
    previous: { type: 'paragraph', content: '', details: { style: { align: 'left', keepNext: false },
      sourceFormat: { version: 1, propertiesXml: '<w:pPr><w:jc w:val="left"/></w:pPr>', namespaces: {} } } },
  } } }
  if (story) model.sectionHeaderFooters.first.storyContent.header.metadata = { officeStoryBlockSource: { version: 1, partName: ref.partName } }
  return { model, current, clean, input: { version: 1, tracking: true, revisions: [
    { id: 'format-native', kind: 'formatting', scope: 'paragraph', sourceId: '4', author: 'Mira', properties, sourceRefs: [ref] },
  ] } }
}
const normalizePrevious = (raw, id) => normalizeDocument({ model: 'document', format: 'docx', payload: { data: { blocks: [{ ...raw, id }] } } }, actor.documentId).blocks[0]
for (const story of [false, true]) test(`native promotion consumes exact paragraph-property evidence and survives rejection (story=${story})`, () => {
  const { model, input, clean } = nativeFixture(story)
  applyImportedDocumentRevisions(model, input, (raw, id) => ({ ...createRun(raw.text ?? ''), id }), normalizePrevious)
  assert.equal(documentRevisionState(model).unresolved.length, 0)
  assert.equal(documentRevisionState(model).paragraphFormats[0].sourceAuthorId, actor.userId)
  assert.equal(documentRevisionState(model).paragraphFormats[0].authorId, undefined)
  assert.equal(paragraph(model).metadata.source.details.sourceFormat.propertiesXml, clean)
  if (story) assert.equal(model.sectionHeaderFooters.first.storyContent.header.metadata.officeStoryRevisionSource.revisions.length, 1)
  resolveDocumentRevisions(model, 'reject', { id: 'format-native' }, actor)
  assert.equal(paragraph(model).style.align, 'left')
  assert.equal(paragraph(model).style.keepNext, false)
  assert.ok(!paragraph(model).metadata.source.details.sourceFormat.propertiesXml.includes('pPrChange'))
})

test('mismatched native properties and duplicate owners stay unresolved without removing source XML', () => {
  for (const damage of [
    input => { input.revisions[0].author = 'Other' },
    input => { input.revisions[0].properties = { before: [], after: [] } },
    input => { input.revisions.push({ ...input.revisions[0], id: 'duplicate' }) },
  ]) {
    const { model, input, current } = nativeFixture(); damage(input)
    applyImportedDocumentRevisions(model, input, (raw, id) => ({ ...createRun(raw.text ?? ''), id }), normalizePrevious)
    assert.equal(documentRevisionState(model).paragraphFormats?.length ?? 0, 0)
    assert.equal(documentRevisionState(model).unresolved.length, input.revisions.length)
    assert.equal(paragraph(model).metadata.source.details.sourceFormat.propertiesXml, current)
  }
})

test('format decisions use public commands, one history entry, redo and durable snapshots', () => {
  const model = format(fixture(), { align: 'right' }), id = documentRevisionState(model).paragraphFormats[0].id
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId }); studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id)
  try {
    studio.executeCommandSync('doc.command.resolve-revisions', { unitId: model.id, decision: 'reject', scope: { id } })
    assert.equal(paragraph(api.getModel()).style.align, 'left')
    assert.equal(studio.editor.history.units[model.id].undo.length, 1)
    studio.undo('document', model.id)
    assert.equal(documentRevisionState(api.getModel()).paragraphFormats[0].id, id)
    studio.redo('document', model.id)
    const reopened = new OfficeStudio({ document: api.saveModel(), currentUserId: actor.userId })
    try { assert.equal(paragraph(new FDocument(reopened, model.id).getModel()).style.align, 'left') } finally { reopened.dispose() }
  } finally { studio.dispose() }
})

test('deleted-note format revisions remain visible and can be decided without accepting their enclosing deletion', () => {
  const before = fixture(); insertDocumentNote(before, point(3), 'footnote', { noteId: 'note', text: 'Note' })
  const edited = cloneModel(before), note = edited.footnotes.note.content.blocks[0]
  note.style = { ...note.style, align: 'right' }
  reconcileDocumentRevisionsAfterEdit(before, edited, actor)
  const change = documentRevisionState(edited).paragraphFormats[0]
  const { model: removed } = prepareDocumentNoteMutation(edited, { type: 'delete', kind: 'footnote', noteId: 'note' }, actor)
  reconcileDocumentRevisionsAfterEdit(edited, removed, actor)
  assert.equal(documentRevisionState(removed).paragraphFormats?.length ?? 0, 0)
  assert.ok(readDocumentReview(removed, actor, true).items.some(item => item.id === change.id))
  resolveDocumentRevisions(removed, 'reject', { id: change.id }, actor)
  assert.equal(removed.footnotes.note, undefined)
  const saved = documentRevisionState(removed).noteDeletions[0].archive
  assert.equal(saved.revisions.paragraphFormats?.length ?? 0, 0)
  assert.equal(saved.notes[0].note.content.blocks[0].style.align, change.before.style.align)
})

test('comparison rejects unresolved format history rather than dropping an owner during structure changes', () => {
  const original = format(fixture(), { align: 'right' }), revised = fixture()
  const before = structuredClone(original)
  assert.throws(() => applyDocumentComparison(original, revised, 'combine', {}, actor))
  assert.deepEqual(original, before)
})
