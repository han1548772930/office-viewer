import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, createTable, runText, tableForBlock } from '../src/features/document/model/document-model.ts'
import { documentRevisionState, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { documentNoteReferenceRecords } from '../src/features/document/notes/document-note-references.ts'
import { applyDocumentComparison } from '../src/features/document/services/document-review-comparison.ts'
import { createDocumentRevisionPreview, resolveDocumentRevisions } from '../src/features/document/services/document-review.ts'
import { documentFromPublicInput } from '../src/api/document-input.ts'
import { documentToPublicSnapshot } from '../src/api/document-output.ts'
import { documentComparisonNoteProperties } from '../src/features/document/services/document-review-comparison-note-source.ts'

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

test('pending text revisions cannot consume a reference and comparison preserves both sides of empty custom marks', () => {
  const original = fixture('original'), revised = fixture('foreign'), before = cloneModel(original)
  setDocumentRevisionState(revised, { version: 1, tracking: false, paragraphs: [], unresolved: [], changes: [{
    id: 'invalid-anchor-insertion', kind: 'insertion', blockId: revised.blocks[0].id, startOffset: 0, endOffset: bodyText(revised).length, author: 'Other', date }] })
  assert.throws(() => applyDocumentComparison(original, revised, 'combine', {}, context, date), /跨越注释引用/)
  assert.deepEqual(original, before)
  const empty = fixture('original', { mark: '' }), edited = fixture('foreign', { mark: '', prefix: 'Changed ', middle: ' revised middle ' }), emptyBefore = cloneModel(empty)
  assert.equal(applyDocumentComparison(empty, edited, 'compare', {}, context, date).changed, true)
  assert.equal(bodyText(empty), bodyText(edited))
  const changes = documentRevisionState(empty).changes.filter(change => change.blockId === empty.blocks[0].id)
  assert.deepEqual(new Set(changes.map(change => change.startNoteReferenceCount)), new Set([0, 1]))
  assert.ok(changes.every(change => change.startNoteReferenceCount === change.endNoteReferenceCount))
  resolveDocumentRevisions(empty, 'reject', { all: true }, context)
  assert.equal(bodyText(empty), bodyText(emptyBefore))
  assert.deepEqual(documentNoteReferenceRecords(empty).map(({ run, note }) => [run.id, note.id]),
    documentNoteReferenceRecords(emptyBefore).map(({ run, note }) => [run.id, note.id]))
  const noteOnly = fixture('foreign', { mark: '', footnote: 'A changed footnote' })
  assert.equal(applyDocumentComparison(empty, noteOnly, 'compare', {}, context, date).changed, true)
  assert.equal(bodyText(empty), bodyText(emptyBefore))
})

const wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
function nativeNoteBody(model, text, { nativeId = 7, split = false } = {}) {
  const note = Object.values(model.footnotes)[0], block = createParagraph('')
  const markerId = `footnote:${nativeId}:body:1`, marker = { version: 1, kind: 'footnote', text: '*', id: markerId }
  const provenance = { noteBodyMarker: marker, officeParsedRunSource: { version: 1, index: 0 },
    officeNoteBodyMarkerSource: { version: 1, text: '*', length: 1, id: markerId } }
  block.runs = split ? [{ ...createRun(''), metadata: provenance }, { ...createRun(text), metadata: {
    noteBodyMarker: cloneModel(marker), officeParsedRunSource: { version: 1, index: 0 } } }] : [{ ...createRun(text), metadata: provenance }]
  note.customMark = '*'; model.blocks[0].runs[1].text = '*'
  const source = { version: 1, text: '*', runs: [{ sourceXml: `<w:r xmlns:w="${wordNamespace}"><w:t>*</w:t></w:r>`,
    sourceFormat: { version: 1, propertiesXml: '<w:rPr/>', namespaces: { w: wordNamespace } } }] }
  block.metadata.officeNoteBodyMarkers = { version: 1, kind: 'footnote', markers: [{ id: markerId, offset: 0,
    noteReferenceCount: 0, source: { ...source, officeParsedBodyMarkerSource: { version: 1, id: markerId } } }] }
  note.content = { blocks: [block], runs: [], paragraphs: [] }; note.text = text
  note.metadata = { officeNoteSource: { version: 1, nativeId, partName: 'word/footnotes.xml', noteType: 'normal',
    openingXml: `<w:footnote xmlns:w="${wordNamespace}" w:id="${nativeId}"/>`, bodyMarkerSource: source,
    bodyMarkerLayout: { version: 1, complete: true, showBodyReference: true, customMark: '*', occurrenceIds: [markerId] } } }
  return block
}

test('native marker projection evidence permits adjacent body text revisions and preserves destination marker identity', () => {
  for (const split of [false, true]) {
    const original = fixture('original'), revised = fixture('foreign')
    const old = nativeNoteBody(original, 'Old body', { split }), incoming = nativeNoteBody(revised, 'New body', { nativeId: 83, split })
    const markerId = old.metadata.officeNoteBodyMarkers.markers[0].id
    assert.equal(applyDocumentComparison(original, revised, 'compare', {}, context, date).changed, true)
    const current = Object.values(original.footnotes)[0].content.blocks[0]
    assert.equal(runText(current.runs), runText(incoming.runs))
    assert.equal(current.metadata.officeNoteBodyMarkers.markers[0].id, markerId)
    for (const change of documentRevisionState(original).changes.filter(change => change.kind === 'deletion')) {
      assert.ok(change.runs.every(run => run.metadata?.noteBodyMarker === undefined))
    }
    resolveDocumentRevisions(original, 'reject', { all: true }, context)
    assert.deepEqual(noteText(original, 'footnote'), ['Old body'])
    assert.equal(Object.values(original.footnotes)[0].content.blocks[0].metadata.officeNoteBodyMarkers.markers[0].offset, 0)
  }
})

test('native note source identity is ignored only after validating its owner and opaque attributes', () => {
  const a = fixture('original'), b = fixture('foreign'); nativeNoteBody(a, 'Text'); nativeNoteBody(b, 'Text', { nativeId: 83 })
  const first = Object.values(a.footnotes)[0], second = Object.values(b.footnotes)[0]
  assert.deepEqual(documentComparisonNoteProperties(first, 'footnote'), documentComparisonNoteProperties(second, 'footnote'))
  for (const alter of [
    note => { note.metadata.officeNoteSource.nativeId = 84 },
    note => { note.metadata.officeNoteSource.openingXml = `<w:footnote xmlns:w="${wordNamespace}" xmlns:x="urn:author" w:id="83" x:mode="changed"/>` },
    note => { note.content.blocks[0].runs[0].metadata.officeNoteBodyMarkerSource.id = 'wrong' },
    note => { note.content.blocks[0].runs[0].metadata.officeParsedRunSource.index = -1 },
    note => { note.content.blocks[0].runs.push({ ...createRun('extra'), metadata: {
      noteBodyMarker: { version: 1, kind: 'footnote', text: '*', id: 'other' }, officeParsedRunSource: { version: 1, index: 0 } } }) },
  ]) {
    const original = cloneModel(a), changed = cloneModel(b), before = cloneModel(original)
    alter(Object.values(changed.footnotes)[0])
    assert.throws(() => applyDocumentComparison(original, changed, 'compare', {}, context, date))
    assert.deepEqual(original, before)
  }
})

test('comparison treats middle body marks as independent boundaries and restores both text sides on rejection', () => {
  const original = fixture('original'), revised = fixture('foreign')
  const before = nativeNoteBody(original, 'Old leftOld right'), after = nativeNoteBody(revised, 'New prefixNew suffix', { nativeId: 83 })
  before.metadata.officeNoteBodyMarkers.markers[0].offset = 8
  after.metadata.officeNoteBodyMarkers.markers[0].offset = 10
  const markerId = before.metadata.officeNoteBodyMarkers.markers[0].id
  applyDocumentComparison(original, revised, 'compare', {}, context, date)
  const current = Object.values(original.footnotes)[0].content.blocks[0]
  assert.equal(runText(current.runs), 'New prefixNew suffix')
  assert.deepEqual(current.metadata.officeNoteBodyMarkers.markers.map(marker => [marker.id, marker.offset]), [[markerId, 10]])
  const changes = documentRevisionState(original).changes.filter(change => change.blockId === before.id)
  assert.ok(changes.some(change => change.startBodyMarkerCount === 0))
  assert.ok(changes.some(change => change.startBodyMarkerCount === 1))
  assert.ok(changes.every(change => change.startBodyMarkerCount === change.endBodyMarkerCount))
  resolveDocumentRevisions(original, 'reject', { all: true }, context)
  const restored = Object.values(original.footnotes)[0].content.blocks[0]
  assert.equal(runText(restored.runs), 'Old leftOld right')
  assert.deepEqual(restored.metadata.officeNoteBodyMarkers.markers.map(marker => [marker.id, marker.offset]), [[markerId, 8]])
})

test('references inside headers, table cells and nested notes pair by their stored owner and preserve source IDs on rejection', () => {
  for (const where of ['header', 'table', 'nested']) {
    const original = fixture('original'), revised = fixture('foreign', { footnote: 'Footnote final', endnote: 'Endnote final' })
    for (const model of [original, revised]) {
      const body = model.blocks[0]
      if (where === 'header') {
        model.blocks = [model.blocks[1]]
        model.sectionHeaderFooters = { first: { header: runText(body.runs), storyContent: { header: { blocks: [body], runs: [], paragraphs: [] } } } }
      } else if (where === 'table') {
        const table = createTable(1, 1); table.rows[0].cells[0].blocks = [body]
        model.blocks[0] = { ...createParagraph(''), type: 'table', runs: [], metadata: { table } }
      } else {
        const footnote = Object.values(model.footnotes)[0], endnote = Object.values(model.endnotes)[0]
        const block = createParagraph(footnote.text), reference = body.runs.splice(3, 1)[0]
        block.runs.push(reference); footnote.content = { blocks: [block], runs: [], paragraphs: [] }
        endnote.referenceBlockId = block.id; endnote.referenceRunId = reference.id
      }
    }
    const before = documentNoteReferenceRecords(original).map(({ run, note, host }) => [run.id, note.id, host])
    assert.equal(applyDocumentComparison(original, revised, 'compare', {}, context, date).changed, true)
    assert.deepEqual(noteText(original, 'endnote'), ['Endnote final'])
    resolveDocumentRevisions(original, 'reject', { all: true }, context)
    assert.deepEqual(documentNoteReferenceRecords(original).map(({ run, note, host }) => [run.id, note.id, host]), before)
    if (where === 'table') assert.ok(tableForBlock(original.blocks[0]))
  }
})
