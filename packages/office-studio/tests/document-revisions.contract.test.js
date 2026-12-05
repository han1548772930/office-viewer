import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, runText } from '../src/features/document/model/document-model.ts'
import { documentRevisionState, noteDocumentRevisionTextEdit, reconcileDocumentRevisionsAfterEdit } from '../src/features/document/model/document-revisions.ts'
import { createDocumentRevisionPreview, readDocumentReview, resolveDocumentRevisions, setDocumentRevisionTracking } from '../src/features/document/services/document-review.ts'
import { replaceSelectionText } from '../src/features/document/services/document-text-replacement.ts'
import { applyImportedDocumentRevisions } from '../src/parser/document-native-revisions.ts'
import { documentRevisionMarkers, documentRevisionOnLine } from '../src/features/document/rendering/document-revision-markers.ts'

// Drafts; real command, history, Canvas and DOCX acceptance are deferred.
const editor = { documentId: 'd', userId: 'editor', author: 'Mira', date: '2026-12-04T01:02:00Z' }
const second = { ...editor, userId: 'second', author: 'Alix' }
const selection = (start, end = start, blockId = 'p') => ({ anchor: { blockId, offset: start }, focus: { blockId, offset: end } })
const text = model => runText(model.blocks[0].runs)
const revisions = model => documentRevisionState(model).changes
function fixture(value = '') {
  const model = createBlankDocument(); model.id = 'd'; model.blocks = [createParagraph(value)]; model.blocks[0].id = 'p'
  setDocumentRevisionTracking(model, true, editor)
  return model
}
function edit(before, start, end, inserted, actor = editor) {
  const after = cloneModel(before)
  replaceSelectionText(after, selection(start, end), inserted)
  reconcileDocumentRevisionsAfterEdit(before, after, actor)
  return after
}

test('tracked replacement stores bold deleted text, preserves a surrogate pair and rejects in one candidate', () => {
  const source = fixture('Abr'); source.blocks[0].runs[0].bold = true
  const draft = edit(source, 1, 2, '🙂')
  assert.equal(text(draft), 'A🙂r')
  assert.deepEqual(revisions(draft).map(change => [change.kind, change.startOffset, change.endOffset]), [['deletion', 1, 1], ['insertion', 1, 3]])
  assert.equal(revisions(draft)[0].runs[0].text, 'b'); assert.equal(revisions(draft)[0].runs[0].bold, true)
  assert.equal(text(createDocumentRevisionPreview(draft, 'original')), 'Abr')
  assert.equal(text(createDocumentRevisionPreview(draft, 'final')), 'A🙂r')
  assert.equal(revisions(draft).length, 2)
  const decision = cloneModel(draft)
  assert.equal(resolveDocumentRevisions(decision, 'reject', { all: true }, editor).resolved.length, 2)
  reconcileDocumentRevisionsAfterEdit(draft, decision, editor)
  assert.equal(text(decision), 'Abr')
  assert.deepEqual(revisions(decision), []); assert.equal(documentRevisionState(decision).tracking, true)
  assert.equal(decision.blocks[0].runs.find(run => run.text.includes('b')).bold, true)
})

test('exact editing range wins when inserting among identical characters', () => {
  const draft = edit(fixture('AAA'), 1, 1, 'A')
  assert.equal(text(draft), 'AAAA')
  assert.deepEqual(revisions(draft).map(value => [value.startOffset, value.endOffset]), [[1, 2]])
})

test('adjacent Backspaces keep deletion order when several revisions share an anchor', () => {
  let draft = edit(fixture('abc'), 2, 3, '')
  draft = edit(draft, 1, 2, '')
  assert.deepEqual(revisions(draft).map(value => [value.startOffset, runText(value.runs)]), [[1, 'b'], [1, 'c']])
  const [b, c] = revisions(draft)
  resolveDocumentRevisions(draft, 'reject', { id: b.id }, editor)
  assert.equal(text(draft), 'ab'); assert.equal(revisions(draft)[0].startOffset, 2)
  resolveDocumentRevisions(draft, 'reject', { id: c.id }, editor)
  assert.equal(text(draft), 'abc')
})

test('edits split overlapping additions by author; disabling tracking does not erase previous changes', () => {
  const initial = edit(fixture('AB'), 1, 1, 'xy')
  const edited = edit(initial, 2, 2, 'Z', second)
  assert.deepEqual(readDocumentReview(edited, editor, true).items.map(item => [item.author, item.text]), [['Mira','x'], ['Alix','Z'], ['Mira','y']])
  setDocumentRevisionTracking(edited, false, second)
  const shifted = edit(edited, 0, 0, '!')
  assert.deepEqual(revisions(shifted).map(value => value.startOffset), [2, 3, 4])
  resolveDocumentRevisions(shifted, 'accept', { selection: selection(2, 4) }, editor)
  assert.deepEqual(readDocumentReview(shifted, editor, true).items.map(item => item.text), ['y'])
  assert.equal(text(shifted), '!AxZyB')
})

test('disjoint replacements and old marks share final UTF-16 coordinates', () => {
  const before = edit(fixture('A abc B def C'), 0, 0, '!')
  const candidate = cloneModel(before)
  candidate.blocks[0].runs = [createRun('!A x B wxyz C')]
  reconcileDocumentRevisionsAfterEdit(before, candidate, second)
  const summary = readDocumentReview(candidate, second, true).items
  assert.deepEqual(summary.map(item => [item.kind, item.text, item.selection.anchor.offset]), [
    ['insertion', '!', 0], ['deletion', 'abc', 3], ['insertion', 'x', 3], ['deletion', 'def', 7], ['insertion', 'wxyz', 7],
  ])
  assert.equal(text(createDocumentRevisionPreview(candidate, 'original')), 'A abc B def C')
})

test('review listing and decisions share view/edit permission and bulk resolution is atomic', () => {
  const draft = edit(fixture('AB'), 1, 1, 'x')
  draft.permissionRules = [{ id: 'view', scope: 'paragraph', targetId: 'p', action: 'view', effect: 'deny', userIds: ['second'] }]
  const before = JSON.stringify(draft)
  assert.deepEqual(readDocumentReview(draft, second, false).items, [])
  assert.throws(() => resolveDocumentRevisions(draft, 'reject', { all: true }, second))
  assert.equal(JSON.stringify(draft), before)
  draft.permissionRules[0].action = 'edit'
  assert.equal(readDocumentReview(draft, second, false).items[0].editable, false)
  assert.throws(() => resolveDocumentRevisions(draft, 'accept', { id: revisions(draft)[0].id }, second))
})

test('native run revisions normalize without flattening imported formatting or unsupported records', () => {
  const doc = fixture('A🙂Z')
  const sourceRefs = (start, end) => [{ story: 'body', nodeId: 'p', offsetEncoding: 'utf-16', start, end }]
  applyImportedDocumentRevisions(doc, { version: 1, tracking: false, revisions: [
    { id: '1', kind: 'deletion', scope: 'text', sourceRefs: sourceRefs(1, 1), author: 'Word', text: 'B', content: [{ children: [{ type: 'text', text: 'B', style: { bold: true } }] }] },
    { id: '2', kind: 'insertion', scope: 'text', sourceRefs: sourceRefs(1, 3), author: 'Word', text: '🙂' },
    { id: '3', kind: 'formatting', scope: 'paragraph', sourceRefs: sourceRefs(0, 4), properties: { before: [] } },
  ] }, (raw, id) => ({ ...createRun(raw.text, raw.style), id }))
  assert.equal(revisions(doc)[0].runs[0].bold, true)
  assert.equal(revisions(doc)[1].endOffset, 3)
  assert.equal(documentRevisionState(doc).unresolved[0].source.id, '3')
  assert.throws(() => resolveDocumentRevisions(doc, 'accept', { all: true }, editor))
  assert.equal(resolveDocumentRevisions(doc, 'accept', { id: '2' }, editor).resolved[0], '2')
})


test('native soft breaks and tabs restore as one paragraph; complex break sources stay unresolved', () => {
  const base = fixture('A\n\t🙂Z'), complex = cloneModel(base)
  complex.blocks[0].metadata.nativeComplexInlineBreak = true
  const sourceRefs = (start, end = start) => [{ story: 'body', nodeId: 'p', offsetEncoding: 'utf-16', start, end }]
  const imported = { version: 1, tracking: false, revisions: [
    { id: 'removed', kind: 'deletion', scope: 'text', sourceRefs: sourceRefs(1), author: 'Word', text: '\t\n',
      content: [{ children: [{ type: 'text', text: '\t\n', style: { bold: true } }] }] },
    { id: 'added', kind: 'insertion', scope: 'text', sourceRefs: sourceRefs(1, 5), author: 'Word', text: '\n\t🙂' },
  ] }
  for (const target of [base, complex]) applyImportedDocumentRevisions(target, imported,
    (raw, id) => ({ ...createRun(raw.text, raw.style), id }))
  assert.deepEqual(documentRevisionState(complex).unresolved.map(item => item.id), ['removed', 'added'])
  const removed = revisions(base)[0]
  assert.equal(removed.runs[0].text, '\t\u2028')
  assert.equal(removed.runs[0].bold, true)
  assert.equal(createDocumentRevisionPreview(base, 'original').blocks.length, 1)
  resolveDocumentRevisions(base, 'reject', { all: true }, editor)
  assert.equal(text(base), 'A\t\u2028Z')
  assert.equal(base.blocks.length, 1)

  const tracked = edit(fixture('A\nZ'), 1, 2, '\t')
  assert.deepEqual(revisions(tracked).map(item => item.kind), ['deletion', 'insertion'])
  resolveDocumentRevisions(tracked, 'reject', { all: true }, editor)
  assert.equal(text(tracked), 'A\u2028Z')
})

test('derived text refreshes rebase old anchors without looking like the author changed the cache', () => {
  const before = edit(fixture('Cache: A tail'), 9, 9, '🙂')
  const draft = cloneModel(before)
  replaceSelectionText(draft, selection(7, 8), 'expanded', undefined, { cacheUpdate: true })
  const end = text(draft).length
  replaceSelectionText(draft, selection(end), '!')
  reconcileDocumentRevisionsAfterEdit(before, draft, second)
  const items = readDocumentReview(draft, editor, true).items
  assert.deepEqual(items.map(item => [item.author, item.text, item.selection.anchor.offset]), [
    ['Mira', '🙂', 16], ['Alix', '!', end],
  ])
})

test('a Word cache refresh has no tracked entries when applied to a paragraph by itself', () => {
  const before = fixture('Source A'), draft = cloneModel(before)
  draft.blocks[0].runs = [createRun('Source linked')]
  noteDocumentRevisionTextEdit(draft, 'p', { start: 7, end: 8, text: 'linked' })
  reconcileDocumentRevisionsAfterEdit(before, draft, editor)
  assert.deepEqual(revisions(draft), [])
})

test('marked preview decorates inserted and deleted text using offsets from the same detached model', () => {
  const base = fixture('AxB')
  const candidate = edit(base, 1, 2, '🙂')
  const marked = createDocumentRevisionPreview(candidate, 'markup')
  assert.deepEqual(marked.blocks[0].runs.filter(run => run.text).map(run => [run.text, !!run.underline, !!run.strike]), [
    ['A', false, false], ['x', false, true], ['🙂', true, false], ['B', false, false],
  ])
  assert.equal(text(candidate), 'A🙂B')
  assert.equal(revisions(candidate).length, 2)
})

test('the live Canvas marker follows a rewrapped deletion at the line start and a deletion at paragraph end', () => {
  let draft = edit(fixture('abcdef'), 2, 3, '')
  draft = edit(draft, 4, 5, '')
  const marks = documentRevisionMarkers(draft, editor)
  assert.equal(documentRevisionOnLine(marks, 'p', 0, 2), false)
  assert.equal(documentRevisionOnLine(marks, 'p', 2, 3), true)
  assert.equal(documentRevisionOnLine(marks, 'p', 3, 4), true)
  assert.equal(documentRevisionOnLine(marks, 'different', 0, 4), false)
})
