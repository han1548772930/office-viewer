import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, runText } from '../src/features/document/model/document-model.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { resolveDocumentNoteLabels } from '../src/features/document/notes/document-note-numbering.ts'
import { setDocumentNoteSettings } from '../src/features/document/notes/document-note-settings.ts'
import { DocumentNoteCapacityBacktracking } from '../src/features/document/layout/document-note-capacity.ts'
import { DocumentNoteConvergenceBudget } from '../src/features/document/layout/document-note-convergence.ts'
import { documentNoteFootprint, sameDocumentNoteFootprint } from '../src/features/document/layout/document-note-footprint.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'

// Deferred contract drafts; no execution, browser, Office or performance acceptance claimed.
const paragraph = (id, text = id) => {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact',
    wordWrap: true, widowControl: false, keepLines: false, keepNext: false })
  return block
}
const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
function fixture() {
  const model = createBlankDocument(); model.blocks = [paragraph('body', 'AB')]
  model.page = { width: 200, height: 220, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 }
  const point = { blockId: 'body', offset: 1 }
  insertDocumentNote(model, { anchor: point, focus: point }, 'footnote', { noteId: 'root', content: story([paragraph('note', 'N')]) })
  const references = new Map([['footnote:root', 0]]), labels = resolveDocumentNoteLabels(model, references)
  const state = (height, pages = [0, 1]) => ({ references, reservations: new Map([[0, 20], [1, height]]),
    footnoteNotices: new Set(), endnoteNotices: new Set(), separators: new Map(), notePages: new Map([['footnote:root', pages]]) })
  return { model, labels, state, floors: new Map(), tracker: new DocumentNoteCapacityBacktracking() }
}
const retreat = value => ({ runId: value.labels.get('footnote:root').reference.run.id, page: 1, noteKey: 'footnote:root' })

test('continuation-only page pressure retreats its earlier body reference without changing content', () => {
  const value = fixture(), before = structuredClone(value.model)
  value.tracker.observe(value.state(30), value.labels, value.floors)
  value.tracker.observe(value.state(50), value.labels, value.floors)
  assert.deepEqual(value.tracker.observe(value.state(30), value.labels, value.floors), retreat(value))
  assert.deepEqual(value.model, before); assert.equal(value.floors.size, 0)
})

test('a changing continuation footprint is a real cycle even when total reservations stay equal', () => {
  const value = fixture()
  value.tracker.observe(value.state(30, [0, 1]), value.labels, value.floors)
  value.tracker.observe(value.state(30, [0, 2]), value.labels, value.floors)
  assert.deepEqual(value.tracker.observe(value.state(30, [0, 1]), value.labels, value.floors), retreat(value))
})

test('pressure from a temporarily missing note fragment retains the owner from the alternate state', () => {
  const value = fixture(), missing = value.state(30, [])
  value.tracker.observe(missing, value.labels, value.floors)
  value.tracker.observe(value.state(30, [2]), value.labels, value.floors)
  assert.deepEqual(value.tracker.observe(missing, value.labels, value.floors), retreat(value))
})

test('long continuation-only cycles survive eviction of the short history', () => {
  const value = fixture(); let result
  for (let pass = 0; pass < 400 && !result; pass++) result = value.tracker.observe(value.state(20 + pass % 80), value.labels, value.floors)
  assert.deepEqual(result, retreat(value))
})

test('unrelated page pressure cannot move a note whose continuation does not touch that page', () => {
  const value = fixture()
  value.tracker.observe(value.state(30, [0, 2]), value.labels, value.floors)
  value.tracker.observe(value.state(50, [0, 2]), value.labels, value.floors)
  assert.equal(value.tracker.observe(value.state(30, [0, 2]), value.labels, value.floors), undefined)
})

test('nested continuation pressure reaches the body owner while story-only roots remain immovable', () => {
  const value = fixture(), root = value.labels.get('footnote:root')
  value.labels.set('endnote:child', { ...root, reference: { ...root.reference, run: { ...root.reference.run, id: 'nested-run' },
    host: { kind: 'note', noteKind: 'footnote', noteId: 'root' } } })
  const state = height => ({ ...value.state(height, [0]), notePages: new Map([['footnote:root', [0]], ['endnote:child', [1, 2]]]) })
  value.tracker.observe(state(30), value.labels, value.floors)
  value.tracker.observe(state(50), value.labels, value.floors)
  assert.deepEqual(value.tracker.observe(state(30), value.labels, value.floors), retreat(value))
  value.labels.set('footnote:root', { ...root, reference: { ...root.reference,
    host: { kind: 'story', sectionId: 'first', story: 'headerDefault' } } })
  value.tracker.observe(state(30), value.labels, value.floors)
  value.tracker.observe(state(50), value.labels, value.floors)
  assert.equal(value.tracker.observe(state(30), value.labels, value.floors), undefined)
})

test('capacity snapshots own their footprint arrays and ignore duplicate or reordered page membership', () => {
  const value = fixture(), pages = [1, 0, 1], first = value.state(30, pages)
  value.tracker.observe(first, value.labels, value.floors); pages.push(3)
  value.tracker.observe(value.state(50), value.labels, value.floors)
  assert.deepEqual(value.tracker.observe(value.state(30, [0, 1]), value.labels, value.floors), retreat(value))
})

test('dependency stability requires unchanged continuation reservations and notice kinds', () => {
  const value = fixture(), budget = new DocumentNoteConvergenceBudget(value.labels)
  budget.completePass(value.state(30), value.labels); budget.completePass(value.state(50), value.labels)
  assert.equal(budget.allowedPasses, 65)
  const current = value.state(50); current.footnoteNotices.add(1)
  budget.completePass(current, value.labels); assert.equal(budget.allowedPasses, 65)
  budget.completePass(current, value.labels); assert.equal(budget.allowedPasses, 66)
})

test('invalid continuation pages or reservations cannot earn progress credits', () => {
  for (const page of [-1, 40_000, 0.5, NaN]) {
    const value = fixture(), budget = new DocumentNoteConvergenceBudget(value.labels)
    budget.completePass(value.state(30, [0, page]), value.labels); assert.equal(budget.allowedPasses, 64)
  }
  for (const height of [-1, NaN, Infinity]) {
    const value = fixture(), budget = new DocumentNoteConvergenceBudget(value.labels)
    budget.completePass(value.state(height), value.labels); assert.equal(budget.allowedPasses, 64)
  }
})

test('footprint separates note kinds, deduplicates fragments and retains decoration-only pages', () => {
  const note = (kind, id, page) => ({ host: { kind: 'note', noteKind: kind, noteId: id }, page })
  const source = { auxiliaryContent: [note('footnote', 'same', 2), note('footnote', 'same', 0), note('footnote', 'same', 2),
    note('endnote', 'same', 3), { host: { kind: 'story' }, page: 5 }], noteDecorations: [
    { noteKind: 'footnote', sourceNoteId: 'same', page: 1 }, { noteKind: 'footnote', page: 6 },
    { noteKind: 'endnote', sourceNoteId: 'decoration-only', page: 4 }] }
  const before = structuredClone(source), footprint = documentNoteFootprint(source)
  assert.deepEqual([...footprint], [['footnote:same', [0, 1, 2]], ['endnote:same', [3]], ['endnote:decoration-only', [4]]])
  assert.equal(sameDocumentNoteFootprint(footprint, new Map([...footprint].reverse())), true)
  assert.equal(sameDocumentNoteFootprint(footprint, new Map([...footprint, ['footnote:orphan', [4]]])), false)
  assert.deepEqual(source, before)
})

test('joint layout retains long note and decoration source text with an actual continuation footprint', () => {
  const value = fixture(), blocks = Array.from({ length: 24 }, (_, index) => paragraph('long-' + index, 'Note ' + index))
  value.model.footnotes.root.content = story(blocks)
  setDocumentNoteSettings(value.model, 'footnote', { separator: story([paragraph('separator', 'S')]),
    continuationSeparator: story([paragraph('continuation', 'C')]), continuationNotice: story([paragraph('notice', 'N')]) })
  const before = structuredClone(value.model), result = layoutDocument(value.model, { measure: text => [...text].length * 6 }),
    footprint = documentNoteFootprint(result), lines = result.auxiliaryContent.filter(content => content.host.kind === 'note'
      && content.host.noteId === 'root').flatMap(content => content.lines)
  assert.ok(footprint.get('footnote:root').length > 1)
  assert.equal(result.diagnostics?.some(item => item.code === 'DOCUMENT_NOTE_LAYOUT_NOT_CONVERGED') ?? false, false)
  for (const block of blocks) assert.equal(lines.filter(line => line.target.blockId === block.id).flatMap(line => line.glyphs)
    .filter(glyph => glyph.note?.role !== 'bodyLabel').map(glyph => glyph.text).join(''), runText(block.runs))
  assert.deepEqual(value.model, before)
})
