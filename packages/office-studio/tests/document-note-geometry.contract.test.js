import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { resolveDocumentNoteLabels } from '../src/features/document/notes/document-note-numbering.ts'
import { DocumentNoteCapacityBacktracking } from '../src/features/document/layout/document-note-capacity.ts'
import { DocumentNoteConvergenceBudget } from '../src/features/document/layout/document-note-convergence.ts'
import { documentNoteLayoutGeometry, sameDocumentNoteLayoutGeometry } from '../src/features/document/layout/document-note-geometry.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'

// Deferred drafts: page/column equality, real layout and cycle contracts run in unified verification.
const box = (x = 20, y = 40, width = 80, height = 20) => ({ x, y, width, height })
const marker = { role: 'reference', noteKind: 'footnote', noteId: 'n' }
const line = (column = 0, patch = {}) => ({ ...box(20 + column * 100), page: 0, sectionId: 'first', sectionFragment: 0,
  column, target: { blockId: 'body' }, start: 0, end: 1, glyphs: [{ note: marker }], ...patch })
const note = (column = 0, patch = {}) => ({ ...box(20 + column * 100, 160), page: 0,
  host: { kind: 'note', noteKind: 'footnote', noteId: 'n' }, lines: [line(column, { y: 160, target: { blockId: 'note' }, glyphs: [] })],
  columns: [{ ...box(20 + column * 100, 160, 80, 40), index: column, usedHeight: 20 }],
  cells: [], images: [], dividers: [], tableFragments: [], continuedBefore: false, continuedAfter: false, ...patch })
const derived = (body = [line()], notes = [note()]) => ({ lines: body, auxiliaryContent: notes, noteDecorations: [], pageHeaderFooters: [] })

function sourceFixture() {
  const model = createBlankDocument(); model.id = 'column-geometry'; model.blocks = [{ ...createParagraph('AB'), id: 'body' }]
  const point = { blockId: 'body', offset: 1 }
  insertDocumentNote(model, { anchor: point, focus: point }, 'footnote', { noteId: 'n', text: 'A note.' })
  const labels = resolveDocumentNoteLabels(model, new Map([['footnote:n', 0]]))
  return { model, labels, runId: labels.get('footnote:n').reference.run.id }
}
function state(reference = 'reference-column-0', frame = 'note-column-0') {
  return { references: new Map([['footnote:n', 0]]), reservations: new Map([[0, 40]]), footnoteNotices: new Set(),
    endnoteNotices: new Set(), separators: new Map([[0, 'separator']]), notePages: new Map([['footnote:n', [0]]]),
    referenceFrames: new Map([['footnote:n', reference]]), noteFrames: new Map([['footnote:n', [{ page: 0, signature: frame }]]]) }
}

test('same page and reservation do not hide a reference or source note moving to another column', () => {
  const initial = derived(), before = structuredClone(initial), a = documentNoteLayoutGeometry(initial)
  assert.equal(sameDocumentNoteLayoutGeometry(a, documentNoteLayoutGeometry(derived([line(1)]))), false)
  assert.equal(sameDocumentNoteLayoutGeometry(a, documentNoteLayoutGeometry(derived([line()], [note(1)]))), false)
  assert.equal(sameDocumentNoteLayoutGeometry(a, documentNoteLayoutGeometry(derived())), true)
  assert.deepEqual(initial, before, 'frame signatures must not normalize source or edit the derived layout')
})

test('source-boundary and capacity changes stay visible even when fragment rectangles remain equal', () => {
  const a = documentNoteLayoutGeometry(derived()), changed = note()
  changed.lines[0].end = 2
  assert.equal(sameDocumentNoteLayoutGeometry(a, documentNoteLayoutGeometry(derived([line()], [changed]))), false)
  const smaller = note(); smaller.columns[0].height = 30
  assert.equal(sameDocumentNoteLayoutGeometry(a, documentNoteLayoutGeometry(derived([line()], [smaller]))), false)
})

test('repeated table headers cannot replace the first real source reference frame', () => {
  const a = documentNoteLayoutGeometry(derived([line(1), line(0, { repeatedHeader: true })]))
  const b = documentNoteLayoutGeometry(derived([line(0, { repeatedHeader: true }), line(1)]))
  assert.deepEqual([...a.references], [...b.references])
  assert.equal(sameDocumentNoteLayoutGeometry(a, documentNoteLayoutGeometry(derived([line(0)]))), false)
})

test('column-only cycles retreat the owning body reference while snapshots own their frame data', () => {
  const source = sourceFixture(), before = structuredClone(source.model), tracker = new DocumentNoteCapacityBacktracking(), floors = new Map()
  const first = state(); tracker.observe(first, source.labels, floors)
  first.noteFrames.get('footnote:n')[0].signature = 'mutated-by-caller'
  tracker.observe(state('reference-column-0', 'note-column-1'), source.labels, floors)
  assert.deepEqual(tracker.observe(state(), source.labels, floors), { runId: source.runId, page: 1, noteKey: 'footnote:n' })
  assert.deepEqual(source.model, before); assert.equal(floors.size, 0)
  const referenceTracker = new DocumentNoteCapacityBacktracking()
  referenceTracker.observe(state(), source.labels, floors)
  referenceTracker.observe(state('reference-column-1'), source.labels, floors)
  assert.equal(referenceTracker.observe(state(), source.labels, floors).runId, source.runId)
})

test('a note earns stability only after its reference and physical frames stop changing', () => {
  const source = sourceFixture(), budget = new DocumentNoteConvergenceBudget(source.labels)
  budget.completePass(state(), source.labels); budget.completePass(state('reference-column-1'), source.labels)
  assert.equal(budget.allowedPasses, 65)
  budget.completePass(state('reference-column-1', 'note-column-1'), source.labels)
  assert.equal(budget.allowedPasses, 65)
  budget.completePass(state('reference-column-1', 'note-column-1'), source.labels)
  assert.equal(budget.allowedPasses, 66)
})

test('column reservations participate in pressure even when their page maximum stays unchanged', () => {
  const source = sourceFixture(), tracker = new DocumentNoteCapacityBacktracking(), floors = new Map()
  const a = { ...state(), columnReservations: new Map([[0, { sectionId: 'first', heights: [10, 40] }]]) }
  const b = { ...state(), columnReservations: new Map([[0, { sectionId: 'first', heights: [30, 40] }]]) }
  tracker.observe(a, source.labels, floors); tracker.observe(b, source.labels, floors)
  assert.equal(tracker.observe(a, source.labels, floors).runId, source.runId)
  const budget = new DocumentNoteConvergenceBudget(source.labels)
  budget.completePass(a, source.labels); budget.completePass(b, source.labels)
  assert.equal(budget.allowedPasses, 65)
})

test('real multi-column note layout has repeatable frame signatures and preserves source content', () => {
  const source = sourceFixture(), model = source.model
  model.page = { width: 280, height: 240, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 }
  model.sectionSetup = { columnCount: 2, columnGap: 14 }
  model.noteSettings = { ...model.noteSettings, footnote: { ...model.noteSettings?.footnote, columnCount: 0 } }
  model.blocks.unshift({ ...createParagraph('First column.'), id: 'first' }, { ...createParagraph(''), id: 'break', type: 'columnBreak', runs: [] })
  const before = structuredClone(model), measure = { measure: text => [...text].length * 6 }
  const first = layoutDocument(model, measure), second = layoutDocument(model, measure)
  const geometry = documentNoteLayoutGeometry(first)
  assert.equal(sameDocumentNoteLayoutGeometry(geometry, documentNoteLayoutGeometry(second)), true)
  assert.ok(geometry.notes.get('footnote:n').length)
  assert.ok(!first.diagnostics?.some(item => item.code === 'DOCUMENT_NOTE_LAYOUT_NOT_CONVERGED'))
  assert.deepEqual(model, before)
})

test('textless note fragments retain image identity, column, clipping and repeated table source without retaining image bytes', () => {
  const image = { ...box(21, 160, 15, 14), page: 0, blockId: 'object', sectionId: 's', column: 0, sectionFragment: 1,
    tableRootId: 'table', tableCellId: 'cell', clip: box(20, 158, 40, 40), src: 'private-image-bytes', alt: 'private-description' }
  const geometry = patch => documentNoteLayoutGeometry(derived([line()], [note(0, { lines: [], images: [{ ...image, ...patch }] })]))
  const original = geometry({})
  for (const patch of [{ blockId: 'another' }, { column: 1 }, { sectionFragment: 2 }, { x: 22 }, { repeatedHeader: true },
    { tableCellId: 'other' }, { clip: box(20, 158, 14, 40) }, { groupInstanceKey: 'copy' }]) {
    assert.equal(sameDocumentNoteLayoutGeometry(original, geometry(patch)), false)
  }
  assert.equal(sameDocumentNoteLayoutGeometry(original, geometry({ x: 21.00000001, src: 'new', alt: 'new' })), true)
  assert.doesNotMatch(original.notes.get('footnote:n')[0].signature, /private-/)
})
