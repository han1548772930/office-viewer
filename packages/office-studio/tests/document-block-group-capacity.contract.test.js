import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable, runText } from '../src/features/document/model/document-model.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { appendDocumentBlocks } from '../src/features/document/layout/document-block-layout.ts'
import { createDocumentFlowResult } from '../src/features/document/layout/document-note-layout-common.ts'
import { documentBlockTransactionRanges } from '../src/features/document/layout/document-block-transaction.ts'
import { DocumentNoteCapacityBacktracking } from '../src/features/document/layout/document-note-capacity.ts'
import { resolveDocumentNoteLabels } from '../src/features/document/notes/document-note-numbering.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { setDocumentNoteSettings } from '../src/features/document/notes/document-note-settings.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'

// Unrun drafts. Source fidelity, Office behavior and performance remain unaccepted.
const measurer = { measure: text => [...text].length * 10 }
const paragraph = (id, text = id, patch = {}) => {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true,
    widowControl: true, keepLines: false, keepNext: false, pageBreakBefore: false, ...patch })
  return block
}
function tableBlock(id, text, options = {}) {
  const table = createTable(options.rows ?? 1, options.columns ?? 1)
  for (const [r, row] of table.rows.entries()) for (const [c, cell] of row.cells.entries())
    cell.blocks = [paragraph(`${id}-${r}-${c}`, text)]
  if (options.header) table.headerRowCount = 1
  return { ...paragraph(id, ''), type: 'table', runs: [], metadata: { table } }
}
const columns = (id, left, right = [paragraph(id + '-right', 'R')]) => ({ ...paragraph(id, ''), type: 'columns', runs: [],
  columns: { version: 1, layout: 'fixed', responsive: 'shrink', gap: 0, minHeight: 1, horizontalPadding: 0,
    columns: [{ id: id + '-a', widthRatio: 1, blocks: left }, { id: id + '-b', widthRatio: 1, blocks: right }] } })
function model(blocks = []) {
  const value = createBlankDocument(); value.blocks = blocks; value.metadata.documentCompatibility = { version: 1, mode: 15 }
  value.page = { width: 120, height: 140, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 }
  return value
}
function setup(blocks, known = false, widths = [80, 200]) {
  const value = model(blocks), base = new DocumentSectionFlow(value).page, committed = []
  const frame = local => ({ ...base, index: local, y: base.y + 200 * local, width: widths[Math.min(local, widths.length - 1)] + 40,
    content: { ...base.content, y: base.content.y + 200 * local, width: widths[Math.min(local, widths.length - 1)] }, pageNumber: local + 1,
    sectionPageIndex: local, columnCount: 1, columnGap: 0 })
  const options = { pageFrame: local => { assert.equal(local, committed.length); committed.push(local); return frame(local) },
    ...(known ? { previewPageFrame: frame } : {}) }, flow = new DocumentSectionFlow(value, options)
  return { value, flow, result: createDocumentFlowResult(flow), options, committed }
}
const append = (state, blocks = state.value.blocks, options = {}) => appendDocumentBlocks(blocks, state.flow, state.result, measurer, { balanceColumns: false, ...options })
const lines = (state, id) => state.result.lines.filter(line => (line.target.cellBlockId ?? line.target.blockId) === id && !line.repeatedHeader)
const signature = state => ({ lines: state.result.lines.map(line => [line.target, line.page, line.column, line.x, line.y, line.width, line.height, line.start, line.end,
  line.glyphs.map(glyph => glyph.text).join(''), line.repeatedHeader]), cells: state.result.cells, tables: state.result.tableFragments,
  containers: state.result.containers, structures: state.result.structureFragments, dividers: state.result.dividers })
function exactSource(state, block) {
  const output = lines(state, block.id).sort((a, b) => a.start - b.start)
  assert.equal(output.flatMap(line => line.glyphs).map(glyph => glyph.text).join(''), runText(block.runs))
  assert.equal(output.at(-1).end, runText(block.runs).length)
}

test('transaction groups retain a full keep chain and its table while stopping at explicit and paragraph breaks', () => {
  const blocks = [paragraph('a', 'A', { keepNext: true }), paragraph('b', 'B', { keepNext: true }), tableBlock('table', 'T'),
    { ...paragraph('break', ''), type: 'pageBreak' }, paragraph('c', 'C', { keepNext: true }), paragraph('d', 'D', { pageBreakBefore: true })]
  const flow = new DocumentSectionFlow(model(blocks)), ranges = [...documentBlockTransactionRanges(blocks, flow)]
  assert.deepEqual(ranges, [{ start: 0, end: 3, replayable: true }, { start: 3, end: 4, replayable: false },
    { start: 4, end: 5, replayable: true }, { start: 5, end: 6, replayable: true }])
})

test('an unknown table destination restores a previously placed kept predecessor when the provider fails', () => {
  const state = setup([]), prefix = paragraph('prefix', 'P'), preceding = paragraph('heading', 'H', { keepNext: true }), table = tableBlock('table', 'T'.repeat(120))
  append(state, [prefix]); const before = structuredClone(state.flow.pages), oldLine = state.result.lines[0], fault = new Error('table frame unavailable')
  state.options.pageFrame = () => { throw fault }
  assert.throws(() => append(state, [preceding, table]), error => error === fault)
  assert.deepEqual(state.flow.pages, before); assert.deepEqual(state.result.lines, [oldLine]); assert.equal(state.result.lines[0], oldLine)
  assert.equal(state.result.cells.length, 0); assert.equal(state.result.tableFragments, undefined)
})

test('an entire split table replays from source with exact cells and headers after unknown width discovery', () => {
  const table = tableBlock('table', 'A😀B'.repeat(12), { rows: 3, columns: 2, header: true }), before = structuredClone(table)
  const known = setup([table], true), unknown = setup([table])
  append(known); append(unknown); assert.deepEqual(signature(unknown), signature(known))
  for (const row of table.metadata.table.rows) for (const cell of row.cells) exactSource(unknown, cell.blocks[0])
  assert.deepEqual(table, before); assert.deepEqual(unknown.committed, Array.from({ length: unknown.committed.length }, (_, i) => i))
})

test('multi-member kept paragraphs and a table reflow as one source group without duplicate borders or headings', () => {
  const blocks = [paragraph('a', 'A'.repeat(56), { keepNext: true }), { ...paragraph('b', 'B', { keepNext: true }), type: 'heading', level: 1 },
    tableBlock('table', 'T'.repeat(32))]
  const known = setup(blocks, true), unknown = setup(blocks), before = structuredClone(blocks)
  append(known); append(unknown); assert.deepEqual(signature(unknown), signature(known)); assert.deepEqual(blocks, before)
  exactSource(unknown, blocks[0]); exactSource(unknown, blocks[1]); assert.equal(unknown.result.headings.filter(item => item.id === 'b').length, 1)
})

test('failure in a later independent sibling restores earlier sibling source and structure fragments together', () => {
  const group = columns('group', [paragraph('first', 'F')], [tableBlock('table', 'T'.repeat(160))]), state = setup([group]), before = structuredClone(state.flow.pages)
  const fault = new Error('sibling destination unavailable'); state.options.pageFrame = () => { throw fault }
  assert.throws(() => append(state), error => error === fault)
  assert.deepEqual(state.flow.pages, before); assert.equal(state.result.lines.length, 0); assert.equal(state.result.cells.length, 0)
  assert.equal(state.result.containers, undefined); assert.equal(state.result.structureFragments, undefined)
})

test('nested structure and table groups retain full source geometry across unknown destinations', () => {
  const group = columns('group', [tableBlock('table', 'T'.repeat(64), { rows: 2 })], [paragraph('sibling', 'S'.repeat(100))]),
    known = setup([group], true, [160, 400]), unknown = setup([group], false, [160, 400]), before = structuredClone(group)
  append(known); append(unknown); assert.deepEqual(signature(unknown), signature(known)); assert.deepEqual(group, before)
  exactSource(unknown, group.columns.columns[1].blocks[0])
})

test('a nested section boundary is excluded from append rollback and its external callback runs only once', () => {
  const section = { ...paragraph('section', ''), type: 'sectionBreak', runs: [], sectionBreak: { type: 'nextPage' } },
    group = { ...paragraph('quote', ''), type: 'quote', children: [section, paragraph('after', 'A'.repeat(60))] }, state = setup([group])
  assert.equal([...documentBlockTransactionRanges([group], state.flow)][0].replayable, false)
  let calls = 0; append(state, undefined, { beforeSectionBreak: () => { calls++ } })
  assert.equal(calls, 1); exactSource(state, group.children[1])
})

test('paragraph continuations retain their initial source offset and do not replay already consumed prefix rows', () => {
  const block = paragraph('subject', 'B'.repeat(100)), state = setup([block])
  append(state, [block], { continuation: { offset: 24, lineIndex: 3 } })
  const output = lines(state, block.id)
  assert.equal(output[0].start, 24); assert.equal(output.at(-1).end, 100)
  assert.equal(output.flatMap(line => line.glyphs).map(glyph => glyph.text).join(''), 'B'.repeat(76))
})

const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
function notesModel() {
  const value = model([paragraph('body', 'ABC')])
  for (const [id, offset] of [['first', 1], ['last', 3]]) {
    const point = { blockId: 'body', offset }
    insertDocumentNote(value, { anchor: point, focus: point }, 'footnote', { noteId: id, content: story([paragraph(id + '-text', 'N')]) })
  }
  return value
}
const capacityState = (references, height, patch = {}) => ({ references: new Map(references), reservations: new Map([[0, height]]),
  footnoteNotices: new Set(), endnoteNotices: new Set(), separators: new Map([[0, 'separator']]), ...patch })

test('a real repeated capacity cycle retreats only the last responsible body reference', () => {
  const value = notesModel(), pages = new Map([['footnote:first', 0], ['footnote:last', 0]]), labels = resolveDocumentNoteLabels(value, pages),
    tracker = new DocumentNoteCapacityBacktracking(), floors = new Map(), before = structuredClone(value)
  assert.equal(tracker.observe(capacityState(pages, 20), labels, floors), undefined)
  assert.equal(tracker.observe(capacityState(pages, 40), labels, floors), undefined)
  assert.deepEqual(tracker.observe(capacityState(pages, 20), labels, floors), { runId: labels.get('footnote:last').reference.run.id, page: 1, noteKey: 'footnote:last' })
  assert.deepEqual(value, before)
})

test('changing note reservations without repeating state does not impose speculative reference floors', () => {
  const value = notesModel(), pages = new Map([['footnote:first', 0], ['footnote:last', 0]]), labels = resolveDocumentNoteLabels(value, pages),
    tracker = new DocumentNoteCapacityBacktracking(), floors = new Map()
  for (const height of [20, 40, 60, 80]) assert.equal(tracker.observe(capacityState(pages, height), labels, floors), undefined)
  assert.equal(floors.size, 0)
})

test('a floor change starts a new cycle epoch and does not reuse a stale lower-page recurrence', () => {
  const value = notesModel(), pages = new Map([['footnote:first', 0], ['footnote:last', 0]]), labels = resolveDocumentNoteLabels(value, pages),
    tracker = new DocumentNoteCapacityBacktracking(), floors = new Map()
  tracker.observe(capacityState(pages, 20), labels, floors); tracker.observe(capacityState(pages, 40), labels, floors)
  floors.set(labels.get('footnote:last').reference.run.id, 1)
  assert.equal(tracker.observe(capacityState(pages, 20), labels, floors), undefined)
})

test('notice and separator cycles participate in joint capacity backtracking without inflating reservations', () => {
  const value = notesModel(), pages = new Map([['footnote:first', 0], ['footnote:last', 0]]), labels = resolveDocumentNoteLabels(value, pages), tracker = new DocumentNoteCapacityBacktracking()
  const first = capacityState(pages, 20), second = capacityState(pages, 20, { footnoteNotices: new Set([0]), separators: new Map([[0, 'continuationSeparator']]) })
  tracker.observe(first, labels, new Map()); tracker.observe(second, labels, new Map())
  assert.equal(tracker.observe(first, labels, new Map()).page, 1); assert.equal(first.reservations.get(0), 20)
})

test('references in nested notes retreat their reachable body owner and never mutate the nested author position', () => {
  const value = notesModel(), owner = value.footnotes.last.content.blocks[0], point = { blockId: owner.id, offset: 1 }
  // Public editing is scoped; the label graph below uses its real host record.
  const labels = resolveDocumentNoteLabels(value, new Map([['footnote:first', 0], ['footnote:last', 0]])), parent = labels.get('footnote:last')
  labels.set('footnote:nested', { ...parent, reference: { ...parent.reference, run: { ...parent.reference.run, id: 'nested-run' },
    host: { kind: 'note', noteKind: 'footnote', noteId: 'last' }, point } })
  const pages = new Map([['footnote:first', 0], ['footnote:last', 0], ['footnote:nested', 2]]), tracker = new DocumentNoteCapacityBacktracking(), floors = new Map()
  const a = capacityState(pages, 0, { reservations: new Map([[2, 20]]) }), b = capacityState(pages, 0, { reservations: new Map([[2, 40]]) })
  tracker.observe(a, labels, floors); tracker.observe(b, labels, floors)
  assert.deepEqual(tracker.observe(a, labels, floors), { runId: parent.reference.run.id, page: 1, noteKey: 'footnote:last' })
})

test('capacity recurrence without an editable body owner or beyond the physical page budget preserves unknown status', () => {
  const value = notesModel(), pages = new Map([['footnote:last', 39_999]]), labels = resolveDocumentNoteLabels(value, pages), tracker = new DocumentNoteCapacityBacktracking()
  const a = capacityState(pages, 0, { reservations: new Map([[39_999, 20]]) }), b = capacityState(pages, 0, { reservations: new Map([[39_999, 40]]) })
  tracker.observe(a, labels, new Map()); tracker.observe(b, labels, new Map()); assert.equal(tracker.observe(a, labels, new Map()), undefined)
  const hosted = new Map([...labels].map(([key, label]) => [key, { ...label,
    reference: { ...label.reference, host: { kind: 'story', sectionId: 'first', story: 'headerDefault' } } }]))
  const hostedPages = new Map([['footnote:last', 0]]), other = new DocumentNoteCapacityBacktracking()
  other.observe(capacityState(hostedPages, 20), hosted, new Map()); other.observe(capacityState(hostedPages, 40), hosted, new Map())
  assert.equal(other.observe(capacityState(hostedPages, 20), hosted, new Map()), undefined)
})

test('joint body and table-footnote layout preserves complete source with repeated page numbering and notes', () => {
  const value = notesModel(), table = tableBlock('body-table', 'T'.repeat(100), { rows: 2 }); value.blocks.push(table)
  setDocumentNoteSettings(value, 'footnote', { restart: 'eachPage', separator: story([paragraph('separator', 'S')]),
    continuationSeparator: story([paragraph('continuation', 'C')]), continuationNotice: story([paragraph('notice', 'N')]) })
  value.footnotes.last.content = story([paragraph('note-long', 'N'.repeat(160))])
  const before = structuredClone(value), result = layoutDocument(value, measurer)
  assert.equal(result.diagnostics?.some(item => item.code === 'DOCUMENT_NOTE_LAYOUT_NOT_CONVERGED') ?? false, false)
  assert.equal(result.auxiliaryContent.filter(item => item.host.kind === 'note' && item.host.noteId === 'last').flatMap(item => item.lines)
    .filter(line => line.target.blockId === 'note-long').flatMap(line => line.glyphs).filter(glyph => glyph.note?.role !== 'bodyLabel').map(glyph => glyph.text).join(''), 'N'.repeat(160))
  assert.deepEqual(value, before)
})
