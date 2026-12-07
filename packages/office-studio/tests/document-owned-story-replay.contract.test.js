import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { DocumentLayoutReplayJournal } from '../src/features/document/layout/document-layout-replay-journal.ts'
import { DocumentColumnNoteCapacity } from '../src/features/document/layout/document-column-note-capacity.ts'
import { DocumentNoteCapacityBacktracking } from '../src/features/document/layout/document-note-capacity.ts'
import { DocumentNoteStoryPagination } from '../src/features/document/layout/document-note-story-pagination.ts'
import { DocumentEndnoteLayout } from '../src/features/document/layout/document-endnote-layout.ts'
import { appendDocumentBlocks } from '../src/features/document/layout/document-block-layout.ts'
import { documentLayoutAppendCheckpoint } from '../src/features/document/layout/document-layout-checkpoint.ts'
import { DocumentNoteDecorationLayout, createDocumentFlowResult, documentNoteReferenceDisplay } from '../src/features/document/layout/document-note-layout-common.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { resolveDocumentNoteLabels } from '../src/features/document/notes/document-note-numbering.ts'
import { setDocumentNoteSettings } from '../src/features/document/notes/document-note-settings.ts'

// Implementation drafts only. No tests, browser or Office acceptance has run.
const measurer = { measure: text => [...text].length * 10 }
const paragraph = (id, text = id, patch = {}) => {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true,
    widowControl: true, keepLines: false, keepNext: false, pageBreakBefore: false, ...patch })
  return block
}
const section = (id, type = 'nextPage') => ({ ...paragraph(id, ''), type: 'sectionBreak', runs: [], sectionBreak: { type } })
const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
const columns = (left, right) => ({ ...paragraph('group', ''), type: 'columns', runs: [], columns: {
  version: 1, layout: 'fixed', responsive: 'shrink', gap: 0, horizontalPadding: 0, minHeight: 1,
  columns: [{ id: 'left', widthRatio: 1, blocks: left }, { id: 'right', widthRatio: 1, blocks: right }],
} })
function model(blocks = []) {
  const value = createBlankDocument(); value.blocks = blocks; value.metadata.documentCompatibility = { version: 1, mode: 15 }
  value.page = { width: 120, height: 140, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 }
  return value
}
function setup(blocks = [], { known = false, widths = [80, 200], note = false, sourceModel } = {}) {
  const value = sourceModel ? structuredClone(sourceModel) : model(blocks)
  if (note && !sourceModel) setDocumentNoteSettings(value, 'endnote', {
    separator: story([paragraph('separator', 'S', { widowControl: false })]),
    continuationNotice: story([paragraph('notice', 'N', { widowControl: false })]),
    continuationSeparator: story([paragraph('continuation', 'C', { widowControl: false })]),
  })
  const base = new DocumentSectionFlow(value).page, committed = [], frame = local => ({ ...base,
    index: local, y: base.y + local * 240, width: widths[Math.min(local, widths.length - 1)] + 40,
    content: { ...base.content, y: base.content.y + local * 240, width: widths[Math.min(local, widths.length - 1)] },
    pageNumber: local + 1, sectionPageIndex: local, columnCount: 1, columnGap: 0 })
  const options = { pageFrame: local => { assert.equal(local, committed.length); committed.push(local); return frame(local) },
    ...(known ? { previewPageFrame: frame } : {}) }, flow = new DocumentSectionFlow(value, options), result = createDocumentFlowResult(flow),
    decorations = createDocumentFlowResult(flow)
  if (note) {
    const layout = new DocumentNoteDecorationLayout(value, measurer), pagination = new DocumentNoteStoryPagination([result],
      (target, key) => layout.append(target, decorations, 'endnote', key, 'first', 'note'))
    options.beforePageOverflow = target => pagination.beforePageOverflow(target)
    options.onPageStart = target => pagination.onPageStart(target)
    options.previewNextFrame = (target, request) => pagination.previewNextFrame(target, request,
      (branch, key) => layout.append(branch, createDocumentFlowResult(branch), 'endnote', key, 'first', 'note'))
    options.checkpoint = () => pagination.checkpoint(decorations)
  }
  return { value, flow, result, options, committed, decorations }
}
const append = (state, blocks = state.value.blocks, options = {}) => appendDocumentBlocks(blocks, state.flow, state.result, measurer,
  { balanceColumns: false, ...options })
const text = (state, id) => state.result.lines.filter(line => line.target.blockId === id).flatMap(line => line.glyphs).map(glyph => glyph.text).join('')
const geometry = state => ({ lines: state.result.lines, decorations: state.decorations.noteDecorations, breaks: state.result.sourceBreaks })

test('a complete flow checkpoint restores earlier pages, sections and columns by their original identities', () => {
  const state = setup(); state.flow.consume(30); state.flow.nextColumn(); state.flow.consume(20)
  const before = structuredClone(state.flow.pages), originalPage = state.flow.pages[0], originalColumn = originalPage.sections[0].columns[0],
    checkpoint = state.flow.checkpoint({ allPages: true })
  originalPage.content.width = 1; originalColumn.x = -100; originalColumn.usedHeight = 99
  state.flow.nextColumn(); checkpoint.restore()
  assert.deepEqual(state.flow.pages, before); assert.equal(state.flow.pages[0], originalPage)
  assert.equal(state.flow.pages[0].sections[0].columns[0], originalColumn)
})

test('managed section callbacks and preceding content are restored after a later source failure', () => {
  const blocks = [paragraph('before', 'B'), section('break'), paragraph('after', 'A'.repeat(300))], state = setup(blocks),
    callbacks = [], fault = new Error('late section destination unavailable'), initial = structuredClone(state.flow.pages)
  state.options.pageFrame = local => { if (local >= 2) throw fault; state.committed.push(local); return {
    ...state.flow.pages[0], index: local, y: 300, content: { ...state.flow.pages[0].content, y: 320 }, pageNumber: local + 1,
  } }
  assert.throws(() => append(state, blocks, { beforeSectionBreak: id => { callbacks.push(id) },
    sectionCheckpoint: () => { const size = callbacks.length; return () => { callbacks.length = size } } }), error => error === fault)
  assert.deepEqual(callbacks, []); assert.equal(state.result.lines.length, 0); assert.equal(state.result.sourceBreaks, undefined)
  assert.deepEqual(state.flow.pages, initial)
})

test('owned section publication can repeat computation while its committed state remains unique', () => {
  const blocks = [paragraph('before', 'B'), section('break'), paragraph('after', 'A'.repeat(100))], state = setup(blocks), callbacks = []
  let evaluations = 0
  append(state, blocks, { beforeSectionBreak: id => { evaluations++; callbacks.push(id) },
    sectionCheckpoint: () => { const size = callbacks.length; return () => { callbacks.length = size } } })
  assert.ok(evaluations > 1); assert.deepEqual(callbacks, ['break'])
  assert.equal(text(state, 'before'), 'B'); assert.equal(text(state, 'after'), 'A'.repeat(100))
  assert.deepEqual(state.committed, Array.from({ length: state.committed.length }, (_, index) => index))
})

test('a retained physical frame is reused when replay moves the section boundary to that same local index', () => {
  const blocks = [section('break'), paragraph('after')], state = setup(blocks), checkpoint = state.flow.checkpoint({ allPages: true })
  state.flow.nextColumn(); const physical = { ...state.flow.page.content }; checkpoint.restore()
  state.flow.startSection('break', 'nextPage')
  assert.deepEqual(state.flow.page.content, physical); assert.deepEqual(state.committed, [0, 1])
  assert.equal(state.flow.location.sectionId, 'break')
})

test('unknown section destinations match a pure provider across preserved source breaks and paragraph suffixes', () => {
  const blocks = [paragraph('before', 'A😀B'.repeat(20)), section('break'), paragraph('after', 'C'.repeat(120))],
    unknown = setup(blocks), known = setup(blocks, { known: true }), before = structuredClone(blocks)
  append(unknown); append(known)
  assert.deepEqual(geometry(unknown), geometry(known)); assert.deepEqual(blocks, before)
})

test('a story journal can reconsider an earlier independent append after a later append discovers geometry', () => {
  const state = setup(), owner = { source: '' }, journal = new DocumentLayoutReplayJournal(state.flow, [state.result], () => {
    const source = owner.source; return () => { owner.source = source }
  })
  journal.append(() => { owner.source = 'first'; append(state, [paragraph('first', 'F')]) })
  const initial = state.result.lines[0]
  journal.append(() => { owner.source = 'last'; append(state, [paragraph('last', 'L'.repeat(100))]) })
  assert.notEqual(state.result.lines[0], initial); assert.equal(text(state, 'first'), 'F'); assert.equal(text(state, 'last'), 'L'.repeat(100))
  assert.equal(owner.source, 'last'); assert.deepEqual(state.committed, Array.from({ length: state.committed.length }, (_, index) => index))
})

test('a failed story journal restores its entire owned source sequence and preserves output published before ownership', () => {
  const state = setup(); append(state, [paragraph('published', 'P')])
  const oldLine = state.result.lines[0], journal = new DocumentLayoutReplayJournal(state.flow, [state.result], () => () => {}), fault = new Error('unavailable frame')
  journal.append(() => append(state, [paragraph('first', 'F')]))
  state.options.pageFrame = () => { throw fault }
  assert.throws(() => journal.append(() => append(state, [paragraph('last', 'L'.repeat(100))])), error => error === fault)
  assert.deepEqual(state.result.lines, [oldLine]); assert.equal(state.result.lines[0], oldLine)
  assert.throws(() => journal.append(() => {}), /故事事务/)
})

test('a journal restores source registration arrays before replaying note owners', () => {
  const state = setup(), registrations = [], journal = new DocumentLayoutReplayJournal(state.flow, [state.result], () => () => { registrations.length = 0 })
  for (const [id, content] of [['a', 'A'], ['b', 'B'.repeat(120)]]) journal.append(() => {
    registrations.push(id); append(state, [paragraph(id, content)])
  })
  assert.deepEqual(registrations, ['a', 'b']); assert.equal(text(state, 'a'), 'A'); assert.equal(text(state, 'b'), 'B'.repeat(120))
})

test('unmanaged external hooks retain ordinary single execution without implicit rollback or callback replay', () => {
  const state = setup(); let transitions = 0, sources = 0
  state.options.beforePageOverflow = () => { transitions++ }
  const journal = new DocumentLayoutReplayJournal(state.flow, [state.result], () => { throw new Error('must not capture unmanaged state') })
  journal.append(() => { sources++; append(state, [paragraph('long', 'L'.repeat(100))]) })
  assert.equal(sources, 1); assert.ok(transitions > 0); assert.equal(text(state, 'long'), 'L'.repeat(100))
})

test('endnote section checkpoint restores placed identities so re-execution republishes each real note exactly once', () => {
  const value = model([paragraph('body', 'B')]), point = { blockId: 'body', offset: 1 }
  insertDocumentNote(value, { anchor: point, focus: point }, 'endnote', { noteId: 'end', content: story([paragraph('note', 'N')]) })
  const labels = resolveDocumentNoteLabels(value), display = documentNoteReferenceDisplay(labels), flow = new DocumentSectionFlow(value),
    result = createDocumentFlowResult(flow), notes = new DocumentEndnoteLayout(value, measurer, labels, display,
      new DocumentNoteDecorationLayout(value, measurer), new Set()), restoreFlow = flow.checkpoint({ allPages: true }),
    restoreOutput = documentLayoutAppendCheckpoint(result), restoreNotes = notes.checkpoint()
  notes.finishSection(flow, result, 'first', true)
  const expected = structuredClone(result.auxiliaryContent)
  restoreFlow.restore(); restoreOutput(); restoreNotes(); notes.finishSection(flow, result, 'first', true)
  assert.deepEqual(result.auxiliaryContent, expected)
  assert.equal(new Set(result.auxiliaryContent.map(content => content.host.noteId)).size, 1)
})

test('shared note capacity records later sibling content beyond the first committed boundary', () => {
  const state = setup(), frame = { page: state.flow.page, location: state.flow.location, top: state.flow.cursor,
    x: state.flow.column.x, width: state.flow.column.width, height: state.flow.column.height }, capacity = new DocumentColumnNoteCapacity()
  capacity.observe(frame, 100, frame.top + 80)
  assert.equal(capacity.requiredBottom(frame), frame.top + 100); assert.equal(capacity.version, 1)
  capacity.observe(frame, 100, frame.top + 80); assert.equal(capacity.version, 1)
  capacity.observe(frame, 70, frame.top + 100); assert.equal(capacity.version, 1)
})

test('a different physical frame geometry cannot inherit another sibling capacity constraint', () => {
  const state = setup(), frame = { page: state.flow.page, location: state.flow.location, top: state.flow.cursor,
    x: state.flow.column.x, width: state.flow.column.width, height: state.flow.column.height }, capacity = new DocumentColumnNoteCapacity()
  capacity.observe(frame, 100, frame.top + 80)
  assert.equal(capacity.requiredBottom({ ...frame, width: frame.width / 2 }), frame.top)
  assert.equal(capacity.requiredBottom({ ...frame, top: frame.top + 20 }), frame.top + 20)
  assert.throws(() => capacity.observe(frame, Infinity, frame.top), RangeError)
})

test('a later sibling can use real free rows while the full-width notice is replayed after all siblings', () => {
  const source = columns([paragraph('early', 'B'.repeat(56))], [paragraph('later', 'S'.repeat(80))]),
    state = setup([source], { note: true, known: true, widths: [160, 400] })
  append(state)
  assert.equal(state.result.lines.filter(line => line.target.blockId === 'later' && line.page === 0).length, 5)
  for (const notice of state.decorations.noteDecorations.filter(item => item.kind === 'continuationNotice'))
    for (const line of state.result.lines.filter(line => line.page === notice.page))
      assert.ok(line.y + line.height <= notice.y + 1e-6 || line.y >= notice.y + notice.height - 1e-6)
  assert.equal(text(state, 'early'), 'B'.repeat(56)); assert.equal(text(state, 'later'), 'S'.repeat(80))
})

test('joint sibling capacity replay matches pure providers and preserves nested sources without duplicate notices', () => {
  const source = columns([paragraph('early', 'A😀B'.repeat(20))], [paragraph('later', 'S'.repeat(120))]),
    unknown = setup([source], { note: true, widths: [160, 400] }), known = setup([source], { note: true, known: true, widths: [160, 400], sourceModel: unknown.value }), before = structuredClone(source)
  // Compare two layouts of the same authored decoration identities.
  append(unknown); append(known); assert.deepEqual(geometry(unknown), geometry(known)); assert.deepEqual(source, before)
  const identities = unknown.decorations.noteDecorations.map(item => `${item.kind}:${item.page}:${item.y}`)
  assert.equal(new Set(identities).size, identities.length)
})

test('nested independent columns preserve shared notice capacity and parent location ownership', () => {
  const inner = columns([paragraph('deep', 'D'.repeat(56))], [paragraph('deep-right', 'R'.repeat(80))]); inner.id = 'inner'
  const source = columns([inner], [paragraph('outer-right', 'O'.repeat(80))]), state = setup([source], { note: true, widths: [320, 800] })
  let measurements = 0
  appendDocumentBlocks(state.value.blocks, state.flow, state.result, { measure(text) {
    if (++measurements > 100000) throw new Error('Nested column layout exceeded the finite fixture measurement budget')
    return measurer.measure(text)
  } }, { balanceColumns: false })
  assert.equal(text(state, 'deep'), 'D'.repeat(56)); assert.equal(text(state, 'deep-right'), 'R'.repeat(80))
  assert.equal(text(state, 'outer-right'), 'O'.repeat(80))
  for (const line of state.result.lines) assert.ok(state.flow.pages.find(page => page.index === line.page).sections
    .some(section => section.fragment === line.sectionFragment && section.columns.some(column => column.index === line.column)))
})

function capacityFixture() {
  const value = model([paragraph('body', 'B')]), point = { blockId: 'body', offset: 1 }
  insertDocumentNote(value, { anchor: point, focus: point }, 'footnote', { noteId: 'root', content: story([paragraph('note', 'N')]) })
  const references = new Map([['footnote:root', 0]]), labels = resolveDocumentNoteLabels(value, references)
  return { value, labels, floors: new Map(), tracker: new DocumentNoteCapacityBacktracking(),
    state: height => ({ references, reservations: new Map([[0, height]]), footnoteNotices: new Set(), endnoteNotices: new Set(), separators: new Map() }) }
}

test('capacity cycles longer than the recent-state window are found by finite anchor search', () => {
  const fixture = capacityFixture(), before = structuredClone(fixture.value)
  let retreat
  for (let pass = 0; pass < 400 && !retreat; pass++) retreat = fixture.tracker.observe(fixture.state(20 + pass % 80), fixture.labels, fixture.floors)
  assert.deepEqual(retreat, { runId: fixture.labels.get('footnote:root').reference.run.id, page: 1, noteKey: 'footnote:root' })
  assert.deepEqual(fixture.value, before)
})

test('a long transient followed by a long notice-capacity cycle still finds its reachable body owner', () => {
  const fixture = capacityFixture()
  for (let pass = 0; pass < 100; pass++) assert.equal(fixture.tracker.observe(fixture.state(1000 + pass), fixture.labels, fixture.floors), undefined)
  let retreat
  for (let pass = 0; pass < 500 && !retreat; pass++) {
    const current = fixture.state(20 + pass % 81)
    if (pass % 81 % 2) current.footnoteNotices.add(0)
    retreat = fixture.tracker.observe(current, fixture.labels, fixture.floors)
  }
  assert.equal(retreat.page, 1); assert.equal(retreat.noteKey, 'footnote:root')
})

test('the recent-state window rolls forward without losing a short cycle at its eviction boundary', () => {
  const fixture = capacityFixture()
  for (let pass = 0; pass < 63; pass++) fixture.tracker.observe(fixture.state(pass), fixture.labels, fixture.floors)
  fixture.tracker.observe(fixture.state(100), fixture.labels, fixture.floors)
  fixture.tracker.observe(fixture.state(200), fixture.labels, fixture.floors)
  assert.equal(fixture.tracker.observe(fixture.state(100), fixture.labels, fixture.floors).page, 1)
})

test('changing a source reference floor clears both recent and long-cycle candidates', () => {
  const fixture = capacityFixture()
  for (let pass = 0; pass < 120; pass++) fixture.tracker.observe(fixture.state(20 + pass % 80), fixture.labels, fixture.floors)
  fixture.floors.set(fixture.labels.get('footnote:root').reference.run.id, 1)
  assert.equal(fixture.tracker.observe(fixture.state(20), fixture.labels, fixture.floors), undefined)
})

test('long nonrepeating capacity states never manufacture a cycle or mutate reference floors', () => {
  const fixture = capacityFixture()
  for (let pass = 0; pass < 512; pass++) assert.equal(fixture.tracker.observe(fixture.state(pass + 1), fixture.labels, fixture.floors), undefined)
  assert.equal(fixture.floors.size, 0)
})
