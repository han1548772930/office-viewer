import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun, createTable } from '../src/features/document/model/document-model.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { setDocumentNoteSettings } from '../src/features/document/notes/document-note-settings.ts'
import { setDocumentImageAtom } from '../src/features/document/images/document-image-atom.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { DocumentNoteStoryPagination } from '../src/features/document/layout/document-note-story-pagination.ts'
import { createDocumentFlowResult, DocumentNoteDecorationLayout } from '../src/features/document/layout/document-note-layout-common.ts'
import { appendFootnoteStoryDecoration } from '../src/features/document/layout/document-footnote-story-flow.ts'
import { appendDocumentBlocks } from '../src/features/document/layout/document-block-layout.ts'
import { documentParagraphSuccessorHeight, documentParagraphSuccessorRequirement } from '../src/features/document/layout/document-pagination-layout.ts'

// Unrun drafts. Actual Office behavior, browser geometry and performance remain unaccepted.
const measurer = { measure: text => [...text].length * 10 }
function paragraph(id, text, patch = {}) {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true,
    widowControl: false, keepLines: false, keepNext: false, pageBreakBefore: false, ...patch })
  return block
}
const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
function setup(kind = 'endnote', settings = {}) {
  const value = createBlankDocument(); value.id = 'note-opening-preview'; value.blocks = []
  value.metadata.documentCompatibility = { version: 1, mode: 15 }
  value.page = { width: 120, height: 140, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 }
  setDocumentNoteSettings(value, kind, { separator: story([paragraph('separator', 'S')]),
    continuationNotice: story([paragraph('notice', 'N')]),
    continuationSeparator: story([paragraph('continuation', 'C', { lineHeight: settings.continuationHeight ?? 90 })]),
    ...(kind === 'footnote' ? { columnCount: 1 } : {}) })
  const base = new DocumentSectionFlow(value).page, committed = [], predicted = [], widths = settings.widths ?? [80, 200]
  const frame = local => {
    const width = widths[Math.min(local, widths.length - 1)], dy = local * 180,
      height = settings.heights?.[Math.min(local, settings.heights.length - 1)] ?? 100
    return { ...base, index: local, y: base.y + dy, width: width + 40, height: height + 40, pageNumber: local + 1, sectionPageIndex: local,
      content: { ...base.content, y: base.content.y + dy, width, height }, columnCount: 1, columnGap: 0 }
  }
  const options = {
    referencePageFloors: settings.referencePageFloors,
    pageFrame: local => { assert.equal(local, committed.length); committed.push(local); return frame(local) },
    previewPageFrame: local => { predicted.push(local); return settings.knownThrough === undefined || local <= settings.knownThrough ? frame(local) : undefined },
  }
  const flow = new DocumentSectionFlow(value, options), note = createDocumentFlowResult(flow), decorations = createDocumentFlowResult(flow)
  const layout = new DocumentNoteDecorationLayout(value, measurer)
  const append = (target, result, key) => kind === 'footnote' ? appendFootnoteStoryDecoration(layout, target, result, key, 'note')
    : layout.append(target, result, kind, key, 'first', 'note')
  const pagination = new DocumentNoteStoryPagination([note], (target, key) => append(target, decorations, key))
  options.beforePageOverflow = target => pagination.beforePageOverflow(target)
  options.onPageStart = target => pagination.onPageStart(target)
  options.previewNextFrame = (target, request) => pagination.previewNextFrame(target, request,
    (branch, key) => append(branch, createDocumentFlowResult(branch), key))
  return { value, flow, note, decorations, pagination, committed, predicted }
}
const byId = (state, id = 'subject') => state.note.lines.filter(line => line.target.blockId === id)
const text = lines => lines.flatMap(line => line.glyphs).map(glyph => glyph.text).join('')
function geometry(frame) {
  return { page: frame.page.index, location: frame.location, cursor: frame.cursor, fullContentHeight: frame.fullContentHeight,
    column: { x: frame.column.x, y: frame.column.y, width: frame.column.width, height: frame.column.height, index: frame.column.index } }
}
function assertPure(state, work) {
  const before = { pages: structuredClone(state.flow.pages), cursor: state.flow.cursor, column: state.flow.column,
    committed: [...state.committed], notes: structuredClone(state.note.lines), decorations: structuredClone(state.decorations.noteDecorations),
    noticePages: [...state.pagination.noticePages], separators: [...state.pagination.separatorKinds] }
  const result = work()
  assert.deepEqual(state.flow.pages, before.pages); assert.equal(state.flow.cursor, before.cursor); assert.equal(state.flow.column, before.column)
  assert.deepEqual(state.committed, before.committed); assert.deepEqual(state.note.lines, before.notes)
  assert.deepEqual(state.decorations.noteDecorations, before.decorations); assert.deepEqual([...state.pagination.noticePages], before.noticePages)
  assert.deepEqual([...state.pagination.separatorKinds], before.separators)
  return result
}

test('a positive decoration remainder advances for the measured opening without publishing repeated separators', () => {
  for (const kind of ['footnote', 'endnote']) {
    const state = setup(kind)
    appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
    const next = assertPure(state, () => state.flow.nextParagraphFrame())
    assert.equal(next.column.y + next.column.height - next.cursor, 10)
    const actualDestination = assertPure(state, () => next.advanceForOpening(20))
    assert.equal(actualDestination.page.index, next.page.index + 1)
    state.flow.nextColumn()
    state.flow.ensureRoom(20)
    assert.deepEqual(geometry(actualDestination), geometry(state.flow.currentParagraphFrame()))
    appendDocumentBlocks([paragraph('subject', 'B')], state.flow, state.note, measurer)
    assert.equal(byId(state)[0].y, actualDestination.cursor); assert.equal(text(byId(state)), 'B')
    assert.equal(state.decorations.noteDecorations.filter(content => content.kind === 'continuationSeparator').length, 1)
  }
})

test('a row that exactly fits positive residual height stays in the predicted story frame', () => {
  const state = setup()
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  const next = assertPure(state, () => state.flow.nextParagraphFrame())
  assert.equal(assertPure(state, () => next.advanceForOpening(10)), next)
  state.flow.nextColumn(); appendDocumentBlocks([paragraph('subject', 'B', { lineHeight: 10 })], state.flow, state.note, measurer)
  assert.equal(byId(state)[0].page, next.page.index); assert.equal(byId(state)[0].y, next.cursor)
  assert.equal(state.committed.length, next.page.index + 1)
})

test('the eventual wide frame moves the source cut when the immediate decoration remainder cannot hold the first tail row', () => {
  for (const kind of ['footnote', 'endnote']) {
    const state = setup(kind), block = paragraph('subject', 'B'.repeat(56), { widowControl: true }), before = structuredClone(block)
    appendDocumentBlocks([block], state.flow, state.note, measurer, { balanceColumns: false })
    const lines = byId(state), last = lines.at(-1).page
    assert.equal(lines.filter(line => line.page === 0).length, 4)
    assert.equal(lines.filter(line => line.page === last).length, 2); assert.equal(text(lines), 'B'.repeat(56))
    const separator = state.decorations.noteDecorations.find(content => content.kind === 'continuationSeparator')
    assert.equal(lines.some(line => line.page === separator.page), false)
    assert.deepEqual(state.committed, Array.from({ length: state.flow.pages.length }, (_, index) => index)); assert.deepEqual(block, before)
  }
})

test('each private frame memoizes its successor while keeping smaller row requests at the original snapshot', () => {
  const state = setup()
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  const next = assertPure(state, () => state.flow.nextParagraphFrame()), snapshot = geometry(next)
  const successor = assertPure(state, () => next.advanceForOpening(20)), predictions = [...state.predicted]
  assert.equal(assertPure(state, () => next.advanceForOpening(30)), successor)
  assert.equal(assertPure(state, () => next.advanceForOpening(5)), next)
  assert.deepEqual(state.predicted, predictions); assert.deepEqual(geometry(next), snapshot)
})

test('an unavailable page beyond a positive remainder returns unknown without losing the live actual transition', () => {
  const state = setup('endnote', { knownThrough: 1 })
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  const next = assertPure(state, () => state.flow.nextParagraphFrame())
  assert.equal(next.page.index, 1)
  assert.equal(assertPure(state, () => next.advanceForOpening(20)), undefined)
  assert.equal(assertPure(state, () => next.advanceForOpening(20)), undefined)
  assert.deepEqual(state.committed, [0])
  state.flow.nextColumn(); appendDocumentBlocks([paragraph('subject', 'B')], state.flow, state.note, measurer)
  assert.equal(byId(state)[0].page, 2); assert.equal(text(byId(state)), 'B')
})

test('an indivisible tall row stops at a complete empty frame instead of causing endless speculative page advances', () => {
  const state = setup()
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  const next = assertPure(state, () => state.flow.nextParagraphFrame()), tall = assertPure(state, () => next.advanceForOpening(150))
  assert.equal(assertPure(state, () => tall.advanceForOpening(150)), tall)
  state.flow.nextColumn(); appendDocumentBlocks([paragraph('subject', 'T', { lineHeight: 150 })], state.flow, state.note, measurer)
  assert.equal(byId(state).length, 1); assert.equal(byId(state)[0].page, tall.page.index); assert.equal(byId(state)[0].height, 150)
  assert.equal(state.committed.length, tall.page.index + 1)
})

test('invalid opening heights fail before advancing the private or real page provider', () => {
  const state = setup()
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  const next = assertPure(state, () => state.flow.nextParagraphFrame()), predicted = [...state.predicted]
  for (const height of [0, -1, NaN, Infinity]) assertPure(state, () => assert.throws(() => next.advanceForOpening(height), RangeError))
  assert.deepEqual(state.predicted, predicted)
})

test('actual row metrics are recomputed after advancing to a wider frame containing a taller later run', () => {
  const state = setup('endnote', { widths: [80, 80, 200] })
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  const next = assertPure(state, () => state.flow.nextParagraphFrame())
  const destination = assertPure(state, () => next.advanceForOpening(20))
  assert.equal(next.column.width, 80); assert.equal(destination.column.width, 200)
  const block = paragraph('subject', '', { spacingRule: 'auto', lineHeight: 1, widowControl: true })
  block.runs = [createRun('A'.repeat(8), { fontSize: 10 }), createRun('T', { fontSize: 30 })]
  const before = structuredClone(block)
  state.flow.nextColumn(); appendDocumentBlocks([block], state.flow, state.note, measurer, { balanceColumns: false })
  assert.equal(byId(state).length, 1); assert.equal(text(byId(state)), 'A'.repeat(8) + 'T')
  assert.equal(byId(state)[0].page, destination.page.index); assert.ok(byId(state)[0].height > 30); assert.deepEqual(block, before)
})

test('UTF16 boundaries and hard breaks remain continuous when the source suffix advances beyond decoration leftovers', () => {
  for (const source of ['A😀B'.repeat(20), 'B'.repeat(44) + '\u2028C']) {
    const state = setup(), block = paragraph('subject', source, { widowControl: true }), before = structuredClone(block)
    appendDocumentBlocks([block], state.flow, state.note, measurer, { balanceColumns: false })
    const lines = byId(state)
    assert.equal(text(lines), source.replaceAll('\u2028', '')); assert.equal(lines.at(-1).end, source.length)
    for (const line of lines) for (const offset of [line.start, line.end]) {
      assert.equal(offset > 0 && /[\uD800-\uDBFF]/u.test(source[offset - 1]) && /[\uDC00-\uDFFF]/u.test(source[offset] ?? ''), false)
    }
    assert.ok(lines.some(line => line.page > 1)); assert.deepEqual(block, before)
  }
})

test('a two-row widow opening advances when the first row fits but the second row plus tail does not', () => {
  const state = setup('endnote', { widths: [80, 80, 200], continuationHeight: 70 })
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  const next = assertPure(state, () => state.flow.nextParagraphFrame())
  assert.equal(assertPure(state, () => next.advanceForRequirement({ height: 20, keepTogether: false })), next)
  const moved = assertPure(state, () => next.advanceForRequirement({ height: 45 }))
  assert.equal(moved.page.index, next.page.index + 1); assert.equal(moved.column.width, 200)
  state.flow.nextColumn(); state.flow.ensureRoom(45)
  assert.deepEqual(geometry(moved), geometry(state.flow.currentParagraphFrame()))
})

test('a note reference floor moves the opening to the physical page that owns the reference', () => {
  const state = setup('endnote', { widths: [80, 80, 200], continuationHeight: 20 })
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  const next = assertPure(state, () => state.flow.nextParagraphFrame())
  const moved = assertPure(state, () => next.advanceForRequirement({ height: 20, referenceFloor: 2 }))
  assert.equal(moved.page.index, 2); assert.equal(moved.column.width, 200)
  assert.deepEqual(state.committed, [0]); assert.equal(state.note.lines.length, 1)
  state.flow.nextColumn(); state.flow.advanceToPage(2)
  assert.deepEqual(geometry(moved), geometry(state.flow.currentParagraphFrame()))
})

test('keepNext successor opening is remeasured at the destination width and does not reuse the source column estimate', () => {
  const state = setup('endnote', { widths: [80, 200], continuationHeight: 20 }), previous = paragraph('previous', 'P', { keepNext: true }),
    successor = paragraph('successor', 'B'.repeat(32), { keepLines: true }), before = structuredClone(successor)
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  const next = assertPure(state, () => state.flow.nextParagraphFrame()), context = { markers: new Map(), measurer }
  const local = documentParagraphSuccessorHeight([previous, successor], 0, state.flow, context)
  const destination = assertPure(state, () => documentParagraphSuccessorHeight([previous, successor], 0, state.flow, context, next.cursor, next))
  assert.equal(local, 80); assert.equal(destination, 40)
  state.flow.nextColumn(); const start = state.flow.cursor
  appendDocumentBlocks([successor], state.flow, state.note, measurer)
  assert.equal(state.flow.cursor - start, destination)
  assert.equal(text(byId(state, 'successor')), 'B'.repeat(32)); assert.deepEqual(successor, before)
})

test('a tail-bearing complete suffix advances from residual space and retains a two-line final fragment', () => {
  const state = setup('endnote', { widths: [80, 200], continuationHeight: 70 }),
    block = paragraph('subject', 'B'.repeat(56), { widowControl: true }), before = structuredClone(block)
  appendDocumentBlocks([block], state.flow, state.note, measurer, { balanceColumns: false, endInset: 15 })
  const lines = byId(state), finalPage = lines.at(-1).page
  assert.equal(lines.filter(line => line.page === 0).length, 4)
  assert.equal(lines.filter(line => line.page === finalPage).length, 2)
  assert.equal(text(lines), 'B'.repeat(56)); assert.deepEqual(block, before)
  assert.equal(lines.some(line => line.page === state.decorations.noteDecorations.find(content => content.kind === 'continuationSeparator').page), false)
})

test('a tail requirement that cannot fit a partial destination does not claim a full empty-frame keep', () => {
  const state = setup('endnote', { widths: [80, 80, 200] })
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  const next = assertPure(state, () => state.flow.nextParagraphFrame())
  const moved = assertPure(state, () => next.advanceForRequirement({ height: next.column.height + 1, keepTogether: true }))
  assert.equal(moved.page.index, next.page.index + 1); assert.equal(moved.column.width, 200)
  assert.equal(assertPure(state, () => moved.advanceForRequirement({ height: next.column.height + 1, keepTogether: true })), moved)
  assert.deepEqual(state.committed, [0]); assert.equal(state.note.lines.length, 1)
})

test('a successor table opening uses destination width and preserves the real source table', () => {
  const state = setup('endnote', { widths: [80, 200], continuationHeight: 20 }), previous = paragraph('previous', 'P', { keepNext: true })
  const table = createTable(1, 1); table.rows[0].allowSplit = false
  table.rows[0].cells[0].blocks = [paragraph('cell-text', 'B'.repeat(24))]
  const block = { ...paragraph('table', ''), type: 'table', runs: [], metadata: { table } }, before = structuredClone(block)
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  const next = assertPure(state, () => state.flow.nextParagraphFrame()), context = { markers: new Map(), measurer }
  const local = documentParagraphSuccessorHeight([previous, block], 0, state.flow, context)
  const destination = assertPure(state, () => documentParagraphSuccessorHeight([previous, block], 0, state.flow, context, next.cursor, next))
  assert.ok(local > destination); assert.ok(destination > 0); assert.deepEqual(block, before)
})

test('candidate destination hooks remain pure when keep and note-floor requirements cause multiple virtual advances', () => {
  const state = setup('endnote', { widths: [80, 80, 80, 200] }), before = { pages: structuredClone(state.flow.pages), committed: [...state.committed] }
  const next = assertPure(state, () => state.flow.nextParagraphFrame())
  let moved = next
  while (moved.page.index < 3) moved = assertPure(state, () => moved.advanceForRequirement({ height: 70, referenceFloor: 3, keepTogether: true }))
  assert.equal(moved.page.index, 3); assert.equal(moved.column.width, 200); assert.deepEqual(state.flow.pages, before.pages); assert.deepEqual(state.committed, before.committed)
})

test('a real reference inside the tail preserves its page floor while the preceding source cut retreats for two final rows', () => {
  const reference = createRun('R'), state = setup('endnote', { widths: [80, 200], continuationHeight: 70,
    referencePageFloors: new Map([[reference.id, 3]]) }), block = paragraph('subject', '', { widowControl: true })
  block.runs = [createRun('B'.repeat(40)), reference, createRun('B'.repeat(15))]
  const before = structuredClone(block), display = { references: new Map([[reference.id, { noteKind: 'footnote', noteId: 'nested', label: 'R' }]]) }
  appendDocumentBlocks([block], state.flow, state.note, measurer, { balanceColumns: false, textDisplay: display })
  const lines = byId(state), actualReference = lines.flatMap(line => line.glyphs.map(glyph => ({ line, glyph }))).find(item => item.glyph.note?.role === 'reference')
  assert.equal(lines.filter(line => line.page === 0).length, 4)
  assert.ok(actualReference.line.page >= 3); assert.equal(lines.filter(line => line.page === lines.at(-1).page).length, 2)
  assert.equal(text(lines), 'B'.repeat(40) + 'R' + 'B'.repeat(15)); assert.deepEqual(block, before)
})

test('invalid note floors are rejected without advancing the private destination sequence', () => {
  const state = setup(), next = assertPure(state, () => state.flow.nextParagraphFrame()), predicted = [...state.predicted]
  for (const referenceFloor of [-1, 0.5, NaN, Infinity]) {
    assertPure(state, () => assert.throws(() => next.advanceForRequirement({ height: 20, referenceFloor }), RangeError))
  }
  assert.deepEqual(state.predicted, predicted)
})

test('a feasible successor chain retains every linked member and the terminal reference floor', () => {
  const reference = createRun('R'), state = setup('endnote', { continuationHeight: 20, referencePageFloors: new Map([[reference.id, 3]]) })
  const blocks = [paragraph('previous', 'P', { keepNext: true }), paragraph('middle-a', 'A', { keepNext: true }),
    paragraph('middle-b', 'B', { keepNext: true }), paragraph('last', '')]
  blocks.at(-1).runs = [reference]
  const before = structuredClone(blocks), display = { references: new Map([[reference.id, { noteKind: 'footnote', noteId: 'nested', label: 'R' }]]) }
  const target = assertPure(state, () => state.flow.nextParagraphFrame())
  const requirement = assertPure(state, () => documentParagraphSuccessorRequirement(blocks, 0, state.flow,
    { markers: new Map(), measurer, display }, target.cursor, target))
  assert.deepEqual(requirement, { height: 60, referenceFloor: 3 })
  appendDocumentBlocks(blocks, state.flow, state.note, measurer, { balanceColumns: false, textDisplay: display })
  assert.ok(blocks.every(block => byId(state, block.id)[0].page >= 3))
  assert.equal(new Set(state.note.lines.map(line => line.page)).size, 1); assert.deepEqual(blocks, before)
})

test('an oversized predecessor keeps its terminal fragment with a successor own reference', () => {
  const reference = createRun('R'), state = setup('endnote', { widths: [80], continuationHeight: 20,
    referencePageFloors: new Map([[reference.id, 4]]) })
  const predecessor = paragraph('subject', 'B'.repeat(112), { keepNext: true, widowControl: true }), successor = paragraph('successor', '')
  successor.runs = [reference]
  const display = { references: new Map([[reference.id, { noteKind: 'footnote', noteId: 'nested', label: 'R' }]]) }
  appendDocumentBlocks([predecessor, successor], state.flow, state.note, measurer, { balanceColumns: false, textDisplay: display })
  assert.equal(byId(state).at(-1).page, byId(state, 'successor')[0].page)
  assert.ok(byId(state).at(-1).page >= 4); assert.equal(text(byId(state)), 'B'.repeat(112))
  assert.equal(byId(state).at(-1).end, 112)
})

test('a successor table opening contributes its own reference floor to real predecessor placement', () => {
  const reference = createRun('R'), state = setup('endnote', { continuationHeight: 20, referencePageFloors: new Map([[reference.id, 2]]) })
  const table = createTable(1, 1), cell = paragraph('cell', '')
  cell.runs = [reference]; table.rows[0].allowSplit = false; table.rows[0].cells[0].blocks = [cell]
  const blocks = [paragraph('previous', 'P', { keepNext: true }), { ...paragraph('table', ''), type: 'table', runs: [], metadata: { table } }]
  const display = { references: new Map([[reference.id, { noteKind: 'footnote', noteId: 'nested', label: 'R' }]]) }
  const requirement = documentParagraphSuccessorRequirement(blocks, 0, state.flow, { markers: new Map(), measurer, display })
  assert.equal(requirement.referenceFloor, 2); assert.ok(requirement.height > 20)
  appendDocumentBlocks(blocks, state.flow, state.note, measurer, { balanceColumns: false, textDisplay: display })
  const referenceLine = state.note.lines.find(line => line.glyphs.some(glyph => glyph.note?.role === 'reference'))
  assert.equal(byId(state, 'previous')[0].page, referenceLine.page); assert.ok(referenceLine.page >= 2)
})

test('explicit breaks and pageBreakBefore cut successor-chain height and reference propagation', () => {
  const reference = createRun('R'), state = setup('endnote', { referencePageFloors: new Map([[reference.id, 5]]) })
  const previous = paragraph('previous', 'P', { keepNext: true }), middle = paragraph('middle', 'M', { keepNext: true }), last = paragraph('last', '')
  last.runs = [reference]
  const display = { references: new Map([[reference.id, { noteKind: 'footnote', noteId: 'nested', label: 'R' }]]) }
  const context = { markers: new Map(), measurer, display }
  for (const type of ['pageBreak', 'columnBreak', 'sectionBreak']) {
    const boundary = { ...paragraph('boundary', ''), type, runs: [] }
    assert.deepEqual(documentParagraphSuccessorRequirement([previous, middle, boundary, last], 0, state.flow, context), { height: 20, referenceFloor: 0 })
  }
  last.style.pageBreakBefore = true
  assert.deepEqual(documentParagraphSuccessorRequirement([previous, middle, last], 0, state.flow, context), { height: 20, referenceFloor: 0 })
  assert.deepEqual(documentParagraphSuccessorRequirement([previous, last], 0, state.flow, context), { height: 0, referenceFloor: 0 })
})

test('an oversized successor chain relaxes without pulling the distant terminal reference into its opening', () => {
  const reference = createRun('R'), state = setup('endnote', { referencePageFloors: new Map([[reference.id, 5]]) })
  const blocks = [paragraph('previous', 'P', { keepNext: true }), ...Array.from({ length: 7 }, (_, index) =>
    paragraph(`member-${index}`, 'M', { keepNext: true })), paragraph('last', '')]
  blocks.at(-1).runs = [reference]
  const display = { references: new Map([[reference.id, { noteKind: 'footnote', noteId: 'nested', label: 'R' }]]) }
  assert.deepEqual(documentParagraphSuccessorRequirement(blocks, 0, state.flow, { markers: new Map(), measurer, display }), { height: 20, referenceFloor: 0 })
})

test('all members use destination obstacles when their chain height and reference floor are measured', () => {
  const state = setup('endnote', { widths: [80, 200], continuationHeight: 20 }), next = state.flow.nextParagraphFrame()
  const blocks = [paragraph('previous', 'P', { keepNext: true }), paragraph('middle', 'M'.repeat(16), { keepNext: true }), paragraph('last', 'L'.repeat(16), { keepLines: true })]
  const context = { markers: new Map(), measurer }, before = structuredClone(blocks)
  const plain = documentParagraphSuccessorRequirement(blocks, 0, state.flow, context, next.cursor, next)
  const wrapped = assertPure(state, () => documentParagraphSuccessorRequirement(blocks, 0, state.flow, context, next.cursor,
    { ...next, obstacles: [{ x: next.column.x, y: next.cursor, width: 120, height: 100, wrappingStyle: 'wrapSquare', wrapSide: 'right' }] }))
  assert.equal(plain.height, 40); assert.equal(wrapped.height, 80); assert.deepEqual(blocks, before)
})

test('virtual content on successive destination frames repeats real note decorations without publishing source', () => {
  for (const kind of ['footnote', 'endnote']) {
    const state = setup(kind, { widths: [80, 120, 160, 200], continuationHeight: 20 })
    appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
    const first = assertPure(state, () => state.flow.nextParagraphFrame())
    const second = assertPure(state, () => first.nextAfterContent(40)), third = assertPure(state, () => second.nextAfterContent(40))
    assert.equal(second.column.width, 160); assert.equal(third.column.width, 200)
    state.flow.nextColumn(); appendDocumentBlocks([paragraph('one', 'A', { lineHeight: 40 })], state.flow, state.note, measurer)
    state.flow.nextColumn(); assert.deepEqual(geometry(second), geometry(state.flow.currentParagraphFrame()))
    appendDocumentBlocks([paragraph('two', 'B', { lineHeight: 40 })], state.flow, state.note, measurer)
    state.flow.nextColumn(); assert.deepEqual(geometry(third), geometry(state.flow.currentParagraphFrame()))
  }
})

test('different consumed-height candidates have isolated routes and preserve earlier memoized frames', () => {
  const state = setup('endnote', { continuationHeight: 20 })
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  const first = assertPure(state, () => state.flow.nextParagraphFrame()), snapshot = geometry(first)
  const early = assertPure(state, () => first.nextAfterContent(20)), late = assertPure(state, () => first.nextAfterContent(80))
  assert.notDeepEqual(geometry(early), geometry(late))
  assert.equal(assertPure(state, () => first.nextAfterContent(20)), early); assert.deepEqual(geometry(first), snapshot)
  assert.equal(assertPure(state, () => first.nextAfterContent(0)).cursor,
    assertPure(state, () => first.advanceForRequirement({ height: 200 })).cursor)
})

test('unknown continuation and invalid consumed heights do not allocate real pages or change the candidate cursor', () => {
  const state = setup('endnote', { continuationHeight: 20, knownThrough: 1 })
  const first = assertPure(state, () => state.flow.nextParagraphFrame()), before = geometry(first)
  assert.equal(assertPure(state, () => first.nextAfterContent(20)), undefined)
  assert.equal(assertPure(state, () => first.nextAfterContent(20)), undefined)
  for (const height of [-1, NaN, Infinity]) assertPure(state, () => assert.throws(() => first.nextAfterContent(height), RangeError))
  assert.deepEqual(geometry(first), before); assert.deepEqual(state.committed, [0])
})

test('long source suffixes traverse repeated width changes and decoration fragments without source duplication', () => {
  for (const kind of ['footnote', 'endnote']) {
    const state = setup(kind, { widths: [80, 120, 80, 200, 120], continuationHeight: 40 })
    const source = 'A😀B'.repeat(80), block = paragraph('subject', source, { widowControl: true }), before = structuredClone(block)
    appendDocumentBlocks([block], state.flow, state.note, measurer, { balanceColumns: false, endInset: 15 })
    const lines = byId(state), groups = new Map()
    for (const line of lines) groups.set(line.page, (groups.get(line.page) ?? 0) + 1)
    assert.ok(groups.size >= 4); assert.ok([...groups.values()].every(count => count >= 2))
    assert.equal(text(lines), source); assert.equal(lines.at(-1).end, source.length); assert.deepEqual(block, before)
    assert.deepEqual(state.committed, Array.from({ length: state.flow.pages.length }, (_, index) => index))
  }
})

test('a later unresolved one-line fragment propagates through a two-row destination back to the original cut', () => {
  const state = setup('endnote', { widths: [80, 80, 320], heights: [100, 60, 100], continuationHeight: 20 })
  const block = paragraph('subject', 'B'.repeat(72), { widowControl: true }), before = structuredClone(block)
  appendDocumentBlocks([block], state.flow, state.note, measurer, { balanceColumns: false })
  const lines = byId(state)
  assert.equal(lines.filter(line => line.page === 0).length, 4)
  assert.equal(lines.filter(line => line.page === lines.at(-1).page).length, 2)
  assert.equal(text(lines), 'B'.repeat(72)); assert.equal(lines.at(-1).end, 72); assert.deepEqual(block, before)
})

test('a middle keep-chain member own float constrains following members at the destination without publishing an image', () => {
  const state = setup('endnote', { widths: [80, 200], continuationHeight: 20 }), destination = state.flow.nextParagraphFrame()
  const previous = paragraph('previous', 'P', { keepNext: true }), middle = paragraph('middle', 'M'.repeat(16), { keepNext: true }),
    last = paragraph('last', 'L'.repeat(16), { keepLines: true }), atom = createRun('')
  setDocumentImageAtom(atom, 'middle-float', { src: 'data:image/png;base64,AA==', alt: '', width: 120, height: 80,
    wrappingStyle: 'wrapSquare', wrapSide: 'right', positionH: { relativeFrom: 1, posOffset: 0 }, positionV: { relativeFrom: 1, posOffset: 0 } })
  middle.runs.unshift(atom)
  const blocks = [previous, middle, last], before = structuredClone(blocks)
  const requirement = assertPure(state, () => documentParagraphSuccessorRequirement(blocks, 0, state.flow,
    { markers: new Map(), measurer }, destination.cursor, destination))
  assert.equal(requirement.height, 80); assert.equal(state.note.images.length, 0); assert.deepEqual(blocks, before)
})
