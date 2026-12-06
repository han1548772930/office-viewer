import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { setDocumentNoteSettings } from '../src/features/document/notes/document-note-settings.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { DocumentNoteFrameProvider } from '../src/features/document/layout/document-note-frame-provider.ts'
import { DocumentNoteStoryPagination } from '../src/features/document/layout/document-note-story-pagination.ts'
import { createDocumentFlowResult, DocumentNoteDecorationLayout } from '../src/features/document/layout/document-note-layout-common.ts'
import { appendFootnoteStoryDecoration } from '../src/features/document/layout/document-footnote-story-flow.ts'
import { appendDocumentBlocks } from '../src/features/document/layout/document-block-layout.ts'

// Unrun contracts. Pure replay and cut relocation still require browser/Office acceptance.
const measurer = { measure: text => [...text].length * 10 }
function paragraph(id, text, widowControl = false) {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true,
    widowControl, keepLines: false, keepNext: false, pageBreakBefore: false })
  return block
}
const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
function fixture(kind = 'endnote', options = {}) {
  const value = createBlankDocument(); value.id = 'story-preview'
  value.metadata.documentCompatibility = { version: 1, mode: 15 }
  value.page = { width: 120, height: 140, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 }
  value.blocks = []
  setDocumentNoteSettings(value, kind, { separator: story([paragraph('separator', 'S')]),
    continuationNotice: story([paragraph('notice', options.notice ?? 'N'.repeat(48))]),
    continuationSeparator: story([paragraph('continuation', options.continuation ?? 'C'.repeat(48))]),
    ...(kind === 'footnote' ? { columnCount: 1 } : {}) })
  return value
}
function sequence(value, widths, columns = 1) {
  const base = new DocumentSectionFlow(value).page
  return local => {
    const width = widths[Math.min(local, widths.length - 1)], dy = local * 180
    return { ...base, index: local, y: base.y + dy, width: width + 40, pageNumber: local + 1, sectionPageIndex: local,
      content: { ...base.content, y: base.content.y + dy, width }, columnCount: columns, columnGap: columns > 1 ? 20 : 0 }
  }
}
function setup(kind = 'endnote', settings = {}) {
  const value = fixture(kind, settings), frame = sequence(value, settings.widths ?? [settings.columns ? 180 : 80], settings.columns ? 2 : 1), committed = [], predicted = []
  const options = { pageFrame: local => { assert.equal(local, committed.length); committed.push(local); return frame(local) },
    previewPageFrame: local => { predicted.push(local); return settings.knownThrough === undefined || local <= settings.knownThrough ? frame(local) : undefined } }
  const flow = new DocumentSectionFlow(value, options), note = createDocumentFlowResult(flow), decorations = createDocumentFlowResult(flow)
  const layout = new DocumentNoteDecorationLayout(value, measurer)
  const append = (target, output, key) => kind === 'footnote' ? appendFootnoteStoryDecoration(layout, target, output, key, 'note')
    : layout.append(target, output, kind, key, 'first', 'note')
  const pagination = new DocumentNoteStoryPagination([note], (target, key) => append(target, decorations, key), settings.columns === true)
  options.beforePageOverflow = target => pagination.beforePageOverflow(target)
  options.onPageStart = target => pagination.onPageStart(target)
  if (settings.columns) {
    options.beforeColumnOverflow = target => pagination.beforePageOverflow(target)
    options.onColumnStart = target => pagination.onPageStart(target)
  }
  options.checkpoint = () => pagination.checkpoint(decorations)
  options.previewNextFrame = (target, request) => pagination.previewNextFrame(target, request,
    (branch, key) => append(branch, createDocumentFlowResult(branch), key))
  return { value, flow, note, decorations, pagination, committed, predicted }
}
const source = result => result.lines.flatMap(line => line.glyphs).map(glyph => glyph.text).join('')
function comparable(frame) {
  return { page: frame.page.index, content: frame.page.content, column: { x: frame.column.x, y: frame.column.y,
    width: frame.column.width, height: frame.column.height, index: frame.column.index }, cursor: frame.cursor,
  fullContentHeight: frame.fullContentHeight, location: frame.location }
}
function assertUnchanged(state, inspect) {
  const pages = structuredClone(state.flow.pages), cursor = state.flow.cursor, column = state.flow.column,
    committed = [...state.committed], notices = [...state.pagination.noticePages], kinds = [...state.pagination.separatorKinds],
    output = structuredClone(state.decorations.noteDecorations), raw = structuredClone(state.note.lines)
  const result = inspect()
  assert.deepEqual(state.flow.pages, pages); assert.equal(state.flow.cursor, cursor); assert.equal(state.flow.column, column)
  assert.deepEqual(state.committed, committed); assert.deepEqual([...state.pagination.noticePages], notices)
  assert.deepEqual([...state.pagination.separatorKinds], kinds); assert.deepEqual(state.decorations.noteDecorations, output)
  assert.deepEqual(state.note.lines, raw)
  return result
}

test('oversized notice and separator replay predict the real destination without publishing or advancing the source flow', () => {
  for (const kind of ['footnote', 'endnote']) {
    const state = setup(kind)
    appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
    const next = assertUnchanged(state, () => state.flow.nextParagraphFrame())
    assert.ok(next.page.index > 1)
    state.flow.nextColumn()
    while (state.flow.remainingContentHeight <= 1e-6) state.flow.nextColumn()
    assert.deepEqual(comparable(next), comparable(state.flow.currentParagraphFrame()))
    assert.equal(source(state.note), 'P'); assert.ok(state.decorations.noteDecorations.length > 1)
  }
})

test('an uncommitted whole move does not invent note progress or repeat continuation decorations', () => {
  const state = setup(); state.flow.addSpace(80)
  const next = assertUnchanged(state, () => state.flow.nextParagraphFrame({ afterContent: false }))
  assert.equal(next.page.index, 1); assert.equal(next.cursor, next.column.y)
  state.flow.nextColumn()
  assert.deepEqual(comparable(next), comparable(state.flow.currentParagraphFrame()))
  assert.equal(state.decorations.noteDecorations.length, 0); assert.equal(state.pagination.noticePages.size, 0)
})

test('a prospective cut models real note progress without inserting fake note geometry into live results', () => {
  const state = setup(), origin = state.flow.cursor
  const next = assertUnchanged(state, () => state.flow.nextParagraphFrame({ cursor: origin + 80, afterContent: true }))
  assert.ok(next.page.index > 1); assert.equal(state.note.lines.length, 0)
  appendDocumentBlocks([paragraph('progress', 'P\u2028P\u2028P\u2028P')], state.flow, state.note, measurer)
  state.flow.nextColumn(); while (state.flow.remainingContentHeight <= 1e-6) state.flow.nextColumn()
  assert.deepEqual(comparable(next), comparable(state.flow.currentParagraphFrame()))
})

test('different candidate ending positions reflow decoration stories into different destination cursors', () => {
  const destinations = []
  for (const rows of [3, 5]) {
    const state = setup('endnote', { widths: [80, 80, 200] }), cursor = state.flow.cursor + rows * 20
    const next = assertUnchanged(state, () => state.flow.nextParagraphFrame({ cursor, afterContent: true }))
    appendDocumentBlocks([paragraph('progress', Array(rows).fill('P').join('\u2028'))], state.flow, state.note, measurer)
    state.flow.nextColumn(); while (state.flow.remainingContentHeight <= 1e-6) state.flow.nextColumn()
    assert.deepEqual(comparable(next), comparable(state.flow.currentParagraphFrame())); destinations.push(next.cursor - next.column.y)
  }
  assert.notEqual(destinations[0], destinations[1])
})

test('story destinations move the source cut before publication when the eventual wide page would leave a tail widow', () => {
  const state = setup('endnote', { widths: [80, 80, 320] }), block = paragraph('subject', 'B'.repeat(56), true), before = structuredClone(block)
  appendDocumentBlocks([block], state.flow, state.note, measurer, { balanceColumns: false })
  const subject = state.note.lines.filter(line => line.target.blockId === 'subject')
  assert.equal(subject.filter(line => line.page === 0).length, 2)
  const lastPage = subject.at(-1).page
  assert.equal(subject.filter(line => line.page === lastPage).length, 2)
  assert.equal(source(state.note), 'B'.repeat(56)); assert.deepEqual(block, before)
  assert.deepEqual(state.committed, Array.from({ length: state.flow.pages.length }, (_, index) => index))
})

test('a missing pure future frame returns unknown and leaves actual story continuation available', () => {
  const state = setup('endnote', { knownThrough: 1 })
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  assert.equal(assertUnchanged(state, () => state.flow.nextParagraphFrame()), undefined)
  assert.ok(state.predicted.includes(2)); assert.deepEqual(state.committed, [0])
  state.flow.nextColumn(); assert.ok(state.flow.page.index >= 2); assert.ok(state.decorations.noteDecorations.length > 1)
})

test('speculative decoration replay crosses the former 64-page window without truncating stories or publishing predictions', () => {
  const state = setup('endnote', { notice: 'N'.repeat(8 * 5 * 70), continuation: 'C' }), before = structuredClone(state.value)
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  const next = assertUnchanged(state, () => state.flow.nextParagraphFrame())
  assert.ok(next.page.index > 64)
  assert.ok(Math.max(...state.predicted) > 64); assert.deepEqual(state.value, before); assert.deepEqual(state.committed, [0])
})

test('note frame preview sequences can advance virtual predecessors without committing them to the provider', () => {
  const value = fixture('footnote'), body = new DocumentSectionFlow(value), provider = new DocumentNoteFrameProvider(body, 0,
    page => ({ physical: page, frame: { ...page, content: { ...page.content } } }))
  provider.read(0)
  const pages = structuredClone(body.pages), known = new Map(provider.frames), preview = provider.previewSequence()
  assert.equal(preview(1).frame.index, 1); assert.equal(preview(2).frame.index, 2); assert.equal(preview(3).frame.index, 3)
  assert.equal(provider.previewPrepared(2), undefined); assert.deepEqual(provider.frames, known); assert.deepEqual(body.pages, pages)
  provider.read(1); assert.equal(provider.frames.size, 2); assert.equal(body.pages.length, 2)
})

test('an independent physical preview sequence cannot cross unmodeled host transition hooks', () => {
  const value = fixture(), frame = sequence(value, [80]); let commits = 0, hooks = 0
  const flow = new DocumentSectionFlow(value, { pageFrame: local => { commits++; return frame(local) }, previewPageFrame: frame,
    onPageStart: () => { hooks++ } })
  const preview = flow.physicalPagePreviewSequence()
  assert.equal(preview(0), flow.pages[0]); assert.equal(preview(1), undefined); assert.equal(commits, 1); assert.equal(hooks, 0)
})

test('an auxiliary predictor cannot bypass additional external page hooks it does not own', () => {
  const value = fixture(); let external = 0, predictions = 0
  const flow = new DocumentSectionFlow(value, { onPageStart: () => { external++ } })
  flow.beginAuxiliarySegment({ onPageStart: () => {}, previewNextFrame: () => { predictions++; return undefined } })
  const before = structuredClone(flow.pages)
  assert.equal(flow.nextParagraphFrame(), undefined); assert.equal(external, 0); assert.equal(predictions, 0); assert.deepEqual(flow.pages, before)
  flow.nextColumn(); assert.equal(external, 1)
})

for (const oversized of [false, true]) test(`footnote column transition predicts the actual notice and separator destination (oversized=${oversized})`, () => {
  const state = setup('footnote', { columns: true, notice: oversized ? 'N'.repeat(48) : 'N', continuation: oversized ? 'C'.repeat(48) : 'C' })
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  const next = assertUnchanged(state, () => state.flow.nextParagraphFrame())
  assert.ok(next)
  if (oversized) assert.ok(next.page.index > 0)
  else { assert.equal(next.page.index, 0); assert.equal(next.column.index, 1) }
  state.flow.nextColumn(); while (state.flow.remainingContentHeight <= 1e-6) state.flow.nextColumn()
  assert.deepEqual(comparable(next), comparable(state.flow.currentParagraphFrame()))
  assert.ok(state.decorations.noteDecorations.every(fragment => fragment.width === 80))
  assert.equal(source(state.note), 'P')
  for (const [kind, text] of [['continuationNotice', oversized ? 'N'.repeat(48) : 'N'], ['continuationSeparator', oversized ? 'C'.repeat(48) : 'C']]) {
    assert.equal(state.decorations.noteDecorations.filter(fragment => fragment.kind === kind).map(source).join(''), text)
  }
})

test('note progress in an earlier column cannot manufacture decorations after a decoration-only column', () => {
  const state = setup('footnote', { columns: true, notice: 'N', continuation: 'C' })
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  state.flow.nextColumn()
  const published = structuredClone(state.decorations.noteDecorations)
  const next = assertUnchanged(state, () => state.flow.nextParagraphFrame({ afterContent: false }))
  state.flow.nextColumn()
  assert.deepEqual(comparable(next), comparable(state.flow.currentParagraphFrame()))
  assert.deepEqual(state.decorations.noteDecorations, published)
})

test('managed column rollback removes continuation publication and replays the same source destination once', () => {
  const state = setup('footnote', { columns: true, notice: 'N', continuation: 'C' })
  appendDocumentBlocks([paragraph('progress', 'P')], state.flow, state.note, measurer)
  const checkpoint = state.flow.checkpoint({ allPages: true }), original = comparable(state.flow.currentParagraphFrame())
  assert.ok(checkpoint)
  state.flow.nextColumn()
  const first = comparable(state.flow.currentParagraphFrame()), decorations = structuredClone(state.decorations.noteDecorations)
  checkpoint.restore()
  assert.deepEqual(comparable(state.flow.currentParagraphFrame()), original)
  assert.equal(state.decorations.noteDecorations.length, 0); assert.equal(state.pagination.noticePages.size, 0)
  state.flow.nextColumn()
  assert.deepEqual(comparable(state.flow.currentParagraphFrame()), first)
  assert.deepEqual(state.decorations.noteDecorations, decorations)
})

test('a new note anchored in a later body column receives an initial separator without continuing the completed source', () => {
  const state = setup('footnote', { columns: true, notice: 'N', continuation: 'C' })
  appendDocumentBlocks([paragraph('complete-note', 'P')], state.flow, state.note, measurer)
  state.pagination.advanceToNextNote(state.flow, () => state.flow.nextColumn())
  assert.equal(state.flow.page.index, 0); assert.equal(state.flow.column.index, 1)
  assert.deepEqual(state.decorations.noteDecorations.map(fragment => fragment.kind), ['separator'])
  assert.equal(state.decorations.noteDecorations[0].x, state.flow.column.x)
  assert.equal(source(state.decorations.noteDecorations[0]), 'S')
  assert.equal(state.pagination.noticePages.size, 0)
})

test('unknown external column effects cannot be bypassed by a geometric destination or managed checkpoint', () => {
  const value = fixture(), frame = sequence(value, [180], 2); let external = 0
  const flow = new DocumentSectionFlow(value, { pageFrame: frame, previewPageFrame: frame, onColumnStart: () => { external++ } })
  assert.equal(flow.nextParagraphFrame(), undefined); assert.equal(flow.checkpoint(), undefined)
  assert.equal(external, 0)
  flow.nextColumn(); assert.equal(external, 1)
})
