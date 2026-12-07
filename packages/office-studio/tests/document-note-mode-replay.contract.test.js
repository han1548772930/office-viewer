import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, runText } from '../src/features/document/model/document-model.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { setDocumentNoteSettings } from '../src/features/document/notes/document-note-settings.ts'
import { resolveDocumentNoteLabels } from '../src/features/document/notes/document-note-numbering.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { DocumentEndnoteLayout } from '../src/features/document/layout/document-endnote-layout.ts'
import { layoutDocumentFootnotes } from '../src/features/document/layout/document-footnote-layout.ts'
import { DocumentNoteDecorationLayout, createDocumentFlowResult } from '../src/features/document/layout/document-note-layout-common.ts'

// Deferred drafts: no runtime, type, browser, Office or performance acceptance.
const measurer = { measure: text => [...text].length * 10 }
const paragraph = (id, text, patch = {}) => {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true,
    widowControl: true, keepLines: false, keepNext: false, pageBreakBefore: false, ...patch })
  return block
}
const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
const columns = (id, blocks) => ({ ...paragraph(id, ''), type: 'columns', runs: [],
  columns: { version: 1, layout: 'fixed', responsive: 'shrink', horizontalPadding: 0, minHeight: 1, gap: 0,
    columns: [{ id: id + '-a', widthRatio: 1, blocks }, { id: id + '-b', widthRatio: 1, blocks: [paragraph(id + '-side', 'R')] }] } })
function fixture(kind, source = 'B'.repeat(350), options = {}) {
  const value = createBlankDocument(); value.id = 'mode-replay-' + kind
  value.metadata.documentCompatibility = { version: 1, mode: 15 }
  value.page = { width: 360, height: 140, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 }
  value.blocks = [paragraph('reference', 'R')]
  const point = { blockId: 'reference', offset: 1 }
  insertDocumentNote(value, { anchor: point, focus: point }, kind, { noteId: 'note', showBodyReference: false,
    content: story(options.blocks ?? [paragraph('subject', source)]) })
  setDocumentNoteSettings(value, kind, { ...(kind === 'footnote' ? { columnCount: options.columnCount ?? 1 } : {}),
    separator: story([paragraph('separator', 'S')]), continuationSeparator: story([paragraph('continuation', options.continuation ?? 'C'.repeat(48))]),
    continuationNotice: story([paragraph('notice', options.notice ?? 'N')]) })
  return value
}
function host(value, widths = [320, 320, 80, 320], known = true) {
  const base = new DocumentSectionFlow(value).page, committed = [], predicted = []
  const frame = local => {
    const width = widths[Math.min(local, widths.length - 1)], dy = local * 200
    return { ...base, index: local, y: base.y + dy, width: width + 40, pageNumber: local + 1, sectionPageIndex: local,
      content: { ...base.content, y: base.content.y + dy, width }, columnCount: 1, columnGap: 0 }
  }
  const flow = new DocumentSectionFlow(value, { pageFrame: local => {
    assert.equal(local, committed.length, 'actual external allocation is ordered and unique'); committed.push(local); return frame(local)
  }, ...(known ? { previewPageFrame: local => { predicted.push(local); return frame(local) } } : {}) })
  return { flow, committed, predicted }
}
function run(value, kind, known, widths) {
  const state = host(value, widths, known), result = createDocumentFlowResult(state.flow), labels = resolveDocumentNoteLabels(value),
    decorations = new DocumentNoteDecorationLayout(value, measurer), reservations = new Set(Array.from({ length: 128 }, (_, i) => i))
  if (kind === 'footnote') {
    const output = layoutDocumentFootnotes(value, state.flow, result, measurer, labels, {},
      new Map(Object.keys(value.footnotes).map(id => ['footnote:' + id, 0])), decorations, reservations, new Map())
    return { ...state, result, output }
  }
  const layout = new DocumentEndnoteLayout(value, measurer, labels, {}, decorations, reservations)
  layout.finishSection(state.flow, result, state.flow.page.sectionId, true)
  return { ...state, result, output: { noticePages: layout.noticePages } }
}
const content = (state, id = 'note') => state.result.auxiliaryContent.filter(item => item.host.kind === 'note' && item.host.noteId === id)
const lines = (state, id = 'subject') => state.result.auxiliaryContent.flatMap(item => item.lines).filter(line => line.target.blockId === id)
const lineGeometry = line => [line.page, line.x, line.y, line.width, line.height, line.start, line.end, line.glyphs.map(glyph => glyph.text).join('')]
const geometry = state => ({ content: state.result.auxiliaryContent.map(item => [item.page, item.host.noteId, item.lines.map(lineGeometry)]),
  decorations: state.result.noteDecorations.map(item => [item.page, item.kind, item.sourceNoteId, item.continuedBefore, item.continuedAfter, item.lines.map(lineGeometry)]) })
function assertComplete(state, block) {
  const actual = lines(state, block.id).sort((a, b) => a.start - b.start)
  assert.equal(actual.flatMap(line => line.glyphs).map(glyph => glyph.text).join(''), runText(block.runs))
  assert.equal(actual.at(-1).end, runText(block.runs).length)
  for (let i = 1; i < actual.length; i++) assert.equal(actual[i].start, actual[i - 1].end)
}

test('bounded footnotes crossing an unknown narrow page match pure mode-aware reflow and source coverage', () => {
  const value = fixture('footnote'), before = structuredClone(value), known = run(value, 'footnote', true), unknown = run(value, 'footnote', false)
  assert.deepEqual(geometry(unknown), geometry(known)); assertComplete(unknown, value.footnotes.note.content.blocks[0])
  assert.ok(unknown.result.diagnostics.some(item => item.code === 'DOCUMENT_NOTE_DECORATION_PAGINATED'))
  assert.deepEqual(unknown.committed, Array.from({ length: unknown.committed.length }, (_, i) => i)); assert.deepEqual(value, before)
})

test('bounded endnote mode rollback restores prefix maps and does not retain duplicate separator output', () => {
  const value = fixture('endnote'), before = structuredClone(value), known = run(value, 'endnote', true), unknown = run(value, 'endnote', false)
  assert.deepEqual(geometry(unknown), geometry(known)); assertComplete(unknown, value.endnotes.note.content.blocks[0])
  assert.deepEqual([...unknown.output.noticePages], [...known.output.noticePages])
  assert.equal(unknown.result.noteDecorations.filter(item => item.kind === 'separator' && !item.continuedBefore).length, 1)
  assert.deepEqual(value, before)
})

test('a story activation remains active when retained and predicted frames return to a wider page', () => {
  for (const kind of ['footnote', 'endnote']) {
    const value = fixture(kind, 'B'.repeat(700)), known = run(value, kind, true), unknown = run(value, kind, false)
    assert.deepEqual(geometry(unknown), geometry(known))
    const later = unknown.result.noteDecorations.filter(item => item.page >= 3 && item.kind === 'continuationSeparator')
    assert.ok(later.length); assert.ok(later.every(item => item.sourceNoteId === 'note'))
    assertComplete(unknown, (kind === 'footnote' ? value.footnotes : value.endnotes).note.content.blocks[0])
  }
})

test('a speculative mode activation never changes a short note that finishes in bounded frames', () => {
  for (const kind of ['footnote', 'endnote']) {
    const value = fixture(kind, 'B'.repeat(70)), before = structuredClone(value), state = run(value, kind, true)
    assert.ok(state.committed.length <= 2)
    assert.equal(state.result.diagnostics?.some(item => item.code === 'DOCUMENT_NOTE_DECORATION_PAGINATED') ?? false, false)
    assert.ok(state.result.noteDecorations.every(item => item.page < 2)); assert.deepEqual(value, before)
  }
})

test('the current note owns decorations after a later note triggers reversible mode activation', () => {
  for (const kind of ['footnote', 'endnote']) {
    const value = fixture(kind, 'B'), point = { blockId: 'reference-second', offset: 1 }
    value.blocks.push(paragraph('reference-second', 'R'))
    insertDocumentNote(value, { anchor: point, focus: point }, kind, { noteId: 'second', showBodyReference: false,
      content: story([paragraph('second-subject', 'D'.repeat(400))]) })
    const state = run(value, kind, false)
    assert.equal(content(state, 'note').flatMap(item => item.lines).flatMap(line => line.glyphs).map(glyph => glyph.text).join(''), 'B')
    assertComplete(state, (kind === 'footnote' ? value.footnotes : value.endnotes).second.content.blocks[0])
    const continuations = state.result.noteDecorations.filter(item => item.page >= 2 && item.kind === 'continuationSeparator')
    assert.ok(continuations.length); assert.ok(continuations.every(item => item.sourceNoteId === 'second'))
  }
})

test('independent columns cross a bounded-to-story boundary with the same real parent mode as pure prediction', () => {
  for (const kind of ['footnote', 'endnote']) {
    const block = paragraph('subject', 'A😀B'.repeat(60)), value = fixture(kind, '', { blocks: [columns('group', [block])] })
    const known = run(value, kind, true), unknown = run(value, kind, false)
    const saved = (kind === 'footnote' ? value.footnotes : value.endnotes).note.content.blocks[0]
    const [main, side] = saved.columns.columns.map(column => column.blocks[0])
    assert.deepEqual(geometry(unknown), geometry(known)); assertComplete(unknown, main); assertComplete(unknown, side)
    assert.equal(runText(main.runs), runText(block.runs)); assert.equal(runText(side.runs), 'R')
  }
})

test('multicolumn footnotes keep column-sized story decorations when activation is rolled back', () => {
  const value = fixture('footnote', 'B'.repeat(500), { columnCount: 2, continuation: 'C'.repeat(18) }), known = run(value, 'footnote', true), unknown = run(value, 'footnote', false)
  assert.deepEqual(geometry(unknown), geometry(known)); assertComplete(unknown, value.footnotes.note.content.blocks[0])
  assert.ok(content(unknown).some(item => item.lines.some(line => line.column === 1)))
  // sdkjs 9d213886 word/Editor/Footnotes.js ContinueElementsFromPreviousColumn
  // lays out each separator inside that note column's X/XLimit frame.
  for (const decoration of unknown.result.noteDecorations.filter(item => item.page >= 2)) {
    const page = unknown.flow.pages[decoration.page], gap = Math.min(48, page.content.width / 4), width = (page.content.width - gap) / 2
    assert.equal(decoration.width, width)
    assert.ok(decoration.x === page.content.x || decoration.x === page.content.x + width + gap)
  }
})

test('a retained prepared mode is restored with frame geometry after a flow checkpoint', () => {
  const value = fixture('footnote'), state = host(value), frame = state.flow.page
  const flow = new DocumentSectionFlow(value, { pageFrame: local => ({ ...frame, index: local, noteStory: local > 0,
    content: { ...frame.content, y: frame.content.y + local * 200 } }) })
  const checkpoint = flow.checkpoint(); assert.equal(flow.noteStoryFrame, false)
  flow.nextColumn(); assert.equal(flow.noteStoryFrame, true); checkpoint.restore(); assert.equal(flow.noteStoryFrame, false)
  assert.equal(flow.nextParagraphFrame().page.index, 1); flow.nextColumn(); assert.equal(flow.noteStoryFrame, true)
})

test('auxiliary page finalization removes only newly allocated empty suffixes and restores the original body cursor', () => {
  const state = host(fixture('footnote'), [320], false), flow = state.flow
  flow.consume(20)
  const page = flow.page, column = flow.column, cursor = flow.cursor, finish = flow.auxiliaryPageFinalizer()
  flow.appendAuxiliaryPage(); flow.appendAuxiliaryPage(); finish(new Set())
  assert.equal(flow.pages.length, 1); assert.equal(flow.page, page); assert.equal(flow.column, column); assert.equal(flow.cursor, cursor)
  assert.deepEqual(state.committed, [0, 1, 2])
  const preview = flow.previewPhysicalPage(1); assert.ok(preview)
  flow.appendAuxiliaryPage(); assert.deepEqual(flow.page.content, preview.content); assert.deepEqual(state.committed, [0, 1, 2])
})

test('auxiliary finalization retains a used note page while dropping unused following frames', () => {
  const state = host(fixture('footnote'), [320], false), flow = state.flow, finish = flow.auxiliaryPageFinalizer()
  flow.appendAuxiliaryPage(); flow.appendAuxiliaryPage(); flow.appendAuxiliaryPage(); finish(new Set([1]))
  assert.deepEqual(flow.pages.map(page => page.index), [0, 1]); assert.equal(flow.page.index, 1)
  flow.appendAuxiliaryPage(); assert.equal(flow.page.index, 2); assert.deepEqual(state.committed, [0, 1, 2, 3])
})

test('occupied body frames and preexisting empty pages cannot be released by a note finalizer', () => {
  const state = host(fixture('footnote'), [320], false), flow = state.flow
  flow.appendAuxiliaryPage(); const finish = flow.auxiliaryPageFinalizer()
  flow.appendAuxiliaryPage(); flow.consume(1); flow.appendAuxiliaryPage(); finish(new Set())
  assert.deepEqual(flow.pages.map(page => page.index), [0, 1, 2]); assert.equal(flow.page.index, 2)
  assert.equal(flow.cursor, flow.column.y + 1)
})

test('retained wide-narrow-wide frame sequences remain available after unused auxiliary suffix release', () => {
  const state = host(fixture('footnote'), [320, 80, 320], false), finish = state.flow.auxiliaryPageFinalizer()
  state.flow.appendAuxiliaryPage(); state.flow.appendAuxiliaryPage(); finish(new Set())
  const before = structuredClone(state.flow.pages), sequence = state.flow.physicalPagePreviewSequence()
  assert.equal(sequence(1).content.width, 80); assert.equal(sequence(2).content.width, 320)
  assert.deepEqual(state.flow.pages, before); assert.deepEqual(state.committed, [0, 1, 2])
})
