import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, runText } from '../src/features/document/model/document-model.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { setDocumentNoteSettings } from '../src/features/document/notes/document-note-settings.ts'
import { resolveDocumentNoteLabels } from '../src/features/document/notes/document-note-numbering.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { DocumentNoteFrameProvider } from '../src/features/document/layout/document-note-frame-provider.ts'
import { layoutDocumentFootnotes } from '../src/features/document/layout/document-footnote-layout.ts'
import { createDocumentFlowResult, DocumentNoteDecorationLayout } from '../src/features/document/layout/document-note-layout-common.ts'

// Unrun drafts: external-provider commits and actual Office pagination remain unaccepted.
const measurer = { measure: text => [...text].length * 10 }
function paragraph(id, text) {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true,
    widowControl: true, keepLines: false, keepNext: false, pageBreakBefore: false })
  return block
}
const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
function fixture(options = {}) {
  const value = createBlankDocument(); value.id = 'custom-footnote-frame'
  value.metadata.documentCompatibility = { version: 1, mode: 15 }
  value.page = { width: 360, height: 140, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 }
  value.blocks = [paragraph('reference', 'R')]
  const point = { blockId: 'reference', offset: 1 }
  insertDocumentNote(value, { anchor: point, focus: point }, 'footnote', { noteId: 'note', showBodyReference: false,
    content: story([paragraph('subject', options.note ?? 'B'.repeat(160))]) })
  setDocumentNoteSettings(value, 'footnote', { columnCount: options.columnCount ?? 1, position: options.position ?? 'pageBottom',
    separator: story([paragraph('separator', 'S')]),
    continuationSeparator: story([paragraph('continuation', options.continuation ?? 'C'.repeat(48))]),
    continuationNotice: story([paragraph('notice', options.notice ?? 'N')]) })
  return value
}
function host(value, widths = [320, 80], options = {}) {
  const base = new DocumentSectionFlow(value).page, committed = [], predicted = []
  const frame = local => {
    const width = widths[Math.min(local, widths.length - 1)], dy = local * 180
    return { ...base, index: local, y: base.y + dy, width: width + 40, pageNumber: local + 1, sectionPageIndex: local,
      content: { ...base.content, y: base.content.y + dy, width }, columnCount: 1, columnGap: 0,
      isParityBlank: options.parity?.has(local) ?? false }
  }
  const flow = new DocumentSectionFlow(value, { pageFrame: local => {
    assert.equal(local, committed.length, 'external host is committed in order, exactly once')
    committed.push(local); return frame(local)
  }, ...(options.preview ? { previewPageFrame: local => { predicted.push(local); return frame(local) } } : {}) })
  return { flow, committed, predicted }
}
function run(value, widths, options = {}) {
  const { flow, committed, predicted } = host(value, widths, options), result = createDocumentFlowResult(flow)
  const references = new Map(Object.keys(value.footnotes).map(id => ['footnote:' + id, 0]))
  const output = layoutDocumentFootnotes(value, flow, result, measurer, resolveDocumentNoteLabels(value), {}, references,
    new DocumentNoteDecorationLayout(value, measurer), new Set(Array.from({ length: 64 }, (_, index) => index)), new Map())
  return { flow, result, output, committed, predicted }
}
const notes = (result, id = 'note') => result.auxiliaryContent.filter(content => content.host.kind === 'note' && content.host.noteId === id)
const lines = contents => contents.flatMap(content => content.lines).filter(line => !line.repeatedHeader)
function assertComplete(blocks, contents) {
  for (const block of blocks) {
    const actual = lines(contents).filter(line => line.target.blockId === block.id).sort((a, b) => a.start - b.start)
    assert.ok(actual.length, block.id + ' must be visible')
    let offset = 0
    for (const line of actual) { assert.equal(line.start, offset); offset = line.end }
    assert.equal(offset, runText(block.runs).length)
    assert.equal(actual.flatMap(line => line.glyphs).map(glyph => glyph.text).join(''), runText(block.runs))
  }
}
function invocations(result, kind) {
  const groups = []
  for (const content of result.noteDecorations.filter(content => content.kind === kind)) {
    if (!content.continuedBefore) groups.push([])
    assert.ok(groups.length); groups.at(-1).push(content)
  }
  return groups
}
function assertStory(value, result, flow, output) {
  assertComplete(value.footnotes.note.content.blocks, notes(result))
  for (const kind of ['separator', 'continuationSeparator', 'continuationNotice']) {
    for (const group of invocations(result, kind)) assertComplete(value.noteSettings.footnote[kind].blocks, group)
  }
  for (const content of [...result.auxiliaryContent, ...result.noteDecorations]) {
    const page = flow.pages[content.page]
    assert.ok(output.reservations.has(content.page)); assert.equal(page.isParityBlank, false)
    for (const line of content.lines) {
      assert.ok(line.y >= page.content.y - 1e-6 && line.y + line.height <= page.content.y + page.content.height + 1e-6)
      if (line.clip) assert.ok(line.y >= line.clip.y - 1e-6 && line.y + line.height <= line.clip.y + line.clip.height + 1e-6, JSON.stringify({ page: content.page, kind: content.kind, host: content.host, contentY: content.y, column: line.column, target: line.target, y: line.y, height: line.height, clip: line.clip }))
    }
  }
}

test('an unknown narrow continuation switches the live footnote stream without replaying external page commits', () => {
  const value = fixture(), before = structuredClone(value), { flow, result, output, committed } = run(value)
  assertStory(value, result, flow, output)
  assert.ok(notes(result).some(content => content.page === 0)); assert.ok(invocations(result, 'continuationSeparator').some(group => group.length > 1))
  assert.deepEqual(committed, Array.from({ length: flow.pages.length }, (_, index) => index))
  assert.equal(result.diagnostics.filter(diagnostic => diagnostic.code === 'DOCUMENT_NOTE_DECORATION_PAGINATED').length, 1)
  assert.deepEqual(value, before)
})

test('the mode change also detects a later unknown page after an ordinary wide continuation', () => {
  const value = fixture({ note: 'B'.repeat(350) }), before = structuredClone(value), { flow, result, output } = run(value, [320, 320, 80])
  assertStory(value, result, flow, output)
  const bounded = result.noteDecorations.filter(content => content.kind === 'continuationSeparator' && content.page === 1)
  assert.equal(bounded.length, 1); assert.equal(bounded[0].continuedBefore ?? false, false)
  assert.ok(invocations(result, 'continuationSeparator').some(group => group[0].page >= 2 && group.length > 1))
  assert.deepEqual(value, before)
})

test('an unused narrow third frame leaves the first two bounded footnote pages unchanged', () => {
  const value = fixture({ note: 'B'.repeat(140) }), before = structuredClone(value)
  const narrowThird = run(value, [320, 320, 80], { preview: true }), wideThird = run(value, [320, 320, 320], { preview: true })
  assert.deepEqual(narrowThird.result, wideThird.result)
  assert.deepEqual(narrowThird.output, wideThird.output)
  assert.ok(narrowThird.predicted.includes(1)); assert.deepEqual(narrowThird.committed, [0, 1]); assert.equal(narrowThird.flow.pages.length, 2)
  assertComplete(value.footnotes.note.content.blocks, notes(narrowThird.result))
  assert.equal(narrowThird.result.diagnostics?.some(diagnostic => diagnostic.code === 'DOCUMENT_NOTE_DECORATION_PAGINATED') ?? false, false)
  assert.deepEqual(value, before)
})

test('prepared preview can report an unsupported host mode without allocating pages or recording note ownership', () => {
  const value = fixture(), body = new DocumentSectionFlow(value)
  const provider = new DocumentNoteFrameProvider(body, 0, (page, local) => ({ physical: page, frame: page, story: local > 0 }))
  provider.read(0)
  const before = structuredClone(body.pages), cursor = body.cursor, frames = new Map(provider.frames), preview = provider.previewPrepared(1)
  assert.equal(preview.story, true); assert.deepEqual(body.pages, before); assert.equal(body.cursor, cursor); assert.deepEqual(provider.frames, frames)
  assert.equal(provider.read(1).index, preview.frame.index); assert.equal(provider.frames.get(1).story, true)
})

test('committed note geometry remains stable when the live stream later enters another host mode', () => {
  const value = fixture(), body = new DocumentSectionFlow(value); let active = false, prepared = 0
  const provider = new DocumentNoteFrameProvider(body, 0, page => {
    prepared++; return { physical: page, frame: { ...page, content: { ...page.content, y: page.content.y + (active ? 0 : 20) } }, story: active }
  })
  const first = provider.read(0), firstPrepared = provider.frames.get(0)
  active = true
  assert.equal(provider.read(0), first); assert.equal(provider.previewPrepared(0), firstPrepared); assert.equal(firstPrepared.story, false)
  assert.equal(prepared, 1); assert.equal(body.pages.length, 1)
  provider.read(1); assert.equal(provider.frames.get(1).story, true); assert.equal(provider.frames.get(0), firstPrepared)
})

test('an explicit pure custom successor matches its eventual physical page and never predicts an uncommitted chain', () => {
  const value = fixture(), { flow, committed, predicted } = host(value, [320, 80], { preview: true })
  const before = structuredClone(flow.pages), cursor = flow.cursor, next = flow.previewPhysicalPage(1)
  assert.equal(next.content.width, 80); assert.deepEqual(flow.pages, before); assert.equal(flow.cursor, cursor); assert.deepEqual(committed, [0])
  assert.equal(flow.previewPhysicalPage(2), undefined); assert.deepEqual(predicted, [1])
  flow.appendAuxiliaryPage()
  assert.deepEqual(next.content, flow.page.content); assert.equal(next.pageNumber, flow.page.pageNumber); assert.deepEqual(committed, [0, 1])
})

test('a short note never asks its unknown custom host to create an unused continuation', () => {
  const value = fixture({ note: 'B' }), before = structuredClone(value), { flow, result, committed } = run(value)
  assert.deepEqual(committed, [0]); assert.equal(flow.pages.length, 1); assertComplete(value.footnotes.note.content.blocks, notes(result))
  assert.equal(invocations(result, 'continuationSeparator').length, 0)
  assert.equal(result.diagnostics?.some(diagnostic => diagnostic.code === 'DOCUMENT_NOTE_DECORATION_PAGINATED') ?? false, false)
  assert.deepEqual(value, before)
})

test('a custom parity blank is committed once and remains free of footnote and decoration output', () => {
  const value = fixture(), { flow, result, output, committed } = run(value, [320, 80], { parity: new Set([1]) })
  assertStory(value, result, flow, output); assert.equal(flow.pages[1].isParityBlank, true)
  assert.equal([...result.auxiliaryContent, ...result.noteDecorations].some(content => content.page === 1), false)
  assert.equal(output.reservations.has(1), false); assert.equal(committed.filter(index => index === 1).length, 1)
})

test('the real current note retains ownership when an unknown destination activates the shared story state machine', () => {
  const value = fixture({ note: 'B' }); value.blocks.push(paragraph('reference-second', 'R'))
  const point = { blockId: 'reference-second', offset: 1 }
  insertDocumentNote(value, { anchor: point, focus: point }, 'footnote', { noteId: 'second', showBodyReference: false,
    content: story([paragraph('second-subject', 'D'.repeat(160))]) })
  const before = structuredClone(value), { result } = run(value)
  assertComplete(value.footnotes.note.content.blocks, notes(result)); assertComplete(value.footnotes.second.content.blocks, notes(result, 'second'))
  const continuations = result.noteDecorations.filter(content => content.kind === 'continuationSeparator' && content.page > 0)
  assert.ok(continuations.length); assert.ok(continuations.every(content => content.sourceNoteId === 'second')); assert.deepEqual(value, before)
})

test('returning to wide pages after the transition retains real story reservations and avoids duplicate fixed separators', () => {
  const value = fixture({ note: 'B'.repeat(280) }), before = structuredClone(value), { flow, result, output } = run(value, [320, 80, 320])
  assertStory(value, result, flow, output)
  const later = result.noteDecorations.filter(content => content.kind === 'continuationSeparator' && content.page >= 2)
  assert.ok(later.length > 0); assert.ok(later.every(content => content.sourceNoteId === 'note'))
  for (const group of invocations(result, 'continuationSeparator')) assertComplete(value.noteSettings.footnote.continuationSeparator.blocks, group)
  assert.deepEqual(value, before)
})

test('beneath-text positioning and multicolumn note bodies reuse the same committed story publication after a late switch', () => {
  const value = fixture({ note: 'B'.repeat(220), continuation: 'C'.repeat(18), columnCount: 2, position: 'beneathText' }), before = structuredClone(value)
  const { flow, result, output } = run(value)
  assertStory(value, result, flow, output)
  assert.ok(notes(result).some(content => content.page === 0))
  assert.ok(notes(result).some(content => content.lines.some(line => line.column === 1)),
    JSON.stringify(notes(result).map(content => ({ page: content.page, columns: content.columns?.map(column => column.index), lines: content.lines.map(line => [line.column, line.start, line.end]) }))))
  for (const content of result.noteDecorations.filter(content => content.page > 0)) {
    const page = flow.pages[content.page], gap = Math.min(48, page.content.width / 4), width = (page.content.width - gap) / 2
    assert.equal(content.width, width)
    assert.ok(content.x === page.content.x || content.x === page.content.x + width + gap)
  }
  assert.deepEqual(value, before)
})
