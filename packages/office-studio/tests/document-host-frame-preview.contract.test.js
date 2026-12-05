import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { setDocumentNoteSettings } from '../src/features/document/notes/document-note-settings.ts'
import { resolveDocumentNoteLabels } from '../src/features/document/notes/document-note-numbering.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { DocumentNoteFrameProvider } from '../src/features/document/layout/document-note-frame-provider.ts'
import { DocumentEndnoteLayout } from '../src/features/document/layout/document-endnote-layout.ts'
import { layoutDocumentFootnotes } from '../src/features/document/layout/document-footnote-layout.ts'
import { createDocumentFlowResult, DocumentNoteDecorationLayout } from '../src/features/document/layout/document-note-layout-common.ts'
import { appendDocumentBlocks } from '../src/features/document/layout/document-block-layout.ts'

// Implementation drafts only: not run. Browser, Office sample and performance acceptance remain deferred.
const measurer = { measure: text => [...text].length * 10 }
function paragraph(id, text = id, patch = {}) {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true,
    widowControl: true, keepLines: false, keepNext: false, pageBreakBefore: false, ...patch })
  return block
}
function document(blocks = [], widths = [80]) {
  const value = createBlankDocument(); value.id = 'host-preview'
  value.metadata.documentCompatibility = { version: 1, mode: 15 }
  value.page = { width: widths.reduce((sum, width) => sum + width, 40 + 20 * (widths.length - 1)), height: 140,
    marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 }
  value.sectionSetup = { columnProperties: widths.map((width, index) => ({ width, paddingEnd: index + 1 < widths.length ? 20 : 0 })) }
  value.blocks = blocks
  return value
}
const source = lines => lines.flatMap(line => line.glyphs).map(glyph => glyph.text).join('')
const subjectLines = result => result.lines.filter(line => line.target.blockId === 'subject')
function customFrames(value, widths = [80, 200]) {
  const base = new DocumentSectionFlow(value).page
  return local => {
    const width = widths[Math.min(local, widths.length - 1)], dy = local * 200
    return { ...base, index: local, y: base.y + dy, width: width + 40, pageNumber: local + 1, sectionPageIndex: local,
      content: { ...base.content, y: base.content.y + dy, width }, columnCount: 1, columnGap: 0 }
  }
}
const geometry = frame => ({ index: frame.index, x: frame.x, y: frame.y, width: frame.width, height: frame.height,
  content: frame.content, sectionId: frame.sectionId, pageNumber: frame.pageNumber, sectionPageIndex: frame.sectionPageIndex,
  columnCount: frame.columnCount, maximumContentHeight: frame.maximumContentHeight })
const noteFrame = (page, local) => ({ physical: page, frame: { ...page,
  content: { ...page.content, y: page.content.y + 10, height: page.content.height - 20 },
  maximumContentHeight: page.content.height - 10, columnCount: local ? 2 : 1 } })
const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
function noteDocument(kind, text = 'B'.repeat(44)) {
  const value = document([paragraph('reference', 'R')]), point = { blockId: 'reference', offset: 1 }
  insertDocumentNote(value, { anchor: point, focus: point }, kind,
    { noteId: 'note', content: story([paragraph('subject', text)]), showBodyReference: false })
  setDocumentNoteSettings(value, kind, { separator: story([paragraph('separator', 'S')]), continuationNotice: story([]),
    continuationSeparator: story([paragraph('continuation', 'C', { lineHeight: 40 })]), ...(kind === 'footnote' ? { columnCount: 1 } : {}) })
  return value
}
function columns(id, blocks) {
  return { ...paragraph(id, ''), type: 'columns', runs: [], columns: { version: 1, layout: 'fixed', responsive: 'shrink',
    gap: 0, horizontalPadding: 0, minHeight: 1, columns: [
      { id: id + '-left', widthRatio: 1, blocks }, { id: id + '-right', widthRatio: 1, blocks: [paragraph(id + '-side', 'R')] },
    ] } }
}

test('custom pure frames reflow the real suffix without committing a speculative third page', () => {
  const value = document([paragraph('subject', 'B'.repeat(56))]), before = structuredClone(value), frame = customFrames(value)
  const committed = [], predicted = []
  const flow = new DocumentSectionFlow(value, { pageFrame: local => { committed.push(local); return frame(local) },
    previewPageFrame: local => { predicted.push(local); return frame(local) } })
  const result = createDocumentFlowResult(flow)
  appendDocumentBlocks(value.blocks, flow, result, measurer, { balanceColumns: false })
  assert.deepEqual(committed, [0, 1]); assert.ok(predicted.includes(1)); assert.equal(flow.pages.length, 2)
  assert.equal(subjectLines(result).filter(line => line.page === 0).length, 4)
  assert.equal(subjectLines(result).filter(line => line.page === 1).length, 2)
  assert.equal(source(subjectLines(result)), 'B'.repeat(56)); assert.deepEqual(value, before)
})

test('repeated custom preview preserves external commits and matches the next actual inset geometry', () => {
  const value = document(), frame = customFrames(value); let commits = 0
  const flow = new DocumentSectionFlow(value, { pageFrame: local => { commits++; return frame(local) }, previewPageFrame: frame })
  flow.consume(20)
  flow.withColumnInsets(5, 7, () => {
    const before = structuredClone(flow.pages), cursor = flow.cursor, column = flow.column
    const next = flow.nextParagraphFrame()
    assert.deepEqual(flow.nextParagraphFrame(), next); assert.equal(commits, 1)
    assert.deepEqual(flow.pages, before); assert.equal(flow.cursor, cursor); assert.equal(flow.column, column)
    flow.nextColumn()
    assert.equal(commits, 2); assert.deepEqual(next.column, flow.column); assert.equal(next.cursor, flow.cursor)
    assert.deepEqual(next.location, flow.location); assert.equal(next.fullContentHeight, flow.fullPageContentHeight)
  })
})

test('a future note frame has identical committed geometry without allocating pages or recording ownership during preview', () => {
  const body = new DocumentSectionFlow(document()), provider = new DocumentNoteFrameProvider(body, 0, noteFrame)
  provider.read(0)
  const before = structuredClone(body.pages), cursor = body.cursor, frames = new Map(provider.frames)
  const next = provider.preview(1)
  assert.deepEqual(provider.preview(1), next); assert.deepEqual(body.pages, before); assert.equal(body.cursor, cursor)
  assert.deepEqual(provider.frames, frames); assert.equal(next.index, 1)
  const actual = provider.read(1)
  assert.deepEqual(geometry(actual), geometry(next)); assert.equal(body.pages.length, 2)
  assert.deepEqual([...provider.frames.keys()], [0, 1])
})

test('note preview requires a known local predecessor and validates both local and physical page budgets', () => {
  const body = new DocumentSectionFlow(document()), provider = new DocumentNoteFrameProvider(body, 0, noteFrame)
  assert.equal(provider.preview(1), undefined); assert.throws(() => provider.read(1), RangeError)
  for (const invalid of [-1, 0.5, NaN, Infinity, 40_000]) {
    assert.throws(() => provider.preview(invalid), RangeError)
    assert.throws(() => new DocumentNoteFrameProvider(body, invalid, noteFrame), RangeError)
  }
  assert.equal(body.pages.length, 1); assert.equal(provider.frames.size, 0)
})

test('note preview leaves unknown future host pages unresolved instead of invoking its committing provider', () => {
  const value = document(), frame = customFrames(value); let commits = 0
  const body = new DocumentSectionFlow(value, { pageFrame: local => { commits++; return frame(local) } })
  const provider = new DocumentNoteFrameProvider(body, 0, noteFrame)
  provider.read(0)
  assert.equal(provider.preview(1), undefined); assert.equal(commits, 1); assert.equal(body.pages.length, 1)
  assert.equal(provider.frames.size, 1)
})

test('note local continuation skips physical parity blanks consistently in preview and commit', () => {
  const boundary = { ...paragraph('odd', ''), type: 'sectionBreak', runs: [], sectionBreak: { type: 'oddPage' } }
  const body = new DocumentSectionFlow(document([boundary])); body.startSection('odd', 'oddPage')
  assert.deepEqual(body.pages.map(page => page.isParityBlank), [false, true, false])
  const provider = new DocumentNoteFrameProvider(body, 0, noteFrame); provider.read(0)
  const before = structuredClone(body.pages), preview = provider.preview(1)
  assert.equal(preview.index, 2); assert.deepEqual(body.pages, before); assert.deepEqual([...provider.frames.keys()], [0])
  assert.deepEqual(geometry(provider.read(1)), geometry(preview)); assert.deepEqual([...provider.frames.keys()], [0, 2])
})

test('bounded auxiliary prefixes preserve physical columns and predict the cursor after actual decoration publication', () => {
  const flow = new DocumentSectionFlow(document(), { reservedPageBottom: new Map([[1, 10]]) }), prefix = new Map(); let hooks = 0
  flow.beginAuxiliarySegment({ reservedBottom: () => 5, prefixHeight: page => prefix.get(page.index) ?? 0,
    previewPrefixHeight: () => 30, onPageStart: target => { hooks++; prefix.set(target.page.index, 30); target.consume(30) } })
  const before = structuredClone(flow.pages), cursor = flow.cursor, preview = flow.nextParagraphFrame()
  assert.equal(hooks, 0); assert.deepEqual(flow.pages, before); assert.equal(flow.cursor, cursor)
  assert.equal(preview.cursor - preview.column.y, 30); assert.equal(preview.column.height, 85); assert.equal(preview.fullContentHeight, 55)
  flow.nextColumn()
  assert.equal(hooks, 1); assert.equal(preview.cursor, flow.cursor); assert.equal(preview.column.y, flow.column.y)
  assert.equal(preview.column.height, flow.column.height); assert.equal(preview.fullContentHeight, flow.fullPageContentHeight)
})

test('invalid auxiliary prefix predictions fail without allocating a destination or running page-start hooks', () => {
  for (const invalid of [-1, NaN, Infinity]) {
    const flow = new DocumentSectionFlow(document()); let hooks = 0
    flow.beginAuxiliarySegment({ previewPrefixHeight: () => invalid, onPageStart: () => { hooks++ } })
    const before = structuredClone(flow.pages)
    assert.throws(() => flow.nextParagraphFrame(), RangeError); assert.deepEqual(flow.pages, before); assert.equal(hooks, 0)
  }
})

test('overflow replay hooks remain unavailable to fixed-prefix preview even when a pure page provider exists', () => {
  for (const owner of ['options', 'auxiliary']) {
    const value = document(), frame = customFrames(value); let hooks = 0, previews = 0
    const beforePageOverflow = () => { hooks++ }
    const flow = new DocumentSectionFlow(value, { pageFrame: frame, previewPageFrame: local => { previews++; return frame(local) },
      ...(owner === 'options' ? { beforePageOverflow } : {}) })
    if (owner === 'auxiliary') flow.beginAuxiliarySegment({ beforePageOverflow, previewPrefixHeight: () => 20 })
    const before = structuredClone(flow.pages)
    assert.equal(flow.nextParagraphFrame(), undefined); assert.equal(hooks, 0); assert.equal(previews, 0); assert.deepEqual(flow.pages, before)
  }
})

test('ordinary future physical pages retain numbering and geometry without changing active section state', () => {
  const flow = new DocumentSectionFlow(document()), before = structuredClone(flow.pages), active = flow.section, cursor = flow.cursor
  const preview = flow.previewPhysicalPage(3)
  assert.equal(flow.previewPhysicalPage(0), flow.pages[0]); assert.deepEqual(flow.pages, before)
  assert.equal(flow.section, active); assert.equal(flow.cursor, cursor)
  while (flow.pages.length <= 3) flow.appendAuxiliaryPage()
  assert.deepEqual(geometry(preview), geometry(flow.pages[3])); assert.equal(flow.pages[3].sectionPageIndex, 3)
})

test('ordinary footnotes use destination widths and decoration bounds while preserving real note ownership', () => {
  const value = noteDocument('footnote'), frame = customFrames(value), body = new DocumentSectionFlow(value, { pageFrame: frame })
  body.appendAuxiliaryPage()
  const before = structuredClone(value), cursor = body.cursor, result = createDocumentFlowResult(body), labels = resolveDocumentNoteLabels(value)
  const output = layoutDocumentFootnotes(value, body, result, measurer, labels, {}, new Map([['footnote:note', 0]]),
    new DocumentNoteDecorationLayout(value, measurer), new Set(), new Map())
  const contents = result.auxiliaryContent, lines = contents.flatMap(content => content.lines)
  assert.equal(source(lines), 'B'.repeat(44)); assert.equal(lines.filter(line => line.page === 0).length, 2)
  assert.equal(lines.filter(line => line.page === 1).length, 2); assert.deepEqual([...output.reservations.keys()], [0, 1])
  assert.ok(contents.every(content => content.host.kind === 'note' && content.host.noteKind === 'footnote' && content.host.noteId === 'note'))
  assert.equal(result.noteDecorations.filter(content => content.kind === 'continuationSeparator').length, 1)
  assert.equal(body.pages.length, 2); assert.equal(body.cursor, cursor); assert.deepEqual(value, before)
})

test('a footnote that finishes on its reference page does not append an unused future body page', () => {
  const value = noteDocument('footnote', 'B'), body = new DocumentSectionFlow(value), result = createDocumentFlowResult(body)
  const before = structuredClone(body.pages), cursor = body.cursor
  layoutDocumentFootnotes(value, body, result, measurer, resolveDocumentNoteLabels(value), {}, new Map([['footnote:note', 0]]),
    new DocumentNoteDecorationLayout(value, measurer), new Set(), new Map())
  assert.equal(source(result.auxiliaryContent.flatMap(content => content.lines)), 'B')
  assert.deepEqual(body.pages, before); assert.equal(body.cursor, cursor); assert.equal(body.pages.length, 1)
})

test('ordinary endnotes preview continuation separator space before actual note publication', () => {
  const value = noteDocument('endnote'), before = structuredClone(value), frame = customFrames(value)
  const flow = new DocumentSectionFlow(value, { pageFrame: frame, previewPageFrame: frame }), result = createDocumentFlowResult(flow)
  const predictions = [], original = flow.nextParagraphFrame.bind(flow)
  flow.nextParagraphFrame = () => {
    const pages = structuredClone(flow.pages), cursor = flow.cursor, decorations = result.noteDecorations.length, next = original()
    assert.deepEqual(flow.pages, pages); assert.equal(flow.cursor, cursor); assert.equal(result.noteDecorations.length, decorations)
    if (next) predictions.push(next)
    return next
  }
  new DocumentEndnoteLayout(value, measurer, resolveDocumentNoteLabels(value), {}, new DocumentNoteDecorationLayout(value, measurer), new Set())
    .finishSection(flow, result, 'first', true)
  const next = predictions.find(frame => frame.page.index === 1), contents = result.auxiliaryContent, lines = contents.flatMap(content => content.lines)
  assert.equal(next.cursor - next.column.y, 40); assert.equal(next.fullContentHeight, 60)
  assert.equal(lines.filter(line => line.page === 0).length, 2); assert.equal(lines.filter(line => line.page === 1).length, 2)
  assert.equal(lines.find(line => line.page === 1).y, next.cursor); assert.equal(source(lines), 'B'.repeat(44))
  assert.ok(contents.every(content => content.host.kind === 'note' && content.host.noteKind === 'endnote' && content.host.noteId === 'note'))
  assert.equal(result.noteDecorations.filter(content => content.kind === 'continuationSeparator').length, 1)
  assert.equal(flow.pages.length, 2); assert.deepEqual(value, before)
})

test('independent columns do not advance the parent because a short paragraph previews another frame', () => {
  const value = document([columns('group', [paragraph('subject', 'B')])], [160, 400]), before = structuredClone(value)
  const flow = new DocumentSectionFlow(value), result = createDocumentFlowResult(flow)
  appendDocumentBlocks(value.blocks, flow, result, measurer, { balanceColumns: false })
  assert.equal(flow.column.index, 0); assert.equal(flow.pages.length, 1); assert.equal(source(subjectLines(result)), 'B')
  assert.equal(result.containers.filter(content => content.blockId === 'group').length, 1); assert.deepEqual(value, before)
})

test('independent and nested columns use unequal parent widths and preserve the local ending frame on the same physical page', () => {
  for (const nested of [false, true]) {
    const group = columns('group', [paragraph('subject', 'B'.repeat(56))])
    const value = document([nested ? columns('outer', [group]) : group], nested ? [320, 800] : [160, 400]), before = structuredClone(value)
    const flow = new DocumentSectionFlow(value), result = createDocumentFlowResult(flow)
    appendDocumentBlocks(value.blocks, flow, result, measurer, { balanceColumns: false })
    assert.equal(subjectLines(result).filter(line => line.column === 0).length, 4)
    assert.equal(subjectLines(result).filter(line => line.column === 1).length, 2)
    assert.equal(source(subjectLines(result)), 'B'.repeat(56)); assert.equal(flow.pages.length, 1); assert.equal(flow.column.index, 1)
    const fragments = result.structureFragments.filter(fragment => fragment.blockId === (nested ? 'outer' : 'group'))
    assert.deepEqual(fragments.map(fragment => [fragment.page, fragment.column]), [[0, 0], [0, 1]])
    assert.equal(fragments[1].contentComplete, false)
    if (nested) {
      for (const collection of [result.structureFragments, result.containers]) {
        assert.deepEqual(collection.filter(item => item.blockId === 'group').map(item => [item.page, item.column]), [[0, 0], [0, 1]])
      }
    }
    assert.deepEqual(value, before)
  }
})
