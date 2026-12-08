import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable } from '../src/features/document/model/document-model.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { setDocumentNoteSettings } from '../src/features/document/notes/document-note-settings.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'

// Deferred behavior drafts. Unequal per-column body capacity must use real note geometry.
function paragraph(id, text = id) {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact',
    widowControl: false, keepLines: false, keepNext: false, wordWrap: true })
  return block
}
const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
function model() {
  const source = createBlankDocument(); source.id = 'per-column-footnotes'
  source.page = { width: 300, height: 280, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 }
  source.sectionSetup = { columnCount: 2, columnGap: 20 }
  source.blocks = [paragraph('left', 'L'), { ...paragraph('break', ''), type: 'columnBreak', runs: [] }, paragraph('right', 'R')]
  return source
}

test('body columns, pure next-frame preview and balance trials retain their individual note reservations', () => {
  const source = model(), before = structuredClone(source)
  const flow = new DocumentSectionFlow(source, { reservedPageBottom: new Map([[0, 100]]),
    reservedColumnBottom: new Map([[0, { sectionId: 'first', heights: [40, 100] }]]) })
  assert.deepEqual(flow.section.columns.map(column => column.height), [200, 140])
  assert.equal(flow.fullPageContentHeight, 200)
  const next = flow.nextParagraphFrame()
  assert.equal(next.column.height, 140); assert.equal(next.fullContentHeight, 140)
  const trial = flow.columnBalanceTrial(180)
  assert.deepEqual(trial.section.columns.map(column => column.height), [180, 140])
  const restored = flow.checkpoint({ allPages: true }); flow.nextColumn(); assert.equal(flow.fullPageContentHeight, 140)
  restored.restore(); assert.equal(flow.fullPageContentHeight, 200)
  assert.deepEqual(source, before)
})

test('unbounded decoration measurement remains legal while physical per-column caps reject invalid values', () => {
  const source = model(), frame = { index: 0, x: 0, y: 0, width: 260, height: 240,
    content: { x: 0, y: 0, width: 260, height: Infinity }, sectionId: 'first', orientation: 'portrait',
    pageNumber: 1, pageNumberStart: 1, sectionPageIndex: 0, isParityBlank: false, maximumContentHeight: Infinity }
  const probe = new DocumentSectionFlow(source, { pageFrame: () => frame })
  assert.equal(probe.fullPageContentHeight, Infinity)
  const unbounded = new DocumentSectionFlow(source, { pageFrame: () => ({ ...frame, columnCount: 2, columnHeights: [Infinity, 100] }) })
  assert.deepEqual(unbounded.section.columns.map(column => column.height), [Infinity, 100])
  for (const height of [Infinity, NaN, -1]) {
    assert.throws(() => new DocumentSectionFlow(source, { pageFrame: () => ({ ...frame,
      content: { ...frame.content, height: 240 }, maximumContentHeight: 240,
      columnCount: 2, columnHeights: [height, 100] }) }), /栏高度/)
  }
})

test('unequal note prefixes and suffixes survive speculative next-column measurement and rollback', () => {
  const source = model(), ordinary = new DocumentSectionFlow(source), page = ordinary.page
  const frame = { ...page, columnCount: 2, columnGap: 20, columnTopOffsets: [20, 40], columnHeights: [200, 160],
    maximumColumnContentHeights: [220, 180], content: { ...page.content }, maximumContentHeight: page.content.height }
  const flow = new DocumentSectionFlow(source, { pageFrame: () => frame })
  assert.equal(flow.column.y, page.content.y + 20)
  assert.equal(flow.fullPageContentHeight, 220)
  const next = flow.nextParagraphFrame()
  assert.equal(next.column.y, page.content.y + 40); assert.equal(next.column.height, 160); assert.equal(next.fullContentHeight, 180)
  const saved = flow.checkpoint({ allPages: true }); flow.nextColumn(); saved.restore()
  assert.equal(flow.column.y, page.content.y + 20)
})

test('one inherited short note leaves its sibling body column fully available and publishes a column-width separator', () => {
  const source = model(), point = { blockId: 'right', offset: 1 }
  insertDocumentNote(source, { anchor: point, focus: point }, 'footnote', { noteId: 'right-note', content: story([paragraph('rn', 'Note')]) })
  setDocumentNoteSettings(source, 'footnote', { columnCount: 0, separator: story([paragraph('separator', 'S')]),
    continuationSeparator: story([paragraph('continuation', 'C')]), continuationNotice: story([]) })
  const before = structuredClone(source), result = layoutDocument(source, { measure: text => [...text].length * 6 })
  const page = result.pages[0], columns = page.sections[0].columns
  assert.equal(columns[0].height, page.content.height)
  assert.ok(columns[1].height < columns[0].height)
  const separator = result.noteDecorations.find(item => item.noteKind === 'footnote' && item.kind === 'separator')
  assert.equal(separator.x, columns[1].x); assert.equal(separator.width, columns[1].width)
  assert.deepEqual(source, before)
})

for (const position of ['pageBottom', 'beneathText']) test(`unequal inherited footnote bands reserve and position each body column (${position})`, () => {
  const source = model()
  for (const [blockId, noteId, count] of [['left', 'short', 1], ['right', 'long', 4]]) {
    const point = { blockId, offset: 1 }
    insertDocumentNote(source, { anchor: point, focus: point }, 'footnote', {
      noteId, content: story(Array.from({ length: count }, (_, index) => paragraph(noteId + index, 'Text ' + index))) })
  }
  setDocumentNoteSettings(source, 'footnote', { columnCount: 0, position, separator: story([paragraph('separator', 'S')]),
    continuationSeparator: story([paragraph('continuation', 'C')]), continuationNotice: story([]) })
  const before = structuredClone(source), result = layoutDocument(source, { measure: text => [...text].length * 6 })
  const page = result.pages[0], columns = page.sections[0].columns
  assert.ok(columns[0].height > columns[1].height)
  const content = id => result.auxiliaryContent.filter(item => item.host.kind === 'note' && item.host.noteId === id)
  for (const [id, column] of [['short', columns[0]], ['long', columns[1]]]) {
    const fragments = content(id); assert.equal(fragments.length, 1)
    assert.equal(fragments[0].x, column.x)
    assert.ok(column.y + column.usedHeight <= fragments[0].y + 1e-6)
    assert.ok(fragments[0].lines.every(line => line.x >= column.x - 1e-6 && line.x + line.width <= column.x + column.width + 1e-6))
  }
  assert.equal(result.noteDecorations.filter(item => item.noteKind === 'footnote' && item.kind === 'separator').length, 2)
  assert.ok(!result.diagnostics?.some(item => item.code === 'DOCUMENT_NOTE_LAYOUT_NOT_CONVERGED'))
  assert.deepEqual(source, before)
})

test('explicit note columns can differ from the body and retain source order with separate continuation separators', () => {
  const source = model(); source.sectionSetup = { columnCount: 1 }; source.blocks = [paragraph('body', 'R')]
  const blocks = Array.from({ length: 25 }, (_, index) => paragraph('note-' + index, 'Text ' + index)), point = { blockId: 'body', offset: 1 }
  insertDocumentNote(source, { anchor: point, focus: point }, 'footnote', { noteId: 'explicit', content: story(blocks) })
  setDocumentNoteSettings(source, 'footnote', { columnCount: 3, separator: story([paragraph('separator', 'S')]),
    continuationSeparator: story([paragraph('continuation', 'C')]), continuationNotice: story([paragraph('notice', 'N')]) })
  const before = structuredClone(source), result = layoutDocument(source, { measure: text => [...text].length * 6 })
  const fragments = result.auxiliaryContent.filter(item => item.host.kind === 'note' && item.host.noteId === 'explicit')
  const lines = fragments.flatMap(item => item.lines).filter(line => !line.repeatedHeader)
  assert.deepEqual(lines.map(line => line.target.blockId), source.footnotes.explicit.content.blocks.map(block => block.id))
  assert.ok(new Set(fragments.filter(item => item.page === 0).map(item => item.columns[0].index)).size > 1)
  const page = result.pages[0]
  assert.equal(page.sections[0].columns.length, 1)
  const separators = result.noteDecorations.filter(item => item.page === 0 && item.noteKind === 'footnote' && item.kind !== 'continuationNotice')
  assert.ok(separators.length > 1)
  assert.ok(separators.every(item => item.width < page.content.width / 2))
  assert.ok(separators.some(item => item.kind === 'continuationSeparator'))
  assert.deepEqual(source, before)
})

for (const position of ['pageBottom', 'beneathText']) test(`story-mode footnotes keep independent column bands and start new source notes without false continuation (${position})`, () => {
  const source = model()
  for (const [blockId, noteId, count] of [['left', 'story-short', 1], ['right', 'story-long', 4]]) {
    const point = { blockId, offset: 1 }
    insertDocumentNote(source, { anchor: point, focus: point }, 'footnote', {
      noteId, content: story(Array.from({ length: count }, (_, index) => paragraph(noteId + index, 'Text ' + index))) })
  }
  // A possible continuation cannot fit in one column. The real source stays
  // short, so neither note should manufacture that unused continuation story.
  setDocumentNoteSettings(source, 'footnote', { columnCount: 0, position, separator: story([paragraph('separator', 'S')]),
    continuationSeparator: story([paragraph('continuation', 'C')]),
    continuationNotice: story(Array.from({ length: 13 }, (_, index) => paragraph('long-notice-' + index, 'Notice'))) })
  const before = structuredClone(source), result = layoutDocument(source, { measure: text => [...text].length * 6 })
  const page = result.pages[0], columns = page.sections[0].columns
  assert.ok(result.diagnostics?.some(item => item.code === 'DOCUMENT_NOTE_DECORATION_PAGINATED'))
  assert.ok(columns[0].height > columns[1].height)
  assert.equal(result.noteDecorations.some(item => item.kind === 'continuationNotice'), false)
  const separators = result.noteDecorations.filter(item => item.kind === 'separator')
  assert.equal(separators.length, 2)
  assert.deepEqual(separators.map(item => item.sourceNoteId), ['story-short', 'story-long'])
  for (const [index, id] of ['story-short', 'story-long'].entries()) {
    const fragment = result.auxiliaryContent.find(item => item.host.kind === 'note' && item.host.noteId === id)
    assert.equal(fragment.x, columns[index].x)
    assert.equal(separators[index].width, columns[index].width)
    assert.ok(fragment.lines.every(line => line.clip.x === columns[index].x && line.clip.width === columns[index].width))
    assert.ok(columns[index].y + columns[index].usedHeight <= separators[index].y + 1e-6)
  }
  assert.deepEqual(source, before)
})

test('a section-end note separator starts below the floating table in its body column', () => {
  const source = model(), table = createTable(3, 1)
  table.columnWidths = [120]
  table.style = { layout: 'fixed', width: 120, cellMargin: { left: 0, right: 0, top: 0, bottom: 0 },
    positioning: { horizontal: { anchor: 'text', align: 'left' }, vertical: { anchor: 'margin', offset: 28 },
      distances: { top: 0, right: 0, bottom: 0, left: 0 }, allowOverlap: false } }
  for (const [index, row] of table.rows.entries()) row.cells[0].blocks = [paragraph(`table-row-${index}`, `Row ${index + 1}`)]
  source.blocks.push({ ...paragraph('floating-table', ''), type: 'table', runs: [], metadata: { table } },
    { ...paragraph('continuous', ''), type: 'sectionBreak', runs: [], sectionBreak: { type: 'continuous', setup: { columnCount: 1 } } },
    paragraph('later-section', 'Later section'))
  const footnoteReference = { blockId: 'left', offset: 1 }, endnoteReference = { blockId: 'right', offset: 1 }
  insertDocumentNote(source, { anchor: footnoteReference, focus: footnoteReference }, 'footnote', {
    noteId: 'left-footnote', content: story([paragraph('footnote-text', 'Footnote text')]) })
  insertDocumentNote(source, { anchor: endnoteReference, focus: endnoteReference }, 'endnote', {
    noteId: 'right-endnote', content: story([paragraph('endnote-text', 'Endnote text')]) })
  setDocumentNoteSettings(source, 'footnote', { position: 'pageBottom', columnCount: 0 })
  setDocumentNoteSettings(source, 'endnote', { position: 'sectEnd',
    separator: story([{ ...paragraph('endnote-rule', ''), type: 'divider', runs: [] }]) })
  const before = structuredClone(source), result = layoutDocument(source, { measure: text => [...text].length * 6 })
  const floating = result.tableFragments.find(item => item.tableId === 'floating-table')
  const divider = result.noteDecorations.find(item => item.noteKind === 'endnote' && item.kind === 'separator').dividers[0]
  const footnote = result.auxiliaryContent.find(item => item.host.kind === 'note' && item.host.noteId === 'left-footnote')
  const endnote = result.auxiliaryContent.find(item => item.host.kind === 'note' && item.host.noteId === 'right-endnote')
  assert.equal(floating.column, 1)
  assert.equal(divider.page, floating.page)
  assert.equal(divider.x, floating.x)
  assert.ok(divider.y >= floating.y + floating.height, 'the section-end divider intersects the previously positioned table')
  const endnoteBlock = source.endnotes['right-endnote'].content.blocks[0]
  assert.deepEqual(endnote.lines.map(line => [line.sectionId, line.column, line.target.blockId]), [['first', 1, endnoteBlock.id]])
  assert.equal(endnote.page, floating.page)
  assert.ok(endnote.y > divider.y)
  assert.equal(footnote.page, floating.page)
  assert.equal(footnote.lines[0].column, 0)
  const later = result.lines.find(line => line.target.blockId === 'later-section')
  assert.equal(later.sectionId, 'continuous')
  assert.ok(later.page > endnote.page || later.y >= endnote.y + endnote.height)
  assert.ok(!result.diagnostics?.some(item => item.code === 'DOCUMENT_NOTE_LAYOUT_NOT_CONVERGED'))
  assert.deepEqual(source, before)
})
