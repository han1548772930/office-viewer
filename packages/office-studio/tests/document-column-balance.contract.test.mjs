// Deferred source-replay balancing contracts. No product code executed this batch.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable } from '../src/features/document/model/document-model.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { appendDocumentBlocks } from '../src/features/document/layout/document-block-layout.ts'
import { balanceDocumentSection } from '../src/features/document/layout/document-column-balance.ts'
import { caretRect, hitTestDocument, layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { insertDocumentNote, updateDocumentNote } from '../src/features/document/notes/document-notes.ts'

const copy = value => JSON.parse(JSON.stringify(value))
const measurer = { measure: text => [...text].length * 10 }
function paragraph(id, text) {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true, widowControl: false })
  return block
}
function fixture(text = 'A'.repeat(120)) {
  const model = createBlankDocument(); model.id = 'column-balance'
  model.page = { width: 360, height: 460, marginTop: 30, marginBottom: 30, marginLeft: 30, marginRight: 30 }
  model.sectionSetup = { columnProperties: [{ width: 80, paddingEnd: 20 }, { width: 200, paddingEnd: 0 }] }
  model.blocks = [paragraph('body', text), { ...paragraph('next', ''), type: 'sectionBreak', runs: [], sectionBreak: { type: 'continuous', setup: { columnCount: 1, columnGap: 0 } } }, paragraph('after', 'After')]
  return model
}
function run(model, balanced = true, options = {}, flowOptions = {}) {
  const flow = new DocumentSectionFlow(model, flowOptions)
  const result = { width: 0, height: 0, pages: flow.pages, pageContent: [], lines: [], cells: [], images: [], dividers: [], columnSeparators: [], pageHeaderFooters: [], headings: [] }
  appendDocumentBlocks(model.blocks, flow, result, measurer, { ...options, balanceColumns: balanced })
  return { flow, result }
}
const bodyLines = result => result.lines.filter(line => line.target.blockId === 'body')
const glyphs = lines => lines.flatMap(line => line.glyphs.map(glyph => [glyph.offset, glyph.end, glyph.text]))

test('unequal final columns remeasure the source at each actual width and place the following section beneath their new maximum', () => {
  const model = fixture(), before = copy(model), original = run(model, false).result, balanced = run(model).result
  const section = balanced.pages[0].sections[0]
  assert.ok(section.usedHeight < original.pages[0].sections[0].usedHeight)
  assert.ok(section.usedHeight <= 120)
  assert.ok(bodyLines(balanced).some(line => line.column === 1 && line.end - line.start > 8))
  assert.ok(bodyLines(balanced).filter(line => line.column === 0).every(line => line.end - line.start <= 8))
  assert.deepEqual(glyphs(bodyLines(balanced)), glyphs(bodyLines(original)))
  assert.equal(balanced.pages[0].sections[1].y, section.y + section.usedHeight)
  assert.deepEqual(model, before)
})

test('the final-page suffix retains UTF-16 offsets, continuation indent and every earlier physical page', () => {
  const model = fixture('A'.repeat(330)); model.page.height = 160; model.blocks[0].style.indentFirstLine = 20
  const original = run(model, false).result, balanced = run(model).result, last = bodyLines(original).at(-1).page
  assert.ok(last > 0)
  assert.deepEqual(bodyLines(balanced).filter(line => line.page < last), bodyLines(original).filter(line => line.page < last))
  assert.equal(bodyLines(balanced).find(line => line.page === last).start, bodyLines(original).find(line => line.page === last).start)
  assert.deepEqual(glyphs(bodyLines(balanced)), glyphs(bodyLines(original)))
  for (const line of bodyLines(balanced).filter(line => line.page === last)) assert.equal(line.x, balanced.pages[last].sections[0].columns[line.column].x)
})

test('keeps and widow control run through the ordinary pagination engine rather than being broken by line redistribution', () => {
  const model = fixture('A'.repeat(28)), following = paragraph('kept-next', 'B'.repeat(28))
  model.blocks[0].style.keepNext = true; following.style.keepLines = true; following.style.widowControl = true
  model.blocks.splice(1, 0, following)
  const result = run(model).result, first = result.lines.filter(line => line.target.blockId === 'body'), second = result.lines.filter(line => line.target.blockId === 'kept-next')
  assert.equal(first.at(-1).page, second[0].page); assert.equal(first.at(-1).column, second[0].column)
  assert.equal(new Set(second.map(line => `${line.page}:${line.column}`)).size, 1)
  assert.equal(glyphs(first).map(glyph => glyph[2]).join(''), 'A'.repeat(28))
})

test('unchanged geometry and physical next-page section starts retain ordinary column flow', () => {
  for (const sameGeometry of [true, false]) {
    const model = fixture()
    if (sameGeometry) model.blocks[1].sectionBreak.setup = copy(model.sectionSetup)
    else model.blocks[1].sectionBreak.type = 'nextPage'
    assert.deepEqual(run(model).result, run(model, false).result)
  }
})

test('explicit column breaks and pageBreakBefore remain hard boundaries and cannot be removed by balancing', () => {
  const explicit = fixture(); explicit.blocks.splice(1, 0, { ...paragraph('column-break', ''), type: 'columnBreak', runs: [] }, paragraph('after-break', 'B'.repeat(20)))
  assert.deepEqual(run(explicit).result, run(explicit, false).result)
  const physical = fixture(); const next = paragraph('new-page', 'B'.repeat(20)); next.style.pageBreakBefore = true; physical.blocks.splice(1, 0, next)
  const before = run(physical, false).result, after = run(physical).result
  assert.deepEqual(bodyLines(after), bodyLines(before)); assert.equal(after.lines.find(line => line.target.blockId === 'new-page').page, before.lines.find(line => line.target.blockId === 'new-page').page)
})

test('complete table and decorated host sources participate in real reflow while retaining their cells and container identities', () => {
  const model = fixture(), table = createTable(1, 1)
  table.rows[0].cells[0].blocks = [paragraph('cell-p', 'Table content')]
  model.blocks.splice(1, 0, { ...paragraph('table', ''), type: 'table', runs: [], metadata: { table } })
  const tableResult = run(model).result, tableOriginal = run(model, false).result
  assert.ok(tableResult.pages[0].sections[0].usedHeight < tableOriginal.pages[0].sections[0].usedHeight)
  assert.equal(tableResult.lines.filter(line => line.target.cellBlockId === 'cell-p').flatMap(line => line.glyphs).map(glyph => glyph.text).join(''), 'Table content')
  assert.ok(tableResult.cells.some(cell => cell.tableId === 'table'))
  const decorated = fixture(); decorated.blocks[0] = { ...paragraph('quote', ''), type: 'quote', runs: [], children: [paragraph('quote-p', 'Q'.repeat(120))] }
  const quoteResult = run(decorated).result
  assert.ok(quoteResult.containers.some(container => container.blockId === 'quote'))
  assert.equal(quoteResult.lines.filter(line => line.target.blockId === 'quote-p').flatMap(line => line.glyphs).map(glyph => glyph.text).join(''), 'Q'.repeat(120))
})

test('a trial cannot create physical pages, invoke endnote callbacks or mutate the persistent source', () => {
  const model = fixture(), before = copy(model); let calls = 0
  run(model, true, { beforeSectionBreak: () => calls++ })
  assert.equal(calls, 1); assert.deepEqual(model, before)
  const { flow, result } = run({ ...model, blocks: [model.blocks[0]] }, false), original = structuredClone(result), location = copy(flow.location)
  assert.throws(() => balanceDocumentSection(result, flow, [model.blocks[0]], () => { throw new Error('Measurement failure') }), /Measurement failure/)
  assert.deepEqual(result, original); assert.deepEqual(flow.location, location)
})

test('reserved footnote space and retained reference-page floors are preserved by every source replay', () => {
  const model = fixture('A'.repeat(170)), reference = model.blocks[0].runs[0]
  reference.metadata = { note: { type: 'footnote', noteId: 'fn' } }
  const options = { reservedPageBottom: new Map([[0, 80], [1, 60]]), referencePageFloors: new Map([[reference.id, 1]]) }
  const result = run(model, true, { textDisplay: { references: new Map([[reference.id, { noteKind: 'footnote', noteId: 'fn', label: '1' }]]) } }, options).result
  assert.ok(bodyLines(result).every(line => line.page >= 1))
  for (const line of bodyLines(result)) {
    const page = result.pages[line.page], reserved = options.reservedPageBottom.get(line.page) ?? 0
    assert.ok(line.y + line.height <= page.content.y + page.content.height - reserved + 1e-6)
  }
})

test('full note layout keeps displayed references, note bodies and convergence after unequal balancing', () => {
  const model = fixture(), caret = { blockId: 'body', offset: 90 }
  const note = insertDocumentNote(model, { anchor: caret, focus: caret }, 'footnote'); updateDocumentNote(model, 'footnote', note.note.id, 'Footnote text')
  const before = copy(model), result = layoutDocument(model, measurer)
  const reference = result.lines.flatMap(line => line.glyphs.map(glyph => ({ glyph, page: line.page }))).find(item => item.glyph.note?.noteId === note.note.id)
  assert.ok(reference)
  assert.ok(result.auxiliaryContent.some(content => content.host.kind === 'note' && content.host.noteId === note.note.id && content.page >= reference.page))
  assert.ok(!result.diagnostics?.some(item => item.code === 'DOCUMENT_NOTE_LAYOUT_NOT_CONVERGED'))
  assert.deepEqual(model, before)
})

test('section-end endnotes begin below the balanced body and keep the following continuous section after their real content', () => {
  const model = fixture(), caret = { blockId: 'body', offset: 90 }
  model.noteSettings = { endnote: { position: 'sectEnd' } }
  const inserted = insertDocumentNote(model, { anchor: caret, focus: caret }, 'endnote')
  updateDocumentNote(model, 'endnote', inserted.note.id, 'Endnote body')
  const before = copy(model), result = layoutDocument(model, measurer)
  const note = result.auxiliaryContent.filter(content => content.host.kind === 'note' && content.host.noteId === inserted.note.id)
  assert.ok(note.length > 0)
  const last = note.at(-1), following = result.lines.find(line => line.target.blockId === 'after')
  assert.ok(following.page > last.page || following.page === last.page && following.y >= last.y + last.height - 1e-6)
  assert.deepEqual(model, before)
})

test('balanced Canvas caret and hit testing retain the same logical address for emoji and composition-compatible text', () => {
  const model = fixture(('中文😀AB').repeat(20)), result = layoutDocument(model, measurer), target = { blockId: 'body', offset: 18 }
  const rect = caretRect(result, target); assert.ok(rect)
  const hit = hitTestDocument(result, rect.x, rect.y + rect.height / 2)
  assert.equal(hit.blockId, target.blockId); assert.equal(hit.offset, target.offset)
})

test('hard line boundaries, empty paragraphs and leading list markers preserve source coverage during source replay', () => {
  const model = fixture('Alpha\n\nBeta 😀\n' + '中'.repeat(70)), empty = paragraph('empty', '')
  model.blocks[0].type = 'numbered'; model.blocks.splice(1, 0, empty)
  const original = run(model, false).result, balanced = run(model).result
  assert.deepEqual(glyphs(bodyLines(balanced)), glyphs(bodyLines(original)))
  assert.equal(balanced.lines.filter(line => line.target.blockId === 'body' && line.marker).length, 1)
  assert.equal(balanced.lines.filter(line => line.target.blockId === 'empty').length, 1)
  assert.equal(bodyLines(balanced).at(-1).end, model.blocks[0].runs[0].text.length)
})

test('a replay that omits current source coverage cannot replace any of the real layout arrays', () => {
  const model = fixture(), { flow, result } = run({ ...model, blocks: [model.blocks[0]] }, false), before = structuredClone(result)
  const changed = balanceDocumentSection(result, flow, [model.blocks[0]], (_request, trial) => ({
    width: 0, height: 0, pages: trial.pages, pageContent: [], lines: [], cells: [], images: [], dividers: [], columnSeparators: [], pageHeaderFooters: [], headings: [],
  }))
  assert.equal(changed, false); assert.deepEqual(result, before)
})
