// Deferred source/object-flow, hit/history-boundary contracts. No test execution.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun, createTable } from '../src/features/document/model/document-model.ts'
import { setDocumentImageAtom } from '../src/features/document/images/document-image-atom.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { appendDocumentBlocks } from '../src/features/document/layout/document-block-layout.ts'
import { balanceDocumentSection } from '../src/features/document/layout/document-column-balance.ts'
import { sameColumnBalanceCoverage } from '../src/features/document/layout/document-column-balance-coverage.ts'
import { layoutDocument, caretRect, hitTestDocument } from '../src/features/document/layout/document-layout.ts'
import { positionDocumentImage, documentImageBox } from '../src/features/document/layout/document-image-layout.ts'
import { insertDocumentNote, updateDocumentNote } from '../src/features/document/notes/document-notes.ts'

const src = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/J5sAAAAASUVORK5CYII='
const measurer = { measure: text => [...text].length * 10 }
function paragraph(id, text = '') {
  const p = { ...createParagraph(text), id }
  Object.assign(p.style, { spaceBefore: 0, spaceAfter: 0, spacingRule: 'exact', lineHeight: 20, wordWrap: true, widowControl: false })
  return p
}
const image = (id, patch = {}) => ({ ...paragraph(id), type: 'image', runs: [], metadata: { image: { src, alt: id, width: 60, height: 40, wrappingStyle: 'inline', ...patch } } })
function fixture(content) {
  const model = createBlankDocument(); model.id = 'object-columns'
  model.page = { width: 360, height: 460, marginTop: 30, marginBottom: 30, marginLeft: 30, marginRight: 30 }
  model.sectionSetup = { columnProperties: [{ width: 80, paddingEnd: 20 }, { width: 200, paddingEnd: 0 }] }
  model.blocks = [...content, { ...paragraph('next'), type: 'sectionBreak', runs: [], sectionBreak: { type: 'continuous', setup: { columnCount: 1, columnGap: 0 } } }, paragraph('after', 'After'.repeat(12))]
  return model
}
const empty = flow => ({ width: 0, height: 0, pages: flow.pages, pageContent: [], lines: [], cells: [], images: [], dividers: [], columnSeparators: [], pageHeaderFooters: [], headings: [] })
function run(model, balance = true, flowOptions = {}, options = {}) {
  const flow = new DocumentSectionFlow(model, flowOptions), result = empty(flow)
  appendDocumentBlocks(model.blocks, flow, result, measurer, { ...options, balanceColumns: balance })
  return { flow, result }
}
const firstSection = result => result.pages[0].sections[0]
const firstContent = result => {
  const section = firstSection(result), belongs = item => item.page === 0 && item.sectionId === section.sectionId && item.sectionFragment === section.fragment
  return { lines: result.lines.filter(belongs), cells: result.cells.filter(belongs), images: result.images.filter(belongs), dividers: result.dividers.filter(belongs),
    tableFragments: result.tableFragments?.filter(belongs), containers: result.containers?.filter(belongs) }
}
const text = (result, id) => result.lines.filter(line => (line.target.cellBlockId ?? line.target.blockId) === id).flatMap(line => line.glyphs).map(glyph => glyph.text).join('')

test('a leading standalone image is replayed with its actual source owner and both unequal column widths', () => {
  const model = fixture([image('leading'), paragraph('body', 'A'.repeat(120))]), before = structuredClone(model)
  const original = run(model, false).result, balanced = run(model).result
  assert.ok(firstSection(balanced).usedHeight < firstSection(original).usedHeight)
  assert.equal(balanced.images.filter(image => image.blockId === 'leading').length, 1)
  assert.equal(text(balanced, 'body'), 'A'.repeat(120)); assert.ok(sameColumnBalanceCoverage(firstContent(original), firstContent(balanced)))
  assert.equal(balanced.pages[0].sections[1].y, firstSection(balanced).y + firstSection(balanced).usedHeight)
  assert.deepEqual(model, before)
})

test('a real inline bitmap remains a source atom with its original anchor when the paragraph is remeasured', () => {
  const p = paragraph('body'), atom = createRun(); setDocumentImageAtom(atom, 'inline', { src, alt: 'inline', width: 40, height: 30, wrappingStyle: 'inline' })
  p.runs = [createRun('A'.repeat(70)), atom, createRun('B'.repeat(70))]; p.style.spacingRule = 'atLeast'
  const model = fixture([p]), before = structuredClone(model), original = run(model, false).result, balanced = run(model).result
  const drawing = balanced.images.find(image => image.blockId === 'inline')
  assert.ok(firstSection(balanced).usedHeight < firstSection(original).usedHeight)
  assert.deepEqual(drawing.anchor, { target: { blockId: p.id }, startOffset: 70, endOffset: 71 })
  assert.equal(text(balanced, 'body'), 'A'.repeat(70) + '\uFFFC' + 'B'.repeat(70)); assert.deepEqual(model, before)
})

test('floating drawings and physical wrap fragments are actually reflowed rather than blocking the whole section', () => {
  const floating = image('floating', { width: 30, height: 80, wrappingStyle: 'wrapSquare', wrapSide: 'both', positionH: { relativeFrom: 1, posOffset: 24 } })
  const model = fixture([floating, paragraph('body', 'A'.repeat(120))]), original = run(model, false).result, balanced = run(model).result
  assert.ok(firstSection(balanced).usedHeight < firstSection(original).usedHeight)
  assert.equal(balanced.images.filter(image => image.blockId === 'floating').length, 1)
  assert.ok(balanced.lines.some(line => line.rowKey)); assert.equal(text(balanced, 'body'), 'A'.repeat(120))
  assert.ok(sameColumnBalanceCoverage(firstContent(original), firstContent(balanced)))
})

test('a moved floating image commits its real obstacle for the following continuous section', () => {
  const floating = image('floating', { width: 30, height: 160, wrappingStyle: 'wrapSquare', positionH: { relativeFrom: 1, posOffset: 24 } })
  const model = fixture([paragraph('prefix', 'A'.repeat(80)), floating, paragraph('tail', 'B'.repeat(16))])
  const original = run(model, false).result, { flow, result } = run(model), old = original.images.find(image => image.blockId === 'floating'), current = result.images.find(image => image.blockId === 'floating')
  assert.ok(current.x !== old.x || current.y !== old.y)
  const bands = flow.imageWrapBandsAt(current.y + 1, 20)
  assert.ok(bands.every(band => band.x + band.width <= current.x + 1e-6 || band.x >= current.x + current.width - 1e-6))
  assert.equal(text(result, 'tail'), 'B'.repeat(16)); assert.equal(text(result, 'after'), 'After'.repeat(12))
})

test('tables remeasure in their new starting column and keep every real cell, row and target', () => {
  const table = createTable(2, 1); table.rows[0].cells[0].blocks = [paragraph('cell-a', 'First cell')]; table.rows[1].cells[0].blocks = [paragraph('cell-b', 'Second cell')]
  const block = { ...paragraph('table'), type: 'table', runs: [], metadata: { table } }, model = fixture([paragraph('prefix', 'A'.repeat(80)), block, paragraph('tail', 'B'.repeat(40))])
  const original = run(model, false).result, balanced = run(model).result
  assert.ok(firstSection(balanced).usedHeight < firstSection(original).usedHeight)
  assert.equal(text(balanced, 'cell-a'), 'First cell'); assert.equal(text(balanced, 'cell-b'), 'Second cell')
  assert.deepEqual(new Set(balanced.cells.filter(cell => cell.tableId === 'table').map(cell => cell.cellId)), new Set(table.rows.map(row => row.cells[0].id)))
  assert.ok(sameColumnBalanceCoverage(firstContent(original), firstContent(balanced)))
})

test.each(['quote', 'code', 'columns'])('the complete %s object retains real child layout and decorations during section replay', kind => {
  const child = paragraph('child', 'Nested text'), block = { ...paragraph('host'), type: kind, runs: [] }
  if (kind === 'columns') block.columns = { version: 1, gap: 8, horizontalPadding: 0, minHeight: 40, layout: 'fixed', responsive: 'shrink', columns: [
    { id: 'left', widthRatio: 1, blocks: [child] }, { id: 'right', widthRatio: 1, blocks: [image('nested-image', { width: 20, height: 24 })] }] }
  else { block.children = [child, image('nested-image', { width: 20, height: 24 })]; if (kind === 'code') block.code = { language: 'plain', showLineNumbers: false, tabSize: 4, wrap: true } }
  const model = fixture([paragraph('prefix', 'A'.repeat(80)), block, paragraph('tail', 'B'.repeat(40))]), before = structuredClone(model)
  const original = run(model, false).result, balanced = run(model).result
  assert.ok(firstSection(balanced).usedHeight < firstSection(original).usedHeight)
  assert.equal(text(balanced, 'child'), 'Nested text'); assert.ok(balanced.containers.some(container => container.blockId === 'host' && container.kind === kind))
  assert.equal(balanced.images.filter(image => image.blockId === 'nested-image').length, 1)
  assert.ok(sameColumnBalanceCoverage(firstContent(original), firstContent(balanced))); assert.deepEqual(model, before)
})

test('divider source identities and current-width strokes are committed with the actual text', () => {
  const divider = { ...paragraph('divider'), type: 'divider', runs: [] }, model = fixture([paragraph('prefix', 'A'.repeat(80)), divider, paragraph('tail', 'B'.repeat(40))])
  const result = run(model).result, stroke = result.dividers.find(divider => divider.blockId === 'divider')
  assert.ok(stroke); assert.equal(stroke.width, firstSection(result).columns[stroke.column].width)
  assert.equal(text(result, 'prefix'), 'A'.repeat(80)); assert.equal(text(result, 'tail'), 'B'.repeat(40))
})

test('a final-page paragraph suffix does not leak its continuation offset into a following complete container', () => {
  const quote = { ...paragraph('quote'), type: 'quote', runs: [], children: [paragraph('child', 'Uncut child')] }
  const model = fixture([paragraph('body', 'A'.repeat(330)), quote]); model.page.height = 160
  const original = run(model, false).result, balanced = run(model).result, finalPage = original.lines.filter(line => line.target.blockId === 'body').at(-1).page
  assert.ok(finalPage > 0); assert.equal(text(balanced, 'child'), 'Uncut child'); assert.equal(text(balanced, 'body'), 'A'.repeat(330))
  assert.deepEqual(balanced.lines.filter(line => line.page < finalPage), original.lines.filter(line => line.page < finalPage))
  assert.ok(balanced.pages[finalPage].sections[0].usedHeight < original.pages[finalPage].sections[0].usedHeight)
})

test('a preceding section drawing stays anchored and continues to constrain current-section trials', () => {
  const floating = image('earlier-image', { width: 30, height: 160, wrappingStyle: 'wrapSquare' })
  const model = fixture([floating, { ...paragraph('middle'), type: 'sectionBreak', runs: [], sectionBreak: { type: 'continuous', setup: {
    columnProperties: [{ width: 100, paddingEnd: 20 }, { width: 180, paddingEnd: 0 }] } } }, paragraph('body', 'A'.repeat(120))])
  const original = run(model, false).result, balanced = run(model).result, retained = balanced.images.find(image => image.blockId === 'earlier-image')
  assert.deepEqual(retained, original.images.find(image => image.blockId === 'earlier-image'))
  for (const line of balanced.lines.filter(line => line.target.blockId === 'body')) for (const glyph of line.glyphs) {
    assert.ok(glyph.y + glyph.height <= retained.y + 1e-6 || glyph.y >= retained.y + retained.height - 1e-6
      || glyph.x + glyph.width <= retained.x + 1e-6 || glyph.x >= retained.x + retained.width - 1e-6)
  }
  const section = balanced.pages[0].sections.find(section => section.sectionId === 'middle'), previous = original.pages[0].sections.find(section => section.sectionId === 'middle')
  assert.ok(section.usedHeight < previous.usedHeight); assert.equal(text(balanced, 'body'), 'A'.repeat(120))
})

test.each(['images', 'cells', 'containers', 'dividers'])('an incomplete object replay missing %s cannot publish geometry or trial obstacles', omitted => {
  const table = createTable(1, 1); table.rows[0].cells[0].blocks = [paragraph('cell', 'Cell')]
  const content = [paragraph('prefix', 'A'.repeat(80)), image('picture'), { ...paragraph('table'), type: 'table', runs: [], metadata: { table } },
    { ...paragraph('quote'), type: 'quote', runs: [], children: [paragraph('inside', 'Inside')] }, { ...paragraph('divider'), type: 'divider', runs: [] }, paragraph('tail', 'B'.repeat(40))]
  const model = fixture(content); model.blocks = content
  const { flow, result } = run(model, false), before = structuredClone(result), oldCursor = flow.cursor
  assert.equal(balanceDocumentSection(result, flow, content, (request, trial) => {
    const candidate = empty(trial); appendDocumentBlocks(request.blocks, trial, candidate, measurer, { balanceColumns: false, continuation: request.continuation }); candidate[omitted] = []; return candidate
  }), false)
  assert.deepEqual(result, before); assert.equal(flow.cursor, oldCursor)
})

test('trial section capacity keeps the physical page/margin reference frame for floating anchors', () => {
  const model = fixture([paragraph('body', 'A')]), flow = new DocumentSectionFlow(model)
  flow.consume(100); flow.startSection('next', 'continuous'); flow.consume(20)
  const trial = flow.columnBalanceTrial(40), data = image('floating', { wrappingStyle: 'wrapSquare', positionV: { relativeFrom: 3, percent: 50 } }).metadata.image
  assert.deepEqual(trial.page.content, flow.page.content); assert.equal(trial.section.y, flow.section.y); assert.equal(trial.section.height, 40)
  const box = documentImageBox(data, flow.column.width, flow.fullPageContentHeight)
  assert.equal(positionDocumentImage(data, trial.page, trial.column, trial.cursor, box).y, positionDocumentImage(data, flow.page, flow.column, flow.cursor, box).y)
})

test('independent column-group flows inherit retained note-reference page floors', () => {
  const p = paragraph('reference', 'X'), reference = p.runs[0]; reference.metadata = { note: { type: 'footnote', noteId: 'n' } }
  const group = { ...paragraph('group'), type: 'columns', runs: [], columns: { version: 1, gap: 8, horizontalPadding: 0, minHeight: 20, layout: 'fixed', responsive: 'shrink', columns: [
    { id: 'left', widthRatio: 1, blocks: [p] }, { id: 'right', widthRatio: 1, blocks: [paragraph('right', 'Right')] }] } }
  const model = fixture([group]), result = run(model, false, { referencePageFloors: new Map([[reference.id, 1]]) },
    { textDisplay: { references: new Map([[reference.id, { noteKind: 'footnote', noteId: 'n', label: '1' }]]) } }).result
  assert.ok(result.lines.filter(line => line.target.blockId === 'reference').every(line => line.page >= 1))
})

test('full note pagination retains a real reference, body and caret when a standalone image participates in balancing', () => {
  const p = paragraph('body', 'A'.repeat(120)), model = fixture([p, image('picture')]), point = { blockId: p.id, offset: 40 }
  const note = insertDocumentNote(model, { anchor: point, focus: point }, 'footnote'); updateDocumentNote(model, 'footnote', note.note.id, 'Footnote body')
  const before = structuredClone(model), result = layoutDocument(model, measurer), caret = caretRect(result, point)
  assert.ok(caret); assert.equal(hitTestDocument(result, caret.x, caret.y + caret.height / 2).blockId, p.id)
  assert.ok(result.auxiliaryContent.some(content => content.host.kind === 'note' && content.host.noteId === note.note.id))
  assert.ok(!result.diagnostics?.some(item => item.code === 'DOCUMENT_NOTE_LAYOUT_NOT_CONVERGED')); assert.deepEqual(model, before)
})
