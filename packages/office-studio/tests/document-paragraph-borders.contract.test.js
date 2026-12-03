import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

// DOC-02 drafts: execution remains deferred to the unified validation phase.
let server, domain, modelUtils, layout, scene, borderLayout, borderModel, codec, sections, tables, tableReflow, OfficeStudio, FDocument
const studios = new Set(), copy = value => structuredClone(value), measurer = { measure: text => text.length * 8 }
beforeAll(async () => {
  server = await createServer({ configFile: process.cwd() + '/vite.config.ts', root: process.cwd(), cacheDir: 'node_modules/.vite/document-paragraph-borders', optimizeDeps: { noDiscovery: true },
    server: { middlewareMode: true, hmr: false, ws: false, watch: null }, appType: 'custom', logLevel: 'error' })
  ;[domain, modelUtils, layout, scene, borderLayout, borderModel, codec, sections, tables, tableReflow] = await Promise.all([
    'domain/model', 'features/document/model/document-model', 'features/document/layout/document-layout',
    'features/document/rendering/document-scene', 'features/document/layout/document-paragraph-border',
    'features/document/model/document-horizontal-line', 'api/document-body-codec',
    'features/document/services/section-header-footer', 'features/document/layout/document-table-measurement',
    'features/document/layout/document-table-reflow',
  ].map(path => server.ssrLoadModule('/packages/office-studio/src/' + path + '.ts')))
  ;({ OfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio.ts'))
  ;({ FDocument } = await server.ssrLoadModule('/packages/office-studio/src/api/facade.ts'))
})
afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear() })
afterAll(async () => { await server?.close() })

const colors = { top: '#a13579', left: '#317951', bottom: '#7913a5', right: '#1357a9', between: '#a95713' }
const border = (side, patch = {}) => ({ width: 0.5, padding: 4, color: { rgb: colors[side] }, dashStyle: 1, ...patch })
const edges = (patch = {}) => Object.fromEntries(['top', 'left', 'bottom', 'right', 'between'].map(side => ['border' + side[0].toUpperCase() + side.slice(1), border(side, patch)]))
function paragraph(id, text = id, style = edges()) {
  const block = { ...modelUtils.createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 24, spacingRule: 'exact' })
  block.metadata.univerBodyParagraphSource = { version: 1, paragraph: { paragraphId: id, paragraphStyle: copy(style) } }
  return block
}
function model(blocks, page = {}) {
  return { ...domain.createBlankDocument(), id: 'paragraph-border-contract', blocks,
    page: { width: 360, height: 400, marginTop: 30, marginBottom: 30, marginLeft: 30, marginRight: 30, ...page } }
}
const rules = (result, side, id) => result.dividers.filter(item => item.paragraphBorderSide === side && (!id || item.blockId === id))
const point = id => ({ anchor: { blockId: id, offset: 0 }, focus: { blockId: id, offset: 0 } })
const render = (value, result, printing = false, zoom = 100) => scene.sceneFromDocument(value, result,
  { width: 1400, height: result.height + 100, scrollLeft: 0.25, scrollTop: 0.75, zoom },
  { printing, selection: point(value.blocks[0].id), focused: false, caretVisible: false, composing: false, images: new Map() })
function tableBlock(id, groups) {
  const table = modelUtils.createTable(1, groups.length)
  table.columnWidths = groups.map(() => 140)
  table.style = { layout: 'fixed', cellMargin: { top: 16, right: 16, bottom: 16, left: 16 } }
  for (const [index, blocks] of groups.entries()) table.rows[0].cells[index].blocks = blocks
  return { ...modelUtils.createParagraph(''), id, type: 'table', runs: [], metadata: { table } }
}

test('matching paragraphs draw one outer frame, one between per boundary and continuous sides across author spacing', () => {
  const blocks = [paragraph('a'), paragraph('b'), paragraph('c')]
  for (const block of blocks) Object.assign(block.style, { spaceBefore: 7, spaceAfter: 11 })
  const value = model(blocks), before = copy(value), result = layout.layoutDocument(value, measurer)
  assert.deepEqual(rules(result, 'top').map(rule => rule.blockId), ['a'])
  assert.deepEqual(rules(result, 'between').map(rule => rule.blockId), ['a', 'b'])
  assert.deepEqual(rules(result, 'bottom').map(rule => rule.blockId), ['c'])
  for (const side of ['left', 'right']) {
    const ink = rules(result, side)
    assert.deepEqual(ink.map(rule => rule.blockId), ['a', 'b', 'c'])
    assert.equal(ink[0].y + ink[0].height, ink[1].y)
    assert.equal(ink[1].y + ink[1].height, ink[2].y)
    assert.ok(ink.every(rule => rule.vertical && rule.width === 0.5))
  }
  assert.deepEqual(value, before)
})

test('a matching set without between keeps an open interior and does not duplicate either paragraph horizontal edge', () => {
  const style = edges(); delete style.borderBetween
  const value = model([paragraph('a', 'First', style), paragraph('b', 'Second', style)]), result = layout.layoutDocument(value, measurer)
  assert.equal(rules(result, 'top').length, 1); assert.equal(rules(result, 'bottom').length, 1)
  assert.equal(rules(result, 'between').length, 0)
  assert.equal(rules(result, 'left')[0].y + rules(result, 'left')[0].height, rules(result, 'left')[1].y)
})

test('all five fields, theme identity, native style, dash, width and padding bound paragraph groups', () => {
  for (const [field, patch] of [['borderTop', { width: 0 }], ['borderLeft', { color: { rgb: colors.left, th: 3 } }],
    ['borderBottom', { style: 'double' }], ['borderRight', { dashStyle: 3 }], ['borderBetween', { padding: 9 }]]) {
    const first = paragraph('a'), second = paragraph('b')
    Object.assign(second.metadata.univerBodyParagraphSource.paragraph.paragraphStyle[field], patch)
    assert.equal(borderModel.documentHasSameParagraphBorders(first, second), false)
    const result = layout.layoutDocument(model([first, second]), measurer)
    assert.equal(rules(result, 'between').length, 0)
    assert.equal(rules(result, 'bottom', 'a').length, 1)
    assert.equal(rules(result, 'top', 'b').length, field === 'borderTop' ? 0 : 1)
  }
  const first = paragraph('a'), second = paragraph('b')
  second.metadata.univerBodyParagraphSource.paragraph.paragraphStyle.borderLeft = null
  assert.equal(borderModel.documentHasSameParagraphBorders(first, second), false)
  assert.equal(rules(layout.layoutDocument(model([first, second]), measurer), 'left', 'b').length, 0)
  const child = paragraph('quote-child'), generated = child.metadata.univerBodyParagraphSource.paragraph.paragraphStyle.borderLeft
  child.metadata.documentQuoteBorderSource = { version: 1, quoteId: 'quote', generated: copy(generated) }
  assert.equal(borderModel.documentParagraphBorderForField(child, 'borderLeft'), undefined,
    'the existing quote container paints its verified generated rail exactly once')
  const quote = { ...modelUtils.createParagraph(''), id: 'quote', type: 'quote', runs: [], children: [child] }
  assert.equal(rules(layout.layoutDocument(model([quote]), measurer), 'left', child.id).length, 0)
  generated.width = 3
  assert.equal(borderModel.documentParagraphBorderForField(child, 'borderLeft').width, 3,
    'an explicit author change detaches the generated rail suppression')
  assert.equal(rules(layout.layoutDocument(model([quote]), measurer), 'left', child.id)[0].width, 3)
})

test('public theme indices and bare RGB paint the fixed Office colors while body reopening retains author color identity', () => {
  const palette = ['#000000', '#FFFFFF', '#44546A', '#E7E6E6', '#4472C4', '#ED7D31', '#A5A5A5', '#70AD47', '#5B9BD5', '#70AD47', '#0563C1', '#954F72']
  for (const [index, expected] of palette.entries()) {
    const value = model([paragraph('a', 'Theme author', edges({ color: { th: index } }))]), result = layout.layoutDocument(value, measurer)
    assert.ok(result.dividers.every(rule => rule.color === expected))
    assert.equal(borderModel.documentParagraphBorderColor({ rgb: expected.slice(1) }), expected)
    const body = { dataStream: '\r\n', paragraphs: [{ startIndex: 0, paragraphId: 'line', paragraphStyle: { borderBottom: border('bottom', { color: { th: index } }) } }],
      sectionBreaks: [{ startIndex: 1, sectionId: 'first' }] }
    const decoded = codec.decodeDocumentBody(body), block = decoded.content.blocks[0]
    assert.equal(block.type, 'divider'); assert.equal(borderModel.documentHorizontalLineBorder(block).color, expected)
    const written = codec.encodeDocumentBody(decoded.content)
    assert.deepEqual(written.body.paragraphs[0].paragraphStyle.borderBottom.color, { th: index })
  }
  assert.equal(borderModel.documentParagraphBorderColor({ rgb: '#AuTo' }), 'auto')
})

test('body, each table cell and each story own independent groups even when all border definitions match', () => {
  const table = tableBlock('table', [[paragraph('c1'), paragraph('c2')], [paragraph('d1'), paragraph('d2')]])
  const value = model([paragraph('a'), paragraph('b'), table], { height: 700, marginTop: 160 })
  value.sectionHeaderFooters = { first: { ...sections.EMPTY_SECTION_HEADER_FOOTER, header: 'Header',
    storyContent: { header: { blocks: [paragraph('h1'), paragraph('h2')], runs: [], paragraphs: [] } } } }
  const result = layout.layoutDocument(value, measurer)
  assert.deepEqual(rules(result, 'top').map(rule => rule.blockId).sort(), ['a', 'c1', 'd1'])
  assert.deepEqual(rules(result, 'bottom').map(rule => rule.blockId).sort(), ['b', 'c2', 'd2'])
  const header = result.auxiliaryContent.find(content => content.host.kind === 'story' && content.host.story === 'header')
  assert.ok(header)
  assert.deepEqual(rules(header, 'top').map(rule => rule.blockId), ['h1'])
  assert.deepEqual(rules(header, 'between').map(rule => rule.blockId), ['h1'])
  assert.deepEqual(rules(header, 'bottom').map(rule => rule.blockId), ['h2'])
  for (const rule of result.dividers.filter(rule => rule.vertical && ['c1', 'c2', 'd1', 'd2'].includes(rule.blockId))) {
    const cell = result.cells.find(cell => rule.clip?.x === cell.x && rule.clip?.width === cell.width)
    assert.ok(cell, 'paragraph rules clip to the actual cell, rather than the narrower text content box')
    assert.ok(rule.x - rule.width / 2 >= rule.clip.x && rule.x + rule.width / 2 <= rule.clip.x + rule.clip.width)
  }
  const headerSide = rules(header, 'left')[0]
  assert.ok(headerSide.x - headerSide.width / 2 >= headerSide.clip.x)
})

test('explicit structural breaks close a border group while an automatic page boundary preserves it', () => {
  for (const type of ['pageBreak', 'columnBreak', 'sectionBreak']) {
    const token = { ...modelUtils.createParagraph(''), id: 'break', type, runs: [], ...(type === 'sectionBreak' ? { sectionBreak: { type: 'nextPage' } } : {}) }
    const result = layout.layoutDocument(model([paragraph('a'), token, paragraph('b')]), measurer)
    assert.deepEqual(rules(result, 'top').map(rule => rule.blockId), ['a', 'b'])
    assert.deepEqual(rules(result, 'bottom').map(rule => rule.blockId), ['a', 'b'])
    assert.equal(rules(result, 'between').length, 0)
  }
  const first = paragraph('a', Array.from({ length: 7 }, (_, index) => 'Line ' + index).join('\n')), last = paragraph('b')
  const result = layout.layoutDocument(model([first, last], { height: 160 }), measurer)
  assert.ok(result.pages.length >= 2)
  assert.deepEqual(rules(result, 'top').map(rule => rule.blockId), ['a'])
  assert.deepEqual(rules(result, 'between').map(rule => rule.blockId), ['a'])
  assert.deepEqual(rules(result, 'bottom').map(rule => rule.blockId), ['b'])
})

test('empty paragraphs with side or top borders stay editable paragraphs through public body reopening', () => {
  const decoded = codec.decodeDocumentBody({ dataStream: '\rTail\r\n', paragraphs: [
    { startIndex: 0, paragraphId: 'empty', paragraphStyle: edges() }, { startIndex: 5, paragraphId: 'tail' },
  ], sectionBreaks: [{ startIndex: 6, sectionId: 'first' }] })
  const value = model(decoded.content.blocks), result = layout.layoutDocument(value, measurer)
  assert.equal(value.blocks[0].type, 'paragraph')
  assert.equal(result.lines.find(line => line.target.blockId === 'empty').start, 0)
  for (const side of ['top', 'left', 'bottom', 'right']) assert.equal(rules(result, side, 'empty').length, 1)
})

test('all four sides paint original subpixel widths and ordered native compound bands at fractional zoom', () => {
  for (const [style, widths] of [['double', [0.5, 0.5]], ['triple', [0.5, 0.5, 0.5]], ['thickThinSmallGap', [0.125, 0.5]],
    ['thinThickThinSmallGap', [0.125, 0.5, 0.125]]]) {
    const value = model([paragraph('a', 'Native compound', edges({ style }))]), result = layout.layoutDocument(value, measurer)
    for (const side of ['top', 'left', 'bottom', 'right']) {
      const ink = rules(result, side)
      assert.deepEqual(ink.map(rule => rule.vertical ? rule.width : rule.height), widths)
      assert.ok(ink.every((rule, index) => !index || (rule.vertical ? rule.x : rule.y) > (ink[index - 1].vertical ? ink[index - 1].x : ink[index - 1].y)))
    }
    const commands = render(value, result, false, 75).commands.filter(command => command.kind === 'line' && Object.values(colors).includes(command.color))
    assert.deepEqual(commands.filter(command => command.color === colors.left).map(command => command.width), widths.map(width => width * 0.75))
    assert.ok(commands.every(command => !command.pixelSnap))
    assert.ok(commands.some(command => command.x1 === command.x2 && command.y2 > command.y1))
  }
})

test('the horizontal frame ignores positive first-line indent and includes a hanging indent', () => {
  for (const [first, hanging, expected] of [[48, 0, 20], [0, 12, 8]]) {
    const block = paragraph('a'); Object.assign(block.style, { indentStart: 20, indentEnd: 13, indentFirstLine: first, hanging })
    const value = model([block]), result = layout.layoutDocument(value, measurer), page = result.pages[0]
    const left = rules(result, 'left')[0], right = rules(result, 'right')[0]
    assert.equal(left.x, page.content.x + expected - 4 - 2 - 0.25)
    assert.equal(right.x, page.content.x + page.content.width - 13 + 4 + 2 + 0.25)
    assert.equal(rules(result, 'top')[0].x, left.x)
    assert.equal(rules(result, 'top')[0].width, right.x - left.x)
  }
})

test('a long paragraph keeps its original top and final bottom with both sides on every physical continuation page', () => {
  const block = paragraph('a', Array.from({ length: 18 }, (_, index) => 'Source ' + index).join('\n'))
  const value = model([block], { height: 160 }), result = layout.layoutDocument(value, measurer)
  assert.ok(result.pages.length >= 4)
  assert.equal(rules(result, 'top').length, 1); assert.equal(rules(result, 'top')[0].page, 0)
  assert.equal(rules(result, 'bottom').length, 1); assert.equal(rules(result, 'bottom')[0].page, result.pages.length - 1)
  for (const page of result.pages) for (const side of ['left', 'right']) {
    const ink = rules(result, side).filter(rule => rule.page === page.index)
    assert.ok(ink.length > 0)
    assert.ok(ink.every(rule => rule.y >= page.content.y && rule.y + rule.height <= page.content.y + page.content.height))
  }
  assert.equal(result.lines.map(line => line.glyphs.map(glyph => glyph.text).join('')).join('').replaceAll('\n', ''), modelUtils.runText(block.runs).replaceAll('\n', ''))
})

test('split table rows retain every vertical strip, one group top, one between and the final bottom', () => {
  const first = paragraph('c1', Array.from({ length: 14 }, (_, index) => 'Cell ' + index).join('\n')), last = paragraph('c2')
  const value = model([tableBlock('table', [[first, last]])], { height: 160 }), result = layout.layoutDocument(value, measurer)
  assert.ok(result.pages.length >= 3)
  assert.equal(rules(result, 'top').length, 1); assert.equal(rules(result, 'between').length, 1); assert.equal(rules(result, 'bottom').length, 1)
  for (const page of result.pages.filter(page => result.lines.some(line => line.page === page.index))) {
    for (const side of ['left', 'right']) assert.ok(rules(result, side).some(rule => rule.page === page.index && rule.height > 0))
  }
  assert.ok(result.dividers.every(rule => !rule.vertical || rule.width === 0.5))
})

test('inserting a table page gap stretches vertical paths while preserving horizontal author stroke thickness', () => {
  const block = tableBlock('table', [[paragraph('c', 'One\nTwo\nThree')]])
  const value = tables.measureDocumentTable(block, 300, new Map(), measurer), before = copy(value)
  const at = value.lines[1].y, delta = 40
  tables.insertDocumentTablePageGap(value, at, delta)
  for (const [index, rule] of value.dividers.entries()) {
    const original = before.dividers[index]
    assert.equal(rule.vertical ? rule.width : rule.height, original.vertical ? original.width : original.height)
  }
  assert.equal(value.height, before.height + delta)
  assert.equal(value.lines[1].y, before.lines[1].y + delta)
})

test('a table cut inside paragraph clearance retains only that inset and leaves future siblings unstarted', () => {
  const children = [paragraph('c1'), paragraph('c2'), paragraph('c3')]
  children[1].style.spaceBefore = 9
  const block = tableBlock('table', [children]), measured = tables.measureDocumentTable(block, 300, new Map(), measurer)
  const first = measured.lines.find(line => line.target.cellBlockId === 'c2'), offset = first.y - 2
  const continuation = tableReflow.documentTableSourceContinuation(block, measured, offset)
  assert.equal(continuation.content.complete.has('c1'), true)
  assert.deepEqual(continuation.content.paragraphs.get('c2'), { offset: 0, lineIndex: 0, borderLeading: 2, borderTop: false })
  assert.equal(continuation.content.paragraphs.has('c3'), false)
  assert.equal(continuation.content.started.has('c3'), false)
  const resumed = tables.measureDocumentTable(block, 280, new Map(), measurer, 0, Number.POSITIVE_INFINITY, undefined, undefined, continuation)
  const line = resumed.lines.find(line => line.target.cellBlockId === 'c2')
  assert.equal(line.y, 2); assert.equal(line.paragraphBorderContinuationOffset, 2)
  assert.equal(rules(resumed, 'top', 'c2').length, 0)
  const opening = measured.lines.find(line => line.target.cellBlockId === 'c1')
  for (const [remaining, hasTop] of [[4.5, true], [1, false], [0, false]]) {
    const cut = tableReflow.documentTableSourceContinuation(block, measured, opening.y - remaining)
    assert.equal(cut.content.paragraphs.get('c1').borderTop, hasTop)
    const suffix = tables.measureDocumentTable(block, 280, new Map(), measurer, 0, Number.POSITIVE_INFINITY, undefined, undefined, cut)
    assert.equal(rules(suffix, 'top', 'c1').length, hasTop ? 1 : 0)
    assert.equal(suffix.lines.find(line => line.target.cellBlockId === 'c1').y, remaining)
  }
})

test('modern borders raise small paragraph spacing without adding a traditional inset or changing author values', () => {
  const blocks = [paragraph('a'), paragraph('b', 'Next', {})], value = model(blocks)
  value.metadata = { ...value.metadata, documentFlavor: 2, documentFlavorContract: 'univer' }
  const before = copy(value), result = layout.layoutDocument(value, measurer), first = result.lines.find(line => line.target.blockId === 'a')
  const plan = borderLayout.documentParagraphBorderPlan(blocks, 0, false)
  assert.equal(plan.leading, 0); assert.equal(plan.trailing, 0)
  assert.equal(plan.spaceBefore, 4.25); assert.equal(plan.spaceAfter, 4.25)
  assert.equal(first.y - result.pages[0].content.y, 4.25)
  assert.equal(rules(result, 'top')[0].y, first.y - 4)
  assert.deepEqual(value, before)
})

test('zero-height drawing anchors are ignored and two wrap fragments share one physical pair of side borders', () => {
  const block = paragraph('a', 'AB'), value = model([block]), result = layout.layoutDocument(value, measurer), original = result.lines[0]
  const fragments = [{ ...original, height: 0 }, { ...original, rowKey: 'wrap', start: 0, end: 1 },
    { ...original, rowKey: 'wrap', start: 1, end: 2, fragmentIndex: 1 }]
  const dividers = []
  borderLayout.appendDocumentParagraphBorders(block, borderLayout.documentParagraphBorderPlan([block], 0), fragments, dividers)
  assert.deepEqual(dividers.map(rule => rule.paragraphBorderSide).sort(), ['bottom', 'left', 'right', 'top'])
  assert.ok(dividers.filter(rule => rule.vertical).every(rule => rule.height > 0))
})

test('the print scene retains the same fractional author paths and widths as the editor at the same viewport', () => {
  const value = model([paragraph('a'), paragraph('b')]), result = layout.layoutDocument(value, measurer)
  const ink = printing => render(value, result, printing, 75).commands.filter(command => command.kind === 'line' && Object.values(colors).includes(command.color))
  assert.deepEqual(ink(true), ink(false))
  assert.ok(ink(true).some(command => command.x1 === command.x2)); assert.ok(ink(true).some(command => command.y1 === command.y2))
})

test('text edits, one undo/redo and public snapshot reopening preserve the complete border group and author data', () => {
  const value = model([paragraph('a', 'First'), paragraph('b', 'Second')]), studio = new OfficeStudio({ document: value, currentUserId: 'editor' })
  studios.add(studio); studio.activateDocument(value.id)
  const document = new FDocument(studio, value.id), before = copy(document.getBody()), selection = point('b')
  assert.equal(document.executeCommand({ id: 'doc.command.insert-text', text: 'X' }, selection).changed, true)
  assert.equal(studio.editor.history.units[value.id].undo.length, 1)
  assert.equal(modelUtils.runText(document.getModel().blocks[1].runs), 'XSecond')
  assert.equal(document.undo(), true); assert.deepEqual(document.getBody(), before); assert.equal(document.redo(), true)
  const publicBody = document.getBody(), decoded = codec.decodeDocumentBody(publicBody), reopened = model(decoded.content.blocks)
  for (const paragraph of publicBody.paragraphs) for (const field of borderModel.DOCUMENT_PARAGRAPH_BORDER_FIELDS) assert.deepEqual(paragraph.paragraphStyle[field], edges()[field])
  const result = layout.layoutDocument(reopened, measurer)
  assert.deepEqual(rules(result, 'top').map(rule => rule.blockId), ['a'])
  assert.deepEqual(rules(result, 'between').map(rule => rule.blockId), ['a'])
  assert.deepEqual(rules(result, 'bottom').map(rule => rule.blockId), ['b'])
  assert.equal(modelUtils.runText(reopened.blocks[1].runs), 'XSecond')
})
