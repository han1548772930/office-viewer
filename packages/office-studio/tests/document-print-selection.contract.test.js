import { insertDocumentNote } from '../src/features/document/notes/document-notes.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { documentNoteBlockLabels } from '../src/features/document/layout/document-note-image-label.ts'
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable } from '../src/features/document/model/document-model.ts'
import { setDocumentImageAtom } from '../src/features/document/images/document-image-atom.ts'
import { createDocumentTableViewSelection } from '../src/features/document/model/document-table-selection.ts'
import { documentBlockHostSelectionFromLegacyRange, documentModelForBlockHost } from '../src/features/document/services/document-block-host.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'
import { layoutDocumentAuxiliaryBlocks } from '../src/features/document/layout/document-auxiliary-layout.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { documentPrintSelectionPlan, projectDocumentPrintSelection } from '../src/features/document/printing/document-print-selection.ts'
import { normalizeDocumentPrintSettings } from '../src/features/document/printing/document-print-task.ts'
import { documentPrintImageSources, selectDocumentPrintPages } from '../src/features/document/printing/document-print-preparation.ts'
import { assertDocumentPrintPages } from '../src/features/document/printing/document-print-permissions.ts'
import { sceneFromDocument } from '../src/features/document/rendering/document-scene.ts'

const measure = { measure: text => [...text].length * 8 }
const settings = normalizeDocumentPrintSettings({ scope: 'selection', reverse: true })
const point = (block, offset) => ({ blockId: block.id, offset })
const outputText = layout => layout.lines.flatMap(line => line.glyphs).map(glyph => glyph.text).join('')
const project = (model, range, layout = layoutDocument(model, measure)) => projectDocumentPrintSelection(layout, documentPrintSelectionPlan(model, range))

test('reversed range keeps physical glyph positions and cannot reveal adjacent text or stories in the output scene', () => {
  const block = createParagraph('beforeKEEPafter'), model = { ...createBlankDocument(), blocks: [block] }
  const selection = { anchor: point(block, 10), focus: point(block, 6) }, layout = layoutDocument(model, measure)
  const source = layout.lines[0].glyphs.find(glyph => glyph.offset === 6)
  layout.auxiliaryContent = [{ page: 0, host: { kind: 'story', sectionId: 'first', story: 'footer' },
    images: [{ page: 0, blockId: 'footer', src: 'unselected' }], lines: layout.lines }]
  const output = project(model, selection, layout), page = selectDocumentPrintPages(output, settings)[0]
  assert.equal(outputText(output), 'KEEP'); assert.equal(output.lines[0].glyphs[0].x, source.x)
  assert.equal(outputText(layout), 'beforeKEEPafter'); assert.deepEqual(output.pageHeaderFooters, [])
  assert.equal(documentPrintImageSources(model, output, [page]).size, 0)
  const scene = sceneFromDocument(model, output, { width: page.width, height: page.height, scrollLeft: page.x, scrollTop: page.y, zoom: 100 },
    { printing: true, selection, focused: false, caretVisible: false, composing: false, images: new Map() })
  assert.equal(scene.commands.filter(command => command.kind === 'text').map(command => command.text).join(''), 'KEEP')
  assert.throws(() => selectDocumentPrintPages(layout, settings), { code: 'DOC_PRINT_INVALID_SELECTION' })
})

test('selection print does not clamp stale endpoints or expand a split cluster', () => {
  const block = createParagraph('a😀z'), model = { ...createBlankDocument(), blocks: [block] }, anchor = point(block, 1)
  for (const focus of [anchor, point(block, -1), point(block, 9), { blockId: 'gone', offset: 2 }]) {
    assert.throws(() => documentPrintSelectionPlan(model, { anchor, focus }), { code: 'DOC_PRINT_INVALID_SELECTION' })
  }
  assert.throws(() => documentPrintSelectionPlan(model), { code: 'DOC_PRINT_INVALID_SELECTION' })
  assert.throws(() => project(model, { anchor, focus: point(block, 2) }), { code: 'DOC_PRINT_PARTIAL_GLYPH' })
  assert.equal(outputText(project(model, { anchor, focus: point(block, 3) })), '😀')
  assert.throws(() => normalizeDocumentPrintSettings({ scope: 'selection', pageRanges: '2' }), { code: 'DOC_PRINT_INVALID_RANGE' })
})

test('selected table columns keep cell frames and text without the adjacent column', () => {
  const table = createTable(2, 2), block = { ...createParagraph(), type: 'table', runs: [], metadata: { table } }
  table.rows.forEach((row, i) => row.cells.forEach((cell, j) => { cell.blocks = [createParagraph(j ? `KEEP${i}` : `HIDE${i}`)] }))
  const model = { ...createBlankDocument(), blocks: [block] }
  const selection = createDocumentTableViewSelection(model, block.id, { startRow: 0, endRow: 1, startColumn: 1, endColumn: 1 }, 'column')
  const layout = project(model, selection)
  assert.equal(outputText(layout), 'KEEP0KEEP1')
  assert.deepEqual(layout.cells.map(cell => cell.cellId), table.rows.map(row => row.cells[1].id))
  model.permissionRules = [{ id: 'locked', scope: 'entity', targetId: table.rows[0].cells[1].id, action: 'view', effect: 'deny', userIds: [] }]
  assert.throws(() => assertDocumentPrintPages(model, layout, selectDocumentPrintPages(layout, settings), { documentId: 'print', userId: 'viewer' }), { code: 'DOCUMENT_PERMISSION_DENIED' })
})

test('continuation-page range prints only the intersecting physical sheets in requested order', () => {
  const block = createParagraph('abcdef '.repeat(400)), model = { ...createBlankDocument(), blocks: [block] }
  model.page = { width: 360, height: 200, marginTop: 25, marginBottom: 25, marginLeft: 25, marginRight: 25 }
  const layout = layoutDocument(model, measure), first = layout.pageContent[1].lines[0], last = layout.pageContent[2].lines[0]
  const output = project(model, { anchor: point(block, first.start), focus: point(block, last.end) }, layout)
  assert.deepEqual(selectDocumentPrintPages(output, settings).map(page => page.index), [2, 1])
  assert.equal(output.pageContent[0].lines.length, 0); assert.equal(output.pageContent[3].lines.length, 0)
})


test('only the active header instance prints and its source entity can deny output', () => {
  const model = { ...createBlankDocument(), blocks: [createParagraph('private body '.repeat(250))],
    sectionHeaderFooters: { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: 'abcKEEPxyz', footer: 'private footer' } } }
  model.page = { width: 360, height: 200, marginTop: 40, marginBottom: 25, marginLeft: 25, marginRight: 25 }
  const layout = layoutDocument(model, measure), host = { kind: 'story', sectionId: 'first', story: 'header' }
  const block = documentModelForBlockHost(model, host).blocks[0]
  layout.auxiliaryContent = layout.pages.slice(0, 2).map(page => layoutDocumentAuxiliaryBlocks(model, host,
    { x: page.x + 25, y: page.y, width: 310, height: 40 }, page.index, page.pageNumber, layout.pages.length, measure))
  const plan = documentPrintSelectionPlan(model, { anchor: point(block, 3), focus: point(block, 7) }, host, 2)
  const output = projectDocumentPrintSelection(layout, plan), pages = selectDocumentPrintPages(output, settings)
  assert.deepEqual(pages.map(page => page.index), [1]); assert.equal(outputText(output), '')
  assert.equal(output.auxiliaryContent.length, 1); assert.equal(outputText(output.auxiliaryContent[0]), 'KEEP')
  model.permissionRules = [{ id: 'deny', scope: 'entity', targetId: 'first:header', action: 'view', effect: 'deny', userIds: [] }]
  assert.throws(() => assertDocumentPrintPages(model, output, pages, { documentId: 'print', userId: 'viewer' }), { code: 'DOCUMENT_PERMISSION_DENIED' })
})

test('a mixed image and chart group needs both source anchors before admitting its bitmap', () => {
  const block = createParagraph('ab'), model = { ...createBlankDocument(), blocks: [block] }
  const layout = layoutDocument(model, measure), content = layout.pageContent[0], line = content.lines[0]
  const group = { id: 'mix', primaryRef: { kind: 'image', id: 'im' }, primaryId: 'im', images: [{ id: 'im' }], charts: [{ id: 'ch' }], shapes: [] }
  line.glyphs[0].imageAtom = { imageId: 'im', group }; line.glyphs[1].chartAtom = { chartId: 'ch', group }
  content.images.push({ page: 0, blockId: 'im', src: 'selected', drawingGroupId: 'mix' }, { page: 0, blockId: 'hidden', src: 'other', drawingGroupId: 'another' })
  const pick = end => project(model, { anchor: point(block, 0), focus: point(block, end) }, layout)
  assert.throws(() => pick(1), { code: 'DOC_PRINT_PARTIAL_GROUP' })
  const output = pick(2)
  assert.deepEqual([...documentPrintImageSources(model, output, output.pages)], ['selected'])
})


test.each(['header', 'footer'])('legacy %s input ranges retain selected characters without other stories or body text', story => {
  const model = { ...createBlankDocument(), blocks: [createParagraph('private body')], sectionHeaderFooters: {
    first: { ...EMPTY_SECTION_HEADER_FOOTER, header: 'other header', footer: 'other footer', [story]: 'abcKEEPxyz' },
  } }
  const layout = layoutDocument(model, measure), host = { kind: 'story', sectionId: 'first', story }
  const selection = documentBlockHostSelectionFromLegacyRange(model, 'first', story, 7, 3)
  const result = projectDocumentPrintSelection(layout, documentPrintSelectionPlan(model, selection, host, 1))
  assert.equal(result.auxiliaryContent.length, 1); assert.equal(outputText(result.auxiliaryContent[0]), 'KEEP')
  assert.equal(outputText(result), ''); assert.deepEqual(result.pageHeaderFooters, [])
  assert.deepEqual(selectDocumentPrintPages(result, settings).map(page => page.index), [0])
})

function drawingFixture() {
  const photos = ['one', 'two', 'three'].map(id => ({ ...createParagraph(), id, type: 'image', runs: [],
    metadata: { image: { src: `source-${id}`, width: 30, height: 20 } } }))
  const model = { ...createBlankDocument(), blocks: [createParagraph('body'), ...photos] }
  const layout = layoutDocument(model, measure)
  const refs = photos.map(({ id }) => ({ kind: 'image', id }))
  const selected = (drawings, range, host) => projectDocumentPrintSelection(layout, documentPrintSelectionPlan(model, range, host, 1, drawings))
  return { model, layout, refs, selected }
}

test('drawing selection limits page media and enforces permissions without emitting nearby text', () => {
  const { model, layout, refs, selected } = drawingFixture()
  const result = selected([refs[2], refs[0]]), pages = selectDocumentPrintPages(result, settings)
  assert.equal(outputText(result), '')
  assert.deepEqual([...documentPrintImageSources(model, result, pages)].sort(), ['source-one', 'source-three'])
  assert.deepEqual(result.images, layout.images.filter(image => image.blockId !== 'two'))
  const context = { documentId: model.id, userId: 'reader' }
  model.permissionRules = [{ id: 'deny', scope: 'entity', targetId: 'two', action: 'view', effect: 'deny', userIds: [] }]
  assert.doesNotThrow(() => assertDocumentPrintPages(model, result, pages, context))
  model.permissionRules[0].targetId = 'three'
  assert.throws(() => assertDocumentPrintPages(model, result, pages, context), { code: 'DOCUMENT_PERMISSION_DENIED' })
  assert.throws(() => selected(refs, { anchor: point(model.blocks[0], 0), focus: point(model.blocks[0], 2) }), { code: 'DOC_PRINT_INVALID_SELECTION' })
  for (const input of [[], [refs[0], refs[0]], [refs[0], { kind: 'image', id: 'gone' }]]) {
    assert.throws(() => selected(input), { code: 'DOC_PRINT_INVALID_SELECTION' })
  }
  layout.pageContent[0].images = layout.pageContent[0].images.filter(image => image.blockId !== 'three')
  assert.throws(() => selected(refs), { code: 'DOC_PRINT_EMPTY_SELECTION' })
})

test('only a whole visible group can be selected, including nested members', () => {
  const { model, refs } = drawingFixture()
  for (const photo of model.blocks.slice(1, 3)) {
    const paragraph = createParagraph()
    setDocumentImageAtom(paragraph.runs[0], photo.id, { ...photo.metadata.image, alt: photo.id, wrappingStyle: 'inline' })
    model.blocks[model.blocks.indexOf(photo)] = paragraph
  }
  const frame = { width: 20, height: 20, matrix: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } }
  const root = { kind: 'group', id: 'root' }, nested = { kind: 'group', id: 'nested' }
  model.drawingState = { version: 1, revision: 1, rootOrder: [root, refs[2]], groups: [
    { id: root.id, members: [nested, refs[1]], frame }, { id: nested.id, members: [refs[0]], frame },
  ] }
  const selected = drawings => projectDocumentPrintSelection(layoutDocument(model, measure),
    documentPrintSelectionPlan(model, undefined, undefined, 1, drawings))
  assert.deepEqual(selected([root]).images.map(image => image.blockId).sort(), ['one', 'two'])
  for (const ref of [nested, refs[0], refs[1]]) assert.throws(() => selected([ref]), { code: 'DOC_PRINT_INVALID_SELECTION' })
  model.drawingState.groups[1].visible = false
  assert.deepEqual(selected([root]).images.map(image => image.blockId), ['two'])
  model.drawingState.groups[0].visible = false
  assert.throws(() => selected([root]), { code: 'DOC_PRINT_INVALID_SELECTION' })
})


test('selection prints coincident references only inside the text range and checks the visible note identity', () => {
  const block = createParagraph('AB'), model = { ...createBlankDocument(), blocks: [block] }
  const layout = layoutDocument(model, measure), line = layout.pageContent[0].lines[0]
  const marker = { ...line.glyphs[0], offset: 1, end: 1, text: 'I', note: { role: 'reference', noteKind: 'endnote', noteId: 'n' } }
  line.glyphs.splice(1, 0, marker, { ...marker, text: 'II' }, { ...marker, text: 'control', note: undefined })
  const select = (a, b) => project(model, { anchor: point(block, a), focus: point(block, b) }, layout)
  assert.equal(outputText(select(0, 1)), 'A')
  assert.equal(outputText(select(2, 1)), 'B')
  const output = select(2, 0)
  assert.deepEqual(output.lines[0].glyphs.map(g => g.text), ['A', 'I', 'II', 'B'])
  model.permissionRules = [{ id: 'hide', scope: 'entity', targetId: 'endnote:n', action: 'view', effect: 'deny', userIds: [] }]
  const validate = selected => assertDocumentPrintPages(model, selected, selectDocumentPrintPages(selected, settings), { documentId: 'print', userId: 'viewer' })
  assert.throws(() => validate(output), { code: 'DOCUMENT_PERMISSION_DENIED' })
  validate(select(1, 2))
})

test('cross-paragraph selection includes a zero-length note at the next paragraph start only after entering it', () => {
  const a = createParagraph('L'), b = createParagraph('R'), model = { ...createBlankDocument(), blocks: [a, b] }
  const layout = layoutDocument(model, measure), line = layout.pageContent[0].lines.find(item => item.target.blockId === b.id)
  line.glyphs.unshift({ ...line.glyphs[0], offset: 0, end: 0, text: '*', note: { role: 'reference', noteKind: 'footnote', noteId: 'n' } })
  const range = { anchor: point(a, 0), focus: point(b, 0) }
  assert.equal(outputText(project(model, range, layout)), 'L')
  range.focus.offset = 1
  assert.equal(outputText(project(model, range, layout)), 'L*R')
  const list = projectDocumentPrintSelection(layout, documentPrintSelectionPlan(model, undefined, undefined, undefined, undefined,
    [{ anchor: point(b, 0), focus: point(b, 1) }]))
  assert.equal(outputText(list), '*R')
})

for (const type of ['divider', 'pageBreak', 'columnBreak']) test(`selected endnote table cell prints its ${type} labels with the same clip`, () => {
  const source = createBlankDocument(), body = source.blocks[0]
  body.runs[0].text = 'ABC'
  const caret = point(body, 1), { host } = insertDocumentNote(source, { anchor: caret, focus: caret }, 'endnote')
  const table = createTable(1, 2), block = { ...createParagraph(), type: 'table', runs: [], metadata: { table } }
  for (const [index, cell] of table.rows[0].cells.entries()) {
    const owner = { ...createParagraph(), type, runs: [] }
    owner.metadata.officeNoteBodyMarkers = { version: 1, kind: 'endnote', markers: ['a', 'b'].map(id => ({
      id: index + id, offset: 0, noteReferenceCount: 0, source: { version: 1, sourceXml: '<w:endnoteRef/>',
        sourceFormat: { version: 1, propertiesXml: '<w:rPr/>', namespaces: {} } },
    })) }
    cell.blocks = [owner, createParagraph(index ? 'HIDE' : 'KEEP')]
  }
  const note = source.endnotes[host.noteId]
  note.content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [block] }).content
  note.showBodyReference = true
  const model = documentModelForBlockHost(source, host), layout = layoutDocument(source, measure)
  const selection = createDocumentTableViewSelection(model, block.id, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }, 'cell')
  const output = projectDocumentPrintSelection(layout, documentPrintSelectionPlan(source, selection, host))
  const carriers = output.auxiliaryContent.flatMap(item => [...item.dividers, ...(item.sourceBreaks ?? [])])
  assert.deepEqual(carriers.flatMap(documentNoteBlockLabels).map(label => label.glyph.note.markerId), ['0a', '0b'])
  assert.ok(carriers[0].clip)
  assert.equal(output.auxiliaryContent.map(outputText).join(''), 'KEEP')
  assert.ok(selectDocumentPrintPages(output, settings).some(page => page.index === carriers[0].page))
  assert.equal(outputText(output), '')
})
