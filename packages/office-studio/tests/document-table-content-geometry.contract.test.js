// Deferred batch 14; do not execute before the unified verification phase.
import { layoutDocumentAuxiliaryBlocks, documentLayoutForBlockHost } from '../src/features/document/layout/document-auxiliary-layout.ts'
import { documentTableViewports, projectDocumentStoryTableViewports } from '../src/features/document/layout/document-table-viewport.ts'
import { hitTestDocumentTableTouch } from '../src/features/document/layout/document-table-touch-hit.ts'
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { onTestFinished, test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, createTable, tableForBlock, textTargets } from '../src/features/document/model/document-model.ts'
import { defaultDocumentCalloutConfig, defaultDocumentCodeConfig } from '../src/features/document/model/document-structural-blocks.ts'
import { documentBlockReferenceWidth, documentHostContentGeometry } from '../src/features/document/services/document-content-geometry.ts'
import { documentModelForBlockHost } from '../src/features/document/services/document-block-host.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { documentNoteReferenceRecords } from '../src/features/document/notes/document-note-references.ts'
import { resolveDocumentNoteLabels } from '../src/features/document/notes/document-note-numbering.ts'
import { validateDocumentNoteContent } from '../src/features/document/notes/document-note-content.ts'
import { createDocumentTableBlock } from '../src/features/document/commands/table-insertion.ts'
import { documentTableReferenceWidth } from '../src/features/document/commands/table-mutations.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { documentSegmentIdForHost } from '../src/api/document-segments.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { measureDocumentBlockCollections } from '../src/features/document/layout/document-block-measurement.ts'
import { measureDocumentTable } from '../src/features/document/layout/document-table-measurement.ts'
import { paragraphListMarkers } from '../src/features/document/model/document-lists.ts'

const widthCases = JSON.parse(readFileSync(new URL('../../../tests/fixtures/docs/table-host-width-cases.json', import.meta.url), 'utf8'))
const measurer = { measure: text => [...text].length * 7 }, sectionId = index => index ? 'section-' + index : 'first'
const paragraph = (id, text = '') => ({ ...createParagraph(text), id })
const caret = target => ({ anchor: { ...target, offset: 0 }, focus: { ...target, offset: 0 } })
function tableBlock(id = 'table', rows = 1, columns = 2) {
  const table = createTable(rows, columns); table.columnWidths = []
  for (const [r, row] of table.rows.entries()) { row.id = id + '-row-' + r; for (const [c, cell] of row.cells.entries()) {
    cell.id = id + '-cell-' + r + '-' + c; cell.blocks = [paragraph(id + '-p-' + r + '-' + c, 'Cell')]
  } }
  return { ...paragraph(id), type: 'table', runs: [], metadata: { table } }
}
function structure(type, id, blocks) {
  return { ...paragraph(id), type, runs: [], children: blocks,
    ...(type === 'callout' ? { callout: defaultDocumentCalloutConfig() } : {}),
    ...(type === 'code' ? { code: defaultDocumentCodeConfig() } : {}) }
}
function group(id, columns, responsive = 'shrink', gap = 20, padding = 8) {
  return { ...paragraph(id), type: 'columns', runs: [], columns: { version: 1, layout: 'fixed', responsive, gap, horizontalPadding: padding,
    columns: columns.map((column, index) => ({ id: id + '-' + index, widthRatio: column.ratio ?? 1, minWidth: column.minWidth ?? 0, blocks: column.blocks })) } }
}
function putStory(model, story, blocks) {
  const projected = projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] })
  model.sectionHeaderFooters = { ...model.sectionHeaderFooters, first: { ...EMPTY_SECTION_HEADER_FOOTER, [story]: projected.text, storyContent: { [story]: projected.content } } }
}
function source(caseData) {
  const model = createBlankDocument(); model.id = 'table-content-width'; model.page = { width: caseData.pageWidths[0], height: 1000, marginTop: 50, marginBottom: 50, marginLeft: 50, marginRight: 50 }
  model.blocks = []
  for (const [index, width] of caseData.pageWidths.entries()) {
    const columns = caseData.columns[index], setup = { columnGap: 20,
      ...(columns ? { columnProperties: columns.map((width, index) => ({ width, paddingEnd: index + 1 === columns.length ? 0 : 20 })) } : {}),
      ...(caseData.suppressedSections?.includes(index) ? { suppressEndnotes: true } : {}),
      ...(caseData.sectionFootnoteColumns !== undefined && index === caseData.referenceSection ? { noteProperties: { footnote: { columnCount: caseData.sectionFootnoteColumns } } } : {}) }
    if (!index) model.sectionSetup = setup
    else model.blocks.push({ ...paragraph(sectionId(index)), type: 'sectionBreak', runs: [], sectionBreak: { type: 'nextPage', setup: { ...setup, width } } })
    model.blocks.push(paragraph('body-' + index, 'Body'))
  }
  const target = model.blocks.find(block => block.id === 'body-' + caseData.referenceSection)
  if (caseData.kind === 'body') { model.blocks.splice(model.blocks.indexOf(target) + 1, 0, tableBlock()); return { model } }
  if (caseData.kind === 'story') { putStory(model, 'header', [tableBlock()]); return { model, host: { kind: 'story', sectionId: 'first', story: 'header' } } }
  if (caseData.kind === 'noteDecoration') {
    model.noteSettings = { footnote: { separator: { blocks: [tableBlock()], runs: [], paragraphs: [] } } }
    return { model, host: { kind: 'noteDecoration', noteKind: 'footnote', decoration: 'separator' } }
  }
  const noteKind = caseData.kind, reference = createRun('1'); reference.metadata = { note: { type: noteKind, noteId: 'note' } }
  let owner = target
  if (caseData.referenceInStory) { owner = paragraph('header-ref', 'Header'); putStory(model, 'header', [structure('quote', 'header-quote', [owner])]) }
  owner.runs.push(reference)
  const blocks = [tableBlock()], content = projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
  model[noteKind === 'footnote' ? 'footnotes' : 'endnotes'] = { note: { id: 'note', text: 'Cell', referenceBlockId: owner.id, referenceRunId: reference.id, content } }
  model.noteSettings = { [noteKind]: { ...(caseData.footnoteColumns === undefined ? {} : { columnCount: caseData.footnoteColumns }), ...(caseData.position ? { position: caseData.position } : {}) } }
  return { model, host: { kind: 'note', noteKind, noteId: 'note' } }
}
function open(t, model) {
  const studio = new OfficeStudio({ document: cloneModel(model), currentUserId: 'editor' }); studio.activateDocument(model.id); onTestFinished(() => studio.dispose())
  return { studio, document: new FDocument(studio, model.id) }
}
const close = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-6, `${actual} != ${expected}`)

test.each(widthCases)('$name supplies the same nominal width to the host, facade and table mutation planner', (caseData, t) => {
  const { model, host } = source(caseData), original = cloneModel(model), scope = host ? documentModelForBlockHost(model, host) : model
  if (host) {
    const geometry = documentHostContentGeometry(model, host)
    close(geometry.referenceWidth, caseData.expectedWidth); assert.equal(geometry.sectionId, sectionId(caseData.expectedSection))
  }
  close(documentBlockReferenceWidth(scope, 'table'), caseData.expectedWidth); close(documentTableReferenceWidth(scope, 'table'), caseData.expectedWidth)
  const { document } = open(t, model), segmentId = host ? documentSegmentIdForHost(document.getModel(), host) : '', table = document.getTable('table', segmentId)
  close(table.getColumnWidth(0), caseData.expectedWidth / 2); close(table.getColumnWidth(1), caseData.expectedWidth / 2)
  assert.deepEqual(model, original)
})

test('new OSS-style tables inside quote, callout, code, columns and cells use the same actual inner width as Canvas measurement', () => {
  const model = createBlankDocument(); model.id = 'nested-table-width'; model.page = { width: 900, height: 1200, marginTop: 50, marginBottom: 50, marginLeft: 50, marginRight: 50 }
  const text = paragraph('insertion', 'Target'), nested = tableBlock('nested'), outer = tableBlock('outer', 1, 1)
  tableForBlock(outer).columnWidths = [600]; tableForBlock(outer).style = { cellMargin: { left: 10, right: 20, top: 2, bottom: 2 } }
  const code = structure('code', 'code', [text, nested]), callout = structure('callout', 'callout', [code])
  callout.callout = { ...callout.callout, showIcon: false, paddingLeft: 10, paddingRight: 14 }
  const quote = structure('quote', 'quote', [group('columns', [{ ratio: 1, blocks: [paragraph('peer')] }, { ratio: 2, blocks: [callout] }])])
  tableForBlock(outer).rows[0].cells[0].blocks = [quote]; model.blocks = [outer]
  const expected = ((600 - 30 - 30 - 20) * 2 / 3) - 16 - 24 - 56
  close(documentBlockReferenceWidth(model, 'insertion'), expected); close(documentTableReferenceWidth(model, 'nested'), expected)
  const measured = measureDocumentBlockCollections([model.blocks], { width: 800, markers: paragraphListMarkers(model.blocks), measurer, measureTable: measureDocumentTable, maximumObjectHeight: 1100 })
  const nestedMeasurement = measured.tables.find(table => table.tableId === 'nested')
  // Full physical layout also exposes each nested table's actual fragment.
  const layout = layoutDocument(model, measurer), fragment = layout.tableFragments.find(fragment => fragment.tableId === 'nested')
  assert.ok(measured.lines.some(line => line.target.cellBlockId === 'insertion')); assert.ok(fragment)
  assert.ok(nestedMeasurement); close(nestedMeasurement.width, expected)
  close(fragment.width, expected)
  const block = createDocumentTableBlock(model, { id: 'doc.command.create-table', rowCount: 1, colCount: 2 }, { ...textTargets(model).find(target => target.cellBlockId === 'insertion'), offset: 0 })
  close(tableForBlock(block).columnWidths.reduce((sum, width) => sum + width, 0), expected)
})

test.each(['stack', 'shrink'])('responsive %s columns and excessive insets retain the same one-pixel minimum as the layout kernel', responsive => {
  const model = createBlankDocument(); model.page = { width: 200, height: 1000, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 }
  const blocks = [tableBlock()], columns = group('columns', [{ minWidth: 100, blocks }, { minWidth: 100, blocks: [paragraph('peer')] }], responsive, 20, 120)
  model.blocks = [columns]
  close(documentBlockReferenceWidth(model, 'table'), 1)
  const layout = layoutDocument(model, measurer), fragment = layout.tableFragments.find(fragment => fragment.tableId === 'table')
  close(fragment.width, 1)
})

test('resizing an auxiliary auto table freezes only that shared source at the limiting consumer width', t => {
  const caseData = widthCases.find(caseData => caseData.kind === 'story'), { model, host } = source(caseData), { studio, document } = open(t, model)
  const segmentId = documentSegmentIdForHost(document.getModel(), host), table = document.getTable('table', segmentId), body = cloneModel(document.getModel().blocks)
  const before = studio.editor.history.units[document.id]?.undo.length ?? 0
  assert.equal(table.setColumnWidth(0, 200), true)
  assert.deepEqual(table.getSource().columnWidths, [200, 250]); assert.deepEqual(document.getModel().blocks, body)
  assert.equal(studio.editor.history.units[document.id].undo.length, before + 1)
  document.undo(); assert.deepEqual(table.getSource().columnWidths, [])
})

test('references and note labels inside all structural containers follow real source order rather than note-map insertion order', () => {
  const model = createBlankDocument(); model.id = 'structured-note-order'; model.blocks = []
  model.footnotes = {}
  for (const [index, type] of ['quote', 'callout', 'code', 'columns'].entries()) {
    const id = 'note-' + index, reference = createRun(''); reference.metadata = { note: { type: 'footnote', noteId: id } }
    const p = paragraph('reference-' + index, 'Body'); p.runs.push(reference)
    const block = type === 'columns' ? group('structure-' + index, [{ blocks: [p] }, { blocks: [paragraph('peer-' + index)] }]) : structure(type, 'structure-' + index, [p])
    model.blocks.push(block); model.footnotes[id] = { id, text: id, referenceBlockId: p.id, referenceRunId: reference.id, content: { runs: [createRun(id)], paragraphs: [] } }
  }
  model.footnotes = Object.fromEntries(Object.entries(model.footnotes).reverse())
  assert.equal(documentNoteReferenceRecords(model).length, 4)
  assert.deepEqual([...resolveDocumentNoteLabels(model).values()].map(label => [label.reference.note.id, label.label]), [['note-0', '1'], ['note-1', '2'], ['note-2', '3'], ['note-3', '4']])
})

test('geometry derived for a scoped host never leaks into the persisted document or public snapshot', t => {
  const { model, host } = source(widthCases.find(caseData => caseData.kind === 'story')), { document } = open(t, model)
  const segmentId = documentSegmentIdForHost(document.getModel(), host), scope = document.getSegmentModel(segmentId)
  assert.equal(scope.metadata.documentEditingContentGeometry.version, 1)
  assert.equal(document.getModel().metadata.documentEditingContentGeometry, undefined)
  assert.equal(document.getTable('table', segmentId).insertRowsAfter(0, 2), true)
  assert.equal(JSON.stringify(document.save()).includes('documentEditingContentGeometry'), false)
  assert.equal(JSON.stringify(document.saveModel()).includes('documentEditingContentGeometry'), false)
})

test.each(['footnote-explicit-three-columns', 'endnote-document-end-uses-destination-columns', 'endnote-suppressed-section-defers-to-next-consumer-columns'])('%s creates a table that fits the real note layout frame after one command', (name, t) => {
  const caseData = widthCases.find(caseData => caseData.name === name), { model, host } = source(caseData), { studio, document } = open(t, model)
  const segmentId = documentSegmentIdForHost(document.getModel(), host), scope = document.getSegmentModel(segmentId), target = textTargets(scope)[0]
  const before = studio.editor.history.units[document.id]?.undo.length ?? 0
  const result = document.executeCommand({ id: 'doc.command.create-table', host, segmentId, position: 'documentEnd', tableId: 'inserted', rowCount: 1, colCount: 2 }, caret(target))
  assert.equal(result.changed, true)
  const table = document.getTable('inserted', segmentId)
  close(table.getSource().columnWidths.reduce((sum, width) => sum + width, 0), caseData.expectedWidth)
  assert.equal(studio.editor.history.units[document.id].undo.length, before + 1)
  const layout = layoutDocument(document.getModel(), measurer), content = layout.auxiliaryContent.filter(content => content.host.kind === 'note' && content.host.noteId === 'note')
  const fragment = content.flatMap(content => content.tableFragments).find(fragment => fragment.tableId === 'inserted')
  assert.ok(fragment); close(fragment.width, caseData.expectedWidth)
  assert.equal(fragment.sectionId, sectionId(caseData.expectedSection))
  document.undo(); assert.equal(document.getTable('inserted', segmentId), null)
})

test('a note nested inside another note uses the parents real reference section for both kinds', () => {
  const caseData = widthCases.find(caseData => caseData.name === 'footnote-inherits-unequal-columns'), { model } = source(caseData)
  const nested = createRun('i'); nested.metadata = { note: { type: 'endnote', noteId: 'inner' } }
  const p = paragraph('inner-reference', 'Nested'); p.runs.push(nested)
  model.footnotes.note.content.blocks.push(structure('callout', 'note-callout', [p]))
  model.endnotes = { inner: { id: 'inner', text: 'Inner', referenceBlockId: p.id, referenceRunId: nested.id,
    content: projectDocumentStoryBlocks({ blocks: [tableBlock('inner-table')], runs: [], paragraphs: [] }, 'display').content } }
  const host = { kind: 'note', noteKind: 'endnote', noteId: 'inner' }, scope = documentModelForBlockHost(model, host)
  close(documentHostContentGeometry(model, host).referenceWidth, caseData.expectedWidth)
  close(documentBlockReferenceWidth(scope, 'inner-table'), caseData.expectedWidth)
  assert.equal(documentNoteReferenceRecords(model).find(reference => reference.note.id === 'inner').sectionId, 'first')
})

test.each(['sectionBreak', 'noteReference'])('note content validation rejects a %s hidden below structural containers', kind => {
  const leaf = paragraph('invalid-leaf')
  if (kind === 'noteReference') { leaf.runs = [createRun('1')]; leaf.runs[0].metadata = { note: { type: 'footnote', noteId: 'nested-new-note' } } }
  else { leaf.type = kind; leaf.runs = []; if (kind === 'sectionBreak') leaf.sectionBreak = { type: 'nextPage' } }
  const blocks = [structure('quote', 'quote', [structure('callout', 'callout', [structure('code', 'code', [leaf])])])]
  const content = { blocks, runs: [], paragraphs: [] }, before = cloneModel(content)
  assert.throws(() => validateDocumentNoteContent(content), /注释内容不包含|不能嵌套/)
  assert.deepEqual(content, before)
})

test.each(['pageBreak', 'columnBreak'])('note content retains a %s below structural containers without inventing author text', kind => {
  const leaf = { ...paragraph('note-boundary'), type: kind, runs: [] }
  const blocks = [structure('quote', 'quote', [structure('callout', 'callout', [structure('code', 'code', [leaf, paragraph('after-boundary', 'After break')])])])]
  const content = { blocks, runs: [], paragraphs: [] }, before = cloneModel(content)
  assert.doesNotThrow(() => validateDocumentNoteContent(content))
  const projection = projectDocumentStoryBlocks(content, 'display')
  assert.equal(projection.text, 'After break')
  assert.deepEqual(projection.content.blocks, before.blocks)
  assert.deepEqual(content, before)
})


test.each(['footnote', 'endnote'])('%s horizontal windows retain separate same-page column fragments', noteKind => {
  const host = { kind: 'note', noteKind, noteId: 'n' }
  const columns = [0, 1].map(index => ({ x: 10 + 160 * index, y: 300, width: 140, height: 100, index }))
  const copies = columns.map(({ x, index }) => {
    const owner = { x, y: 300, width: 300, height: 40, page: 0, host, sectionId: 's', sectionFragment: 0, column: index,
      tableId: 'wide', tableRootId: 'wide' }
    const fragment = { ...owner, depth: 0, sourceStart: 40 * index, sourceEnd: 40 * (index + 1) }
    return { host, page: 0, x: 10, y: 300, width: 300, height: 100, columns,
      lines: [], cells: [{ ...owner, cellId: 'cell-' + index }], images: [], dividers: [], tableFragments: [fragment] }
  })
  const layout = { pages: [{ index: 0, x: 0, y: 0, width: 320, height: 400 }], width: 320, height: 400,
    cells: [], auxiliaryContent: copies, pageHeaderFooters: [] }
  const scoped = documentLayoutForBlockHost(layout, host)
  const windows = documentTableViewports(scoped, { width: 400, height: 500, zoom: 100, scrollLeft: 0 }, true, new Map([['wide', 200]]))
  assert.deepEqual([...windows.values()].map(region => [region.width, region.scrollLeft]), [[140, 160], [140, 160]])
  const projected = projectDocumentStoryTableViewports(layout, scoped, host, windows)
  for (const { x, index } of columns) {
    const { cells } = projected.auxiliaryContent[index]
    assert.deepEqual(cells.map(cell => cell.cellId), ['cell-' + index])
    assert.equal(cells[0].x, x - 160)
    assert.equal(cells[0].clip.x, x)
    assert.equal(copies[index].cells[0].x, x)
  }
})

test('section column clips ordinary tables while a floating table can use the physical paper', () => {
  const page = { index: 0, x: 0, y: 0, width: 400, height: 500, content: { x: 20, width: 360 },
    sections: [{ sectionId: 'a', fragment: 0, columns: [{ index: 0, x: 20, width: 360 }] },
      { sectionId: 'b', fragment: 1, columns: [{ index: 0, x: 20, width: 140 }, { index: 1, x: 180, width: 200 }] }] }
  const fragment = { page: 0, sectionId: 'b', sectionFragment: 1, column: 0, tableId: 'table', tableRootId: 'table',
    x: 20, y: 180, width: 450, height: 50, sourceStart: 0, sourceEnd: 50, explicitTableWidth: true }
  const width = floatingTable => [...documentTableViewports({ pages: [page], width: 400, tableFragments: [{ ...fragment, floatingTable }] },
    { width: 480, height: 600, zoom: 100, scrollLeft: 0 }, true, new Map()).values()][0].width
  assert.equal(width(false), 140)
  assert.equal(width(true), 380)
})

test.each(['header', 'footer'])('%s wide table reuses one horizontal offset across pages without moving body or peer', story => {
  const model = createBlankDocument(), block = tableBlock('shared', 1, 3)
  tableForBlock(block).columnWidths = [160, 160, 160]
  putStory(model, story, [block])
  const host = { kind: 'story', sectionId: 'first', story }, peer = story === 'header' ? 'footer' : 'header'
  const pages = [0, 1].map(index => ({ index, x: 0, y: index * 520, width: 300, height: 500 }))
  const copies = pages.map(page => layoutDocumentAuxiliaryBlocks(model, host, {
    x: 20, y: page.y + (story === 'header' ? 10 : 410), width: 260, height: 80,
  }, page.index, page.index + 1, 2, measurer, story === 'footer'))
  const other = { ...copies[0], host: { ...host, story: peer } }
  const layout = { pages, width: 300, height: 1020, cells: [{ tableId: 'shared', x: 45 }], auxiliaryContent: [...copies, other],
    pageHeaderFooters: copies.map(copy => ({ [story + 'BlockLayout']: copy, [peer + 'BlockLayout']: other })) }
  const scoped = documentLayoutForBlockHost(layout, host)
  const regions = documentTableViewports(scoped, { width: 360, height: 540, zoom: 100, scrollLeft: 0 }, true, new Map([['shared', 220]]))
  assert.equal(regions.size, 2)
  const projected = projectDocumentStoryTableViewports(layout, scoped, host, regions)
  assert.equal(projected.cells, layout.cells)
  assert.equal(projected.auxiliaryContent[2], other)
  const editing = documentLayoutForBlockHost(projected, host)
  for (const page of pages) {
    const view = projected.auxiliaryContent[page.index], last = view.cells.find(cell => cell.columnIndex === 2)
    assert.equal(projected.pageHeaderFooters[page.index][story + 'BlockLayout'], view)
    assert.equal(projected.pageHeaderFooters[page.index][peer + 'BlockLayout'], other)
    assert.equal(last.x, copies[page.index].cells.find(cell => cell.columnIndex === 2).x - 220)
    const hit = hitTestDocumentTableTouch(editing, { x: last.x + 15, y: last.y + last.height / 2 })
    assert.equal(hit.cell.columnIndex, 2)
    assert.equal(hit.fragment.page, page.index)
  }
})
