import { documentInsetFrame } from '../src/features/document/model/document-structural-geometry.ts'
import { createDocumentTableRibbon, documentTableExtraContextItems } from '../src/components/document/document-table-ribbon.ts'
import { navigateDocumentTableView } from '../src/features/document/model/document-table-navigation.ts'
import { documentTableMobileActions } from '../src/components/document/document-table-mobile-tools.ts'
import { documentTableTouchKey } from '../src/features/document/layout/document-table-touch-slice.ts'
import { documentNoteTableOverlayKey, documentNoteTablePanelSlice, captureNoteHeaderGesture, createNoteTableDrag, createNoteTableTouch, rebindNoteTableSlice } from '../src/features/document/controllers/document-note-table-touch.ts'
import { projectParsedDocumentFieldRanges } from '../src/parser/documentTextProjection.ts'
import { documentTableSourceContinuation } from '../src/features/document/layout/document-table-reflow.ts'
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createPinia } from 'pinia'
import { documentNoteBodyDisplay, documentNoteFirstHeight } from '../src/features/document/layout/document-note-layout-common.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { measureDocumentBlockCollections } from '../src/features/document/layout/document-block-measurement.ts'
import { wrapRuns } from '../src/features/document/layout/document-text-layout.ts'
import { documentNoteLabelClip, documentNoteLabelBand, documentInlineNotePictureBand, documentFloatingNoteLabel, documentNotePictureMetrics, measureDocumentNoteImageLabel, documentNoteBlockLabel, documentNoteBlockLabels, documentNoteImageLabel } from '../src/features/document/layout/document-note-image-label.ts'
import { appendVerticalTableContent } from '../src/features/document/layout/document-table-vertical.ts'
import { documentTablePaginationContent } from '../src/features/document/layout/document-table-measurement.ts'
import { hitTestDocumentNoteGlyph } from '../src/features/document/layout/document-note-hit.ts'
import { documentDrawingCoversNote } from '../src/features/document/controllers/document-note-drawing-hit.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable, textTargets } from '../src/features/document/model/document-model.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-notes.ts'
import { documentNoteTablePosition, resolveDocumentNoteTableFocus, documentNoteObjectPosition, documentNoteNavigationPosition, resolveDocumentNoteObjectFocus } from '../src/features/document/controllers/document-note-navigation.ts'
import { documentTableHeaderDrop, documentTableDropChangesOrder } from '../src/features/document/layout/document-table-controls.ts'
import { documentTableHeaderContextContains, documentTableContextContains, documentTableAxisView, documentTableHeaderCanReorder, documentTableViewAtHit, documentTableKeyboardDestination, hitTestDocumentTable } from '../src/features/document/layout/document-table-interaction.ts'
import { documentNoteTablePropertiesMatch, documentNoteTableContextCurrent, documentNoteClearCurrent, documentNotePreview, documentNoteArrivalCurrent, documentNoteCanvasRequestCurrent } from '../src/features/document/controllers/document-note-canvas.ts'
import { captureDocumentImageCanvasTarget, documentImageCanvasTargetCurrent } from '../src/features/document/controllers/document-image-canvas.ts'
import { captureDocumentDrawingUiTarget, documentDrawingUiTargetCurrent } from '../src/features/document/controllers/document-drawing-interaction.ts'
import { useDocumentInputStore } from '../src/features/document/stores/document-input-store.ts'
import { applyDocumentBlockHostModel, documentModelForBlockHost } from '../src/features/document/services/document-block-host.ts'
import { applyDocumentNoteTableEdit, applyDocumentNoteTableCommand, documentNoteTableCommandState } from '../src/features/document/commands/table-commands.ts'
import { applyDocumentNoteImageCommand } from '../src/features/document/commands/document-image-commands.ts'

const permission = { documentId: 'illustrations', userId: 'reader' }
test('foreground drawings obscure note hits only on their actual painted page and clip', () => {
  const geometry = { width: 20, height: 8, matrix: { a: 0, b: 1, c: -1, d: 0, e: 20, f: 5 } }
  const placement = { wrappingStyle: 'inFrontOfText' }
  const clip = { x: 12, y: 10, width: 8, height: 10 }
  const chart = { chart: { id: 'sales', placement }, page: 2, geometry, clip }
  const charts = new Map([['sales', [{}]]])
  const hidden = new Set()
  const covered = (x, y, page = 2) => documentDrawingCoversNote(page, x, y, shapes, [chart], charts, key => !hidden.has(key))
  const shapes = new Map()
  assert.equal(covered(15, 14), true)
  assert.equal(covered(15, 14, 1), false)
  assert.equal(covered(15, 9), false)
  assert.equal(covered(20, 14), false)
  hidden.add('chart:sales')
  assert.equal(covered(15, 14), false)
  hidden.clear()
  charts.clear()
  assert.equal(covered(15, 14), false)
  const shape = { shape: { id: 'tree', placement, selectable: false, shapeData: { smartArt: {} } },
    host: { kind: 'note', noteKind: 'footnote', noteId: 'a' }, page: 2, geometry, clip, x: 12, y: 5, width: 8, height: 20 }
  shapes.set('position', { shape, raster: { command: { kind: 'image' }, canvas: { getContext: () => ({}) } } })
  assert.equal(covered(15, 14), true)
  assert.equal(covered(15, 9), false)
  hidden.add('shape:tree')
  assert.equal(covered(15, 14), false)
  hidden.clear()
  placement.wrappingStyle = 'behindText'
  assert.equal(covered(15, 14), false)
})

function fixture(kind = 'footnote') {
  const source = createBlankDocument(); source.id = permission.documentId
  source.blocks[0].runs[0].text = 'ABC'
  const point = { blockId: source.blocks[0].id, offset: 1 }, selection = { anchor: point, focus: point }
  const { host } = insertDocumentNote(source, selection, kind)
  const blocks = ['first', 'second'].map(id => ({ ...createParagraph(), type: 'image', id, runs: [], metadata: {
    image: { src: 'data:image/png;base64,AA==', width: 40, height: 30, alt: id, wrappingStyle: 'inline' } } }))
  const note = source[kind + 's'][host.noteId]
  note.content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks }).content
  const focus = { host, imageId: 'second' }, store = useDocumentInputStore(createPinia())
  const location = { kind: 'body', selection }
  store.select(source.id, location, 4)
  return { source, host, selection, note, focus, store, location }
}

for (const kind of ['footnote', 'endnote']) test(`${kind} block images are accessible without changing the authored tree`, () => {
  const { source, host, note, focus } = fixture(kind), original = structuredClone(source)
  assert.equal(documentNoteNavigationPosition(source, kind, host.noteId), undefined)
  assert.equal(documentNoteNavigationPosition(source, kind, host.noteId, true).selection.anchor.blockId, source.blocks[0].id)
  assert.equal(documentNoteObjectPosition(source, host, permission).imageId, 'first')
  assert.deepEqual(resolveDocumentNoteObjectFocus(source, focus, permission), focus)
  assert.equal(resolveDocumentNoteObjectFocus(source, focus, { ...permission, defaultAllow: false }), undefined)
  assert.equal(resolveDocumentNoteObjectFocus(source, { ...focus, imageId: 'gone' }, permission), undefined)
  assert.deepEqual(source, original)
  const model = documentModelForBlockHost(source, host, true)
  const command = { id: 'doc.command.update-image', imageId: 'second', patch: { alt: 'edited' } }
  assert.throws(() => applyDocumentNoteImageCommand(model, command, { ...permission, readOnly: true }))
  assert.equal(model.blocks[1].metadata.image.alt, 'second')
  applyDocumentNoteImageCommand(model, command, permission)
  applyDocumentBlockHostModel(source, host, model)
  assert.deepEqual(textTargets(model), [])
  assert.equal(source[kind + 's'][host.noteId].content.blocks[1].metadata.image.alt, 'edited')
  assert.deepEqual(source.blocks, original.blocks)
  source[kind + 's'][host.noteId].content.blocks.push(createParagraph('real'))
  assert.equal(resolveDocumentNoteObjectFocus(source, focus, permission), undefined)
  assert.ok(note.id)
})

test('only the matching object can renew after a single content revision and no text input can advance', () => {
  const { source: { id }, store, location, focus } = fixture()
  const before = store.get(id)
  assert.equal(store.selectNoteObject(id, focus, 4), true)
  const object = store.get(id)
  assert.equal(object.valid, false)
  assert.deepEqual(object.location, before.location)
  assert.deepEqual(object.marks, {})
  assert.equal(documentNoteArrivalCurrent(focus.host, before, object, 'second'), true)
  assert.equal(documentNoteArrivalCurrent(focus.host, before, object, 'first'), false)
  assert.equal(store.allowAdvance(id, location, 5, object.generation), false)
  assert.equal(store.completeInput(id, location, {}, 5, object.generation), false)
  object.noteObject.host.noteId = 'mutated'
  assert.deepEqual(store.get(id).noteObject, focus)
  store.invalidate(id)
  assert.equal(store.get(id).noteObject, undefined)
  assert.equal(store.allowAdvance(id, location, 5, object.generation), false)
  assert.equal(store.completeInput(id, location, {}, 5, object.generation), false)
  assert.equal(store.completeUnchangedSelection(id, { ...before, generation: object.generation }, 5), false)
  assert.equal(store.format(id, location, { bold: true }, 5), false)
  assert.equal(store.renewNoteObject(id, focus, 6, object.generation), false)
  assert.equal(store.renewNoteObject(id, { ...focus, imageId: 'first' }, 5, object.generation), false)
  assert.equal(store.renewNoteObject(id, focus, 5, object.generation), true)
  assert.equal(store.renewNoteObject(id, focus, 5, object.generation), false)
  const renewed = store.get(id)
  store.invalidate(id); store.select(id, location, 5)
  assert.equal(store.renewNoteObject(id, focus, 6, renewed.generation), false)
  assert.equal(store.get(id).valid, true)
})

test('switching objects rejects stale right click, toolbar, and delayed body navigation', () => {
  const { store, source, focus, host, selection } = fixture()
  store.selectNoteObject(source.id, focus, 4)
  const before = store.get(source.id), owner = {}, refs = [{ kind: 'image', id: 'second' }]
  const target = captureDocumentImageCanvasTarget(source, 'second', selection, host, before)
  const toolbar = captureDocumentDrawingUiTarget(owner, source, refs, selection, permission.userId, host, before)
  const request = { type: 'body', source, originHost: host, inputSession: before, point: selection.focus }
  const current = () => {
    const context = { source, host, owner, selection, refs, permission, userId: permission.userId, model: documentModelForBlockHost(source, host),
      session: store.get(source.id), requireSession: true }
    return [documentNoteCanvasRequestCurrent(request, context), documentImageCanvasTargetCurrent(target, context), documentDrawingUiTargetCurrent(toolbar, context)]
  }
  assert.deepEqual(current(), [true, true, true])
  store.selectNoteObject(source.id, { host, imageId: 'first' }, 4)
  assert.deepEqual(current(), [false, false, false])
  store.selectNoteObject(source.id, focus, 4)
  assert.deepEqual(current(), [false, false, false])
})

for (const kind of ['footnote', 'endnote']) test(`${kind} removal reconciles the graph and keeps the body drawing root`, () => {
  const { source, host, note } = fixture(kind)
  const other = { ...structuredClone(note.content.blocks[0]), id: 'body-image' }
  source.blocks.push(other)
  const ref = id => ({ kind: 'image', id })
  source.drawingState = { version: 1, revision: 8, rootOrder: ['body-image', 'first', 'second'].map(ref), groups: [] }
  for (const imageId of ['second', 'first']) {
    const scoped = documentModelForBlockHost(source, host, true)
    applyDocumentNoteImageCommand(scoped, { id: 'doc.command.remove-image', imageId }, permission)
    applyDocumentBlockHostModel(source, host, scoped)
    assert.equal(source.drawingState.rootOrder.some(entry => entry.id === imageId), false)
    assert.equal(resolveDocumentNoteObjectFocus(source, { host, imageId }, permission), undefined)
    if (imageId === 'second') assert.equal(documentNoteObjectPosition(source, host, permission).imageId, 'first')
  }
  assert.deepEqual(source.drawingState.rootOrder, [ref('body-image')])
  assert.equal(source.blocks.at(-1), other)
  assert.ok(documentNoteNavigationPosition(source, kind, host.noteId))
})

test('an intervening focus reset revokes a pending note renewal even with unchanged revision', () => {
  const { source: { id }, store, focus } = fixture()
  store.selectNoteObject(id, focus, 4)
  const { generation } = store.get(id)
  store.invalidate(id)
  store.clearMarks(id)
  assert.equal(store.renewNoteObject(id, focus, 5, generation), false)
  assert.equal(store.get(id).noteObject, undefined)
})

for (const kind of ['footnote', 'endnote']) test(`${kind} leading image label belongs to the first picture and does not create a caret`, () => {
  const { source, note, host } = fixture(kind)
  note.showBodyReference = true
  const before = structuredClone(source), measure = { measure: text => [...text].length * 6 }
  const fragments = layout => layout.auxiliaryContent.filter(item => item.host.kind === 'note' && item.host.noteId === host.noteId)
  const layout = layoutDocument(source, measure), content = fragments(layout)
  assert.deepEqual(content.flatMap(item => item.lines), [])
  const images = content.flatMap(item => item.images), marked = images.filter(image => image.noteBodyLabel)
  assert.deepEqual(marked.map(image => image.blockId), ['first'])
  const image = marked[0], { glyph } = documentNoteImageLabel(image)
  assert.ok(glyph.x + glyph.width <= image.x + 1e-6)
  const hit = hitTestDocumentNoteGlyph(layout, glyph.x + glyph.width / 2, glyph.y + glyph.height / 2)
  assert.equal(hit.noteId, host.noteId)
  assert.equal(hit.noteKind, kind)
  assert.equal(hit.role, 'bodyLabel')
  assert.equal(hitTestDocumentNoteGlyph(layout, image.x + image.width / 2, image.y + image.height / 2), undefined)
  assert.deepEqual(source, before)
  note.showBodyReference = false
  assert.equal(fragments(layoutDocument(source, measure)).flatMap(item => item.images).some(item => item.noteBodyLabel), false)
})

for (const kind of ['footnote', 'endnote']) for (const type of ['image', 'divider', 'columnBreak', 'pageBreak']) {
  test(`${kind} keeps the first ${type} label when there is editable text later`, () => {
    const { source, host, note } = fixture(kind)
    const first = type === 'image' ? note.content.blocks[0] : { ...createParagraph(), type, id: 'struct', runs: [],
      metadata: { documentDividerBorder: { width: 2, padding: 2, color: '#223344', style: 'solid', nativeStyle: 'double' } } }
    note.content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [first, createParagraph('Later text')] }).content
    note.showBodyReference = true
    const before = structuredClone(source), layout = layoutDocument(source, { measure: text => [...text].length * 6 })
    const fragments = layout.auxiliaryContent.filter(item => item.host.kind === 'note' && item.host.noteId === host.noteId)
    const owners = fragments.flatMap(content => [...content.images, ...content.dividers, ...(content.sourceBreaks ?? [])])
      .filter(item => item.noteBodyLabel)
    assert.equal(owners.length, 1)
    assert.equal(owners[0].blockId, first.id)
    if (type.endsWith('Break')) assert.equal(owners[0].side, 'before')
    const { glyph } = documentNoteBlockLabel(owners[0])
    const hit = hitTestDocumentNoteGlyph(layout, glyph.x + glyph.width / 2, glyph.y + glyph.height / 2)
    assert.equal(hit?.noteId, host.noteId)
    assert.equal(hit?.role, 'bodyLabel')
    assert.ok(fragments.some(item => item.page === owners[0].page && item.y <= glyph.y + 1e-6
      && item.y + item.height >= glyph.y + glyph.height - 1e-6))
    assert.equal(fragments.flatMap(item => item.lines).some(line => line.glyphs.some(glyph => glyph.note?.role === 'bodyLabel')), false)
    assert.deepEqual(source, before)
  })
}

for (const type of ['pageBreak', 'columnBreak']) test(`native ${type} keeps tied marker identities on the before side`, () => {
  const { source, host, note } = fixture('endnote')
  const markers = ['one', 'two'].map(id => ({ id, offset: 0, noteReferenceCount: 0, source: {
    version: 1, sourceXml: '<w:endnoteRef/>', sourceFormat: { version: 1, propertiesXml: '<w:rPr/>', namespaces: {} },
    ...(id === 'two' ? { officeReviewMarkup: 'insertion' } : {}),
  } }))
  const first = { ...createParagraph(), type, id: 'break', runs: [], metadata: {
    officeNoteBodyMarkers: { version: 1, kind: 'endnote', markers },
  } }
  note.content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [first, ...note.content.blocks] }).content
  note.showBodyReference = true
  const layout = layoutDocument(source, { measure: text => [...text].length * 8 })
  const content = layout.auxiliaryContent.filter(item => item.host.kind === 'note' && item.host.noteId === host.noteId)
  const cuts = content.flatMap(item => item.sourceBreaks ?? [])
  assert.equal(cuts.filter(cut => cut.noteBodyLabel).length, 1)
  const labels = documentNoteBlockLabels(cuts.find(cut => cut.side === 'before'))
  assert.deepEqual(labels.map(label => label.glyph.note.markerId), ['one', 'two'])
  assert.equal(labels[1].glyph.run.underline, true)
  for (const { glyph } of labels) {
    const hit = hitTestDocumentNoteGlyph(layout, glyph.x + glyph.width / 2, glyph.y + glyph.height / 2)
    assert.equal(hit.markerId, glyph.note.markerId)
  }
  assert.equal(content.flatMap(item => item.images).some(item => item.noteBodyLabel), false)
})

for (const kind of ['footnote', 'endnote']) for (const type of ['columns', 'quote']) {
  test(`${kind} keeps a layout-table prefix outside ${type} descendants`, () => {
    const { source, host, note } = fixture(kind)
    const first = { ...createParagraph(), id: 'structure', type, runs: [], metadata: {} }
    if (type === 'quote') first.children = [createParagraph('Quoted text')]
    else first.columns = { version: 1, gap: 20, horizontalPadding: 8, minHeight: 72, layout: 'fixed', responsive: 'shrink',
      columns: ['Left', 'Right'].map(id => ({ id, widthRatio: 1, blocks: [createParagraph(id)] })) }
    note.content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [first] }).content
    note.showBodyReference = true
    const before = structuredClone(source), layout = layoutDocument(source, { measure: text => text.length * 6 })
    const fragments = layout.auxiliaryContent.filter(item => item.host.kind === 'note' && item.host.noteId === host.noteId)
    const labels = fragments.flatMap(item => item.dividers).filter(item => item.noteBodyLabel)
    assert.equal(labels.length, 1)
    assert.equal(labels[0].blockId, first.id)
    const { glyph } = documentNoteBlockLabel(labels[0])
    const lines = fragments.flatMap(item => item.lines)
    assert.ok(lines.length)
    assert.ok(lines.every(line => !line.glyphs.some(item => item.note?.role === 'bodyLabel')))
    assert.equal(hitTestDocumentNoteGlyph(layout, glyph.x + glyph.width / 2, glyph.y + glyph.height / 2)?.noteId, host.noteId)
    assert.deepEqual(source, before)
  })
}


function containingTable(id, blocks) {
  const table = createTable(1, 1)
  table.rows[0].cells[0].blocks = blocks
  return { ...createParagraph(), id, type: 'table', metadata: { table }, runs: [] }
}

for (const type of ['pageBreak', 'columnBreak', 'divider', 'image']) test(`nested note table ${type} retains the exact marker and clip`, () => {
  const { source, host, note } = fixture('endnote')
  const item = type === 'image' ? note.content.blocks[0] : { ...createParagraph(), type, runs: [] }
  item.metadata.officeNoteBodyMarkers = { version: 1, kind: 'endnote', markers: ['first-mark', 'second-mark'].map(id => ({
    id, offset: 0, noteReferenceCount: 0, source: { version: 1, sourceXml: '<w:endnoteRef/>',
      sourceFormat: { version: 1, propertiesXml: '<w:rPr/>', namespaces: {} } },
  })) }
  const inner = containingTable('inner', [item, createParagraph('Tail')])
  const outer = containingTable('outer', [inner, createParagraph('Outside')])
  note.content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [outer] }).content
  note.showBodyReference = true
  const before = structuredClone(source), layout = layoutDocument(source, { measure: value => value.length * 6 })
  const fragments = layout.auxiliaryContent.filter(content => content.host.kind === 'note' && content.host.noteId === host.noteId)
  const owners = fragments.flatMap(content => [...content.images, ...content.dividers]).filter(item => item.noteBodyLabel)
  assert.equal(owners.length, 1)
  assert.equal(owners[0].blockId, item.id)
  assert.ok(owners[0].clip)
  const labels = documentNoteBlockLabels(owners[0])
  assert.deepEqual(labels.map(label => label.glyph.note.markerId), ['first-mark', 'second-mark'])
  for (const { glyph } of labels) {
    assert.equal(hitTestDocumentNoteGlyph(layout, glyph.x + glyph.width / 2, glyph.y + glyph.height / 2)?.markerId, glyph.note.markerId)
  }
  assert.deepEqual(source, before)
})

test('a completed cell break label survives a dropped trailing boundary without being repeated on resume', () => {
  const cut = { ...createParagraph(), type: 'pageBreak', runs: [] }
  const block = containingTable('outer', [cut]), row = block.metadata.table.rows[0]
  const measurement = { tables: [{ tableId: block.id, rows: [{ row: 0, id: row.id, y: 0, height: 90 }] }],
    dividers: [{ blockId: cut.id, y: 5, height: 14, noteBodyLabel: {} }], lines: [], cells: [], containers: [], images: [] }
  assert.equal(documentTableSourceContinuation(block, measurement, 12)?.content?.complete.has(cut.id) ?? false, false)
  assert.equal(documentTableSourceContinuation(block, measurement, 19).content.complete.has(cut.id), true)
})

for (const kind of ['footnote', 'endnote']) for (const type of ['image', 'divider', 'pageBreak', 'columnBreak']) {
  test(`${kind} projects ${type} marker provenance inside a column, quote and cell`, () => {
    const { note } = fixture(kind)
    const item = type === 'image' ? note.content.blocks[0] : { ...createParagraph(), type, runs: [] }
    const native = { id: 'native', sourceOffset: 0, sourceNoteReferenceCount: 0, text: '',
      source: { version: 1, sourceXml: `<w:${kind}Ref/>`, sourceFormat: { version: 1, propertiesXml: '<w:rPr/>', namespaces: {} } } }
    item.metadata.source = { id: 'raw', details: { noteBodyMarkers: { version: 1, kind, markers: [native] } } }
    const quote = { ...createParagraph(), type: 'quote', runs: [], children: [containingTable('root', [item])] }
    const sibling = createParagraph('other')
    const columns = { ...createParagraph(), type: 'columns', runs: [], columns: { version: 1, gap: 20, horizontalPadding: 8,
      minHeight: 72, layout: 'fixed', responsive: 'shrink', columns: [quote, sibling].map((block, index) => ({
        id: `column-${index}`, widthRatio: 1, blocks: [block],
      })) } }
    projectParsedDocumentFieldRanges([columns])
    const current = item.metadata.officeNoteBodyMarkers.markers[0]
    assert.equal(current.offset, 0)
    assert.equal(current.source.officeParsedBodyMarkerSource.id, 'native')
    current.id = 'local'
    projectParsedDocumentFieldRanges([columns])
    assert.deepEqual(item.metadata.officeNoteBodyMarkers.markers.map(marker => marker.id), ['local'])
    assert.equal(native.id, 'native')
    assert.equal(quote.metadata.officeNoteBodyMarkers, undefined)
    native.sourceOffset = 1
    assert.throws(() => projectParsedDocumentFieldRanges([columns]), RangeError)
    native.sourceOffset = 0
    sibling.id = item.id
    assert.throws(() => projectParsedDocumentFieldRanges([columns]), /块身份重复/u)
  })
}

for (const kind of ['footnote', 'endnote']) {
  test(`${kind} table focus has no text endpoint and cannot authorize a stale input`, () => {
    const { source, host, store, location, note, focus: image } = fixture(kind)
    const id = source.id, inner = containingTable('inner', note.content.blocks)
    note.content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [containingTable('outer', [inner])] }).content
    const original = structuredClone(source)
    assert.equal(documentNoteTablePosition(source, host, permission).tableSelection.tableId, 'outer')
    const view = documentTableViewAtHit({ cell: { row: 0, columnIndex: 0 }, fragment: { tableId: 'inner', page: 3, repeatedHeader: true } })
    const focus = { host, tableSelection: view }
    assert.deepEqual(resolveDocumentNoteTableFocus(source, focus, permission), focus)
    assert.equal(resolveDocumentNoteTableFocus(source, focus, { ...permission, defaultAllow: false }), undefined)
    for (const invalid of [{ tableId: 'gone' }, { pageAffinity: -1 }, { range: { ...view.range, endRow: 2 } }]) {
      assert.equal(resolveDocumentNoteTableFocus(source, { host, tableSelection: { ...view, ...invalid } }, permission), undefined)
    }
    assert.equal(store.selectNoteObject(id, image, 4), true)
    const previous = store.get(id)
    assert.equal(store.selectNoteTable(id, focus, 3), false)
    assert.equal(store.selectNoteTable(id, focus, 4), true)
    const state = store.get(id)
    assert.equal(state.generation, previous.generation + 1)
    assert.equal(state.valid, false)
    assert.equal(state.noteObject, undefined)
    assert.deepEqual(state.location, location)
    assert.deepEqual(state.marks, {})
    state.noteTable.tableSelection.range.endRow++
    assert.deepEqual(store.get(id).noteTable, focus)
    const request = { source, type: 'note', kind, noteId: host.noteId, originHost: host, inputSession: store.get(id),
      tableSelection: view, toReference: false }
    const context = { source, host, session: store.get(id), permission, requireSession: true }
    assert.equal(documentNoteCanvasRequestCurrent(request, context), true)
    assert.equal(documentNoteCanvasRequestCurrent({ ...request, inputSession: state }, context), false)
    assert.equal(documentNoteCanvasRequestCurrent({ ...request, point: location.selection.anchor }, context), false)
    assert.equal(documentNoteCanvasRequestCurrent({ ...request, imageId: 'first' }, context), false)
    assert.equal(store.format(id, location, { italic: true }, 4), false)
    assert.equal(store.allowAdvance(id, location, 5, state.generation), false)
    assert.equal(store.completeInput(id, location, {}, 5, state.generation), false)
    assert.equal(store.selectNoteObject(id, image, 4), true)
    assert.equal(documentNoteArrivalCurrent(host, context.session, store.get(id), image.imageId), true)
    assert.equal(documentNoteCanvasRequestCurrent(request, { ...context, session: store.get(id) }), false)
    store.selectNoteTable(id, focus, 4)
    const before = store.get(id)
    assert.equal(store.revalidateModel(id, source), true)
    assert.equal(store.get(id).noteTable, undefined)
    assert.equal(store.completeInput(id, location, {}, 5, before.generation), false)
    assert.deepEqual(source, original)
    note.content.blocks.push(createParagraph('real'))
    assert.equal(resolveDocumentNoteTableFocus(source, focus, permission), undefined)
  })

  test(`${kind} preview traverses structured columns in author order with bounded UTF-16 output`, () => {
    const { source, host, note } = fixture(kind)
    const quote = { ...createParagraph(), type: 'quote', runs: [], children: [containingTable('root', [note.content.blocks[0]])] }
    const right = createParagraph('😀'.repeat(300))
    const columns = { ...createParagraph(), type: 'columns', runs: [], columns: { version: 1, gap: 20, horizontalPadding: 8,
      minHeight: 72, layout: 'fixed', responsive: 'shrink', columns: [quote, right].map((block, index) => ({
        id: `column-${index}`, widthRatio: 1, blocks: [block],
      })) } }
    note.content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [columns] }).content
    const before = structuredClone(source), result = documentNotePreview(source, kind, host.noteId, undefined, permission)
    assert.equal(result.text, '[图片]\n' + '😀'.repeat(247))
    assert.equal(result.truncated, true)
    assert.equal(documentNotePreview(source, kind, host.noteId, undefined, { ...permission, defaultAllow: false }), undefined)
    assert.deepEqual(source, before)
  })
}

function noteGridGesture() {
  const { host, source, note, store, location } = fixture('endnote')
  const table = createTable(1, 2)
  table.rows[0].cells.forEach((cell, index) => { cell.blocks = [note.content.blocks[index]] })
  note.content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [
    { ...createParagraph(), id: 't', type: 'table', metadata: { table }, runs: [] },
  ] }).content
  const area = { x: 20, y: 30, width: 160, height: 60, page: 0, depth: 0, host, tableId: 't', column: 0 }
  const fragment = { ...area, repeatedHeader: false, columnWidths: [80, 80], rows: [{ row: 0, id: 'r', y: 30, height: 60 }] }
  const cells = [0, 1].map(columnIndex => ({ ...area, x: 20 + columnIndex * 80, width: 80, row: 0, columnIndex, cellId: `cell${columnIndex}` }))
  const page = { index: 0, x: 0, y: 0, width: 200, height: 200 }
  const layout = { pages: [page], pageContent: [{ cells }], cells, tableFragments: [fragment] }
  const env = { host, source, layout, session: store.get(source.id), scale: 1, user: permission }
  const touch = createNoteTableTouch(), point = { x: 100, y: 60 }
  return { env, touch, point, page, store, location }
}

test('note table touch selects the slice, then the preceding owner on a seam and consumes an unresolved 450ms tap', () => {
  const { env, touch, point } = noteGridGesture()
  const original = structuredClone(env.source)
  assert.equal(touch.begin(env, 1, point, point, 0), true)
  assert.equal(touch.end(env, undefined, 10).view.kind, 'table')
  assert.equal(touch.begin(env, 2, point, point, 20), true)
  const cell = touch.end(env, 't', 30).view
  assert.equal(cell.kind, 'cell')
  assert.equal(cell.range.endColumn, 0)
  touch.begin(env, 3, point, point, 470)
  assert.equal(touch.end(env, 't', 480).unresolved, true)
  touch.begin(env, 4, point, point, 490)
  assert.equal(touch.end(env, 't', 500).view.kind, 'cell')
  assert.deepEqual(env.source, original)
})

test('note table corner preview retains the opposite endpoint and a pan never commits a cell', () => {
  const { env, touch, point, page } = noteGridGesture()
  touch.begin(env, 1, point, point, 0)
  const { key, view } = touch.end(env, 't', 2)
  const start = { x: 100, y: 90 }, end = { x: 150, y: 70 }
  assert.equal(touch.begin(env, 2, start, start, 10, { host: env.host, tableSelection: view }, key, page, true), true)
  const preview = touch.move(env, end, end, 25).preview
  assert.deepEqual(preview.range, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 })
  assert.equal(touch.end(env, 't', 30, preview).view.kind, 'table')
  touch.begin(env, 3, point, point, 50)
  assert.equal(touch.move(env, { x: 100, y: 90 }, undefined, 60).scroll.y, -30)
  assert.equal(touch.end(env, 't', 70).view, undefined)
})

test('note table touch rejects stale generations, changed identity, cancellation and read-only capture', () => {
  const { env, touch, point } = noteGridGesture()
  assert.equal(touch.begin({ ...env, user: { ...permission, readOnly: true } }, 1, point, point, 0), false)
  for (const change of [{ session: { ...env.session, generation: 13 } }, { session: { ...env.session, modelRevision: 9 } },
    { user: { ...permission, userId: 'another' } }, { scale: 2 }, { source: structuredClone(env.source) }]) {
    assert.equal(touch.begin(env, 1, point, point, 0), true)
    assert.equal(touch.end({ ...env, ...change }, 't', 20), undefined)
  }
  touch.begin(env, 2, point, point, 25)
  touch.reset()
  assert.equal(touch.end(env, undefined, 30), undefined)
})


test('touch release revalidates note, permission, drag endpoint and physical skeleton before publishing', () => {
  for (const mutation of ['readonly', 'replaced', 'page', 'otherHost', 'preview']) {
    const { env, touch, point, page } = noteGridGesture()
    touch.begin(env, 1, point, point, 0)
    const { key, view } = touch.end(env, 't', 2)
    const start = { x: 100, y: 90 }, end = { x: 150, y: 70 }
    touch.begin(env, 2, start, start, 10, { host: env.host, tableSelection: view }, key, page, true)
    const { preview } = touch.move(env, end, end, 25)
    if (mutation === 'readonly') env.user = { ...env.user, readOnly: true }
    if (mutation === 'replaced') env.layout.cells[1].cellId = 'replacement'
    if (mutation === 'page') env.layout.tableFragments[0].page++
    if (mutation === 'otherHost') env.layout.tableFragments[0].host = { ...env.host, noteId: 'other' }
    if (mutation === 'preview') preview.range.endColumn = 0
    assert.equal(touch.end(env, 't', 40, preview), undefined)
    assert.equal(touch.pointer, undefined)
  }
})

test('note table slice rebinding keeps explicit page and host through entry and column changes', () => {
  const { env, touch, point } = noteGridGesture(), strip = env.layout.tableFragments[0]
  touch.begin(env, 1, point, point, 0)
  const { key, view } = touch.end(env, 't', 5), focus = { host: env.host, tableSelection: view }
  assert.equal(rebindNoteTableSlice({ tableFragments: [] }, env.layout, focus, key), key)
  const moved = { ...strip, column: 3 }, foreign = { ...strip, host: { ...env.host, noteId: 'other' } }
  const otherPage = { ...strip, page: 1 }
  const next = { tableFragments: [foreign, otherPage, moved] }
  assert.equal(JSON.parse(rebindNoteTableSlice(env.layout, next, focus, key))[4], 3)
  next.tableFragments.pop()
  assert.equal(rebindNoteTableSlice(env.layout, next, focus, key), undefined)
  assert.equal(view.pageAffinity, 0)
})


test('object-only note tables format, pin, merge and restore original image cells without adding any text', () => {
  const { env: { source, host } } = noteGridGesture()
  const local = documentModelForBlockHost(source, host, true), before = structuredClone(source)
  const table = () => local.blocks[0].metadata.table
  const ids = table().rows[0].cells.map(cell => cell.id)
  let view = { ...documentNoteTablePosition(source, host, permission).tableSelection, pageAffinity: 0 }
  const apply = command => { view = applyDocumentNoteTableCommand(local, view, command, permission) }
  apply({ id: 'doc.command.table-set-vertical-align', value: 'bottom' })
  apply({ id: 'doc.command.table-set-header-row-count', count: 1 })
  apply({ id: 'doc.command.table-resize-column', column: 1, width: 84 })
  assert.equal(table().columnWidths[1], 84)
  assert.equal(table().headerRowCount, 1)
  assert.equal(table().rows[0].cells[1].style.verticalAlign, 'bottom')
  apply({ id: 'doc.command.table-merge-cells' })
  assert.equal(view.kind, 'cell')
  assert.equal(view.pageAffinity, 0)
  assert.deepEqual(table().rows[0].cells[0].blocks.map(block => block.id), ['first', 'second'])
  apply({ id: 'doc.command.table-unmerge-cells' })
  assert.equal(view.kind, 'table')
  assert.deepEqual(table().rows[0].cells.map(cell => cell.id), ids)
  assert.deepEqual(table().rows[0].cells.map(cell => cell.blocks[0].id), ['first', 'second'])
  assert.deepEqual(source, before)
  assert.deepEqual(textTargets(local), [])
  applyDocumentBlockHostModel(source, host, local)
  assert.deepEqual(source.blocks, before.blocks)
  assert.equal(source.endnotes[host.noteId].content.blocks[0].metadata.table.headerRowCount, 1)
})

test('stale, cross-target, text-only and forbidden table commands cannot change a note', () => {
  const { env: { source, host } } = noteGridGesture(), local = documentModelForBlockHost(source, host, true)
  const original = structuredClone(local), view = documentNoteTablePosition(source, host, permission).tableSelection
  const change = { id: 'doc.command.table-set-background', color: '#abc123' }
  assert.equal(documentNoteTableCommandState(local, view, change, permission).available, true)
  for (const user of [{ ...permission, readOnly: true }, { ...permission, defaultAllow: false }]) {
    assert.equal(documentNoteTableCommandState(local, view, change, user).available, false)
    assert.throws(() => applyDocumentNoteTableCommand(local, view, change, user))
  }
  for (const command of [{ ...change, tableId: 'other' }, { ...change, range: { ...view.range, endColumn: 0 } },
    { id: 'doc.command.table-set-cell-text', text: 'lost', row: 0, column: 0 }, { id: 'doc.command.table-delete' },
    { id: 'doc.command.table-set-header-row-count', count: 2 }, { id: 'doc.command.table-set-border-width', width: -1 }]) {
    assert.throws(() => applyDocumentNoteTableCommand(local, view, command, permission))
  }
  assert.deepEqual(local, original)
})

test('a table renewal consumes only the matching old range and single revision ticket', () => {
  const { env: { source, host }, store, location } = noteGridGesture()
  const focus = documentNoteTablePosition(source, host, permission), id = source.id
  store.selectNoteTable(id, focus, 4)
  const generation = store.get(id).generation
  const next = { host, tableSelection: { ...focus.tableSelection, kind: 'cell' } }
  store.invalidate(id)
  assert.equal(store.renewNoteObject(id, { host, imageId: 'first' }, 5, generation), false)
  assert.equal(store.renewNoteTable(id, next, focus, 5, generation), false)
  assert.equal(store.renewNoteTable(id, focus, next, 6, generation), false)
  assert.equal(store.renewNoteTable(id, focus, { ...next, host: { ...host, noteId: 'other' } }, 5, generation), false)
  assert.equal(store.renewNoteTable(id, focus, next, 5, generation), true)
  next.tableSelection.range.startRow = 30
  assert.equal(store.get(id).noteTable.tableSelection.range.startRow, 0)
  assert.equal(store.get(id).valid, false)
  assert.deepEqual(store.get(id).location, location)
  assert.equal(store.renewNoteTable(id, focus, next, 5, generation), false)
  store.invalidate(id)
  store.clearMarks(id)
  assert.equal(store.renewNoteTable(id, next, next, 6, generation + 1), false)
})


test('note grid drag validates the physical anchor, final owner, host and focus generation independently', () => {
  const { env, store } = noteGridGesture(), { host, layout, source } = env
  const left = { x: 40, y: 55 }, right = { x: 150, y: 55 }
  const hit = hitTestDocumentTable(layout, right.x, right.y), focus = { host, tableSelection: documentTableViewAtHit(hit) }
  store.selectNoteTable(source.id, focus, 4)
  env.session = store.get(source.id)
  const drag = createNoteTableDrag(env, 9, right, hit)
  assert.equal(drag.current(env, focus), true)
  assert.equal(drag.current({ ...env, session: { ...env.session, generation: 82 } }, focus), false)
  assert.equal(drag.current({ ...env, user: { ...permission, defaultAllow: false } }, focus), false)
  assert.equal(drag.current({ ...env, host: { ...host, noteId: 'other' } }, focus), false)
  assert.equal(drag.range(env, right, false), undefined)
  const preview = drag.range(env, left, false)
  assert.equal(preview.view.kind, 'table')
  assert.deepEqual(preview, drag.range(env, left, true))
  layout.cells[0].cellId = 'new'
  assert.equal(drag.range(env, left, true), undefined)
  layout.cells[1].colSpan = 2
  assert.equal(drag.current(env, focus), false)
})

test('note keyboard extends and contracts against a physical cell without materializing any text endpoint', () => {
  const { env: { source, host, layout } } = noteGridGesture()
  const model = documentModelForBlockHost(source, host), original = structuredClone(model)
  const view = documentTableViewAtHit(hitTestDocumentTable(layout, 40, 55))
  const expand = navigateDocumentTableView(model, view, 'right', true)
  assert.equal(expand.view.kind, 'table')
  const target = documentTableKeyboardDestination(layout, { tableSelection: expand.view }, expand.cursor.focus, layout.tableFragments[0])
  assert.equal(target.cell.columnIndex, 1)
  const shrink = navigateDocumentTableView(model, expand.view, 'left', true, false, expand.cursor)
  assert.deepEqual(shrink.view.range, view.range)
  assert.equal('selection' in shrink, false)
  assert.deepEqual(model, original)
  assert.deepEqual(textTargets(model), [])
})

test('note ribbon uses object targets and disables stale commands before dispatch', () => {
  const { env: { source, host }, location } = noteGridGesture()
  const model = documentModelForBlockHost(source, host), noteTable = documentNoteTablePosition(source, host, permission).tableSelection
  const context = { model, noteTable, selection: location.selection, mode: 'traditional', permission, floatingToolbarOpen: false }
  const items = createDocumentTableRibbon(context).groups.flatMap(group => group.items)
  assert.equal(items.some(item => item.id === 'doc-table-sort'), false)
  const insert = items.find(item => item.id === 'doc-table-insert')
  assert.deepEqual(insert.children.map(item => item.id), ['doc-table-row-before', 'doc-table-row-after', 'doc-table-column-before', 'doc-table-column-after'])
  assert.ok(insert.children.every(item => !item.disabled && item.params.tableId === 't' && !('selection' in item.params) && !('host' in item.params)))
  const deletion = items.find(item => item.id === 'doc-table-delete')
  assert.equal(deletion.disabled, false)
  assert.deepEqual(deletion.children.map(item => item.id), ['doc-table-delete-rows', 'doc-table-delete-columns', 'doc-table-delete-table'])
  assert.deepEqual(deletion.children.map(item => !!item.disabled), [true, true, false])
  assert.equal(items.find(item => item.id === 'doc-table-column-type').disabled, false)
  const header = items.find(item => item.id === 'doc-table-header')
  assert.equal(header.params.tableId, noteTable.tableId)
  assert.equal('host' in header.params || 'selection' in header.params, false)
  const stale = { id: header.commandId, ...header.params, tableId: 'other' }
  assert.equal(documentNoteTableCommandState(model, noteTable, stale, permission).available, false)
  assert.throws(() => applyDocumentNoteTableCommand(model, noteTable, stale, permission))
  const disabled = createDocumentTableRibbon({ ...context, noteTableDisabled: true }).groups.flatMap(group => group.items)
  assert.equal(disabled.find(item => item.id === 'doc-table-header').disabledReason, '当前注释表格不可编辑')
})


for (const kind of ['image', 'table']) for (const pending of [false, true]) {
  test(`clear ${kind} note focus revokes renewals and leaves text inert, pending=${pending}`, () => {
    const { env, store, location } = noteGridGesture(), { source, host } = env, id = source.id
    const table = documentNoteTablePosition(source, host, permission), image = { host, imageId: 'first' }
    const original = structuredClone(source)
    assert.equal(store.clearNoteFocus('unknown'), false)
    assert.equal(store.clearNoteFocus(id), false)
    if (kind === 'image') store.selectNoteObject(id, image, 4)
    else store.selectNoteTable(id, table, 4)
    const before = store.get(id)
    if (pending) store.invalidate(id)
    assert.equal(store.clearNoteFocus(id), true)
    const after = store.get(id)
    assert.deepEqual(after, { location, valid: false, generation: before.generation + 1, marks: {}, modelRevision: 4, noteFocusCleared: true })
    assert.equal(documentNoteClearCurrent(before, after), true)
    assert.equal(documentNoteClearCurrent(before, { ...after, generation: after.generation + 2 }), false)
    assert.equal(documentNoteClearCurrent(before, { ...after, modelRevision: 5 }), false)
    assert.equal(documentNoteClearCurrent(before, { ...after, noteObject: image }), false)
    assert.equal(documentNoteClearCurrent(before, { ...after, location: { ...location, host } }), false)
    assert.equal(store.clearNoteFocus(id), false)
    assert.equal(store.renewNoteObject(id, image, 5, before.generation), false)
    assert.equal(store.renewNoteTable(id, table, table, 5, before.generation), false)
    assert.equal(store.format(id, location, { bold: true }, 4), false)
    assert.equal(store.completeInput(id, location, {}, 5, after.generation), false)
    assert.equal(store.allowAdvance(id, location, 5, after.generation), false)
    assert.equal(store.canSelectNote(id, 4, before.generation), false)
    assert.equal(store.canSelectNote(id, 5, after.generation), false)
    assert.equal(store.canSelectNote(id, 4, after.generation), true)
    const request = { source, type: 'note', kind: host.noteKind, noteId: host.noteId, tableSelection: table.tableSelection, toReference: false, inputSession: after }
    assert.equal(documentNoteCanvasRequestCurrent(request, { source, session: after, requireSession: true, permission }), true)
    assert.equal(documentNoteCanvasRequestCurrent({ ...request, inputSession: before }, { source, session: after, requireSession: true, permission }), false)
    assert.equal(store.selectNoteTable(id, table, 4), true)
    assert.equal(store.get(id).noteFocusCleared, undefined)
    assert.equal(store.clearNoteFocus(id), true)
    assert.equal(store.selectNoteObject(id, image, 4), true)
    assert.equal(store.clearNoteFocus(id), true)
    const generation = store.get(id).generation
    store.invalidate(id)
    assert.equal(store.canSelectNote(id, 4, generation), false)
    assert.equal(store.selectNoteObject(id, image, 4), false)
    assert.deepEqual(store.get(id).location, location)
    assert.deepEqual(source, original)
  })
}


test('multiple coincident note markers retain identity on separate visual rows above an inline picture', () => {
  const marks = ['one', 'two', 'three'].map(markerId => ({ markerId, noteKind: 'endnote', noteId: 'note', label: 'XI', offset: 0, noteReferenceCount: 0 }))
  const metric = measureDocumentNoteImageLabel(undefined, { measure: text => text.length * 8 }, marks, 32)
  const image = { width: 26, height: 20, wrappingStyle: 'inline' }
  const plan = documentNotePictureMetrics(image, 32, 100, metric)
  assert.equal(plan.box.width, 26)
  assert.equal(plan.labelWidth, 0)
  assert.equal(plan.occupied, metric.height + plan.box.height)
  const placed = { x: 40, y: 64, noteBodyLabel: metric.place(0, -metric.height, plan.labelHeight) }
  const rows = documentNoteBlockLabels(placed).map(item => item.glyph)
  assert.deepEqual(rows.map(item => item.note.markerId), ['one', 'two', 'three'])
  assert.deepEqual(rows.map(item => item.x), [40, 56, 40])
  assert.ok(rows[0].y + rows[0].height <= rows[2].y + 1e-6)
  assert.ok(rows[2].y + rows[2].height <= placed.y + 1e-6)
  const wide = measureDocumentNoteImageLabel(undefined, { measure: text => text.length * 8 }, marks, 86)
  assert.equal(documentNotePictureMetrics(image, 86, 100, wide).labelWidth, 48)
})

test('square and top-bottom picture wrapping move the body marker outside the picture obstacle', () => {
  const label = measureDocumentNoteImageLabel({ noteKind: 'footnote', noteId: 'a', label: '1' }, { measure: () => 6 })
  const box = { x: 30, y: 15, width: 42, height: 50 }
  const picture = { ...box, wrappingStyle: 'wrapSquare', distances: { top: 0, right: 8, bottom: 5, left: 0 } }
  assert.equal(documentFloatingNoteLabel(picture, box, 30, 15, 120, label).x, 80)
  const below = documentFloatingNoteLabel({ ...picture, wrappingStyle: 'wrapTopAndBottom' }, box, 30, 15, 120, label)
  assert.equal(below.y, 70)
  assert.equal(below.height, 55 + label.height)
  assert.equal(documentFloatingNoteLabel(picture, box, 30, 15, 54, label).y, 70)
})


for (const row of [false, true]) test(`note table ${row ? 'row' : 'column'} moves retain pictures and partial deletion clears only the removed drawing`, () => {
  const { source, host } = noteGridGesture().env
  const note = source.endnotes[host.noteId], table = note.content.blocks[0].metadata.table
  if (row) {
    const cells = table.rows[0].cells, vertical = createTable(2, 1)
    vertical.rows.forEach((item, index) => { item.cells[0].blocks = cells[index].blocks })
    note.content.blocks[0].metadata.table = vertical
  }
  source.drawingState = { version: 1, revision: 3, groups: [], rootOrder: ['first', 'second'].map(id => ({ kind: 'image', id })) }
  const local = documentModelForBlockHost(source, host, true), before = structuredClone(source)
  const contents = () => local.blocks[0].metadata.table.rows.flatMap(item => item.cells.map(cell => cell.blocks[0].id))
  let view = { tableId: 't', pageAffinity: 2, kind: row ? 'row' : 'column', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } }
  const move = row ? { id: 'doc.command.table-move-rows', toRow: 1, position: 'after' }
    : { id: 'doc.command.table-move-columns', toColumn: 1, position: 'after' }
  const remove = { id: row ? 'doc.command.table-delete-rows' : 'doc.command.table-delete-columns' }
  const type = { id: 'doc.command.table-set-column-type', config: { type: 'number' } }
  assert.equal(documentNoteTableCommandState(local, view, { ...move, count: 2 }, permission).available, false)
  assert.throws(() => applyDocumentNoteTableCommand(local, view, { ...move, [row ? 'fromRow' : 'fromColumn']: 1 }, permission))
  assert.throws(() => applyDocumentNoteTableCommand(local, view, { ...type, column: 1 }, permission))
  view = applyDocumentNoteTableCommand(local, view, type, permission)
  view = applyDocumentNoteTableCommand(local, view, move, permission)
  assert.deepEqual(contents(), ['second', 'first'])
  assert.equal(view.range[row ? 'startRow' : 'startColumn'], 1)
  assert.equal(view.pageAffinity, undefined)
  assert.equal(local.blocks[0].metadata.table.columnTypes[row ? 0 : 1].type, 'number')
  const tracked = structuredClone(local)
  tracked.metadata.documentRevisions = { version: 1, tracking: true, changes: [], unresolved: [] }
  assert.equal(documentNoteTableCommandState(tracked, view, remove, permission).available, false)
  assert.throws(() => applyDocumentNoteTableCommand(tracked, view, remove, permission))
  assert.throws(() => applyDocumentNoteTableCommand(local, view, remove, { ...permission, readOnly: true }))
  view = applyDocumentNoteTableCommand(local, view, remove, permission)
  assert.deepEqual(contents(), ['second'])
  assert.equal(view.range[row ? 'startRow' : 'startColumn'], 0)
  assert.equal(documentNoteTableCommandState(local, view, remove, permission).available, false)
  assert.throws(() => applyDocumentNoteTableCommand(local, view, remove, permission))
  assert.deepEqual(source, before)
  applyDocumentBlockHostModel(source, host, local)
  assert.deepEqual(source.drawingState.rootOrder, [{ kind: 'image', id: 'second' }])
  assert.equal(source.drawingState.revision, 4)
  assert.deepEqual(source.blocks, before.blocks)
  assert.deepEqual(textTargets(local), [])
  assert.deepEqual(resolveDocumentNoteTableFocus(source, { host, tableSelection: view }, permission)?.tableSelection, view)
})


test('a note header selection and drop keep source slots and never call text navigation', () => {
  const { env } = noteGridGesture(), local = documentModelForBlockHost(env.source, env.host, true)
  const first = documentTableAxisView(local, 't', 'column', 0, 0)
  const both = documentTableAxisView(local, 't', 'column', 1, 0, first)
  assert.equal(both.kind, 'column')
  assert.deepEqual(both.range, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 })
  assert.equal(documentTableHeaderCanReorder(both, 't', 'column', 0), false)
  assert.equal(documentTableHeaderCanReorder(first, 't', 'column', 0), true)
  const fragment = env.layout.tableFragments[0]
  const drop = documentTableHeaderDrop(fragment, 'column', { x: 160, y: 20 })
  assert.equal(drop.index, 1)
  assert.equal(documentTableDropChangesOrder(0, 0, drop), true)
  const move = { id: 'doc.command.table-move-columns', tableId: 't', range: first.range, fromColumn: 0, count: 1,
    toColumn: drop.index, position: drop.before ? 'before' : 'after' }
  assert.equal(documentNoteTableCommandState(local, first, move, permission).available, true)
  const protectedNote = structuredClone(local)
  protectedNote.metadata.documentReviewProtection = { edit: 'trackedChanges', enforcement: '1' }
  assert.equal(documentNoteTableCommandState(protectedNote, first, move, permission).available, false)
  const next = applyDocumentNoteTableCommand(local, first, move, permission)
  assert.equal(next.range.startColumn, 1)
  assert.equal('anchor' in next, false)
  assert.deepEqual(textTargets(local), [])
})

test('a note header gesture expires after blur and refocus even at the same structural selection', () => {
  const { env } = noteGridGesture(), local = documentModelForBlockHost(env.source, env.host)
  const focus = { host: env.host, tableSelection: documentTableAxisView(local, 't', 'row', 0, 0) }
  const session = { ...env.session, valid: false, noteTable: focus }
  const begin = { ...env, session }, current = captureNoteHeaderGesture(begin, focus, true)
  assert.equal(current(begin, structuredClone(focus)), true)
  assert.equal(current({ ...begin, scale: 2 }, focus), false)
  assert.equal(current({ ...begin, user: { ...env.user, userId: 'changed' } }, focus), false)
  assert.equal(current({ ...begin, source: structuredClone(begin.source) }, focus), false)
  for (const patch of [{ valid: true }, { noteFocusCleared: true }, { generation: session.generation + 2 },
    { modelRevision: session.modelRevision + 1 }, { noteTable: undefined }]) {
    assert.equal(current({ ...begin, session: { ...session, ...patch } }, focus), false)
  }
  assert.equal(current({ ...begin, session: undefined }, focus), false)
  assert.equal(captureNoteHeaderGesture({ ...begin, session: undefined }, focus, true), undefined)
})


test('a note marker skips narrow gaps and repeats collision resolution below earlier wraps', () => {
  const box = { x: 40, y: 0, width: 20, height: 40, wrappingStyle: 'wrapSquare', wrapSide: 'both' }
  const lower = { ...box, x: 0, y: 45, width: 120, height: 15, wrappingStyle: 'wrapTopAndBottom' }
  const label = { width: 48, height: 12 }
  for (const obstacles of [[box, lower], [lower, box]]) {
    assert.deepEqual(documentNoteLabelBand(0, 0, 100, label, obstacles), { x: 0, y: 60, width: 100, height: 72 })
    assert.deepEqual(documentNoteLabelBand(0, 0, 130, label, obstacles), { x: 60, y: 0, width: 70, height: 12 })
    const marker = documentFloatingNoteLabel({ wrappingStyle: 'wrapSquare' }, { x: 60, y: 0, width: 70, height: 20 },
      0, 0, 130, label, obstacles)
    assert.deepEqual(marker, { x: 60, y: 20, height: 32 })
    const inline = documentNotePictureMetrics({ width: 32, height: 16 }, 130, 200, { ...label, rows: 1 })
    assert.equal(documentInlineNotePictureBand(0, 0, 130, inline, label, obstacles).y, 60)
    assert.equal(documentInlineNotePictureBand(0, 0, 130, inline, undefined, obstacles).y, 0)
  }
})

test('a cell marker on the second picture clears the first picture wrap without shifting the floating anchor', () => {
  const { note } = fixture(), [first, second] = note.content.blocks
  for (const block of [first, second]) { block.style.spaceBefore = 0; block.style.spaceAfter = 0 }
  Object.assign(first.metadata.image, { wrappingStyle: 'wrapTopAndBottom', height: 50 })
  Object.assign(second.metadata.image, { wrappingStyle: 'wrapSquare', height: 30 })
  const result = measureDocumentBlockCollections([[first, second]], { tableCellId: 'cell', width: 120,
    markers: new Map(), measurer: { measure: () => 6 }, display: { leadingLabels: new Map([
      [second.id, { noteKind: 'footnote', noteId: 'n', label: '2' }],
    ]) } })
  const marker = documentNoteBlockLabel(result.dividers.find(item => item.blockId === second.id))
  assert.equal(result.images[1].y, 0)
  assert.equal(marker.glyph.y, 50)
  assert.equal(result.height, marker.glyph.y + marker.glyph.height)
  assert.equal(result.lines.length, 0)
})


for (const axis of ['row', 'column']) for (const position of ['before', 'after']) {
  test(`note insert ${axis} ${position} transfers input to a real cell in a single generation`, () => {
    const { env: { source, host }, store } = noteGridGesture(), id = source.id
    const local = documentModelForBlockHost(source, host, true), before = structuredClone(source)
    const focus = documentNoteTablePosition(source, host, permission), view = structuredClone(focus.tableSelection)
    const command = { id: `doc.command.table-insert-${axis}`, position }
    store.selectNoteTable(id, focus, 4)
    const generation = store.get(id).generation
    assert.equal(documentNoteTableCommandState(local, view, command, permission).available, true)
    assert.throws(() => applyDocumentNoteTableCommand(local, view, command, permission))
    const result = applyDocumentNoteTableEdit(local, view, command, permission)
    assert.deepEqual(view, focus.tableSelection)
    assert.deepEqual(source, before)
    assert.equal(result.kind, 'text')
    const target = result.selection.focus, rows = local.blocks[0].metadata.table.rows
    assert.equal(target.row, axis === 'row' && position === 'after' ? 1 : 0)
    assert.equal(target.col, axis === 'column' && position === 'after' ? 2 : 0)
    assert.equal(rows[target.row].cells[target.col].blocks[0].id, target.cellBlockId)
    assert.equal(target.offset, 0)
    assert.deepEqual(result.selection.anchor, target)
    assert.equal(textTargets(local).length, 2)
    applyDocumentBlockHostModel(source, host, local)
    assert.equal(documentNoteTablePosition(source, host, permission), undefined)
    assert.deepEqual(source.blocks, before.blocks)
    assert.deepEqual(textTargets(documentModelForBlockHost(source, host)), textTargets(local))
    store.invalidate(id)
    assert.equal(store.renewNoteTableEdit(id, focus, result, 6, generation), false)
    assert.equal(store.renewNoteTableEdit(id, focus, result, 5, generation), true)
    const session = store.get(id)
    assert.deepEqual(session.location, { kind: 'body', host, selection: result.selection })
    assert.equal(session.valid, true)
    assert.equal(session.noteTable, undefined)
    assert.deepEqual(session.marks, {})
    assert.equal(session.generation, generation + 1)
    result.selection.focus.offset = 99
    assert.equal(store.get(id).location.selection.focus.offset, 0)
    assert.equal(store.renewNoteTableEdit(id, focus, result, 5, generation), false)
  })
}

test('insertion inside an image-only span does not manufacture a paragraph in the original cell', () => {
  const { env: { source, host } } = noteGridGesture(), local = documentModelForBlockHost(source, host, true)
  const cells = local.blocks[0].metadata.table.rows[0].cells
  cells[0].colSpan = 2
  cells[0].blocks.push(...cells.pop().blocks)
  const view = { tableId: 't', kind: 'column', pageAffinity: 3, range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } }
  const result = applyDocumentNoteTableEdit(local, view, { id: 'doc.command.table-insert-column', position: 'after', count: 1 }, permission)
  assert.equal(result.kind, 'table')
  assert.equal(result.tableSelection.pageAffinity, undefined)
  assert.deepEqual(result.tableSelection.range, view.range)
  assert.deepEqual(textTargets(local), [])
  assert.equal(local.blocks[0].metadata.table.rows[0].cells[0].colSpan, 3)
})

for (const kind of ['table', 'image', 'clear']) test(`deleting a note table yields ${kind} without a dummy body caret`, () => {
  const { env: { source, host }, store, location } = noteGridGesture(), id = source.id
  const blocks = source.endnotes[host.noteId].content.blocks
  const image = name => ({ ...structuredClone(blocks[0].metadata.table.rows[0].cells[0].blocks[0]), id: name })
  const order = ['first', 'second']
  if (kind !== 'clear') { blocks.push(image('outside')); order.push('outside') }
  if (kind === 'table') {
    const table = createTable(1, 1)
    table.rows[0].cells[0].blocks = [image('inside')]; order.push('inside')
    blocks.push({ ...createParagraph(), type: 'table', id: 'other', metadata: { table }, runs: [] })
  }
  source.drawingState = { version: 1, revision: 3, groups: [], rootOrder: order.map(id => ({ kind: 'image', id })) }
  const local = documentModelForBlockHost(source, host, true), focus = documentNoteTablePosition(source, host, permission)
  const previous = structuredClone(source)
  store.selectNoteTable(id, focus, 4)
  const generation = store.get(id).generation
  const result = applyDocumentNoteTableEdit(local, focus.tableSelection, { id: 'doc.command.table-delete' }, permission)
  assert.deepEqual(source, previous)
  assert.equal(result.kind, kind)
  assert.deepEqual(textTargets(local), [])
  applyDocumentBlockHostModel(source, host, local)
  assert.deepEqual(source.blocks, previous.blocks)
  assert.deepEqual(source.drawingState?.rootOrder ?? [], order.slice(2).map(id => ({ kind: 'image', id })))
  assert.deepEqual(textTargets(documentModelForBlockHost(source, host)), [])
  store.invalidate(id)
  assert.equal(store.renewNoteTableEdit(id, focus, result, 5, generation), true)
  const current = store.get(id)
  assert.equal(current.valid, false)
  assert.deepEqual(current.location, location)
  assert.equal(current.modelRevision, 5)
  assert.equal(current.generation, generation + 1)
  if (kind === 'table') {
    assert.equal(current.noteTable.tableSelection.tableId, 'other')
    assert.deepEqual(resolveDocumentNoteTableFocus(source, current.noteTable, permission), current.noteTable)
    result.tableSelection.range.startRow = 77
    assert.equal(store.get(id).noteTable.tableSelection.range.startRow, 0)
  } else if (kind === 'image') {
    assert.deepEqual(current.noteObject, { host, imageId: 'outside' })
    assert.deepEqual(resolveDocumentNoteObjectFocus(source, current.noteObject, permission), current.noteObject)
  } else {
    assert.equal(current.noteFocusCleared, true)
    assert.equal(current.noteTable ?? current.noteObject, undefined)
    assert.deepEqual(source.endnotes[host.noteId].content.blocks, [])
    assert.equal(store.completeInput(id, location, {}, 6, current.generation), false)
  }
})

test('rejected insertions and deletion are atomic and a replacement selection revokes a pending result', () => {
  const { env: { source, host }, store, location } = noteGridGesture(), id = source.id
  const local = documentModelForBlockHost(source, host, true), before = structuredClone(local)
  const view = { kind: 'cell', tableId: 't', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } }
  const insert = { id: 'doc.command.table-insert-column', position: 'after' }
  for (const invalid of [{ ...insert, column: 1 }, { ...insert, count: 0 }, { ...insert, count: 512 },
    { ...insert, position: undefined }, { id: 'doc.command.table-delete', tableId: 'other' }]) {
    assert.equal(documentNoteTableCommandState(local, view, invalid, permission).available, false)
    assert.throws(() => applyDocumentNoteTableEdit(local, view, invalid, permission))
  }
  assert.throws(() => applyDocumentNoteTableEdit(local, view, { id: 'doc.command.table-delete' }, { ...permission, readOnly: true }))
  assert.deepEqual(local, before)
  const focus = { host, tableSelection: view }
  const result = applyDocumentNoteTableEdit(local, view, insert, permission)
  for (const blur of [true, false]) {
    store.select(id, location, 4); store.selectNoteTable(id, focus, 4)
    const generation = store.get(id).generation
    store.invalidate(id)
    assert.equal(store.renewNoteTableEdit(id, { ...focus, host: { ...host, noteId: 'other' } }, result, 5, generation), false)
    if (blur) store.clearNoteFocus(id)
    else store.select(id, location, 5)
    const current = store.get(id)
    assert.equal(store.renewNoteTableEdit(id, focus, result, 5, generation), false)
    assert.deepEqual(store.get(id), current)
  }
})


test('a note table context request retains selected cells and matching headers across physical copies', () => {
  const { env: { source, host, layout } } = noteGridGesture()
  const scoped = documentModelForBlockHost(source, host), whole = documentNoteTablePosition(source, host, permission).tableSelection
  const first = documentTableAxisView(scoped, 't', 'column', 0, 0)
  const fragment = { ...layout.tableFragments[0], page: 5, repeatedHeader: true }
  const inside = { cell: { ...layout.cells[0], page: 5 }, fragment }
  assert.equal(documentTableContextContains(first, inside), true)
  assert.equal(documentTableContextContains(first, { ...inside, cell: layout.cells[1] }), false)
  assert.equal(documentTableHeaderContextContains(first, 't', 'column', 0), true)
  assert.equal(documentTableHeaderContextContains(first, 't', 'column', 1), false)
  assert.equal(documentTableHeaderContextContains(first, 't', 'row', 0), false)
  assert.equal(documentTableHeaderContextContains(whole, 't', 'row', 0), true)
  assert.equal(documentTableHeaderContextContains(whole, 't', 'column', 1), true)
  assert.equal(documentTableHeaderContextContains(whole, 'other', 'column', 0), false)
})

test('context menu accepts only the original selection or the requested synchronous focus handoff', () => {
  const { env: { source, host }, store } = noteGridGesture(), id = source.id
  const focus = documentNoteTablePosition(source, host, permission), before = store.get(id)
  assert.equal(documentNoteTableContextCurrent(focus, before, before), false)
  store.selectNoteTable(id, focus, 4)
  const selected = store.get(id)
  assert.equal(documentNoteTableContextCurrent(focus, before, selected), true)
  assert.equal(documentNoteTableContextCurrent(focus, selected, selected), true)
  const view = documentTableAxisView(documentModelForBlockHost(source, host), 't', 'column', 1, 0)
  const column = { host, tableSelection: view }
  store.selectNoteTable(id, column, 4)
  assert.equal(documentNoteTableContextCurrent(column, selected, store.get(id)), true)
  assert.equal(documentNoteTableContextCurrent(column, before, store.get(id)), false)
  store.selectNoteTable(id, focus, 4)
  assert.equal(documentNoteTableContextCurrent(focus, selected, store.get(id)), false)
  assert.equal(documentNoteTableContextCurrent(focus, selected, { ...selected, modelRevision: 5 }), false)
  assert.equal(documentNoteTableContextCurrent(focus, before, { ...selected, valid: true }), false)
  assert.equal(documentNoteTableContextCurrent(focus, before, undefined), false)
  assert.equal(documentNoteTableContextCurrent(focus, undefined, undefined), true)
})


for (const authored of ['native', 'inserted']) test(`split ${authored} image span hands input to a real cell and undo retires it`, () => {
  const { env: { source, host }, store } = noteGridGesture(), id = source.id
  const local = documentModelForBlockHost(source, host, true)
  let view = documentNoteTablePosition(source, host, permission).tableSelection
  if (authored === 'native') {
    const cells = local.blocks[0].metadata.table.rows[0].cells
    cells[0].colSpan = 2
    cells[0].blocks.push(...cells.pop().blocks)
  } else {
    view = applyDocumentNoteTableCommand(local, view, { id: 'doc.command.table-merge-cells' }, permission)
    const inserted = applyDocumentNoteTableEdit(local, view, {
      id: 'doc.command.table-insert-column', position: 'after', column: 0, count: 1,
    }, permission)
    assert.equal(inserted.kind, 'table')
    view = inserted.tableSelection
  }
  const snapshot = structuredClone(source), before = structuredClone(local)
  applyDocumentBlockHostModel(snapshot, host, structuredClone(local))
  assert.deepEqual(textTargets(local), [])
  const command = { id: 'doc.command.table-unmerge-cells' }, focus = { host, tableSelection: view }
  assert.equal(documentNoteTableCommandState(local, view, command, permission).available, true)
  assert.throws(() => applyDocumentNoteTableCommand(local, view, command, permission), /文字编辑/u)
  assert.deepEqual(local, before)
  store.selectNoteTable(id, focus, 4)
  const generation = store.get(id).generation
  const result = applyDocumentNoteTableEdit(local, view, command, permission)
  assert.equal(result.kind, 'text')
  const cells = local.blocks[0].metadata.table.rows[0].cells
  assert.deepEqual(cells.flatMap(cell => cell.blocks.filter(block => block.type === 'image').map(block => block.id)), ['first', 'second'])
  assert.equal(cells.length, authored === 'native' ? 2 : 3)
  if (authored === 'inserted') assert.equal(cells[2].blocks[0].id, 'second')
  const point = { blockId: 't', row: 0, col: 1, cellBlockId: cells[1].blocks[0].id, offset: 0 }
  assert.deepEqual(result.selection, { anchor: point, focus: point })
  applyDocumentBlockHostModel(source, host, local)
  assert.deepEqual(textTargets(documentModelForBlockHost(source, host)), [{ blockId: 't', row: 0, col: 1, cellBlockId: point.cellBlockId }])
  store.invalidate(id)
  assert.equal(store.renewNoteTableEdit(id, focus, result, 5, generation), true)
  const active = store.get(id)
  assert.ok(active.valid)
  assert.deepEqual(active.location.host, host)
  assert.deepEqual(active.location.selection, result.selection)
  assert.equal(store.revalidateModel(id, snapshot, source), true)
  assert.equal(store.get(id).valid, false)
  assert.deepEqual(store.get(id).location, active.location)
})

for (const guard of ['marker', 'group', 'tracking']) test(`note table removal protects ${guard} before publication`, () => {
  const { env: { source, host } } = noteGridGesture()
  const local = documentModelForBlockHost(source, host, true)
  const view = documentNoteTablePosition(source, host, permission).tableSelection
  if (guard === 'marker') local.blocks[0].metadata.officeNoteBodyMarkers = { version: 1, kind: 'endnote', markers: [{
    id: 'explicit', offset: 0, noteReferenceCount: 0, source: { version: 1, sourceXml: '<w:endnoteRef/>',
      sourceFormat: { version: 1, propertiesXml: '<w:rPr/>', namespaces: {} } },
  }] }
  if (guard === 'tracking') local.metadata.documentRevisions = { version: 1, tracking: true, changes: [], unresolved: [] }
  if (guard === 'group') local.drawingState = { version: 1, revision: 1, rootOrder: [{ kind: 'group', id: 'pair' }],
    groups: [{ id: 'pair', members: ['first', 'second'].map(id => ({ kind: 'image', id })) }] }
  const before = structuredClone(local), command = { id: 'doc.command.table-delete' }
  assert.equal(documentNoteTableCommandState(local, view, command, permission).available, false)
  assert.throws(() => applyDocumentNoteTableEdit(local, view, command, permission),
    guard === 'marker' ? /显式注释编号/u : guard === 'group' ? /图片组合/u : /修订归档/u)
  assert.deepEqual(local, before)
})


test('picture-only note property actions use the structural range even when the last caret is in the body', () => {
  const { env: { source, host }, location } = noteGridGesture(), local = documentModelForBlockHost(source, host, true)
  const range = { startRow: 0, endRow: 0, startColumn: 1, endColumn: 1 }
  const view = { kind: 'column', tableId: 't', pageAffinity: 0, range }
  const context = { model: local, noteTable: view, mode: 'traditional', selection: location.selection, permission, floatingToolbarOpen: false }
  const items = documentTableExtraContextItems(context)
  assert.deepEqual(items.map(item => item.params.kind), ['table', 'row', 'column', 'cell', 'type', 'header'])
  for (const item of items) {
    assert.equal(item.commandId, 'doc.operation.open-table-properties')
    assert.equal(!!item.disabled, false)
    assert.equal(item.params.tableId, 't')
    assert.deepEqual(item.params.range, range)
    assert.notEqual(item.params.range, range)
    assert.equal(documentNoteTablePropertiesMatch(view, item.params), true)
  }
  assert.deepEqual(documentTableExtraContextItems({ ...context, mode: 'modern' }).map(item => item.params.kind), ['table', 'row', 'column', 'cell', 'type'])
  for (const lock of [{ noteTableDisabled: true }, { composing: true }, { disabledUiCommands: [items[0].commandId] }]) {
    assert.ok(documentTableExtraContextItems({ ...context, ...lock }).every(item => item.disabled))
  }
  assert.equal(documentNoteTablePropertiesMatch(view, {}), true)
  for (const input of [{ kind: 'move' }, { tableId: 'foreign' }, { range: { ...range, startColumn: 0 } }, { range: { ...range, endRow: 1 } }]) {
    assert.equal(documentNoteTablePropertiesMatch(view, input), false)
  }
  const before = structuredClone(local), target = { tableId: 't', range: { ...range } }
  const other = { ...target, id: 'doc.command.table-set-column-type', column: 0, config: { type: 'number' } }
  assert.equal(documentNoteTableCommandState(local, view, other, permission).available, false)
  assert.throws(() => applyDocumentNoteTableEdit(local, view, other, permission))
  assert.deepEqual(local, before)
  const margin = { ...target, id: 'doc.command.table-set-cell-margin', marginPatch: { left: 17 } }
  assert.equal(documentNoteTableCommandState(local, view, margin, permission).available, true)
  const result = applyDocumentNoteTableEdit(local, view, margin, permission)
  assert.equal(result.kind, 'table')
  assert.deepEqual(result.tableSelection.range, range)
  const cells = local.blocks[0].metadata.table.rows[0].cells
  assert.deepEqual(cells[0], before.blocks[0].metadata.table.rows[0].cells[0])
  assert.equal(cells[1].style.margin.left, 17)
  assert.deepEqual(cells.map(cell => cell.blocks[0].id), ['first', 'second'])
  assert.deepEqual(textTargets(local), [])
})


test('note floating toggle follows aliases and the compact layout publishes only object-backed actions', () => {
  const { env: { source, host }, location } = noteGridGesture(), model = documentModelForBlockHost(source, host)
  const noteTable = documentNoteTablePosition(source, host, permission).tableSelection
  const items = options => createDocumentTableRibbon({ model, selection: location.selection, permission, mode: 'traditional',
    noteTable, floatingToolbarOpen: true, ...options }).groups.flatMap(group => group.items)
  const toggle = options => items(options).find(item => item.id === 'doc-table-floating-toolbar')
  assert.equal(toggle().activated, true)
  assert.equal(!!toggle().disabled, false)
  assert.deepEqual(toggle().params, { tableId: noteTable.tableId, range: noteTable.range })
  for (const id of ['docs-table-ui.operation.toggle-floating-toolbar', 'doc.operation.toggle-table-floating-toolbar']) {
    assert.equal(toggle({ disabledUiCommands: [id] }).disabled, true)
  }
  assert.equal(toggle({ noteTableDisabled: true }).disabled, true)
  const compact = documentTableMobileActions(items())
  assert.deepEqual(compact.map(item => item.id), ['doc-table-insert', 'doc-table-delete', 'doc-table-merge', 'doc-table-unmerge', 'doc-table-header'])
  assert.equal(!!compact.find(item => item.id === 'doc-table-merge').disabled, false)
  assert.ok(compact.flatMap(item => item.children ?? [item]).every(item => item.params.tableId === 't' && !('selection' in item.params)))
})

test('note drawer follows the tapped column and its repeated header, never an ambiguous or stale physical slice', () => {
  const { env: { source, host, layout } } = noteGridGesture(), original = layout.tableFragments[0]
  const view = { ...documentNoteTablePosition(source, host, permission).tableSelection, pageAffinity: 0 }
  const focus = { host, tableSelection: view }
  const other = { ...original, column: 1, x: 210, repeatedHeader: true }
  const foreign = { ...original, host: { ...host, noteId: 'elsewhere' } }
  const previous = { ...original, page: 1 }
  const key = documentTableTouchKey(other)
  layout.tableFragments = [previous, foreign, original, other]
  assert.equal(documentNoteTablePanelSlice(layout, focus), undefined)
  assert.equal(documentNoteTablePanelSlice(layout, focus, key).x, 210)
  assert.equal(documentNoteTablePanelSlice(layout, focus, documentTableTouchKey(previous)), undefined)
  assert.equal(documentNoteTablePanelSlice(layout, focus, documentTableTouchKey(foreign)), undefined)
  layout.tableFragments = [previous, foreign, original]
  assert.equal(documentNoteTablePanelSlice(layout, focus, key), undefined)
  assert.equal(documentNoteTablePanelSlice(layout, focus).x, 20)
  const expanded = { ...focus, tableSelection: { ...view, range: { ...view.range, endRow: 1 } } }
  assert.equal(documentNoteTablePanelSlice(layout, expanded), undefined)
})


test('endnote opening reserves the real floated label band and remeasures on a new destination', () => {
  const { source, note } = fixture('endnote'), first = note.content.blocks[0]
  first.style.spaceBefore = 4
  note.showBodyReference = true
  Object.assign(first.metadata.image, { wrappingStyle: 'wrapTopAndBottom', distances: { left: 0, right: 0, top: 0, bottom: 5 } })
  const label = { reference: { kind: 'endnote', note, sectionId: 'body' }, label: '2' }, measurer = { measure: () => 6 }
  const column = { x: 20, y: 20, width: 120, height: 200 }
  const page = { x: 0, y: 0, pageNumber: 1, width: 160, height: 240, content: column }
  const lower = { x: 20, y: 100, width: 120, height: 18, wrappingStyle: 'wrapTopAndBottom', wrapSide: 'both' }
  const opening = (obstacles, x = 20) => documentNoteFirstHeight(source, label, 120, 180, measurer,
    documentNoteBodyDisplay(source, label, {}), { page, column: { ...column, x }, obstacles, cursor: 60 })
  const display = documentNoteBodyDisplay(source, label, {})
  const marker = measureDocumentNoteImageLabel(display.leadingLabels.get(first.id), measurer)
  assert.equal(opening([]), 39 + marker.height)
  assert.equal(opening([lower]), 58 + marker.height)
  assert.equal(opening([lower], 160), 39 + marker.height)
  first.metadata.image.wrappingStyle = 'wrapSquare'
  assert.equal(opening([]), 4 + marker.height)
  first.metadata.image.wrappingStyle = 'wrapTopAndBottom'
  note.showBodyReference = false
  assert.equal(opening([lower]), 5)
})

for (const type of ['divider', 'pageBreak', 'columnBreak']) test(`endnote ${type} opening accounts for previous wraps at its actual marker origin`, () => {
  const { source, note } = fixture('endnote'), first = note.content.blocks[0]
  first.type = type; first.metadata = {}; first.style.spaceBefore = 6
  note.showBodyReference = true
  const label = { reference: { kind: 'endnote', note, sectionId: 'body' }, label: '1' }, measurer = { measure: () => 6 }
  const display = documentNoteBodyDisplay(source, label, {}), column = { x: 20, width: 140 }
  const obstacle = { x: 20, y: 60, width: 140, height: 50, wrappingStyle: 'wrapTopAndBottom', wrapSide: 'both' }
  const measure = obstacles => documentNoteFirstHeight(source, label, 140, 180, measurer, display, { column, cursor: 60, obstacles })
  const marker = measureDocumentNoteImageLabel(display.leadingLabels.get(first.id), measurer)
  if (type === 'divider') {
    assert.ok(measure([obstacle]) >= 50 + marker.height)
    assert.equal(measure([obstacle]), measure([{ ...obstacle, y: 66, height: 44 }]))
  } else assert.equal(measure([obstacle]), 50 + marker.height)
})


test('a floating table portal cannot transfer its command to a namesake, a different slice or a later session', () => {
  const { env } = noteGridGesture(), focus = documentNoteTablePosition(env.source, env.host, permission)
  const session = { ...env.session, noteTable: focus, valid: false }
  const key = (value = focus, current = session, user = permission, mobile = 'touch', desktop) =>
    documentNoteTableOverlayKey(value, user, current, mobile, desktop)
  const first = key()
  assert.equal(first, key(structuredClone(focus), structuredClone(session)))
  for (const host of [{ ...focus.host, noteId: 'another' }, { ...focus.host, noteKind: 'footnote' }])
    assert.notEqual(first, key({ ...focus, host }))
  const view = focus.tableSelection
  for (const patch of [{ kind: view.kind === 'cell' ? 'table' : 'cell' }, { pageAffinity: 3 },
    { range: { ...view.range, endColumn: view.range.endColumn + 1 } }])
    assert.notEqual(first, key({ ...focus, tableSelection: { ...view, ...patch } }))
  for (const patch of [{ modelRevision: session.modelRevision + 1 }, { generation: session.generation + 2 }])
    assert.notEqual(first, key(focus, { ...session, ...patch }))
  assert.notEqual(first, key(focus, session, { ...permission, userId: 'other' }))
  assert.notEqual(first, key(focus, session, permission, 'other'))
  assert.notEqual(first, key(focus, session, permission, 'touch', 'desktop'))
})

for (const kind of ['footnote', 'endnote']) test(`${kind} Canvas checks the exact image again on arrival and rejects ambiguous requests`, () => {
  const { source, note, store, host, focus, selection } = fixture(kind)
  const request = { source, kind, noteId: host.noteId, type: 'note', toReference: false, imageId: focus.imageId }
  const context = { source, permission }
  assert.equal(documentNoteCanvasRequestCurrent(request, context), true)
  assert.equal(documentNoteCanvasRequestCurrent({ ...request, toReference: true }, context), false)
  assert.equal(documentNoteCanvasRequestCurrent({ ...request, point: selection.focus }, context), false)
  for (const imageId of ['missing', '', '   ', null, 1]) assert.equal(documentNoteCanvasRequestCurrent({ ...request, imageId }, context), false)
  const before = store.get(source.id)
  store.selectNoteObject(source.id, focus, 4)
  const after = store.get(source.id)
  assert.equal(documentNoteArrivalCurrent(host, before, after, focus.imageId), true)
  const changed = structuredClone(after)
  changed.location.selection.focus.offset++
  assert.equal(documentNoteArrivalCurrent(host, before, changed, focus.imageId), false)
  const arrival = { ...request, inputSession: after, originHost: host }, current = { ...context, host, session: after, requireSession: true }
  assert.equal(documentNoteCanvasRequestCurrent(arrival, current), true)
  assert.equal(documentNoteCanvasRequestCurrent(arrival, { ...current, permission: { ...permission, defaultAllow: false } }), false)
  note.content.blocks.pop()
  assert.equal(documentNoteCanvasRequestCurrent(arrival, current), false)
  const paragraph = createParagraph('real')
  note.content.blocks.push(paragraph)
  assert.equal(documentNoteCanvasRequestCurrent({ ...request, imageId: 'first', point: { blockId: paragraph.id, offset: 1 } }, context), true)
})

test('a hidden endnote prefix measures the first actual nested picture at the inset width', () => {
  const { source, note } = fixture('endnote'), image = note.content.blocks[0]
  image.style.spaceBefore = 5
  Object.assign(image.metadata.image, { width: 120, height: 60 })
  const quote = child => ({ ...createParagraph(), type: 'quote', runs: [], children: [child] })
  const inner = quote(image), outer = quote(inner)
  inner.style.spaceBefore = 3; outer.style.spaceBefore = 7
  note.showBodyReference = false
  note.content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [outer] }).content
  const label = { reference: { kind: 'endnote', note, sectionId: 'first' }, label: '1' }
  const display = documentNoteBodyDisplay(source, label, {}), snapshot = structuredClone(source)
  // Two quotes subtract 30px each. The 120x60 picture fits 60x30.
  assert.equal(documentNoteFirstHeight(source, label, 120, 180, { measure: () => 6 }, display), 7 + 8 + 3 + 8 + 5 + 30)
  assert.deepEqual(source, snapshot)
})

test('parallel endnote columns reserve the taller opening, stacked columns reserve only the first', () => {
  const { source, note } = fixture('endnote'), [a, b] = note.content.blocks
  for (const [i, image] of [a, b].entries()) {
    image.style.spaceBefore = 0
    Object.assign(image.metadata.image, { width: 32, height: i ? 110 : 20 })
  }
  const columns = { ...createParagraph(), type: 'columns', runs: [], columns: { version: 1, gap: 20, horizontalPadding: 8,
    minHeight: 72, layout: 'fixed', responsive: 'stack', columns: [a, b].map((block, index) => ({
      id: `column-${index}`, widthRatio: 1, minWidth: 80, blocks: [block],
    })) } }
  columns.style.spaceBefore = 3
  note.showBodyReference = false
  note.content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [columns] }).content
  const label = { reference: { kind: 'endnote', note, sectionId: 'first' }, label: '1' }
  const measure = width => documentNoteFirstHeight(source, label, width, 180, { measure: () => 6 }, documentNoteBodyDisplay(source, label, {}))
  assert.equal(measure(220), 113)
  assert.equal(measure(150), 75)
})


test('narrow continuation frames scale both column and callout insets around the available width', () => {
  const column = documentInsetFrame(52, 7, 14, 14)
  assert.deepEqual(column, { x: 55, width: 1 })
  assert.deepEqual(documentInsetFrame(column.x, column.width, 44, 12), column)
  assert.deepEqual(documentInsetFrame(11, 31, 40, 20), { x: 31, width: 1 })
  assert.deepEqual(documentInsetFrame(11, 100, 40, 20), { x: 51, width: 40 })
})


test('implicit note glyph has no artificial gap or inherited first-run marks with explicit styling', () => {
  const { source, note, host } = fixture('footnote')
  const base = source.defaultStyle.text
  base.fontSize = 17
  base.eastAsiaFontFamily = 'Document East'
  const leading = { noteKind: 'footnote', noteId: host.noteId, label: 'IV', baseTextStyle: base,
    textStyle: { fontFamily: 'Reference', fontSize: 14, color: '#334455', bold: false, italic: false, strike: false, underline: false } }
  const paragraph = createParagraph(' A')
  Object.assign(paragraph.runs[0], { eastAsiaFontFamily: 'Body East', italic: true, fontSize: 31 })
  const measure = { measure: text => text.length * 7 }
  const line = wrapRuns(paragraph.runs, 300, measure, false, undefined, undefined, { leading })[0]
  const symbol = line.glyphs.find(glyph => glyph.note)
  assert.equal(symbol.offset, symbol.end)
  assert.equal(symbol.width, 14)
  assert.equal(symbol.run.verticalAlign, 'superscript')
  assert.equal(symbol.run.eastAsiaFontFamily, 'Document East')
  assert.equal(symbol.run.italic, false)
  assert.equal(line.glyphs.filter(glyph => glyph.text === ' ').length, 1)
  const display = documentNoteBodyDisplay(source, { reference: { kind: 'footnote', note, sectionId: 'body' }, label: 'I' }, {})
  const implicit = measureDocumentNoteImageLabel(display.leadingLabels.get('first'), measure).place(0, 0, 20)
  assert.equal(implicit.glyph.run.fontSize, 17)
  assert.equal(implicit.glyph.width, 7)
})

test('an overwide atomic note mark clips at its own nested column and never hits a hidden carrier', () => {
  const { host } = fixture('endnote')
  const metric = measureDocumentNoteImageLabel({ ...host, label: '👩‍🔬XIV' }, { measure: () => 80 }, undefined, 24)
  assert.equal(metric.rows, 1)
  const page = { x: 0, y: 0, index: 0, width: 260, height: 300 }
  const image = { x: 60, y: 100, width: 20, height: 40, src: 'first', blockId: 'first', page: 0,
    noteBodyLabel: metric.place(-10, -metric.height, metric.height), clip: { x: 54, y: 0, width: 170, height: 200 } }
  const layout = { pages: [page], pageContent: [], pageHeaderFooters: [], auxiliaryContent: [
    { host, page: 0, lines: [], dividers: [], images: [image] },
  ] }
  assert.equal(documentNoteBlockLabels(image)[0].glyph.text, '👩‍🔬XIV')
  assert.equal(documentNoteBlockLabels(image)[0].glyph.width, 80)
  assert.deepEqual(documentNoteLabelClip(image, image.clip), { ...image.clip, width: 20 })
  const y = image.y - metric.height / 2
  assert.equal(hitTestDocumentNoteGlyph(layout, 60, y)?.rect.width, 20)
  assert.equal(hitTestDocumentNoteGlyph(layout, 75, y), undefined)
  assert.equal(hitTestDocumentNoteGlyph(layout, 60, y, id => id !== 'first'), undefined)
  image.x += 20
  assert.equal(hitTestDocumentNoteGlyph(layout, 60, y), undefined)
  assert.equal(hitTestDocumentNoteGlyph(layout, 80, y)?.rect.width, 24)
})

test('rotated note image labels share the visible marker band with pagination and hit testing', () => {
  const { host } = fixture('endnote')
  const metric = measureDocumentNoteImageLabel({ ...host, label: 'XIV' }, { measure: () => 80 }, undefined, 24)
  const page = { x: 0, y: 0, index: 0, width: 400, height: 420 }
  const image = { x: 24, y: 0, width: 20, height: 40, src: 'first', blockId: 'first', page: 0,
    noteBodyLabel: metric.place(-24, 0, 40), wrappingStyle: 'inline', objectImage: true }
  const source = { lines: [], images: [image], containers: [], dividers: [] }
  const clip = { x: 30, y: 15, width: 200, height: 130 }
  for (const direction of ['tbRlV', 'tbLrV', 'btLr']) {
    const output = { lines: [], images: [], containers: [], dividers: [] }
    appendVerticalTableContent(source, output, clip, direction, 0)
    const [placed] = output.images
    const marker = documentNoteBlockLabel(placed).glyph
    const labelClip = documentNoteLabelClip(placed, clip)
    assert.equal(labelClip.height, 24)
    assert.equal(labelClip.y, direction === 'btLr' ? 121 : 15)
    const layout = { pages: [page], pageContent: [], pageHeaderFooters: [], auxiliaryContent: [{ host, page: 0, ...output }] }
    const x = marker.x + marker.width / 2, y = labelClip.y + labelClip.height / 2
    assert.equal(hitTestDocumentNoteGlyph(layout, x, y)?.rect.height, 24)
    assert.equal(hitTestDocumentNoteGlyph(layout, x, y, () => false), undefined)
    const band = documentTablePaginationContent(placed)
    assert.ok(band.y <= labelClip.y && band.y + band.height >= labelClip.y + labelClip.height)
  }
})

test('foreground images occlude only the painted note marker area in the same page', () => {
  const { host } = fixture('footnote')
  const page = { x: 0, y: 0, index: 0, width: 260, height: 300 }
  const glyph = { x: 30, y: 80, width: 40, height: 40, note: { ...host, role: 'reference' } }
  const image = { ...glyph, src: 'other', blockId: 'floating', page: 0, angle: 45, paintWidth: 28, paintHeight: 28,
    wrappingStyle: 'inFrontOfText', localGeometry: undefined }
  const layout = { pages: [page], pageHeaderFooters: [], pageContent: [{ lines: [{ glyphs: [glyph] }], images: [] }],
    auxiliaryContent: [{ host, page: 0, lines: [], dividers: [], images: [image] }] }
  const hit = (x, y, visible) => hitTestDocumentNoteGlyph(layout, x, y, visible)
  assert.equal(hit(50, 100), undefined)
  assert.equal(hit(31, 81)?.noteId, host.noteId)
  assert.equal(hit(50, 100, id => id !== 'floating')?.noteId, host.noteId)
  image.clip = { x: 30, y: 80, width: 15, height: 40 }
  assert.equal(hit(50, 100)?.noteId, host.noteId)
  delete image.clip
  image.localGeometry = { width: 12, height: 18, matrix: { a: 1, b: 0, c: 0.25, d: 1, e: 5, f: 0 } }
  assert.equal(hit(50, 100)?.noteId, host.noteId)
  assert.equal(hit(44, 92), undefined)
  image.wrappingStyle = 'behindText'
  assert.equal(hit(44, 92)?.noteId, host.noteId)
  image.wrappingStyle = 'inFrontOfText'
  layout.pageContent[0].images = layout.auxiliaryContent[0].images.splice(0)
  assert.equal(hit(44, 92), undefined)
  image.page = 1
  assert.equal(hit(44, 92)?.noteId, host.noteId)
})


for (const type of ['image', 'divider', 'pageBreak', 'columnBreak']) {
  test(`an oversized endnote ${type} marker group continues by glyph row and preserves its source`, () => {
    const { source, note, host } = fixture('endnote')
    Object.assign(source.page, { width: 320, height: 320, marginLeft: 60, marginRight: 60, marginTop: 60, marginBottom: 60 })
    const item = type === 'image' ? note.content.blocks[0] : { ...createParagraph(), type, runs: [] }
    const ids = Array.from({ length: 36 }, (_, i) => 'mark-' + i)
    item.metadata.officeNoteBodyMarkers = { version: 1, kind: 'endnote', markers: ids.map(id => ({
      id, offset: 0, noteReferenceCount: 0, source: { version: 1, sourceXml: '<w:endnoteRef/>',
        sourceFormat: { version: 1, propertiesXml: '<w:rPr/>', namespaces: {} } },
    })) }
    note.content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [item] }).content
    note.showBodyReference = true
    const before = structuredClone(source), layout = layoutDocument(source, { measure: text => /[ABC]/.test(text) ? 6 : 128 })
    const fragments = layout.auxiliaryContent.filter(content => content.host.kind === 'note' && content.host.noteId === host.noteId)
    const rows = fragments.flatMap(content => [...content.dividers, ...content.images, ...(content.sourceBreaks ?? [])]
      .flatMap(owner => documentNoteBlockLabels(owner).map(({ glyph }) => ({ owner, glyph }))))
      .sort((a, b) => a.owner.page - b.owner.page || a.glyph.y - b.glyph.y || a.glyph.x - b.glyph.x)
    assert.ok(new Set(rows.map(row => row.owner.page)).size > 1)
    assert.deepEqual(rows.map(row => row.glyph.note.markerId), ids)
    assert.ok(fragments.every(content => !content.lines.length))
    for (const { owner, glyph } of rows) {
      const x = glyph.x + glyph.width / 2, y = glyph.y + glyph.height / 2
      assert.equal(owner.blockId, item.id)
      assert.equal(hitTestDocumentNoteGlyph(layout, x, y)?.markerId, glyph.note.markerId)
      if (type === 'image') assert.equal(hitTestDocumentNoteGlyph(layout, x, y, id => id !== item.id), undefined)
    }
    if (type === 'image') {
      assert.equal(fragments.flatMap(content => content.images).length, 1)
      assert.equal(rows.at(-1).owner.height, 30)
      assert.equal(rows.at(-1).owner.src, item.metadata.image.src)
    }
    assert.deepEqual(source, before)
  })
}

test('a cut inside a cell marker group resumes unplaced symbols at the new width before the actual page break', () => {
  const cut = { ...createParagraph(), type: 'pageBreak', runs: [] }, table = containingTable('marks-table', [cut])
  const row = table.metadata.table.rows[0], marks = Array.from({ length: 12 }, (_, i) => ({
    markerId: 'm' + i, noteKind: 'endnote', noteId: 'n', label: 'XI', offset: 0, noteReferenceCount: 0,
  }))
  const after = createParagraph('after')
  row.cells[0].blocks.push(after)
  const measure = (width, continuation) => measureDocumentBlockCollections([[cut, after]], { width, continuation, tableCellId: row.cells[0].id,
    markers: new Map(), maximumObjectHeight: 44, measurer: { measure: () => 16 }, display: { positionedNoteLabels: new Map([[cut.id, marks]]) } })
  const initial = measure(32), boundary = initial.dividers[1].y + initial.dividers[1].height
  const cursor = documentTableSourceContinuation(table, { ...initial, tables: [{ tableId: table.id,
    rows: [{ row: 0, id: row.id, y: 0, height: initial.height + 5 }] }] }, boundary).content
  assert.equal(cursor.complete.has(cut.id), false)
  assert.equal(cursor.noteLabelCounts.get(cut.id), 4)
  const next = measure(48, cursor)
  assert.deepEqual(next.dividers.flatMap(documentNoteBlockLabels).map(item => item.glyph.note.markerId), marks.slice(4).map(item => item.markerId))
  assert.equal(next.pageBreaks.length, 1)
  assert.equal(next.pageBreaks[0].at, next.dividers.at(-1).y + next.dividers.at(-1).height)
})


test('following picture wrap agrees across the endnote opening and relative cell projection', () => {
  const { source, note } = fixture('endnote'), [first, second] = note.content.blocks
  note.showBodyReference = true
  for (const block of [first, second]) Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, align: 'left' })
  const picture = second.metadata.image
  Object.assign(picture, { wrappingStyle: 'wrapTopAndBottom', height: 50, positionV: { relativeFrom: 0, posOffset: 0 } })
  const label = { reference: { kind: 'endnote', note, sectionId: 'body' }, label: '2' }
  const display = documentNoteBodyDisplay(source, label, {}), measurer = { measure: () => 6 }
  const opening = height => {
    const column = { x: 0, y: 0, width: 120, height }
    return documentNoteFirstHeight(source, label, 120, 180, measurer, display,
      { column, page: { ...column, content: column, pageNumber: 1 }, cursor: 0, obstacles: [] })
  }
  const cell = (blocks = [first, second]) => measureDocumentBlockCollections([blocks],
    { width: 120, tableCellId: 'cell', markers: new Map(), display, measurer })
  assert.equal(opening(180), 80)
  assert.equal(opening(80), 30)
  const [image, float] = cell().images
  assert.equal(float.y, 0)
  assert.equal(image.y, 50)
  assert.ok(documentNoteImageLabel(image).glyph.y >= 50)
  const barrier = { ...createParagraph(), type: 'pageBreak', runs: [] }
  assert.equal(cell([first, barrier, second]).images[0].y, 0)
  picture.wrappingStyle = 'wrapSquare'
  picture.positionV = { relativeFrom: 1, posOffset: -15 }
  assert.equal(opening(180), 30)
  assert.equal(documentNoteImageLabel(cell().images[0]).glyph.x, 40)
  picture.wrappingStyle = 'wrapTopAndBottom'
  assert.equal(cell().images[0].y, 0)
})

for (const kind of ['footnote', 'endnote']) test(`${kind} backward side wrap keeps the actual marker hit target`, () => {
  const { source, note, host } = fixture(kind), [first, second] = note.content.blocks
  note.showBodyReference = true
  for (const block of [first, second]) Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, align: 'left' })
  Object.assign(second.metadata.image, { wrappingStyle: 'wrapSquare', positionV: { relativeFrom: 1, posOffset: -15 } })
  const layout = layoutDocument(source, { measure: () => 6 })
  const [image, float] = layout.auxiliaryContent.filter(item => item.host.noteId === host.noteId).flatMap(item => item.images)
  const { glyph } = documentNoteImageLabel(image)
  assert.ok(glyph.x >= float.x + float.width)
  assert.equal(hitTestDocumentNoteGlyph(layout, glyph.x + glyph.width / 2, glyph.y + glyph.height / 2)?.noteId, host.noteId)
})
