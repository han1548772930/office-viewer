// @vitest-environment happy-dom
import { assertDocumentRichClipboardBlocks } from '../src/features/document/services/document-clipboard-payload.ts'
import { normalizeDocumentTable } from '../src/parser/documentTables.ts'
import assert from 'node:assert/strict'
import { afterEach, test } from 'vitest'
import { createPinia } from 'pinia'
import { appendDocumentTableCell } from '../src/features/document/rendering/document-table-scene'
import * as domain from '../src/domain/model.ts'
import * as model from '../src/features/document/model/document-model.ts'
import * as grid from '../src/features/document/model/document-table-grid.ts'
import * as selections from '../src/features/document/model/document-table-selection.ts'
import * as navigation from '../src/features/document/model/document-table-navigation.ts'
import * as commands from '../src/features/document/commands/document-commands.ts'
import * as mutations from '../src/features/document/commands/table-mutations.ts'
import * as style from '../src/features/document/model/document-table-style.ts'
import * as continuation from '../src/features/document/model/document-table-continuations.ts'
import * as blockPaste from '../src/features/document/services/document-block-paste.ts'
import * as clipboard from '../src/features/document/services/document-clipboard.ts'
import * as fields from '../src/features/document/model/document-text-fields.ts'
import * as search from '../src/features/document/services/document-search.ts'
import * as input from '../src/features/document/stores/document-input-store.ts'
import * as indexed from '../src/api/document-indexed-input.ts'
import * as facade from '../src/api/facade.ts'
import * as tableApi from '../src/api/document-tables.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'

// DOC-06 contract drafts. Execute only during the agreed unified verification phase.
const studios = new Set()
afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear() })
test('editor table edges retain author-defined fractional thickness when zoomed', () => {
  const rectangle = { x: 10, y: 20, width: 60, height: 35 }
  const page = { x: 0, y: 0, width: 100, height: 100 }
  const commands = []
  appendDocumentTableCell(commands, { fill: '#fff', borders: { top: { width: .625, color: '#123456', style: 'solid' } } },
    rectangle, page, 1.25, undefined, true)
  const author = commands.find(command => command.kind === 'line' && command.color === '#123456')
  assert.equal(author.width, .625 * 1.25)
  assert.equal(author.pixelSnap, true)
  assert.deepEqual([author.x1, author.y1, author.x2, author.y2], [10, 20, 70, 20])
  const defaults = commands.filter(command => command.kind === 'line' && command !== author)
  assert.equal(defaults.length, 3)
  assert.ok(defaults.every(command => command.pixelSnap))
})
const copy = value => structuredClone(value)
const paragraph = (id, text, marks = {}) => ({ ...model.createParagraph(text, marks), id })
const rect = (startRow, startColumn, endRow = startRow, endColumn = startColumn) => ({ startRow, endRow, startColumn, endColumn })
const sourceOf = (document, id = 'table') => model.tableForBlock(model.findDocumentBlock(document, id))
const ownerAt = (document, row, column, id = 'table') => grid.documentTableGrid(sourceOf(document, id)).cellAt(row, column)
const view = (document, range, kind = 'range', pageAffinity) => selections.createDocumentTableViewSelection(document, 'table', range, kind, pageAffinity)
const execute = (document, selection, command) => commands.executeDocumentCommand(document, selection, command, { documentId: document.id, userId: 'editor' })
function tableBlock(id, rows, columns, prefix = id) {
  const table = model.createTable(rows, columns)
  table.rows.forEach((row, r) => {
    row.id = `${prefix}-row-${r}`
    row.cells.forEach((cell, c) => { cell.id = `${prefix}-cell-${r}-${c}`; cell.blocks = [paragraph(`${prefix}-p-${r}-${c}`, `${r},${c}`)] })
  })
  table.columnWidths = Array.from({ length: columns }, () => 100)
  return { ...paragraph(id, ''), type: 'table', runs: [], metadata: { table } }
}
function fixture(rows = 3, columns = 3) {
  return { ...domain.createBlankDocument(), id: 'table-contract', blocks: [paragraph('before', 'Before'), tableBlock('table', rows, columns), paragraph('after', 'After')], contentControls: [], modified: false }
}
function continuationFixture() {
  const document = fixture(2, 2), table = sourceOf(document), owner = table.rows[0].cells[0]
  owner.rowSpan = 2
  table.rows[1].cells.splice(0, 1)
  owner.style.nativeContinuationContent = { 1: { version: 1, ownerCellId: owner.id, rowId: table.rows[1].id, colSpan: 1,
    blocks: [paragraph('continued', 'Continuation')], source: { retained: 'tc' } } }
  owner.style.nativeContinuations = { 1: { ownerCellId: owner.id, rowId: table.rows[1].id, colSpan: 1, retained: 'native-properties' } }
  return document
}
function open(document) {
  const studio = new OfficeStudio({ document: copy(document), currentUserId: 'editor' })
  studios.add(studio); studio.activateDocument(document.id)
  return { studio, document: new facade.FDocument(studio, document.id), table: new tableApi.FDocumentTable(new facade.FDocument(studio, document.id), 'table') }
}

test('table positioning uses the existing Facade, move and undo commands', () => {
  const { document, table } = open(fixture(1, 1))
  const position = { horizontal: { anchor: 'text', offset: 20 }, vertical: { anchor: 'margin', offset: 40 },
    distances: { top: 2, right: 4, bottom: 6, left: 8 }, allowOverlap: false }
  assert.equal(table.setTableStyle({ positioning: position }), true)
  position.distances.left = 99
  assert.equal(sourceOf(document.getModel()).style.positioning.distances.left, 8)
  assert.equal(table.moveTableBy(10, -5), true)
  assert.equal(sourceOf(document.getModel()).style.positioning.horizontal.offset, 30)
  assert.equal(sourceOf(document.getModel()).style.positioning.vertical.offset, 35)
  document.undo()
  assert.equal(sourceOf(document.getModel()).style.positioning.horizontal.offset, 20)
  document.redo()
  assert.equal(sourceOf(document.getModel()).style.positioning.horizontal.offset, 30)
  assert.equal(table.setTableStyle({ positioning: null }), true)
  assert.equal(sourceOf(document.getModel()).style.positioning, undefined)
  document.undo()
  assert.equal(sourceOf(document.getModel()).style.positioning.allowOverlap, false)
})

test('covered physical rows and logical anchors form a read-only rectangular grid', () => {
  const document = fixture(3, 3), table = sourceOf(document), owner = table.rows[0].cells[0]
  owner.rowSpan = 3; owner.colSpan = 3
  table.rows[0].cells = [owner]; table.rows[1].cells = []; table.rows[2].cells = []
  const before = copy(table), resolved = grid.documentTableGrid(table)
  assert.equal(resolved.anchors.length, 1)
  assert.equal(resolved.cellAt(2, 2).cell.id, owner.id)
  assert.equal(resolved.storedCell(2, 0), undefined)
  assert.deepEqual(grid.expandDocumentTableRange(resolved, rect(2, 2)), rect(0, 0, 2, 2))
  assert.deepEqual(table, before)
})

test('grid and paste budgets reject before manufacturing large cell collections', () => {
  const block = tableBlock('huge', 1, 1), table = model.tableForBlock(block), owner = table.rows[0].cells[0]
  owner.rowSpan = 500; owner.colSpan = 512
  table.rows = Array.from({ length: 500 }, (_, r) => ({ id: `huge-row-${r}`, cells: r === 0 ? [owner] : [] }))
  table.columnWidths = []
  assert.equal(grid.documentTableGrid(table).anchors.length, 1)
  assert.throws(() => blockPaste.copyDocumentBlocksForPaste([block]), /单次单元格预算/)
  const saved = copy(block)
  owner.colSpan = 513
  assert.throws(() => grid.documentTableGrid(table), /512 列/)
  owner.colSpan = 512
  assert.deepEqual(block, saved)
  const document = fixture(1, 1), original = copy(document)
  assert.throws(() => execute(document, model.collapsedSelection({ blockId: 'before', offset: 0 }), { id: 'doc.command.insert-table', rows: 600, cols: 512 }), /预算/)
  assert.deepEqual(document, original)
})

test('object-only table selection does not insert text and cloned view ranges are detached', () => {
  const document = fixture(1, 2), table = sourceOf(document)
  for (const [index, cell] of table.rows[0].cells.entries()) cell.blocks = [{ ...paragraph(`image-${index}`, ''), type: 'image', runs: [], metadata: { image: { src: 'data:image/png;base64,AA==', width: 10, height: 10 } } }]
  const before = copy(document), selected = view(document, rect(0, 0, 0, 1), 'table')
  assert.equal(selected.anchor.blockId, 'before')
  assert.equal(model.selectionCollapsed(selected), false)
  assert.deepEqual(selections.documentTableSelectedTextTargets(document, selected.tableSelection), [])
  const detached = selections.cloneDocumentSelection(selected)
  detached.tableSelection.range.endColumn = 0
  assert.equal(selected.tableSelection.range.endColumn, 1)
  assert.deepEqual(document, before)
})

test('Shift navigation expands and contracts a logical range while skipping a merged owner', () => {
  const document = fixture(2, 4), table = sourceOf(document)
  table.rows[0].cells[1].colSpan = 2; table.rows[0].cells.splice(2, 1)
  const start = view(document, rect(0, 0), 'cell')
  const grown = navigation.navigateDocumentTableSelection(document, start, 'right', true)
  assert.deepEqual(grown.selection.tableSelection.range, rect(0, 0, 0, 2))
  const shrunk = navigation.navigateDocumentTableSelection(document, grown.selection, 'left', true, false, grown.cursor)
  assert.deepEqual(shrunk.selection.tableSelection.range, rect(0, 0))
  const skipped = navigation.navigateDocumentTableSelection(document, grown.selection, 'right', false, false, grown.cursor)
  assert.deepEqual(skipped.selection.tableSelection.range, rect(0, 3))
})

test('structural format, clear, TSV and search operate on actual cells, including continuation paragraphs', () => {
  const document = continuationFixture(), selected = view(document, rect(0, 0, 1, 0), 'column')
  const untouched = copy(ownerAt(document, 0, 1).cell)
  execute(document, selected, { id: 'doc.command.format-text', patch: { bold: true } })
  assert.equal(model.findDocumentBlock(document, 'continued').runs.every(run => run.bold), true)
  assert.equal(model.findDocumentBlock(document, 'table-p-0-0').runs.every(run => run.bold), true)
  assert.deepEqual(ownerAt(document, 0, 1).cell, untouched)
  const payload = clipboard.documentTableClipboardData(document, selected.tableSelection)
  assert.match(payload.text, /Continuation/)
  assert.match(payload.html, /data-office-table-continuation="v1"/)
  assert.equal(search.findDocumentMatches(document, '1', { selection: selected }).length, 0)
  assert.deepEqual(search.findDocumentMatches(document, 'Continuation', { selection: selected })[0].target,
    { blockId: 'table', row: 0, col: 0, cellBlockId: 'continued' })
  execute(document, selected, { id: 'doc.command.table-set-range-text', mode: 'clear' })
  assert.equal(model.runText(model.runsForTarget(document, { blockId: 'table', row: 0, col: 0, cellBlockId: 'table-p-0-0' })), '')
  assert.deepEqual(ownerAt(document, 0, 1).cell, untouched)
})

test('mixed row, margin and border patches preserve every unspecified property, including undefined keys', () => {
  const document = fixture(2, 2), table = sourceOf(document)
  table.rows[0].height = 35; table.rows[0].heightRule = 'exact'; table.rows[0].allowSplit = false
  table.rows[1].height = 55; table.rows[1].heightRule = 'atLeast'; table.rows[1].allowSplit = true
  for (const [r, row] of table.rows.entries()) for (const [c, cell] of row.cells.entries()) {
    cell.style.margin = { top: 2 + r, right: 4 + c, bottom: 6 + r, left: 8 + c }
    cell.style.borders = { top: { width: 1 + c, style: c ? 'dash' : 'dot', color: c ? '#00aa00' : '#aa0000' } }
  }
  execute(document, view(document, rect(0, 0, 1, 1)), { id: 'doc.command.table-resize-row', height: 70, preserveHeightRule: true, allowSplit: undefined })
  assert.deepEqual(sourceOf(document).rows.map(row => [row.height, row.heightRule, row.allowSplit]), [[70, 'exact', false], [70, 'atLeast', true]])
  const marginBefore = sourceOf(document).rows.flatMap(row => row.cells).map(cell => copy(cell.style.margin))
  execute(document, view(document, rect(0, 0, 1, 1)), { id: 'doc.command.table-set-cell-margin', marginPatch: { left: 3, top: undefined } })
  assert.deepEqual(sourceOf(document).rows.flatMap(row => row.cells).map((cell, index) => cell.style.margin), marginBefore.map(margin => ({ ...margin, left: 3 })))
  execute(document, view(document, rect(0, 0, 0, 1)), { id: 'doc.command.table-set-border', preset: 'top', borderPatch: { color: '#123456', width: undefined } })
  assert.deepEqual(sourceOf(document).rows[0].cells.map(cell => cell.style.borders.top), [
    { width: 1, style: 'dot', color: '#123456' }, { width: 2, style: 'dash', color: '#123456' },
  ])
})

test('shared border updates include an outside neighbour in permission checks and reject without partial publication', () => {
  const document = fixture(1, 2), selected = view(document, rect(0, 0), 'cell')
  document.permissionRules = [{ id: 'neighbour', scope: 'paragraph', targetId: 'table-p-0-1', action: 'edit', effect: 'deny', userIds: [] }]
  const before = copy(document)
  assert.throws(() => execute(document, selected, { id: 'doc.command.table-set-border', preset: 'right', border: { width: 3, style: 'dash', color: '#f00' } }), /permission denied/)
  assert.deepEqual(document, before)
})

test('continuation input and indexed addressing change its own body without flattening it into the owner', () => {
  const document = continuationFixture(), first = ownerAt(document, 0, 0).cell.blocks[0], firstBefore = copy(first)
  const target = model.textTargets(document).find(candidate => candidate.cellBlockId === 'continued')
  const caret = model.collapsedSelection({ ...target, offset: 4 })
  execute(document, caret, { id: 'doc.command.insert-text', text: '中😀' })
  const owner = ownerAt(document, 0, 0).cell, continued = continuation.documentTableContinuationEntries(owner)[0]
  assert.equal(model.runText(continued.content.blocks[0].runs), 'Cont中😀inuation')
  assert.deepEqual(owner.blocks[0], firstBefore)
  assert.equal(continued.content.rowId, sourceOf(document).rows[1].id)
  const absolute = fields.documentTextFieldParagraphs(document).find(entry => entry.block.id === 'continued').absoluteStart
  assert.deepEqual(indexed.documentSelectionAtBodyRange(document, absolute + 4, absolute + 4).focus, { ...target, offset: 4 })
})

test('unmerge restores independent continuation content into the physical row without duplicating paragraphs', () => {
  const document = continuationFixture(), before = copy(document), bodyIds = fields.documentTextFieldParagraphs(document).map(entry => entry.block.id)
  execute(document, view(document, rect(0, 0, 1, 0)), { id: 'doc.command.table-unmerge-cells' })
  assert.equal(ownerAt(document, 1, 0).cell.blocks[0].id, 'continued')
  assert.equal(ownerAt(document, 0, 0).cell.blocks[0].id, 'table-p-0-0')
  assert.equal(sourceOf(document).rows.every(row => row.cells.every(cell => cell.rowSpan === 1 && cell.colSpan === 1)), true)
  const ids = fields.documentTextFieldParagraphs(document).map(entry => entry.block.id)
  assert.equal(ids.filter(id => id === 'continued').length, 1)
  assert.equal(bodyIds.every(id => ids.includes(id)), true)
  assert.equal(model.runText(model.findDocumentBlock(document, 'continued').runs), model.runText(model.findDocumentBlock(before, 'continued').runs))
})

test('insert and delete rekey continuation offsets by stable row identity and preserve the borrowed snapshot', () => {
  const document = continuationFixture(), before = copy(document), continuedRow = sourceOf(document).rows[1].id
  execute(document, view(document, rect(0, 0)), { id: 'doc.command.table-insert-row', row: 0, position: 'after', count: 1 })
  let owner = ownerAt(document, 0, 0).cell
  assert.equal(owner.rowSpan, 3)
  assert.deepEqual(continuation.documentTableContinuationEntries(owner).map(entry => [entry.offset, entry.content.rowId]), [[2, continuedRow]])
  execute(document, view(document, rect(1, 0, 1, 1), 'row'), { id: 'doc.command.table-delete-rows', range: rect(1, 0, 1, 1) })
  owner = ownerAt(document, 0, 0).cell
  assert.deepEqual(continuation.documentTableContinuationEntries(owner).map(entry => [entry.offset, entry.content.rowId]), [[1, continuedRow]])
  assert.equal(model.runText(model.findDocumentBlock(before, 'continued').runs), 'Continuation')
  const saved = copy(document)
  execute(document, view(document, rect(1, 1), 'cell'), { id: 'doc.command.table-delete-rows', range: rect(1, 0, 1, 1) })
  assert.equal(model.findDocumentBlock(document, 'continued'), undefined)
  assert.equal(model.findDocumentBlock(saved, 'continued').id, 'continued')
})

test('copy remaps continuation, nested table and cross-paragraph field identities without changing its input', () => {
  const document = continuationFixture(), cell = ownerAt(document, 0, 0).cell
  cell.style.nativeContinuationContent[1].blocks.push(paragraph('continued-end', 'End'), tableBlock('nested', 1, 1))
  fields.setDocumentTextFields(cell.style.nativeContinuationContent[1].blocks[0], [{ id: 'field', field: 'DATE', instruction: 'DATE \\@ "yyyy-MM-dd"', cachedResult: 'Continuation\nEnd', startOffset: 0, endOffset: 3, endBlockId: 'continued-end' }])
  const source = [model.findDocumentBlock(document, 'table')], saved = copy(source), result = blockPaste.copyDocumentBlocksForPaste(source)
  assert.deepEqual(source, saved)
  const table = model.tableForBlock(result[0]), copied = continuation.documentTableContinuationEntries(table.rows[0].cells[0])[0]
  assert.equal(copied.content.ownerCellId, table.rows[0].cells[0].id)
  assert.equal(copied.content.rowId, table.rows[1].id)
  assert.notEqual(copied.content.blocks[0].id, 'continued')
  const field = fields.documentTextFieldRanges({ blocks: result })[0]
  assert.notEqual(field.field.id, 'field')
  assert.equal(field.field.endBlockId, copied.content.blocks[1].id)
  assert.notEqual(copied.content.blocks[2].id, 'nested')
})

test('a continuation identity mismatch is rejected before copy can silently discard source content', () => {
  const document = continuationFixture(), cell = ownerAt(document, 0, 0).cell
  cell.style.nativeContinuationContent[1].rowId = 'wrong-row'
  const before = copy(document)
  assert.throws(() => blockPaste.copyDocumentBlocksForPaste([model.findDocumentBlock(document, 'table')]), /稳定行身份/)
  assert.deepEqual(document, before)
})

test('rich paste rebuilds a complete source topology while keeping surviving destination anchor IDs', () => {
  const document = fixture(2, 2), table = sourceOf(document), oldId = table.rows[0].cells[0].id
  table.rows[0].cells[0].colSpan = 2; table.rows[0].cells.pop()
  const source = tableBlock('source', 2, 2), nested = tableBlock('nested-source', 1, 1)
  model.tableForBlock(source).rows[0].cells[1].blocks.push(nested)
  const savedSource = copy(source), savedDestination = copy(document)
  const planned = mutations.prepareDocumentTablePasteMutation(document, view(document, rect(0, 0)), [source], { documentId: document.id, userId: 'editor' })
  assert.deepEqual(document, savedDestination); assert.deepEqual(source, savedSource)
  const result = grid.documentTableGrid(sourceOf(planned.model))
  assert.equal(result.anchors.length, 4)
  assert.equal(result.cellAt(0, 0).cell.id, oldId)
  assert.notEqual(result.cellAt(0, 1).cell.id, oldId)
  assert.equal(result.cellAt(0, 1).cell.blocks.some(block => block.type === 'table'), true)
  assert.deepEqual(planned.selection.tableSelection.range, rect(0, 0, 1, 1))
  assert.equal(planned.selection.tableSelection.pageAffinity, undefined)
})

test('multi-cell source formatting and destination formatting are evaluated for each actual destination cell', () => {
  const document = fixture(2, 2), source = tableBlock('source', 2, 2), table = sourceOf(document)
  table.rows.forEach((row, r) => row.cells.forEach((cell, c) => {
    cell.style.fill = r ? '#ddffdd' : '#ddddff'; cell.style.margin = { top: 1 + r, right: 2 + c, bottom: 3 + r, left: 4 + c }
    cell.blocks[0].style.align = c ? 'right' : 'center'
    cell.blocks[0].runs = [model.createRun('Target', { fontSize: 11 + r + c, fontFamily: c ? 'Georgia' : 'Arial', color: '#123456' })]
  }))
  const incoming = model.tableForBlock(source)
  incoming.style = { fill: '#ffcccc', cellMargin: { top: 8, right: 9, bottom: 10, left: 11 } }
  incoming.rows.forEach(row => row.cells.forEach(cell => { cell.blocks[0].runs = [model.createRun('Source', { fontSize: 40, italic: true, color: '#ff0000' })] }))
  const sourceResult = mutations.prepareDocumentTablePasteMutation(document, view(document, rect(0, 0)), [source], { documentId: document.id, userId: 'editor' }, 'source').model
  const destinationResult = mutations.prepareDocumentTablePasteMutation(document, view(document, rect(0, 0)), [source], { documentId: document.id, userId: 'editor' }, 'destination').model
  for (let r = 0; r < 2; r++) for (let c = 0; c < 2; c++) {
    const original = ownerAt(document, r, c).cell, matched = ownerAt(destinationResult, r, c).cell, formatted = ownerAt(sourceResult, r, c).cell
    assert.equal(style.documentTableCellFill(sourceOf(sourceResult), formatted), '#ffcccc')
    assert.equal(formatted.blocks[0].runs[0].fontSize, 40)
    assert.equal(matched.style.fill, original.style.fill)
    assert.deepEqual(matched.style.margin, original.style.margin)
    assert.equal(matched.blocks[0].style.align, original.blocks[0].style.align)
    assert.equal(matched.blocks[0].runs[0].fontSize, 11 + r + c)
    assert.equal(matched.blocks[0].runs[0].fontFamily, c ? 'Georgia' : 'Arial')
    assert.equal(matched.blocks[0].runs[0].italic, true)
  }
})

test('a single-cell rich paste keeps an existing destination rowspan and colspan', () => {
  const document = continuationFixture(), cell = ownerAt(document, 0, 0).cell, originalId = cell.id
  const result = execute(document, view(document, rect(0, 0)), { id: 'doc.command.paste-blocks', blocks: [paragraph('paste', 'Rich', { bold: true })] })
  const current = ownerAt(document, 0, 0).cell
  assert.equal(current.id, originalId); assert.equal(current.rowSpan, 2); assert.equal(current.colSpan, 1)
  assert.equal(model.runText(current.blocks[0].runs), 'Rich')
  assert.equal(current.style.nativeContinuationContent, undefined)
  assert.deepEqual(result.tableSelection.range, rect(0, 0, 1, 0))
})

test('paste overflow and a footprint cutting an existing merge leave both source and destination unchanged', () => {
  for (const kind of ['overflow', 'merge-cut']) {
    const document = fixture(2, 3), table = sourceOf(document)
    if (kind === 'merge-cut') { table.rows[0].cells[1].colSpan = 2; table.rows[0].cells.pop() }
    const source = tableBlock('source', kind === 'overflow' ? 3 : 1, 2), before = copy(document), sourceBefore = copy(source)
    assert.throws(() => execute(document, view(document, rect(0, 0)), { id: 'doc.command.paste-blocks', blocks: [source] }), /超过现有表格|不能切开已有合并/)
    assert.deepEqual(document, before); assert.deepEqual(source, sourceBefore)
  }
})

test('rich replacement rejects zero-length control and field locks even when visible text is unchanged', () => {
  for (const kind of ['control', 'field']) {
    const document = fixture(1, 1), block = ownerAt(document, 0, 0).cell.blocks[0]
    block.runs = [model.createRun('')]
    if (kind === 'control') document.contentControls = [{ id: 'locked', type: 'text', blockId: block.id, startOffset: 0, endOffset: 0, lock: 'contentLocked' }]
    else fields.setDocumentTextFields(block, [{ id: 'locked', field: 'DATE', startOffset: 0, endOffset: 0, locked: true }])
    const before = copy(document)
    assert.throws(() => execute(document, view(document, rect(0, 0)), { id: 'doc.command.paste-blocks', blocks: [paragraph('empty-source', '', { bold: true })] }), /锁定/)
    assert.deepEqual(document, before)
  }
})

test('rich paste permissions use the changed footprint within a broader structural selection', () => {
  const document = fixture(3, 3), before = copy(ownerAt(document, 2, 2).cell)
  document.permissionRules = [{ id: 'outside', scope: 'paragraph', targetId: 'table-p-2-2', action: 'edit', effect: 'deny', userIds: [] }]
  execute(document, view(document, rect(0, 0, 2, 2), 'table'), { id: 'doc.command.paste-blocks', blocks: [paragraph('source', 'Only first')] })
  assert.equal(model.runText(ownerAt(document, 0, 0).cell.blocks[0].runs), 'Only first')
  assert.deepEqual(ownerAt(document, 2, 2).cell, before)
})

test('dropdown option identity remains distinct for duplicate labels and validates before text publication', () => {
  const document = fixture(1, 1), selected = view(document, rect(0, 0))
  execute(document, selected, { id: 'doc.command.table-set-column-type', column: 0, config: { type: 'dropdown', dropdownOptions: [
    { id: 'first', label: 'Same', color: '#f00' }, { id: 'second', label: 'Same', color: '#00f' },
  ] } })
  execute(document, selected, { id: 'doc.command.table-set-cell-text', row: 0, column: 0, text: 'Same', optionId: 'first' })
  execute(document, selected, { id: 'doc.command.table-set-cell-text', row: 0, column: 0, text: 'Same', optionId: 'second' })
  assert.equal(ownerAt(document, 0, 0).cell.style.selectedDropdownOptionId, 'second')
  const before = copy(document)
  assert.throws(() => execute(document, selected, { id: 'doc.command.table-set-cell-text', row: 0, column: 0, text: 'Mismatch', optionId: 'second' }), /下拉选项/)
  assert.deepEqual(document, before)
})

test('field, content-control and comment targets retain paragraph identity during table moves', () => {
  const document = fixture(3, 2), block = ownerAt(document, 1, 0).cell.blocks[0]
  fields.setDocumentTextFields(block, [{ id: 'field', field: 'DATE', startOffset: 0, endOffset: 3, cachedResult: '1,0' }])
  document.contentControls = [{ id: 'control', type: 'text', blockId: block.id, startOffset: 0, endOffset: 3 }]
  document.comments = { thread: { id: 'thread', anchor: [{ blockId: block.id, startOffset: 0, endOffset: 3, text: '1,0' }], referenceText: '1,0', messages: [], resolved: false, createdAt: '2026-11-24T00:00:00Z', updatedAt: '2026-11-24T00:00:00Z' } }
  execute(document, view(document, rect(1, 0, 1, 1), 'row'), { id: 'doc.command.table-move-rows', fromRow: 1, count: 1, toRow: 2, position: 'after' })
  assert.equal(ownerAt(document, 2, 0).cell.blocks[0].id, block.id)
  assert.equal(fields.documentTextFieldRanges(document)[0].startParagraph.block.id, block.id)
  assert.equal(document.contentControls[0].blockId, block.id)
  assert.equal(document.comments.thread.anchor[0].blockId, block.id)
  assert.equal(search.findDocumentMatches(document, '1,0')[0].target.row, 2)
})

test('input replacement rebases structural views by cell ID and clears derived page affinity', () => {
  const document = fixture(3, 2), previous = copy(document), selected = view(document, rect(1, 0, 1, 1), 'row', 2)
  const store = input.useDocumentInputStore(createPinia())
  store.select(document.id, { kind: 'body', selection: selected }, 4)
  execute(document, selected, { id: 'doc.command.table-move-rows', fromRow: 1, count: 1, toRow: 2, position: 'after' })
  store.invalidate(document.id)
  assert.equal(store.revalidateModel(document.id, document, previous), true)
  const state = store.get(document.id)
  assert.deepEqual(state.location.selection.tableSelection.range, rect(2, 0, 2, 1))
  assert.equal(state.location.selection.tableSelection.pageAffinity, undefined)
  assert.equal(state.location.selection.focus.pageAffinity, undefined)
  assert.equal(state.valid, false)
  assert.deepEqual(store.getMarks(document.id, 5), {})
})

test('continuation caret relocation keeps a guarded refresh source without automatically restoring stale marks', () => {
  const document = continuationFixture(), previous = copy(document), store = input.useDocumentInputStore(createPinia())
  const target = model.textTargets(document).find(candidate => candidate.cellBlockId === 'continued')
  const location = { kind: 'body', selection: model.collapsedSelection({ ...target, offset: 2, pageAffinity: 1 }) }
  store.format(document.id, location, { bold: true }, 10)
  const source = store.get(document.id)
  execute(document, view(document, rect(0, 0)), { id: 'doc.command.table-insert-row', row: 0, position: 'before', count: 1 })
  store.invalidate(document.id); store.revalidateModel(document.id, document, previous)
  const next = store.get(document.id).location
  assert.equal(next.selection.focus.cellBlockId, 'continued')
  assert.equal(next.selection.focus.row, 1)
  assert.deepEqual(store.getMarks(document.id, 11), {})
  assert.equal(store.completeUnchangedSelection(document.id, source, 11, next), false)
  assert.equal(store.completeUnchangedSelection(document.id, { ...source, generation: source.generation + 1 }, 11, next, true), false)
  assert.equal(store.completeUnchangedSelection(document.id, source, 11, next, true), true)
  assert.equal(store.getMarks(document.id, 11, next).bold, true)
})

test('deleting the selected table removes stale structural context and leaves a legal body fallback', () => {
  const document = fixture(1, 1), previous = copy(document), store = input.useDocumentInputStore(createPinia()), selected = view(document, rect(0, 0), 'table')
  store.select(document.id, { kind: 'body', selection: selected }, 1)
  execute(document, selected, { id: 'doc.command.table-delete' })
  store.invalidate(document.id); store.revalidateModel(document.id, document, previous)
  const next = store.get(document.id)
  assert.equal(next.location.selection.tableSelection, undefined)
  assert.equal(model.textTargets(document).some(target => model.sameTarget(target, next.location.selection.focus)), true)
  assert.equal(next.valid, false)
})

test('Facade handles follow current snapshots through one content transaction, undo, redo and JSON reopening', () => {
  const opened = open(continuationFixture()), document = opened.document, table = opened.table, cell = table.getCell(0, 0)
  const original = copy(document.getModel()), originalId = cell.getId()
  assert.equal(table.insertRowBefore(0), true)
  assert.equal(cell.getId(), originalId); assert.equal(cell.getRowIndex(), 1)
  assert.equal(opened.studio.editor.history.units[document.id].undo.length, 1)
  document.undo()
  assert.deepEqual(document.getModel(), original); assert.equal(cell.getRowIndex(), 0)
  document.redo()
  assert.equal(cell.getRowIndex(), 1)
  const saved = document.saveModel(), reopened = open(saved)
  assert.deepEqual(reopened.document.getModel().blocks, saved.blocks)
  assert.equal(reopened.table.getCell(1, 0).getText().includes('Continuation'), true)
  const detached = table.getSource(); detached.rows[1].cells[0].blocks[0].runs[0].text = 'Outside'
  assert.equal(cell.getText().includes('Outside'), false)
})

function nativeContinuationDocument() {
  const document = fixture(3, 1)
  const styles = [
    { preferredWidth: { type: 'dxa', value: 1500 }, verticalAlign: 'top', fill: '112233' },
    { preferredWidth: { type: 'pct', value: 37.5 }, verticalAlign: 'bottom', fill: '445566',
      borders: { right: { type: 'dotted', sizeEighthPt: 12, color: '123456' } } },
    { preferredWidth: { type: 'auto' }, verticalAlign: 'center' },
  ]
  const cells = [
    { directTextDirection: 'lrTb', directCellFlags: { tcHideMark: true, noWrap: true } },
    { directTextDirection: 'tbRlV', directCellFlags: { tcHideMark: false, tcFitText: true }, directMarginTwips: { leftTwips: 0, bottomTwips: 45 } },
    { directCellFlags: { tcFitText: false } },
  ]
  const input = { details: { rowCount: 3, columnCount: 1, columnWidths: [100],
    nativeTableProperties: { version: 1, rows: cells.map(cell => ({ cells: [{ ...cell, columnIndex: 0,
      nativeProperties: { version: 1, namespaces: { w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main' }, propertiesXml: '<w:tcPr/>' } }] })) } },
    children: styles.map((style, rowIndex) => ({ type: 'table_cell', content: `body${rowIndex}`,
      details: { rowIndex, columnIndex: 0, rowSpan: rowIndex ? 1 : 3, style: { ...style, vMergeContinuation: rowIndex > 0 } } })) }
  model.findDocumentBlock(document, 'table').metadata.table = normalizeDocumentTable(input, 'table', (raw, id) => paragraph(id, raw.content))
  return document
}

test('native vertical split restores independent tcPr including absent properties, direct zero and explicit false', () => {
  const document = nativeContinuationDocument()
  const mapping = ownerAt(document, 0, 0).cell.style.nativeContinuations
  assert.equal(mapping[1].baseline.textDirection, 'lrTb')
  assert.equal(mapping[1].physicalBaseline.textDirection, 'tbRlV')
  execute(document, view(document, rect(0, 0, 2, 0)), { id: 'doc.command.table-unmerge-cells' })
  const second = ownerAt(document, 1, 0).cell.style, last = ownerAt(document, 2, 0).cell.style
  assert.deepEqual([second.textDirection, second.tcHideMark, second.noWrap, second.tcFitText], ['tbRlV', false, undefined, true])
  assert.deepEqual(second.marginSides, ['bottom', 'left'])
  assert.deepEqual(style.documentTableCellMargin(sourceOf(document), ownerAt(document, 1, 0).cell), { top: 0, right: 7.2, bottom: 3, left: 0 })
  assert.deepEqual(second.borders.right, { style: 'dot', color: '#123456', width: 2 })
  assert.deepEqual([second.verticalAlign, second.fill], ['bottom', '#445566'])
  assert.deepEqual(second.preferredWidth, { type: 'pct', value: 37.5 })
  assert.equal(second.nativeProperties.baseline.hideMark, false)
  assert.equal(second.nativeProperties.ownerCellId, undefined)
  assert.deepEqual([last.textDirection, last.tcHideMark, last.tcFitText, last.fill], [undefined, undefined, false, undefined])
  assert.deepEqual(last.preferredWidth, { type: 'auto' })
})

test('promoting a native row rebinds the remaining writer baseline without dropping a pending merged edit', () => {
  const document = nativeContinuationDocument()
  ownerAt(document, 0, 0).cell.style.fill = '#abcdef'
  const before = copy(document), selection = view(document, rect(0, 0), 'row')
  const command = { id: 'doc.command.table-delete-rows', range: rect(0, 0) }
  mutations.assertDocumentTableMutation(document, selection, command, { blockId: 'table', range: command.range },
    { documentId: document.id, userId: 'editor' })
  assert.deepEqual(document, before)
  execute(document, selection, command)
  const promoted = ownerAt(document, 0, 0).cell
  assert.equal(promoted.style.textDirection, 'tbRlV')
  assert.equal(promoted.style.nativeContinuations[1].baseline.textDirection, 'tbRlV')
  assert.equal(promoted.style.nativeContinuations[1].baseline.shd, '#112233')
  assert.equal(promoted.style.nativeProperties.baseline.shd, '#445566')
  execute(document, view(document, rect(0, 0, 1, 0)), { id: 'doc.command.table-unmerge-cells' })
  const last = ownerAt(document, 1, 0).cell
  assert.equal(last.style.fill, '#abcdef')
  assert.equal(last.style.textDirection, undefined)
  assert.equal(last.style.tcFitText, false)
  assert.equal(model.runText(last.blocks[0].runs), 'body2')
})

for (const resize of [false, true]) test(`local split preserves per-slot width units and missing preferences (resize=${resize})`, () => {
  const document = fixture(2, 3), range = rect(0, 0, 1, 2)
  const widths = [[{ type: 'pct', value: 40 }, { type: 'auto' }, undefined],
    [{ type: 'nil' }, { type: 'dxa', value: 1200 }, { type: 'pct', value: 23.5 }]]
  for (const [r, row] of sourceOf(document).rows.entries()) row.cells.forEach((cell, c) => {
    if (widths[r][c]) cell.style.preferredWidth = copy(widths[r][c])
  })
  execute(document, view(document, range), { id: 'doc.command.table-merge-cells' })
  if (resize) {
    execute(document, view(document, range), { id: 'doc.command.table-resize-column', column: 1, width: 120, widths: [100, 100, 100] })
    for (const row of widths) row[1] = { type: 'dxa', value: 1800 }
  }
  execute(document, view(document, range), { id: 'doc.command.table-unmerge-cells' })
  assert.deepEqual(sourceOf(document).rows.map(row => row.cells.map(cell => cell.style.preferredWidth)), widths)
})

test('trimming a two-column merge keeps the surviving original percentage, including a new owner', () => {
  const document = fixture(2, 2)
  sourceOf(document).rows[0].cells[1].style.preferredWidth = { type: 'pct', value: 52 }
  execute(document, view(document, rect(0, 0, 0, 1)), { id: 'doc.command.table-merge-cells' })
  execute(document, view(document, rect(1, 0), 'cell'), { id: 'doc.command.table-delete-columns', range: rect(0, 0, 1, 0) })
  assert.deepEqual(ownerAt(document, 0, 0).cell.style.preferredWidth, { type: 'pct', value: 52 })
})

function reopenedMerge({ nativeMatches = true, extra = '', syntheticTail = true, changedId = false } = {}) {
  const document = fixture(2, 1), table = sourceOf(document)
  table.rows[0].cells[0].style.textDirection = 'lrTb'
  table.rows[1].cells[0].style = { textDirection: 'tbRlV', preferredWidth: { type: 'pct', value: 75 } }
  execute(document, view(document, rect(0, 0, 1, 0)), { id: 'doc.command.table-merge-cells' })
  const data = copy(sourceOf(document)), owner = data.rows[0].cells[0]
  const bodies = owner.blocks.map((block, index) => ({ type: 'text', id: changedId && index ? 'new-id' : block.id, content: `live${index}` }))
  delete owner.blocks
  const input = { details: { rowCount: 2, columnCount: 1, columnWidths: [100],
    officeTable: { version: 1, nativeMatches, topologyMatches: true, tableId: 'table', data },
    nativeTableProperties: { version: 1, rows: [0, 1].map(row => ({ cells: [{ columnIndex: 0, syntheticTail: !!row && syntheticTail,
      directTextDirection: row ? 'btLr' : 'lrTb', nativeProperties: { version: 1, namespaces: {}, propertiesXml: '<w:tcPr/>' } }] })) } },
    children: [{ type: 'table_cell', details: { rowIndex: 0, columnIndex: 0, rowSpan: 2 }, children: bodies },
      { type: 'table_cell', details: { rowIndex: 1, columnIndex: 0, style: { vMergeContinuation: true } },
        children: [{ type: 'text', id: 'foreign-row', content: extra }] }] }
  model.findDocumentBlock(document, 'table').metadata.table = normalizeDocumentTable(input, 'table', raw => paragraph(raw.id, raw.content))
  return document
}

test('synthetic native tails preserve a local vertical partition after reopen, using live paragraph text', () => {
  const document = reopenedMerge()
  execute(document, view(document, rect(0, 0, 1, 0)), { id: 'doc.command.table-unmerge-cells' })
  const restored = ownerAt(document, 1, 0).cell
  assert.equal(restored.id, 'table-cell-1-0')
  assert.equal(model.runText(restored.blocks[0].runs), 'live1')
  assert.equal(restored.style.textDirection, 'tbRlV')
  assert.deepEqual(restored.style.preferredWidth, { type: 'pct', value: 75 })
})

test('a replaced paragraph never replays saved content from a matching table signature', () => {
  const document = reopenedMerge({ changedId: true })
  execute(document, view(document, rect(0, 0, 1, 0)), { id: 'doc.command.table-unmerge-cells' })
  assert.deepEqual(ownerAt(document, 0, 0).cell.blocks.map(block => model.runText(block.runs)), ['live0', 'live1'])
  assert.equal(ownerAt(document, 1, 0).cell.style.textDirection, 'tbRlV')
})

for (const options of [{ extra: 'foreign' }, { syntheticTail: false }, { nativeMatches: false }]) {
  test(`physical continuation takes priority over stale origin ${JSON.stringify(options)}`, () => {
    const document = reopenedMerge(options)
    assert.equal(ownerAt(document, 0, 0).cell.mergeOrigin, undefined)
    execute(document, view(document, rect(0, 0, 1, 0)), { id: 'doc.command.table-unmerge-cells' })
    const physical = ownerAt(document, 1, 0).cell
    assert.equal(physical.style.textDirection, 'btLr')
    if (options.extra) assert.equal(model.runText(physical.blocks[0].runs), options.extra)
  })
}


test('rich table copy keeps the manual boundary within the selected source cell and rebinds ids', () => {
  const document = fixture(1, 2), cell = ownerAt(document, 0, 0).cell
  cell.blocks = [paragraph('source-prefix', 'Before'), { ...paragraph('source-break', ''), type: 'pageBreak', runs: [] },
    paragraph('source-suffix', 'After')]
  const source = copy(cell)
  const payload = clipboard.documentTableClipboardData(document, view(document, rect(0, 0)).tableSelection)
  assert.match(payload.html, /data-office-page-break="true"/)
  const target = view(document, rect(0, 1))
  const command = clipboard.documentTablePasteCommand(document, target, payload)
  assert.equal(command.id, 'doc.command.paste-blocks')
  execute(document, target, command)
  const result = ownerAt(document, 0, 1).cell.blocks
  assert.deepEqual(result.map(block => block.type), ['paragraph', 'pageBreak', 'paragraph'])
  assert.deepEqual(result.map(block => model.runText(block.runs)), ['Before', '', 'After'])
  assert.notEqual(result[1].id, 'source-break')
  const shared = ownerAt(document, 0, 1).cell.style.borders.left
  assert.deepEqual(shared, { width: 1, style: 'solid', color: '#aab3bf' })
  assert.deepEqual(ownerAt(document, 0, 0).cell, { ...source, style: { borders: { right: shared } } })
})


test('ordinary table HTML carries native direction and explicit cell flags without a rich wrapper', () => {
  const document = fixture(1, 2)
  for (const textDirection of ['lrTb', 'tbRl', 'btLr', 'lrTbV', 'tbRlV', 'tbLrV']) {
    const flags = { textDirection, tcHideMark: true, tcFitText: false, noWrap: false }
    Object.assign(ownerAt(document, 0, 0).cell.style, flags)
    const html = model.documentHtml({ ...document, blocks: [document.blocks[1]] })
    const block = model.blocksFromHtml(html).find(block => block.type === 'table')
    const cells = model.tableForBlock(block).rows[0].cells
    for (const [field, value] of Object.entries(flags)) {
      assert.equal(cells[0].style[field], value)
      assert.equal(cells[1].style[field], undefined)
    }
  }
})

test('unrecognized HTML cell direction and switches cannot enable layout features', () => {
  const [block] = model.blocksFromHtml('<table><tr><td data-office-cell-text-direction="vertical" data-office-cell-hide-mark="yes" data-office-cell-no-wrap="1">A</td></tr></table>')
  const style = model.tableForBlock(block).rows[0].cells[0].style
  assert.equal(style.textDirection, undefined)
  assert.equal(style.tcHideMark, undefined)
  assert.equal(style.noWrap, undefined)
})

for (const promote of [false, true]) test(`independent physical sides survive one merged edge edit (promote=${promote})`, () => {
  const document = nativeContinuationDocument(), owner = ownerAt(document, 0, 0).cell
  const top = { width: 1, color: '#121212', style: 'dash' }
  const left = { width: 2, color: '#abcdef', style: 'solid' }
  for (const source of Object.values(owner.style.nativeContinuations)) {
    source.baseline.preferredWidth = { value: 1500, type: 'dxa' }
    source.baseline.tcBorders = { top: { style: 'dash', color: '#121212', width: 1 } }
  }
  Object.assign(owner.style, { borders: { top, left }, marginSides: ['top'], margin: { top: 4, right: 0, bottom: 0, left: 0 } })
  if (promote) {
    execute(document, view(document, rect(0, 0), 'row'), { id: 'doc.command.table-delete-rows', range: rect(0, 0) })
    const next = ownerAt(document, 0, 0).cell.style.nativeContinuations[1].baseline
    assert.deepEqual(next.tcMar, [null, null, 3, 0])
    assert.deepEqual(next.tcBorders, { right: { style: 'dot', color: '#123456', width: 2 } })
  }
  const end = promote ? 1 : 2
  execute(document, view(document, rect(0, 0, end, 0)), { id: 'doc.command.table-unmerge-cells' })
  const second = ownerAt(document, end - 1, 0).cell.style, last = ownerAt(document, end, 0).cell.style
  assert.deepEqual(second.preferredWidth, { type: 'pct', value: 37.5 })
  assert.deepEqual(second.borders, { left, right: { style: 'dot', color: '#123456', width: 2 } })
  assert.deepEqual(second.marginSides, ['top', 'bottom', 'left'])
  assert.equal(second.margin.left, 0)
  assert.deepEqual(last.borders, { left })
  assert.deepEqual(last.marginSides, ['top'])
  assert.equal(last.margin.top, 4)
  assert.deepEqual(last.preferredWidth, { type: 'auto' })
})

for (const mode of ['source', 'destination']) test(`merged paste preserves ${mode} defaults when later split`, () => {
  const source = fixture(1, 3), destination = fixture(1, 2), range = rect(0, 0, 0, 1)
  const inner = { width: 2, color: '#123456', style: 'dash' }
  sourceOf(source).style = { fill: '#112233', cellMargin: { top: 5, right: 6, bottom: 7, left: 8 }, borders: { insideVertical: inner } }
  sourceOf(destination).style = { fill: '#445566', cellMargin: { top: 9, right: 8, bottom: 7, left: 6 } }
  Object.assign(ownerAt(source, 0, 1).cell.style, { margin: { top: 0, right: 0, bottom: 0, left: 0 }, marginSides: ['left'] })
  execute(source, view(source, range), { id: 'doc.command.table-merge-cells' })
  const saved = copy(source), payload = clipboard.documentTableClipboardData(source, view(source, range).tableSelection)
  const target = view(destination, rect(0, 0))
  execute(destination, target, clipboard.documentTablePasteCommand(destination, target, payload, false, mode))
  execute(destination, view(destination, range), { id: 'doc.command.table-unmerge-cells' })
  const cell = ownerAt(destination, 0, 1).cell, table = sourceOf(destination)
  assert.deepEqual(style.documentTableCellMargin(table, cell), mode === 'source'
    ? { top: 5, right: 6, bottom: 7, left: 0 } : table.style.cellMargin)
  assert.equal(style.documentTableCellFill(table, cell), mode === 'source' ? '#112233' : '#445566')
  if (mode === 'source') assert.deepEqual(cell.style.borders.right, inner)
  assert.deepEqual(source, saved)
})

test('single rich cell over a local merge clears stale direct masks and partitions only the replacement', () => {
  const document = fixture(1, 3), range = rect(0, 0, 0, 1)
  Object.assign(ownerAt(document, 0, 0).cell.style, { marginSides: ['left'], margin: { top: 0, right: 0, bottom: 0, left: 0 }, verticalAlign: 'bottom' })
  ownerAt(document, 0, 1).cell.style.textDirection = 'btLr'
  execute(document, view(document, range), { id: 'doc.command.table-merge-cells' })
  const source = tableBlock('fresh', 1, 1), margin = { top: 1, right: 2, bottom: 3, left: 4 }
  model.tableForBlock(source).rows[0].cells[0].style = { margin, tcHideMark: false }
  const result = mutations.prepareDocumentTablePasteMutation(document, view(document, range), [source], { documentId: document.id, userId: 'editor' }).model
  assert.deepEqual(style.documentTableCellMargin(sourceOf(result), ownerAt(result, 0, 0).cell), margin)
  execute(result, view(result, range), { id: 'doc.command.table-unmerge-cells' })
  const first = ownerAt(result, 0, 0).cell, last = ownerAt(result, 0, 1).cell
  assert.equal(first.style.verticalAlign, 'top')
  assert.equal(first.style.tcHideMark, false)
  assert.equal(last.style.textDirection, 'btLr')
  assert.equal(model.runText(last.blocks[0].runs), '')
})

test('rich table input rejects invalid direction and nonboolean flags in covered slots and owners', () => {
  const document = fixture(1, 2)
  execute(document, view(document, rect(0, 0, 0, 1)), { id: 'doc.command.table-merge-cells' })
  const cell = ownerAt(document, 0, 0).cell
  for (const appearance of [cell.style, cell.mergeOrigin.cells[1].appearance]) {
    for (const [key, value] of Object.entries({ textDirection: 'bogus', tcHideMark: 'false', tcFitText: 1, noWrap: null })) {
      appearance[key] = value
      assert.throws(() => assertDocumentRichClipboardBlocks([document.blocks[1]]), /单元格文字/)
      delete appearance[key]
    }
  }
})

test('pinning through a vertical merge changes row flags only and supports undo', () => {
  const source = continuationFixture(), before = copy(sourceOf(source).rows)
  const { document, table } = open(source)
  assert.equal(table.pinHeaderRows(1), true)
  assert.equal(table.getHeaderRowCount(), 1)
  assert.deepEqual(sourceOf(document.getModel()).rows, before)
  document.undo()
  assert.equal(table.getHeaderRowCount(), 0)
  assert.deepEqual(sourceOf(document.getModel()).rows, before)
})

test('distributing part of a scaled grid preserves the outside tracks and native cell widths', () => {
  const input = fixture(2, 4), source = sourceOf(input)
  source.columnWidths = [40, 50, 90, 20]
  source.style = { ...source.style, preferredWidth: { type: 'dxa', value: 6000 } }
  source.rows[0].cells[0].style.preferredWidth = { type: 'pct', value: 20 }
  source.rows[0].cells[1].style.preferredWidth = { type: 'dxa', value: 750 }
  const { document, table } = open(input)
  assert.equal(table.distributeColumns(1, 2), true)
  const result = sourceOf(document.getModel())
  assert.deepEqual(result.columnWidths, [40, 70, 70, 20])
  assert.deepEqual(result.style.preferredWidth, source.style.preferredWidth)
  assert.deepEqual(result.rows[0].cells[0].style.preferredWidth, { type: 'pct', value: 20 })
  assert.deepEqual(result.rows[0].cells[1].style.preferredWidth, { type: 'dxa', value: 1050 })
  document.undo()
  assert.deepEqual(sourceOf(document.getModel()).columnWidths, source.columnWidths)
  document.redo()
  assert.equal(table.getColumnWidth(2), 70)
})

test('distribution uses stored heights and the command minimum even across covered rows', () => {
  const input = continuationFixture(), source = sourceOf(input)
  Object.assign(source.rows[0], { heightRule: 'exact', height: 1.5, allowSplit: false })
  delete source.rows[1].height
  source.rows[1].heightRule = 'auto'
  const { document, table } = open(input)
  assert.equal(table.distributeRows(0, 2), true)
  assert.deepEqual(table.getRowHeight(0), { heightRule: 'atLeast', height: 1, allowSplit: false })
  assert.equal(table.getRowHeight(1).height, 1)
  assert.equal(sourceOf(document.getModel()).rows[0].cells[0].rowSpan, 2)
  document.undo()
  assert.equal(table.getRowHeight(0).height, 1.5)
  assert.equal(table.getRowHeight(1).heightRule, 'auto')
})

test('Facade row and column headers retain covered slots while ordinary selection spans the owner', () => {
  const input = fixture(3, 3), source = sourceOf(input)
  Object.assign(source.rows[0].cells[0], { rowSpan: 2, colSpan: 2 })
  source.rows[0].cells.splice(1, 1)
  source.rows[1].cells.splice(0, 2)
  const { document, table } = open(input)
  const selection = () => document.getInputState().location.selection.tableSelection
  assert.equal(table.selectRow(1), true)
  assert.equal(selection().kind, 'row')
  assert.deepEqual(selection().range, rect(1, 0, 1, 2))
  assert.equal(table.selectColumn(1), true)
  assert.equal(selection().kind, 'column')
  assert.deepEqual(selection().range, rect(0, 1, 2, 1))
  assert.equal(table.selectCell(1, 1), true)
  assert.equal(selection().kind, 'cell')
  assert.deepEqual(selection().range, rect(0, 0, 1, 1))
  assert.equal(table.selectRange(rect(2, 2, 1, 1)), true)
  assert.deepEqual(selection().range, rect(0, 0, 2, 2))
  assert.equal(selection().kind, 'table')
  assert.throws(() => table.selectRange(rect(0, 1, -1, 0)), RangeError)
  assert.equal(selection().kind, 'table')
})

test('structural selection kinds distinguish whole, single and explicitly selected headers', () => {
  const document = fixture(1, 2)
  assert.equal(view(document, rect(0, 0)).tableSelection.kind, 'cell')
  assert.equal(view(document, rect(0, 0, 0, 1), 'cell').tableSelection.kind, 'table')
  assert.equal(view(document, rect(0, 0, 0, 1), 'row').tableSelection.kind, 'row')
  assert.equal(view(document, rect(0, 0), 'column').tableSelection.kind, 'column')
})

test('inserting before selected rows keeps both text endpoints on the original paragraphs', () => {
  const document = fixture(3, 2), selected = view(document, rect(1, 0, 2, 1), 'row', 2)
  const before = copy(selected)
  const next = execute(document, selected, { id: 'doc.command.table-insert-row', position: 'before' })
  assert.deepEqual(next.tableSelection.range, rect(3, 0, 4, 1))
  assert.equal(next.tableSelection.kind, 'row')
  assert.equal(next.tableSelection.pageAffinity, undefined)
  assert.equal(next.anchor.cellBlockId, before.anchor.cellBlockId)
  assert.equal(next.focus.cellBlockId, before.focus.cellBlockId)
  assert.equal(next.anchor.row, 3)
  assert.equal(next.focus.row, 4)
})

test('insertion at a table boundary does not select the new column, while insertion inside shifts the far end', () => {
  const document = fixture(2, 3), selected = view(document, rect(0, 0, 1, 2), 'table')
  const next = execute(document, selected, { id: 'doc.command.table-insert-column', column: 0, count: 1, position: 'before' })
  assert.equal(next.tableSelection.kind, 'range')
  assert.deepEqual(next.tableSelection.range, rect(0, 1, 1, 3))
  const interior = execute(document, next, { id: 'doc.command.table-insert-column', column: 1, count: 2, position: 'after' })
  assert.deepEqual(interior.tableSelection.range, rect(0, 1, 1, 5))
  assert.equal(interior.anchor.col, 1)
  assert.equal(interior.focus.col, 5)
})

test('native row margins keep sparse defaults separate from explicit cell sides and table edits', () => {
  const document = fixture(1, 1)
  const input = { details: { rowCount: 1, columnCount: 1, columnWidths: [100],
    nativeTableProperties: { version: 1, rows: [{ tableExceptions: { cellMarginTwips: { leftTwips: 0, bottomTwips: 60 } },
      cells: [{ columnIndex: 0, directMarginTwips: { bottomTwips: 30 } }] }] } },
    children: [{ type: 'table_cell', content: 'cell', details: { rowIndex: 0, columnIndex: 0, rowSpan: 1, style: {} } }] }
  const source = normalizeDocumentTable(input, 'table', (raw, id) => paragraph(id, raw.content))
  source.style.cellMargin = { top: 8, right: 8, bottom: 8, left: 8 }
  model.findDocumentBlock(document, 'table').metadata.table = source
  assert.deepEqual(source.rows[0].cellMargin, { left: 0, bottom: 4 })
  const api = open(document)
  assert.deepEqual(api.table.getCellMargin(0, 0), { top: 8, right: 8, bottom: 2, left: 0 })
  api.table.setCellMargin(rect(0, 0), null)
  assert.deepEqual(api.table.getCellMargin(0, 0), { top: 8, right: 8, bottom: 4, left: 0 })
  api.document.undo()
  assert.equal(api.table.getCellMargin(0, 0).bottom, 2)
})
