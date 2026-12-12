import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { afterEach, test } from 'vitest'
import { createPinia } from 'pinia'

import { FOffice } from '../src/api/facade.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createBlankDocument } from '../src/domain/model.ts'
const api = { FOffice, OfficeStudio, cloneModel, createBlankDocument }
import * as commands from '../src/features/document/commands/document-commands.ts'
import * as models from '../src/features/document/model/document-model.ts'
import { createDocumentTableViewSelection } from '../src/features/document/model/document-table-selection.ts'
import * as controlService from '../src/features/document/services/content-controls.ts'
import * as clipboard from '../src/features/document/services/document-clipboard.ts'
import * as toolbar from '../src/components/document/document-toolbar-state.ts'
import * as ribbon from '../src/components/document/document-ribbon.ts'
import * as tableInsertion from '../src/features/document/commands/table-insertion.ts'
import { createDocumentTableRibbon } from '../src/components/document/document-table-ribbon.ts'
import { documentTableMobileActions, tableDrawerPercent, tableDrawerRelease } from '../src/components/document/document-table-mobile-tools.ts'
import { createRibbonMenuModel, ribbonMenuInvocation } from '../src/platform/ribbon/ribbon-command-menu.ts'
import * as ribbonSchema from '../src/platform/ribbon/ribbon-schema.ts'
import { useEditorStore } from '../src/stores/editorStore.ts'
const studios = new Set()
afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear() })

function fixture(rows = 3, columns = 3) {
  const model = api.createBlankDocument()
  const before = { ...models.createParagraph('Before'), id: 'before' }
  const after = { ...models.createParagraph('After'), id: 'after' }
  const table = models.createTable(rows, columns)
  table.rows.forEach((row, r) => row.cells.forEach((cell, c) => {
    cell.blocks[0].id = `r${r}c${c}`
    cell.blocks[0].runs = [models.createRun(`R${r}C${c}`)]
    cell.style.fill = '#eef2ff'
  }))
  table.columnWidths = Array.from({ length: columns }, (_, i) => (i + 1) * 100)
  table.headerRowCount = 1
  model.blocks = [before, { ...models.createParagraph(), id: 'table', type: 'table', runs: [], metadata: { table } }, after]
  model.contentControls = []
  return { model, table }
}
function selection(model, row = 0, col = 0, endRow = row, endCol = col) {
  const table = models.tableForBlock(model.blocks.find((block) => block.id === 'table'))
  return {
    anchor: { blockId: 'table', row, col, cellBlockId: table.rows[row].cells[col].blocks[0].id, offset: 0 },
    focus: { blockId: 'table', row: endRow, col: endCol, cellBlockId: table.rows[endRow].cells[endCol].blocks[0].id, offset: 0 },
  }
}
function apply(model, range, id, params = {}) { return commands.executeDocumentCommand(model, range, { id: `doc.command.table-${id}`, ...params }) }
const currentTable = model => models.tableForBlock(model.blocks.find(block => block.id === 'table'))
const cellText = (cell) => cell.blocks.flatMap((block) => block.runs).map((run) => run.text).join('')

function openInsertionDocument(model = { ...api.createBlankDocument(), id: 'table-insertion-contract', blocks: [{ ...models.createParagraph('BeforeAfter'), id: 'table-insert-source' }] }) {
  const studio = new api.OfficeStudio({ document: model, pinia: createPinia() })
  studios.add(studio)
  studio.activateDocument(model.id)
  return { studio, document: api.FOffice.newAPI(studio).getActiveDocument() }
}

test('table context follows logical selection and exposes executable structural commands in its context menu', () => {
  const { model } = fixture()
  const state = toolbar.documentToolbarState(model, selection(model, 0, 1, 1, 2))
  assert.deepEqual(state.table, { blockId: 'table', startRow: 0, endRow: 1, startColumn: 1, endColumn: 2, rowCount: 3, columnCount: 3, hasMergedCells: false, canMergeCells: true, canUnmergeCells: false })
  const context = { state, canUndo: false, canRedo: false, outline: false, focus: false, paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true,
    table: { model, selection: selection(model, 0, 1, 1, 2), permission: { documentId: model.id, userId: 'local-user' }, mode: 'traditional', floatingToolbarOpen: false } }
  const tabs = ribbon.createDocumentRibbon(context)
  const tableTab = tabs.find(candidate => candidate.id === 'table')
  assert.equal(tableTab.contextual, true)
  assert.deepEqual(tableTab.groups.map(group => [group.id, group.items.length]), [['doc-table-style', 5], ['doc-table-layout', 6], ['doc-table-data', 2], ['doc-table-options', 4]])
  const align = items => items.find(item => item.id === 'doc-table-align')
  assert.equal(align(tableTab.groups.flatMap(group => group.items)).disabled, false)
  const pin = tableTab.groups.flatMap(group => group.items).find(item => item.id === 'doc-table-header')
  assert.equal(pin.commandId, 'doc.command.table-set-header-row-count')
  assert.equal(pin.params.count, 2)
  const modern = ribbon.createDocumentRibbon({ ...context, table: { ...context.table, mode: 'modern' } })
    .find(candidate => candidate.id === 'table').groups.flatMap(group => group.items)
  assert.equal(align(modern).disabled, true)
  assert.ok(align(modern).children.every(item => item.disabled))
  assert.ok(modern.filter(item => ['doc-table-title', 'doc-table-header'].includes(item.id)).every(item => item.hidden))
  // Docs Table UI MAIN_AREA structure group exposes insert and delete submenus.
  const menus = ribbon.documentTableContextMenuItems()
  assert.deepEqual(menus.map(menu => [menu.id, menu.type, menu.children.length]), [['doc.menu.table-insert', 'menu', 4], ['doc.menu.table-delete', 'menu', 3]])
  const items = menus.flatMap(menu => menu.children)
  assert.deepEqual(items.map(item => item.id), ['doc-context-row-before', 'doc-context-row-after', 'doc-context-column-before', 'doc-context-column-after', 'doc-context-delete-rows', 'doc-context-delete-columns', 'doc-context-delete-table'])
  for (const item of items) assert.ok(ribbon.documentCommandFromRibbon(item.commandId, item.params), item.title)
  assert.equal(ribbon.documentCommandFromRibbon('doc.command.table-insert-row', { position: 'inside' }), undefined)
  const plain = toolbar.documentToolbarState(model, models.collapsedSelection({ blockId: 'before', offset: 0 }))
  assert.equal(plain.table, undefined)
  assert.equal(ribbon.createDocumentRibbon({ ...context, state: plain, table: { ...context.table, selection: models.collapsedSelection({ blockId: 'before', offset: 0 }) } }).some((candidate) => candidate.id === 'table'), false)
})

test('floating border replacement clears inactive edges and ordinary border patches retain those edges', () => {
  const make = () => fixture(2, 2).model
  const preset = { tableId: 'table', range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }, preset: 'top' }
  for (const replacePreset of [false, true]) {
    const model = make(), view = createDocumentTableViewSelection(model, 'table', preset.range)
    commands.executeDocumentCommand(model, view, { id: 'doc.command.table-set-border', ...preset, preset: 'all',
      border: { width: 3, style: 'dash', color: '#123456' } })
    const command = ribbon.documentCommandFromRibbon('doc.command.table-set-border', { ...preset, replacePreset })
    commands.executeDocumentCommand(model, view, command)
    const cell = currentTable(model).rows[0].cells[0]
    assert.equal(cell.style.borders.top.width, 1)
    assert.equal(cell.style.borders.bottom.width, replacePreset ? 0 : 3)
    assert.equal(cell.style.borders.left.width, replacePreset ? 0 : 3)
  }
  assert.equal(ribbon.documentCommandFromRibbon('doc.command.table-set-border', { ...preset, replacePreset: 'true' }), undefined)
})

test('table floating paragraph and list types check and update only the top-left cell, retaining the structural range', () => {
  const { model } = fixture(2, 2)
  const permission = { documentId: model.id, userId: 'local-user' }
  const view = createDocumentTableViewSelection(model, 'table', { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 })
  model.permissionRules = [{ id: 'locked-neighbor', scope: 'paragraph', targetId: 'r0c1', action: 'edit', effect: 'deny', userIds: [] }]
  const command = ribbon.documentCommandFromRibbon('doc.command.set-paragraph-named-style', { namedStyle: 'heading2', tableScope: 'top-left' })
  assert.equal(commands.documentNamedParagraphStyleState(model, view).available, false)
  assert.equal(commands.documentNamedParagraphStyleState(model, view, undefined, 'top-left').available, true)
  assert.throws(() => commands.executeDocumentCommand(model, selection(model, 0, 0), command), /请选择表格范围/)
  const applied = commands.executeDocumentCommand(model, view, command)
  assert.deepEqual(applied.tableSelection, view.tableSelection)
  assert.deepEqual(currentTable(model).rows.flatMap(row => row.cells).map(cell => cell.blocks[0].metadata.namedStyleType),
    ['heading2', undefined, undefined, undefined])
  const list = ribbon.documentCommandFromRibbon('doc.command.set-block-type', { type: 'checklist', tableScope: 'top-left' })
  assert.equal(commands.canFormatDocumentParagraphs(model, view, permission), false)
  assert.equal(commands.canFormatDocumentParagraphs(model, view, permission, 'top-left'), true)
  assert.equal(ribbon.documentCommandFromRibbon('doc.command.set-block-type', { type: 'paragraph', tableScope: 'top-left' }), undefined)
  assert.deepEqual(commands.executeDocumentCommand(model, view, list).tableSelection, view.tableSelection)
  assert.deepEqual(currentTable(model).rows.flatMap(row => row.cells).map(cell => cell.blocks[0].type), ['checklist', 'paragraph', 'paragraph', 'paragraph'])
  model.permissionRules = [{ ...model.permissionRules[0], targetId: 'r0c0' }]
  assert.equal(commands.documentNamedParagraphStyleState(model, view, undefined, 'top-left').available, false)
  assert.equal(commands.canFormatDocumentParagraphs(model, view, permission, 'top-left'), false)
})

test('Docs brush and clear formatting resolve the fixed UI keys, not Sheets item translations', () => {
  const state = { marks: {}, mixedMarks: [], paragraph: {}, hasSelection: false }
  const requested = []
  const t = (key, fallback) => {
    requested.push(key)
    return ({ 'doc.ui.formatPainter': 'Brush override', 'doc.ui.clearFormatting': 'Clear override' })[key] ?? fallback
  }
  const tabs = ribbon.createDocumentRibbon({ state, paper: 'A4', orientation: 'portrait', zoom: 100 }, t)
  const items = tabs.flatMap(tab => tab.groups.flatMap(group => group.items))
  assert.equal(items.find(item => item.id === 'doc-format-painter').title, 'Brush override')
  assert.equal(items.find(item => item.id === 'doc-clear-format').title, 'Clear override')
  assert.ok(!requested.includes('items.sheet.operation.format-painter'))
})

test('table dropdown exposes the Univer size picker and inserts the confirmed dimensions through the canonical command', () => {
  const state = { marks: {}, mixedMarks: [], paragraph: { align: 'left', indent: 0 }, hasSelection: false }
  const items = ribbon.createDocumentRibbon({ state, canUndo: false, canRedo: false, outline: false, focus: false, paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: false })
    .flatMap((tab) => tab.groups.flatMap((group) => group.items))
  const table = items.find((item) => item.id === 'doc-table')
  assert.equal(table.type, 'menu')
  assert.equal(table.commandId, 'doc.command.create-table')
  assert.equal(table.popupCommandId, 'doc.command.create-table')
  assert.equal(typeof table.popupComponent, 'object')
  assert.deepEqual(table.params, { rowCount: 3, colCount: 5 })
  assert.equal(ribbon.documentCommandFromRibbon('doc.command.insert-table', { rows: 0, cols: 3 }), undefined)

  const workbench = readFileSync(new URL('../src/components/DocumentWorkbench.vue', import.meta.url), 'utf8')
  const dialog = readFileSync(new URL('../src/components/document/DocumentTableInsertDialog.vue', import.meta.url), 'utf8')
  assert.match(workbench, /case 'doc\.operation\.open-table':[\s\S]*?tableInsertOpen\.value = true/)
  assert.match(workbench, /DocumentTableInsertDialog v-model:open="tableInsertOpen"[^>]*@insert=/)
  assert.match(dialog, /reactive\(\{ rows: 3, columns: 5/)
  assert.match(dialog, /<Form :model="form"/)
  assert.match(dialog, /v-model:value="form.rows" :min="1" :max="rowLimit"/)
  assert.match(dialog, /v-model:value="form.columns" :min="1" :max="columnLimit"/)

  const model = api.createBlankDocument()
  const point = models.collapsedSelection({ blockId: model.blocks[0].id, offset: 0 })
  const confirmed = ribbon.documentCommandFromRibbon(table.popupCommandId, { rowCount: 4, colCount: 7 })
  const result = commands.executeDocumentCommand(model, point, confirmed)
  const inserted = model.blocks.find((block) => block.type === 'table')
  assert.equal(inserted.metadata.table.rows.length, 4)
  assert.equal(inserted.metadata.table.rows[0].cells.length, 7)
  assert.equal(result.focus.row, 0)
  assert.equal(result.focus.col, 0)
})

test('table creation aliases share the insertion size budget beyond the old 20 by 20 limit', () => {
  for (const [rows, columns] of [[3, 5], [21, 21], [10000, 25], [488, 512]]) {
    assert.deepEqual(tableInsertion.assertDocumentTableInsertionSize(rows, columns), { rows, columns })
    assert.deepEqual(ribbon.documentCommandFromRibbon('doc.command.create-table', { rowCount: rows, colCount: columns }), {
      id: 'doc.command.create-table', rowCount: rows, colCount: columns,
    })
    assert.deepEqual(ribbon.documentCommandFromRibbon('doc.command.insert-table', { rows, cols: columns }), {
      id: 'doc.command.insert-table', rows, cols: columns,
    })
  }
  for (const [rows, columns] of [[0, 3], [-1, 3], [1.5, 3], [NaN, 3], [Infinity, 3], [10001, 1], [1, 513], [600, 512], [Number.MAX_SAFE_INTEGER + 1, 1]]) {
    assert.throws(() => tableInsertion.assertDocumentTableInsertionSize(rows, columns), RangeError)
    assert.equal(ribbon.documentCommandFromRibbon('doc.command.create-table', { rowCount: rows, colCount: columns }), undefined)
    assert.equal(ribbon.documentCommandFromRibbon('doc.command.insert-table', { rows, cols: columns }), undefined)
  }
  for (const params of [{}, { rowCount: 3 }, { rowCount: '3', colCount: 5 }, { rowCount: null, colCount: 5 }]) {
    assert.equal(ribbon.documentCommandFromRibbon('doc.command.create-table', params), undefined)
  }
})

test('legacy and public creation reject the existing grid limits without publishing partial content or history', () => {
  const { studio, document } = openInsertionDocument(), before = api.cloneModel(document.getModel()), events = []
  const selection = models.collapsedSelection({ blockId: 'table-insert-source', offset: 6 })
  studio.events.addEvent('CommandExecuted', event => events.push(event.id))
  for (const [rows, columns] of [[10001, 1], [1, 513]]) {
    for (const command of [{ id: 'doc.command.insert-table', rows, cols: columns }, { id: 'doc.command.create-table', rowCount: rows, colCount: columns }]) {
      assert.throws(() => document.executeCommand(command, selection), /10000 行|512 列/)
      assert.deepEqual(document.getModel(), before); assert.equal(studio.editor.history.units[document.id].undo.length, 0)
    }
  }
  assert.deepEqual(events, [])
})

test('legacy insertion retains inferred dimensions, initial values, geometry and extension options', () => {
  const model = api.createBlankDocument()
  const values = [['One\nTwo', 'Right'], ['Bottom']]
  const options = { id: 'doc.command.insert-table', tableId: 'legacy-insert', values, columnWidths: [120, 180], rowHeights: [36, 42],
    cellMargin: { top: 3, right: 4, bottom: 5, left: 6 }, headerRowCount: 1, metadata: { retained: 'source' } }
  const before = structuredClone(options)
  const block = tableInsertion.createDocumentTableBlock(model, options), table = models.tableForBlock(block)
  assert.equal(block.id, 'legacy-insert'); assert.equal(block.metadata.retained, 'source')
  assert.deepEqual(table.rows.map(row => row.cells.map(cell => cell.blocks.map(paragraph => models.runText(paragraph.runs)))), [
    [['One', 'Two'], ['Right']], [['Bottom'], ['']],
  ])
  assert.deepEqual(table.columnWidths, [120, 180]); assert.deepEqual(table.rows.map(row => row.height), [36, 42])
  assert.deepEqual(table.style.cellMargin, options.cellMargin); assert.equal(table.headerRowCount, 1)
  assert.deepEqual(options, before)
  const defaultTable = models.tableForBlock(tableInsertion.createDocumentTableBlock(model, { id: 'doc.command.insert-table' }))
  assert.equal(defaultTable.rows.length, 1); assert.equal(defaultTable.rows[0].cells.length, 1)
  assert.deepEqual(defaultTable.columnWidths, [100]); assert.equal(defaultTable.style.width, 100)
})

test('canonical table creation divides the page content width while legacy insertion retains its column default', () => {
  for (const id of ['doc.command.create-table', 'doc.command.insert-table']) {
    const model = api.createBlankDocument()
    model.page = { ...model.page, width: 540, marginLeft: 90, marginRight: 90 }
    const command = id === 'doc.command.create-table' ? { id, rowCount: 2, colCount: 3 } : { id, rows: 2, cols: 3 }
    const before = structuredClone(command)
    commands.executeDocumentCommand(model, models.collapsedSelection({ blockId: model.blocks[0].id, offset: 0 }), command)
    const table = models.tableForBlock(model.blocks.find(block => block.type === 'table'))
    assert.deepEqual(table.columnWidths, id === 'doc.command.create-table' ? [120, 120, 120] : [100, 100, 100])
    assert.equal(table.style.width, id === 'doc.command.create-table' ? 360 : 300)
    assert.deepEqual(command, before)
  }
})

test('canonical creation uses Docs cell spacing and auto rows without overriding explicit dimensions', () => {
  const model = api.createBlankDocument()
  const create = options => models.tableForBlock(tableInsertion.createDocumentTableBlock(model, { id: 'doc.command.create-table', rowCount: 2, colCount: 2, ...options }))
  const table = create({})
  assert.deepEqual(table.style.cellMargin, { top: 5, bottom: 5, left: 10, right: 10 })
  for (const row of table.rows) {
    assert.deepEqual([row.height, row.heightRule], [30, 'auto'])
    for (const cell of row.cells) {
      const style = cell.blocks[0].style
      assert.deepEqual([style.spaceBefore, style.spacingRule, style.lineHeight, style.spaceAfter], [3, 'auto', 2, 0])
    }
  }
  const margin = { top: 0, bottom: 1, left: 2, right: 3 }
  const custom = create({ cellMargin: margin, rowHeights: [30, 40] })
  assert.deepEqual(custom.style.cellMargin, margin)
  assert.deepEqual(custom.rows.map(row => [row.height, row.heightRule]), [[30, 'atLeast'], [40, 'atLeast']])
})

test('canonical defaults use the actual insertion target and actual text-column width across sections and reversed selections', () => {
  for (const target of [
    { options: {}, anchor: 'second-source', focus: 'second-source', width: 240 },
    { options: { offset: 0 }, anchor: 'second-source', focus: 'second-source', width: 130 },
    { options: { position: 'documentEnd' }, anchor: 'first-source', focus: 'first-source', width: 240 },
    { options: { position: 'offset' }, anchor: 'first-source', focus: 'second-source', width: 240 },
    { options: {}, anchor: 'second-source', focus: 'first-source', width: 130 },
    { options: { position: 'documentEnd', offset: 0 }, anchor: 'second-source', focus: 'second-source', width: 130 },
  ]) {
    const model = api.createBlankDocument()
    model.page = { ...model.page, width: 540, marginLeft: 90, marginRight: 90 }
    model.sectionSetup = { width: 600, marginLeft: 75, marginRight: 75, columnCount: 3, columnGap: 30 }
    model.blocks = [{ ...models.createParagraph('Before'), id: 'first-source' },
      { ...models.createParagraph(), id: 'insert-section', type: 'sectionBreak', runs: [],
        sectionBreak: { type: 'nextPage', setup: { width: 720, marginLeft: 90, marginRight: 120, columnCount: 2, columnGap: 30 } } },
      { ...models.createParagraph('After'), id: 'second-source' }]
    const selection = { anchor: { blockId: target.anchor, offset: 0 }, focus: { blockId: target.focus, offset: 0 } }
    commands.executeDocumentCommand(model, selection, { id: 'doc.command.create-table', rowCount: 1, colCount: 3, ...target.options })
    const table = models.tableForBlock(model.blocks.find(block => block.type === 'table'))
    assert.deepEqual(table.columnWidths, [target.width / 3, target.width / 3, target.width / 3])
    assert.equal(table.style.width, target.width)
  }
})

test('canonical defaults preserve explicit column sizes and the existing style patch precedence', () => {
  for (const target of [
    { options: { width: 600 }, widths: [200, 200, 200] },
    { options: { columnWidths: [80] }, widths: [80, 120, 120] },
    { options: { width: 600, columnWidths: [80] }, widths: [80, 200, 200] },
    { options: { columnWidths: [80, 120, 160] }, widths: [80, 120, 160] },
    { options: { width: 450, columnWidths: [90, 180, 270], style: { width: 1080 } }, widths: [180, 360, 540] },
    { options: { width: 450, columnWidths: [90, 180, 270], style: { columnWidths: [50, 100, 150], width: 600 } }, widths: [100, 200, 300] },
  ]) {
    const model = api.createBlankDocument()
    model.page = { ...model.page, width: 540, marginLeft: 90, marginRight: 90 }
    const command = { id: 'doc.command.create-table', rowCount: 1, colCount: 3, ...target.options }, before = structuredClone(command)
    const table = models.tableForBlock(tableInsertion.createDocumentTableBlock(model, command))
    assert.deepEqual(table.columnWidths, target.widths)
    assert.equal(table.style.width, target.widths.reduce((sum, width) => sum + width, 0))
    assert.deepEqual(command, before)
  }
})

test('nested canonical tables use the actual parent cell content width', () => {
  const { model } = fixture()
  model.page = { ...model.page, width: 540, marginLeft: 90, marginRight: 90 }
  model.blocks.splice(1, 0, { ...models.createParagraph(), id: 'nested-insert-section', type: 'sectionBreak', runs: [],
    sectionBreak: { type: 'nextPage', setup: { width: 600, marginLeft: 30, marginRight: 30, columnCount: 2, columnGap: 30 } } })
  const result = commands.executeDocumentCommand(model, selection(model), { id: 'doc.command.create-table', rowCount: 1, colCount: 3 })
  const table = models.tableForBlock(models.findDocumentBlock(model, result.focus.blockId))
  assert.deepEqual(table.columnWidths, [28, 28, 28]); assert.equal(table.style.width, 84)
  assert.deepEqual(currentTable(model).columnWidths, [100, 200, 300])
})

test('registered create-table envelopes insert one real 21 by 21 table with one event and reversible saved history', () => {
  const { studio, document } = openInsertionDocument(), before = api.cloneModel(document.getModel()), events = []
  studio.events.addEvent('CommandExecuted', event => events.push(event.id))
  const result = studio.executeCommandSync('doc.command.create-table', {
    unitId: document.id, selection: models.collapsedSelection({ blockId: 'table-insert-source', offset: 6 }),
    command: { id: 'doc.command.create-table', rowCount: 21, colCount: 21 },
  })
  assert.equal(result.changed, true)
  const block = document.getModel().blocks.find(block => block.type === 'table'), table = models.tableForBlock(block)
  assert.equal(table.rows.length, 21); assert.equal(table.rows[0].cells.length, 21)
  assert.equal(result.selection.focus.blockId, block.id); assert.equal(result.selection.focus.row, 0); assert.equal(result.selection.focus.col, 0)
  assert.equal(document.getModel().blocks.filter(block => block.type === 'paragraph').map(block => models.runText(block.runs)).join(''), 'BeforeAfter')
  assert.deepEqual(events, ['doc.command.create-table']); assert.equal(studio.editor.history.units[document.id].undo.length, 1)
  assert.equal(document.undo(), true); assert.deepEqual(document.getModel(), before)
  assert.equal(document.redo(), true)
  const saved = document.save(), reopened = openInsertionDocument(api.cloneModel(saved)).document
  assert.deepEqual(JSON.parse(JSON.stringify(reopened.getSnapshot().body)), JSON.parse(JSON.stringify(saved.body)))
})

test('flat create-table uses the current input selection and publishes one content transaction', () => {
  const { studio, document } = openInsertionDocument(), events = []
  document.setInputSelection(models.collapsedSelection({ blockId: 'table-insert-source', offset: 6 }))
  const before = api.cloneModel(document.getModel())
  studio.events.addEvent('CommandExecuted', event => events.push(event.id))
  assert.equal(studio.executeCommandSync('doc.command.create-table', { rowCount: 3, colCount: 5 }), true)
  const block = document.getModel().blocks.find(block => block.type === 'table')
  assert.equal(models.tableForBlock(block).rows.length, 3); assert.equal(models.tableForBlock(block).rows[0].cells.length, 5)
  assert.deepEqual(models.tableForBlock(block).columnWidths, [130, 130, 130, 130, 130]); assert.equal(models.tableForBlock(block).style.width, 650)
  assert.equal(document.getModel().blocks.filter(block => block.type === 'paragraph').map(block => models.runText(block.runs)).join(''), 'BeforeAfter')
  assert.deepEqual(events, ['doc.command.create-table']); assert.equal(studio.editor.history.units[document.id].undo.length, 1)
  assert.equal(document.undo(), true); assert.deepEqual(document.getModel(), before); assert.equal(document.redo(), true)
  const saved = document.save(), reopened = openInsertionDocument(api.cloneModel(saved)).document
  assert.deepEqual(JSON.parse(JSON.stringify(reopened.getSnapshot().body)), JSON.parse(JSON.stringify(saved.body)))
})

test('invalid or unrepresentable public table sizes reject flat and envelope commands without publishing content or history', () => {
  const { studio, document } = openInsertionDocument(), events = []
  const selection = models.collapsedSelection({ blockId: 'table-insert-source', offset: 6 })
  document.setInputSelection(selection)
  const before = api.cloneModel(document.getModel())
  studio.events.addEvent('CommandExecuted', event => events.push(event.id))
  for (const params of [{}, { rowCount: 3 }, { colCount: 5 }, { rowCount: null, colCount: 5 }, { rowCount: '3', colCount: 5 },
    { rowCount: 0, colCount: 5 }, { rowCount: 1.5, colCount: 5 }, { rowCount: 10001, colCount: 1 }, { rowCount: 1, colCount: 513 }, { rowCount: 600, colCount: 512 }]) {
    for (const input of [params, { unitId: document.id, selection, command: { id: 'doc.command.create-table', ...params } }]) {
      assert.throws(() => studio.executeCommandSync('doc.command.create-table', input), RangeError)
      assert.deepEqual(document.getModel(), before); assert.equal(studio.editor.history.units[document.id].undo.length, 0)
    }
  }
  assert.deepEqual(events, [])
})

test('flat table creation refuses absent or invalid input sessions and an active Sheets workbench', () => {
  for (const target of ['missing-selection', 'invalid-selection', 'sheets']) {
    const { studio, document } = openInsertionDocument()
    if (target !== 'missing-selection') document.setInputSelection(models.collapsedSelection({ blockId: 'table-insert-source', offset: 6 }))
    if (target === 'invalid-selection') studio.documentInput.invalidate(document.id)
    if (target === 'sheets') studio.activateWorkbook(studio.activeWorkbookId)
    const before = api.cloneModel(document.getModel())
    assert.equal(studio.executeCommandSync('doc.command.create-table', { rowCount: 3, colCount: 5 }), false)
    assert.deepEqual(document.getModel(), before); assert.equal(studio.editor.history.units[document.id].undo.length, 0)
  }
})

test('flat and envelope table creation keep a footnote block host through history and snapshot reopening', () => {
  for (const mode of ['flat', 'envelope']) {
    const model = { ...api.createBlankDocument(), id: 'table-insertion-footnote-contract', blocks: [{ ...models.createParagraph('Body'), id: 'body-source' }] }
    model.page = { ...model.page, width: 540, marginLeft: 90, marginRight: 90 }
    model.blocks.unshift({ ...models.createParagraph('Before'), id: 'footnote-before' },
      { ...models.createParagraph(), id: 'footnote-section', type: 'sectionBreak', runs: [],
        sectionBreak: { type: 'nextPage', setup: { width: 720, marginLeft: 90, marginRight: 120, columnCount: 2, columnGap: 30 } } })
    const reference = models.createRun('1', { metadata: { note: { kind: 'footnote', noteId: 'note' } } })
    model.blocks[2].runs.push(reference)
    model.footnotes = { note: { id: 'note', text: 'Note', referenceBlockId: 'body-source', referenceRunId: reference.id,
      content: { runs: [], paragraphs: [], blocks: [{ ...models.createParagraph('Note'), id: 'note-source' }] } } }
    const { studio, document } = openInsertionDocument(model), before = api.cloneModel(document.getModel()), events = []
    const host = { kind: 'note', noteKind: 'footnote', noteId: 'note' }, selection = models.collapsedSelection({ blockId: 'note-source', offset: 4 })
    document.setInputSelection(selection, undefined, host)
    studio.events.addEvent('CommandExecuted', event => events.push(event.id))
    const params = { rowCount: 2, colCount: 3 }
    const input = mode === 'flat' ? params : { unitId: document.id, selection, command: { id: 'doc.command.create-table', ...params, host } }
    const result = studio.executeCommandSync('doc.command.create-table', input)
    assert.equal(mode === 'flat' ? result : result.changed, true)
    if (mode === 'envelope') assert.deepEqual(result.host, host)
    assert.deepEqual(document.getModel().blocks, before.blocks)
    const block = document.getModel().footnotes.note.content.blocks.find(block => block.type === 'table')
    assert.equal(models.tableForBlock(block).rows.length, 2); assert.equal(models.tableForBlock(block).rows[0].cells.length, 3)
    assert.deepEqual(models.tableForBlock(block).columnWidths, [170, 170, 170]); assert.equal(models.tableForBlock(block).style.width, 510)
    assert.deepEqual(events, ['doc.command.create-table']); assert.equal(studio.editor.history.units[document.id].undo.length, 1)
    assert.equal(document.undo(), true); assert.deepEqual(document.getModel(), before); assert.equal(document.redo(), true)
    const saved = document.save(), reopened = openInsertionDocument(api.cloneModel(saved)).document
    assert.equal(reopened.getSnapshot().footnotes.note.body.dataStream, saved.footnotes.note.body.dataStream)
    const reopenedBody = reopened.getSnapshot().footnotes.note.body
    for (const [index, section] of saved.footnotes.note.body.sectionBreaks.entries()) {
      for (const [key, value] of Object.entries(section)) assert.deepEqual(reopenedBody.sectionBreaks[index][key], value)
    }
    const reopenedTable = models.tableForBlock(reopened.getModel().footnotes.note.content.blocks.find(block => block.type === 'table'))
    for (const row of reopenedTable.rows) for (const cell of row.cells) {
      const source = cell.style.univerBodyCellSectionSource
      assert.ok(reopenedBody.sectionBreaks.some(section => section.sectionId === source.sectionId && section.startIndex === source.startIndex))
    }
    assert.deepEqual(tablePersistence(reopened.getModel().footnotes.note.content.blocks.find(block => block.type === 'table').metadata.table), tablePersistence(document.getModel().footnotes.note.content.blocks.find(block => block.type === 'table').metadata.table))
  }
})

test('emoji and symbol selectors render inside toolbar popovers and insert through the document command path', () => {
  const state = { marks: {}, mixedMarks: [], paragraph: { align: 'left', indent: 0 }, hasSelection: false }
  const items = ribbon.createDocumentRibbon({ state, canUndo: false, canRedo: false, outline: false, focus: false, paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: false })
    .flatMap((tab) => tab.groups.flatMap((group) => group.items))
  const emoji = items.find((item) => item.id === 'doc-emoji')
  const symbol = items.find((item) => item.id === 'doc-symbol')
  assert.equal(emoji.type, 'menu')
  assert.equal(emoji.popupProps.mode, 'emoji')
  assert.equal(emoji.popupCommandId, 'doc.command.insert-special-character')
  assert.equal(symbol.type, 'menu')
  assert.equal(symbol.popupProps.mode, 'symbol')

  const picker = readFileSync(new URL('../src/components/document/DocumentCharacterPicker.vue', import.meta.url), 'utf8')
  const ribbonItem = readFileSync(new URL('../src/platform/ribbon/RibbonItem.vue', import.meta.url), 'utf8')
  const workbench = readFileSync(new URL('../src/components/DocumentWorkbench.vue', import.meta.url), 'utf8')
  assert.doesNotMatch(picker, /<Modal/)
  assert.match(ribbonItem, /item\.popupComponent/)
  assert.match(ribbonItem, /:destroy-on-hidden="!item\.popupComponent"/)
  assert.match(workbench, /const specialCharacter = id === 'doc\.command\.insert-special-character'/)
})

test('document ribbon groups follow the fixed Home, Insert, and View ordering', () => {
  const state = { marks: {}, mixedMarks: [], paragraph: { align: 'left', indent: 0 }, hasSelection: false }
  const tabs = ribbon.createDocumentRibbon({ state, canUndo: false, canRedo: false, outline: false, focus: false, paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: false, tableOfContents: { available: true, insertDisabled: false, editDisabled: false } })
  const home = tabs.find((tab) => tab.id === 'home')
  const insert = tabs.find((tab) => tab.id === 'insert')
  const view = tabs.find((tab) => tab.id === 'view')
  assert.deepEqual(home.groups.map((group) => group.id), ['doc-history', 'doc-format', 'doc-layout', 'doc-others', 'doc-layout-extensions', 'doc-home-extensions'])
  assert.deepEqual(insert.groups.map((group) => group.id), ['doc-insert-media', 'doc-insert-cell', 'doc-insert-structured-blocks', 'doc-insert-extensions'])
  assert.deepEqual(view.groups.map((group) => group.id), ['doc-display'])
  assert.ok(home.groups.find((group) => group.id === 'doc-others').items.some((item) => item.id === 'doc-find'))
  assert.equal(home.groups[1].items.some((item) => item.id === 'doc-find'), false)
  assert.equal(insert.groups[0].items.find((item) => item.id === 'doc-code-block').commandId, 'doc.operation.insert-code-block')
  assert.equal(home.groups[0].items.find((item) => item.id === 'doc-format-painter').subId, 'ui.operation.continuous-format-painter')
  const paragraphExtensions = home.groups.find((group) => group.id === 'doc-layout-extensions')
  assert.deepEqual(ribbonSchema.visibleRibbonItems(paragraphExtensions.items).map((item) => item.id), ['doc-indent-less', 'doc-indent-more', 'doc-line-height', 'doc-paragraph-spacing', 'doc-extra-styles'])
})

test('document Insert places code and math in Media, content controls below TOC, and comments together in Tools', () => {
  const state = { marks: {}, mixedMarks: [], paragraph: { align: 'left', indent: 0 }, hasSelection: false }
  const tabs = ribbon.createDocumentRibbon({ state, canUndo: false, canRedo: false, outline: false, focus: false, paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true })
  const insert = tabs.find((tab) => tab.id === 'insert')
  const media = insert.groups.find((group) => group.id === 'doc-insert-media')
  const cell = insert.groups.find((group) => group.id === 'doc-insert-cell')
  const extensions = insert.groups.find((group) => group.id === 'doc-insert-extensions')
  const placements = new Map(ribbonSchema.placeRibbonGridItems(media.items).map(({ item, row, column, rowSpan }) => [item.id, { row, column, rowSpan }]))
  const extensionPlacements = new Map(ribbonSchema.placeRibbonGridItems(extensions.items).map(({ item, row, column, rowSpan }) => [item.id, { row, column, rowSpan }]))

  assert.deepEqual(placements.get('doc-breaks'), { row: 1, column: 1, rowSpan: 2 })
  assert.deepEqual(placements.get('doc-table'), { row: 1, column: 2, rowSpan: 1 })
  assert.deepEqual(placements.get('doc-emoji'), { row: 1, column: 3, rowSpan: 1 })
  assert.deepEqual(placements.get('doc-symbol'), { row: 2, column: 3, rowSpan: 1 })
  assert.deepEqual(placements.get('doc-image'), { row: 1, column: 4, rowSpan: 1 })
  assert.deepEqual(placements.get('doc-link'), { row: 1, column: 5, rowSpan: 1 })
  assert.deepEqual(placements.get('doc-divider'), { row: 2, column: 5, rowSpan: 1 })
  assert.deepEqual(placements.get('doc-code-block'), { row: 1, column: 7, rowSpan: 1 })
  assert.deepEqual(placements.get('doc-latex'), { row: 2, column: 7, rowSpan: 1 })
  const control = cell.items.find(item => item.id === 'doc-controls')
  assert.deepEqual(control.gridLayout, { row: 2, column: 1, showLabel: true })
  assert.equal(control.type, 'menu')
  assert.equal(ribbonSchema.ribbonInvocation(control), undefined)
  assert.deepEqual(ribbonSchema.ribbonInvocation(control.children[0]), { commandId: 'doc.operation.insert-content-control', params: 'richText' })
  assert.deepEqual(extensionPlacements.get('doc-comment-toggle'), { row: 1, column: 1, rowSpan: 1 })
  assert.deepEqual(extensionPlacements.get('doc-comment-add'), { row: 2, column: 1, rowSpan: 1 })
})

test('document fixed roots preserve source two-row grid coordinates and baseline root counts', () => {
  const state = { marks: {}, mixedMarks: [], paragraph: { align: 'left', indent: 0 }, hasSelection: false }
  const tabs = ribbon.createDocumentRibbon({ state, canUndo: false, canRedo: false, outline: false, focus: false, fullscreen: false, paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: false })
  const group = (tabId, groupId) => tabs.find((tab) => tab.id === tabId).groups.find((candidate) => candidate.id === groupId)
  const placementMap = (tabId, groupId) => new Map(ribbonSchema.placeRibbonGridItems(group(tabId, groupId).items).map(({ item, row, column, rowSpan, columnSpan }) => [item.id, { row, column, rowSpan, columnSpan }]))
  const history = placementMap('home', 'doc-history')
  const format = placementMap('home', 'doc-format')
  const layout = placementMap('home', 'doc-layout')
  const view = placementMap('view', 'doc-display')

  assert.deepEqual(history.get('doc-undo'), { row: 1, column: 1, rowSpan: 1, columnSpan: 1 })
  assert.deepEqual(history.get('doc-format-painter'), { row: 1, column: 2, rowSpan: 1, columnSpan: 1 })
  assert.deepEqual(history.get('doc-redo'), { row: 2, column: 1, rowSpan: 1, columnSpan: 1 })
  assert.deepEqual(history.get('doc-clear-format'), { row: 2, column: 2, rowSpan: 1, columnSpan: 1 })
  assert.deepEqual(history.get('doc-paste'), { row: 1, column: 3, rowSpan: 2, columnSpan: 1 })
  assert.deepEqual(format.get('doc-block-style'), { row: 1, column: 1, rowSpan: 1, columnSpan: 2 })
  assert.deepEqual(format.get('doc-font-family'), { row: 1, column: 3, rowSpan: 1, columnSpan: 4 })
  assert.deepEqual(format.get('doc-font-size'), { row: 1, column: 7, rowSpan: 1, columnSpan: 2 })
  assert.deepEqual(format.get('doc-superscript'), { row: 2, column: 5, rowSpan: 1, columnSpan: 1 })
  assert.deepEqual(format.get('doc-subscript'), { row: 2, column: 6, rowSpan: 1, columnSpan: 1 })
  assert.deepEqual(format.get('doc-highlight'), { row: 2, column: 7, rowSpan: 1, columnSpan: 1 })
  assert.deepEqual(format.get('doc-text-color'), { row: 2, column: 8, rowSpan: 1, columnSpan: 1 })
  assert.deepEqual(layout.get('doc-align'), { row: 1, column: 1, rowSpan: 1, columnSpan: 1 })
  assert.deepEqual(layout.get('doc-numbered'), { row: 2, column: 1, rowSpan: 1, columnSpan: 1 })
  assert.deepEqual(layout.get('doc-bullet'), { row: 1, column: 2, rowSpan: 1, columnSpan: 1 })
  assert.deepEqual(layout.get('doc-checklist'), { row: 2, column: 2, rowSpan: 1, columnSpan: 1 })
  assert.deepEqual(layout.get('doc-header-footer'), { row: 1, column: 3, rowSpan: 2, columnSpan: 1 })
  assert.deepEqual(view.get('doc-page-settings'), { row: 1, column: 1, rowSpan: 2, columnSpan: 1 })
  assert.deepEqual(view.get('doc-zoom'), { row: 1, column: 2, rowSpan: 1, columnSpan: 1 })
  assert.deepEqual(view.get('doc-fullscreen'), { row: 2, column: 2, rowSpan: 1, columnSpan: 1 })
})

test('inserted rows preserve the table style, existing cells and header semantics, while receiving unique empty models', () => {
  const { model } = fixture()
  const original = structuredClone(model)
  const result = apply(model, selection(model, 0, 1), 'insert-row', { position: 'before' })
  const table = currentTable(model)
  assert.equal(table.rows.length, 4)
  assert.equal(table.headerRowCount, 2)
  assert.deepEqual(table.rows.slice(1), original.blocks[1].metadata.table.rows)
  assert.ok(table.rows[0].cells.every((cell) => cellText(cell) === '' && cell.style.fill === '#eef2ff'))
  assert.equal(result.focus.row, 0)
  assert.equal(result.focus.col, 1)
  assert.equal(result.focus.cellBlockId, table.rows[0].cells[1].blocks[0].id)
  const ids = table.rows.flatMap((row) => [row.id, ...row.cells.flatMap((cell) => [cell.id, ...cell.blocks.map((block) => block.id)])])
  assert.equal(new Set(ids).size, ids.length)
  assert.deepEqual([model.blocks[0], model.blocks[2]], [original.blocks[0], original.blocks[2]])
})

test('inserted columns update widths and retain existing paragraph identities and control anchors', () => {
  const { model } = fixture()
  const before = currentTable(model)
  controlService.createDocumentContentControl(model, { id: 'anchor', type: 'text', blockId: 'r0c2', startOffset: 0, endOffset: 4 })
  const original = structuredClone(before.rows)
  const originalTableWidth = before.columnWidths.reduce((sum, width) => sum + width, 0)
  const range = apply(model, selection(model, 1, 1), 'insert-column', { position: 'after' })
  const table = currentTable(model)
  assert.equal(table.columnWidths.length, 4)
  assert.ok(Math.abs(table.columnWidths.reduce((sum, width) => sum + width, 0) - originalTableWidth) < 1e-9)
  assert.ok(Math.abs(table.columnWidths[1] - table.columnWidths[2]) < 1e-9)
  assert.equal(range.focus.col, 2)
  for (let r = 0; r < 3; r++) {
    assert.deepEqual(table.rows[r].cells[3], { ...original[r].cells[2], columnIndex: 3 })
    assert.equal(cellText(table.rows[r].cells[2]), '')
  }
  assert.equal(controlService.contentControlText(model, model.contentControls[0]), 'R0C2')
})

test('clamping a caret after structural undo retains its table cell coordinate when paragraph IDs change', () => {
  const { model } = fixture()
  const old = { blockId: 'table', row: 1, col: 2, cellBlockId: 'removed-paragraph', offset: 999 }
  assert.deepEqual(models.clampPoint(model, old), { blockId: 'table', row: 1, col: 2, cellBlockId: 'r1c2', offset: 4 })
  assert.deepEqual(models.clampPoint(model, { ...old, row: 99, col: 99 }), { blockId: 'table', row: 2, col: 2, cellBlockId: 'r2c2', offset: 4 })
})

test('deleting a row range adjusts repeating headers, removes unlocked anchors, and selects the surviving row', () => {
  const { model } = fixture(4, 2)
  currentTable(model).headerRowCount = 2
  controlService.createDocumentContentControl(model, { id: 'remove', type: 'text', blockId: 'r0c0', startOffset: 0, endOffset: 4 })
  controlService.createDocumentContentControl(model, { id: 'keep', type: 'text', blockId: 'r3c1', startOffset: 0, endOffset: 4, lock: 'sdtLocked' })
  const result = apply(model, selection(model, 0, 0, 1, 1), 'delete-rows')
  const table = currentTable(model)
  assert.equal(table.headerRowCount, 0)
  assert.equal(table.rows.length, 2)
  assert.equal(cellText(table.rows[0].cells[0]), 'R2C0')
  assert.equal(result.focus.cellBlockId, 'r2c0')
  assert.deepEqual(model.contentControls.map((control) => control.id), ['keep'])
})

test('deleting a column range updates widths and keeps the caret inside the remaining grid', () => {
  const { model } = fixture(2, 4)
  const result = apply(model, selection(model, 0, 1, 1, 2), 'delete-columns')
  const table = currentTable(model)
  assert.deepEqual(table.columnWidths, [100, 400])
  assert.deepEqual(table.rows.map((row) => row.cells.map(cellText)), [['R0C0', 'R0C3'], ['R1C0', 'R1C3']])
  assert.equal(result.focus.col, 1)
  assert.equal(result.focus.cellBlockId, 'r0c3')
})

test('deleting the last row or column removes the table and places input in the following paragraph', () => {
  for (const id of ['delete-rows', 'delete-columns']) {
    const { model } = fixture(1, 1)
    const result = apply(model, selection(model), id)
    assert.deepEqual(model.blocks.map((block) => block.id), ['before', 'after'])
    assert.deepEqual(result, models.collapsedSelection({ blockId: 'after', offset: 0 }))
  }
})

test('deleting the only table leaves one real editable paragraph', () => {
  const { model } = fixture(1, 1)
  model.blocks = [model.blocks[1]]
  const result = apply(model, selection(model), 'delete')
  assert.equal(model.blocks.length, 1)
  assert.equal(model.blocks[0].type, 'paragraph')
  assert.equal(result.focus.blockId, model.blocks[0].id)
  assert.deepEqual(models.textTargets(model), [{ blockId: model.blocks[0].id }])
})

test('deleting a row, column, or table preflights every locked descendant without partial anchor removal', () => {
  for (const id of ['delete-rows', 'delete-columns', 'delete']) {
    const { model } = fixture(2, 2)
    controlService.createDocumentContentControl(model, { id: 'unlocked', type: 'text', blockId: 'r0c0', startOffset: 0, endOffset: 4 })
    controlService.createDocumentContentControl(model, { id: 'locked', type: 'text', blockId: 'r0c1', startOffset: 0, endOffset: 4, lock: 'controlLocked' })
    const original = structuredClone(model)
    assert.throws(() => apply(model, selection(model, 0, 0, 0, 1), id), /locked|锁定/)
    assert.deepEqual(model, original)
  }
})

test('table deletion also checks controls in nested table descendants', () => {
  const { model, table } = fixture(2, 2)
  const nested = models.createTable(1, 1)
  nested.rows[0].cells[0].blocks[0].id = 'nested-paragraph'
  const block = { ...models.createParagraph(), type: 'table', runs: [], metadata: { table: nested } }
  table.rows[0].cells[1].blocks.push(block)
  model.contentControls = [{ id: 'nested-lock', type: 'text', blockId: 'nested-paragraph', startOffset: 0, endOffset: 0, lock: 'sdtLocked' }]
  const original = structuredClone(model)
  assert.throws(() => apply(model, selection(model), 'delete-rows'), /locked|锁定/)
  assert.deepEqual(model, original)
})

test('matching horizontal merge layouts support structural edits and preserve their logical column widths', () => {
  const { model } = fixture(3, 3)
  let table = currentTable(model)
  table.rows.forEach((row) => { row.cells[1].colSpan = 2; row.cells[2].columnIndex = 3 })
  table.columnWidths = [100, 200, 300, 400]
  const originalWidth = table.columnWidths.reduce((sum, width) => sum + width, 0)
  const insertedRow = apply(model, selection(model, 1, 0), 'insert-row', { position: 'after' })
  table = currentTable(model)
  assert.equal(table.rows[2].cells[1].colSpan, 2)
  assert.equal(insertedRow.focus.row, 2)
  assert.deepEqual(table.columnWidths, [100, 200, 300, 400])

  const insertedColumn = apply(model, selection(model, 0, 1), 'insert-column', { position: 'after' })
  table = currentTable(model)
  assert.equal(table.rows[0].cells[2].colSpan, 1)
  assert.equal(table.columnWidths.length, 5)
  assert.ok(Math.abs(table.columnWidths.reduce((sum, width) => sum + width, 0) - originalWidth) < 1e-9)
  const scale = originalWidth / (originalWidth + 300)
  assert.deepEqual(table.columnWidths, [100, 200, 300, 300, 400].map((width) => width * scale))
  assert.equal(insertedColumn.focus.col, 2)

  const deletedColumn = apply(model, selection(model, 0, 1), 'delete-columns')
  table = currentTable(model)
  assert.deepEqual(table.columnWidths, [100, 300, 400].map((width) => width * scale))
  assert.equal(table.rows[0].cells.length, 3)
  assert.equal(deletedColumn.focus.col, 1)

  const rowFixture = fixture(3, 3)
  rowFixture.table.rows.forEach((row) => { row.cells[1].colSpan = 2; row.cells[2].columnIndex = 3 })
  rowFixture.table.columnWidths = [100, 200, 300, 400]
  const deletedRow = apply(rowFixture.model, selection(rowFixture.model, 1, 0, 1, 2), 'delete-rows')
  assert.equal(currentTable(rowFixture.model).rows.length, 2)
  assert.equal(currentTable(rowFixture.model).rows.every((row) => row.cells[1].colSpan === 2), true)
  assert.equal(deletedRow.focus.row, 1)
})

test('overlapping merges, holes, and invalid widths reject atomically', () => {
  for (const kind of ['overlapping-vertical', 'overlapping-horizontal', 'hole', 'invalid-widths', 'non-finite-widths', 'non-positive-widths']) {
    for (const id of ['insert-row', 'insert-column', 'delete-rows', 'delete-columns']) {
      const { model, table } = fixture()
      if (kind === 'overlapping-vertical') table.rows[1].cells[1].rowSpan = 2
      if (kind === 'overlapping-horizontal') table.rows[1].cells[1].colSpan = 2
      if (kind === 'hole') table.rows[1].cells.pop()
      if (kind === 'invalid-widths') table.columnWidths = [100, 200]
      if (kind === 'non-finite-widths') table.columnWidths = [100, Number.NaN, 300]
      if (kind === 'non-positive-widths') table.columnWidths = [100, 0, 300]
      const original = structuredClone(model)
      assert.throws(() => apply(model, selection(model), id, { position: 'after', tableId: 'table' }), /跨度重叠|空洞|未覆盖相同逻辑列|列宽/)
      assert.deepEqual(model, original)
    }
  }
})

test('valid vertical and mixed horizontal spans remain editable through detached structural commands', () => {
  for (const kind of ['vertical', 'mixed-horizontal']) {
    const { model, table } = fixture()
    table.headerRowCount = 0
    if (kind === 'vertical') { table.rows[1].cells[1].rowSpan = 2; table.rows[2].cells.splice(1, 1) }
    else { table.rows[1].cells[1].colSpan = 2; table.rows[1].cells.pop() }
    const saved = structuredClone(table), cellId = table.rows[1].cells[1].id
    apply(model, selection(model, 1, 0), 'insert-row', { position: 'before' })
    const current = currentTable(model)
    assert.notEqual(current, table)
    assert.deepEqual(table, saved)
    assert.equal(current.rows.length, 4)
    const owner = current.rows.flatMap(row => row.cells).find(cell => cell.id === cellId)
    assert.equal(owner.rowSpan, kind === 'vertical' ? 2 : 1)
    assert.equal(owner.colSpan, kind === 'mixed-horizontal' ? 2 : 1)
  }
})

test('a structural action is one document-history item and survives save snapshot reopening', () => {
  const editor = useEditorStore(createPinia())
  const { model } = fixture()
  editor.document.replace({ ...model, id: editor.state.document.id })
  editor.setActiveKind('document')
  const original = JSON.parse(JSON.stringify(editor.document.model))
  const draft = structuredClone(original)
  apply(draft, selection(draft), 'insert-column', { position: 'before' })
  assert.equal(editor.replaceDocumentFromView(draft), true)
  assert.equal(models.tableForBlock(editor.document.model.blocks[1]).rows[0].cells.length, 4)
  editor.undo()
  assert.deepEqual(JSON.parse(JSON.stringify(editor.document.model)), original)
  editor.redo()
  const studio = new api.OfficeStudio({ document: JSON.parse(JSON.stringify(editor.document.model)) })
  const snapshot = api.FOffice.newAPI(studio).getActiveDocument().save()
  const reopened = new api.OfficeStudio({ document: snapshot }); studios.add(reopened)
  assert.equal(models.tableForBlock(reopened.getDocumentModel(reopened.activeDocumentId).blocks[1]).rows[0].cells.length, 4)
  studio.dispose()
})

test('source-formatted single-paragraph paste preserves runs inline and adjusts control anchors', () => {
  const model = api.createBlankDocument()
  model.blocks = [{ ...models.createParagraph('AB NAME'), id: 'paragraph' }]
  controlService.createDocumentContentControl(model, { id: 'anchor', type: 'text', blockId: 'paragraph', startOffset: 3, endOffset: 7 })
  const source = models.createParagraph('红色', { bold: true, color: '#dc2626' })
  const result = commands.executeDocumentCommand(model, models.collapsedSelection({ blockId: 'paragraph', offset: 2 }), { id: 'doc.command.paste-blocks', blocks: [source] })
  assert.equal(model.blocks.length, 1)
  assert.equal(models.runText(model.blocks[0].runs), 'AB红色 NAME')
  assert.ok(model.blocks[0].runs.some((run) => run.text === '红色' && run.bold && run.color === '#dc2626'))
  assert.equal(result.focus.offset, 4)
  assert.deepEqual([model.contentControls[0].startOffset, model.contentControls[0].endOffset], [5, 9])
  assert.equal(controlService.contentControlText(model, model.contentControls[0]), 'NAME')
})

test('the ribbon exposes clipboard modes, real character pickers, and only supported content-control creation types', () => {
  const model = api.createBlankDocument()
  const state = toolbar.documentToolbarState(model, models.collapsedSelection({ blockId: model.blocks[0].id, offset: 0 }))
  const items = ribbon.createDocumentRibbon({ state, canUndo: false, canRedo: false, outline: false, focus: false, paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true }).flatMap((tab) => tab.groups.flatMap((group) => group.items))
  assert.equal(items.find((item) => item.id === 'doc-cut').disabled, true)
  const paste = items.find(item => item.id === 'doc-paste')
  assert.equal(paste.type, 'menu')
  assert.ok(!paste.hidden)
  const shapeTextPaste = ribbon.createDocumentRibbon({ state, editingShapeText: true }).find(tab => tab.id === 'home')
    .groups.flatMap(group => group.items).find(item => item.id === 'doc-paste')
  assert.equal(shapeTextPaste.hidden, true)
  assert.deepEqual(paste.children.map(item => [item.commandId, item.params]), ['source', 'destination', 'text'].map(value => ['doc.command.paste-special', { value }]))
  assert.equal(items.find((item) => item.id === 'doc-symbol').params, 'symbol')
  assert.equal(items.find((item) => item.id === 'doc-emoji').params, 'emoji')
  assert.deepEqual(items.find((item) => item.id === 'doc-controls').children.map((item) => item.params), ['richText', 'text', 'picture', 'checkbox', 'comboBox', 'dropDownList', 'date', 'repeatingSection', 'group', 'docPartObj', 'signature'])
})

test('font and background colors use separate stateful swatch menus with independent reset commands', () => {
  const state = { marks: { color: '#c81e1e', highlight: '#fff4b9' }, mixedMarks: [], paragraph: { align: 'left', indent: 0 }, hasSelection: true }
  const items = ribbon.createDocumentRibbon({ state, canUndo: false, canRedo: false, outline: false, focus: false, paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: false })
    .flatMap((tab) => tab.groups.flatMap((group) => group.items))
  const font = items.find((item) => item.id === 'doc-text-color')
  const background = items.find((item) => item.id === 'doc-highlight')
  assert.equal(font.type, 'split')
  assert.equal(background.type, 'split')
  assert.equal(font.children.find((item) => item.swatch === '#c81e1e').activated, true)
  assert.equal(background.children.find((item) => item.swatch === '#fff4b9').activated, true)
  assert.deepEqual(ribbon.documentCommandFromRibbon(font.children.find((item) => item.id === 'doc-text-color-reset').commandId, font.children.find((item) => item.id === 'doc-text-color-reset').params), {
    id: 'doc.command.format-text', patch: { color: '#1f2937' },
  })
  assert.deepEqual(ribbon.documentCommandFromRibbon(background.children.find((item) => item.id === 'doc-highlight-reset').commandId, background.children.find((item) => item.id === 'doc-highlight-reset').params), {
    id: 'doc.command.format-text', patch: { highlight: '#315bc2' },
  })
})

test('clipboard reads preserve HTML when available and fall back to the plain-text browser contract', async () => {
  let textReads = 0
  const reader = {
    read: async () => [{ types: ['text/plain', 'text/html'], getType: async (type) => new Blob([type === 'text/html' ? '<p><b>Source</b></p>' : 'Source']) }],
    readText: async () => { textReads++; return 'Plain' },
  }
  assert.deepEqual(await clipboard.readDocumentClipboard(reader), { text: 'Source', html: '<p><b>Source</b></p>' })
  assert.equal(textReads, 0)
  assert.deepEqual(await clipboard.readDocumentClipboard(reader, true), { text: 'Plain' })
  assert.deepEqual(await clipboard.readDocumentClipboard({ ...reader, read: async () => { throw new Error('No HTML permission') } }), { text: 'Plain' })
  await assert.rejects(() => clipboard.readDocumentClipboard({ readText: async () => { throw new Error('Permission denied') } }), /Permission denied/)
  assert.deepEqual(clipboard.documentPasteCommand({ text: 'Plain' }, true), { id: 'doc.command.insert-text', text: 'Plain' })
  assert.equal(clipboard.documentPasteCommand({ text: '' }, true), undefined)
})

function tablePersistence(table) {
  return { columnWidths: table.columnWidths, style: { align: 'left', borders: {}, indent: 0, ...Object.fromEntries(Object.entries(table.style).filter(([key]) => key !== 'univerBodyTableSource')) }, headerRowCount: table.headerRowCount, titleRow: table.titleRow,
    rows: table.rows.map(row => ({ id: row.id, height: row.height, heightRule: row.heightRule, allowSplit: row.allowSplit ?? true,
      cells: row.cells.map(cell => ({ id: cell.id, rowSpan: cell.rowSpan, colSpan: cell.colSpan, style: Object.fromEntries(Object.entries(cell.style).filter(([key]) => key !== 'univerBodyCellSource' && key !== 'univerBodyCellSectionSource')),
        blocks: cell.blocks.map(block => ({ id: block.id, type: block.type, level: block.level, text: models.runText(block.runs), style: { hanging: 0, indentEnd: 0, indentFirstLine: 0, indentStart: 0, spacingRule: 'auto', ...block.style } })) })) })) }
}

test('mobile drawer uses viewport height and strict travel, velocity and dismissal boundaries', () => {
  assert.equal(tableDrawerPercent('expanded', -120, 800), 80)
  assert.equal(tableDrawerPercent('compact', 400, 800), 0)
  assert.equal(tableDrawerPercent('compact', -160, 800), 60)
  const release = (snap, delta, ms = 500) => tableDrawerRelease(snap, delta, ms, tableDrawerPercent(snap, delta, 800))
  assert.equal(release('compact', -24), 'compact')
  assert.equal(release('compact', -25), 'expanded')
  assert.equal(release('expanded', 24), 'expanded')
  assert.equal(release('expanded', 25), 'compact')
  assert.equal(release('compact', 48), 'compact')
  assert.equal(release('compact', 49), 'closed')
  assert.equal(release('expanded', 55, 100), 'compact')
  assert.equal(release('expanded', 56, 100), 'closed')
  assert.equal(release('expanded', 480, 1200), 'compact')
  assert.equal(release('expanded', 481, 1200), 'closed')
})

test('mobile table layout preserves schema order and rechecks parent and command locks on the child page', () => {
  const { model } = fixture()
  const range = { startRow: 1, endRow: 1, startColumn: 0, endColumn: 1 }
  const view = createDocumentTableViewSelection(model, 'table', range)
  const menu = (mode, disabledCommands = []) => {
    const tab = createDocumentTableRibbon({ model, selection: view, mode, floatingToolbarOpen: false,
      permission: { documentId: model.id ?? '', userId: 'local-user' }, disabledCommands })
    return createRibbonMenuModel(documentTableMobileActions(tab.groups.flatMap(group => group.items)))
  }
  const all = menu('traditional'), keys = ['doc-table-insert', 'doc-table-delete', 'doc-table-merge', 'doc-table-unmerge', 'doc-table-title', 'doc-table-header']
  assert.deepEqual(all.items.map(item => item.key), keys)
  assert.deepEqual(menu('modern').items.map(item => item.key), keys.slice(0, 4))
  const key = 'doc-table-row-after'
  const insert = ribbonMenuInvocation(all, key)
  assert.equal(insert.commandId, 'doc.command.table-insert-row')
  assert.deepEqual(insert.params.range, range)
  assert.equal(insert.params.position, 'after')
  const locked = menu('traditional', [insert.commandId])
  assert.equal(ribbonMenuInvocation(locked, key), undefined)
  assert.equal(ribbonMenuInvocation(locked, 'doc-table-column-after').commandId, 'doc.command.table-insert-column')
  all.source[0].disabled = true
  assert.equal(ribbonMenuInvocation(all, key), undefined)
  all.source[0].disabled = false
  all.source[0].children = []
  assert.equal(ribbonMenuInvocation(all, key), undefined)
})
