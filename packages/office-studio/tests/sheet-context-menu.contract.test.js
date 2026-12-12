import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createSheetContextMenuItems, sheetContextMenuFeatureSearchContext, sheetContextMenuSelectionHit,
  translateSheetContextMenuItems } from '../src/components/spreadsheet/sheet-context-menu.ts'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { sheetClipboardCapabilities } from '../src/features/sheet-workbench/sheet-clipboard-capabilities.ts'
import { sparklineContextCapability } from '../src/features/sparkline/sparkline-context-menu.ts'
import { createSheetRangeProtectionRule } from '../src/features/sheet-protection/range-protection.ts'
import { collectFeatureSearchResults } from '../src/platform/ribbon/feature-search.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { sparklineWorkbook } from './fixtures/sparkline-workbench-fixture.js'
import { SHEET_CELL_NOTE_COMMANDS } from '../src/api/sheet-cell-note-commands.ts'

const options = { sheetId: 'sheet-a', canDeleteRow: true, canDeleteColumn: true, frozen: true, hasHiddenRows: true, hasHiddenColumns: true, canConvertText: true }
const flattenItems = (items) => items.flatMap(item => [item, ...flattenItems(item.children ?? [])])
const commands = (hit, state = options) => flattenItems(createSheetContextMenuItems(hit, state)).filter(item => item.commandId).map(item => item.commandId)

test('legacy note actions use the captured anchor and independent command locks', () => {
  const cell = { kind: 'cell', row: 1, column: 1, key: 'B2' }
  const params = { key: 'A2', unitId: 'book', sheetId: options.sheetId, expectedRevision: 2, expectedHistoryGeneration: 4, expectedUserId: 'editor' }
  const note = { params, present: true, editable: true, visible: true, locked: { toggleVisibility: true } }
  const noteActions = context => createSheetContextMenuItems(cell, { ...options, cellNote: note, ...context })
    .filter(item => [SHEET_CELL_NOTE_COMMANDS.open, SHEET_CELL_NOTE_COMMANDS.remove, SHEET_CELL_NOTE_COMMANDS.toggleVisibility].includes(item.commandId))
  const [edit, remove, toggle] = noteActions({})
  assert.equal(edit.commandId, SHEET_CELL_NOTE_COMMANDS.open)
  assert.equal(remove.commandId, SHEET_CELL_NOTE_COMMANDS.remove)
  assert.equal(toggle.commandId, SHEET_CELL_NOTE_COMMANDS.toggleVisibility)
  for (const action of [edit, remove, toggle]) assert.deepEqual(action.params, params)
  assert.equal(toggle.active, true)
  assert.equal(toggle.disabled, true)
  assert.ok(!remove.disabled)
  assert.deepEqual(noteActions({ readOnly: true }).map(item => item.commandId), [SHEET_CELL_NOTE_COMMANDS.open])
  assert.deepEqual(noteActions({ cellNote: { ...note, present: false } }).map(item => item.commandId), [SHEET_CELL_NOTE_COMMANDS.open])
  assert.equal(noteActions({ cellNote: { ...note, editable: false, locked: {} } })[1].disabled, true)
  assert.ok(!commands({ kind: 'column', column: 1 }, { ...options, cellNote: note }).includes(SHEET_CELL_NOTE_COMMANDS.toggleVisibility))
})

test('the regular pivot selector is available for cells and column headers with its captured target', () => {
  const id = 'sheet.operation.open-pivot-table-range-selector-panel'
  const input = { unitId: 'book', sheetId: options.sheetId, sourceRange: { startRow: 1, endRow: 4, startCol: 2, endCol: 3 } }
  const state = { ...options, pivotTableInsert: { disabled: false, input } }
  const cell = { kind: 'cell', row: 1, column: 2, key: 'C2' }, column = { kind: 'column', column: 2 }
  for (const hit of [cell, column]) {
    const item = createSheetContextMenuItems(hit, state).find(item => item.id === id)
    assert.equal(item.commandId, id)
    assert.deepEqual(item.params, input)
    assert.equal(item.disabled, false)
  }
  assert.equal(createSheetContextMenuItems(column, { ...state, pivotTableInsert: { ...state.pivotTableInsert, disabled: true } })
    .find(item => item.id === id).disabled, true)
  assert.ok(!commands({ kind: 'row', row: 1 }, state).includes(id))
  assert.ok(!commands({ kind: 'all' }, state).includes(id))
  assert.ok(!commands(cell, { ...state, readOnly: true }).includes(id))
})

test('the main cell menu shares sort payloads and applies separate command locks', () => {
  const hit = { kind: 'cell', row: 2, column: 1, key: 'B3' }
  const sort = { disabled: false, currentDisabled: false, ascendingLocked: true, descendingLocked: false, customLocked: false }
  const source = createSheetContextMenuItems(hit, { ...options, sort })
  const entry = source.find(item => item.id === 'sheet.menu.sheets-sort-ctx')
  assert.ok(source.indexOf(entry) < source.findIndex(item => item.id === 'freeze'))
  assert.deepEqual(entry.children.map(item => [item.commandId, item.params, item.disabled]), [
    ['sheet.command.sort-ascending', { extendSelection: false }, true],
    ['sheet.command.sort-ascending', { extendSelection: true }, true],
    ['sheet.command.sort-descending', { extendSelection: false }, false],
    ['sheet.command.sort-descending', { extendSelection: true }, false],
    ['sheet.operation.open-data-panel', 'sort', false],
  ])
  for (const axisHit of [{ kind: 'row', row: 2 }, { kind: 'column', column: 1 }, { kind: 'all' }]) {
    assert.ok(!createSheetContextMenuItems(axisHit, { ...options, sort }).some(item => item.id === entry.id))
  }
  assert.ok(!createSheetContextMenuItems(hit, { ...options, sort, readOnly: true }).some(item => item.id === entry.id))
  const blocked = createSheetContextMenuItems(hit, { ...options, sort: { ...sort, disabled: true } }).find(item => item.id === entry.id)
  assert.ok(blocked.disabled)
  assert.ok(blocked.children.every(item => item.disabled))
})

test('cell context menu exposes clipboard, editing, row/column, freeze and protection commands', () => {
  const items = createSheetContextMenuItems({ kind: 'cell', row: 2, column: 1, key: 'B3' }, options)
  const actualCommands = commands({ kind: 'cell', row: 2, column: 1, key: 'B3' })
  for (const command of [
    'sheet.command.copy', 'sheet.command.cut', 'sheet.command.paste', 'sheet.command.copy-formulas', 'sheet.command.paste-values',
    'sheet.command.paste-formats', 'sheet.command.paste-column-widths', 'sheet.command.paste-except-borders', 'sheet.command.paste-formulas', 'sheet.command.paste-comments', 'sheet.command.paste-link',
    'sheet.command.clear-content', 'sheet.command.clear-format', 'sheet.command.clear-all', 'sheet.command.text-to-number',
    'sheet.command.insert-row-before', 'sheet.command.insert-col-before', 'sheet.command.insert-range-move-right-confirm', 'sheet.command.insert-range-move-down-confirm',
    'sheet.command.delete-column', 'sheet.command.delete-row', 'sheet.command.delete-range-move-left-confirm', 'sheet.command.delete-range-move-up-confirm', 'sheet.command.freeze-selection',
    'sheet.command.freeze-first-row', 'sheet.command.freeze-first-column', 'sheet.command.unfreeze',
    'sheet.operation.open-range-protection', 'sheet.operation.open-range-protection',
  ]) assert.ok(actualCommands.includes(command), command)
  assert.deepEqual(items.map(item => item.id), ['copy', 'cut', 'paste', 'copy-special', 'paste-special', 'clear-selection', 'borders', 'text-to-number', 'insert-cells', 'delete-cells', 'freeze', 'protect-range', 'screenshot'])
  assert.equal(items.find(item => item.id === 'insert-cells').separatorBefore, true)
  assert.deepEqual(items.find(item => item.id === 'insert-cells').children.map(item => item.commandId), [
    'sheet.command.insert-row-before', 'sheet.command.insert-col-before', 'sheet.command.insert-range-move-right-confirm', 'sheet.command.insert-range-move-down-confirm',
  ])
  assert.deepEqual(items.find(item => item.id === 'delete-cells').children.map(item => item.commandId), [
    'sheet.command.delete-column', 'sheet.command.delete-row', 'sheet.command.delete-range-move-left-confirm', 'sheet.command.delete-range-move-up-confirm',
  ])
  assert.equal(items.find(item => item.id === 'copy').quick, true)
  assert.deepEqual(items.find(item => item.id === 'paste-special')?.children?.map(item => item.commandId), [
    'sheet.command.paste-values', 'sheet.command.paste-formats', 'sheet.command.paste-column-widths', 'sheet.command.paste-except-borders', 'sheet.command.paste-formulas', 'sheet.command.paste-comments', 'sheet.command.paste-link',
  ])
})

test('a blocked format write disables clear-format and clear-all without disabling clear-content', () => {
  const items = flattenItems(createSheetContextMenuItems({ kind: 'cell', row: 0, column: 0, key: 'A1' },
    { ...options, canClearFormat: false }))
  for (const id of ['clear-format', 'clear-all']) assert.equal(items.find(item => item.id === id).disabled, true)
  assert.ok(!items.find(item => item.id === 'clear-content').disabled)
})

test('row and column headers get axis-specific operations and preserve freeze/protection actions', () => {
  const rowItems = createSheetContextMenuItems({ kind: 'row', row: 4 }, options)
  const columnItems = createSheetContextMenuItems({ kind: 'column', column: 3 }, options)
  assert.ok(commands({ kind: 'row', row: 4 }).includes('sheet.command.insert-row-before'))
  assert.ok(commands({ kind: 'row', row: 4 }).includes('sheet.command.set-row-height'))
  assert.ok(commands({ kind: 'row', row: 4 }).includes('sheet.command.delete-row'))
  assert.ok(!commands({ kind: 'row', row: 4 }).includes('sheet.command.insert-col-before'))
  assert.ok(!commands({ kind: 'row', row: 4 }).includes('sheet.command.delete-column'))
  assert.ok(commands({ kind: 'column', column: 3 }).includes('sheet.command.insert-col-before'))
  assert.ok(commands({ kind: 'column', column: 3 }).includes('sheet.command.set-worksheet-col-width'))
  assert.ok(commands({ kind: 'column', column: 3 }).includes('sheet.command.delete-column'))
  assert.ok(!commands({ kind: 'column', column: 3 }).includes('sheet.command.insert-row-before'))
  assert.ok(!commands({ kind: 'column', column: 3 }).includes('sheet.command.delete-row'))
  assert.ok(commands({ kind: 'row', row: 4 }).includes('sheet.operation.open-range-protection'))
  const rowTarget = { sheetId: 'sheet-a', ranges: [{ startRow: 4, endRow: 4, startCol: 0, endCol: 16_383 }] }
  const columnTarget = { sheetId: 'sheet-a', ranges: [{ startRow: 0, endRow: 1_048_575, startCol: 3, endCol: 3 }] }
  for (const id of ['insert-row-above', 'insert-row-below', 'delete-row']) assert.deepEqual(rowItems.find(item => item.id === id)?.params, rowTarget)
  for (const id of ['insert-column-left', 'insert-column-right', 'delete-column']) assert.deepEqual(columnItems.find(item => item.id === id)?.params, columnTarget)
  assert.deepEqual(rowItems.find(item => item.id === 'row-height')?.params, { sheetId: 'sheet-a', index: 4 })
  assert.deepEqual(columnItems.find(item => item.id === 'column-width')?.params, { sheetId: 'sheet-a', index: 3 })
  assert.ok(rowItems.some(item => item.commandId === 'sheet.command.hide-row-confirm'))
  assert.ok(columnItems.some(item => item.commandId === 'sheet.command.auto-fit-column'))
})

test('delete, unhide and unfreeze controls reflect model constraints', () => {
  const items = createSheetContextMenuItems({ kind: 'cell', row: 0, column: 0, key: 'A1' }, { ...options, canDeleteRow: false, canDeleteColumn: false, frozen: false, hasHiddenRows: false, hasHiddenColumns: false })
  const flatItems = flattenItems(items)
  assert.equal(flatItems.find(item => item.id === 'delete-row').disabled, true)
  assert.equal(flatItems.find(item => item.id === 'delete-column').disabled, true)
  assert.equal(flatItems.find(item => item.id === 'unfreeze').disabled, true)
  const rowItems = createSheetContextMenuItems({ kind: 'row', row: 0 }, { ...options, hasHiddenRows: false })
  const columnItems = createSheetContextMenuItems({ kind: 'column', column: 0 }, { ...options, hasHiddenColumns: false })
  assert.equal(flattenItems(rowItems).find(item => item.id === 'show-hidden-rows').disabled, true)
  assert.equal(flattenItems(columnItems).find(item => item.id === 'show-hidden-columns').disabled, true)
})

test('cell shift commands are disabled when the shifted tail intersects protected ranges', () => {
  const items = flattenItems(createSheetContextMenuItems({ kind: 'cell', row: 2, column: 1, key: 'B3' }, {
    ...options, canShiftHorizontally: false, canShiftVertically: true,
  }))
  assert.equal(items.find(item => item.id === 'insert-range-right').disabled, true)
  assert.equal(items.find(item => item.id === 'delete-range-left').disabled, true)
  assert.equal(items.find(item => item.id === 'insert-range-down').disabled, false)
  assert.equal(items.find(item => item.id === 'delete-range-up').disabled, false)
})

test('whole-sheet context menu does not offer destructive row or column actions', () => {
  const items = createSheetContextMenuItems({ kind: 'all' }, options)
  assert.ok(commands({ kind: 'all' }).includes('sheet.command.copy'))
  assert.ok(commands({ kind: 'all' }).includes('sheet.command.unfreeze'))
  assert.ok(!flattenItems(items).some(item => /delete-(row|column)/.test(item.id)))
})

test('menu metadata preserves the fixed-version icon IDs and quick-action order', () => {
  const items = createSheetContextMenuItems({ kind: 'cell', row: 2, column: 1, key: 'B3' }, options)
  assert.deepEqual(items.filter(item => item.quick).map(item => [item.id, item.icon]), [
    ['copy', 'CopyDoubleIcon'], ['cut', 'CutIcon'], ['paste', 'PasteSpecialDoubleIcon'],
  ])
  assert.deepEqual(items.find(item => item.id === 'freeze')?.children?.map(item => item.icon), [
    'FreezeToSelectedIcon', 'FreezeRowIcon', 'FreezeColumnIcon', 'FreezeRowIcon', 'FreezeColumnIcon', 'CancelFreezeIcon',
  ])
})

test('resize boundaries and unsupported hits do not open a menu', () => {
  assert.deepEqual(createSheetContextMenuItems({ kind: 'resize-row', row: 3, size: 24 }, options), [])
  assert.deepEqual(createSheetContextMenuItems({ kind: 'resize-column', column: 2, size: 96 }, options), [])
})

// Deferred drafts: feature-search selection, capabilities and command parameters have not been executed.
test('feature-search context uses the primary cell and preserves explicit selection types', () => {
  const primary = { kind: 'cell', row: 2, column: 1, key: 'B3' }
  const dimensions = { rowCount: 20, columnCount: 8 }
  const rows = { startRow: 1, endRow: 3, startColumn: 0, endColumn: 7 }
  const columns = { startRow: 0, endRow: 19, startColumn: 1, endColumn: 3 }
  assert.equal(sheetContextMenuSelectionHit(primary, undefined, dimensions), primary)
  assert.deepEqual(sheetContextMenuSelectionHit(primary, rows, dimensions), { kind: 'row', row: 2 })
  assert.deepEqual(sheetContextMenuSelectionHit(primary, columns, dimensions), { kind: 'column', column: 1 })
  assert.deepEqual(sheetContextMenuSelectionHit(primary, { ...rows, startRow: 0, endRow: 19 }, dimensions), { kind: 'all' })
  assert.equal(sheetContextMenuSelectionHit(primary, { ...rows, rangeType: 0 }, dimensions), primary)
  assert.deepEqual(sheetContextMenuSelectionHit(primary, { ...columns, rangeType: 1 }, dimensions), { kind: 'row', row: 2 })
  assert.deepEqual(sheetContextMenuSelectionHit(primary, { ...rows, rangeType: 2 }, dimensions), { kind: 'column', column: 1 })
})

test('feature-search row actions share translated counts and complete selected-axis parameters', () => {
  const state = { ...options, rowCount: 20, columnCount: 8,
    selectedRanges: [{ startRow: 1, endRow: 3, startColumn: 0, endColumn: 7, rangeType: 1 }] }
  const translate = (key, fallback) => key === 'sheet.context-menu.insert-row-above' ? 'Insert {count} rows above' : fallback
  const items = flattenItems(sheetContextMenuFeatureSearchContext({ kind: 'row', row: 2 }, state, translate)[0].items)
  const action = items.find(item => item.id === 'insert-row-above')
  assert.equal(action.title, 'Insert 3 rows above')
  assert.equal(action.commandId, 'sheet.command.insert-row-before')
  assert.deepEqual(action.params, { sheetId: 'sheet-a', ranges: [{ startRow: 1, endRow: 3, startCol: 0, endCol: 7 }] })
  assert.equal(items.some(item => item.id.endsWith('-separator')), false)
  const menu = translateSheetContextMenuItems(createSheetContextMenuItems({ kind: 'row', row: 2 }, state), translate)
  assert.equal(menu.find(item => item.id === 'insert-row-above').label, action.title)
  assert.equal(menu.find(item => item.id === 'insert-row-above-separator').type, 'divider')
})

test('feature-search filters hidden clipboard groups and disabled axis or formatting commands', () => {
  const workbook = createBlankWorkbook()
  workbook.sheets[0].id = 'sheet-a'
  const clipboardCapabilities = sheetClipboardCapabilities({ workbook, sheetId: 'sheet-a', userId: 'local-user',
    selection: { ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }] }, exclusiveRange: true, systemClipboardAvailable: false })
  const groups = sheetContextMenuFeatureSearchContext({ kind: 'row', row: 0 }, { ...options, clipboardCapabilities,
    canFormat: false, canStructureRows: false, canVisibilityRows: false }, (_key, fallback) => fallback)
  const items = flattenItems(groups[0].items)
  assert.equal(items.some(item => item.id === 'copy-special' || item.id === 'paste-special'), false)
  assert.equal(items.find(item => item.id === 'insert-row-above').disabled, true)
  const results = collectFeatureSearchResults([], '功能区', { title: '上下文', groups })
  assert.ok(results.some(item => item.commandId === 'sheet.command.copy'))
  for (const id of ['sheet.command.paste', 'sheet.command.insert-row-before', 'sheet.command.hide-row-confirm', 'sheet.command.set-border-position']) {
    assert.equal(results.some(item => item.commandId === id), false, id)
  }
  assert.equal(results.some(item => !item.commandId), false)
})

test('feature-search keeps image, hyperlink and sparkline ownership parameters without changing the context', () => {
  const state = { ...options, hasHyperlink: true, hasCellImages: true, canSaveCellImages: false,
    contextImage: { id: 'cell-picture', row: 1, column: 1 },
    sparkline: { primary: 'B3', ranges: [{ sheetId: 'sheet-a', startRow: 2, endRow: 2, startColumn: 1, endColumn: 1 }],
      canEdit: false, canDelete: true, canDeleteGroup: true, expectedRevision: 7 } }
  const before = JSON.stringify(state)
  const groups = sheetContextMenuFeatureSearchContext({ kind: 'cell', row: 2, column: 1, key: 'B3' }, state, (_key, fallback) => fallback)
  const items = flattenItems(groups[0].items)
  assert.deepEqual(items.find(item => item.id === 'open-hyperlink').params, { key: 'B3' })
  assert.deepEqual(items.find(item => item.id === 'edit-cell-image').params, { sheetId: 'sheet-a', imageId: 'cell-picture', row: 1, column: 1 })
  assert.equal(items.find(item => item.id === 'save-cell-images').disabled, true)
  assert.equal(items.find(item => item.id === 'edit-sparkline').disabled, true)
  assert.match(items.find(item => item.id === 'edit-sparkline').disabledReason, /权限/)
  assert.deepEqual(items.find(item => item.id === 'remove-sparkline').params, { sheetId: 'sheet-a', ranges: state.sparkline.ranges,
    expectedRevision: 7, isSingle: true })
  assert.deepEqual(items.find(item => item.id === 'remove-sparkline-group').params, { sheetId: 'sheet-a', ranges: state.sparkline.ranges,
    expectedRevision: 7, isSingle: false })
  assert.equal(JSON.stringify(state), before)
})

test('sparkline context checks selected and whole-group protection independently', () => {
  const workbook = sparklineWorkbook(), sheet = workbook.sheets[0]
  const first = { startRow: 0, endRow: 0, startCol: 6, endCol: 6 }
  const peer = { ...first, startRow: 1, endRow: 1 }
  sheet.rangeProtectionRules = [createSheetRangeProtectionRule({ id: 'peer', permissionId: 'peer', editState: 'onlyMe', viewState: 'noOneElseCanView' }, [peer], 'peer')]
  const view = toExcelWorkbookView(workbook).sheets[0]
  assert.deepEqual(sparklineContextCapability(view, [first], 'G1', 'local-user'),
    { visible: true, canDelete: true, canDeleteGroup: false, canEdit: false })
  assert.deepEqual(sparklineContextCapability(view, [peer], 'G2', 'local-user'),
    { visible: false, canDelete: false, canDeleteGroup: false, canEdit: false })
  assert.deepEqual(sparklineContextCapability(view, [first], 'G1', 'peer'),
    { visible: true, canDelete: true, canDeleteGroup: true, canEdit: true })
})

test('feature-search outline commands retain revision, history generation, user and whole-axis selection', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  sheet.id = 'sheet-a'; sheet.rowCount = 20; sheet.columnCount = 8
  const ranges = [{ startRow: 1, endRow: 3, startCol: 0, endCol: 7, rangeType: 1 }]
  const groups = sheetContextMenuFeatureSearchContext({ kind: 'row', row: 2 }, { ...options,
    rowCount: 20, columnCount: 8, selectedRanges: [{ startRow: 1, endRow: 3, startColumn: 0, endColumn: 7, rangeType: 1 }],
    outline: { context: { unitId: 'context-book', sheetId: sheet.id, sheet, userId: 'local-user', selections: ranges },
      owner: { expectedRevision: 7, expectedHistoryGeneration: 2, expectedUserId: 'local-user' } } }, (_key, fallback) => fallback)
  const action = flattenItems(groups[0].items).find(item => item.commandId === 'sheet.command.outline-selected-rows')
  assert.equal(action.disabled, false)
  assert.deepEqual(action.params, { value: 'row', unitId: 'context-book', subUnitId: 'sheet-a', ranges, host: 'workbench',
    expectedRevision: 7, expectedHistoryGeneration: 2, expectedUserId: 'local-user' })
})

test('cell link actions keep the selection start separate from the clicked cell across menu and search', () => {
  const hit = { kind: 'cell', row: 1, column: 1, key: 'B2' }
  const params = { key: 'A1', sheetId: options.sheetId, unitId: 'book', expectedRevision: 5, expectedHistoryGeneration: 9, expectedUserId: 'editor' }
  const openParams = { ...params, key: 'B2' }
  const hyperlink = { params, openParams, addLabel: '添加链接', openLabel: '打开链接', disabled: false }
  const state = { ...options, hasHyperlink: true, hyperlink }
  const linkItems = items => flattenItems(items).filter(item => ['insert-hyperlink', 'open-hyperlink'].includes(item.id))
  const menu = linkItems(createSheetContextMenuItems(hit, state))
  assert.deepEqual(menu.map(item => item.commandId), ['sheet.operation.insert-hyperlink', 'sheet.operation.open-cell-hyperlink'])
  assert.deepEqual(menu.map(item => item.params), [params, openParams])
  const search = sheetContextMenuFeatureSearchContext(hit, state, (_key, fallback) => fallback)
  assert.deepEqual(linkItems(search[0].items).map(item => item.params), [params, openParams])
  assert.deepEqual(linkItems(createSheetContextMenuItems(hit, { ...state, readOnly: true })).map(item => item.params), [openParams])
  const locked = linkItems(createSheetContextMenuItems(hit, { ...state, hyperlink: { ...hyperlink, disabled: true } }))
  assert.equal(locked[0].disabled, true)
  assert.ok(!locked[1].disabled)
  for (const header of [{ kind: 'row', row: 1 }, { kind: 'column', column: 1 }]) {
    assert.deepEqual(linkItems(createSheetContextMenuItems(header, state)), [])
  }
})
