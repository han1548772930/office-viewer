import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetCanvasReadOnlyEventAllowed } from '../src/components/spreadsheet/sheet-canvas-read-only.ts'
import { createSheetContextMenuItems } from '../src/components/spreadsheet/sheet-context-menu.ts'

test('historical canvas forwards selection and read operations while dropping mutation and late overlay events', () => {
  for (const event of ['select-cell', 'extend-selection', 'selection-end', 'select-header', 'copy', 'open-hyperlink', 'backend-change',
    'slicer-window', 'slicer-retry', 'chart-hover-leave']) {
    assert.equal(sheetCanvasReadOnlyEventAllowed(event), true, event)
  }
  for (const event of ['edit-cell', 'input-event', 'update:editValue', 'finish-edit', 'fill-selection', 'refill-selection',
    'resize-axis', 'cut', 'paste', 'image-command', 'drawing-command', 'chart-event', 'slicer-item', 'slicer-range',
    'slicer-level', 'open-filter-column', 'open-table-filter-column']) {
    assert.equal(sheetCanvasReadOnlyEventAllowed(event), false, event)
  }
  assert.equal(sheetCanvasReadOnlyEventAllowed('context-command', 'sheet.command.copy'), true)
  assert.equal(sheetCanvasReadOnlyEventAllowed('context-command', 'sheet.operation.open-cell-hyperlink'), true)
  for (const command of ['sheet.command.cut', 'sheet.command.copy-rows', 'sheet.command.clear-content',
    'sheet.command.freeze-selection', 'sheet.command.set-dimension-outline-collapsed']) {
    assert.equal(sheetCanvasReadOnlyEventAllowed('context-command', command), false, command)
  }
})

test('read-only context exposes permitted copying and link navigation without editable descendants', () => {
  const items = createSheetContextMenuItems({ kind: 'cell', row: 2, column: 1, key: 'B3' }, {
    readOnly: true, sheetId: 'snapshot-sheet', canDeleteRow: true, canDeleteColumn: true,
    frozen: true, hasHiddenRows: true, hasHiddenColumns: true, canConvertText: true, hasHyperlink: true,
    hasCellImages: true, contextImage: { id: 'image', row: 2, column: 1 },
  })
  const flatten = entries => entries.flatMap(entry => [entry, ...flatten(entry.children ?? [])])
  assert.deepEqual(flatten(items).filter(item => item.commandId).map(item => item.commandId), [
    'sheet.command.copy', 'sheet.command.copy-formulas', 'sheet.operation.open-cell-hyperlink',
  ])
  assert.equal(items.find(item => item.id === 'copy').quick, true)
})
