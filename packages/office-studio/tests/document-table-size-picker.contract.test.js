// Drafts for the 1.6.3 Docs picker and canonical command; execution is deferred.
import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { DOCUMENT_TABLE_PICKER, normalizeDocumentTablePickerDimension } from '../src/features/document/services/document-table-size-picker.ts'
import { createDocumentRibbon, documentCommandFromRibbon } from '../src/components/document/document-ribbon.ts'
import { visibleRibbonTabs } from '../src/platform/ribbon/ribbon-schema.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { tableForBlock } from '../src/features/document/model/document-model.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createRibbonTranslator } from '../src/i18n/office-i18n.ts'

const context = { state: { marks: {}, mixedMarks: [], paragraph: {}, hasSelection: false }, canUndo: false, canRedo: false,
  outline: false, focus: false, paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: false }
const items = value => visibleRibbonTabs(createDocumentRibbon({ ...context, ...value })).flatMap(tab => tab.groups.flatMap(group => group.items))

test('manual picker boundaries follow the Docs package without reducing the larger public table command', () => {
  assert.deepEqual(DOCUMENT_TABLE_PICKER, { rows: 10, columns: 14, defaultRows: 3, defaultColumns: 5, min: 1, max: 20 })
  for (const value of [null, undefined, '', NaN, Infinity, -Infinity, -1, 0]) assert.equal(normalizeDocumentTablePickerDimension(value), 1)
  assert.equal(normalizeDocumentTablePickerDimension(4.9), 4)
  assert.equal(normalizeDocumentTablePickerDimension(21), 20)
  assert.deepEqual(documentCommandFromRibbon('doc.command.create-table', { rowCount: 21, colCount: 2 }), { id: 'doc.command.create-table', rowCount: 21, colCount: 2 })
})

test('picker insertion keeps one shared command/history entry and a valid first cell through undo and redo', () => {
  const model = createBlankDocument(); model.id = 'table-picker-contract'
  const studio = new OfficeStudio({ document: model }); onTestFinished(() => studio.dispose())
  studio.activateDocument(model.id)
  const document = FOffice.newAPI(studio).getActiveDocument()
  const item = items({}).find(item => item.id === 'doc-table')
  const command = documentCommandFromRibbon(item.popupCommandId, { rowCount: 4, colCount: 7 })
  const point = { blockId: document.getModel().blocks[0].id, offset: 0 }
  const result = document.executeCommand(command, { anchor: point, focus: point })
  assert.equal(result.changed, true)
  assert.equal(studio.editor.history.units[document.id].undo.length, 1)
  const table = () => document.getModel().blocks.map(tableForBlock).find(Boolean)
  assert.equal(table().rows.length, 4); assert.equal(table().rows[0].cells.length, 7)
  assert.equal(result.selection.focus.row, 0); assert.equal(result.selection.focus.col, 0)
  document.undo(); assert.equal(table(), undefined)
  document.redo(); assert.equal(table().rows.length, 4); assert.equal(table().rows[0].cells.length, 7)
})

test('connected edit-history root carries the upstream grid position and an independent disabled state', () => {
  assert.equal(items({}).some(item => item.id === 'docs-history-ui.operation.open'), false)
  const history = items({ persistentHistory: { available: true, disabled: true, reason: 'locked' } }).find(item => item.id === 'docs-history-ui.operation.open')
  assert.equal(history.commandId, 'docs-history-ui.operation.open'); assert.equal(history.order, 100)
  assert.deepEqual(history.gridLayout, { row: 1, column: 3, rowSpan: 2, columnSpan: 2, showLabel: true })
  assert.equal(history.disabled, true); assert.equal(history.disabledReason, 'locked')
  const tabs = createDocumentRibbon({ ...context, persistentHistory: { available: true, disabled: false } }, createRibbonTranslator('en-US', 'doc'))
  assert.equal(tabs.flatMap(tab => tab.groups.flatMap(group => group.items)).find(item => item.id === history.id).title, 'Edit history')
})
