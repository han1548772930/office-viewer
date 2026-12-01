import assert from 'node:assert/strict'
import { test } from 'vitest'
import { computed, reactive } from 'vue'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { applyExcelWorkbookView, toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'

test('reactive imported workbook metadata and rich text project into a detached editable view', () => {
  const imported = createBlankWorkbook()
  imported.id = 'reactive-import'
  imported.name = 'imported.xlsx'
  imported.metadata = { sourceParts: { workbook: '<workbook />' }, imported: ['native'] }
  const sheet = imported.sheets[0]
  sheet.name = 'Synthetic Data'
  const cell = sheet.cells['1:0'] = createCell(1, 0, 'Amber Widget')
  cell.metadata = { source: { nativeCell: 'A2' } }
  cell.richText = [{ text: 'Amber ', bold: true }, { text: 'Widget', hyperlink: 'https://example.com' }]
  cell.style.metadata = { author: { retained: true } }
  const state = reactive({ workbook: createBlankWorkbook() })
  const projected = computed(() => toExcelWorkbookView(state.workbook))
  assert.equal(projected.value.sheets[0].name, 'Sheet1')
  state.workbook = imported
  const view = projected.value
  assert.equal(view.name, 'imported.xlsx')
  assert.equal(view.sheets[0].name, 'Synthetic Data')
  assert.equal(view.sheets[0].cells.A2.value, 'Amber Widget')
  assert.deepEqual(view.sheets[0].cells.A2.richText, cell.richText)
  view.metadata.imported.push('view')
  view.sheets[0].cells.A2.metadata.source.nativeCell = 'changed'
  view.sheets[0].cells.A2.richText[0].bold = false
  assert.deepEqual(imported.metadata.imported, ['native'])
  assert.equal(cell.metadata.source.nativeCell, 'A2')
  assert.equal(cell.richText[0].bold, true)
})

test('reactive view edits restore metadata and rich text without sharing the live view', () => {
  const source = createBlankWorkbook()
  source.metadata = { provenance: { kind: 'xlsx' } }
  source.sheets[0].cells['0:0'] = createCell(0, 0, 'original')
  const view = reactive(toExcelWorkbookView(source))
  view.sheets[0].cells.A1.value = 'edited'
  view.sheets[0].cells.A1.rawValue = 'edited'
  view.sheets[0].cells.A1.metadata = { imported: { keep: true } }
  view.sheets[0].cells.A1.richText = [{ text: 'edited', italic: true }]
  const restored = applyExcelWorkbookView(source, view)
  assert.equal(restored.sheets[0].cells['0:0'].value, 'edited')
  assert.deepEqual(restored.metadata, source.metadata)
  assert.deepEqual(restored.sheets[0].cells['0:0'].richText, [{ text: 'edited', italic: true }])
  view.metadata.provenance.kind = 'mutated'
  view.sheets[0].cells.A1.metadata.imported.keep = false
  view.sheets[0].cells.A1.richText[0].italic = false
  assert.equal(restored.metadata.provenance.kind, 'xlsx')
  assert.equal(restored.sheets[0].cells['0:0'].metadata.imported.keep, true)
  assert.equal(restored.sheets[0].cells['0:0'].richText[0].italic, true)
})
