// Deferred shared input/snapshot/view contracts; feature rendering is separate.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { ensureWorkbookId, workbookFromInput } from '../src/api/model-utils.ts'
import { toExcelWorkbookView, applyExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { workbookWithPublicSheetImages } from '../src/features/sheet-images/sheet-image-public.ts'

function fixture() {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  sheet.shapes = [{ id: 'shape', sheetId: sheet.id, name: 'Title', description: 'Accessible text', visible: true, selectable: true,
    geometry: { width: 120, height: 80, matrix: { a: 1, b: 0, c: 0, d: 1, e: 32, f: 48 } }, source: { kind: 'preset', preset: 'rect' },
    shapeData: { version: 1, fill: { kind: 'solid', color: '#00AAFF' }, text: { text: '中文😀', fontSize: 14 } } }]
  return { workbook, sheet }
}
test('canonical input, public snapshot and view roundtrip preserve one typed shape owner', () => {
  const { workbook, sheet } = fixture(), before = cloneModel(workbook), canonical = ensureWorkbookId(workbook)
  const snapshot = workbookWithPublicSheetImages(canonical), reopened = workbookFromInput(snapshot)
  assert.deepEqual(reopened.sheets[0].shapes, canonical.sheets[0].shapes)
  const edited = applyExcelWorkbookView(canonical, toExcelWorkbookView(canonical)); assert.deepEqual(edited.sheets[0].shapes, canonical.sheets[0].shapes)
  assert.equal(edited.sheets[0].shapes[0].sheetId, sheet.id); assert.deepEqual(workbook, before)
})
test('an accessor on the shape collection fails before cloning or snapshot generation', () => {
  const { workbook, sheet } = fixture(); let reads = 0
  const shapes = sheet.shapes; Object.defineProperty(sheet, 'shapes', { enumerable: true, get() { reads++; return shapes } })
  for (const action of [() => ensureWorkbookId(workbook), () => toExcelWorkbookView(workbook), () => workbookWithPublicSheetImages(workbook)]) assert.throws(action, /普通数据/)
  assert.equal(reads, 0)
})
test('nested shape accessors, duplicate identities, wrong owners and non-finite geometry reject before source mutation', () => {
  let reads = 0
  for (const edit of [sheet => { Object.defineProperty(sheet.shapes[0].shapeData.text, 'text', { enumerable: true, get() { reads++; return 'x' } }) },
    sheet => { sheet.shapes.push(cloneModel(sheet.shapes[0])) }, sheet => { sheet.shapes[0].sheetId = 'missing' }, sheet => { sheet.shapes[0].geometry.matrix.a = Infinity }]) {
    const { workbook, sheet } = fixture(); edit(sheet); assert.throws(() => ensureWorkbookId(workbook))
  }
  assert.equal(reads, 0)
})
test('legacy appearance is migrated once while source and author metadata remain available', () => {
  const { workbook, sheet } = fixture(); delete sheet.shapes[0].shapeData; sheet.shapes[0].style = { fill: '#ff0000' }; sheet.shapes[0].text = { content: 'Legacy' }
  const normalized = ensureWorkbookId(workbook).sheets[0].shapes[0]
  assert.equal(normalized.style, undefined); assert.equal(normalized.text, undefined); assert.equal(normalized.shapeData.text.text, 'Legacy')
  assert.equal(normalized.metadata.legacyAppearanceSource.text.content, 'Legacy')
})
test('view shape omission preserves author data and an explicit empty collection removes shapes', () => {
  const { workbook } = fixture(), view = toExcelWorkbookView(workbook); delete view.sheets[0].shapes
  assert.deepEqual(applyExcelWorkbookView(workbook, view).sheets[0].shapes, workbook.sheets[0].shapes)
  view.sheets[0].shapes = []; assert.deepEqual(applyExcelWorkbookView(workbook, view).sheets[0].shapes, [])
})
