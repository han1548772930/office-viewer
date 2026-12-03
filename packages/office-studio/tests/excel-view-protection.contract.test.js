import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { applyExcelWorkbookView, toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { createWorksheetProtectionRule, canEditWorksheetProtection, canViewWorksheetProtection } from '../src/features/sheet-protection/range-protection.ts'
import { captureSheetProtectionUiHost } from '../src/components/spreadsheet/sheet-protection-ui-host.ts'

const json = value => JSON.parse(JSON.stringify(value))
function protectedWorkbook() {
  const workbook = createBlankWorkbook(); workbook.id = 'protection-dto'
  const sheet = workbook.sheets[0]
  sheet.cells['0:0'] = { ...createCell(0, 0, 'retained'), metadata: { vendor: 'retained' } }
  sheet.worksheetProtection = createWorksheetProtectionRule({ description: 'owner rule', editState: 'onlyMe',
    viewState: 'noOneElseCanView', allowedUserIds: [] }, 'owner')
  sheet.metadata = { vendor: 'retained-sheet' }
  return workbook
}

test('JSON view removal remains explicit and cannot restore the previous worksheet protection', () => {
  const before = protectedWorkbook(), removed = structuredClone(before)
  delete removed.sheets[0].worksheetProtection
  const view = json(toExcelWorkbookView(removed))
  assert.equal(view.sheets[0].worksheetProtection, null)
  const after = applyExcelWorkbookView(before, view)
  assert.equal(after.sheets[0].worksheetProtection, undefined)
  assert.deepEqual(after.sheets[0].cells, applyExcelWorkbookView(before, toExcelWorkbookView(before)).sheets[0].cells)
  assert.deepEqual(after.sheets[0].metadata, before.sheets[0].metadata)
  assert.equal(before.sheets[0].worksheetProtection.ownerUserId, 'owner')
  assert.equal(canEditWorksheetProtection(view.sheets[0], 'guest'), true)
  assert.equal(canViewWorksheetProtection(view.sheets[0], 'guest'), true)
})

test.each(['omitted', 'undefined'])('a %s protection field preserves source ownership and access restrictions', mode => {
  const before = protectedWorkbook(), view = toExcelWorkbookView(before)
  if (mode === 'omitted') delete view.sheets[0].worksheetProtection
  else view.sheets[0].worksheetProtection = undefined
  const after = applyExcelWorkbookView(before, json(view))
  assert.deepEqual(after.sheets[0].worksheetProtection, before.sheets[0].worksheetProtection)
  assert.equal(canEditWorksheetProtection(after.sheets[0], 'guest'), false)
  assert.equal(canViewWorksheetProtection(after.sheets[0], 'guest'), false)
})

test('standalone protection deletion crosses JSON parent publication once and survives parent undo redo', () => {
  let model = protectedWorkbook(), view = json(toExcelWorkbookView(model))
  const undo = [], redo = []
  const context = { studio: () => undefined, workbookId: () => model.id, sheetId: () => model.sheets[0].id, active: () => true }
  const adapter = { workbook: () => view, userId: () => 'owner', region: () => 'en-US', commit(candidate, owner) {
    if (!owner.current()) return false
    const publication = json(toExcelWorkbookView(candidate))
    undo.push(json(model)); redo.length = 0
    model = applyExcelWorkbookView(model, publication); view = publication
    return owner.sameTarget()
  } }
  const before = json(model), owner = captureSheetProtectionUiHost(context, adapter)
  assert.equal(owner.execute('sheet.command.delete-worksheet-protection', {}), true)
  assert.equal(model.sheets[0].worksheetProtection, undefined); assert.equal(view.sheets[0].worksheetProtection, null)
  assert.equal(undo.length, 1)
  const after = json(model)
  redo.push(after); model = undo.pop(); view = json(toExcelWorkbookView(model))
  assert.deepEqual(model, before)
  undo.push(json(model)); model = redo.pop(); view = json(toExcelWorkbookView(model))
  assert.deepEqual(model, after); assert.equal(view.sheets[0].worksheetProtection, null)
})
