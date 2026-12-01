import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { historyDefaultWorksheetId } from '../src/features/history/office-history-access.ts'
import { createWorksheetProtectionRule } from '../src/features/sheet-protection/range-protection.ts'

function workbookWithSheets() {
  const workbook = createBlankWorkbook()
  workbook.sheets = ['first', 'active', 'target'].map(id => ({ ...workbook.sheets[0], id, name: id }))
  workbook.activeSheetId = 'active'
  return workbook
}

test('a child snapshot defaults to its saved active sheet without changing the author model', () => {
  const workbook = workbookWithSheets()
  assert.equal(historyDefaultWorksheetId(workbook, 'reader'), 'active')
  assert.equal(historyDefaultWorksheetId(workbook, 'reader', 'target'), 'target')
  assert.equal(workbook.activeSheetId, 'active')
})

test('a missing explicit embed target falls back to the first available sheet', () => {
  const workbook = workbookWithSheets()
  assert.equal(historyDefaultWorksheetId(workbook, 'reader', 'missing'), 'first')
  assert.equal(workbook.activeSheetId, 'active')
})

test('initial views skip hidden, very hidden and unreadable worksheets', () => {
  const workbook = workbookWithSheets()
  workbook.sheets[0].visible = false
  workbook.sheets[1].metadata = { hiddenState: 2 }
  assert.equal(historyDefaultWorksheetId(workbook, 'reader'), 'target')
  workbook.sheets[2].worksheetProtection = createWorksheetProtectionRule({
    editState: 'onlyMe', viewState: 'noOneElseCanView', allowedUserIds: [],
  }, 'owner')
  assert.equal(historyDefaultWorksheetId(workbook, 'reader'), '')
  assert.equal(historyDefaultWorksheetId(workbook, 'owner'), 'target')
})
