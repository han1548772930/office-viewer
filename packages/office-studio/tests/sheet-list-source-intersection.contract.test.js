import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankSheet } from '../src/domain/model.ts'
import { createSheetDataValidationRule } from '../src/features/sheet-validation/validation-engine.ts'
import { planSheetDataValidationCommand } from '../src/features/sheet-validation/validation-rule-command.ts'

// Fixed upstream: sheets-data-validation/src/validators/list-validator.ts, isRuleIntersects/validatorFormula.
const range = { startRow: 0, endRow: 2, startCol: 0, endCol: 0 }
for (const type of ['list', 'listMultiple']) for (const formula1 of ['=$A$1:$A$3', "='Data'!$A$1:$A$3", '=A:A']) {
  test(`${type} rejects direct same-sheet overlapping list source ${formula1}`, () => {
    const sheet = createBlankSheet('Data'), before = JSON.stringify(sheet), rule = createSheetDataValidationRule({ id: 'source', type, formula1 }, [range])
    assert.throws(() => planSheetDataValidationCommand(sheet, { unitId: 'book', sheetId: sheet.id, action: 'set', rule }), /重叠/)
    assert.equal(JSON.stringify(sheet), before)
  })
}
for (const formula1 of ['=$B$1:$B$3', "='Other'!$A$1:$A$3", '=OFFSET($B$1,0,0,3,1)', '["Red","Green"]']) {
  test(`list keeps nonoverlapping, other-sheet, dynamic and inline sources ${formula1}`, () => {
    const sheet = createBlankSheet('Data'), rule = createSheetDataValidationRule({ id: 'source', type: 'list', formula1 }, [range])
    assert.equal(planSheetDataValidationCommand(sheet, { unitId: 'book', sheetId: sheet.id, action: 'set', rule }).changed, true)
  })
}
test('an imported legacy overlap remains lossless for display-only edits, but moving its target revalidates the source', () => {
  const sheet = createBlankSheet('Data'), rule = createSheetDataValidationRule({ id: 'legacy', type: 'list', formula1: '=$A$1:$A$3' }, [range])
  sheet.dataValidations = [rule]
  const display = { ...rule, showInputMessage: true, prompt: 'Retained original source' }
  assert.equal(planSheetDataValidationCommand(sheet, { unitId: 'book', sheetId: sheet.id, action: 'replace', rule: display }).changed, true)
  assert.throws(() => planSheetDataValidationCommand(sheet, { unitId: 'book', sheetId: sheet.id, action: 'replace', rule: { ...display, ranges: [{ ...range, endRow: 3 }] } }), /重叠/)
})
