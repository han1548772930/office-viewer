import assert from 'node:assert/strict'
import { test } from 'vitest'
import {
  SheetAxes, SheetAxisEditKinds, assertSheetAxisEdit, isSheetAxis, sheetAxisInsertionEdit, sheetAxisMaximum,
} from '../src/domain/sheet-axis-structure.ts'
import { SheetCopyTypes, SheetPasteModes, isSheetCopyType, isSheetPasteMode } from '../src/domain/sheet-clipboard-modes.ts'
import { SheetDataValidationTypes, isSheetDataValidationType, isSheetDropdownValidation, isSheetListValidation } from '../src/domain/sheet-validation-types.ts'
import { sheetClipboardPasteMode } from '../src/features/sheet-workbench/sheet-clipboard-command.ts'
import { normalizeWorkbookDataValidations } from '../src/parser/workbookDataValidation.ts'

test('axis edit wire values preserve row and column limits and copy insertion coordinates', () => {
  assert.equal(sheetAxisMaximum(SheetAxes.Row), 1_048_576)
  assert.equal(sheetAxisMaximum(SheetAxes.Column), 16_384)
  const copy = { axis: SheetAxes.Column, kind: SheetAxisEditKinds.Copy, start: 0, count: 2, destination: 12 }
  assertSheetAxisEdit(copy)
  assert.deepEqual(sheetAxisInsertionEdit(copy), { axis: 'column', kind: 'insert', start: 12, count: 2 })
  assert.equal(isSheetAxis('rows'), false)
  assert.throws(() => assertSheetAxisEdit({ ...copy, axis: 'columns' }), RangeError)
  assert.throws(() => assertSheetAxisEdit({ ...copy, kind: 'cut' }), RangeError)
})

test('all paste hooks agree with the matching optional paste key and local mode', () => {
  const hooks = ['default-paste', 'special-paste-value', 'special-paste-formula', 'special-paste-format',
    'special-paste-col-width', 'special-paste-besides-border', 'special-paste-comments', 'special-paste-link']
  const modes = ['all', 'values', 'formulas', 'formats', 'columnWidths', 'exceptBorders', 'comments', 'link']
  assert.deepEqual(Object.values(SheetPasteModes), modes)
  hooks.forEach((hook, i) => {
    assert.equal(sheetClipboardPasteMode(modes[i], hook, undefined, hook.toUpperCase().replaceAll('-', '_')), modes[i])
  })
  assert.throws(() => sheetClipboardPasteMode('values', 'special-paste-formula'), TypeError)
  assert.throws(() => sheetClipboardPasteMode('constructor'), TypeError)
  assert.equal(isSheetCopyType(SheetCopyTypes.Cut), true)
  assert.equal(isSheetCopyType(['copy']), false)
  assert.equal(isSheetPasteMode(['all']), false)
})

test('validation import preserves aliases and distinguishes date dropdowns from list validators', () => {
  const rule = type => ({ id: type, type, ranges: [{ startRow: 0, startCol: 0 }] })
  const rules = normalizeWorkbookDataValidations(['none', 'integer', 'ListMultiple', 'date'].map(rule))
  assert.deepEqual(rules.map(item => item.type), ['any', 'whole', 'listMultiple', 'date'])
  assert.deepEqual(rules.filter(item => isSheetDropdownValidation(item.type)).map(item => item.id), ['ListMultiple', 'date'])
  assert.deepEqual(rules.filter(item => isSheetListValidation(item.type)).map(item => item.id), ['ListMultiple'])
  assert.ok(Object.values(SheetDataValidationTypes).every(isSheetDataValidationType))
  assert.equal(isSheetDataValidationType(['list']), false)
  assert.throws(() => normalizeWorkbookDataValidations([rule('constructor')]), TypeError)
})
