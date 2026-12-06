import assert from 'node:assert/strict'
import { test } from 'vitest'
import { FORMULA_FUNCTION_REGISTRATIONS } from '../src/features/formula/formula-function-registry.ts'
import { buildSheetFunctionFormula, SHEET_FUNCTION_CATALOG } from '../src/features/sheet-workbench/sheet-function-catalog.ts'
import { joinSheetFunctionArguments, sheetFunctionArgumentLayout, sheetFunctionArgumentSlots, sheetFunctionArgumentValues,
  sheetFunctionGroupsForArguments, splitSheetFunctionArguments } from '../src/features/sheet-workbench/sheet-function-arguments.ts'

// Parameter/source contracts drafted for unified validation; not run yet.
const entry = name => SHEET_FUNCTION_CATALOG.find(value => value.name === name)
function valuesFor(slots, values) { return Object.fromEntries(slots.map((slot, index) => [slot.id, values[index] ?? ''])) }

test('all 520 actual registrations have a single source descriptor with concrete source arity', () => {
  assert.equal(SHEET_FUNCTION_CATALOG.length, 520)
  assert.deepEqual(new Set(SHEET_FUNCTION_CATALOG.map(value => value.name)), new Set(FORMULA_FUNCTION_REGISTRATIONS.map(value => value.name)))
  for (const value of SHEET_FUNCTION_CATALOG) {
    const registration = FORMULA_FUNCTION_REGISTRATIONS.find(candidate => candidate.name === value.name)
    assert.equal(value.minimum, registration.minimum)
    assert.equal(value.sourceMaximum ?? value.maximum, registration.maximum)
    if (value.sourceMaximum !== undefined) assert.ok(value.arityDifference && value.officeExtensionSource)
    assert.ok(value.description && value.source && value.descriptionSource)
  }
  assert.equal(entry('BETAINV').source, entry('BETA.INV').source)
  assert.equal(entry('BETAINV').minimum, 3)
  assert.equal(entry('BETAINV').maximum, 5)
  assert.deepEqual([entry('ISO.CEILING').minimum, entry('ISO.CEILING').maximum], [1, 2])
  assert.equal(entry('REGEXTEST').descriptorAlias, 'REGEXMATCH')
})

test('argument splitting preserves strings, quoted sheet names, structured headers, arrays and nested calls', () => {
  const args = ['"a,b"', "'O''Brien, data'!A1", 'Sales[[#Headers],[Month,Year]]', '{1,2;3,4}', 'IF(A1>0,"x,y",0)', '', '5']
  assert.deepEqual(splitSheetFunctionArguments(args.join(',')), args)
  assert.throws(() => splitSheetFunctionArguments('"unclosed'), /./)
})

test('optional arguments preserve an internal omission while trailing optional blanks disappear', () => {
  const value = entry('XLOOKUP'), slots = sheetFunctionArgumentSlots(value, 0)
  const args = valuesFor(slots, ['A1', 'B1:B10', 'C1:C10', '', '0', ''])
  assert.equal(joinSheetFunctionArguments(value, slots, args), 'A1,B1:B10,C1:C10,,0')
  assert.equal(buildSheetFunctionFormula('XLOOKUP', joinSheetFunctionArguments(value, slots, args)), '=XLOOKUP(A1,B1:B10,C1:C10,,0)')
})

test('LAMBDA and MAP repeated inputs remain before their required final calculation', () => {
  for (const [name, args] of [['LAMBDA', ['x', 'y', 'x+y']], ['MAP', ['A1:A3', 'B1:B3', 'LAMBDA(x,y,x+y)']]]) {
    const value = entry(name), groups = sheetFunctionGroupsForArguments(value, args.length), slots = sheetFunctionArgumentSlots(value, groups)
    assert.equal(slots.at(-1).parameter.required, true)
    assert.equal(joinSheetFunctionArguments(value, slots, valuesFor(slots, args)), args.join(','))
    assert.throws(() => joinSheetFunctionArguments(value, slots, valuesFor(slots, [...args.slice(0, -1), ''])), /请输入/)
  }
})

test('SUMIFS adds complete ordered condition groups and removes an entirely unused group', () => {
  const value = entry('SUMIFS'), layout = sheetFunctionArgumentLayout(value), slots = sheetFunctionArgumentSlots(value, 2)
  assert.equal(layout.repeat.length, 2)
  const args = valuesFor(slots, ['A1:A10', 'B1:B10', '">0"', 'C1:C10', '"West"', '', ''])
  assert.equal(joinSheetFunctionArguments(value, slots, args), 'A1:A10,B1:B10,">0",C1:C10,"West"')
  assert.throws(() => sheetFunctionArgumentSlots(value, layout.maximumGroups + 1), /数量无效/)
})

test('preview values retain field IDs after omitted repeated groups and optional trailing arguments', () => {
  const lambda = entry('LAMBDA'), slots = sheetFunctionArgumentSlots(lambda, 3)
  const values = valuesFor(slots, ['x', '', 'y', 'x+y'])
  const argumentsResult = sheetFunctionArgumentValues(slots, values)
  assert.deepEqual(argumentsResult, [
    { id: slots[0].id, text: 'x' }, { id: slots[2].id, text: 'y' }, { id: slots[3].id, text: 'x+y' },
  ])
  assert.equal(joinSheetFunctionArguments(lambda, slots, values), argumentsResult.map(value => value.text).join(','))
  const lookup = entry('XLOOKUP'), lookupSlots = sheetFunctionArgumentSlots(lookup, 0)
  const lookupValues = valuesFor(lookupSlots, ['A1', 'B1:B10', 'C1:C10', '', '0', ''])
  assert.deepEqual(sheetFunctionArgumentValues(lookupSlots, lookupValues).map(value => value.text), ['A1', 'B1:B10', 'C1:C10', '', '0'])
  assert.deepEqual(sheetFunctionArgumentValues(lookupSlots, valuesFor(lookupSlots, ['A1'])), [{ id: lookupSlots[0].id, text: 'A1' }])
})

test('the formula builder checks real parameter counts, optional zero-argument functions and syntax', () => {
  assert.equal(buildSheetFunctionFormula('SHEET', ''), '=SHEET()')
  assert.equal(buildSheetFunctionFormula('PI', ''), '=PI()')
  assert.throws(() => buildSheetFunctionFormula('MMULT', 'A1:C3'), /2 个参数/)
  assert.throws(() => buildSheetFunctionFormula('BETAINV', '0.5,2'), /3–5/)
  assert.throws(() => buildSheetFunctionFormula('PI', '1'), /0 个参数/)
  assert.throws(() => buildSheetFunctionFormula('SUM', 'A1:B2)'), /语法无效/)
})
