import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { createFormulaRecalculationSession, evaluateFormulaArray } from '../src/features/formula/formula-engine.ts'
import { createFormulaRegexSession, executeFormulaRegex, FormulaRegexPending } from '../src/features/formula/formula-regex-runtime.ts'
import { buildSheetFunctionFormula } from '../src/features/sheet-workbench/sheet-function-catalog.ts'

// Real semantic / cancellation drafts for unified validation. Not executed.
const extract = (text, pattern, mode) => executeFormulaRegex({ operation: 'extract', text, pattern, ...(mode === undefined ? {} : { mode }) })
const replace = (text, pattern, replacement, occurrence = 0) => executeFormulaRegex({ operation: 'replace', text, pattern, replacement, occurrence })

test('fixed capture default and explicit Office extract modes remain distinguishable', () => {
  assert.equal(extract('id=27', 'id=(\\d+)'), '27')
  assert.equal(extract('id=27', 'id=(\\d+)', 0), 'id=27')
  assert.deepEqual(extract('x1 y22 z333', '\\d+', 1), { kind: 'array', rows: 3, columns: 1, values: ['1', '22', '333'] })
  assert.deepEqual(extract('AB-42', '([A-Z]+)-(\\d+)', 2), { kind: 'array', rows: 1, columns: 2, values: ['AB', '42'] })
  assert.equal(extract('a', '(b)?a'), '')
  assert.deepEqual(extract('no digits', '\\d+'), { kind: 'error', code: '#N/A' })
})
test('Unicode empty matches advance by code point without stalling or splitting surrogates', () => {
  assert.deepEqual(extract('😀a', '', 1), { kind: 'array', rows: 3, columns: 1, values: ['', '', ''] })
  assert.equal(replace('😀a', '', '|'), '|😀|a|')
})
test('replacement preserves capture / dollar / prefix / suffix tokens and positive or negative occurrence', () => {
  assert.equal(replace('a1 b2 c3', '(\\d)', '[$1]', 2), 'a1 b[2] c3')
  assert.equal(replace('a1 b2 c3 d4', '(\\d)', '[$1]', -2), 'a1 b2 c[3] d4')
  assert.equal(replace('a1 b2', '\\d', '*', -3), 'a1 b2')
  assert.equal(replace('abc', '(b)', "$$:$1:$&:$`:$'"), 'a$:b:b:a:cc')
  assert.equal(replace('abc', '(b)', '$10'), 'ab0c')
})
test('fixed regex admission checks reject lookbehind and dangerous nested repetitions', () => {
  for (const pattern of ['(?<=a)b', '(a+)+$', '[']) assert.throws(() => extract('ab', pattern), error => error.code === '#REF!')
  assert.equal(executeFormulaRegex({ operation: 'test', text: 'AB', pattern: 'ab', insensitive: true }), true)
})
test('stepped extraction observes match and output budgets and cancels between matches', () => {
  const session = createFormulaRegexSession({ operation: 'extract', text: '123', pattern: '.', mode: 1 })
  assert.equal(session.step(1), false); assert.equal(session.matched, 1)
  assert.throws(() => session.finish(), /not completed/)
  assert.equal(session.step(4), true)
  assert.deepEqual(session.finish().values, ['1', '2', '3'])
  assert.throws(() => executeFormulaRegex({ operation: 'replace', text: 'aaa', pattern: 'a', replacement: '1234' }, { maxOutputCodeUnits: 5 }), error => error.code === '#NUM!')
  assert.throws(() => executeFormulaRegex({ operation: 'extract', text: 'aaa', pattern: 'a', mode: 1 }, { maxMatches: 2 }), error => error.code === '#NUM!')
  let checks = 0
  const cancelled = createFormulaRegexSession({ operation: 'extract', text: 'aaa', pattern: '.', mode: 1 }, { checkCancellation: () => { if (++checks === 2) throw new Error('cancelled') } })
  assert.throws(() => cancelled.step(8), /cancelled/)
})
test('formula optional arguments and AST suspension share the text kernel result', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  sheet.cells = { '0:0': { ...createCell(0, 0, null), formula: '=REGEXEXTRACT("id=27","id=(\\d+)",0)' } }
  assert.equal(evaluateFormulaArray('=REGEXTEST("AB","ab",1)', workbook, sheet.id), true)
  assert.equal(buildSheetFunctionFormula('REGEXREPLACE', '"a1","\\d","x",-1,0'), '=REGEXREPLACE("a1","\\d","x",-1,0)')
  let result, pending
  const session = createFormulaRecalculationSession(workbook, undefined, { regexKernel: task => { if (result === undefined) throw new FormulaRegexPending(task); return result } })
  assert.throws(() => session.step(1), error => { pending = error; return error instanceof FormulaRegexPending })
  result = executeFormulaRegex(pending.task)
  assert.equal(session.step(1), true)
  assert.equal(session.finish().workbook.sheets[0].cells['0:0'].value, 'id=27')
})
