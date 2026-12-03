import assert from 'node:assert/strict'
import { test } from 'vitest'
import { readSparklineDateAxis, sparklineDatePosition, sparklineDateValue } from '../src/features/sparkline/sparkline-date-axis.ts'
import { sparklineSourceRetained } from '../src/features/sparkline/sparkline-command.ts'

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main', XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const native = (source = 'Dates!A1:C1', enabled = '1') => ({ version: 1,
  groupXml: `<x14:sparklineGroup xmlns:x14="${X14}" xmlns:xm="${XM}" dateAxis="${enabled}"><xm:f>${source}</xm:f></x14:sparklineGroup>` })
const spec = source => ({ type: 'line', color: '#246fce', sourceRange: 'A1:C1', targetRange: 'D1', officeSource: source })

test('native date sources preserve their author spelling and invalidate a mutated XML cache', () => {
  const source = native("'Date Values'!$A$1:C$1"), value = spec(source)
  assert.equal(readSparklineDateAxis(value).source, "'Date Values'!$A$1:C$1")
  source.groupXml = native('Dates!D1:F1').groupXml
  assert.equal(readSparklineDateAxis(value).source, 'Dates!D1:F1')
  source.groupXml = `<x14:sparklineGroup xmlns:x14="${X14}" dateAxis="0"/>`
  assert.equal(readSparklineDateAxis(value), undefined)
})

test('invalid native switches, namespaces, formulas and entity declarations are rejected', () => {
  const candidates = [native('A1:C1', 'yes'), { version: 1, groupXml: '<sparklineGroup dateAxis="1"><f>A1:C1</f></sparklineGroup>' },
    { version: 1, groupXml: `<x14:sparklineGroup xmlns:x14="${X14}" dateAxis="1"/>` },
    native('A1:C1', '0'), { version: 1, groupXml: `<!DOCTYPE data><x14:sparklineGroup xmlns:x14="${X14}"/>` }]
  for (const source of candidates) assert.throws(() => readSparklineDateAxis(spec(source)), error => error.code === 'COMPUTE_INVALID_INPUT')
})

test('date positions stay finite for extreme, constant, reversed-order and tiny finite serials', () => {
  assert.deepEqual([-Number.MAX_VALUE, 0, Number.MAX_VALUE].map(value => sparklineDatePosition(value, -Number.MAX_VALUE, Number.MAX_VALUE)), [0, .5, 1])
  assert.deepEqual([100, 130, 110].map(value => sparklineDatePosition(value, 100, 130)), [0, 1, 1 / 3])
  assert.equal(sparklineDatePosition(5, 5, 5), .5)
  assert.equal(sparklineDatePosition(Number.MIN_VALUE, 0, Number.MIN_VALUE), 1)
  assert.equal(sparklineDateValue(undefined, false, true), null)
  assert.equal(sparklineDateValue(undefined, false, { kind: 'error', code: '#REF!' }), null)
})

test('retained style edits must keep the same previous data and date source', () => {
  const previous = spec(native()), next = { ...previous, color: '#dd2244', officeSource: structuredClone(previous.officeSource) }
  assert.equal(sparklineSourceRetained(previous, next), true)
  assert.equal(sparklineSourceRetained(undefined, next), false)
  assert.equal(sparklineSourceRetained(previous, { ...next, sourceRange: 'B1:D1' }), false)
  assert.equal(sparklineSourceRetained(previous, { ...next, officeSource: native('Dates!D1:F1') }), false)
  assert.equal(sparklineSourceRetained(previous, { ...next, sourceReference: { version: 1,
    invalidRange: { startRow: -9999, endRow: -9999, startColumn: -9999, endColumn: -9999 } } }), false)
  assert.equal(sparklineSourceRetained(previous, { ...next, officeSource: native('A1', 'invalid') }), false)
})
