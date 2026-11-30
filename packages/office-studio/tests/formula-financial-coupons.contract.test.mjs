import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { evaluateFormula } from '../src/features/formula/formula-engine.ts'
import { financialCouponBounds, financialCouponFraction, financialSerial } from '../src/features/formula/formula-financial-calendar.ts'

// Drafted from fixed source / public coupon formulas. Unified validation pending.
function sample(date1904 = false) {
  const workbook = createBlankWorkbook(); workbook.date1904 = date1904
  return formula => evaluateFormula(formula, workbook, workbook.sheets[0].id)
}
const close = (actual, expected, tolerance = 1e-9) => { assert.equal(typeof actual, 'number'); assert.ok(Math.abs(actual - expected) <= tolerance, `${actual} != ${expected}`) }
const date = (year, month, day, date1904 = false) => financialSerial({ year, month, day }, date1904)

test('ACCRINT follows fixed actual / 30-day basis fixtures and the 1900 / 1904 epoch contract', () => {
  const value = sample()
  close(value('=ACCRINT(DATE(2008,2,29),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0)'), 16.94444444444444)
  close(value('=ACCRINT(DATE(2008,2,29),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,1)'), 16.847826086956523)
  close(value('=ACCRINT(DATE(2008,2,29),DATE(2008,8,31),DATE(2008,11,1),0.1,1000,2,1)'), 68.20652173913044)
  assert.deepEqual(value('=ACCRINT(0,182,183,0.1,100,2,1)'), { kind: 'error', code: '#NUM!' })
  close(sample(true)('=ACCRINT(0,182,183,0.1,100,2,1)'), 5.027472527472527)
  assert.equal(value('=ACCRINT(31,366,60,0.1,100,2,1)'), 0)
})
test('calc_method false retains the initial first-interest period rather than inventing a settlement-day anchor', () => {
  const value = sample()
  // Issue is on a regular boundary; calc_method false excludes the three
  // complete quasi-periods preceding 2025-07-01, but retains July to settlement.
  close(value('=ACCRINT(DATE(2024,1,1),DATE(2026,1,1),DATE(2026,3,1),0.12,1000,2,0,FALSE)'), 80)
  close(value('=ACCRINT(DATE(2024,1,1),DATE(2026,1,1),DATE(2026,3,1),0.12,1000,2,0,TRUE)'), 260)
})
test('whole quasi-periods count once on actual/360 and actual/365, including end-of-month anchors', () => {
  for (const basis of [0, 1, 2, 3, 4]) {
    const start = date(2024, 2, 29), end = date(2025, 8, 31)
    close(financialCouponFraction(start, end, end, 2, basis, false), 3)
  }
  assert.deepEqual(financialCouponBounds(date(2025, 2, 28), date(2025, 8, 31), 2, false),
    { previous: date(2025, 2, 28), next: date(2025, 8, 31), index: -1 })
})
test('ODDFPRICE reproduces fixed short-first published fixtures for all five bases', () => {
  const value = sample(), prefix = '=ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,'
  for (const [basis, expected] of [[0, 113.599205828238], [1, 113.597717474], [2, 113.598799608325], [3, 113.596112595205], [4, 113.599205828238]]) {
    close(value(prefix + basis + ')'), expected, 1e-8)
  }
})
test('long first coupon discounts the first payment after all intervening quasi-periods and round-trips yield', () => {
  const value = sample(), parameters = 'DATE(2024,4,1),DATE(2030,1,1),DATE(2024,1,1),DATE(2026,1,1),0.06,'
  const price = value('=ODDFPRICE(' + parameters + '0.08,100,2,0)')
  const base = 1.04, firstTime = 3.5, coupon = 3
  let expected = coupon * 4 / base ** firstTime - coupon * 0.5
  for (let payment = 1; payment <= 8; payment++) expected += (coupon + (payment === 8 ? 100 : 0)) / base ** (firstTime + payment)
  close(price, expected)
  close(value('=ODDFYIELD(' + parameters + price + ',100,2,0)'), 0.08, 1e-8)
  assert.deepEqual(value('=ODDFPRICE(DATE(2024,4,1),DATE(2030,1,2),DATE(2024,1,1),DATE(2026,1,1),0.06,0.08,100,2,0)'), { kind: 'error', code: '#NUM!' })
})
test('odd last coupon price and yield share the fractional final-payment schedule', () => {
  const value = sample(), args = 'DATE(2025,2,1),DATE(2025,8,15),DATE(2025,1,1),0.06,'
  const price = value('=ODDLPRICE(' + args + '0.08,100,2,0)')
  close(value('=ODDLYIELD(' + args + price + ',100,2,0)'), 0.08)
})
test('coupon price / duration remain stable at zero and tiny yield on a long regular schedule', () => {
  const value = sample()
  close(value('=PRICE(DATE(2025,1,1),DATE(2055,1,1),0.06,0,100,2,0)'), 280)
  const expected = (3 * 60 * 61 / 2 + 100 * 60) / (3 * 60 + 100) / 2
  close(value('=DURATION(DATE(2025,1,1),DATE(2055,1,1),0.06,0,2,0)'), expected)
  close(value('=DURATION(DATE(2025,1,1),DATE(2055,1,1),0.06,0.00000000001,2,0)'), expected, 1e-7)
})
