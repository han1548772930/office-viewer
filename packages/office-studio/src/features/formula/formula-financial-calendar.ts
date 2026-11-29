import { DateSystem } from '../sheet-workbench/number-format-engine/date-system.ts'
import { excelDateTimePartsToSerial, excelSerialToDateTimeParts } from '../sheet-workbench/number-format-engine/serial-date.ts'
import { failFormula, formulaInteger, formulaNumber, type FormulaFunctionContext } from './formula-function-context.ts'

interface FinancialDate { year: number; month: number; day: number }
const leap = (year: number) => year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0)
const monthDays = (year: number, month: number) => [31, leap(year) ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1]!
export function financialDate(serial: number, date1904: boolean): FinancialDate {
  const parts = excelSerialToDateTimeParts(serial, { dateSystem: date1904 ? DateSystem.Date1904 : DateSystem.Date1900 })
  if (!parts || serial < 0) failFormula('#NUM!')
  return { year: parts.year, month: parts.month, day: parts.day }
}
export function financialSerial(date: FinancialDate, date1904: boolean): number {
  const serial = excelDateTimePartsToSerial({ ...date, hours: 0, minutes: 0, seconds: 0, fractionalSecond: 0 },
    { dateSystem: date1904 ? DateSystem.Date1904 : DateSystem.Date1900 })
  if (serial === null || serial === undefined) failFormula('#NUM!')
  return serial
}
export function financialDateArgument(context: FormulaFunctionContext, index: number): number {
  const number = Math.trunc(formulaNumber(context, index))
  financialDate(number, context.workbook.date1904)
  return number
}
export function financialBasis(context: FormulaFunctionContext, index: number): number {
  const value = formulaInteger(context, index, 0)
  if (value < 0 || value > 4) failFormula('#NUM!')
  return value
}
export function financialFrequency(context: FormulaFunctionContext, index: number): number {
  const value = formulaInteger(context, index)
  if (![1, 2, 4].includes(value)) failFormula('#NUM!')
  return value
}
export function financialAddMonths(serial: number, months: number, date1904: boolean, anchor = serial): number {
  const date = financialDate(serial, date1904), source = financialDate(anchor, date1904), index = date.year * 12 + date.month - 1 + months
  const year = Math.floor(index / 12), month = ((index % 12) + 12) % 12 + 1, last = monthDays(year, month)
  return financialSerial({ year, month, day: source.day === monthDays(source.year, source.month) ? last : Math.min(source.day, last) }, date1904)
}
export function financialDays(start: number, end: number, basis: number, date1904: boolean): number {
  if (basis !== 0 && basis !== 4) return end - start
  const first = financialDate(start, date1904), last = financialDate(end, date1904)
  let firstDay = first.day, lastDay = last.day
  if (basis === 4) { firstDay = Math.min(firstDay, 30); lastDay = Math.min(lastDay, 30) }
  else {
    const firstFebruaryEnd = first.month === 2 && first.day === monthDays(first.year, 2)
    if (firstFebruaryEnd && last.month === 2 && last.day === monthDays(last.year, 2)) lastDay = 30
    if (firstDay === 31 || firstFebruaryEnd) firstDay = 30
    if (lastDay === 31 && firstDay >= 30) lastDay = 30
  }
  return (last.year - first.year) * 360 + (last.month - first.month) * 30 + lastDay - firstDay
}
export function financialYearFraction(start: number, end: number, basis: number, date1904: boolean): number {
  if (end < start) return -financialYearFraction(end, start, basis, date1904)
  if (basis !== 1) return financialDays(start, end, basis, date1904) / (basis === 3 ? 365 : 360)
  const first = financialDate(start, date1904), last = financialDate(end, date1904)
  if (first.year === last.year) return (end - start) / (leap(first.year) ? 366 : 365)
  if (last.year === first.year + 1 && (last.month < first.month || last.month === first.month && last.day <= first.day)) {
    const february29 = (year: number) => leap(year) ? financialSerial({ year, month: 2, day: 29 }, date1904) : -1
    const includesLeap = [february29(first.year), february29(last.year)].some(day => day >= start && day < end)
    return (end - start) / (includesLeap ? 366 : 365)
  }
  let days = 0
  for (let year = first.year; year <= last.year; year++) days += leap(year) ? 366 : 365
  return (end - start) / (days / (last.year - first.year + 1))
}
export interface CouponPeriod { previous: number; next: number; count: number; days: number; accrued: number; remaining: number }
export function financialCouponPeriod(settlement: number, maturity: number, frequency: number, basis: number, date1904: boolean): CouponPeriod {
  if (settlement >= maturity) failFormula('#NUM!')
  const interval = 12 / frequency
  let next = maturity, previous = financialAddMonths(maturity, -interval, date1904), count = 1
  while (previous > settlement) { next = previous; previous = financialAddMonths(previous, -interval, date1904, maturity); if (++count > 40_000) failFormula('#NUM!') }
  const days = basis === 1 ? next - previous : (basis === 3 ? 365 : 360) / frequency
  return { previous, next, count, days, accrued: financialDays(previous, settlement, basis, date1904), remaining: financialDays(settlement, next, basis, date1904) }
}
/** Integrate partial quasi-coupon periods without treating every year as 365 days. */
export function financialCouponFraction(start: number, end: number, anchor: number, frequency: number, basis: number, date1904: boolean): number {
  if (end < start) return -financialCouponFraction(end, start, anchor, frequency, basis, date1904)
  if (start === end) return 0
  const interval = 12 / frequency
  let boundary = anchor, work = 0
  while (boundary < end) { boundary = financialAddMonths(boundary, interval, date1904, anchor); if (++work > 40_000) failFormula('#NUM!') }
  let total = 0
  while (boundary > start) {
    const previous = financialAddMonths(boundary, -interval, date1904, anchor), left = Math.max(previous, start), right = Math.min(boundary, end)
    const denominator = basis === 1 ? boundary - previous : (basis === 3 ? 365 : 360) / frequency
    if (right > left) total += financialDays(left, right, basis, date1904) / denominator
    boundary = previous
    if (++work > 80_000) failFormula('#NUM!')
  }
  return total
}
export function financialFirstDepreciationFraction(start: number, end: number, basis: number, date1904: boolean): number {
  const first = financialDate(start, date1904), last = financialDate(end, date1904)
  if (basis === 1 || basis === 3) {
    const adjust = (serial: number, date: FinancialDate) => leap(date.year) && date.month === 2 && date.day >= 28 ? serial - (date.day - 28) : serial
    return (adjust(end, last) - adjust(start, first)) / (basis === 3 || !leap(first.year) ? 365 : 366)
  }
  return financialDays(start, end, basis, date1904) / 360
}
