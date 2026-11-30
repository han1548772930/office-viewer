import { DateSystem } from '../sheet-workbench/number-format-engine/date-system.ts'
import { excelDateSerial, excelDateTimePartsToSerial, excelSerialToDateTimeParts } from '../sheet-workbench/number-format-engine/serial-date.ts'
import { failFormula, formulaInteger, formulaNumber, type FormulaFunctionContext } from './formula-function-context.ts'

interface FinancialDate { year: number; month: number; day: number }
const leap = (year: number) => year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0)
const monthDays = (year: number, month: number) => [31, leap(year) ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1]!
export function financialDate(serial: number, date1904: boolean, internal = false): FinancialDate {
  const parts = excelSerialToDateTimeParts(serial, { dateSystem: date1904 ? DateSystem.Date1904 : DateSystem.Date1900 })
  if (internal && Number.isFinite(serial) && (serial < 0 || !date1904 && serial === 0 || !parts)) {
    const date = new Date((date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 31)) + (serial - (!date1904 && serial > 60 ? 1 : 0)) * 86_400_000)
    return { year: date.getUTCFullYear(), month: date.getUTCMonth() + 1, day: date.getUTCDate() }
  }
  if (!parts || serial < 0) failFormula('#NUM!')
  return { year: parts.year, month: parts.month, day: parts.day }
}
export function financialSerial(date: FinancialDate, date1904: boolean): number {
  const serial = excelDateTimePartsToSerial({ ...date, hours: 0, minutes: 0, seconds: 0, fractionalSecond: 0 },
    { dateSystem: date1904 ? DateSystem.Date1904 : DateSystem.Date1900 })
  if (serial === null || serial === undefined) {
    // Quasi-coupon schedules can precede the workbook epoch. Only internal
    // calendar arithmetic can construct these values; formula arguments remain
    // subject to financialDateArgument's nonnegative date validation.
    if (date.year < 1 || date.year > 10000 || date.month < 1 || date.month > 12 || date.day < 1 || date.day > monthDays(date.year, date.month)) failFormula('#NUM!')
    const native = new Date(0); native.setUTCFullYear(date.year, date.month - 1, date.day); native.setUTCHours(0, 0, 0, 0)
    return excelDateSerial(native, date1904 ? DateSystem.Date1904 : DateSystem.Date1900)
  }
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
  const date = financialDate(serial, date1904, true), source = financialDate(anchor, date1904, true), index = date.year * 12 + date.month - 1 + months
  const year = Math.floor(index / 12), month = ((index % 12) + 12) % 12 + 1, last = monthDays(year, month)
  return financialSerial({ year, month, day: source.day === monthDays(source.year, source.month) ? last : Math.min(source.day, last) }, date1904)
}
export function financialDays(start: number, end: number, basis: number, date1904: boolean): number {
  if (basis !== 0 && basis !== 4) return end - start
  const first = financialDate(start, date1904, true), last = financialDate(end, date1904, true)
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
export interface FinancialCouponBounds { previous: number; next: number; index: number }
/** A month index locates the quasi-period directly. Only its two neighbouring
 * boundaries need correcting for end-of-month clamping. */
export function financialCouponBounds(date: number, anchor: number, frequency: number, date1904: boolean): FinancialCouponBounds {
  const target = financialDate(date, date1904, true), source = financialDate(anchor, date1904, true), interval = 12 / frequency
  let index = Math.floor(((target.year - source.year) * 12 + target.month - source.month) / interval)
  let previous = financialAddMonths(anchor, index * interval, date1904, anchor)
  if (previous > date) { index--; previous = financialAddMonths(anchor, index * interval, date1904, anchor) }
  let next = financialAddMonths(anchor, (index + 1) * interval, date1904, anchor)
  if (next <= date) { index++; previous = next; next = financialAddMonths(anchor, (index + 1) * interval, date1904, anchor) }
  return { previous, next, index }
}
export function financialCouponDays(previous: number, next: number, frequency: number, basis: number): number {
  return basis === 1 ? next - previous : (basis === 3 ? 365 : 360) / frequency
}
export function financialCouponPeriod(settlement: number, maturity: number, frequency: number, basis: number, date1904: boolean): CouponPeriod {
  if (settlement >= maturity) failFormula('#NUM!')
  const { previous, next, index } = financialCouponBounds(settlement, maturity, frequency, date1904), count = -index
  const days = basis === 1 && previous < 0 && frequency === 1 ? 365
    : basis === 1 && !date1904 && settlement === 0 && previous < 0 && frequency === 2 ? 184
      : financialCouponDays(previous, next, frequency, basis)
  return { previous, next, count, days, accrued: financialDays(previous, settlement, basis, date1904), remaining: financialDays(settlement, next, basis, date1904) }
}
/** Full quasi-periods count once; only the first and last partial periods use
 * day fractions. This is shared by ACCRINT and odd first/last coupon bonds. */
export function financialCouponFraction(start: number, end: number, anchor: number, frequency: number, basis: number, date1904: boolean): number {
  if (end < start) return -financialCouponFraction(end, start, anchor, frequency, basis, date1904)
  if (start === end) return 0
  const first = financialCouponBounds(start, anchor, frequency, date1904)
  const fraction = (left: number, right: number, period: FinancialCouponBounds) => left === period.previous && right === period.next ? 1
    : financialDays(left, right, basis, date1904) / financialCouponDays(period.previous, period.next, frequency, basis)
  if (end <= first.next) return fraction(start, end, first)
  const last = financialCouponBounds(end, anchor, frequency, date1904)
  return fraction(start, first.next, first) + Math.max(0, last.index - first.index - 1) + fraction(last.previous, end, last)
}
export function financialCouponScheduleAligned(first: number, maturity: number, frequency: number, date1904: boolean): boolean {
  const left = financialDate(first, date1904), right = financialDate(maturity, date1904), months = (right.year - left.year) * 12 + right.month - left.month
  return maturity > first && months % (12 / frequency) === 0 && (left.day === right.day
    || left.day === monthDays(left.year, left.month) && right.day === monthDays(right.year, right.month))
}
/** Fixed ACCRINT contract: calc_method controls complete quasi-periods before
 * the initial first-interest boundary. Partial issue / settlement periods are
 * retained. The source's special 1900 / 1904 epoch cases are explicit. */
export function financialAccruedCouponFraction(issue: number, first: number, settlement: number, frequency: number, basis: number,
  date1904: boolean, method: boolean): number {
  const issuePeriod = financialCouponBounds(issue, first, frequency, date1904)
  if (!date1904 && issuePeriod.previous <= 0) return 0
  const settledPeriod = financialCouponBounds(settlement, first, frequency, date1904)
  const startsAtFirstCoupon = date1904 && issue === 0 && issuePeriod.previous === 0
  let boundary = financialAddMonths(first, -12 / frequency, date1904, first)
  if (settlement > first && method) boundary = startsAtFirstCoupon ? first : settlement === settledPeriod.previous ? settlement : settledPeriod.next
  const initial = Math.max(issue, boundary), dayBasis = settledPeriod.previous >= issue ? basis === 0 ? 0 : 4 : basis
  const signedDays = (left: number, right: number, valueBasis: number) => right >= left ? financialDays(left, right, valueBasis, date1904) : -financialDays(right, left, valueBasis, date1904)
  const frontPeriod = financialCouponBounds(startsAtFirstCoupon ? issue : boundary, first, frequency, date1904)
  let result = signedDays(initial, settlement, dayBasis) / financialCouponDays(frontPeriod.previous, frontPeriod.next, frequency, basis)
  if (boundary <= issue) return result
  const boundaryPeriod = financialCouponBounds(boundary, first, frequency, date1904), periods = boundaryPeriod.index - issuePeriod.index
  if (issue === issuePeriod.previous) return result + (method ? periods : 0)
  const denominator = basis === 0 || basis === 3 ? financialCouponDays(issuePeriod.previous, issuePeriod.next, frequency, basis)
    : financialDays(issuePeriod.previous, issuePeriod.next, basis, date1904)
  result += financialDays(issue, issuePeriod.next, basis, date1904) / denominator
  return result + (method ? Math.max(0, periods - 1) : 0)
}
export function financialFirstDepreciationFraction(start: number, end: number, basis: number, date1904: boolean): number {
  const first = financialDate(start, date1904), last = financialDate(end, date1904)
  if (basis === 1 || basis === 3) {
    const adjust = (serial: number, date: FinancialDate) => leap(date.year) && date.month === 2 && date.day >= 28 ? serial - (date.day - 28) : serial
    return (adjust(end, last) - adjust(start, first)) / (basis === 3 || !leap(first.year) ? 365 : 366)
  }
  return financialDays(start, end, basis, date1904) / 360
}
