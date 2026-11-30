import { formulaError, isFormulaError, type FormulaValue } from './formula-types.ts'
import { failFormula, formulaArity, formulaFinite, formulaInteger, formulaNumber, type FormulaFunctionContext, type FormulaFunctionResult } from './formula-function-context.ts'
import { financialDate, financialDateArgument, financialBasis, financialFrequency, financialCouponPeriod, financialYearFraction, financialAddMonths,
  financialCouponFraction, financialFirstDepreciationFraction, financialDays } from './formula-financial-calendar.ts'
import { financialAccruedCouponFraction, financialCouponBounds, financialCouponScheduleAligned } from './formula-financial-calendar.ts'

const names = new Set(['ACCRINT', 'ACCRINTM', 'AMORDEGRC', 'AMORLINC', 'COUPDAYBS', 'COUPDAYS', 'COUPDAYSNC', 'COUPNCD', 'COUPNUM', 'COUPPCD',
  'CUMIPMT', 'CUMPRINC', 'DISC', 'DURATION', 'MDURATION', 'EFFECT', 'NOMINAL', 'INTRATE', 'ISPMT', 'MIRR', 'ODDFPRICE', 'ODDFYIELD', 'ODDLPRICE', 'ODDLYIELD',
  'PDURATION', 'PRICE', 'PRICEDISC', 'PRICEMAT', 'RECEIVED', 'TBILLEQ', 'TBILLPRICE', 'TBILLYIELD', 'VDB', 'XIRR', 'XNPV', 'YIELD', 'YIELDDISC', 'YIELDMAT'])
const positive = (number: number) => { if (!(number > 0)) failFormula('#NUM!'); return number }
const nonnegative = (number: number) => { if (number < 0) failFormula('#NUM!'); return number }
const round = (value: number) => Math.sign(value) * Math.round(Math.abs(Number(value.toPrecision(15))))
function numericCashFlow(context: FormulaFunctionContext, index: number): number[] {
  const values: number[] = []
  for (const value of context.entries(index)) { if (isFormulaError(value)) failFormula(value.code); if (value === null) continue; if (typeof value === 'number') values.push(context.number(value)) }
  return values
}
function findRoot(calculate: (rate: number) => number, guess = 0.1, minimum = -0.9999999999, maximum = 1e10): FormulaValue {
  let rate = Math.min(maximum, Math.max(minimum, guess))
  for (let iteration = 0; iteration < 80; iteration++) {
    const value = calculate(rate), step = Math.max(1e-8, Math.abs(rate) * 1e-6), derivative = (calculate(rate + step) - calculate(Math.max(minimum, rate - step))) / (rate + step - Math.max(minimum, rate - step))
    if (!Number.isFinite(value)) break
    if (Math.abs(value) < 1e-9) return rate
    const next = rate - value / derivative
    if (!Number.isFinite(next) || next <= minimum || next > maximum) break
    if (Math.abs(next - rate) < 1e-12 * Math.max(1, Math.abs(next))) return Math.abs(calculate(next)) < 1e-6 ? next : formulaError('#NUM!')
    rate = next
  }
  const points = [minimum, -0.99, -0.9, -0.5, -0.1, 0, 0.01, guess, 0.1, 0.5, 1, 2, 10, 100, 1000, 1e5, maximum]
    .filter(value => value >= minimum && value <= maximum).sort((a, b) => a - b)
  let low = points[0]!, lowValue = calculate(low)
  for (const high of points.slice(1)) {
    const highValue = calculate(high)
    if (Number.isFinite(highValue) && Math.abs(highValue) < 1e-9) return high
    if (Number.isFinite(lowValue) && Number.isFinite(highValue) && Math.sign(lowValue) !== Math.sign(highValue)) {
      let left = low, right = high
      for (let iteration = 0; iteration < 200; iteration++) {
        const middle = left + (right - left) / 2, value = calculate(middle)
        if (!Number.isFinite(value)) { left = middle; continue }
        if (Math.abs(value) < 1e-9 || right - left < 1e-12 * Math.max(1, Math.abs(middle))) return middle
        if (Math.sign(value) === Math.sign(lowValue)) { left = middle; lowValue = value } else right = middle
      }
    }
    low = high; lowValue = highValue
  }
  return formulaError('#NUM!')
}
function couponSeries(rate: number, count: number): { sum: number; weighted: number } {
  if (!rate) return { sum: count, weighted: count * (count - 1) / 2 }
  const log = Math.log1p(rate), sum = Math.expm1(-count * log) / Math.expm1(-log)
  const mean = Math.abs(count * log) < 1e-3 ? (count - 1) / 2 + (1 - count ** 2) * log / 12
    + (count ** 4 - 1) * log ** 3 / 720 + (1 - count ** 6) * log ** 5 / 30240
    : 1 / Math.expm1(log) - count / Math.expm1(count * log)
  return { sum, weighted: sum * mean }
}
function couponPrice(settlement: number, maturity: number, couponRate: number, yieldRate: number, redemption: number, frequency: number, basis: number, date1904: boolean): number {
  const period = financialCouponPeriod(settlement, maturity, frequency, basis, date1904), coupon = 100 * couponRate / frequency, fraction = period.remaining / period.days
  if (yieldRate <= -frequency) return NaN
  if (period.count === 1) return (redemption + coupon) / (1 + yieldRate / frequency * fraction) - coupon * period.accrued / period.days
  const periodic = yieldRate / frequency, log = Math.log1p(periodic)
  const value = redemption * Math.exp(-(period.count - 1 + fraction) * log) + coupon * Math.exp(-fraction * log) * couponSeries(periodic, period.count).sum
  return value - coupon * period.accrued / period.days
}
function oddFirstPriceSchedule(settlement: number, maturity: number, issue: number, first: number, rate: number, redemption: number,
  frequency: number, basis: number, date1904: boolean): (yieldRate: number) => number {
  const coupon = 100 * rate / frequency, period = financialCouponPeriod(settlement, first, frequency, basis, date1904), DFC = financialDays(issue, first, basis, date1904)
  const short = DFC < period.days, regular = financialCouponBounds(first, maturity, frequency, date1904), payments = -regular.index
  const firstFraction = short ? financialDays(settlement, first, basis, date1904) / period.days : period.count - 1
    + (basis === 2 || basis === 3 ? financialDays(settlement, period.next, basis, date1904) : period.days - period.accrued) / period.days
  const firstAmount = coupon * (short ? DFC / period.days : financialCouponFraction(issue, first, first, frequency, basis, date1904))
  const accrued = coupon * (short ? financialDays(issue, settlement, basis, date1904) / period.days : financialCouponFraction(issue, settlement, first, frequency, basis, date1904))
  return yieldRate => {
    if (yieldRate <= -frequency) return NaN
    const periodic = yieldRate / frequency, log = Math.log1p(periodic), discount = Math.exp(-firstFraction * log)
    const regularValue = coupon * Math.exp(-log) * couponSeries(periodic, payments).sum
    return discount * (firstAmount + regularValue + redemption * Math.exp(-payments * log)) - accrued
  }
}
export function evaluateFinancialFunctions(name: string, context: FormulaFunctionContext): FormulaFunctionResult {
  if (!names.has(name)) return undefined
  const date1904 = context.workbook.date1904
  if (name.startsWith('COUP')) {
    formulaArity(context, 3, 4)
    const period = financialCouponPeriod(financialDateArgument(context, 0), financialDateArgument(context, 1), financialFrequency(context, 2), financialBasis(context, 3), date1904)
    return name === 'COUPDAYBS' ? period.accrued : name === 'COUPDAYS' ? period.days : name === 'COUPDAYSNC' ? period.remaining
      : name === 'COUPNCD' ? period.next : name === 'COUPPCD' ? period.previous : period.count
  }
  if (name === 'EFFECT' || name === 'NOMINAL') {
    formulaArity(context, 2)
    const rate = positive(formulaNumber(context, 0)), periods = positive(formulaInteger(context, 1))
    return formulaFinite(name === 'EFFECT' ? Math.expm1(periods * Math.log1p(rate / periods)) : periods * Math.expm1(Math.log1p(rate) / periods))
  }
  if (name === 'PDURATION') {
    formulaArity(context, 3)
    return formulaFinite(Math.log(positive(formulaNumber(context, 2)) / positive(formulaNumber(context, 1))) / Math.log1p(positive(formulaNumber(context, 0))))
  }
  if (name === 'ISPMT') { formulaArity(context, 4); const rate = formulaNumber(context, 0), period = formulaNumber(context, 1), periods = formulaNumber(context, 2), present = formulaNumber(context, 3); return periods ? formulaFinite(present * rate * (period / periods - 1)) : formulaError('#DIV/0!') }
  if (name === 'CUMIPMT' || name === 'CUMPRINC') {
    formulaArity(context, 6)
    const rate = positive(formulaNumber(context, 0)), periods = positive(formulaInteger(context, 1)), present = positive(formulaNumber(context, 2)), start = formulaInteger(context, 3), end = formulaInteger(context, 4), type = formulaInteger(context, 5)
    if (start < 1 || end < start || end > periods || ![0, 1].includes(type)) failFormula('#NUM!')
    const payment = -present * rate / (-Math.expm1(-periods * Math.log1p(rate))) / (1 + rate * type)
    let total = 0
    if (end - start > 1_000_000) failFormula('#NUM!')
    for (let period = start; period <= end; period++) {
      const growth = Math.exp((period - 1) * Math.log1p(rate)), balance = present * growth + payment * (1 + rate * type) * Math.expm1((period - 1) * Math.log1p(rate)) / rate
      const interest = type && period === 1 ? 0 : -balance * rate / (1 + rate * type)
      total += name === 'CUMIPMT' ? interest : payment - interest
    }
    return formulaFinite(total)
  }
  if (name === 'MIRR') {
    formulaArity(context, 3)
    const values = numericCashFlow(context, 0), finance = formulaNumber(context, 1), reinvest = formulaNumber(context, 2)
    if (values.length < 2 || finance <= -1 || reinvest <= -1 || !values.some(value => value > 0) || !values.some(value => value < 0)) failFormula('#DIV/0!')
    let negative = 0, positive = 0
    values.forEach((value, period) => { if (value < 0) negative += value / (1 + finance) ** period; else positive += value * (1 + reinvest) ** (values.length - 1 - period) })
    return formulaFinite((-positive / negative) ** (1 / (values.length - 1)) - 1)
  }
  if (name === 'XIRR' || name === 'XNPV') {
    formulaArity(context, name === 'XIRR' ? 2 : 3, 3)
    const offset = name === 'XNPV' ? 1 : 0, values = context.matrix(offset), dates = context.matrix(offset + 1), size = values.rows * values.columns
    if (size !== dates.rows * dates.columns || size < 1 || size > 1_000_000) failFormula('#NUM!')
    const cash: number[] = [], times: number[] = [], first = Math.trunc(context.number(dates.at(0, 0)))
    financialDate(first, date1904)
    for (let index = 0; index < size; index++) {
      cash.push(context.number(values.at(Math.floor(index / values.columns), index % values.columns)))
      const date = Math.trunc(context.number(dates.at(Math.floor(index / dates.columns), index % dates.columns))); financialDate(date, date1904)
      if (date < first) failFormula('#NUM!')
      times.push((date - first) / 365)
    }
    const npv = (rate: number) => rate <= -1 ? NaN : cash.reduce((sum, value, index) => sum + value * Math.exp(-times[index]! * Math.log1p(rate)), 0)
    if (name === 'XNPV') { const rate = formulaNumber(context, 0); if (rate <= -1) failFormula('#NUM!'); return formulaFinite(npv(rate)) }
    if (!cash.some(value => value > 0) || !cash.some(value => value < 0)) failFormula('#NUM!')
    const guess = formulaNumber(context, 2, 0.1)
    if (guess <= -1) failFormula('#NUM!')
    return findRoot(npv, guess)
  }
  if (name === 'VDB') {
    formulaArity(context, 5, 7)
    const cost = nonnegative(formulaNumber(context, 0)), salvage = nonnegative(formulaNumber(context, 1)), life = positive(formulaNumber(context, 2)), start = nonnegative(formulaNumber(context, 3)), end = nonnegative(formulaNumber(context, 4)), factor = positive(formulaNumber(context, 5, 2)), noSwitch = context.truth(context.scalar(6, false))
    if (salvage > cost || end < start || end > life || end > 1_000_000) failFormula('#NUM!')
    let book = cost, total = 0, straight = false
    for (let period = 0; period < Math.ceil(end); period++) {
      const remaining = Math.max(0, book - salvage), declining = Math.min(remaining, book * factor / life), linear = remaining / (life - period)
      if (!noSwitch && linear > declining) straight = true
      const annual = straight ? linear : declining, length = Math.min(1, life - period)
      const overlap = Math.max(0, Math.min(end, period + length) - Math.max(start, period))
      total += annual * overlap; book -= annual * length
    }
    return formulaFinite(total)
  }
  if (name === 'AMORDEGRC' || name === 'AMORLINC') {
    formulaArity(context, 6, 7)
    const cost = nonnegative(formulaNumber(context, 0)), purchase = financialDateArgument(context, 1), first = financialDateArgument(context, 2), salvage = nonnegative(formulaNumber(context, 3)), period = nonnegative(formulaInteger(context, 4)), rate = positive(formulaNumber(context, 5)), basis = financialBasis(context, 6)
    if (purchase > first || salvage > cost || basis === 2) failFormula('#NUM!')
    const fraction = financialFirstDepreciationFraction(purchase, first, basis, date1904)
    if (name === 'AMORLINC') {
      const firstAmount = Math.min(cost - salvage, cost * rate * fraction)
      return formulaFinite(period === 0 ? firstAmount : Math.max(0, Math.min(cost * rate, cost - salvage - firstAmount - (period - 1) * cost * rate)))
    }
    if (1 / rate <= 2) failFormula('#NUM!')
    const life = Math.ceil(1 / rate)
    if (period > life || cost === salvage) return 0
    const depreciationRate = rate * (life <= 4 ? 1.5 : life <= 6 ? 2 : 2.5), prorated = fraction * depreciationRate * cost
    const firstAmount = round(Math.min(cost - salvage, prorated === 0 ? cost * depreciationRate : prorated)), lastPeriods = prorated === 0 ? life : life + 1
    if (period === 0) return firstAmount
    let book = cost - firstAmount, currentRate = depreciationRate, amount = 0
    for (let counted = 2; counted <= period + 1; counted++) {
      if (period > 1_000_000 && counted < lastPeriods - 3 && currentRate > 0 && currentRate < 1 && book > salvage) {
        let skip = Math.floor(Math.min(period + 1, lastPeriods - 3)) - counted
        if (salvage > 0) skip = Math.min(skip, Math.floor(Math.log(salvage / book) / Math.log1p(-currentRate)) - 1)
        if (skip > 0) { book *= Math.exp(skip * Math.log1p(-currentRate)); counted += skip }
      }
      const penultimate = Math.abs(lastPeriods - counted - 2) < 1e-4
      amount = book < salvage ? 0 : penultimate ? book / 2 : book * currentRate
      if (penultimate) currentRate = 1
      book -= amount
      if (amount === 0 && book <= salvage) return 0
    }
    return round(amount)
  }
  if (name === 'ACCRINT' || name === 'ACCRINTM') {
    formulaArity(context, name === 'ACCRINT' ? 6 : 3, name === 'ACCRINT' ? 8 : 5)
    const issue = financialDateArgument(context, 0), settlement = financialDateArgument(context, name === 'ACCRINT' ? 2 : 1), rate = positive(formulaNumber(context, name === 'ACCRINT' ? 3 : 2)), par = positive(formulaNumber(context, name === 'ACCRINT' ? 4 : 3, 1000)), basis = financialBasis(context, name === 'ACCRINT' ? 6 : 4)
    if (issue >= settlement || !date1904 && issue === 0) failFormula('#NUM!')
    if (name === 'ACCRINTM') return formulaFinite(par * rate * financialYearFraction(issue, settlement, basis, date1904))
    const first = financialDateArgument(context, 1), frequency = financialFrequency(context, 5), method = context.truth(context.scalar(7, true))
    return formulaFinite(par * rate / frequency * financialAccruedCouponFraction(issue, first, settlement, frequency, basis, date1904, method))
  }
  if (name === 'TBILLPRICE' || name === 'TBILLYIELD' || name === 'TBILLEQ') {
    formulaArity(context, 3)
    const settlement = financialDateArgument(context, 0), maturity = financialDateArgument(context, 1), value = positive(formulaNumber(context, 2)), days = maturity - settlement
    const year = financialDate(settlement, date1904).year, yearDays = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0) ? 366 : 365
    if (days <= 0 || days > yearDays) failFormula('#NUM!')
    if (name === 'TBILLPRICE') return formulaFinite(positive(100 * (1 - value * days / 360)))
    if (name === 'TBILLYIELD') return formulaFinite((100 - value) / value * 360 / days)
    const price = 100 * (1 - value * days / 360)
    if (price <= 0) failFormula('#NUM!')
    if (days <= 182) return formulaFinite(365 * value / (360 - value * days))
    const fraction = days / (!date1904 && settlement === 0 ? yearDays : 365)
    return formulaFinite((-fraction + Math.sqrt(fraction * fraction - (2 * fraction - 1) * (1 - 100 / price))) / (fraction - 0.5))
  }
  if (['DISC', 'INTRATE', 'PRICEDISC', 'RECEIVED', 'YIELDDISC'].includes(name)) {
    formulaArity(context, 4, 5)
    const settlement = financialDateArgument(context, 0), maturity = financialDateArgument(context, 1), first = positive(formulaNumber(context, 2)), second = positive(formulaNumber(context, 3)), fraction = financialYearFraction(settlement, maturity, financialBasis(context, 4), date1904)
    if (settlement >= maturity) failFormula('#NUM!')
    if (name === 'DISC') return formulaFinite((second - first) / second / fraction)
    if (name === 'INTRATE' || name === 'YIELDDISC') return formulaFinite((second - first) / first / fraction)
    if (name === 'PRICEDISC') return formulaFinite(second * (1 - first * fraction))
    if (second * fraction >= 1) failFormula('#NUM!')
    return formulaFinite(first / (1 - second * fraction))
  }
  if (name === 'PRICEMAT' || name === 'YIELDMAT') {
    formulaArity(context, 5, 6)
    const settlement = financialDateArgument(context, 0), maturity = financialDateArgument(context, 1), issue = financialDateArgument(context, 2), rate = nonnegative(formulaNumber(context, 3)), input = nonnegative(formulaNumber(context, 4)), basis = financialBasis(context, 5)
    if (issue > settlement || settlement >= maturity) failFormula('#NUM!')
    const accrued = 100 * rate * financialYearFraction(issue, settlement, basis, date1904), interest = 100 * rate * financialYearFraction(issue, maturity, basis, date1904), fraction = financialYearFraction(settlement, maturity, basis, date1904)
    return formulaFinite(name === 'PRICEMAT' ? (100 + interest) / (1 + input * fraction) - accrued : ((100 + interest) / (positive(input) + accrued) - 1) / fraction)
  }
  if (['PRICE', 'YIELD', 'DURATION', 'MDURATION'].includes(name)) {
    const duration = name === 'DURATION' || name === 'MDURATION'
    formulaArity(context, duration ? 5 : 6, duration ? 6 : 7)
    const settlement = financialDateArgument(context, 0), maturity = financialDateArgument(context, 1), rate = nonnegative(formulaNumber(context, 2)), input = nonnegative(formulaNumber(context, 3)), redemption = duration ? 100 : positive(formulaNumber(context, 4)), frequency = financialFrequency(context, duration ? 4 : 5), basis = financialBasis(context, duration ? 5 : 6)
    const period = financialCouponPeriod(settlement, maturity, frequency, basis, date1904)
    if (name === 'PRICE') return formulaFinite(couponPrice(settlement, maturity, rate, input, redemption, frequency, basis, date1904))
    if (name === 'YIELD') { positive(input); return findRoot(yieldRate => couponPrice(settlement, maturity, rate, yieldRate, redemption, frequency, basis, date1904) - input, 0.1, -frequency + 1e-9) }
    const fraction = period.remaining / period.days, base = 1 + input / frequency, coupon = 100 * rate / frequency
    const series = couponSeries(input / frequency, period.count), discount = Math.exp(-fraction * Math.log1p(input / frequency))
    const principal = 100 / base ** (period.count - 1 + fraction)
    const value = coupon * discount * series.sum + principal, weighted = coupon * discount * (fraction * series.sum + series.weighted) + (period.count - 1 + fraction) * principal
    const macaulay = weighted / value / frequency
    return formulaFinite(name === 'MDURATION' ? macaulay / base : macaulay)
  }
  if (name === 'ODDFPRICE' || name === 'ODDFYIELD') {
    formulaArity(context, 8, 9)
    const settlement = financialDateArgument(context, 0), maturity = financialDateArgument(context, 1), issue = financialDateArgument(context, 2), first = financialDateArgument(context, 3), rate = nonnegative(formulaNumber(context, 4)), input = nonnegative(formulaNumber(context, 5)), redemption = positive(formulaNumber(context, 6)), frequency = financialFrequency(context, 7), basis = financialBasis(context, 8)
    if (issue >= settlement || settlement >= first || !financialCouponScheduleAligned(first, maturity, frequency, date1904)
      || financialCouponBounds(issue, maturity, frequency, date1904).previous < 0) failFormula('#NUM!')
    const price = oddFirstPriceSchedule(settlement, maturity, issue, first, rate, redemption, frequency, basis, date1904)
    return name === 'ODDFPRICE' ? formulaFinite(price(input)) : findRoot(yieldRate => price(yieldRate) - positive(input), 0.1, -frequency + 1e-9)
  }
  formulaArity(context, 7, 8)
  const settlement = financialDateArgument(context, 0), maturity = financialDateArgument(context, 1), lastInterest = financialDateArgument(context, 2), rate = nonnegative(formulaNumber(context, 3)), input = nonnegative(formulaNumber(context, 4)), redemption = positive(formulaNumber(context, 5)), frequency = financialFrequency(context, 6), basis = financialBasis(context, 7)
  if (lastInterest > settlement || settlement >= maturity) failFormula('#NUM!')
  const coupon = 100 * rate / frequency, anchor = financialAddMonths(lastInterest, 12 / frequency, date1904, lastInterest)
  const accrued = financialCouponFraction(lastInterest, settlement, anchor, frequency, basis, date1904), total = financialCouponFraction(lastInterest, maturity, anchor, frequency, basis, date1904), remaining = financialCouponFraction(settlement, maturity, anchor, frequency, basis, date1904)
  return formulaFinite(name === 'ODDLPRICE' ? (redemption + coupon * total) / (1 + input / frequency * remaining) - coupon * accrued
    : ((redemption + coupon * total) / (positive(input) + coupon * accrued) - 1) * frequency / remaining)
}
