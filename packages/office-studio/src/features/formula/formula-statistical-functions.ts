import { formulaArray, MAX_FORMULA_ARRAY_CELLS } from './formula-array-runtime.ts'
import { formulaError, isFormulaError, type FormulaValue } from './formula-types.ts'
import { failFormula, formulaArity, formulaFinite, formulaInteger, formulaNumber, formulaNumericArguments,
  formulaNumericValues, formulaMatches, type FormulaFunctionContext, type FormulaFunctionResult } from './formula-function-context.ts'
import { evaluateRegressionFunctions } from './formula-regression.ts'
import { formulaCenteredMoments, formulaPairedMoments, formulaSortedNumbers } from './formula-numeric-functions.ts'
import { formulaBetaCDF, formulaBetaPDF, formulaGamma, formulaGammaPQ, formulaInverseCDF, formulaLogChoose,
  formulaLogGamma, formulaNormalCDF, formulaNormalInverse, formulaNormalPDF, formulaStudentCDF, formulaStudentInverse } from './formula-special-math.ts'

export const FORMULA_STATISTICAL_ALIASES: Readonly<Record<string, string>> = {
  BETADIST: 'BETA.DIST', BETAINV: 'BETA.INV', BINOMDIST: 'BINOM.DIST', CHIDIST: 'CHISQ.DIST.RT', CHIINV: 'CHISQ.INV.RT', CHITEST: 'CHISQ.TEST',
  CONFIDENCE: 'CONFIDENCE.NORM', COVAR: 'COVARIANCE.P', CRITBINOM: 'BINOM.INV', EXPONDIST: 'EXPON.DIST', FDIST: 'F.DIST.RT', FINV: 'F.INV.RT', FTEST: 'F.TEST',
  GAMMADIST: 'GAMMA.DIST', GAMMAINV: 'GAMMA.INV', HYPGEOMDIST: 'HYPGEOM.DIST', LOGNORMDIST: 'LOGNORM.DIST', LOGINV: 'LOGNORM.INV', MODE: 'MODE.SNGL',
  NEGBINOMDIST: 'NEGBINOM.DIST', NORMDIST: 'NORM.DIST', NORMINV: 'NORM.INV', NORMSDIST: 'NORM.S.DIST', NORMSINV: 'NORM.S.INV',
  PERCENTILE: 'PERCENTILE.INC', PERCENTRANK: 'PERCENTRANK.INC', POISSON: 'POISSON.DIST', QUARTILE: 'QUARTILE.INC', RANK: 'RANK.EQ',
  STDEV: 'STDEV.S', STDEVP: 'STDEV.P', TINV: 'T.INV.2T', TTEST: 'T.TEST', VAR: 'VAR.S', VARP: 'VAR.P', WEIBULL: 'WEIBULL.DIST', ZTEST: 'Z.TEST',
}
const mean = (values: number[]) => values.reduce((sum, value) => sum + value, 0) / values.length
const deviation = (values: number[]) => { const average = mean(values); return values.reduce((sum, value) => sum + (value - average) ** 2, 0) }
const variance = (values: number[], sample = true) => deviation(values) / (values.length - Number(sample))
const requireProbability = (value: number, endpoints = true) => { if (endpoints ? value < 0 || value > 1 : value <= 0 || value >= 1) failFormula('#NUM!'); return value }
const requirePositive = (value: number) => { if (!(value > 0)) failFormula('#NUM!'); return value }
const requireNonnegative = (value: number) => { if (value < 0) failFormula('#NUM!'); return value }
const percent = (values: number[], k: number, exclusive: boolean, context: FormulaFunctionContext): number => {
  values = formulaSortedNumbers(context, values)
  if (!values.length) failFormula('#NUM!')
  const rank = exclusive ? k * (values.length + 1) - 1 : k * (values.length - 1)
  if (k < 0 || k > 1 || rank < 0 || rank > values.length - 1) failFormula('#NUM!')
  const lower = Math.floor(rank), fraction = rank - lower
  return values[lower]! + (fraction ? fraction * (values[lower + 1]! - values[lower]!) : 0)
}
function pairedValues(context: FormulaFunctionContext, first = 0, second = 1): [number[], number[]] {
  const a = context.matrix(first), b = context.matrix(second), size = a.rows * a.columns
  if (size !== b.rows * b.columns) failFormula('#N/A')
  if (size > MAX_FORMULA_ARRAY_CELLS) failFormula('#NUM!')
  const x: number[] = [], y: number[] = []
  for (let index = 0; index < size; index++) {
    const left = a.at(Math.floor(index / a.columns), index % a.columns), right = b.at(Math.floor(index / b.columns), index % b.columns)
    if (isFormulaError(left)) failFormula(left.code)
    if (isFormulaError(right)) failFormula(right.code)
    if (typeof left === 'number' && typeof right === 'number') { x.push(context.number(left)); y.push(context.number(right)) }
  }
  return [x, y]
}
const binomialPDF = (x: number, n: number, p: number): number => p === 0 ? Number(x === 0) : p === 1 ? Number(x === n)
  : Math.exp(formulaLogChoose(n, x) + x * Math.log(p) + (n - x) * Math.log1p(-p))
const binomialCDF = (x: number, n: number, p: number): number => x < 0 ? 0 : x >= n ? 1 : p === 0 ? 1 : p === 1 ? 0 : formulaBetaCDF(1 - p, n - x, x + 1)
const fCDF = (x: number, first: number, second: number): number => formulaBetaCDF(first * x / (first * x + second), first / 2, second / 2)
const fSurvival = (x: number, first: number, second: number): number => formulaBetaCDF(second / (second + first * x), second / 2, first / 2)

export function evaluateStatisticalFunctions(originalName: string, context: FormulaFunctionContext): FormulaFunctionResult {
  const name = FORMULA_STATISTICAL_ALIASES[originalName] ?? originalName, regression = evaluateRegressionFunctions(name, context)
  if (regression !== undefined) return regression
  if (name === 'AVERAGE.WEIGHTED') {
    formulaArity(context, 2, 254)
    if (context.count % 2) failFormula('#N/A')
    let total = 0, weights = 0, negative = false
    for (let index = 0; index < context.count; index += 2) {
      const value = context.matrix(index), weight = context.matrix(index + 1)
      if (value.rows !== weight.rows || value.columns !== weight.columns) failFormula('#VALUE!')
      if (value.rows * value.columns > MAX_FORMULA_ARRAY_CELLS) failFormula('#NUM!')
      for (let row = 0; row < value.rows; row++) for (let column = 0; column < value.columns; column++) {
        const v = value.at(row, column), w = weight.at(row, column)
        if (isFormulaError(v)) failFormula(v.code)
        if (isFormulaError(w)) failFormula(w.code)
        if (typeof v !== 'number' || typeof w !== 'number') continue
        negative ||= w < 0; weights += w; total += v * w
      }
    }
    if (negative) failFormula('#NUM!')
    return weights ? formulaFinite(total / weights) : formulaError('#DIV/0!')
  }
  if (['AVERAGEA', 'MAXA', 'MINA', 'VARA', 'VARPA', 'STDEVA', 'STDEVPA', 'VAR.S', 'VAR.P', 'STDEV.S', 'STDEV.P', 'KURT', 'SKEW', 'SKEW.P', 'TRIMMEAN', 'MODE.MULT', 'MODE.SNGL', 'MEDIAN', 'AVEDEV', 'DEVSQ', 'GEOMEAN', 'HARMEAN'].includes(name)) {
    formulaArity(context, 1, name === 'TRIMMEAN' ? 2 : 255)
    const includeLogical = ['AVERAGEA', 'MAXA', 'MINA', 'VARA', 'VARPA', 'STDEVA', 'STDEVPA'].includes(name)
    const values = name === 'TRIMMEAN' ? formulaNumericValues(context, 0) : formulaNumericArguments(context, 0, includeLogical)
    if (!values.length) return name === 'MAXA' || name === 'MINA' || name === 'DEVSQ' ? 0 : formulaError('#DIV/0!')
    const moments = formulaCenteredMoments(context, values), average = moments[2]!, devsq = moments[5]!
    if (name === 'AVERAGEA') return formulaFinite(average)
    if (name === 'MAXA' || name === 'MINA') return moments[name === 'MAXA' ? 4 : 3]!
    if (name === 'DEVSQ') return formulaFinite(devsq)
    if (name === 'AVEDEV') return formulaFinite(values.reduce((sum, value) => sum + Math.abs(value - average), 0) / values.length)
    if (name === 'GEOMEAN' || name === 'HARMEAN') {
      if (values.some(value => value <= 0)) failFormula('#NUM!')
      return formulaFinite(name === 'GEOMEAN' ? Math.exp(values.reduce((sum, value) => sum + Math.log(value), 0) / values.length) : values.length / values.reduce((sum, value) => sum + 1 / value, 0))
    }
    if (name === 'MODE.MULT' || name === 'MODE.SNGL') {
      const frequencies = new Map<number, number>()
      values.forEach(value => frequencies.set(value, (frequencies.get(value) ?? 0) + 1))
      let maximum = 0
      for (const frequency of frequencies.values()) maximum = Math.max(maximum, frequency)
      if (maximum < 2) failFormula('#N/A')
      const modes = [...frequencies].filter(([, count]) => count === maximum).map(([value]) => value)
      return name === 'MODE.SNGL' ? modes.reduce((minimum, value) => Math.min(minimum, value), modes[0]!) : formulaArray(modes.length, 1, modes)
    }
    if (name === 'MEDIAN') return percent(values, 0.5, false, context)
    if (name === 'TRIMMEAN') {
      formulaArity(context, 2)
      const fraction = requireProbability(formulaNumber(context, 1))
      if (fraction === 1) failFormula('#NUM!')
      const sorted = formulaSortedNumbers(context, values)
      const removed = Math.floor(values.length * fraction / 2)
      return formulaFinite(mean(sorted.slice(removed, values.length - removed)))
    }
    if (name === 'KURT' || name === 'SKEW' || name === 'SKEW.P') {
      const n = values.length, sample = name !== 'SKEW.P'
      if (n < (name === 'KURT' ? 4 : sample ? 3 : 1)) failFormula('#DIV/0!')
      const standardDeviation = Math.sqrt(devsq / (n - Number(sample)))
      if (!standardDeviation) failFormula('#DIV/0!')
      if (name === 'KURT') return formulaFinite(n * (n + 1) * (moments[7]! / standardDeviation ** 4)
        / ((n - 1) * (n - 2) * (n - 3)) - 3 * (n - 1) ** 2 / ((n - 2) * (n - 3)))
      const cubic = moments[6]! / standardDeviation ** 3
      return formulaFinite(sample ? n * cubic / ((n - 1) * (n - 2)) : cubic / n)
    }
    const population = ['VARPA', 'STDEVPA', 'VAR.P', 'STDEV.P'].includes(name)
    if (!population && values.length < 2) failFormula('#DIV/0!')
    const result = devsq / (values.length - Number(!population))
    return formulaFinite(name.startsWith('STDEV') ? Math.sqrt(result) : result)
  }
  if (name === 'MAXIFS' || name === 'MINIFS') {
    formulaArity(context, 3, 255)
    if (context.count % 2 !== 1) failFormula('#N/A')
    const values = context.matrix(0), conditions: Array<{ matrix: ReturnType<FormulaFunctionContext['matrix']>; criterion: FormulaValue }> = []
    if (values.rows * values.columns > MAX_FORMULA_ARRAY_CELLS) failFormula('#NUM!')
    for (let index = 1; index < context.count; index += 2) {
      const matrix = context.matrix(index)
      if (matrix.rows !== values.rows || matrix.columns !== values.columns) failFormula('#VALUE!')
      conditions.push({ matrix, criterion: context.scalar(index + 1) })
    }
    let result: number | undefined
    for (let row = 0; row < values.rows; row++) for (let column = 0; column < values.columns; column++) {
      if (!conditions.every(condition => formulaMatches(condition.matrix.at(row, column), condition.criterion))) continue
      const value = values.at(row, column)
      if (isFormulaError(value)) failFormula(value.code)
      if (typeof value === 'number') result = result === undefined ? value : name === 'MAXIFS' ? Math.max(result, value) : Math.min(result, value)
    }
    return result ?? 0
  }
  if (['CORREL', 'PEARSON', 'COVARIANCE.P', 'COVARIANCE.S', 'RSQ', 'SLOPE', 'INTERCEPT', 'STEYX', 'FORECAST', 'FORECAST.LINEAR'].includes(name)) {
    formulaArity(context, name.startsWith('FORECAST') ? 3 : 2)
    const offset = name.startsWith('FORECAST') ? 1 : 0, [y, x] = pairedValues(context, offset, offset + 1), n = x.length
    if (n < (name === 'COVARIANCE.S' ? 2 : name === 'STEYX' ? 3 : 1)) failFormula('#DIV/0!')
    const [, xMean, yMean, xx, yy, xy] = Array.from(formulaPairedMoments(context, x, y)) as [number, number, number, number, number, number]
    if (name === 'COVARIANCE.P' || name === 'COVARIANCE.S') return formulaFinite(xy / (n - Number(name.endsWith('.S'))))
    if (!xx || ['CORREL', 'PEARSON', 'RSQ'].includes(name) && !yy) failFormula('#DIV/0!')
    if (name === 'CORREL' || name === 'PEARSON') return formulaFinite(xy / Math.sqrt(xx * yy))
    if (name === 'RSQ') return formulaFinite(xy * xy / (xx * yy))
    if (name === 'SLOPE') return formulaFinite(xy / xx)
    if (name === 'INTERCEPT') return formulaFinite(yMean - xy / xx * xMean)
    if (name === 'STEYX') return formulaFinite(Math.sqrt(Math.max(0, yy - xy * xy / xx) / (n - 2)))
    return formulaFinite(yMean + xy / xx * (formulaNumber(context, 0) - xMean))
  }
  if (name === 'STANDARDIZE') { formulaArity(context, 3); return formulaFinite((formulaNumber(context, 0) - formulaNumber(context, 1)) / requirePositive(formulaNumber(context, 2))) }
  if (name === 'FISHER' || name === 'FISHERINV' || name === 'PHI' || name === 'GAUSS' || name === 'GAMMA' || name === 'GAMMALN' || name === 'GAMMALN.PRECISE') {
    formulaArity(context, 1)
    const x = formulaNumber(context, 0)
    if (name === 'FISHER') { if (Math.abs(x) >= 1) failFormula('#NUM!'); return formulaFinite(Math.atanh(x)) }
    if (name === 'FISHERINV') return Math.tanh(x)
    if (name === 'PHI') return formulaNormalPDF(x)
    if (name === 'GAUSS') return formulaNormalCDF(x) - 0.5
    return formulaFinite(name === 'GAMMA' ? formulaGamma(x) : formulaLogGamma(requirePositive(x)))
  }
  if (name === 'PERMUT' || name === 'PERMUTATIONA') {
    formulaArity(context, 2)
    const n = formulaInteger(context, 0), k = formulaInteger(context, 1)
    if (n < 0 || k < 0 || name === 'PERMUT' && k > n) failFormula('#NUM!')
    if (name === 'PERMUTATIONA') return formulaFinite(n ** k)
    let result = 1
    for (let factor = 0; factor < k && Number.isFinite(result); factor++) result *= n - factor
    return formulaFinite(result)
  }
  if (name === 'PERCENTILE.INC' || name === 'PERCENTILE.EXC' || name === 'QUARTILE.INC' || name === 'QUARTILE.EXC') {
    formulaArity(context, 2)
    const values = formulaNumericValues(context, 0), percentile = name.startsWith('QUARTILE') ? formulaInteger(context, 1) / 4 : formulaNumber(context, 1)
    return formulaFinite(percent(values, percentile, name.endsWith('.EXC'), context))
  }
  if (name === 'PERCENTRANK.INC' || name === 'PERCENTRANK.EXC') {
    formulaArity(context, 2, 3)
    const values = formulaNumericValues(context, 0).sort((a, b) => a - b), x = formulaNumber(context, 1), digits = formulaInteger(context, 2, 3)
    if (!values.length || digits < 1) failFormula('#NUM!')
    if (x < values[0]! || x > values.at(-1)!) failFormula('#N/A')
    let index = values.findIndex(value => value >= x), fraction = 0
    if (values[index] !== x && index > 0) { fraction = (x - values[index - 1]!) / (values[index]! - values[index - 1]!); index-- }
    const percentile = name.endsWith('.EXC') ? (index + fraction + 1) / (values.length + 1) : values.length === 1 ? 0 : (index + fraction) / (values.length - 1)
    const multiplier = 10 ** Math.min(digits, 15)
    return Math.floor(percentile * multiplier) / multiplier
  }
  if (name === 'RANK.AVG' || name === 'RANK.EQ') {
    formulaArity(context, 2, 3)
    const x = formulaNumber(context, 0), values = formulaNumericValues(context, 1), ascending = formulaNumber(context, 2, 0) !== 0
    if (!values.includes(x)) failFormula('#N/A')
    const ahead = values.filter(value => ascending ? value < x : value > x).length, ties = values.filter(value => value === x).length
    return 1 + ahead + (name === 'RANK.AVG' ? (ties - 1) / 2 : 0)
  }
  if (name === 'FREQUENCY') {
    formulaArity(context, 2)
    const data = formulaNumericValues(context, 0), bins = formulaNumericValues(context, 1), sorted = bins.map((value, index) => ({ value, index })).sort((a, b) => a.value - b.value), counts = Array<number>(bins.length + 1).fill(0)
    for (const value of data) {
      const index = sorted.findIndex(bin => value <= bin.value)
      counts[index < 0 ? bins.length : sorted[index]!.index] = counts[index < 0 ? bins.length : sorted[index]!.index]! + 1
    }
    return formulaArray(counts.length, 1, counts)
  }
  if (name === 'PROB') {
    formulaArity(context, 3, 4)
    const [values, probabilities] = pairedValues(context), low = formulaNumber(context, 2), high = formulaNumber(context, 3, low)
    if (probabilities.some(value => value <= 0 || value > 1) || Math.abs(probabilities.reduce((sum, value) => sum + value, 0) - 1) > 1e-7) failFormula('#NUM!')
    return probabilities.reduce((sum, value, index) => sum + (values[index]! >= low && values[index]! <= high ? value : 0), 0)
  }
  if (name === 'NORM.DIST' || name === 'NORM.S.DIST' || name === 'NORM.INV' || name === 'NORM.S.INV' || name === 'LOGNORM.DIST' || name === 'LOGNORM.INV') {
    const standard = name.startsWith('NORM.S'), inverse = name.endsWith('INV'), legacy = originalName === 'NORMSDIST' || originalName === 'LOGNORMDIST'
    formulaArity(context, standard ? inverse || legacy ? 1 : 2 : inverse || legacy ? 3 : 4)
    const x = formulaNumber(context, 0), location = standard ? 0 : formulaNumber(context, 1), scale = standard ? 1 : requirePositive(formulaNumber(context, 2)), logarithmic = name.startsWith('LOGNORM')
    if (inverse) return formulaFinite(logarithmic ? Math.exp(location + scale * formulaNormalInverse(requireProbability(x, false))) : location + scale * formulaNormalInverse(requireProbability(x, false)))
    if (logarithmic && x <= 0) failFormula('#NUM!')
    const z = ((logarithmic ? Math.log(x) : x) - location) / scale, cumulative = legacy || context.truth(context.scalar(standard ? 1 : 3))
    return formulaFinite(cumulative ? formulaNormalCDF(z) : formulaNormalPDF(z) / scale / (logarithmic ? x : 1))
  }
  if (name === 'BETA.DIST' || name === 'BETA.INV') {
    const inverse = name.endsWith('INV'), legacy = originalName === 'BETADIST', offset = inverse || legacy ? 3 : 4
    formulaArity(context, inverse || legacy ? 3 : 4, offset + 2)
    const x = formulaNumber(context, 0), a = requirePositive(formulaNumber(context, 1)), b = requirePositive(formulaNumber(context, 2)), low = formulaNumber(context, offset, 0), high = formulaNumber(context, offset + 1, 1)
    if (high <= low) failFormula('#NUM!')
    if (inverse) return formulaFinite(low + (high - low) * formulaInverseCDF(requireProbability(x), value => formulaBetaCDF(value, a, b), 0, 1))
    const transformed = requireProbability((x - low) / (high - low))
    return formulaFinite(legacy || context.truth(context.scalar(3)) ? formulaBetaCDF(transformed, a, b) : formulaBetaPDF(transformed, a, b) / (high - low))
  }
  if (name === 'GAMMA.DIST' || name === 'GAMMA.INV') {
    const inverse = name.endsWith('INV')
    formulaArity(context, inverse ? 3 : 4)
    const x = formulaNumber(context, 0), shape = requirePositive(formulaNumber(context, 1)), scale = requirePositive(formulaNumber(context, 2))
    if (inverse) return formulaFinite(scale * formulaInverseCDF(requireProbability(x, false), value => formulaGammaPQ(shape, value).p, 0, Math.max(1, shape)))
    requireNonnegative(x)
    return formulaFinite(context.truth(context.scalar(3)) ? formulaGammaPQ(shape, x / scale).p
      : x === 0 ? shape === 1 ? 1 / scale : shape > 1 ? 0 : Infinity : Math.exp((shape - 1) * Math.log(x / scale) - x / scale - formulaLogGamma(shape)) / scale)
  }
  if (name.startsWith('CHISQ.')) {
    if (name === 'CHISQ.TEST') {
      formulaArity(context, 2)
      const actual = context.matrix(0), expected = context.matrix(1)
      if (actual.rows !== expected.rows || actual.columns !== expected.columns) failFormula('#N/A')
      const degrees = actual.rows === 1 ? actual.columns - 1 : actual.columns === 1 ? actual.rows - 1 : (actual.rows - 1) * (actual.columns - 1)
      if (degrees < 1) failFormula('#N/A')
      let statistic = 0
      for (let row = 0; row < actual.rows; row++) for (let column = 0; column < actual.columns; column++) {
        const a = context.number(actual.at(row, column)), e = context.number(expected.at(row, column))
        if (e === 0) failFormula('#DIV/0!')
        if (e < 0) failFormula('#NUM!')
        statistic += (a - e) ** 2 / e
      }
      return formulaFinite(formulaGammaPQ(degrees / 2, statistic / 2).q)
    }
    const inverse = name.includes('.INV'), right = name.endsWith('.RT')
    formulaArity(context, inverse || right ? 2 : 3)
    const x = formulaNumber(context, 0), degrees = requirePositive(formulaInteger(context, 1))
    if (inverse) return formulaFinite(2 * formulaInverseCDF(requireProbability(right ? 1 - x : x, false), value => formulaGammaPQ(degrees / 2, value).p, 0, degrees / 2))
    requireNonnegative(x)
    if (right) return formulaFinite(formulaGammaPQ(degrees / 2, x / 2).q)
    return formulaFinite(context.truth(context.scalar(2)) ? formulaGammaPQ(degrees / 2, x / 2).p : x === 0 ? degrees === 2 ? 0.5 : degrees > 2 ? 0 : Infinity
      : Math.exp((degrees / 2 - 1) * Math.log(x / 2) - x / 2 - formulaLogGamma(degrees / 2)) / 2)
  }
  if (name === 'EXPON.DIST' || name === 'WEIBULL.DIST') {
    formulaArity(context, name === 'EXPON.DIST' ? 3 : 4)
    const x = requireNonnegative(formulaNumber(context, 0)), alpha = requirePositive(formulaNumber(context, 1)), beta = name === 'WEIBULL.DIST' ? requirePositive(formulaNumber(context, 2)) : 1
    const cumulative = context.truth(context.scalar(name === 'WEIBULL.DIST' ? 3 : 2))
    if (name === 'EXPON.DIST') return cumulative ? -Math.expm1(-alpha * x) : alpha * Math.exp(-alpha * x)
    return formulaFinite(cumulative ? -Math.expm1(-((x / beta) ** alpha)) : alpha / beta * (x / beta) ** (alpha - 1) * Math.exp(-((x / beta) ** alpha)))
  }
  if (name === 'BINOM.DIST' || name === 'BINOM.DIST.RANGE' || name === 'BINOM.INV') {
    formulaArity(context, name === 'BINOM.INV' ? 3 : name === 'BINOM.DIST.RANGE' ? 3 : 4, 4)
    if (name === 'BINOM.INV') {
      const n = formulaInteger(context, 0), p = requireProbability(formulaNumber(context, 1)), alpha = requireProbability(formulaNumber(context, 2))
      if (n < 0) failFormula('#NUM!')
      let low = 0, high = n
      while (low < high) { const middle = Math.floor((low + high) / 2); if (binomialCDF(middle, n, p) < alpha) low = middle + 1; else high = middle }
      return low
    }
    const range = name.endsWith('RANGE'), n = formulaInteger(context, range ? 0 : 1), p = requireProbability(formulaNumber(context, range ? 1 : 2)), x = formulaInteger(context, range ? 2 : 0), high = range ? formulaInteger(context, 3, x) : x
    if (n < 0 || x < 0 || high < x || high > n) failFormula('#NUM!')
    if (range) return formulaFinite(binomialCDF(high, n, p) - binomialCDF(x - 1, n, p))
    return formulaFinite(context.truth(context.scalar(3)) ? binomialCDF(x, n, p) : binomialPDF(x, n, p))
  }
  if (name === 'NEGBINOM.DIST' || name === 'POISSON.DIST' || name === 'HYPGEOM.DIST') {
    const legacy = originalName === 'NEGBINOMDIST' || originalName === 'HYPGEOMDIST', poisson = name === 'POISSON.DIST', hyper = name === 'HYPGEOM.DIST'
    formulaArity(context, poisson ? 3 : hyper ? legacy ? 4 : 5 : legacy ? 3 : 4)
    const x = formulaInteger(context, 0)
    if (x < 0) failFormula('#NUM!')
    if (poisson) {
      const lambda = requireNonnegative(formulaNumber(context, 1)), cumulative = context.truth(context.scalar(2))
      return formulaFinite(cumulative ? formulaGammaPQ(x + 1, lambda).q : lambda === 0 ? Number(x === 0) : Math.exp(x * Math.log(lambda) - lambda - formulaLogGamma(x + 1)))
    }
    if (!hyper) {
      const successes = requirePositive(formulaInteger(context, 1)), p = requireProbability(formulaNumber(context, 2)), cumulative = !legacy && context.truth(context.scalar(3))
      return formulaFinite(cumulative ? formulaBetaCDF(p, successes, x + 1) : p === 1 ? Number(x === 0) : p === 0 ? 0 : Math.exp(formulaLogChoose(x + successes - 1, x) + successes * Math.log(p) + x * Math.log1p(-p)))
    }
    const sample = formulaInteger(context, 1), populationSuccesses = formulaInteger(context, 2), population = formulaInteger(context, 3)
    if (sample < 0 || sample > population || populationSuccesses < 0 || populationSuccesses > population || x > Math.min(sample, populationSuccesses) || x < Math.max(0, sample + populationSuccesses - population)) failFormula('#NUM!')
    const probability = (value: number) => Math.exp(formulaLogChoose(populationSuccesses, value) + formulaLogChoose(population - populationSuccesses, sample - value) - formulaLogChoose(population, sample))
    if (legacy || !context.truth(context.scalar(4))) return formulaFinite(probability(x))
    let total = 0
    for (let value = Math.max(0, sample + populationSuccesses - population); value <= x; value++) total += probability(value)
    return formulaFinite(total)
  }
  if (name === 'F.DIST' || name === 'F.DIST.RT' || name === 'F.INV' || name === 'F.INV.RT' || name === 'F.TEST') {
    if (name === 'F.TEST') {
      formulaArity(context, 2)
      const x = formulaNumericValues(context, 0), y = formulaNumericValues(context, 1)
      if (x.length < 2 || y.length < 2 || !variance(x) || !variance(y)) failFormula('#DIV/0!')
      const value = variance(x) / variance(y), p = fCDF(value, x.length - 1, y.length - 1)
      return formulaFinite(2 * Math.min(p, fSurvival(value, x.length - 1, y.length - 1)))
    }
    const inverse = name.includes('INV'), right = name.endsWith('RT')
    formulaArity(context, inverse || right ? 3 : 4)
    const x = formulaNumber(context, 0), first = requirePositive(formulaInteger(context, 1)), second = requirePositive(formulaInteger(context, 2))
    if (inverse) return formulaFinite(formulaInverseCDF(requireProbability(right ? 1 - x : x, false), value => fCDF(value, first, second)))
    requireNonnegative(x)
    if (right) return formulaFinite(fSurvival(x, first, second))
    return formulaFinite(context.truth(context.scalar(3)) ? fCDF(x, first, second) : x === 0 ? first === 2 ? 1 : first > 2 ? 0 : Infinity
      : Math.exp(first / 2 * Math.log(first / second) + (first / 2 - 1) * Math.log(x) - (first + second) / 2 * Math.log1p(first * x / second)
        - formulaLogGamma(first / 2) - formulaLogGamma(second / 2) + formulaLogGamma((first + second) / 2)))
  }
  if (name.startsWith('T.DIST') || name.startsWith('T.INV') || originalName === 'TDIST') {
    const inverse = name.startsWith('T.INV'), legacy = originalName === 'TDIST'
    formulaArity(context, inverse ? 2 : legacy || name === 'T.DIST' ? 3 : 2)
    const x = formulaNumber(context, 0), degrees = requirePositive(formulaInteger(context, 1))
    if (inverse) return formulaFinite(name === 'T.INV.2T' ? -formulaStudentInverse(requireProbability(x, false) / 2, degrees) : formulaStudentInverse(requireProbability(x, false), degrees))
    if (legacy) {
      const tails = formulaInteger(context, 2)
      if (x < 0 || tails !== 1 && tails !== 2) failFormula('#NUM!')
      return formulaFinite(formulaBetaCDF(degrees / (degrees + x * x), degrees / 2, 0.5) * tails / 2)
    }
    if (name === 'T.DIST.2T') { if (x < 0) failFormula('#NUM!'); return formulaBetaCDF(degrees / (degrees + x * x), degrees / 2, 0.5) }
    if (name === 'T.DIST.RT') return formulaFinite(1 - formulaStudentCDF(x, degrees))
    return formulaFinite(context.truth(context.scalar(2)) ? formulaStudentCDF(x, degrees) : Math.exp(formulaLogGamma((degrees + 1) / 2) - formulaLogGamma(degrees / 2))
      / Math.sqrt(degrees * Math.PI) * (1 + x * x / degrees) ** (-(degrees + 1) / 2))
  }
  if (name === 'T.TEST') {
    formulaArity(context, 4)
    const tails = formulaInteger(context, 2), type = formulaInteger(context, 3)
    if (tails !== 1 && tails !== 2 || ![1, 2, 3].includes(type)) failFormula('#NUM!')
    let statistic: number, degrees: number
    if (type === 1) {
      const [x, y] = pairedValues(context), differences = x.map((value, index) => value - y[index]!)
      if (x.length < 2 || !variance(differences)) failFormula('#DIV/0!')
      degrees = x.length - 1; statistic = Math.abs(mean(differences)) / Math.sqrt(variance(differences) / x.length)
    } else {
      const x = formulaNumericValues(context, 0), y = formulaNumericValues(context, 1)
      if (x.length < 2 || y.length < 2) failFormula('#DIV/0!')
      const xv = variance(x), yv = variance(y), a = xv / x.length, b = yv / y.length
      if (!a && !b) failFormula('#DIV/0!')
      degrees = type === 2 ? x.length + y.length - 2 : (a + b) ** 2 / (a * a / (x.length - 1) + b * b / (y.length - 1))
      statistic = Math.abs(mean(x) - mean(y)) / Math.sqrt(type === 2 ? ((x.length - 1) * xv + (y.length - 1) * yv) / degrees * (1 / x.length + 1 / y.length) : a + b)
    }
    return formulaFinite(formulaBetaCDF(degrees / (degrees + statistic * statistic), degrees / 2, 0.5) * tails / 2)
  }
  if (name === 'CONFIDENCE.NORM' || name === 'CONFIDENCE.T') {
    formulaArity(context, 3)
    const alpha = requireProbability(formulaNumber(context, 0), false), standardDeviation = requirePositive(formulaNumber(context, 1)), size = requirePositive(formulaInteger(context, 2))
    if (name === 'CONFIDENCE.T' && size < 2) failFormula('#DIV/0!')
    return formulaFinite((name === 'CONFIDENCE.T' ? -formulaStudentInverse(alpha / 2, size - 1) : -formulaNormalInverse(alpha / 2)) * standardDeviation / Math.sqrt(size))
  }
  if (name === 'MARGINOFERROR') {
    formulaArity(context, 2)
    const values = formulaNumericValues(context, 0), confidence = requireProbability(formulaNumber(context, 1), false)
    if (values.length < 2) failFormula('#DIV/0!')
    const standardDeviation = Math.sqrt(variance(values))
    if (!standardDeviation) failFormula('#NUM!')
    return formulaFinite(-formulaStudentInverse((1 - confidence) / 2, values.length - 1) * standardDeviation / Math.sqrt(values.length))
  }
  if (name === 'Z.TEST') {
    formulaArity(context, 2, 3)
    const values = formulaNumericValues(context, 0), value = formulaNumber(context, 1)
    if (!values.length || context.count < 3 && values.length < 2) failFormula('#DIV/0!')
    const sigma = context.count < 3 ? Math.sqrt(variance(values)) : requirePositive(formulaNumber(context, 2))
    if (!sigma) failFormula('#DIV/0!')
    return formulaNormalCDF((value - mean(values)) / (sigma / Math.sqrt(values.length)))
  }
  return undefined
}
