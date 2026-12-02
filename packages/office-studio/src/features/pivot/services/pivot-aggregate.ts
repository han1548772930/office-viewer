import type { CellScalar, PivotAggregation } from '../../../domain/model.ts'

export const PIVOT_AGGREGATION_CODES: Readonly<Record<PivotAggregation, number>> = {
  sum: 0, count: 1, countNums: 2, average: 3, min: 4, max: 5, product: 6, stdDev: 7, stdDevp: 8, var: 9, varp: 10,
}
/** Same stable accumulator and error contract as the retained Rust reducer.
 * The synchronous path serves bounded direct model operations. */
export function aggregatePivotValues(values: Iterable<CellScalar | undefined>, aggregation: PivotAggregation): CellScalar {
  let count = 0, numeric = 0, sum = 0, correction = 0, mean = 0, m2 = 0, min = 0, max = 0, product = 1
  for (const value of values) {
    if (value === null || value === undefined || value === '') continue
    count++
    if (typeof value !== 'number' || !Number.isFinite(value)) continue
    numeric++
    if (numeric === 1) { min = max = mean = product = value }
    else { min = Math.min(min, value); max = Math.max(max, value); product *= value
      const delta = value - mean; mean += delta / numeric; m2 += delta * (value - mean) }
    const next = sum + value
    correction += Math.abs(sum) >= Math.abs(value) ? (sum - next) + value : (value - next) + sum
    sum = next
  }
  if (aggregation === 'count') return count
  if (aggregation === 'countNums') return numeric
  if (!numeric || (aggregation === 'stdDev' || aggregation === 'var') && numeric < 2) return null
  let result: number
  switch (aggregation) {
    case 'min': result = min; break
    case 'max': result = max; break
    case 'product': result = product; break
    case 'stdDev': case 'stdDevp': case 'var': case 'varp': {
      const variance = Math.max(0, m2 / (numeric - Number(aggregation === 'stdDev' || aggregation === 'var')))
      result = aggregation === 'stdDev' || aggregation === 'stdDevp' ? Math.sqrt(variance) : variance
      break
    }
    case 'average': result = (sum + correction) / numeric; break
    default: result = sum + correction
  }
  return Number.isFinite(result) ? result : '#NUM!'
}
