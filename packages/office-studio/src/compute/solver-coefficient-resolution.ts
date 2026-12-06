/** A finite difference cannot certify a coefficient when the author constant
 * absorbs the variable signal. Structural dependency proves which columns
 * require this check; unrelated variables are allowed an exact zero column.
 * Formula evaluation remains in the existing engine. */
export function solverCoefficientResolved(baseline: number, first: number, second: number, dependsOnVariable: boolean): boolean {
  if (!dependsOnVariable) return first === baseline && second === baseline
  const coefficient = first - baseline, next = second - first
  if (![baseline, first, second, coefficient, next].every(Number.isFinite)) return false
  // Even three zeros can be rounded (e.g. (1e20 + x) - 1e20).
  // Proven cancellations have no structural dependency and use the branch above.
  const uncertainty = Math.max(Math.abs(baseline), Math.abs(first), Math.abs(second)) * Number.EPSILON * 8
  return Math.abs(coefficient) > uncertainty && Math.abs(next) > uncertainty
}
