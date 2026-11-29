/** Pure numeric kernels shared by distribution, financial and complex functions.
 * Definitions and continued fractions follow NIST DLMF 8.17 / 8.25.
 * Nonconvergence is explicit; callers map it to Excel's #NUM! value. */
const LANCZOS = [676.5203681218851, -1259.1392167224028, 771.3234287776531, -176.6150291621406,
  12.507343278686905, -0.13857109526572012, 9.984369578019572e-6, 1.5056327351493116e-7]
const EPSILON = 2e-15, TINY = 1e-300

export function formulaLogGamma(value: number): number {
  if (!Number.isFinite(value) || value <= 0 && value === Math.trunc(value)) return NaN
  if (value < 0.5) return Math.log(Math.PI) - Math.log(Math.abs(Math.sin(Math.PI * value))) - formulaLogGamma(1 - value)
  const z = value - 1
  let sum = 0.9999999999998099
  for (let index = 0; index < LANCZOS.length; index++) sum += LANCZOS[index]! / (z + index + 1)
  const t = z + 7.5
  return 0.9189385332046727 + (z + 0.5) * Math.log(t) - t + Math.log(sum)
}
export function formulaGamma(value: number): number {
  const sign = value < 0 && Math.sin(Math.PI * value) < 0 ? -1 : 1
  return sign * Math.exp(formulaLogGamma(value))
}
export function formulaGammaPQ(a: number, x: number): { p: number; q: number } {
  if (!(a > 0) || x < 0 || Number.isNaN(x)) return { p: NaN, q: NaN }
  if (x === 0) return { p: 0, q: 1 }
  if (x === Infinity) return { p: 1, q: 0 }
  const logFactor = a * Math.log(x) - x - formulaLogGamma(a)
  if (x < a + 1) {
    let term = 1 / a, sum = term
    for (let iteration = 1; iteration <= 100_000; iteration++) {
      term *= x / (a + iteration); sum += term
      if (Math.abs(term) <= Math.abs(sum) * EPSILON) { const p = Math.max(0, Math.min(1, Math.exp(logFactor) * sum)); return { p, q: 1 - p } }
    }
  } else {
    let b = x + 1 - a, c = 1 / TINY, d = 1 / Math.max(TINY, b), h = d
    for (let iteration = 1; iteration <= 100_000; iteration++) {
      const an = -iteration * (iteration - a)
      b += 2; d = an * d + b; if (Math.abs(d) < TINY) d = TINY
      c = b + an / c; if (Math.abs(c) < TINY) c = TINY
      d = 1 / d
      const factor = d * c; h *= factor
      if (Math.abs(factor - 1) <= EPSILON) { const q = Math.max(0, Math.min(1, Math.exp(logFactor) * h)); return { p: 1 - q, q } }
    }
  }
  return { p: NaN, q: NaN }
}
function betaFraction(a: number, b: number, x: number): number {
  const qab = a + b, qap = a + 1, qam = a - 1
  let c = 1, d = 1 - qab * x / qap
  if (Math.abs(d) < TINY) d = TINY
  d = 1 / d
  let result = d
  for (let iteration = 1; iteration <= 100_000; iteration++) {
    const twice = iteration * 2
    let coefficient = iteration * (b - iteration) * x / ((qam + twice) * (a + twice))
    d = 1 + coefficient * d; if (Math.abs(d) < TINY) d = TINY
    c = 1 + coefficient / c; if (Math.abs(c) < TINY) c = TINY
    d = 1 / d; result *= d * c
    coefficient = -(a + iteration) * (qab + iteration) * x / ((a + twice) * (qap + twice))
    d = 1 + coefficient * d; if (Math.abs(d) < TINY) d = TINY
    c = 1 + coefficient / c; if (Math.abs(c) < TINY) c = TINY
    d = 1 / d
    const factor = d * c; result *= factor
    if (Math.abs(factor - 1) <= EPSILON) return result
  }
  return NaN
}
export function formulaBetaCDF(x: number, a: number, b: number): number {
  if (!(a > 0) || !(b > 0) || x < 0 || x > 1) return NaN
  if (x === 0 || x === 1) return x
  const factor = Math.exp(formulaLogGamma(a + b) - formulaLogGamma(a) - formulaLogGamma(b) + a * Math.log(x) + b * Math.log1p(-x))
  return x < (a + 1) / (a + b + 2) ? factor * betaFraction(a, b, x) / a : 1 - factor * betaFraction(b, a, 1 - x) / b
}
export function formulaBetaPDF(x: number, a: number, b: number): number {
  if (!(a > 0) || !(b > 0) || x < 0 || x > 1) return NaN
  if (x === 0) return a === 1 ? b : a > 1 ? 0 : Infinity
  if (x === 1) return b === 1 ? a : b > 1 ? 0 : Infinity
  return Math.exp((a - 1) * Math.log(x) + (b - 1) * Math.log1p(-x) + formulaLogGamma(a + b) - formulaLogGamma(a) - formulaLogGamma(b))
}
export function formulaErf(value: number): number {
  if (value === 0) return value
  if (!Number.isFinite(value)) return Math.sign(value)
  if (Math.abs(value) < 1e-8) return value * 1.1283791670955126
  return Math.sign(value) * formulaGammaPQ(0.5, value * value).p
}
export function formulaErfc(value: number): number {
  if (value >= 0) return formulaGammaPQ(0.5, value * value).q
  return 2 - formulaGammaPQ(0.5, value * value).q
}
export function formulaNormalCDF(value: number): number { return value < 0 ? formulaErfc(-value / Math.SQRT2) / 2 : 1 - formulaErfc(value / Math.SQRT2) / 2 }
export function formulaNormalPDF(value: number): number { return Math.exp(-value * value / 2) / Math.sqrt(2 * Math.PI) }
export function formulaNormalInverse(p: number): number {
  if (p <= 0 || p >= 1) return NaN
  const a = [-39.69683028665376, 220.9460984245205, -275.9285104469687, 138.357751867269, -30.66479806614716, 2.506628277459239]
  const b = [-54.47609879822406, 161.5858368580409, -155.6989798598866, 66.80131188771972, -13.28068155288572]
  const c = [-0.007784894002430293, -0.3223964580411365, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783]
  const d = [0.007784695709041462, 0.3224671290700398, 2.445134137142996, 3.754408661907416]
  const polynomial = (coefficients: number[], x: number) => coefficients.reduce((result, coefficient) => result * x + coefficient, 0)
  let result: number
  if (p < 0.02425) { const q = Math.sqrt(-2 * Math.log(p)); result = polynomial(c, q) / (polynomial(d, q) * q + 1) }
  else if (p > 0.97575) { const q = Math.sqrt(-2 * Math.log1p(-p)); result = -polynomial(c, q) / (polynomial(d, q) * q + 1) }
  else { const q = p - 0.5, r = q * q; result = polynomial(a, r) * q / (polynomial(b, r) * r + 1) }
  for (let iteration = 0; iteration < 3; iteration++) {
    const error = p < 0.5 ? formulaNormalCDF(result) - p : (1 - p) - formulaNormalCDF(-result)
    const delta = error / formulaNormalPDF(result)
    result -= delta / (1 + result * delta / 2)
  }
  return result
}
export function formulaInverseCDF(p: number, cdf: (x: number) => number, low = 0, high = 1): number {
  if (p < 0 || p > 1) return NaN
  for (let iteration = 0; cdf(high) < p && iteration < 1024; iteration++) high *= 2
  if (!Number.isFinite(high) || cdf(high) < p) return NaN
  for (let iteration = 0; iteration < 256; iteration++) {
    const middle = low + (high - low) / 2, value = cdf(middle)
    if (!Number.isFinite(value)) return NaN
    if (value < p) low = middle; else high = middle
    if (high - low <= Math.max(Math.abs(middle), 1e-300) * 4e-15) break
  }
  return low + (high - low) / 2
}
export function formulaStudentCDF(t: number, degrees: number): number {
  const tail = formulaBetaCDF(degrees / (degrees + t * t), degrees / 2, 0.5) / 2
  return t < 0 ? tail : 1 - tail
}
export function formulaStudentInverse(p: number, degrees: number): number {
  if (p <= 0 || p >= 1 || degrees <= 0) return NaN
  if (p === 0.5) return 0
  return p < 0.5 ? -formulaInverseCDF(1 - p, value => formulaStudentCDF(value, degrees)) : formulaInverseCDF(p, value => formulaStudentCDF(value, degrees))
}
export function formulaLogChoose(n: number, k: number): number {
  return k < 0 || k > n ? -Infinity : formulaLogGamma(n + 1) - formulaLogGamma(k + 1) - formulaLogGamma(n - k + 1)
}
