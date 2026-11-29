/** Rational bases and stable upward/downward recurrences. Coefficients are
 * derived from fixed Univer v1.6.0 basics/engineering.ts (Apache-2.0,
 * Copyright 2023-present DreamNum Co., Ltd.). Scalar order is budgeted by caller. */
const polynomial = (coefficients: readonly number[], x: number) => coefficients.reduce((value, coefficient) => value * x + coefficient, 0)
const w = 2 / Math.PI
function j0(x: number): number {
  const y = x * x
  if (x < 8) return polynomial([-184.9052456, 77392.33017, -11214424.18, 651619640.7, -13362590354, 57568490574], y)
    / polynomial([1, 267.8532712, 59272.64853, 9494680.718, 1029532985, 57568490411], y)
  const z = 64 / y, phase = x - Math.PI / 4
  return Math.sqrt(w / x) * (Math.cos(phase) * polynomial([0.2093887211e-6, -0.2073370639e-5, 0.2734510407e-4, -0.1098628627e-2, 1], z)
    - Math.sin(phase) * polynomial([-0.934935152e-7, 0.7621095161e-6, -0.6911147651e-5, 0.1430488765e-3, -0.1562499995e-1], z) * 8 / x)
}
function j1(x: number): number {
  const y = x * x
  if (x < 8) return x * polynomial([-30.16036606, 15704.48260, -2972611.439, 242396853.1, -7895059235, 72362614232], y)
    / polynomial([1, 376.9991397, 99447.43394, 18583304.74, 2300535178, 144725228442], y)
  const z = 64 / y, phase = x - 3 * Math.PI / 4
  return Math.sqrt(w / x) * (Math.cos(phase) * polynomial([-0.240337019e-6, 0.2457520174e-5, -0.3516396496e-4, 0.183105e-2, 1], z)
    - Math.sin(phase) * polynomial([0.105787412e-6, -0.88228987e-6, 0.8449199096e-5, -0.2002690873e-3, 0.04687499995], z) * 8 / x)
}
function y0(x: number): number {
  const y = x * x
  if (x < 8) return polynomial([228.4622733, -86327.92757, 10879881.29, -512359803.6, 7062834065, -2957821389], y)
    / polynomial([1, 226.1030244, 47447.26470, 7189466.438, 745249964.8, 40076544269], y) + w * j0(x) * Math.log(x)
  const z = 64 / y, phase = x - Math.PI / 4
  return Math.sqrt(w / x) * (Math.sin(phase) * polynomial([0.2093887211e-6, -0.2073370639e-5, 0.2734510407e-4, -0.1098628627e-2, 1], z)
    + Math.cos(phase) * polynomial([-0.934945152e-7, 0.7621095161e-6, -0.6911147651e-5, 0.1430488765e-3, -0.1562499995e-1], z) * 8 / x)
}
function y1(x: number): number {
  const y = x * x
  if (x < 8) return x * polynomial([0.8511937935e4, -0.4237922726e7, 0.7349264551e9, -0.5153438139e11, 0.1275274390e13, -0.4900604943e13], y)
    / polynomial([1, 0.3549632885e3, 0.1020426050e6, 0.2245904002e8, 0.3733650367e10, 0.4244419664e12, 0.2499580570e14], y)
    + w * (j1(x) * Math.log(x) - 1 / x)
  const z = 64 / y, phase = x - 3 * Math.PI / 4
  return Math.sqrt(w / x) * (Math.sin(phase) * polynomial([-0.240337019e-6, 0.2457520174e-5, -0.3516396496e-4, 0.183105e-2, 1], z)
    + Math.cos(phase) * polynomial([0.105787412e-6, -0.88228987e-6, 0.8449199096e-5, -0.2002690873e-3, 0.04687499995], z) * 8 / x)
}
function i0(x: number): number {
  return x <= 3.75 ? polynomial([0.45813e-2, 0.360768e-1, 0.2659732, 1.2067492, 3.0899424, 3.5156229, 1], (x / 3.75) ** 2)
    : Math.exp(x) / Math.sqrt(x) * polynomial([0.392377e-2, -0.1647633e-1, 0.2635537e-1, -0.2057706e-1, 0.916281e-2, -0.157565e-2, 0.225319e-2, 0.1328592e-1, 0.39894228], 3.75 / x)
}
function i1(x: number): number {
  return x <= 3.75 ? x * polynomial([0.32411e-3, 0.301532e-2, 0.2658733e-1, 0.15084934, 0.51498869, 0.87890594, 0.5], (x / 3.75) ** 2)
    : Math.exp(x) / Math.sqrt(x) * polynomial([-0.420059e-2, 0.1787654e-1, -0.2895312e-1, 0.2282967e-1, -0.1031555e-1, 0.163801e-2, -0.362018e-2, -0.3988024e-1, 0.39894228], 3.75 / x)
}
function k0(x: number): number {
  return x <= 2 ? -Math.log(x / 2) * i0(x) + polynomial([0.74e-5, 0.10750e-3, 0.262698e-2, 0.3488590e-1, 0.23069756, 0.42278420, -0.57721566], x * x / 4)
    : Math.exp(-x) / Math.sqrt(x) * polynomial([0.53208e-3, -0.251540e-2, 0.587872e-2, -0.1062446e-1, 0.2189568e-1, -0.7832358e-1, 1.25331414], 2 / x)
}
function k1(x: number): number {
  return x <= 2 ? Math.log(x / 2) * i1(x) + polynomial([-0.4686e-4, -0.110404e-2, -0.1919402e-1, -0.18156897, -0.67278579, 0.15443144, 1], x * x / 4) / x
    : Math.exp(-x) / Math.sqrt(x) * polynomial([-0.68245e-3, 0.325614e-2, -0.780353e-2, 0.1504268e-1, -0.3655620e-1, 0.23498619, 1.25331414], 2 / x)
}
function upward(x: number, n: number, first: number, second: number, sign: number): number {
  if (!n) return first
  for (let order = 1; order < n; order++) { const next = 2 * order / x * second + sign * first; first = second; second = next }
  return second
}
export function formulaBessel(kind: 'I' | 'J' | 'K' | 'Y', input: number, order: number): number {
  if (!Number.isFinite(input) || order < 0 || order > 100_000) return NaN
  const x = Math.abs(input), sign = input < 0 && order % 2 ? -1 : 1
  if ((kind === 'Y' || kind === 'K') && input <= 0) return NaN
  if (kind === 'Y') return upward(x, order, y0(x), y1(x), -1)
  if (kind === 'K') return upward(x, order, k0(x), k1(x), 1)
  const base0 = kind === 'I' ? i0 : j0, base1 = kind === 'I' ? i1 : j1
  if (!order) return base0(x)
  if (!x) return 0
  if (order === 1) return sign * base1(x)
  if (kind === 'J' && x > order) return sign * upward(x, order, base0(x), base1(x), -1)
  const start = 2 * Math.ceil((order + Math.sqrt(40 * order)) / 2)
  let next = 0, current = 1, result = 0, sum = 0, alternate = false
  for (let step = start; step > 0; step--) {
    const previous = 2 * step / x * current + (kind === 'I' ? next : -next)
    next = current; current = previous
    if (Math.abs(current) > 1e100) { current *= 1e-100; next *= 1e-100; result *= 1e-100; sum *= 1e-100 }
    if (step === order) result = next
    if (alternate) sum += current
    alternate = !alternate
  }
  return sign * (kind === 'I' ? result / current * base0(x) : result / (2 * sum - current))
}
