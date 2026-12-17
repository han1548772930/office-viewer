// Formula comparisons use 15 significant decimal digits. Values, display
// formats and arithmetic results retain their original binary precision.
const bits = new DataView(new ArrayBuffer(8))

function roundAtMidpoint(value: number, digits: number, scale: number): boolean {
  // Excel rounds the scaled significand in extended precision first. Test
  // the exact distance to the midpoint against half of its binary ULP.
  bits.setFloat64(0, value)
  const raw = bits.getBigUint64(0)
  const exponent = (raw >> 52n) - 1075n
  const mantissa = (raw & ((1n << 52n) - 1n)) | (1n << 52n)
  const numerator = (exponent > 0n ? mantissa << exponent : mantissa) * 10n ** BigInt(Math.max(0, scale))
  const denominator = (exponent < 0n ? 1n << -exponent : 1n) * 10n ** BigInt(Math.max(0, -scale))
  const midpointDistance = (2n * BigInt(digits) + 1n) * denominator - 2n * numerator
  bits.setFloat64(0, digits)
  const halfUlpShift = 63 - ((bits.getUint32(0) >>> 20) - 1023)
  return (midpointDistance << BigInt(halfUlpShift)) <= denominator
}

function comparisonKey(value: number): number {
  const magnitude = Math.abs(value)
  if (magnitude < 2 ** -1022 || Number.isInteger(value) && magnitude < 1e15) return value
  const decimal = magnitude.toExponential(19)
  const digits = Number(decimal[0] + decimal.slice(2, 16))
  const guard = Number(decimal.slice(16, 21))
  const scale = 14 - Number(decimal.slice(22))
  const increment = guard > 50000 || guard >= 49995 && roundAtMidpoint(magnitude, digits, scale)
  return Math.sign(value) * Number(`${digits + Number(increment)}e${-scale}`)
}

export function compareFormulaNumbers(left: number, right: number): number {
  if (left === right) return 0
  const difference = left - right
  if (Number.isFinite(difference) && Math.abs(difference) <= Math.max(Math.abs(left), Math.abs(right)) * 1.1e-14
    && comparisonKey(left) === comparisonKey(right)) return 0
  return Math.sign(difference)
}
