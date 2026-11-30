/** Ant's numeric adapter calls Number.toFixed for scientific numeric props.
 * Decimal text keeps the complete finite chart range, including subnormals,
 * without exceeding toFixed's 100-digit precision limit. */
export function chartNumberInput(value: number | undefined): string | undefined {
  if (value === undefined) return undefined
  if (!Number.isFinite(value)) throw new RangeError('图表输入需要有限数值。')
  if (Object.is(value, -0)) return '-0'
  const text = String(value), scientific = /^(-?)(\d+)(?:\.(\d+))?e([+-]?\d+)$/i.exec(text)
  if (!scientific) return text
  const digits = scientific[2]! + (scientific[3] ?? ''), point = scientific[2]!.length + Number(scientific[4]), sign = scientific[1]!
  if (point <= 0) return `${sign}0.${'0'.repeat(-point)}${digits}`
  if (point >= digits.length) return sign + digits + '0'.repeat(point - digits.length)
  return `${sign}${digits.slice(0, point)}.${digits.slice(point)}`
}
