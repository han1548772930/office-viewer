import { formulaError, isFormulaError, type FormulaValue } from './formula-types.ts'
import { failFormula, formulaArity, formulaFinite, formulaInteger, formulaNumber, type FormulaFunctionContext, type FormulaFunctionResult } from './formula-function-context.ts'
import { formulaErf, formulaErfc } from './formula-special-math.ts'
import { formulaBessel } from './formula-bessel.ts'
import { FORMULA_CONVERT_UNITS, type FormulaConvertUnit } from './formula-convert-units.ts'

interface Complex { real: number; imaginary: number; suffix: 'i' | 'j' }
const numericText = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i
function complex(value: FormulaValue, context: FormulaFunctionContext): Complex {
  if (isFormulaError(value)) failFormula(value.code)
  if (typeof value === 'boolean') failFormula('#VALUE!')
  const text = context.text(value).replace(/\s/g, '')
  if (value === null || numericText.test(text)) return { real: value === null ? 0 : Number(text), imaginary: 0, suffix: 'i' }
  const suffix = text.at(-1)
  if (suffix !== 'i' && suffix !== 'j') failFormula('#NUM!')
  const body = text.slice(0, -1)
  let separator = -1
  for (let index = 1; index < body.length; index++) if ((body[index] === '+' || body[index] === '-') && !/[eE]/.test(body[index - 1]!)) separator = index
  const real = separator >= 0 ? body.slice(0, separator) : '0', imaginary = separator >= 0 ? body.slice(separator) : body
  const coefficient = imaginary === '' || imaginary === '+' ? '1' : imaginary === '-' ? '-1' : imaginary
  if (!numericText.test(real) || !numericText.test(coefficient)) failFormula('#NUM!')
  return { real: Number(real), imaginary: Number(coefficient), suffix }
}
const cadd = (left: Complex, right: Complex): Complex => ({ ...left, real: left.real + right.real, imaginary: left.imaginary + right.imaginary })
const csub = (left: Complex, right: Complex): Complex => ({ ...left, real: left.real - right.real, imaginary: left.imaginary - right.imaginary })
const cmul = (left: Complex, right: Complex): Complex => ({ ...left, real: left.real * right.real - left.imaginary * right.imaginary, imaginary: left.real * right.imaginary + left.imaginary * right.real })
function cdiv(left: Complex, right: Complex): Complex {
  const scale = Math.max(Math.abs(right.real), Math.abs(right.imaginary))
  if (!scale) failFormula('#NUM!')
  const real = right.real / scale, imaginary = right.imaginary / scale, denominator = real * real + imaginary * imaginary
  return { ...left, real: (left.real / scale * real + left.imaginary / scale * imaginary) / denominator,
    imaginary: (left.imaginary / scale * real - left.real / scale * imaginary) / denominator }
}
const cexp = (value: Complex): Complex => ({ ...value, real: Math.exp(value.real) * Math.cos(value.imaginary), imaginary: Math.exp(value.real) * Math.sin(value.imaginary) })
const cln = (value: Complex): Complex => { if (!value.real && !value.imaginary) failFormula('#NUM!'); return { ...value, real: Math.log(Math.hypot(value.real, value.imaginary)), imaginary: Math.atan2(value.imaginary, value.real) } }
function outputComplex(value: Complex): FormulaValue {
  if (!Number.isFinite(value.real) || !Number.isFinite(value.imaginary)) failFormula('#NUM!')
  const real = Object.is(value.real, -0) ? 0 : value.real, imaginary = Object.is(value.imaginary, -0) ? 0 : value.imaginary
  if (!imaginary) return real
  const coefficient = Math.abs(imaginary) === 1 ? '' : String(Math.abs(imaginary))
  return `${real ? String(real) : ''}${imaginary < 0 ? '-' : real ? '+' : ''}${coefficient}${value.suffix}`
}
const corrections: Readonly<Record<string, number>> = { ua: 149_597_870_700, eV: 1.602176634e-19, ly3: 9460730472580800 ** 3,
  G: 1e-4, Mx: 1e-8, ph: 1e4, sb: 1e4 }
const unitMap = new Map<string, FormulaConvertUnit>()
for (const unit of FORMULA_CONVERT_UNITS) { unitMap.set(unit[0], unit); for (const alias of unit[1]) unitMap.set(alias, unit) }
for (const [alias, symbol] of [['m2', 'm?'], ['m^2', 'm?'], ['m/s2', 'm?s??'], ['m/s^2', 'm?s??'], ['Ki', 'ki']] as const) {
  const unit = unitMap.get(symbol); if (unit) unitMap.set(alias, unit)
}
const decimalPrefixes: Readonly<Record<string, number>> = { Y: 1e24, Z: 1e21, E: 1e18, P: 1e15, T: 1e12, G: 1e9, M: 1e6, k: 1e3, h: 1e2, da: 1e1, e: 1e1,
  d: 1e-1, c: 1e-2, m: 1e-3, u: 1e-6, 'µ': 1e-6, n: 1e-9, p: 1e-12, f: 1e-15, a: 1e-18, z: 1e-21, y: 1e-24 }
const binaryPrefixes: Readonly<Record<string, number>> = { Yi: 2 ** 80, Zi: 2 ** 70, Ei: 2 ** 60, Pi: 2 ** 50, Ti: 2 ** 40, Gi: 2 ** 30, Mi: 2 ** 20, ki: 2 ** 10, Ki: 2 ** 10 }
function unit(text: string): { unit: FormulaConvertUnit; multiplier: number } {
  const exact = unitMap.get(text)
  if (exact) return { unit: exact, multiplier: 1 }
  const prefix = text.startsWith('da') || binaryPrefixes[text.slice(0, 2)] ? text.slice(0, 2) : text.slice(0, 1)
  const multiplier = binaryPrefixes[prefix] ?? decimalPrefixes[prefix], base = unitMap.get(text.slice(prefix.length))
  if (!base || multiplier === undefined) failFormula('#N/A')
  return { unit: base, multiplier }
}
function convert(value: number, source: string, target: string): FormulaValue {
  const from = unit(source), to = unit(target)
  if (from.unit[2] !== to.unit[2]) failFormula('#N/A')
  if (from.unit[2] !== 'temperature') return formulaFinite(value * (corrections[from.unit[0]] ?? from.unit[3]) * from.multiplier / ((corrections[to.unit[0]] ?? to.unit[3]) * to.multiplier))
  const input = value * from.multiplier, kelvin = from.unit[0] === 'C' ? input + 273.15 : from.unit[0] === 'F' ? (input - 32) * 5 / 9 + 273.15
    : from.unit[0] === 'Rank' ? input * 5 / 9 : from.unit[0] === 'Reau' ? input * 5 / 4 + 273.15 : input
  return formulaFinite((to.unit[0] === 'C' ? kelvin - 273.15 : to.unit[0] === 'F' ? (kelvin - 273.15) * 9 / 5 + 32
    : to.unit[0] === 'Rank' ? kelvin * 9 / 5 : to.unit[0] === 'Reau' ? (kelvin - 273.15) * 4 / 5 : kelvin) / to.multiplier)
}
function convertRadix(name: string, context: FormulaFunctionContext): FormulaValue {
  formulaArity(context, 1, name.endsWith('DEC') ? 1 : 2)
  const names: Readonly<Record<string, number>> = { BIN: 2, OCT: 8, DEC: 10, HEX: 16 }, [fromName, toName] = name.split('2'), from = names[fromName!]!, to = names[toName!]!
  const scalar = context.scalar(0)
  if (isFormulaError(scalar)) failFormula(scalar.code)
  if (typeof scalar === 'boolean') failFormula('#VALUE!')
  let number: number
  if (from === 10) number = Math.trunc(context.number(scalar))
  else {
    const text = context.text(scalar).trim(), pattern = from === 2 ? /^[01]{1,10}$/ : from === 8 ? /^[0-7]{1,10}$/ : /^[0-9a-f]{1,10}$/i
    if (!pattern.test(text)) failFormula('#NUM!')
    const raw = parseInt(text, from), modulus = from ** 10
    number = text.length === 10 && raw >= modulus / 2 ? raw - modulus : raw
  }
  if (to === 10) return number
  const modulus = to ** 10, limit = modulus / 2
  if (number < -limit || number >= limit) failFormula('#NUM!')
  const places = context.has(1) ? formulaInteger(context, 1) : undefined
  if (places !== undefined && (places < 0 || places > 10)) failFormula('#NUM!')
  const result = (number < 0 ? modulus + number : number).toString(to).toUpperCase()
  if (number < 0) return result.padStart(10, '0')
  if (places !== undefined && places < result.length) failFormula('#NUM!')
  return places === undefined ? result : result.padStart(places, '0')
}
export function evaluateEngineeringFunctions(name: string, context: FormulaFunctionContext): FormulaFunctionResult {
  if (/^(?:BIN|OCT|DEC|HEX)2(?:BIN|OCT|DEC|HEX)$/.test(name)) return convertRadix(name, context)
  if (name.startsWith('BESSEL')) {
    formulaArity(context, 2)
    const order = formulaInteger(context, 1), kind = name.slice(-1)
    if (order < 0 || !['I', 'J', 'K', 'Y'].includes(kind)) failFormula('#NUM!')
    return formulaFinite(formulaBessel(kind as 'I' | 'J' | 'K' | 'Y', formulaNumber(context, 0), order))
  }
  if (['BITAND', 'BITOR', 'BITXOR', 'BITLSHIFT', 'BITRSHIFT'].includes(name)) {
    formulaArity(context, 2)
    const first = formulaNumber(context, 0), second = formulaNumber(context, 1), limit = 2 ** 48 - 1
    if (!Number.isInteger(first) || first < 0 || first > limit) failFormula('#NUM!')
    if (name === 'BITLSHIFT' || name === 'BITRSHIFT') {
      const shift = Math.trunc(second)
      if (Math.abs(shift) > 53) failFormula('#NUM!')
      const direction = (name === 'BITLSHIFT' ? 1 : -1) * shift, value = direction >= 0 ? BigInt(first) << BigInt(direction) : BigInt(first) >> BigInt(-direction)
      return value > BigInt(limit) ? formulaError('#NUM!') : Number(value)
    }
    if (!Number.isInteger(second) || second < 0 || second > limit) failFormula('#NUM!')
    return Number(name === 'BITAND' ? BigInt(first) & BigInt(second) : name === 'BITOR' ? BigInt(first) | BigInt(second) : BigInt(first) ^ BigInt(second))
  }
  if (name === 'CONVERT') { formulaArity(context, 3); return convert(formulaNumber(context, 0), context.text(context.scalar(1)), context.text(context.scalar(2))) }
  if (name === 'DELTA' || name === 'GESTEP') { formulaArity(context, 1, 2); const first = formulaNumber(context, 0), second = formulaNumber(context, 1, 0); return Number(name === 'DELTA' ? first === second : first >= second) }
  if (name === 'ERF' || name === 'ERF.PRECISE' || name === 'ERFC' || name === 'ERFC.PRECISE') {
    formulaArity(context, 1, name === 'ERF' ? 2 : 1)
    const first = formulaNumber(context, 0)
    return formulaFinite(name.startsWith('ERFC') ? formulaErfc(first) : context.has(1) ? formulaErf(formulaNumber(context, 1)) - formulaErf(first) : formulaErf(first))
  }
  if (name === 'COMPLEX') {
    formulaArity(context, 2, 3)
    const suffix = context.text(context.scalar(2, 'i'))
    if (suffix !== 'i' && suffix !== 'j') failFormula('#VALUE!')
    return outputComplex({ real: formulaNumber(context, 0), imaginary: formulaNumber(context, 1), suffix })
  }
  if (!/^IM(?:ABS|AGINARY|ARGUMENT|CONJUGATE|COS|COSH|COT|COTH|CSC|CSCH|DIV|EXP|LN|LOG|LOG2|LOG10|POWER|PRODUCT|REAL|SEC|SECH|SIN|SINH|SQRT|SUB|SUM|TAN|TANH)$/.test(name)) return undefined
  formulaArity(context, 1, name === 'IMSUM' || name === 'IMPRODUCT' ? 255 : ['IMDIV', 'IMSUB', 'IMPOWER'].includes(name) ? 2 : name === 'IMLOG' ? 2 : 1)
  if (name === 'IMDIV' || name === 'IMSUB' || name === 'IMPOWER') formulaArity(context, 2)
  const input = complex(context.scalar(0), context)
  if (name === 'IMABS') return Math.hypot(input.real, input.imaginary)
  if (name === 'IMREAL') return input.real
  if (name === 'IMAGINARY') return input.imaginary
  if (name === 'IMARGUMENT') return input.real || input.imaginary ? Math.atan2(input.imaginary, input.real) : formulaError('#DIV/0!')
  if (name === 'IMCONJUGATE') return outputComplex({ ...input, imaginary: -input.imaginary })
  if (name === 'IMSUM' || name === 'IMPRODUCT') {
    let result: Complex = { real: name === 'IMPRODUCT' ? 1 : 0, imaginary: 0, suffix: input.suffix }
    for (let index = 0; index < context.count; index++) for (const value of context.entries(index)) {
      const part = complex(value, context)
      if (part.imaginary && result.imaginary && part.suffix !== result.suffix) failFormula('#VALUE!')
      if (part.imaginary) result.suffix = part.suffix
      result = name === 'IMSUM' ? cadd(result, part) : cmul(result, part)
    }
    return outputComplex(result)
  }
  if (name === 'IMDIV' || name === 'IMSUB') return outputComplex(name === 'IMDIV' ? cdiv(input, complex(context.scalar(1), context)) : csub(input, complex(context.scalar(1), context)))
  if (name === 'IMEXP') return outputComplex(cexp(input))
  if (name === 'IMLN' || name === 'IMLOG' || name === 'IMLOG2' || name === 'IMLOG10') {
    const base = name === 'IMLN' ? Math.E : name === 'IMLOG2' ? 2 : formulaNumber(context, 1, 10)
    if (base <= 0 || base === 1) failFormula('#NUM!')
    const result = cln(input)
    return outputComplex({ ...result, real: result.real / Math.log(base), imaginary: result.imaginary / Math.log(base) })
  }
  if (name === 'IMPOWER' || name === 'IMSQRT') {
    const exponent = name === 'IMSQRT' ? 0.5 : formulaNumber(context, 1)
    if (!input.real && !input.imaginary) return exponent > 0 ? 0 : exponent === 0 ? 1 : formulaError('#NUM!')
    const log = cln(input)
    return outputComplex(cexp({ ...log, real: log.real * exponent, imaginary: log.imaginary * exponent }))
  }
  const sin: Complex = { ...input, real: Math.sin(input.real) * Math.cosh(input.imaginary), imaginary: Math.cos(input.real) * Math.sinh(input.imaginary) }
  const cos: Complex = { ...input, real: Math.cos(input.real) * Math.cosh(input.imaginary), imaginary: -Math.sin(input.real) * Math.sinh(input.imaginary) }
  const sinh: Complex = { ...input, real: Math.sinh(input.real) * Math.cos(input.imaginary), imaginary: Math.cosh(input.real) * Math.sin(input.imaginary) }
  const cosh: Complex = { ...input, real: Math.cosh(input.real) * Math.cos(input.imaginary), imaginary: Math.sinh(input.real) * Math.sin(input.imaginary) }
  const one: Complex = { real: 1, imaginary: 0, suffix: input.suffix }
  return outputComplex(name === 'IMSIN' ? sin : name === 'IMCOS' ? cos : name === 'IMSINH' ? sinh : name === 'IMCOSH' ? cosh
    : name === 'IMTAN' ? cdiv(sin, cos) : name === 'IMTANH' ? cdiv(sinh, cosh) : name === 'IMCOT' ? cdiv(cos, sin) : name === 'IMCOTH' ? cdiv(cosh, sinh)
      : name === 'IMSEC' ? cdiv(one, cos) : name === 'IMSECH' ? cdiv(one, cosh) : name === 'IMCSC' ? cdiv(one, sin) : cdiv(one, sinh))
}
