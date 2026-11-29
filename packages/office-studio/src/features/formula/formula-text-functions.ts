import { formulaArray } from './formula-array-runtime.ts'
import { formulaError, isFormulaError, type FormulaValue } from './formula-types.ts'
import { failFormula, formulaArity, formulaFinite, formulaInteger, formulaNumber, type FormulaFunctionContext, type FormulaFunctionResult } from './formula-function-context.ts'
import { formatSheetValue } from '../sheet-workbench/sheet-number-format.ts'

const names = new Set(['ASC', 'DBCS', 'BAHTTEXT', 'CONCATENATE', 'DOLLAR', 'FIXED', 'EUROCONVERT', 'FINDB', 'LEFTB', 'LENB', 'MIDB', 'REPLACEB', 'RIGHTB', 'SEARCHB',
  'NUMBERSTRING', 'REGEXEXTRACT', 'REGEXMATCH', 'REGEXTEST', 'REGEXREPLACE', 'T', 'TEXT'])
const katakana = '。「」、・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン\u3099\u309a'
const halfToFull = new Map<string, string>(), fullToHalf = new Map<string, string>()
for (let index = 0; index < katakana.length; index++) { const half = String.fromCharCode(0xff61 + index), full = katakana[index]!; halfToFull.set(half, full); fullToHalf.set(full, half) }
function widthText(text: string, full: boolean): string {
  let result = ''
  for (const char of full ? text : text.normalize('NFD')) {
    const code = char.charCodeAt(0)
    result += full ? halfToFull.get(char) ?? (code >= 0x21 && code <= 0x7e ? String.fromCharCode(code + 0xfee0) : char === ' ' ? '\u3000' : char)
      : fullToHalf.get(char) ?? (code >= 0xff01 && code <= 0xff5e ? String.fromCharCode(code - 0xfee0) : char === '\u3000' ? ' ' : char)
  }
  return result.normalize('NFC')
}
const byteWidth = (text: string, index: number) => text.charCodeAt(index) > 255 ? 2 : 1
const byteLength = (text: string) => { let bytes = 0; for (let index = 0; index < text.length; index++) bytes += byteWidth(text, index); return bytes }
/** The DBCS policy is explicit: UTF-16 units above U+00FF occupy two bytes;
 * a byte slice cutting a unit returns a space in place of that partial unit. */
function byteSlice(text: string, start: number, count: number): string {
  let offset = 0, result = ''
  const end = start + count
  for (let index = 0; index < text.length && offset < end; index++) {
    const width = byteWidth(text, index), overlap = Math.max(0, Math.min(end, offset + width) - Math.max(start, offset))
    if (overlap) result += overlap === width ? text[index]! : ' '.repeat(overlap)
    offset += width
  }
  return result
}
function upperKeepingPositions(text: string): string { return Array.from(text, char => { const upper = char.toUpperCase(); return upper.length === char.length ? upper : char }).join('') }
function wildcard(text: string): string {
  let result = ''
  for (let index = 0; index < text.length; index++) {
    const char = text[index]!
    if (char === '~' && index + 1 < text.length) result += text[++index]!.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    else result += char === '*' ? '.*' : char === '?' ? '.' : char.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  }
  return result
}
const roundDecimals = (value: number, decimals: number) => {
  if (!value) return 0
  if (decimals > 15) return value
  const scaled = value * 10 ** decimals
  if (!Number.isFinite(scaled)) return value
  return Math.sign(scaled) * Math.round(Math.abs(Number(scaled.toPrecision(15)))) / 10 ** decimals
}
function formattedFixed(value: number, decimals: number, commas: boolean): string {
  const places = Math.max(0, decimals)
  if (places > 100) failFormula('#VALUE!')
  const rounded = roundDecimals(value, decimals), text = Math.abs(rounded).toFixed(places), parts = text.split('.')
  if (commas) parts[0] = parts[0]!.replace(/\B(?=(\d{3})+(?!\d))/g, ',')
  return `${rounded < 0 ? '-' : ''}${parts.join('.')}`
}
function chineseNumber(value: number, type: number): string {
  if (value < 0 || ![1, 2, 3].includes(type)) failFormula('#NUM!')
  const digits = type === 2 ? '零壹贰叁肆伍陆柒捌玖' : '〇一二三四五六七八九', units = type === 2 ? ['', '拾', '佰', '仟'] : ['', '十', '百', '千'], groups = ['', '万', '亿', '兆', '京', '垓', '秭', '穰']
  if (value >= 1e32) failFormula('#NUM!')
  const text = BigInt(Math.round(value)).toString()
  if (type === 3) return [...text].map(digit => digits[Number(digit)]!).join('')
  if (value < 0.5) return digits[0]!
  const blocks: string[] = []
  for (let end = text.length; end > 0; end -= 4) blocks.unshift(text.slice(Math.max(0, end - 4), end))
  let result = '', pendingZero = false
  blocks.forEach((block, index) => {
    const number = Number(block), groupIndex = blocks.length - index - 1
    if (!number) { if (result) pendingZero = true; return }
    if (result && (pendingZero || number < 1000)) result += digits[0]
    pendingZero = false
    let segment = '', zero = false
    for (let position = 0; position < block.length; position++) {
      const digit = Number(block[position]), unit = block.length - position - 1
      if (!digit) { if (segment) zero = true; continue }
      if (zero) segment += digits[0]
      zero = false; segment += digits[digit]! + units[unit]!
    }
    result += segment + groups[groupIndex]!
  })
  return result
}
function thaiInteger(value: bigint): string {
  if (value === 0n) return 'ศูนย์'
  const digits = ['ศูนย์', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'], units = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน']
  const text = value.toString()
  if (text.length > 6) { const split = text.length - 6; return thaiInteger(BigInt(text.slice(0, split))) + 'ล้าน' + (BigInt(text.slice(split)) ? thaiInteger(BigInt(text.slice(split))) : '') }
  let result = ''
  for (let index = 0; index < text.length; index++) {
    const digit = Number(text[index]), position = text.length - index - 1
    if (!digit) continue
    if (position === 1) result += digit === 1 ? 'สิบ' : digit === 2 ? 'ยี่สิบ' : digits[digit]! + 'สิบ'
    else result += position === 0 && digit === 1 && text.length > 1 ? 'เอ็ด' : digits[digit]! + units[position]!
  }
  return result
}
const euroRates: Readonly<Record<string, readonly [number, number]>> = { BEF: [40.3399, 0], LUF: [40.3399, 0], DEM: [1.95583, 2], ESP: [166.386, 0], FRF: [6.55957, 2], IEP: [0.787564, 2],
  ITL: [1936.27, 0], NLG: [2.20371, 2], ATS: [13.7603, 2], PTE: [200.482, 0], FIM: [5.94573, 2], GRD: [340.75, 0], SIT: [239.64, 2], EUR: [1, 2] }
function regex(pattern: string, global: boolean): RegExp {
  if (pattern.length > 8192) failFormula('#NUM!')
  let source = pattern, flags = global ? 'g' : ''
  const slash = /^\/([\s\S]*)\/([dgimsuvy]*)$/.exec(pattern)
  if (slash) { source = slash[1]!; flags = [...new Set(flags + slash[2]!)].join('') }
  const inline = /^\(\?([ims]+)\)/.exec(source)
  if (inline) { source = source.slice(inline[0].length); flags = [...new Set(flags + inline[1]!)].join('') }
  try { return new RegExp(source, flags) } catch { failFormula('#REF!') }
}
export function evaluateTextFunctions(name: string, context: FormulaFunctionContext): FormulaFunctionResult {
  if (!names.has(name)) return undefined
  if (name === 'CONCATENATE') {
    formulaArity(context, 1, 255)
    let result = ''
    for (let index = 0; index < context.count; index++) for (const value of context.entries(index)) { result += context.text(value); if (result.length > 32767) failFormula('#VALUE!') }
    return result
  }
  if (name === 'ASC' || name === 'DBCS') { formulaArity(context, 1); return widthText(context.text(context.scalar(0)), name === 'DBCS') }
  if (name === 'T') { formulaArity(context, 1); const value = context.scalar(0); return isFormulaError(value) || typeof value === 'string' ? value : '' }
  if (name === 'TEXT') {
    formulaArity(context, 2)
    const format = context.text(context.scalar(1)), value = context.scalar(0)
    if (isFormulaError(value)) return value
    const number = typeof value === 'string' && !value.trim() ? 0 : typeof value === 'string' && !Number.isFinite(Number(value)) ? value : context.number(value)
    return formatSheetValue(number, format, context.workbook.date1904, 'en-US') ?? formulaError('#VALUE!')
  }
  if (name === 'NUMBERSTRING') { formulaArity(context, 2); return chineseNumber(formulaNumber(context, 0), formulaInteger(context, 1)) }
  if (name === 'BAHTTEXT') {
    formulaArity(context, 1)
    const number = formulaNumber(context, 0)
    if (Math.abs(number) >= 1e30) failFormula('#NUM!')
    const amount = BigInt(Math.round(Math.abs(roundDecimals(number, 2)) * 100)), baht = amount / 100n, satang = amount % 100n
    return `${number < 0 ? 'ลบ' : ''}${thaiInteger(baht)}บาท${satang ? thaiInteger(satang) + 'สตางค์' : 'ถ้วน'}`
  }
  if (name === 'FIXED' || name === 'DOLLAR') {
    formulaArity(context, 1, name === 'FIXED' ? 3 : 2)
    const number = formulaNumber(context, 0), decimals = formulaInteger(context, 1, 2), commas = name === 'DOLLAR' || !context.truth(context.scalar(2, false))
    if (decimals < -308) return name === 'DOLLAR' ? '$0' : '0'
    const text = formattedFixed(number, decimals, commas)
    return name === 'FIXED' ? text : text.startsWith('-') ? `($${text.slice(1)})` : `$${text}`
  }
  if (name === 'EUROCONVERT') {
    formulaArity(context, 3, 5)
    for (let index = 0; index < context.count; index++) { const matrix = context.matrix(index); if (matrix.rows * matrix.columns !== 1) failFormula('#VALUE!') }
    const number = formulaNumber(context, 0), from = euroRates[context.text(context.scalar(1)).toUpperCase()], to = euroRates[context.text(context.scalar(2)).toUpperCase()], full = context.truth(context.scalar(3, false))
    if (!from || !to) failFormula('#VALUE!')
    let precision: number | undefined
    if (context.has(4)) {
      const raw = formulaNumber(context, 4), floor = Math.floor(raw), fraction = raw - floor
      precision = fraction === 0.5 ? floor % 2 ? floor + 1 : floor : Math.round(raw)
      if (precision > 32767) failFormula('#NUM!')
      if (precision < 3) failFormula('#VALUE!')
      precision = Math.min(15, precision)
    }
    if (from === to) return number
    let euros = number / from[0]
    if (from[0] !== 1 && precision !== undefined) euros = roundDecimals(euros, precision)
    const result = euros * to[0]
    return formulaFinite(full ? result : roundDecimals(result, to[1]))
  }
  if (name.endsWith('B') && ['LENB', 'LEFTB', 'RIGHTB', 'MIDB', 'FINDB', 'SEARCHB', 'REPLACEB'].includes(name)) {
    formulaArity(context, name === 'MIDB' ? 3 : name === 'REPLACEB' ? 4 : name === 'FINDB' || name === 'SEARCHB' ? 2 : 1,
      name === 'LENB' ? 1 : name === 'REPLACEB' ? 4 : name === 'MIDB' || name === 'FINDB' || name === 'SEARCHB' ? 3 : 2)
    if (name === 'FINDB' || name === 'SEARCHB') {
      const find = context.text(context.scalar(0)), text = context.text(context.scalar(1)), start = formulaInteger(context, 2, 1)
      if (start < 1 || start > byteLength(text) + 1) failFormula('#VALUE!')
      let character = 0, offset = 0
      while (character < text.length && offset < start - 1) { offset += byteWidth(text, character); character++ }
      const rest = text.slice(character), index = name === 'FINDB' ? rest.indexOf(find) : new RegExp(wildcard(upperKeepingPositions(find)), 's').exec(upperKeepingPositions(rest))?.index ?? -1
      return index < 0 ? formulaError('#VALUE!') : byteLength(text.slice(0, character + index)) + 1
    }
    const text = context.text(context.scalar(0)), size = byteLength(text)
    if (name === 'LENB') return size
    const start = name === 'MIDB' || name === 'REPLACEB' ? formulaInteger(context, 1) : 1, count = formulaInteger(context, name === 'MIDB' || name === 'REPLACEB' ? 2 : 1, 1)
    if (start < 1 || count < 0) failFormula('#VALUE!')
    if (name === 'REPLACEB') return byteSlice(text, 0, Math.min(start - 1, size)) + context.text(context.scalar(3)) + byteSlice(text, start - 1 + count, size)
    return byteSlice(text, name === 'RIGHTB' ? Math.max(0, size - count) : start - 1, Math.min(size, count))
  }
  formulaArity(context, name === 'REGEXREPLACE' ? 3 : 2, name === 'REGEXREPLACE' ? 3 : 2)
  const text = context.text(context.scalar(0)), pattern = context.text(context.scalar(1))
  if (text.length > 16 * 1024 * 1024) failFormula('#NUM!')
  const expression = regex(pattern, name === 'REGEXREPLACE')
  if (name === 'REGEXMATCH' || name === 'REGEXTEST') return expression.test(text)
  if (name === 'REGEXREPLACE') return text.replace(expression, context.text(context.scalar(2)))
  const match = expression.exec(text)
  if (!match) return formulaError('#N/A')
  if (match.length <= 2) return match[1] ?? match[0]
  return formulaArray(1, match.length - 1, match.slice(1).map(value => value ?? ''))
}
