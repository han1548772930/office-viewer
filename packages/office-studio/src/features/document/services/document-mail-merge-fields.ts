import type { DocumentTextField } from '../model/document-text-fields'
import { documentFieldNumberPicture } from '../model/document-field-number-picture'
import { formatDocumentDateTimePicture } from './document-date-time-field'
import type { DocumentMailMergeData, DocumentMailMergeValue } from './document-mail-merge-data'
import { readOfficeNativeFieldCode, type OfficeNativeFieldCode } from '../../../platform/dom/document-field-code'
import { documentFieldInstructionPacket } from '../model/document-field-instruction-packet'

export interface DocumentMailMergeEvaluation { data: DocumentMailMergeData; recordIndex: number; sequence: number; locale?: string }
type Token = { text: string; code?: string; quoted?: boolean }
type MergeField = Pick<DocumentTextField, 'field' | 'instruction' | 'language' | 'metadata'>
const mergeFieldKinds = new Set(['MERGEFIELD', 'MERGEREC', 'MERGESEQ', 'IF'])

/** Quoted strings and nested field expressions remain data, never JS code. */
function tokens(instruction: string): Token[] {
  if (instruction.length > 32768) throw new RangeError('邮件合并字段指令超过预算。')
  let index = 0
  const result: Token[] = []
  while (index < instruction.length) {
    if (/\s/.test(instruction[index]!)) { index++; continue }
    const first = instruction[index++]!
    if (first === '{') {
      const start = index; let depth = 1, quoted = false
      while (index < instruction.length && depth) {
        const char = instruction[index++]!
        if (char === '\\' && quoted && ['"', '\\'].includes(instruction[index] ?? '')) { index++; continue }
        if (char === '"') quoted = !quoted
        if (!quoted && char === '{') depth++
        if (!quoted && char === '}') depth--
      }
      if (depth) throw new TypeError('邮件合并嵌套字段缺少结束括号。')
      result.push({ text: '', code: instruction.slice(start, index - 1) }); continue
    }
    let text = ''
    if (first === '"') {
      let closed = false
      while (index < instruction.length) {
        const char = instruction[index++]!
        if (char === '"') { closed = true; break }
        text += char === '\\' && ['"', '\\'].includes(instruction[index] ?? '') ? instruction[index++]! : char
      }
      if (!closed) throw new TypeError('邮件合并字段的引号未闭合。')
    } else {
      text = first
      while (index < instruction.length && !/\s/.test(instruction[index]!)) text += instruction[index++]!
    }
    result.push({ text, ...(first === '"' ? { quoted: true } : {}) })
  }
  return result
}

export function documentMailMergeFieldInstruction(name: string): string {
  if (typeof name !== 'string' || !name.trim() || name.length > 256 || /[\u0000-\u001f]/.test(name)) throw new TypeError('合并字段名称无效。')
  return `MERGEFIELD "${name.replaceAll('\\', '\\\\').replaceAll('"', '\\"')}"`
}

function scalar(value: DocumentMailMergeValue): string { return value === null ? '' : String(value) }
function wildcardMatch(value: string, pattern: string, locale: string): boolean {
  const text = [...value.toLocaleLowerCase(locale)], mask = [...pattern.toLocaleLowerCase(locale)]
  let position = 0, index = 0, star = -1, retry = 0, steps = 0
  while (position < text.length) {
    if (++steps > 2_000_000) throw new RangeError('邮件合并通配比较超过计算预算。')
    if (mask[index] === '?' || mask[index] === text[position]) { position++; index++ }
    else if (mask[index] === '*') { star = index++; retry = position }
    else if (star >= 0) { index = star + 1; position = ++retry }
    else return false
  }
  while (mask[index] === '*') index++
  return index === mask.length
}
function compare(left: string, operator: string, right: string, locale: string): boolean {
  let order: number
  if (left.trim() && right.trim() && Number.isFinite(Number(left)) && Number.isFinite(Number(right))) order = Number(left) - Number(right)
  else order = left.toLocaleLowerCase(locale).localeCompare(right.toLocaleLowerCase(locale), locale)
  if ((operator === '=' || operator === '<>') && /[*?]/.test(right)) {
    const match = wildcardMatch(left, right, locale)
    return operator === '=' ? match : !match
  }
  if (operator === '=') return order === 0
  if (operator === '<>') return order !== 0
  if (operator === '>') return order > 0
  if (operator === '<') return order < 0
  if (operator === '>=') return order >= 0
  if (operator === '<=') return order <= 0
  throw new TypeError('IF 字段的比较运算符无效。')
}

/** Recipient insertion/preview follows ONLYOFFICE MailMergeSettings. Word field
 * expressions reuse the project's number/date pictures; no SDK engine is loaded. */
export function evaluateDocumentMailMergeField(field: MergeField, context: DocumentMailMergeEvaluation): string | undefined {
  const kind = field.field.toUpperCase()
  if (!mergeFieldKinds.has(kind)) return undefined
  const locale = field.language ?? context.locale ?? 'en-US'
  const code = documentMailMergeNativeCode(field)
  return code ? evaluateNativeMergeInstruction(code, context, locale, 0, kind)
    : evaluateMergeInstruction(field.instruction ?? field.field, kind, context, locale, 0)
}

function evaluateMergeInstruction(instruction: string, expectedKind: string | undefined, context: DocumentMailMergeEvaluation,
  locale: string, depth: number, nativeOperand?: (index: number, depth: number) => string): string | undefined {
  if (depth > 32) throw new RangeError('邮件合并嵌套字段超过 32 层。')
  const parts = tokens(instruction), kind = parts.shift()?.text.toUpperCase()
  if (expectedKind && kind !== expectedKind) throw new TypeError('邮件合并字段类型与指令不一致。')
  if (!kind || !mergeFieldKinds.has(kind)) return undefined
  const valueOf = (token: Token | undefined): string => {
    if (!token) throw new TypeError('邮件合并字段缺少参数。')
    if (token.code !== undefined) {
      const value = evaluateMergeInstruction(token.code, undefined, context, locale, depth + 1, nativeOperand)
      if (value === undefined) throw new TypeError('邮件合并条件包含暂未支持的嵌套字段。')
      return value
    }
    return nativeOperand ? token.text.replace(/\u0000(\d+)\u0000/gu, (_marker, index: string) => nativeOperand(Number(index), depth + 1)) : token.text
  }
  let result: string, before = '', after = ''
  if (kind === 'MERGEFIELD') {
    const name = valueOf(parts.shift()), column = context.data.fields.findIndex(field => field.toLocaleLowerCase('en-US') === name.toLocaleLowerCase('en-US'))
    if (column < 0) throw new RangeError(`数据源中不存在字段：${name}`)
    const row = context.data.records[context.recordIndex]
    if (!row) throw new RangeError('邮件合并记录已不存在。')
    result = scalar(row[column]!)
  } else if (kind === 'IF') {
    const left = valueOf(parts.shift()), operator = valueOf(parts.shift()), right = valueOf(parts.shift())
    const whenTrue = parts.shift(), next = parts[0]
    const whenFalse = next && (next.quoted || next.code !== undefined || !next.text.startsWith('\\')) ? parts.shift() : { text: '' }
    result = valueOf(compare(left, operator, right, locale) ? whenTrue : whenFalse)
  } else result = String(kind === 'MERGESEQ' ? context.sequence : context.recordIndex + 1)
  while (parts.length) {
    const switchName = valueOf(parts.shift()).toLowerCase()
    if (switchName === '\\m' || switchName === '\\v') throw new TypeError('映射字段或竖向格式需要对应的数据映射设置。')
    const argument = valueOf(parts.shift())
    if (switchName === '\\b') before = argument
    else if (switchName === '\\f') after = argument
    else if (switchName === '\\#') {
      if (result && !Number.isFinite(Number(result))) throw new TypeError('邮件合并数字格式需要数字值。')
      if (result) result = documentFieldNumberPicture(Number(result), argument, locale)
    } else if (switchName === '\\@') {
      if (result) {
        const date = new Date(result), formatted = formatDocumentDateTimePicture(argument, locale, date)
        if (formatted === undefined) throw new TypeError('邮件合并日期值或日期格式无效。')
        result = formatted
      }
    } else if (switchName === '\\*') {
      const transform = argument.toUpperCase()
      if (transform === 'UPPER') result = result.toLocaleUpperCase(locale)
      else if (transform === 'LOWER') result = result.toLocaleLowerCase(locale)
      else if (transform === 'FIRSTCAP') result = result.replace(/\p{L}/u, character => character.toLocaleUpperCase(locale))
      else if (transform === 'CAPS') result = result.toLocaleLowerCase(locale).replace(/(^|[^\p{L}\p{N}])(\p{L})/gu, (_all, prefix: string, character: string) => prefix + character.toLocaleUpperCase(locale))
      else if (!['MERGEFORMAT', 'CHARFORMAT'].includes(transform)) throw new TypeError(`邮件合并字段格式尚未支持：${argument}`)
    } else throw new TypeError(`邮件合并字段开关尚未支持：${switchName}`)
  }
  return result ? before + result + after : ''
}

/** OOXML instructions use real nested field delimiters. Keep each operand
 * opaque until the outer field selects it; its text cannot change the syntax. */
function documentMailMergeNativeCode(field: MergeField): OfficeNativeFieldCode | undefined {
  const source = field.metadata?.source as Record<string, unknown> | undefined
  if (source?.instruction !== undefined && source.instruction !== field.instruction) return
  const packet = documentFieldInstructionPacket(field.metadata)
  const xml = packet?.parts.map(part => part.xml).join('') ?? (typeof source?.instructionXml === 'string' ? source.instructionXml : '')
  return xml ? readOfficeNativeFieldCode(xml, source?.instructionNamespaces as Record<string, unknown> | undefined) : undefined
}

function evaluateNativeMergeInstruction(code: OfficeNativeFieldCode, context: DocumentMailMergeEvaluation, locale: string,
  depth: number, expectedKind?: string): string | undefined {
  const nested: OfficeNativeFieldCode[] = []
  const instruction = code.parts.map(part => {
    if (typeof part === 'string') return part
    // NUL cannot occur in an XML 1.0 text node. It remains internal to the
    // lexer; recipient values are returned directly and never retokenized.
    return `\u0000${nested.push(part) - 1}\u0000`
  }).join('')
  return evaluateMergeInstruction(instruction, expectedKind, context, locale, depth, (index, nextDepth) => {
    const child = nested[index]
    if (!child) throw new TypeError('原生邮件合并字段的嵌套操作数无效。')
    if (child.locked) return child.cachedResult ?? ''
    const value = evaluateNativeMergeInstruction(child, context, locale, nextDepth)
    if (value === undefined) throw new TypeError('IF 条件包含尚未支持的原生嵌套字段。')
    return value
  })
}
