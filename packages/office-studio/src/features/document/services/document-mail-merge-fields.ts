import type { DocumentTextField } from '../model/document-text-fields'
import { documentFieldNumberPicture } from '../model/document-field-number-picture'
import { formatDocumentDateTimePicture } from './document-date-time-field'
import type { DocumentMailMergeData, DocumentMailMergeValue } from './document-mail-merge-data'
import { readOfficeNativeFieldCode, type OfficeNativeFieldCode } from '../../../platform/dom/document-field-code'
import { documentFieldInstructionPacket } from '../model/document-field-instruction-packet'

export interface DocumentMailMergeEvaluation { data: DocumentMailMergeData; recordIndex: number; sequence: number; locale?: string }
type Token = { text: string; code?: string; quoted?: boolean }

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
export function evaluateDocumentMailMergeField(field: Pick<DocumentTextField, 'field' | 'instruction' | 'language'>,
  context: DocumentMailMergeEvaluation, depth = 0): string | undefined {
  if (!['MERGEFIELD', 'MERGEREC', 'MERGESEQ', 'IF'].includes(field.field.toUpperCase())) return undefined
  if (depth > 32) throw new RangeError('邮件合并嵌套字段超过 32 层。')
  const parts = tokens(field.instruction ?? field.field), kind = parts.shift()?.text.toUpperCase(), locale = field.language ?? context.locale ?? 'en-US'
  if (kind !== field.field.toUpperCase()) throw new TypeError('邮件合并字段类型与指令不一致。')
  const valueOf = (token: Token | undefined): string => {
    if (!token) throw new TypeError('邮件合并字段缺少参数。')
    if (token.code !== undefined) {
      const value = evaluateDocumentMailMergeField({ field: /^\s*(\w+)/.exec(token.code)?.[1] ?? '', instruction: token.code, language: locale }, context, depth + 1)
      if (value === undefined) throw new TypeError('邮件合并条件包含暂未支持的嵌套字段。')
      return value
    }
    return token.text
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

/** Native IF operands are retained as XML field nodes, not part of the plain
 * outer instruction. Resolve them before evaluating the outer comparison. */
export function documentMailMergeNativeInstruction(field: DocumentTextField, context: DocumentMailMergeEvaluation): string | undefined {
  const source = field.metadata?.source as Record<string, unknown> | undefined
  const packet = documentFieldInstructionPacket(field.metadata)
  const xml = packet?.parts.map(part => part.xml).join('') ?? (typeof source?.instructionXml === 'string' ? source.instructionXml : '')
  if (!xml) return field.instruction
  if (source?.instruction !== undefined && source.instruction !== field.instruction) return field.instruction
  const tree = readOfficeNativeFieldCode(xml, source?.instructionNamespaces as Record<string, unknown> | undefined)
  const expand = (code: OfficeNativeFieldCode, depth: number): string => {
    if (depth > 32) throw new RangeError('邮件合并嵌套字段超过 32 层。')
    let result = '', quoted = false
    for (const part of code.parts) {
      if (typeof part === 'string') {
        result += part
        for (let index = 0; index < part.length; index++) {
          if (part[index] === '\\' && ['"', '\\'].includes(part[index + 1] ?? '')) index++
          else if (part[index] === '"') quoted = !quoted
        }
      } else {
        const instruction = expand(part, depth + 1), value = part.locked ? part.cachedResult ?? ''
          : evaluateDocumentMailMergeField({ field: /^\s*(\w+)/.exec(instruction)?.[1] ?? '', instruction, language: field.language }, context, depth + 1)
        if (value === undefined) throw new TypeError('IF 条件包含尚未支持的原生嵌套字段。')
        const escaped = value.replaceAll('\\', '\\\\').replaceAll('"', '\\"')
        result += quoted ? escaped : `"${escaped}"`
      }
    }
    return result
  }
  return expand(tree, 0)
}
