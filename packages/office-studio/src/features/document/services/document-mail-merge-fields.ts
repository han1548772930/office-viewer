import type { DocumentTextField } from '../model/document-text-fields'
import { documentFieldNumberPicture } from '../model/document-field-number-picture'
import { formatDocumentDateTimePicture } from './document-date-time-field'
import type { DocumentMailMergeData, DocumentMailMergeValue } from './document-mail-merge-data'

export interface DocumentMailMergeEvaluation { data: DocumentMailMergeData; recordIndex: number; sequence: number; locale?: string }
type Token = { text: string; code?: string }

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
    result.push({ text })
  }
  return result
}

export function documentMailMergeFieldInstruction(name: string): string {
  if (typeof name !== 'string' || !name.trim() || name.length > 256 || /[\u0000-\u001f]/.test(name)) throw new TypeError('合并字段名称无效。')
  return `MERGEFIELD "${name.replaceAll('\\', '\\\\').replaceAll('"', '\\"')}"`
}

function scalar(value: DocumentMailMergeValue): string { return value === null ? '' : String(value) }
function compare(left: string, operator: string, right: string, locale: string): boolean {
  let order: number
  if (left.trim() && right.trim() && Number.isFinite(Number(left)) && Number.isFinite(Number(right))) order = Number(left) - Number(right)
  else order = left.toLocaleLowerCase(locale).localeCompare(right.toLocaleLowerCase(locale), locale)
  if ((operator === '=' || operator === '<>') && /[*?]/.test(right)) {
    const expression = right.replace(/[.+^${}()|[\]\\]/g, '\\$&').replaceAll('*', '.*').replaceAll('?', '.')
    const match = new RegExp(`^${expression}$`, 'iu').test(left)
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

/** Fixed ONLYOFFICE field switches: web-apps MailMergeSettings and SDK merge
 * fields. Evaluation uses the project's existing Word number/date pictures. */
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
    const whenTrue = parts.shift(), whenFalse = parts.shift()
    result = valueOf(compare(left, operator, right, locale) ? whenTrue : whenFalse)
  } else result = String(kind === 'MERGESEQ' ? context.sequence : context.recordIndex + 1)
  while (parts.length) {
    const switchName = valueOf(parts.shift()).toLowerCase()
    if (switchName === '\\m' || switchName === '\\v') continue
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
