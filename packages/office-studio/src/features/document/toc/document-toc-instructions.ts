import type { DocumentTextField } from '../model/document-text-fields'
import { resolveDocumentPageFieldResult } from '../model/document-page-field-result'
import { numberingOrdinal } from '../model/document-numbering-format'
import { assertDocumentFieldNumberPicture, documentFieldNumberPicture, type DocumentNumberedItemResolver } from '../model/document-field-number-picture'

/** Instruction operands are not visible TOC page results or numbered-item sources. */
export function documentTocPageResultField(field: DocumentTextField): boolean {
  const source = field.metadata?.source
  return field.field.toUpperCase() === 'PAGEREF' && !(source && typeof source === 'object' && !Array.isArray(source)
    && (source as Record<string, unknown>).nestedInInstruction === true)
}

/** Field codes are parsed independently from their visible result caches. */
export function documentTocInstructionTokens(instruction: string): string[] | undefined {
  const tokens: string[] = []; let offset = 0
  while (offset < instruction.length) {
    if (/\s/.test(instruction[offset]!)) { offset++; continue }
    if (instruction[offset] !== '"') {
      const start = offset
      while (offset < instruction.length && !/\s/.test(instruction[offset]!)) offset++
      tokens.push(instruction.slice(start, offset)); continue
    }
    offset++; let value = '', closed = false
    while (offset < instruction.length) {
      const character = instruction[offset++]!
      if (character === '"') { closed = true; break }
      if (character === '\\' && (instruction[offset] === '"' || instruction[offset] === '\\')) value += instruction[offset++]!
      else value += character
    }
    if (!closed || offset < instruction.length && !/\s/.test(instruction[offset]!)) return undefined
    tokens.push(value)
  }
  return tokens
}

export interface DocumentTocPageLocation { pageIndex: number; pageNumber: number; position: number }
export type DocumentTocPageLocations = Readonly<Record<string, DocumentTocPageLocation>>
export interface DocumentTocPageReference { target?: string; relative: boolean; formats: string[]; numberPicture?: string;
  formatOperations?: Array<{ kind: 'general' | 'numberPicture'; value: string }>; reason?: string }
const numberFormats = new Set(['ARABIC', 'ARABICDASH', 'ROMAN', 'ALPHABETIC', 'HEX', 'ORDINAL', 'CARDTEXT', 'ORDTEXT', 'UPPER', 'LOWER', 'CAPS', 'FIRSTCAP', 'MERGEFORMAT', 'CHARFORMAT'])

export function assertDocumentTocPageLocations(value: DocumentTocPageLocations): void {
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.values(value).some(location => !location || typeof location !== 'object' || Array.isArray(location)
    || !Number.isSafeInteger(location.pageIndex) || location.pageIndex < 0 || !Number.isSafeInteger(location.pageNumber) || location.pageNumber < 1
    || !Number.isSafeInteger(location.position) || location.position < 0)) throw new TypeError('目录布局物理页位置无效。')
}

export function documentTocPageReference(field: Pick<DocumentTextField, 'instruction' | 'language'>): DocumentTocPageReference {
  const tokens = documentTocInstructionTokens(field.instruction ?? ''), result: DocumentTocPageReference = { relative: false, formats: [] }
  if (!tokens || tokens[0]?.toUpperCase() !== 'PAGEREF' || !tokens[1] || tokens[1].startsWith('\\')) return { ...result, reason: '原生目录的 PAGEREF 目标尚未解析。' }
  result.target = tokens[1]
  const operations: NonNullable<DocumentTocPageReference['formatOperations']> = []
  for (let index = 2; index < tokens.length; index++) {
    const token = tokens[index]!.toLowerCase()
    if (token === '\\h') continue
    if (token === '\\p') { result.relative = true; continue }
    if (token === '\\#' && tokens[index + 1] && !tokens[index + 1]!.startsWith('\\') && result.numberPicture === undefined) {
      const picture = tokens[++index]!
      try { assertDocumentFieldNumberPicture(picture, field.language); result.numberPicture = picture; operations.push({ kind: 'numberPicture', value: picture }) }
      catch { result.reason = '原生 PAGEREF 的数字图片格式无效。'; break }
      continue
    }
    if (token === '\\*' && numberFormats.has(tokens[index + 1]?.toUpperCase() ?? '')) {
      const format = tokens[++index]!; result.formats.push(format); operations.push({ kind: 'general', value: format }); continue
    }
    result.reason = '原生 PAGEREF 指令包含无效的数字格式或参数。'; break
  }
  if (result.numberPicture !== undefined) result.formatOperations = operations
  return result
}

/** Numeric switches share PAGE's ordinal formatter; the physical page decides
 * relative references even when two sections restart their logical labels. */
export function documentTocPageReferenceResult(field: Pick<DocumentTextField, 'instruction' | 'language'> | undefined, number: number,
  target?: DocumentTocPageLocation, origin?: DocumentTocPageLocation, numberedItem?: DocumentNumberedItemResolver): string {
  if (!Number.isSafeInteger(number) || number < 1) throw new RangeError('目录页码必须是正安全整数。')
  if (!field?.instruction?.trim()) return String(number)
  const parsed = documentTocPageReference(field)
  if (parsed.reason) throw new RangeError(parsed.reason)
  const result = documentTocFormattedNumber(field, parsed, number, numberedItem)
  if (!parsed.relative) return result
  if (!target || !origin) throw new RangeError('相对 PAGEREF 需要当前目标和字段的物理分页位置。')
  const chinese = field.language?.toLowerCase().startsWith('zh') === true
  if (target.pageIndex === origin.pageIndex) return target.position < origin.position ? chinese ? '上方' : 'above' : chinese ? '下方' : 'below'
  return chinese ? `第 ${result} 页` : `on page ${result}`
}

/** Shared formatter also decodes a real SEQ result; sequence zero is allowed
 * without relaxing PAGEREF's positive page-number contract. */
export function documentTocFormattedNumber(field: Pick<DocumentTextField, 'language'>, parsed: DocumentTocPageReference,
  number: number, numberedItem?: DocumentNumberedItemResolver): string {
  if (!Number.isSafeInteger(number) || number < 0 || parsed.reason) throw new RangeError(parsed.reason ?? '字段编号必须是非负安全整数。')
  let result = String(number)
  for (const operation of parsed.formatOperations ?? parsed.formats.map(value => ({ kind: 'general' as const, value }))) {
    if (operation.kind === 'numberPicture') { result = documentFieldNumberPicture(number, operation.value, field.language, numberedItem); continue }
    const format = operation.value
    const key = format.toUpperCase()
    if (key === 'HEX') result = number.toString(16).toUpperCase()
    else if (key === 'ORDINAL' || key === 'CARDTEXT' || key === 'ORDTEXT') {
      const ordinal = numberingOrdinal(number, key === 'ORDINAL' ? 'ordinal' : key === 'CARDTEXT' ? 'cardinalText' : 'ordinalText')
      if (!ordinal.recognized) throw new RangeError('目录页码格式没有返回有效结果。')
      result = ordinal.text
    } else if (key === 'UPPER') result = result.toUpperCase()
    else if (key === 'LOWER') result = result.toLowerCase()
    else if (key === 'FIRSTCAP') result = result.replace(/\p{L}/u, character => character.toUpperCase())
    else if (key === 'CAPS') result = result.replace(/(^|[^\p{L}])\p{L}/gu, word => word.toUpperCase())
    else if (key !== 'MERGEFORMAT' && key !== 'CHARFORMAT') result = resolveDocumentPageFieldResult({ field: 'PAGE', instruction: `PAGE \\* ${format}`, cachedResult: result }, number)
  }
  return result
}
