/* Copyright (C) Ascensio System SIA 2009-2026. All rights reserved.
 * Adapted from ONLYOFFICE Word SDK 9.4.0 build 129, AscWord.KYa/FGf:
 * onlyoffice-web-comp@99dbe255893b82fba46b82b337c571eb7d41f668,
 * public/packages/onlyoffice/9.4.0-develop/sdkjs/word/sdk-all.js:12234-12243.
 * Dependencies removed: Asc globals, custom Unicode iterator, binary IO.
 * Changes: typed immutable properties, explicit partial/complete validation,
 * stable diagnostics and bounded masks. See third_party/onlyoffice-text-form. */
import type { DocumentContentControlTextForm, DocumentTextFormFormat } from '../../../domain/model'

type MaskToken = { type: 'literal'; value: string } | { type: 'digit' | 'letter' | 'alphanumeric' | 'any' }
const digit = (value: string) => /^[0-9]$/.test(value)
const letter = (value: string) => /^\p{L}$/u.test(value)

/** 9 = ASCII digit; a/A = Unicode letter; O = either; X = any code point.
 * Backslash quotes the next character; a trailing backslash adds no token. */
export function documentTextFormMask(mask: string): MaskToken[] {
  const characters = [...mask], result: MaskToken[] = []
  for (let index = 0; index < characters.length; index++) {
    const value = characters[index]!
    if (value === '\\') { if (++index < characters.length) result.push({ type: 'literal', value: characters[index]! }); continue }
    result.push(value === '9' ? { type: 'digit' } : value === 'a' || value === 'A' ? { type: 'letter' }
      : value === 'O' ? { type: 'alphanumeric' } : value === 'X' ? { type: 'any' } : { type: 'literal', value })
  }
  return result
}
const matches = (token: MaskToken, value: string) => token.type === 'literal' ? token.value === value
  : token.type === 'digit' ? digit(value) : token.type === 'letter' ? letter(value)
    : token.type === 'alphanumeric' ? digit(value) || letter(value) : true

export function formatDocumentTextFormMask(value: string, mask: string): string {
  const tokens = documentTextFormMask(mask), source = [...value], result: string[] = []
  if (!tokens.length || !source.length) return value
  let consumed = 0
  for (const token of tokens) {
    if (consumed < source.length && matches(token, source[consumed]!)) result.push(source[consumed++]!)
    else if (token.type === 'literal') result.push(token.value)
    else break
  }
  // Preserve all authored characters. The SDK's full-mask shortcut truncates
  // overflow; this adapter leaves it for validation instead of dropping data.
  return consumed === source.length ? result.join('') : value
}

export function validateDocumentTextFormProperties(value: DocumentContentControlTextForm): void {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('文本表单属性必须为对象。')
  if (Object.keys(value).some(key => !['maxCharacters', 'format', 'comb'].includes(key))) throw new TypeError('文本表单属性包含未知字段。')
  if (value.maxCharacters !== undefined && (!Number.isSafeInteger(value.maxCharacters) || value.maxCharacters < -1 || value.maxCharacters > 1_000_000))
    throw new RangeError('表单最大字符数必须为 -1 到 1000000 的整数。')
  const comb = value.comb
  if (comb !== undefined) {
    if (!comb || typeof comb !== 'object' || Array.isArray(comb)
      || Object.keys(comb).some(key => !['widthTwips', 'widthRule', 'placeholderSymbol', 'placeholderFont', 'border'].includes(key))) throw new TypeError('方格文本属性无效。')
    if (comb.widthTwips !== undefined && (!Number.isSafeInteger(comb.widthTwips) || Math.abs(comb.widthTwips) > 31680)) throw new RangeError('方格宽度超出范围。')
    if (comb.widthRule !== undefined && !['auto', 'atLeast', 'exact'].includes(comb.widthRule)) throw new TypeError('方格宽度规则无效。')
    if (comb.placeholderSymbol !== undefined && (typeof comb.placeholderSymbol !== 'string' || [...comb.placeholderSymbol].length > 1 || /[\r\n\t\u0000]/.test(comb.placeholderSymbol))) throw new TypeError('方格占位符必须为单个可显示字符。')
    if (comb.placeholderFont !== undefined && (typeof comb.placeholderFont !== 'string' || /[\r\n\u0000]/.test(comb.placeholderFont))) throw new TypeError('方格占位字体无效。')
    if (comb.border !== undefined) {
      const border = comb.border
      if (!border || typeof border !== 'object' || Array.isArray(border) || Object.keys(border).some(key => !['color', 'widthPt', 'style'].includes(key))) throw new TypeError('方格边框属性无效。')
      if (border.widthPt !== undefined && (!Number.isFinite(border.widthPt) || border.widthPt < 0 || border.widthPt > 12)) throw new RangeError('方格边框宽度超出范围。')
      if (border.color !== undefined && border.color !== 'auto' && !/^#?[\da-f]{6}$/i.test(border.color)) throw new TypeError('方格边框颜色无效。')
      if (border.style !== undefined && !['none', 'solid', 'dashed', 'dotted', 'double'].includes(border.style)) throw new TypeError('方格边框样式无效。')
    }
  }
  const format = value.format
  if (format === undefined) return
  if (!format || typeof format !== 'object' || Array.isArray(format)
    || !['none', 'digit', 'letter', 'mask', 'regExp'].includes(format.type)
    || Object.keys(format).some(key => !['type', 'value', 'symbols'].includes(key))) throw new TypeError('文本表单格式无效。')
  for (const key of ['value', 'symbols'] as const) if (format[key] !== undefined && (typeof format[key] !== 'string' || format[key]!.length > 4096))
    throw new RangeError('文本表单格式参数必须为不超过 4096 个 UTF-16 单元的文本。')
  if (format.type === 'mask' || format.type === 'regExp') {
    const pattern = format.value
    if (typeof pattern !== 'string') throw new TypeError('掩码或正则格式必须提供规则。')
    if (format.type === 'regExp') new RegExp(pattern)
  }
}

export function documentTextFormMaximumCharacters(form: DocumentContentControlTextForm): number | undefined {
  if (form.format?.type === 'mask') return documentTextFormMask(form.format.value ?? '').length
  return form.maxCharacters !== undefined && form.maxCharacters > 0 ? form.maxCharacters : undefined
}

export function documentTextFormFormatAccepts(format: DocumentTextFormFormat | undefined, value: string, complete: boolean): boolean {
  if (!format) return true
  const characters = [...value], symbols = new Set(format.symbols ?? '')
  if (symbols.size && characters.some(character => !symbols.has(character))) return false
  if (format.type === 'digit') return characters.every(digit)
  if (format.type === 'letter') return characters.every(letter)
  // ONLYOFFICE permits intermediate mask/regexp edits; completion checks the
  // entire mask. RegExp keeps JavaScript search semantics, not implicit anchors.
  if (!complete) return true
  if (format.type === 'regExp') return new RegExp(format.value ?? '').test(value)
  if (format.type === 'mask') {
    const tokens = documentTextFormMask(format.value ?? '')
    return characters.length === tokens.length && characters.every((character, index) => matches(tokens[index]!, character))
  }
  return true
}

export function assertDocumentTextFormInput(form: DocumentContentControlTextForm | undefined, value: string): void {
  if (!form) return
  validateDocumentTextFormProperties(form)
  const maximum = documentTextFormMaximumCharacters(form)
  if (form.comb && maximum !== undefined && maximum <= 1000 && /[\r\n\u2028]/.test(value)) throw new RangeError('方格文本不支持多行输入。')
  if (maximum !== undefined && [...value].length > maximum) throw new RangeError('输入超过文本表单的最大字符数。')
  if (!documentTextFormFormatAccepts(form.format, value, false)) throw new RangeError('输入不符合文本表单的字符格式。')
}
