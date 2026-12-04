import type { ParseData } from './types'
import type { ParseOptions } from './parse-value'
import { currencySymbols } from './constants'
import { defaultLocale, getLocale } from './locale'
import { parseExactDecimalInput } from '../../../shared/decimal-input.ts'
export { decimalInputKey, shiftDecimalInput } from '../../../shared/decimal-input.ts'

export function normalizeInputDigits(source: string): string {
  return source.replace(/[\u0660-\u0669\u06f0-\u06f9\uff10-\uff19]/g, digit => {
    const code = digit.charCodeAt(0)
    return String(code >= 0xff10 ? code - 0xff10 : code >= 0x06f0 ? code - 0x06f0 : code - 0x0660)
  })
}

const inputCurrencies = [...new Set([...currencySymbols, 'NT$', 'HK$', 'US$', 'CA$', 'A$', 'NZ$', 'R$', 'Rp', 'zł', '﷼'])]
  .sort((left, right) => right.length - left.length)
const isSpace = (value: string) => /^[\s\u00a0\u202f]$/.test(value)

export interface ParsedNumberInput extends ParseData<number> {
  kind: 'number' | 'grouped' | 'currency' | 'percent' | 'scientific'
}
export interface NumberInputOptions extends ParseOptions {
  /** Explicit import separators; omitted options preserve locale input rules. */
  decimalSeparator?: string
  groupSeparator?: string
}

/** Strict localized input; a rejected conversion keeps the complete original text in the editor model. */
export function parseNumber(value: string, options: NumberInputOptions = {}): ParsedNumberInput | null {
  const locale = getLocale(options.locale || '') ?? defaultLocale
  const decimal = options.decimalSeparator ?? locale.decimal
  const grouping = options.groupSeparator ?? locale.group
  if (decimal.length !== 1 || grouping.length > 1 || decimal === grouping) return null
  const source = normalizeInputDigits(value).trim()
  let first = 0, last = source.length, negative = false, explicitSign = false
  let parentheses = false, percent = false, currency = '', currencyTrailing = false
  const percentSigns = new Set(['%', '％', locale.percent])
  const positives = new Set(['+', locale.positive])
  const negatives = new Set(['-', '−', locale.negative])
  while (first < last) {
    const char = source[first]!
    const symbol = inputCurrencies.find(item => source.startsWith(item, first))
    if (isSpace(char)) first += 1
    else if (positives.has(char) || negatives.has(char)) {
      if (explicitSign || parentheses) return null
      explicitSign = true; negative = negatives.has(char); first += 1
    } else if (char === '(') {
      if (parentheses || explicitSign) return null
      parentheses = true; negative = true; first += 1
    } else if (percentSigns.has(char)) {
      if (percent) return null
      percent = true; first += 1
    } else if (symbol) {
      if (currency) return null
      currency = symbol; first += symbol.length
    } else break
  }
  let closed = false
  while (first < last) {
    const char = source[last - 1]!
    const symbol = inputCurrencies.find(item => source.slice(first, last).endsWith(item))
    if (isSpace(char)) last -= 1
    else if (char === ')') {
      if (!parentheses || closed) return null
      closed = true; last -= 1
    } else if (percentSigns.has(char)) {
      if (percent) return null
      percent = true; last -= 1
    } else if (symbol) {
      if (currency) return null
      currency = symbol; currencyTrailing = true; last -= symbol.length
    } else break
  }
  if (parentheses !== closed || currency && percent) return null
  const body = source.slice(first, last)
  const scientific = /^(.*?)[eE]([+-]?\d+)$/.exec(body)
  if (scientific && (currency || percent)) return null
  const mantissa = scientific ? scientific[1]! : body
  const decimalParts = mantissa.split(decimal)
  if (decimalParts.length > 2) return null
  const integer = decimalParts[0]!, fraction = decimalParts[1]
  if (fraction !== undefined && !/^\d*$/.test(fraction)) return null
  const groupingChars = new Set(options.groupSeparator === undefined
    ? [locale.group, ',', '.', '\u00a0', '\u202f', "'", '’', '٬'] : grouping ? [grouping] : [])
  groupingChars.delete(decimal)
  if (options.groupSeparator === undefined) {
    if (/^[\s\u00a0\u202f]$/.test(locale.group)) groupingChars.add(' ')
    else groupingChars.delete(' ')
  }
  const usedGroups = [...new Set([...integer].filter(char => groupingChars.has(char)))]
  if (usedGroups.length > 1) return null
  const group = usedGroups[0]
  let digits = integer
  if (group) {
    const groups = integer.split(group)
    if (!/^\d{1,3}$/.test(groups[0]!) || groups.slice(1).some(item => !/^\d{3}$/.test(item)) || fraction === '') return null
    digits = groups.join('')
  }
  if (!/^\d*$/.test(digits) || !digits && !fraction) return null
  const normalized = `${negative ? '-' : ''}${digits || '0'}${fraction === undefined ? '' : '.' + fraction}${scientific ? 'e' + scientific[2] : ''}`
  const number = parseExactDecimalInput(normalized, percent ? -2 : 0)
  if (number === null) return null
  const baseFormat = fraction ? '#,##0.00' : '#,##0'
  // Keep multi-character currency names literal while single symbols use the normal format token.
  const symbolFormat = currency.length > 1 ? `"${currency}"` : currency
  const z = scientific ? '0.00E+00' : percent ? fraction ? '0.00%' : '0%'
    : currency ? currencyTrailing ? baseFormat + symbolFormat : symbolFormat + baseFormat
    : group ? baseFormat : undefined
  const kind = scientific ? 'scientific' : percent ? 'percent' : currency ? 'currency' : group ? 'grouped' : 'number'
  return { v: number, kind, ...(z ? { z } : {}) }
}
