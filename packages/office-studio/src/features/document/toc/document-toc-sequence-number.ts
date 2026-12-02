import type { DocumentTextField } from '../model/document-text-fields'
import { documentFieldNumberPictureItems, documentFieldNumberPictureTruncatesInteger } from '../model/document-field-number-picture'
import { documentTocFormattedNumber, documentTocInstructionTokens, documentTocPageReference } from './document-toc-instructions'

const invalid = (): never => { throw new RangeError('数字图片格式引用的 SEQ 当前编号无法无歧义映射。') }
const numbers = new Map(['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten', 'eleven', 'twelve', 'thirteen', 'fourteen', 'fifteen', 'sixteen', 'seventeen', 'eighteen', 'nineteen'].map((word, index) => [word, index]))
const tens = new Map(['twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety'].map((word, index) => [word, (index + 2) * 10]))
const scales = new Map<string, number>([['thousand', 1e3], ['million', 1e6], ['billion', 1e9], ['trillion', 1e12], ['quadrillion', 1e15]])
const ordinals: Readonly<Record<string, string>> = { zeroth: 'zero', first: 'one', second: 'two', third: 'three', fifth: 'five', eighth: 'eight', ninth: 'nine', twelfth: 'twelve' }

function englishNumber(result: string): number | undefined {
  const words = result.toLowerCase().split(/[\s-]+/), last = words.at(-1)!
  words[words.length - 1] = ordinals[last] ?? (last.endsWith('ieth') ? last.slice(0, -4) + 'y' : last.endsWith('th') ? last.slice(0, -2) : last)
  let total = 0, group = 0
  for (const word of words) {
    if (numbers.has(word)) group += numbers.get(word)!
    else if (tens.has(word)) group += tens.get(word)!
    else if (word === 'hundred') group *= 100
    else if (scales.has(word)) { total += group * scales.get(word)!; group = 0 }
    else return
    if (!Number.isSafeInteger(total + group)) return
  }
  return total + group
}
function romanNumber(result: string): number | undefined {
  if (!/^[ivxlcdm]+$/i.test(result)) return
  const values: Readonly<Record<string, number>> = { i: 1, v: 5, x: 10, l: 50, c: 100, d: 500, m: 1000 }
  let total = 0
  for (let index = 0; index < result.length; index++) {
    const value = values[result[index]!.toLowerCase()]!, next = values[result[index + 1]?.toLowerCase() ?? ''] ?? 0
    total += next > value ? -value : value
  }
  return total
}

/** Decode the current visible result through the same numeric formatter used
 * by PAGEREF. This does not recompute SEQ, trust a stale cache or infer digits
 * deliberately removed by an integer x picture. Word's numbered-item picture
 * always inserts the underlying number using Arabic numerals. */
export function documentTocSequenceNumber(field: DocumentTextField, visibleResult: string): string {
  if (visibleResult.length > 4096 || (field.instruction?.length ?? 0) > 32768) invalid()
  const tokens = documentTocInstructionTokens(field.instruction ?? ''), format = ['PAGEREF', '"_CurrentSequence"']
  if (!tokens || tokens[0]?.toUpperCase() !== 'SEQ' || !tokens[1] || tokens[1].startsWith('\\')) invalid()
  for (let index = 2; index < tokens.length; index++) {
    const key = tokens[index]!.toLowerCase()
    if (key === '\\c' || key === '\\n' || key === '\\h') continue
    if (key === '\\r' || key === '\\s') {
      const value = tokens[++index]
      if (!value || !/^\d+$/.test(value) || !Number.isSafeInteger(Number(value)) || key === '\\s' && (Number(value) < 1 || Number(value) > 9)) invalid()
      continue
    }
    if (key === '\\*' || key === '\\#') {
      const value = tokens[++index]
      if (!value || value.startsWith('\\')) invalid()
      format.push(key, JSON.stringify(value)); continue
    }
    invalid()
  }
  const reference = documentTocPageReference({ instruction: format.join(' '), language: field.language })
  if (reference.reason || reference.numberPicture !== undefined && (documentFieldNumberPictureItems(reference.numberPicture, field.language).length
    || documentFieldNumberPictureTruncatesInteger(reference.numberPicture, field.language))) invalid()
  const result = visibleResult.trim()
  if (!result) invalid()
  const candidates = new Set<number>()
  const add = (value: number | undefined) => { if (value !== undefined && Number.isSafeInteger(value) && value >= 0) candidates.add(value) }
  const parts = new Intl.NumberFormat(field.language ?? 'en-US').formatToParts(1234.5), group = parts.find(part => part.type === 'group')?.value
  const escaped = group?.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  const groups = result.match(new RegExp(escaped ? `\\d+(?:${escaped}\\d+)*` : '\\d+', 'g')) ?? []
  if (groups.length > 64) invalid()
  groups.forEach(value => add(Number(group ? value.split(group).join('') : value)))
  if (reference.formats.some(value => value.toUpperCase() === 'ROMAN')) add(romanNumber(result))
  if (reference.formats.some(value => value.toUpperCase() === 'ALPHABETIC') && /^([a-z])\1*$/i.test(result)) add((result.length - 1) * 26 + result[0]!.toUpperCase().charCodeAt(0) - 64)
  if (reference.formats.some(value => value.toUpperCase() === 'HEX') && /^[\da-f]+$/i.test(result)) add(Number.parseInt(result, 16))
  if (reference.formats.some(value => value.toUpperCase() === 'CARDTEXT' || value.toUpperCase() === 'ORDTEXT')) add(englishNumber(result))
  const proved = [...candidates].filter(value => {
    try { return documentTocFormattedNumber(field, reference, value).trim() === result } catch { return false }
  })
  if (proved.length !== 1) invalid()
  return String(proved[0]!)
}
