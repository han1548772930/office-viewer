type PictureToken = { kind: 'digit' | 'decimal' | 'group' | 'sign' | 'literal' | 'item'; value: string }
export type DocumentNumberedItemResolver = (name: string) => string | undefined
const invalid = (): never => { throw new RangeError('数字图片格式无效，或缺少对应的已编号项目。') }

function symbols(language?: string): { decimal: string; group: string } {
  const parts = new Intl.NumberFormat(language ?? 'en-US').formatToParts(1234.5)
  return { decimal: parts.find(part => part.type === 'decimal')?.value ?? '.', group: parts.find(part => part.type === 'group')?.value ?? ',' }
}
function sections(picture: string, language?: string): PictureToken[][] {
  if (!picture.trim() || picture.length > 4096) invalid()
  const { decimal, group } = symbols(language), result: PictureToken[][] = [[]]
  for (let index = 0; index < picture.length; index++) {
    const value = picture[index]!, output = result.at(-1)!
    if (value === "'" || value === '"' || value === '`') {
      const end = picture.indexOf(value, index + 1)
      if (end < 0) invalid()
      const text = picture.slice(index + 1, end)
      if (value === '`' && (!text.trim() || /[\u0000-\u001f]/.test(text))) invalid()
      output.push({ kind: value === '`' ? 'item' : 'literal', value: text }); index = end
    } else if (value === ';') {
      if (result.length === 3) invalid()
      result.push([])
    } else output.push({ kind: value === '0' || value === '#' || value.toLowerCase() === 'x' ? 'digit'
      : value === decimal ? 'decimal' : value === group ? 'group' : value === '+' || value === '-' ? 'sign' : 'literal', value })
  }
  for (const tokens of result) {
    const point = tokens.findIndex(token => token.kind === 'decimal')
    if (!tokens.length || tokens.filter(token => token.kind === 'decimal').length > 1
      || tokens.filter((token, index) => token.kind === 'digit' && point >= 0 && index > point).length > 20
      || tokens.some((token, index) => token.kind === 'group' && point >= 0 && index > point)) invalid()
  }
  return result
}
/** Word field pictures use spaces for absent # digits, unlike cell number
 * formats. Literal/section/SEQ tokens never change the source field result. */
export function assertDocumentFieldNumberPicture(picture: string, language?: string): void { sections(picture, language) }
export function documentFieldNumberPictureItems(picture: string, language?: string): string[] {
  return [...new Set(sections(picture, language).flat().filter(token => token.kind === 'item').map(token => token.value))]
}
/** Integer x masks deliberately lose source digits, so their visible result
 * cannot prove a referenced SEQ's original number. */
export function documentFieldNumberPictureTruncatesInteger(picture: string, language?: string): boolean {
  return sections(picture, language).some(tokens => {
    const point = tokens.findIndex(token => token.kind === 'decimal')
    return tokens.some((token, index) => token.kind === 'digit' && token.value.toLowerCase() === 'x' && (point < 0 || index < point))
  })
}
export function documentFieldNumberPicture(value: number, picture: string, language?: string, numberedItem?: DocumentNumberedItemResolver): string {
  if (!Number.isFinite(value) || Math.abs(value) > Number.MAX_SAFE_INTEGER) invalid()
  const choices = sections(picture, language), selected = value === 0 && choices.length === 3 ? 2 : value < 0 && choices.length >= 2 ? 1 : 0
  const tokens = choices[selected]!, point = tokens.findIndex(token => token.kind === 'decimal')
  const integer = tokens.flatMap((token, index) => token.kind === 'digit' && (point < 0 || index < point) ? [index] : [])
  const fraction = tokens.flatMap((token, index) => token.kind === 'digit' && point >= 0 && index > point ? [index] : [])
  if (fraction.length > 20 || tokens.some((token, index) => token.kind === 'group' && point >= 0 && index > point)) invalid()
  const [whole = '0', decimal = ''] = Math.abs(value).toFixed(fraction.length).split('.')
  let digits = whole === '0' && !integer.some(index => tokens[index]!.value === '0') ? '' : whole
  let trim = -1
  integer.forEach((index, position) => { if (tokens[index]!.value.toLowerCase() === 'x') trim = position })
  const discardWhole = trim >= 0 && point === integer[trim]! + 1
  if (trim >= 0) digits = discardWhole ? '' : digits.slice(-(integer.length - trim))
  const output = tokens.map(token => token.kind === 'literal' ? token.value : token.kind === 'sign' ? token.value === '+' ? value < 0 ? '-' : '+' : value < 0 ? '-' : ' ' : '')
  for (let index = integer.length - 1; index >= 0; index--) {
    const target = integer[index]!, token = tokens[target]!
    if (trim >= 0 && (index < trim || discardWhole)) { output[target] = ''; continue }
    output[target] = digits ? digits.at(-1)! : token.value === '0' ? '0' : ' '
    digits = digits.slice(0, -1)
  }
  const groupIndices = tokens.flatMap((token, index) => token.kind === 'group' && (point < 0 || index < point) ? [index] : [])
  if (digits && integer.length) {
    const first = integer[Math.max(0, trim)]!, period = groupIndices.length ? integer.filter(index => index > groupIndices.at(-1)!).length : 0
    const leading = digits + output[first]!.trim()
    output[first] = period > 0 ? leading.replace(new RegExp(`\\B(?=(?:\\d{${period}})+(?!\\d))`, 'g'), tokens[groupIndices.at(-1)!]!.value) : leading
  } else if (digits && point >= 0) output[point] = digits
  for (const index of groupIndices) {
    if (integer.some(position => position < index && /\d/.test(output[position]!)) && integer.some(position => position > index && /\d/.test(output[position]!))) output[index] = tokens[index]!.value
  }
  const lastSignificant = decimal.search(/0*$/)
  fraction.forEach((index, position) => { output[index] = tokens[index]!.value === '0' || position < lastSignificant ? decimal[position] ?? '0' : ' ' })
  if (point >= 0 && fraction.length) output[point] += tokens[point]!.value
  for (let index = 0; index < tokens.length; index++) if (tokens[index]!.kind === 'item') {
    const item = numberedItem?.(tokens[index]!.value)
    if (item === undefined || item.length > 4096 || !/^\d+$/.test(item) || !Number.isSafeInteger(Number(item))) invalid()
    output[index] = String(Number(item))
  }
  const result = output.join('')
  if (result.length + (value < 0 && selected === 0 && !tokens.some(token => token.kind === 'sign') ? 1 : 0) > 4096) invalid()
  return value < 0 && selected === 0 && !tokens.some(token => token.kind === 'sign') ? '-' + result : result
}
