export interface DocumentCodeDecimalFormat { separator: string; group: string }

const formats = new Map<string, DocumentCodeDecimalFormat>()

/** Derived platform locale, matching the host's number symbols; never author data. */
export function documentCodeDecimalFormat(locale?: string): DocumentCodeDecimalFormat {
  const key = locale ?? ''
  const cached = formats.get(key)
  if (cached) return cached
  const parts = new Intl.NumberFormat(locale).formatToParts(12345.6)
  const result = { separator: parts.find(part => part.type === 'decimal')?.value ?? '.', group: parts.find(part => part.type === 'group')?.value ?? '' }
  if (formats.size >= 32) formats.clear()
  formats.set(key, result)
  return result
}

/** UTF-16 anchor: first decimal separator, otherwise after the first numerical value. */
export function documentCodeDecimalAnchor(text: string, format: DocumentCodeDecimalFormat): number {
  const explicit = format.separator ? text.indexOf(format.separator) : -1
  if (explicit >= 0) return explicit
  const first = /\p{Nd}/u.exec(text)
  if (!first) return text.length
  let offset = first.index
  while (offset < text.length) {
    const point = String.fromCodePoint(text.codePointAt(offset)!)
    if (/\p{Nd}/u.test(point)) { offset += point.length; continue }
    if (format.group && text.startsWith(format.group, offset)) {
      const next = offset + format.group.length, following = text.codePointAt(next)
      if (following !== undefined && /\p{Nd}/u.test(String.fromCodePoint(following))) { offset = next; continue }
    }
    break
  }
  return offset
}
