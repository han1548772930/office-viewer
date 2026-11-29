export interface DocumentTextMatchingOptions { caseSensitive?: boolean; wholeWord?: boolean; locale?: string }

/** The same literal/Unicode whole-word semantics serve API, fallback and Worker. */
export function createDocumentTextSearcher(query: string, options: DocumentTextMatchingOptions = {}) {
  if (typeof query !== 'string' || query.length > 32768) throw new TypeError('查找文本必须为不超过 32768 个 UTF-16 单位的字符串。')
  const expression = new RegExp(query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), options.caseSensitive ? 'gu' : 'giu')
  const segmenter = options.wholeWord ? new Intl.Segmenter(options.locale, { granularity: 'word' }) : undefined
  return function* (text: string, from = 0, to = text.length): Generator<{ start: number; end: number }> {
    if (!query) return
    const wordStarts = new Set<number>(), wordEnds = new Set<number>()
    if (segmenter) for (const segment of segmenter.segment(text)) {
      if (!segment.isWordLike) continue
      wordStarts.add(segment.index); wordEnds.add(segment.index + segment.segment.length)
    }
    expression.lastIndex = from
    for (const match of text.matchAll(expression)) {
      const end = match.index + match[0].length
      if (end > to) break
      if (segmenter && (!wordStarts.has(match.index) || !wordEnds.has(end))) continue
      yield { start: match.index, end }
    }
  }
}

export function assertDocumentTextSearchScope(text: string, from: number, to: number): void {
  if (typeof text !== 'string' || !Number.isSafeInteger(from) || !Number.isSafeInteger(to)
    || from < 0 || to < from || to > text.length || !textBoundary(text, from) || !textBoundary(text, to)) {
    throw new RangeError('查找文字范围的 UTF-16 边界无效。')
  }
}
const textBoundary = (text: string, offset: number) => offset === 0 || offset === text.length
  || !(text.charCodeAt(offset - 1) >= 0xd800 && text.charCodeAt(offset - 1) <= 0xdbff
    && text.charCodeAt(offset) >= 0xdc00 && text.charCodeAt(offset) <= 0xdfff)
