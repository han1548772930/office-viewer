import type { PdfOcrSpan } from '@office-studio/office-studio'

/** Use the recognizer's line only when every displayed word can be matched
 * in order. Never recover text from filtered or off-page words. */
export function recognizedPdfLine(source: string, words: PdfOcrSpan[]): PdfOcrSpan[] {
  if (words.length < 2 || source.length > 16384) return words
  const text = source.trim(), groups: PdfOcrSpan[] = []
  let cursor = 0
  for (const span of words) {
    const start = cursor
    while (text[cursor] === ' ' || text[cursor] === '\u3000') cursor++
    if (!text.startsWith(span.text, cursor)) return words
    const last = groups.at(-1)
    if (last && start === cursor) {
      const x = Math.min(last.x, span.x), y = Math.min(last.y, span.y)
      const right = Math.max(last.x + last.width, span.x + span.width)
      const bottom = Math.max(last.y + last.height, span.y + span.height)
      // Confidence is per word. A merged label has no measured score.
      groups[groups.length - 1] = { text: last.text + span.text, x, y, width: right - x, height: bottom - y,
        line: last.line, order: last.order }
    } else groups.push(start === cursor ? span : { ...span, text: text.slice(start, cursor) + span.text })
    cursor += span.text.length
  }
  return cursor === text.length ? groups : words
}
