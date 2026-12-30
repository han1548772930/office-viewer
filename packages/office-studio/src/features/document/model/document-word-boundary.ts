export interface DocumentWordBoundary {
  start: number
  end: number
}

function documentWordRanges(text: string): DocumentWordBoundary[] {
  const segmenter = new Intl.Segmenter(undefined, { granularity: 'word' })
  return Array.from(segmenter.segment(text))
    .filter(item => item.isWordLike)
    .map(item => ({ start: item.index, end: item.index + item.segment.length }))
}

/**
 * Matches Univer 1.6.3 `getWordBoundaryByIndex` with half-open `[start, end)` bounds
 * so double-clicking at the start of a word selects the word rather than the preceding space.
 */
export function documentWordBoundaryAt(text: string, offset: number): DocumentWordBoundary | undefined {
  if (!text.length || offset < 0) return undefined
  const clamped = Math.min(offset, text.length)
  const segments = Array.from(new Intl.Segmenter(undefined, { granularity: 'word' }).segment(text))
  const word = segments.find(item => item.isWordLike && clamped >= item.index && clamped < item.index + item.segment.length)
  if (word) return { start: word.index, end: word.index + word.segment.length }
  if (clamped === text.length) {
    const trailing = segments.find(item => item.isWordLike && item.index + item.segment.length === clamped)
    if (trailing) return { start: trailing.index, end: trailing.index + trailing.segment.length }
  }
  const fallback = segments.find(item => clamped >= item.index && clamped < item.index + item.segment.length)
    ?? segments.at(-1)
  return fallback ? { start: fallback.index, end: fallback.index + fallback.segment.length } : undefined
}

/**
 * Matches Univer 1.6.3 `getNextWordBoundaryOffset`:
 * left jumps to the previous word-like segment start (or 0),
 * right jumps to the next word-like segment end (or text.length).
 */
export function documentNextWordBoundaryOffset(text: string, offset: number, direction: 'left' | 'right'): number {
  if (offset < 0) return 0
  const ranges = documentWordRanges(text)
  if (direction === 'left') {
    for (let index = ranges.length - 1; index >= 0; index -= 1) {
      const range = ranges[index]!
      if (range.start < offset) return range.start
    }
    return 0
  }
  const target = ranges.find(range => range.end > offset)
  return target?.end ?? text.length
}
