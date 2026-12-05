import { isDocumentTextBoundary } from '../model/document-story'

export type DocumentComparisonGranularity = 'word' | 'character'
export interface DocumentComparisonSpan { beforeStart: number; beforeEnd: number; afterStart: number; afterEnd: number }
interface Segment { segment: string; index: number }

// Behavior reference: ONLYOFFICE web-apps f79972a, ReviewChanges.js
// (ComparisonOptions.putWords). The alignment below is independent code and
// emits UTF-16 ranges for the existing document revision model.
const segmenters = {
  word: new Intl.Segmenter(undefined, { granularity: 'word' }),
  character: new Intl.Segmenter(undefined, { granularity: 'grapheme' }),
}

/** Trim the unchanged ends before allocating the alignment matrix. The command
 * shares the work budget across paragraphs and rejects over-budget alignment
 * without applying a coarse replacement to an otherwise unchanged span. */
export function documentComparisonSpans(before: string, after: string, granularity: DocumentComparisonGranularity,
  spend: (cells: number) => void): DocumentComparisonSpan[] {
  if (before === after) return []
  const segment = (value: string): Segment[] => Array.from(segmenters[granularity].segment(value), ({ segment, index }) => ({ segment, index }))
  const left = segment(before), right = segment(after)
  let start = 0, aEnd = left.length, bEnd = right.length
  while (start < aEnd && start < bEnd && left[start]!.segment === right[start]!.segment) start++
  while (aEnd > start && bEnd > start && left[aEnd - 1]!.segment === right[bEnd - 1]!.segment) { aEnd--; bEnd-- }
  const aOffset = (at: number) => left[at]?.index ?? before.length
  const bOffset = (at: number) => right[at]?.index ?? after.length
  const span = (a: number, b: number, aLast: number, bLast: number): DocumentComparisonSpan => ({ beforeStart: aOffset(a), beforeEnd: aOffset(aLast),
    afterStart: bOffset(b), afterEnd: bOffset(bLast) })
  if (aEnd === start || bEnd === start) return [span(start, start, aEnd, bEnd)]
  const width = bEnd - start + 1, cells = (aEnd - start + 1) * width
  spend(cells)
  const lengths = new Uint32Array(cells)
  const at = (a: number, b: number) => (a - start) * width + b - start
  for (let a = aEnd - 1; a >= start; a--) for (let b = bEnd - 1; b >= start; b--) {
    lengths[at(a, b)] = left[a]!.segment === right[b]!.segment ? 1 + lengths[at(a + 1, b + 1)]!
      : Math.max(lengths[at(a + 1, b)]!, lengths[at(a, b + 1)]!)
  }
  const spans: DocumentComparisonSpan[] = []
  let a = start, b = start, lastA = start, lastB = start
  const flush = () => { if (a !== lastA || b !== lastB) spans.push(span(lastA, lastB, a, b)) }
  while (a < aEnd && b < bEnd) {
    if (left[a]!.segment === right[b]!.segment) { flush(); lastA = ++a; lastB = ++b }
    else if (lengths[at(a + 1, b)]! >= lengths[at(a, b + 1)]!) a++
    else b++
  }
  a = aEnd; b = bEnd; flush()
  return spans
}

export function documentComparisonUtf16Range(text: string, start: number, end: number): boolean {
  return start <= end && isDocumentTextBoundary(text, start) && isDocumentTextBoundary(text, end)
}
