import { officeHistoryChangedTextRange } from './office-history-diff'

export interface OfficeHistoryTextSegment {
  kind: 'equal' | 'insert' | 'delete'
  text: string
}
export interface OfficeHistoryTextDifference { before: OfficeHistoryTextSegment[]; after: OfficeHistoryTextSegment[]; prefixLength: number }

const maximumAlignmentLength = 128

function append(segments: OfficeHistoryTextSegment[], kind: OfficeHistoryTextSegment['kind'], text: string): void {
  if (!text) return
  const previous = segments.at(-1)
  if (previous?.kind === kind) previous.text += text
  else segments.push({ kind, text })
}

/** Keep unchanged context and align separate edits in a bounded changed span. */
export function compareOfficeHistoryText(before: string, after: string): OfficeHistoryTextDifference {
  const a = officeHistoryChangedTextRange(before, after, 'before')
  const b = officeHistoryChangedTextRange(before, after, 'after')
  const result: OfficeHistoryTextDifference = { before: [], after: [], prefixLength: a.start }
  append(result.before, 'equal', before.slice(0, a.start))
  append(result.after, 'equal', after.slice(0, b.start))
  const middleA = before.slice(a.start, a.end), middleB = after.slice(b.start, b.end)
  if (middleA.length <= maximumAlignmentLength && middleB.length <= maximumAlignmentLength) {
    const left = Array.from(middleA), right = Array.from(middleB)
    const width = right.length + 1
    const lengths = new Uint16Array((left.length + 1) * width)
    for (let i = left.length - 1; i >= 0; i--) {
      for (let j = right.length - 1; j >= 0; j--) {
        lengths[i * width + j] = left[i] === right[j]
          ? 1 + lengths[(i + 1) * width + j + 1]!
          : Math.max(lengths[(i + 1) * width + j]!, lengths[i * width + j + 1]!)
      }
    }
    let i = 0, j = 0
    while (i < left.length || j < right.length) {
      if (i < left.length && j < right.length && left[i] === right[j]) {
        append(result.before, 'equal', left[i++]!)
        append(result.after, 'equal', right[j++]!)
      } else if (j < right.length && (i === left.length || lengths[i * width + j + 1]! > lengths[(i + 1) * width + j]!)) {
        append(result.after, 'insert', right[j++]!)
      } else append(result.before, 'delete', left[i++]!)
    }
  } else {
    append(result.before, 'delete', middleA)
    append(result.after, 'insert', middleB)
  }
  append(result.before, 'equal', before.slice(a.end))
  append(result.after, 'equal', after.slice(b.end))
  return result
}

export function historyTextHighlights(segments: readonly OfficeHistoryTextSegment[], runOffset: number): Array<{ start: number; end: number }> {
  const ranges: Array<{ start: number; end: number }> = []
  let offset = runOffset
  for (const segment of segments) {
    const end = offset + segment.text.length
    if (segment.kind !== 'equal') ranges.push({ start: offset, end })
    offset = end
  }
  return ranges
}

export function previewHistoryText(segments: readonly OfficeHistoryTextSegment[]): OfficeHistoryTextSegment[] {
  const limit = Math.max(16, Math.floor(600 / Math.max(segments.length, 1)))
  const boundary = (text: string, offset: number) => /[\udc00-\udfff]/u.test(text[offset] ?? '') && /[\ud800-\udbff]/u.test(text[offset - 1] ?? '')
    ? offset - 1 : offset
  return segments.map(segment => {
    if (segment.text.length <= limit) return segment
    if (segment.kind === 'equal') {
      const half = Math.floor(limit / 2)
      return { ...segment, text: segment.text.slice(0, boundary(segment.text, half)) + '…'
        + segment.text.slice(boundary(segment.text, segment.text.length - half)) }
    }
    return { ...segment, text: segment.text.slice(0, boundary(segment.text, limit)) + '…' }
  })
}
