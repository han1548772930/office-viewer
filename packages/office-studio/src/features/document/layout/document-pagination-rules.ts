export interface DocumentParagraphFragmentPlan {
  lineCount: number
  /** Required at a new fragment when the current remaining space cannot obey the rule. */
  requiredHeight: number
  /** A destination rewrap can require an explicit move even when the old width fits one row. */
  moveToNext?: boolean
}

export interface DocumentParagraphFragmentOptions {
  rowFragments?: readonly number[]
  /** A destination-frame probe replaces the current-width tail count. */
  tailWidow?: boolean
}

const EPSILON = 1e-6

/** A feasible keep requests its full height; an oversized keep starts on a
 * full frame and then relaxes. Leading host padding must not cause a loop. */
export function documentKeepContentRequirement(height: number, fullHeight: number, remaining: number, atFullStart: boolean): number | undefined {
  if (!Number.isFinite(height) || height <= 0) return undefined
  if (height <= fullHeight + EPSILON) return !atFullStart || height <= remaining + EPSILON ? height : undefined
  return atFullStart ? undefined : Math.max(1, fullHeight)
}

/** Greedy whole-line fragments with two-line first/last pieces when feasible.
 * Impossible one-line frames and oversized lines still make finite progress. */
export function planDocumentParagraphFragment(heights: readonly number[], start: number, room: number, fullRoom: number,
  widowControl: boolean, trailingHeight = 0, options: DocumentParagraphFragmentOptions = {}): DocumentParagraphFragmentPlan {
  let used = 0, count = 0
  for (let index = start; index < heights.length; index++) {
    const next = used + heights[index]!, tail = index === heights.length - 1 ? trailingHeight : 0
    if (next + tail > room + EPSILON) break
    used = next; count++
  }
  const remaining = heights.length - start, first = heights[start] ?? 0
  if (remaining <= 0) return { lineCount: 0, requiredHeight: 0 }
  if (!count) return { lineCount: 0, requiredHeight: first + (remaining === 1 ? trailingHeight : 0) }
  if (!widowControl || count === remaining || remaining < 2) return { lineCount: count, requiredHeight: first }
  const firstTwo = first + heights[start + 1]! + (remaining === 2 ? trailingHeight : 0)
  if (count === 1 && firstTwo <= fullRoom + EPSILON) return { lineCount: 0, requiredHeight: firstTwo }
  // The fixed Word SDK skips tail-widow backtracking when the preceding
  // physical row contains multiple wrap ranges. Opening orphan control is
  // independent and still counts that entire row once.
  if (options.tailWidow !== false && remaining - count === 1 && (options.rowFragments?.[start + count - 1] ?? 1) <= 1) {
    if (count >= 3) return { lineCount: count - 1, requiredHeight: first }
    const whole = heights.slice(start).reduce((sum, value) => sum + value, trailingHeight)
    if (whole <= fullRoom + EPSILON) return { lineCount: 0, requiredHeight: whole }
  }
  return { lineCount: count, requiredHeight: first }
}
