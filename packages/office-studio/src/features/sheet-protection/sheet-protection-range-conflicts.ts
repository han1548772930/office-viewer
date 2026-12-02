import type { CellRange } from '../../domain/model.ts'

function rangeCounts() {
  const maximum = new Int32Array(65_536), lazy = new Int32Array(65_536)
  const update = (first: number, last: number, delta: number, node = 1, left = 0, right = 16_383): void => {
    if (first <= left && last >= right) { maximum[node]! += delta; lazy[node]! += delta; return }
    const middle = (left + right) >>> 1
    if (first <= middle) update(first, last, delta, node * 2, left, middle)
    if (last > middle) update(first, last, delta, node * 2 + 1, middle + 1, right)
    maximum[node] = lazy[node]! + Math.max(maximum[node * 2]!, maximum[node * 2 + 1]!)
  }
  const query = (first: number, last: number, node = 1, left = 0, right = 16_383): number => {
    if (first <= left && last >= right) return maximum[node]!
    const middle = (left + right) >>> 1
    return lazy[node]! + Math.max(first <= middle ? query(first, last, node * 2, left, middle) : 0,
      last > middle ? query(first, last, node * 2 + 1, middle + 1, right) : 0)
  }
  return { update, query }
}

/** Inclusive rectangles are swept by row; even whole-sheet scopes never enumerate cells. */
export function protectionRangesConflict(proposed: readonly CellRange[], existing: readonly CellRange[]): boolean {
  const events = [proposed, existing].flatMap((ranges, group) => ranges.flatMap(range => [
    { row: range.startRow, delta: 1, group, range }, { row: range.endRow + 1, delta: -1, group, range },
  ])).sort((left, right) => left.row - right.row || left.delta - right.delta)
  const counts = [rangeCounts(), rangeCounts()]
  for (const { delta, group, range } of events) {
    if (delta > 0 && (counts[1 - group]!.query(range.startCol, range.endCol) > 0
      || group === 0 && counts[0]!.query(range.startCol, range.endCol) > 0)) return true
    counts[group]!.update(range.startCol, range.endCol, delta)
  }
  return false
}
