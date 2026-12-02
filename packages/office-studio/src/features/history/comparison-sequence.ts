/** Sequence alignment is bounded; identical prefixes/suffixes and unique
 * anchors avoid a quadratic matrix for ordinary large documents. */
export function increasingSequence(values: readonly number[]): number[] {
  const tails: number[] = [], previous = new Int32Array(values.length).fill(-1)
  for (let index = 0; index < values.length; index++) {
    let low = 0, high = tails.length
    while (low < high) { const middle = (low + high) >>> 1; if (values[tails[middle]!]! < values[index]!) low = middle + 1; else high = middle }
    if (low) previous[index] = tails[low - 1]!
    tails[low] = index
  }
  const result: number[] = []
  for (let index = tails.at(-1) ?? -1; index >= 0; index = previous[index]!) result.push(index)
  return result.reverse()
}
export function comparisonSequencePairs(left: readonly string[], right: readonly string[]): Array<[number, number]> {
  const result: Array<[number, number]> = []
  const appendSuffix = (values: Array<[number, number]>): void => { for (let at = values.length - 1; at >= 0; at--) result.push(values[at]!) }
  let lcsCells = 0
  const span = (aFirst: number, aLast: number, bFirst: number, bLast: number, depth: number): void => {
    while (aFirst < aLast && bFirst < bLast && left[aFirst] === right[bFirst]) result.push([aFirst++, bFirst++])
    const suffix: Array<[number, number]> = []
    while (aLast > aFirst && bLast > bFirst && left[aLast - 1] === right[bLast - 1]) suffix.push([--aLast, --bLast])
    const height = aLast - aFirst, width = bLast - bFirst
    if (!height || !width) { appendSuffix(suffix); return }
    const cells = (height + 1) * (width + 1)
    if (cells <= 500_000 && lcsCells + cells <= 2_000_000) {
      lcsCells += cells
      const stride = width + 1, lengths = new Uint32Array((height + 1) * stride)
      for (let a = height - 1; a >= 0; a--) for (let b = width - 1; b >= 0; b--) {
        lengths[a * stride + b] = left[aFirst + a] === right[bFirst + b] ? 1 + lengths[(a + 1) * stride + b + 1]!
          : Math.max(lengths[(a + 1) * stride + b]!, lengths[a * stride + b + 1]!)
      }
      let a = 0, b = 0
      while (a < height && b < width) {
        if (left[aFirst + a] === right[bFirst + b]) { result.push([aFirst + a++, bFirst + b++]) }
        else if (lengths[(a + 1) * stride + b]! >= lengths[a * stride + b + 1]!) a++; else b++
      }
      appendSuffix(suffix); return
    }
    const unique = (values: readonly string[], start: number, end: number) => {
      const positions = new Map<string, number>()
      for (let index = start; index < end; index++) positions.set(values[index]!, positions.has(values[index]!) ? -1 : index)
      return positions
    }
    const aPositions = unique(left, aFirst, aLast), bPositions = unique(right, bFirst, bLast)
    const candidates: Array<[number, number]> = []
    for (let a = aFirst; a < aLast; a++) { const b = bPositions.get(left[a]!); if (aPositions.get(left[a]!) === a && b !== undefined && b >= 0) candidates.push([a,b]) }
    const anchors = increasingSequence(candidates.map(pair => pair[1])).map(index => candidates[index]!)
    if (anchors.length && depth < 64) {
      let a = aFirst, b = bFirst
      for (const anchor of anchors) { span(a, anchor[0], b, anchor[1], depth + 1); result.push(anchor); a = anchor[0] + 1; b = anchor[1] + 1 }
      span(a, aLast, b, bLast, depth + 1)
    } else {
      // Repeated paragraphs may have no unique anchor. Use ordered occurrence
      // indices so this fallback remains bounded even for millions of blanks.
      const occurrences = new Map<string, number[]>()
      for (let b = bFirst; b < bLast; b++) { const values = occurrences.get(right[b]!) ?? []; values.push(b); occurrences.set(right[b]!, values) }
      let next = bFirst
      for (let a = aFirst; a < aLast; a++) {
        const values = occurrences.get(left[a]!)
        if (!values) continue
        let low = 0, high = values.length
        while (low < high) { const middle = (low + high) >>> 1; if (values[middle]! < next) low = middle + 1; else high = middle }
        const b = values[low]
        if (b !== undefined) { result.push([a, b]); next = b + 1 }
      }
    }
    appendSuffix(suffix)
  }
  span(0, left.length, 0, right.length, 0)
  return result.sort((a,b) => a[0] - b[0])
}
