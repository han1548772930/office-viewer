/** A recalculation seed is retained across suspended kernel retries. Each cell
 * gets its own sequence, so memoized dependencies cannot shift another cell's random input. */
export function formulaRandomSequence(seed: number, key: string): () => number {
  let state = seed >>> 0
  for (let index = 0; index < key.length; index++) state = Math.imul(state ^ key.charCodeAt(index), 16777619) >>> 0
  return () => {
    state = (state + 0x6d2b79f5) >>> 0
    let value = Math.imul(state ^ (state >>> 15), state | 1)
    value ^= value + Math.imul(value ^ (value >>> 7), value | 61)
    return ((value ^ (value >>> 14)) >>> 0) / 0x1_0000_0000
  }
}
