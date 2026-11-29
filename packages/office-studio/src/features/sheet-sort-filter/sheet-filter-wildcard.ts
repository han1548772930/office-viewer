/** v1.6.0 text filters use * and ?; all other regexp syntax (including ~) is literal. */
export function matchesSheetFilterWildcard(value: string, pattern: string, caseSensitive = false): boolean {
  return compileSheetFilterWildcard(pattern, caseSensitive)(value)
}
export function compileSheetFilterWildcard(pattern: string, caseSensitive = false): (value: string) => boolean {
  const source = pattern.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\\\*/g, '.*').replace(/\\\?/g, '.')
  const expression = new RegExp(`^${source}$`, caseSensitive ? '' : 'i')
  return value => expression.test(value)
}
