type FilterMatchMode = 'whole' | 'prefix' | 'suffix' | 'substring'

export function matchesSheetFilterWildcard(value: string, pattern: string, caseSensitive = false): boolean {
  return compileSheetFilterWildcard(pattern, caseSensitive)(value)
}

// ONLYOFFICE 9.4 cell/sdk-all.js CustomFilter uses worksheet criteria syntax.
// Match fixed-width segments left to right without backtracking across stars.
export function compileSheetFilterWildcard(
  pattern: string, caseSensitive = false, mode: FilterMatchMode = 'whole',
): (value: string) => boolean {
  const segments = [{ source: '', width: 0 }]
  let segment = segments[0]!
  for (let index = 0; index < pattern.length; index++) {
    let character = pattern[index]!
    if (character === '*') {
      if (segments.length === 1 || segment.width > 0) {
        segment = { source: '', width: 0 }
        segments.push(segment)
      }
      continue
    }
    if (character === '?') segment.source += '.'
    else {
      const escaped = pattern[index + 1]
      if (character === '~' && (escaped === '~' || escaped === '*' || escaped === '?')) {
        character = escaped
        index++
      }
      segment.source += character.replace(/[.*+?^{}$()|[\]\\]/g, '\\$&')
    }
    segment.width++
  }
  const first = segments[0]!, last = segments[segments.length - 1]!
  const anchorStart = mode !== 'suffix' && mode !== 'substring'
  const anchorEnd = mode !== 'prefix' && mode !== 'substring'
  const flags = caseSensitive ? 's' : 'is'
  if (segments.length === 1) {
    const expression = new RegExp(first.source, flags + (anchorStart || anchorEnd ? 'y' : ''))
    return value => {
      if (value.length < first.width || (anchorStart && anchorEnd && first.width !== value.length)) return false
      expression.lastIndex = anchorEnd && !anchorStart ? value.length - first.width : 0
      return expression.test(value)
    }
  }
  const prefix = anchorStart && first.width ? new RegExp(first.source, flags + 'y') : undefined
  const suffix = anchorEnd && last.width ? new RegExp(last.source, flags + 'y') : undefined
  const middle = segments.slice(prefix ? 1 : 0, suffix ? -1 : undefined)
    .filter(part => part.width > 0).map(part => new RegExp(part.source, flags + 'g'))
  return value => {
    const limit = suffix ? value.length - last.width : value.length
    let offset = prefix ? first.width : 0
    if (offset > limit) return false
    if (prefix) {
      prefix.lastIndex = 0
      if (!prefix.test(value)) return false
    }
    if (suffix) {
      suffix.lastIndex = limit
      if (!suffix.test(value)) return false
    }
    for (const expression of middle) {
      expression.lastIndex = offset
      if (!expression.test(value) || expression.lastIndex > limit) return false
      offset = expression.lastIndex
    }
    return true
  }
}
