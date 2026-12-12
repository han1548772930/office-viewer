import type { CellRange } from '../../domain/model.ts'
import { sheetRangesIntersect, subtractSheetCommandRange } from './sheet-range-command.ts'
import { assertSheetRangeWork } from './sheet-range-execution.ts'
import type { SheetRangeThemeSheet } from './sheet-range-theme-resolver.ts'

/** Cover rectangles from the newest rule back. Older rules only affect uncovered fragments. */
export function sheetRangeThemeSelection(sheet: SheetRangeThemeSheet, ranges: readonly CellRange[]) {
  const rules = sheet.rangeThemeRules ?? [], names = new Set<string | undefined>()
  let work = 0
  for (const range of ranges) {
    let remaining = [range]
    for (let index = rules.length - 1; index >= 0 && remaining.length; index--) {
      const rule = rules[index]!
      assertSheetRangeWork(++work, 5_000_000, '范围主题选区计算超出当前同步计算预算。', 'entries')
      if (!sheetRangesIntersect(rule.range, range)) continue
      const next: CellRange[] = []
      for (const part of remaining) {
        assertSheetRangeWork(++work, 5_000_000, '范围主题选区计算超出当前同步计算预算。', 'entries')
        if (!sheetRangesIntersect(part, rule.range)) { next.push(part); continue }
        names.add(rule.themeName)
        if (names.size > 1) return { mixed: true, themeName: undefined }
        next.push(...subtractSheetCommandRange(part, rule.range))
      }
      assertSheetRangeWork(next.length, 100_000, '范围主题选区片段过多。', 'entries')
      remaining = next
    }
    if (remaining.length) names.add(undefined)
    if (names.size > 1) return { mixed: true, themeName: undefined }
  }
  return { mixed: false, themeName: names.values().next().value }
}
