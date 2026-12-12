import type { SheetFilterCriteria } from '../../domain/model.ts'
import type { DataPanelColor } from '../sheet-sort-filter/sheet-data-panel-state.ts'

/** Apply in palette order. The palette excludes rows hidden by other table columns. */
export function tableColorFilterFromDraft(fills: readonly DataPanelColor[], texts: readonly DataPanelColor[],
  selectedFills: readonly (string | null)[], selectedTexts: readonly string[]): SheetFilterCriteria | undefined {
  const fillSet = new Set(selectedFills), textSet = new Set(selectedTexts)
  const cellFillColors = fills.filter(item => fillSet.has(item.value)).map(item => item.value)
  if (cellFillColors.length) return { kind: 'color', cellFillColors }
  const cellTextColors = texts.flatMap(({ value }) => value !== null && textSet.has(value) ? [value] : [])
  if (cellTextColors.length) return { kind: 'color', cellTextColors }
  return undefined
}
