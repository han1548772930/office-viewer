import type { SheetFilterCriteria, SheetValueFilter } from '../../domain/model.ts'
import type { DataPanelValue } from '../sheet-sort-filter/sheet-data-panel-state.ts'

/** New table item rules use public text keys, but an existing scalar rule keeps its own comparison. */
export function usesManualTableItems(original?: SheetFilterCriteria): boolean {
  return original?.kind !== 'values' || original.comparison === 'tableText' && original.selectionMode !== 'exclude'
}

export function tableItemSearch(items: readonly DataPanelValue[], query: string): DataPanelValue[] {
  const text = query.toLowerCase()
  return items.filter(item => item.label.toLowerCase().includes(text))
}

export function tableManualFilterFromDraft(items: readonly DataPanelValue[], checked: readonly string[]): SheetValueFilter | undefined {
  const keys = new Set(checked)
  const selectedItems: string[] = []
  for (const item of items) {
    if (!keys.has(item.key)) continue
    if (typeof item.value !== 'string') throw new TypeError('表格手动筛选需要文本成员。')
    selectedItems.push(item.value)
  }
  if (selectedItems.length === items.length) return undefined
  return { kind: 'values', comparison: 'tableText', selectedItems }
}
