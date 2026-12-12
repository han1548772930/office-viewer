import type { SheetFilterCriteria, SheetValueFilter } from '../../domain/model.ts'
import { getRecordValueKey, isRecordValue, recordValueScalar, type RecordValue } from '../../domain/record-value.ts'

export type TableRecordFilter = Omit<SheetValueFilter, 'recordSelection'> & { recordSelection: { mode: 'include' | 'exclude'; values: RecordValue[] } }
export interface TableRecordCandidate { key: string; count: number; recordValue?: RecordValue }

export function isTableRecordFilter(rule?: SheetFilterCriteria): rule is TableRecordFilter {
  return rule?.kind === 'values' && !!rule.recordSelection && rule.recordSelection.mode !== 'all'
    && rule.recordSelection.values.every(isRecordValue)
}

export function selectDisplayedTableRecords(checked: readonly string[], displayed: readonly TableRecordCandidate[], select: boolean): string[] {
  const next = new Set(checked)
  for (const item of displayed) {
    if (select) next.add(item.key)
    else next.delete(item.key)
  }
  return [...next]
}

export function tableRecordCounts(items: readonly TableRecordCandidate[], checked: readonly string[]) {
  const keys = new Set(checked)
  let selected = 0, total = 0
  for (const item of items) {
    total += item.count
    if (keys.has(item.key)) selected += item.count
  }
  return { selected, total }
}

/** Other column filters can hide members that must survive an edit to this column. */
export function tableRecordFilterFromDraft(original: TableRecordFilter, items: readonly TableRecordCandidate[],
  checked: readonly string[], selectAllRequested: boolean): SheetValueFilter | undefined {
  if (selectAllRequested) return undefined
  const { mode, values } = original.recordSelection
  const stored = new Set(values.map(getRecordValueKey)), selected = new Set(checked)
  const include = mode === 'include'
  if (items.every(item => selected.has(item.key) === (stored.has(item.key) === include))) return original
  const candidates = new Set(items.map(item => item.key))
  const next = values.filter(value => !candidates.has(getRecordValueKey(value))).map(value => ({ ...value }))
  for (const item of items) {
    if (!item.recordValue) throw new TypeError('表格筛选成员已改变，请重新读取字段。')
    if (selected.has(item.key) === include) next.push({ ...item.recordValue })
  }
  if (!include && next.length === 0) return undefined
  return { ...original, recordSelection: { mode, values: next }, selectedItems: next.map(recordValueScalar), selectionMode: mode }
}
