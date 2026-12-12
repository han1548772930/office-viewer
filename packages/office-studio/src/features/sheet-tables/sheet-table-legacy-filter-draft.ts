import type { CellRange, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { sheetFilterColumnEntries, type SheetFilterDataRows } from '../sheet-sort-filter/sheet-filter-column.ts'
import { sheetTableRecordValue } from './sheet-table-record-value.ts'
import type { CellScalar, PivotRecordValue, SheetFilterCriteria, SheetValueFilter } from '../../domain/model.ts'
import { pivotRecordScalar, pivotRecordValueKey, type RecordValue } from '../../domain/record-value.ts'
import { isTableRecordFilter } from './sheet-table-record-filter-draft.ts'
import { usesManualTableItems } from './sheet-table-manual-filter-draft.ts'

export interface LegacyTableCandidate { key: string; value: CellScalar; recordValue?: RecordValue }
export function usesLegacyTableItems(rule?: SheetFilterCriteria): rule is SheetValueFilter {
  return rule?.kind === 'values' && !isTableRecordFilter(rule) && !usesManualTableItems(rule)
}

/** Mixed rules can test both the storage value and the interpreted identity. */
export function legacyRecordCandidateKey(raw: CellScalar, typed: RecordValue): string {
  return JSON.stringify([pivotRecordValueKey(raw), pivotRecordValueKey(typed)])
}

/** Distinct pairs suppressed by other columns remain constrained to their current state. */
export function* hiddenLegacyTableRecords(sheet: SpreadsheetSheet, range: CellRange, column: number, workbook: WorkbookModel | undefined,
  dataRows: SheetFilterDataRows, rule: SheetValueFilter, visible: readonly LegacyTableCandidate[]): Generator<LegacyTableCandidate> {
  const seen = new Set(visible.map(item => item.key))
  for (const entry of sheetFilterColumnEntries(sheet, range, column, false, dataRows)) {
    const recordValue = sheetTableRecordValue(sheet, entry.cell, workbook, rule.recordDate1904)
    const value = entry.cell?.value ?? null, key = legacyRecordCandidateKey(value, recordValue)
    if (seen.has(key)) continue
    seen.add(key)
    yield { key, value, recordValue }
  }
}

export function legacyTableFilterFromDraft(original: SheetValueFilter, items: readonly LegacyTableCandidate[],
  checked: readonly string[], selectAllRequested: boolean,
  hidden: Iterable<LegacyTableCandidate> = []): SheetValueFilter | undefined {
  if (selectAllRequested) return undefined
  const selection = original.recordSelection
  const mode = selection?.mode === 'all' ? 'exclude' : selection?.mode ?? original.selectionMode ?? 'include'
  const members = !selection ? original.selectedItems : selection.mode === 'all' ? [] : selection.values
  const active = new Set(checked), stored = new Set(members.map(pivotRecordValueKey))
  const forbidden = new Set<string>()
  const required: PivotRecordValue[][] = []
  let changed = false
  for (const item of items) {
    const identities: PivotRecordValue[] = [item.value]
    if (selection && item.recordValue) identities.push(item.recordValue)
    const wanted = active.has(item.key) === (mode === 'include')
    if (wanted !== identities.some(identity => stored.has(pivotRecordValueKey(identity)))) changed = true
    if (wanted) required.push(identities)
    else for (const identity of identities) forbidden.add(pivotRecordValueKey(identity))
  }
  if (!changed) return original
  if (selection) for (const item of hidden) {
    const identities: PivotRecordValue[] = item.recordValue ? [item.value, item.recordValue] : [item.value]
    if (identities.some(identity => stored.has(pivotRecordValueKey(identity)))) required.push(identities)
    else for (const identity of identities) forbidden.add(pivotRecordValueKey(identity))
  }
  const next = members.filter(value => !forbidden.has(pivotRecordValueKey(value))) as PivotRecordValue[]
  const retained = new Set(next.map(pivotRecordValueKey))
  for (const identities of required) {
    if (identities.some(identity => retained.has(pivotRecordValueKey(identity)))) continue
    const candidate = identities.reverse().find(identity => !forbidden.has(pivotRecordValueKey(identity)))
    if (candidate === undefined) throw new Error('现有记录规则无法区分这些成员，请调整勾选或清除此列条件。')
    next.push(candidate)
    retained.add(pivotRecordValueKey(candidate))
  }
  if (mode === 'exclude' && !next.length) return undefined
  const selectedItems = next.map(pivotRecordScalar)
  return selection ? { ...original, selectedItems, recordSelection: { mode, values: next }, selectionMode: mode }
    : { ...original, selectedItems }
}
