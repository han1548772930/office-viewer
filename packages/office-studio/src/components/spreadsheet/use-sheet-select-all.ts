import { getCurrentInstance, inject, provide, watch, type InjectionKey } from 'vue'
import { readChartSheet } from '../../features/charts/chart-sheet-model.ts'
import { nextSheetSelectAll, type SheetSelectAllCycle, type SheetSelectAllOptions } from '../../features/sheet-workbench/sheet-select-all.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import type { SheetSortFilterWorkbenchOptions } from './use-sheet-sort-filter.ts'

type SelectAll = (options: SheetSelectAllOptions) => boolean
const selectAllKey: InjectionKey<SelectAll> = Symbol('sheet-select-all')

export function provideSheetSelectAll(host: SheetSortFilterWorkbenchOptions): void {
  if (!getCurrentInstance()) return
  let cycle: SheetSelectAllCycle | undefined
  watch([() => host.state().studio, () => host.state().unitId, () => host.state().sheetId,
    () => host.state().userId, () => host.state().active], () => { cycle = undefined }, { flush: 'sync' })
  provide(selectAllKey, options => {
    const state = host.state()
    const { studio, unitId, sheetId, userId, active, blocked } = state
    if (!active || blocked || host.busy.value || host.open.value) return false
    if (!studio) return host.selectAllStandalone?.(options) ?? false
    if (studio.isDisposed || !unitId || studio.activeWorkbookId !== unitId || studio.editor.state.activeKind !== 'workbook') return false
    const model = studio.getWorkbookModel(unitId), sheet = model?.sheets.find(item => item.id === sheetId)
    const selected = studio.getSelectionState(unitId, sheetId)
    if (!model || model.activeSheetId !== sheetId || !sheet || readChartSheet(sheet) || !selected?.primary
      || !canViewWorksheetProtection(sheet, userId)) return false
    const source = selected.ranges[selected.activeRangeIndex ?? -1] ?? selected.ranges.at(-1)
    if (!source) return false
    const range = { startRow: source.startRow, endRow: source.endRow, startCol: source.startColumn, endCol: source.endColumn,
      ...(source.rangeType === undefined ? {} : { rangeType: source.rangeType }) }
    try {
      const next = nextSheetSelectAll(sheet, model.tables ?? [], { range, primary: selected.primary }, selected.ranges.length === 1 ? cycle : undefined, options)
      if (!next) return true
      const target = next.last.range
      if (!canViewProtectedRanges(sheet, [target], userId)) throw new Error('目标选区包含不可查看的单元格。')
      studio.setSelections(unitId, sheetId, [{ startRow: target.startRow, endRow: target.endRow,
        startColumn: target.startCol, endColumn: target.endCol, ...(target.rangeType === undefined ? {} : { rangeType: target.rangeType }) }],
      { primary: next.last.primary, activeRangeIndex: 0 })
      const actual = studio.getSelectionState(unitId, sheetId), applied = actual?.ranges[0]
      if (actual?.primary && applied && actual.ranges.length === 1 && applied.startRow === target.startRow && applied.endRow === target.endRow
        && applied.startColumn === target.startCol && applied.endColumn === target.endCol && host.state().unitId === unitId && host.state().sheetId === sheetId) {
        cycle = { initial: next.initial, last: { range: target, primary: { ...actual.primary } } }
      } else cycle = undefined
    } catch (error) { host.notify('error', error instanceof Error ? error.message : String(error)) }
    return true
  })
}

export function useSheetSelectAll() { return inject(selectAllKey, undefined) }
