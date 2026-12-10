import type { PivotDateGroupingMode, PivotFieldArea, PivotTableModel, PivotTableOptions, WorkbookModel } from '../../../domain/model.ts'
import { assertPivotReportEditPermission } from './pivot-report-permissions.ts'
import { configurePivotFromPanel, CONFIGURE_PIVOT_COMMAND, type ConfigurePivotFromPanelInput } from './pivot-panel-state.ts'
import { clearPivotFieldFilters, refreshPivotTable, setPivotDateFilter, setPivotDateGroupType, setPivotFieldSetting,
  setPivotLabelConditionFilter, setPivotLabelFilter, setPivotManualGroups, setPivotNumberGroup, setPivotShowDataAs,
  setPivotSort, setPivotValueFilter, setPivotField, removePivotFields, setPivotOptions, setPivotDateGroupingMode } from './pivot-engine.ts'
import { setPivotCellCollapse, updatePivotSourceRange, type PivotTableSourceInput } from './pivot-engine.ts'
import { normalizePivotDateFilterInput, normalizePivotLabelConditionInput,
  type PivotDateFilterInput, type PivotLabelConditionInput } from './pivot-filter-api.ts'
import type { PivotReportCommandTarget } from './pivot-report-api-types.ts'
import { isPivotChartPanelCommand, applyPivotChartPanelCommand, type PivotChartPanelCommand, type PivotChartPanelCommandEffect } from './pivot-chart-panel-commands.ts'
import { isSlicerPanelCommand, applySlicerPanelCommand, type SlicerPanelCommand } from '../../slicer/slicer-panel-commands.ts'
import { pivotChartDateConditionFilter, pivotChartLabelConditionFilter,
  type PivotChartFieldConditionsDraft } from './pivot-chart-field-filter-condition.ts'
import { pivotChartFieldFilterEdit, type PivotChartFieldFilterDraft } from './pivot-chart-field-button-state.ts'
import type { PivotTableFieldFilterAction } from './pivot-table-field-filter-state.ts'

type ReportCommand<Id extends string, Payload extends object = Record<never, never>> = {
  id: Id; input: PivotReportCommandTarget & Payload
}
type PivotReportPanelCommand =
  | { id: typeof CONFIGURE_PIVOT_COMMAND; input: ConfigurePivotFromPanelInput }
  | ReportCommand<'sheet.command.refresh-pivot-table' | 'sheet.command.remove-pivot-table'>
  | ReportCommand<'sheet.command.update-pivot-source', { source: PivotTableSourceInput }>
  | ReportCommand<'sheet.command.set-pivot-cell-collapse', { row: number; col: number; collapse: boolean }>
  | ReportCommand<'sheet.command.set-pivot-field', { fieldId: string | number; area: PivotFieldArea; index?: number; separateInstance?: boolean; instanceId?: string }>
  | ReportCommand<'sheet.command.remove-pivot-field', { fieldIds: string[] }>
  | ReportCommand<'sheet.command.set-pivot-options', { options: Partial<PivotTableOptions> }>
  | ReportCommand<'sheet.command.set-pivot-date-grouping-mode', { mode: PivotDateGroupingMode }>
  | ReportCommand<'sheet.command.set-pivot-field-setting', { fieldId: string; setting: Parameters<typeof setPivotFieldSetting>[3] }>
  | ReportCommand<'sheet.command.set-pivot-show-data-as', { fieldId: string; showDataAs: Parameters<typeof setPivotShowDataAs>[3] }>
  | ReportCommand<'sheet.command.set-pivot-value-filter', { fieldId: string; filter: Parameters<typeof setPivotValueFilter>[3] }>
  | ReportCommand<'sheet.command.set-pivot-number-group', { fieldId: string; settings: Parameters<typeof setPivotNumberGroup>[3] }>
  | ReportCommand<'sheet.command.set-pivot-date-group-type', { fieldId: string; type: Parameters<typeof setPivotDateGroupType>[3] }>
  | ReportCommand<'sheet.command.set-pivot-manual-groups', { fieldId: string; groups: Parameters<typeof setPivotManualGroups>[3] }>
  | ReportCommand<'sheet.command.set-pivot-label-sort', { fieldId: string; direction: Parameters<typeof setPivotSort>[3] }>
  | ReportCommand<'sheet.command.set-pivot-filter', { tableFieldId: string; items: string[] | null; partialItems?: string[]; isAll?: boolean; clearAllFilters?: boolean }>
  | ReportCommand<'sheet.command.set-pivot-date-filter', { tableFieldId: string; filterInfo: PivotDateFilterInput | null }>
  | ReportCommand<'sheet.command.set-pivot-label-condition-filter', { tableFieldId: string; filterInfo: PivotLabelConditionInput | null }>

export type PivotTablePanelCommand = PivotReportPanelCommand | PivotChartPanelCommand | SlicerPanelCommand

export function pivotTablePanelCommandReportId(command: PivotTablePanelCommand): string {
  if (isPivotChartPanelCommand(command) || isSlicerPanelCommand(command)) return ''
  return command.input.pivotTableId
}

export function pivotTablePanelFilterCommand(target: PivotReportCommandTarget, fieldId: string,
  action: PivotTableFieldFilterAction, draft?: PivotChartFieldFilterDraft,
  conditions?: PivotChartFieldConditionsDraft): PivotTablePanelCommand {
  switch (action) {
    case 'applyFilter': {
      if (!draft) throw new Error('筛选成员尚未读取。')
      const edit = pivotChartFieldFilterEdit(fieldId, draft)
      return { id: 'sheet.command.set-pivot-filter', input: { ...target, tableFieldId: fieldId, items: edit.items,
        isAll: edit.isAll, partialItems: edit.partialItems } }
    }
    case 'clearFilter': return { id: 'sheet.command.set-pivot-filter', input: { ...target, tableFieldId: fieldId, items: null, clearAllFilters: true } }
    case 'sortAscending': case 'sortDescending': case 'clearSort':
      return { id: 'sheet.command.set-pivot-label-sort', input: { ...target, fieldId,
        direction: action === 'clearSort' ? null : action === 'sortAscending' ? 'ascending' : 'descending' } }
    case 'applyDateFilter': case 'clearDateFilter':
      if (action === 'applyDateFilter' && !conditions) throw new Error('日期筛选条件尚未读取。')
      return { id: 'sheet.command.set-pivot-date-filter', input: { ...target, tableFieldId: fieldId,
        filterInfo: action === 'clearDateFilter' ? null : pivotChartDateConditionFilter(conditions!) } }
    case 'applyLabelCondition': case 'clearLabelCondition':
      if (action === 'applyLabelCondition' && !conditions) throw new Error('标签筛选条件尚未读取。')
      return { id: 'sheet.command.set-pivot-label-condition-filter', input: { ...target, tableFieldId: fieldId,
        filterInfo: action === 'clearLabelCondition' ? null : pivotChartLabelConditionFilter(conditions!) } }
  }
}

function requireReport(workbook: WorkbookModel, id: string): PivotTableModel {
  const report = workbook.pivotTables?.find(item => item.id === id)
  if (!report) throw new Error('数据透视表已被删除。')
  return report
}

/** Controlled workbenches use the same command IDs and report engine. The caller
 * owns the detached candidate, dependency preparation and single parent history. */
export function applyPivotTablePanelCommand(workbook: WorkbookModel, command: PivotTablePanelCommand, userId: string): PivotChartPanelCommandEffect | undefined {
  if (!workbook.id || command.input.unitId !== workbook.id) throw new TypeError('透视表命令所属工作簿不匹配。')
  if (isPivotChartPanelCommand(command)) return applyPivotChartPanelCommand(workbook, command, userId)
  if (isSlicerPanelCommand(command)) { applySlicerPanelCommand(workbook, command, userId); return }
  const reportId = pivotTablePanelCommandReportId(command)
  if (command.id === CONFIGURE_PIVOT_COMMAND) {
    const existing = workbook.pivotTables?.find(report => report.id === reportId)
    if (existing) assertPivotReportEditPermission(workbook, existing, userId)
    const report = configurePivotFromPanel(workbook, command.input)
    assertPivotReportEditPermission(workbook, report, userId)
    return
  }
  const report = requireReport(workbook, reportId)
  assertPivotReportEditPermission(workbook, report, userId)
  switch (command.id) {
    case 'sheet.command.set-pivot-field': {
      const input = command.input
      if (input.separateInstance !== undefined && typeof input.separateInstance !== 'boolean') throw new TypeError('Invalid pivot field instance creation flag')
      if (input.instanceId !== undefined && (typeof input.instanceId !== 'string' || !input.instanceId.trim())) throw new TypeError('Pivot field instance ID must be a nonempty string')
      if (input.instanceId !== undefined && input.separateInstance === true) throw new TypeError('A pivot field move cannot create another instance')
      setPivotField(workbook, report, input.fieldId, input.area, input.index, 'worksheet', input.instanceId ?? (input.separateInstance === true ? null : undefined))
      break
    }
    case 'sheet.command.remove-pivot-field': removePivotFields(workbook, report, command.input.fieldIds); break
    case 'sheet.command.set-pivot-options': setPivotOptions(workbook, report, command.input.options); break
    case 'sheet.command.set-pivot-date-grouping-mode': setPivotDateGroupingMode(workbook, report, command.input.mode); break
    case 'sheet.command.update-pivot-source': updatePivotSourceRange(workbook, report, command.input.source); break
    case 'sheet.command.set-pivot-cell-collapse': setPivotCellCollapse(workbook, report, command.input.row, command.input.col, command.input.collapse); break
    case 'sheet.command.refresh-pivot-table': refreshPivotTable(workbook, report); break
    case 'sheet.command.remove-pivot-table': {
      const sheet = workbook.sheets.find(sheet => sheet.id === report.anchor.subUnitId)
      if (sheet) for (const key of report.generatedCellKeys ?? []) if (sheet.cells[key]?.metadata?.pivotTableId === report.id) delete sheet.cells[key]
      workbook.pivotTables = (workbook.pivotTables ?? []).filter(item => item.id !== report.id)
      break
    }
    case 'sheet.command.set-pivot-field-setting': setPivotFieldSetting(workbook, report, command.input.fieldId, command.input.setting); break
    case 'sheet.command.set-pivot-show-data-as': setPivotShowDataAs(workbook, report, command.input.fieldId, command.input.showDataAs); break
    case 'sheet.command.set-pivot-value-filter': setPivotValueFilter(workbook, report, command.input.fieldId, command.input.filter); break
    case 'sheet.command.set-pivot-number-group': setPivotNumberGroup(workbook, report, command.input.fieldId, command.input.settings); break
    case 'sheet.command.set-pivot-date-group-type': setPivotDateGroupType(workbook, report, command.input.fieldId, command.input.type); break
    case 'sheet.command.set-pivot-manual-groups': setPivotManualGroups(workbook, report, command.input.fieldId, command.input.groups); break
    case 'sheet.command.set-pivot-label-sort': setPivotSort(workbook, report, command.input.fieldId, command.input.direction); break
    case 'sheet.command.set-pivot-filter': {
      const input = command.input
      if (input.isAll !== undefined && typeof input.isAll !== 'boolean'
        || input.clearAllFilters !== undefined && typeof input.clearAllFilters !== 'boolean') throw new TypeError('透视筛选标志无效。')
      if (input.clearAllFilters) clearPivotFieldFilters(workbook, report, input.tableFieldId)
      else setPivotLabelFilter(workbook, report, input.tableFieldId, input.isAll ? null : input.items, 'worksheet',
        { keyMode: 'grouped', partialItems: input.isAll ? undefined : input.partialItems })
      break
    }
    case 'sheet.command.set-pivot-date-filter': setPivotDateFilter(workbook, report, command.input.tableFieldId, normalizePivotDateFilterInput(command.input.filterInfo)); break
    case 'sheet.command.set-pivot-label-condition-filter': setPivotLabelConditionFilter(workbook, report, command.input.tableFieldId, normalizePivotLabelConditionInput(command.input.filterInfo)); break
  }
  const updated = workbook.pivotTables?.find(item => item.id === reportId)
  if (updated) assertPivotReportEditPermission(workbook, updated, userId)
}
