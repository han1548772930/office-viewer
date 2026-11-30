import type { PivotChartCommandContext } from './pivot-chart-api-types.ts'

/** Report commands may originate on a dashboard separate from the output worksheet. */
export interface PivotReportCommandContext extends PivotChartCommandContext {
  hostSheetId?: string
}

export interface PivotReportCommandTarget extends PivotReportCommandContext {
  unitId: string
  pivotTableId: string
}

export const PIVOT_TABLE_COMMANDS = {
  addOnNewSheet: 'sheet.command.add-pivot-table-on-new-sheet',
  setFieldsConfig: 'sheet.command.set-pivot-fields-config',
  setSourceRange: 'sheet.command.update-pivot-source',
  move: 'sheet.command.move-pivot-table',
  moveField: 'sheet.command.move-pivot-field',
  reset: 'sheet.command.reset-pivot-fields-config',
  setCellCollapse: 'sheet.command.set-pivot-cell-collapse',
  drillDown: 'sheet.command.pivot-drill-down',
} as const
