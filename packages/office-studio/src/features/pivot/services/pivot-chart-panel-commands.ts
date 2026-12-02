import { canEditPivotChart, configurePivotChartDefinition, createDefinition, type PivotChartTarget } from '../../../api/pivot-chart-commands.ts'
import type { ChartModel, PivotChartControls, WorkbookModel } from '../../../domain/model.ts'
import { cloneModel } from '../../../domain/serialization.ts'
import { equivalentModelData } from '../../../platform/commands/model-equivalence.ts'
import type { ChartAuthoringPlan } from '../../charts/services/chart-statistics-service.ts'
import { removeSheetDrawings } from '../../sheet-drawings/sheet-drawing-host.ts'
import { canEditWorksheetProtection } from '../../sheet-protection/range-protection.ts'
import { PIVOT_CHART_COMMANDS, type PivotChartConfigureInput, type PivotChartInsertInfo, type PivotChartInsertOptions } from './pivot-chart-api-types.ts'
import { normalizePivotChartControls, pivotChartControls } from './pivot-chart-controls.ts'
import { preparePivotChartPairedTable } from './pivot-chart-create-table.ts'
import { applyPivotChartEdit, getPivotChartReport, type PivotChartReportEdit } from './pivot-chart-engine.ts'

type ChartCommand<Id extends string, Payload extends object = Record<never, never>> = {
  id: Id; input: PivotChartTarget & { hostSheetId?: string } & Payload
}
export type PivotChartPanelCommand =
  | ChartCommand<typeof PIVOT_CHART_COMMANDS.insert, { chart: PivotChartInsertInfo; options?: PivotChartInsertOptions }>
  | ChartCommand<typeof PIVOT_CHART_COMMANDS.configure, PivotChartConfigureInput>
  | ChartCommand<typeof PIVOT_CHART_COMMANDS.edit, { edit: PivotChartReportEdit }>
  | ChartCommand<typeof PIVOT_CHART_COMMANDS.setControls, { controls: Partial<PivotChartControls> }>
  | ChartCommand<typeof PIVOT_CHART_COMMANDS.refresh | typeof PIVOT_CHART_COMMANDS.remove>

export interface PivotChartPanelCommandEffect { chartId: string; authoring: ChartAuthoringPlan }
const commandIds: ReadonlySet<string> = new Set(Object.values(PIVOT_CHART_COMMANDS))
export function isPivotChartPanelCommand(command: { id: string }): command is PivotChartPanelCommand {
  return commandIds.has(command.id)
}
function requireChart(workbook: WorkbookModel, input: PivotChartTarget): ChartModel {
  const chart = workbook.charts?.find(chart => chart.id === input.pivotChartId && chart.sheetId === input.sheetId)
  if (!chart) throw new Error('透视图或其工作表已被删除。')
  getPivotChartReport(workbook, chart)
  return chart
}
function assertEditable(workbook: WorkbookModel, chart: ChartModel, userId: string, reportEdit: boolean): void {
  if (!canEditPivotChart(workbook, chart, userId, reportEdit)) throw new Error('没有编辑透视图、关联报告或其完整范围的权限。')
}

/** Both hosts reuse the public command's canonical creation/configuration and
 * report engines. The host owns async authoring, dependencies and publication. */
export function applyPivotChartPanelCommand(workbook: WorkbookModel, command: PivotChartPanelCommand,
  userId: string): PivotChartPanelCommandEffect | undefined {
  const { input } = command
  if (input.unitId !== workbook.id || !workbook.sheets.some(sheet => sheet.id === input.sheetId)) throw new TypeError('透视图命令工作簿或宿主不匹配。')
  if (command.id === PIVOT_CHART_COMMANDS.insert) {
    if (workbook.charts?.some(chart => chart.id === input.pivotChartId)) throw new TypeError('透视图标识已存在。')
    const sheet = workbook.sheets.find(sheet => sheet.id === input.sheetId)!
    if (!canEditWorksheetProtection(sheet, userId)) throw new Error('没有在目标工作表插入透视图的权限。')
    const paired = preparePivotChartPairedTable(workbook, command.input.pivotChartId, command.input.chart, command.input.options, userId)
    const chart = createDefinition(workbook, command.input, command.input.chart, paired)
    assertEditable(workbook, chart, userId, Boolean(paired) || 'initialFieldsConfig' in command.input.chart && command.input.chart.initialFieldsConfig !== undefined)
    return { chartId: chart.id, authoring: { initializeDefaults: true } }
  }
  const chart = requireChart(workbook, input), previous = cloneModel(chart)
  const reportEdit = command.id === PIVOT_CHART_COMMANDS.configure ? command.input.fieldsConfig !== undefined
    : command.id === PIVOT_CHART_COMMANDS.edit || command.id === PIVOT_CHART_COMMANDS.refresh
  assertEditable(workbook, chart, userId, reportEdit)
  const authoring: ChartAuthoringPlan = { previous }
  switch (command.id) {
    case PIVOT_CHART_COMMANDS.configure: authoring.patch = configurePivotChartDefinition(workbook, chart, command.input); break
    case PIVOT_CHART_COMMANDS.edit: applyPivotChartEdit(workbook, chart, command.input.edit); break
    case PIVOT_CHART_COMMANDS.refresh: applyPivotChartEdit(workbook, chart, { type: 'refresh' }); break
    case PIVOT_CHART_COMMANDS.setControls: {
      const controls = normalizePivotChartControls({ ...pivotChartControls(chart), ...command.input.controls })
      if (!equivalentModelData(pivotChartControls(chart), controls)) { chart.controls = controls; chart.revision += 1 }
      authoring.patch = { controls }
      break
    }
    case PIVOT_CHART_COMMANDS.remove:
      removeSheetDrawings(workbook, chart.sheetId, [{ kind: 'chart', id: chart.id }]); return undefined
  }
  assertEditable(workbook, chart, userId, reportEdit)
  return { chartId: chart.id, authoring }
}
