import type { Disposable } from './events.ts'
import type { OfficeStudio } from './office-studio.ts'
import { randomId } from './model-utils.ts'
import { createChartDefinition, type ChartConfig } from '../features/charts/chart-engine.ts'
import { CHART_SHEET_COMMANDS, planChartSheetMove, type ChartMoveTarget } from '../features/charts/chart-sheet-plan.ts'
import { primaryChartForSheet, readChartSheet } from '../features/charts/chart-sheet-model.ts'
import { toExcelWorkbookView } from '../services/excelViewAdapter.ts'
import { reconcileSheetDrawingState } from '../features/sheet-drawings/sheet-drawing-host.ts'
import { assertChartObjectAction, chartObjectUIHost, resolveChartObjectTarget, type ChartObjectCommandInput } from '../features/charts/chart-object-commands.ts'
import { WORKSHEET_LIFECYCLE_COMMANDS } from '../features/sheet-workbench/sheet-worksheet-lifecycle.ts'

export const INSERT_CHART_SHEET_COMMAND = 'sheet.command.insert-chart-sheet'
export const OPEN_MOVE_CHART_DIALOG_OPERATION = 'sheet.operation.open-move-chart-dialog'
export interface ChartSheetCommandInput {
  unitId?: string; subUnitId?: string; chartId: string; target?: ChartMoveTarget; expectedRevision?: number
}
export interface InsertChartSheetCommandInput {
  unitId: string; chart: ChartConfig; name?: string; index?: number; sheetId?: string; chartId?: string
}

export function registerChartSheetCommands(api: OfficeStudio): Disposable {
  const registrations = Object.values(CHART_SHEET_COMMANDS).map(id => api.registerCommand<ChartSheetCommandInput, boolean>(id, raw => {
    if (!raw || typeof raw !== 'object' || Array.isArray(raw) || typeof raw.chartId !== 'string' || !raw.chartId.trim()) {
      throw new TypeError('图表工作表命令参数无效。')
    }
    const unitId = raw.unitId ?? api.activeWorkbookId, workbook = api.getWorkbookModel(unitId)
    const chart = workbook?.charts?.find(chart => chart.id === raw.chartId), sheetId = raw.subUnitId ?? chart?.sheetId
    if (!workbook || !chart || chart.sheetId !== sheetId) return false
    if (raw.expectedRevision !== undefined && raw.expectedRevision !== api.getWorkbookRevision(unitId)) throw new Error('图表已更改，请重新移动。')
    if (id === CHART_SHEET_COMMANDS.create && readChartSheet(workbook.sheets.find(sheet => sheet.id === sheetId)!)) return false
    const target: ChartMoveTarget = id === CHART_SHEET_COMMANDS.create ? { type: 1, name: '' } : moveTarget(raw.target)
    api.assertCanEditWorksheet(unitId, sheetId)
    if (target.type === 2) api.assertCanEditWorksheet(unitId, target.subUnitId)
    const revision = api.getWorkbookRevision(unitId), history = api.editor.history.captureSavepoint(unitId)
    if (target.type === 2 && target.subUnitId === sheetId || target.type === 1 && target.name === workbook.sheets.find(sheet => sheet.id === sheetId)?.name
      && primaryChartForSheet(workbook, sheetId)?.id === chart.id) return true
    if (target.type === 1 && primaryChartForSheet(workbook, sheetId)?.id === chart.id) {
      return api.executeCommandSync(WORKSHEET_LIFECYCLE_COMMANDS.rename,
        { unitId, sheetId, name: target.name, expectedRevision: revision, expectedHistoryGeneration: history.generation })
    }
    const plan = planChartSheetMove(workbook, chart.id, sheetId, target, api.currentUserId)
    return api.commitWorkbook(unitId, target.type === 1 ? '创建图表工作表' : '移动图表', candidate => Object.assign(candidate, plan.workbook), {
      recalculate: false, expectedRevision: revision, expectedHistoryGeneration: history.generation,
      prepareView: candidate => { toExcelWorkbookView(candidate) },
    })
  }))
  registrations.push(api.registerCommand<InsertChartSheetCommandInput, Promise<string>>(INSERT_CHART_SHEET_COMMAND, async raw => {
    if (!raw || typeof raw !== 'object' || !raw.chart || typeof raw.unitId !== 'string') throw new TypeError('新图表工作表参数无效。')
    const workbook = api.getWorkbookModel(raw.unitId), sourceId = raw.chart.source?.sheetId
    if (!workbook || !sourceId || !workbook.sheets.some(sheet => sheet.id === sourceId && !readChartSheet(sheet))) {
      throw new Error('新图表工作表需要本工作簿内的网格数据源。')
    }
    api.assertCanEditWorksheet(raw.unitId, sourceId)
    const chartId = raw.chartId ?? randomId('chart'), sheetId = raw.sheetId ?? randomId('chart-sheet')
    if (workbook.charts?.some(chart => chart.id === chartId)) throw new Error('图表 ID 已存在。')
    const revision = api.getWorkbookRevision(raw.unitId)
    const accepted = await api.commitWorkbookAsync(raw.unitId, '插入图表工作表', candidate => {
      const chart = createChartDefinition(candidate, sourceId, raw.chart, chartId)
      candidate.charts = [...(candidate.charts ?? []), chart]
      reconcileSheetDrawingState(candidate, sourceId)
      const plan = planChartSheetMove(candidate, chartId, sourceId,
        { type: 1, name: raw.name ?? '', index: raw.index, sheetId }, api.currentUserId)
      Object.assign(candidate, plan.workbook)
    }, { expectedRevision: revision, recalculate: false, prepareView: candidate => { toExcelWorkbookView(candidate) } })
    if (!accepted) throw new Error('图表工作表未能提交。')
    return sheetId
  }, { asynchronous: true }))
  registrations.push(api.registerCommand<ChartObjectCommandInput, boolean>(OPEN_MOVE_CHART_DIALOG_OPERATION, input => {
    const target = resolveChartObjectTarget(api, input)
    if (!target) return false
    assertChartObjectAction(api, target, 'edit')
    return chartObjectUIHost(api, target)?.openMove?.(target) ?? false
  }))
  return { dispose: () => { for (const registration of registrations) registration.dispose() } }
}

function moveTarget(value: unknown): ChartMoveTarget {
  if (!value || typeof value !== 'object' || Array.isArray(value) || !('type' in value)) throw new TypeError('图表移动目标无效。')
  if (value.type === 1 && 'name' in value && typeof value.name === 'string') return { type: 1, name: value.name }
  if (value.type === 2 && 'subUnitId' in value && typeof value.subUnitId === 'string' && value.subUnitId.trim()) return { type: 2, subUnitId: value.subUnitId }
  throw new TypeError('图表移动目标无效。')
}
