import type { OfficeStudio } from './office-studio.ts'
import { cloneModel } from '../domain/serialization.ts'
import { clonePivotCommandInput } from './pivot-command-runtime.ts'
import type { WorkbookModel, PivotTableModel } from '../domain/model.ts'
import { planWorksheetInsert } from '../features/sheet-workbench/sheet-worksheet-lifecycle.ts'
import {
  createDetachedPivotReport, createPivotTable, movePivotField, movePivotTable, pivotDrillDownSheetCells,
  resetPivotFields, setPivotCellCollapse, updatePivotSourceRange,
  type PivotTableAnchorInput, type PivotTableSourceInput,
} from '../features/pivot/services/pivot-engine.ts'
import { configurePivotTableFields, normalizePivotTableArea,
  type PivotTableFieldAreaInput, type PivotTableFieldsConfig } from '../features/pivot/services/pivot-table-configuration.ts'
import { PIVOT_TABLE_COMMANDS, type PivotReportCommandContext, type PivotReportCommandTarget } from '../features/pivot/services/pivot-report-api-types.ts'
import { assertPivotReportEditPermission } from '../features/pivot/services/pivot-report-permissions.ts'

export function registerPivotTableFacadeCommands(studio: OfficeStudio): void {
  studio.registerCommand<{ unitId: string; pivotTableId: string; source: PivotTableSourceInput; anchor: PivotTableAnchorInput; sheetName?: string } & PivotReportCommandContext, boolean>(
    PIVOT_TABLE_COMMANDS.addOnNewSheet, raw => {
      const input = clonePivotCommandInput(raw), workbook = studio.getWorkbookModel(input.unitId)
      if (!workbook) throw new Error('透视报告工作簿已关闭。')
      if (workbook.pivotTables?.some(report => report.id === input.pivotTableId)) throw new Error('透视报告标识已存在。')
      const next = planWorksheetInsert(workbook, { userId: studio.currentUserId, name: input.sheetName ?? '数据透视表', sheet: { id: input.anchor.subUnitId } })
      const report = createDetachedPivotReport(next.workbook, input.source, input.anchor, input.pivotTableId)
      assertPivotReportEditPermission(next.workbook, report, studio.currentUserId)
      return studio.commitPivotChange(input.unitId, input.pivotTableId, input.anchor.subUnitId, PIVOT_TABLE_COMMANDS.addOnNewSheet,
        '在新工作表插入数据透视表', draft => {
          Object.assign(draft, next.workbook)
          createPivotTable(draft, input.source, input.anchor, input.pivotTableId)
        }, input, input.hostSheetId ?? workbook.activeSheetId, report, next.workbook)
    })

  function register<Input extends PivotReportCommandTarget>(id: string, label: string,
    update: (model: WorkbookModel, report: PivotTableModel, params: Input) => void): void {
    studio.registerCommand<Input, boolean>(id, (raw) => {
      const input = clonePivotCommandInput(raw)
      return studio.commitPivotChange(input.unitId, input.pivotTableId, undefined, id, label, (workbook) => {
        const report = workbook.pivotTables?.find(item => item.id === input.pivotTableId)
        if (!report) throw new Error('透视报告不存在。')
        update(workbook, report, input)
      }, input, input.hostSheetId)
    })
  }

  register<PivotReportCommandTarget & { config: PivotTableFieldsConfig }>(PIVOT_TABLE_COMMANDS.setFieldsConfig, '设置透视字段配置',
    (workbook, report, input) => configurePivotTableFields(workbook, report, input.config))
  register<PivotReportCommandTarget & { source: PivotTableSourceInput }>(PIVOT_TABLE_COMMANDS.setSourceRange, '更改透视源数据',
    (workbook, report, input) => updatePivotSourceRange(workbook, report, input.source))
  register<PivotReportCommandTarget & { anchor: PivotTableAnchorInput }>(PIVOT_TABLE_COMMANDS.move, '移动数据透视表',
    (workbook, report, input) => movePivotTable(workbook, report, input.anchor))
  register<PivotReportCommandTarget & { fieldId: string; area: PivotTableFieldAreaInput; index: number }>(PIVOT_TABLE_COMMANDS.moveField, '移动透视字段',
    (workbook, report, input) => movePivotField(workbook, report, input.fieldId, normalizePivotTableArea(input.area), input.index))
  register<PivotReportCommandTarget & { area?: PivotTableFieldAreaInput }>(PIVOT_TABLE_COMMANDS.reset, '重置透视字段',
    (workbook, report, { area }) => resetPivotFields(workbook, report, area === undefined ? undefined : normalizePivotTableArea(area)))
  register<PivotReportCommandTarget & { row: number; col: number; collapse: boolean }>(PIVOT_TABLE_COMMANDS.setCellCollapse, '设置透视单元格展开折叠',
    (workbook, report, input) => setPivotCellCollapse(workbook, report, input.row, input.col, input.collapse))
  register<PivotReportCommandTarget & { row: number; col: number; sheetId: string }>(PIVOT_TABLE_COMMANDS.drillDown, '生成透视明细工作表',
    (workbook, report, input) => {
      const cells = pivotDrillDownSheetCells(workbook, report, input.row, input.col)
      const source = report.source.range
      const columnCount = source.endCol - source.startCol + 1
      const rowCount = Object.keys(cells).length / columnCount
      const next = planWorksheetInsert(workbook, { userId: studio.currentUserId,
        name: '透视明细', sheet: { id: input.sheetId, cells, rowCount: Math.max(1_000, rowCount), columnCount: Math.max(20, columnCount) } })
      Object.assign(workbook, next.workbook)
    })
}
