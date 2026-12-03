import { formulaWorkbookViews, type FormulaWorkbookSnapshot } from './formula-workbook-protocol.ts'
import { formulaValueBufferViews, type FormulaValueBuffer } from './formula-value-buffer.ts'
import type { PivotCalculationResult } from '../features/pivot/services/pivot-engine.ts'

export interface PivotReportRequest {
  id: string; chartId?: string; revision: number; sourceRows: number; sourceColumns: number; dimensionCount: number; valueColumns: number
}
export interface PivotReportParams { sourceCells: number; snapshotBytes: number; reports: PivotReportRequest[]; maxOutputCells: number }
export interface PivotReportTask { kind: 'pivotReport'; snapshot: FormulaWorkbookSnapshot; params: PivotReportParams }
export interface PivotWireReport extends Omit<PivotCalculationResult, 'values'> {
  id: string; chartId?: string; revision: number; rows: number; columns: number; start: number
}
export interface PivotReportOutput {
  kind: 'pivotReport'; data: FormulaValueBuffer; detailsBytes: Uint8Array
  kernelCount: number; queryCount: number; visitedRows: number; reportCount: number
}
export interface PivotAggregateParams { rowCount: number; valueColumns: number; dimensionCount: number }
export const pivotTaskViews = (task: PivotReportTask) => formulaWorkbookViews(task.snapshot)
export const pivotOutputViews = (output: PivotReportOutput) => [...formulaValueBufferViews(output.data), output.detailsBytes]
