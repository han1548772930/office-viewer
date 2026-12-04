import type { OfficePasswordTask, OfficePasswordOutput } from './office-password-protocol.ts'
import { WASM_PROTOCOL_VERSION } from '../platform/wasm/task-protocol.ts'
import type { GoalSeekTask, GoalSeekOutput, GoalSeekProgress, GoalSeekAction } from './goal-seek-protocol.ts'
import type { SolverTask, SolverOutput, SolverProgress, SolverAction } from './solver-protocol.ts'
import type { RemoveDuplicatesTask, RemoveDuplicatesOutput } from './remove-duplicates-protocol.ts'
export type { RemoveDuplicatesTask, RemoveDuplicatesOutput, RemoveDuplicatesParams } from './remove-duplicates-protocol.ts'
import type { TextToColumnsTask, TextToColumnsOutput } from './text-to-columns-protocol.ts'
export type { TextToColumnsTask, TextToColumnsOutput, TextToColumnsParams } from './text-to-columns-protocol.ts'
import type { BoundaryCopyStats, WasmTaskControl, WorkerTransportStats } from '../platform/wasm/task-protocol.ts'
import type { ChartStatisticsOutput, ChartStatisticsTask } from './chart-protocol.ts'
import type { SlicerMembersOutput, SlicerMembersTask } from './slicer-member-protocol.ts'
import type { CheckboxCellsOutput, CheckboxCellsTask } from './checkbox-cell-protocol.ts'
import type { ValidationListQueryOutput, ValidationListQueryTask } from './validation-list-query-protocol.ts'
import type { FormulaNumericOutput, FormulaNumericTask } from './formula-numeric-protocol.ts'
import type { FormulaRecalculationOutput, FormulaRecalculationTask } from './formula-workbook-protocol.ts'
import type { DocumentBidiOutput, DocumentBidiTask } from './document-bidi-protocol.ts'
import type { DocumentShapingOutput, DocumentShapingTask } from './document-shaping-protocol.ts'
import type { FormulaCustomCallPacket, FormulaCustomResultPacket, FormulaCustomTransportMetrics } from './formula-custom-protocol.ts'
import type { FormulaBatchTask, FormulaBatchOutput } from './formula-batch-protocol.ts'
import type { SheetRangeTask, SheetRangeOutput } from './sheet-range-protocol.ts'
import type { PivotReportTask, PivotReportOutput } from './pivot-protocol.ts'
import type { DrawingMLEffectTask, DrawingMLEffectOutput } from './drawingml-effect-protocol'
import type { SparklineSamplesTask, SparklineSamplesOutput } from './sparkline-samples-protocol'
export type { SparklineSamplesTask, SparklineSamplesOutput, SparklineSamplesParams } from './sparkline-samples-protocol'
export type { PivotReportTask, PivotReportOutput, PivotReportParams } from './pivot-protocol.ts'
export type { SheetRangeTask, SheetRangeOutput, SheetRangeRequest } from './sheet-range-protocol.ts'
export type { DocumentBidiOutput, DocumentBidiParams, DocumentBidiTask } from './document-bidi-protocol.ts'
export type { DocumentShapingOutput, DocumentShapingParams, DocumentShapingTask, DocumentShapingVariation } from './document-shaping-protocol.ts'
export type { FormulaRecalculationOutput, FormulaRecalculationTask, FormulaRecalculationParams, FormulaWorkbookSnapshot } from './formula-workbook-protocol.ts'
export type { FormulaNumericOutput, FormulaNumericTask, FormulaNumericParams, FormulaNumericOperation } from './formula-numeric-protocol.ts'
export type { ValidationListQueryOutput, ValidationListQueryParams, ValidationListQueryTask } from './validation-list-query-protocol.ts'
export type { CheckboxCellsOutput, CheckboxCellsParams, CheckboxCellsTask } from './checkbox-cell-protocol.ts'
export type { SlicerMembersOutput, SlicerMembersParams, SlicerMembersTask } from './slicer-member-protocol.ts'
export type { ChartStatisticsFit, ChartStatisticsJob, ChartStatisticsOutput, ChartStatisticsParams,
  ChartStatisticsSegment, ChartStatisticsSeries, ChartStatisticsTask } from './chart-protocol.ts'
export const COMPUTE_PROTOCOL_VERSION = WASM_PROTOCOL_VERSION
export const COMPUTE_LIMITS = {
  maxElements: 16_000_000,
  maxRows: 10_000_000,
  maxKeys: 32,
  defaultMemoryBudget: 256 * 1024 * 1024,
  maxPendingTasks: 32,
} as const

/** 0=empty, 1=number, 2=other nonempty value, 3=spreadsheet error. */
export const CELL_STATE = { empty: 0, number: 1, other: 2, error: 3 } as const
export const FILTER_OPERATOR = {
  eq: 0, ne: 1, lt: 2, le: 3, gt: 4, ge: 5,
  between: 6, notBetween: 7, isEmpty: 8, isNotEmpty: 9, isError: 10,
} as const

export interface NumericColumn { values: Float64Array; states: Uint8Array }
export interface AggregateTask extends NumericColumn { kind: 'aggregate' }
/** Column-major: key k / row r is values[k * rowCount + r]. */
export interface SortTask extends NumericColumn {
  kind: 'sort'; rowCount: number; directions: Uint8Array; nullsLast: boolean
}
export interface FilterTask extends NumericColumn {
  kind: 'filter'; rowCount: number; operators: Uint8Array
  lower: Float64Array; upper: Float64Array; match: 'all' | 'any'
}
export type ComputeTask = OfficePasswordTask | SolverTask | GoalSeekTask | AggregateTask | SortTask | FilterTask | ChartStatisticsTask | SlicerMembersTask | SparklineSamplesTask | CheckboxCellsTask | ValidationListQueryTask | FormulaNumericTask | FormulaRecalculationTask | FormulaBatchTask | DocumentBidiTask | DocumentShapingTask | SheetRangeTask | PivotReportTask | DrawingMLEffectTask | TextToColumnsTask | RemoveDuplicatesTask
export type ComputeErrorCode =
  | 'COMPUTE_INVALID_INPUT' | 'COMPUTE_MEMORY_LIMIT' | 'COMPUTE_UNSUPPORTED_TYPE'
  | 'COMPUTE_WASM_LOAD_FAILED' | 'COMPUTE_WASM_API_MISSING' | 'COMPUTE_PROTOCOL_MISMATCH'
  | 'COMPUTE_FAILED' | 'COMPUTE_CANCELLED' | 'COMPUTE_TIMEOUT' | 'COMPUTE_STALE_RESULT'
  | 'COMPUTE_WORKER_FAILED' | 'COMPUTE_WASM_TRAP' | 'COMPUTE_DISPOSED' | 'COMPUTE_NOT_READY'
  | 'COMPUTE_RESULT_CONSUMED' | 'COMPUTE_NUMERIC_RANGE'

export interface ComputeErrorData { code: ComputeErrorCode; message: string; details?: string }
export interface ComputeContext { requestId: string; documentId: string; modelRevision: number }
export interface FormulaCalculationProgress {
  totalFormulasToCalculate: number; completedFormulasCount: number
  totalArrayFormulasToCalculate: number; completedArrayFormulasCount: number
  formulaCycleIndex: number; stage: number
}
export interface ComputeProgress extends ComputeContext {
  type: 'progress'; phase: 'initializing' | 'computing' | 'completed'
  ratio: number; processed: number; total: number
  unit: 'values' | 'rows' | 'merge-writes' | 'jobs' | 'cells'
  formula?: FormulaCalculationProgress
  goalSeek?: GoalSeekProgress
  solver?: SolverProgress
}
export type ComputeWorkerProgress = Omit<ComputeProgress, keyof ComputeContext> & { context: WasmTaskControl }
export interface NumericStatistics {
  numericCount: number; nonEmptyCount: number; emptyCount: number
  errorCount: number; invalidNumericCount: number
  sum: number | null; mean: number | null; min: number | null; max: number | null
  populationVariance: number | null; sampleVariance: number | null
  sampleStandardDeviation: number | null; overflowed: boolean
}
export interface AggregateOutput { kind: 'aggregate'; statistics: NumericStatistics }
export interface IndexOutput { kind: 'sort' | 'filter'; indices: Uint32Array }
export type ComputeOutput = OfficePasswordOutput | SolverOutput | GoalSeekOutput | AggregateOutput | IndexOutput | ChartStatisticsOutput | SlicerMembersOutput | SparklineSamplesOutput | CheckboxCellsOutput | ValidationListQueryOutput | FormulaNumericOutput | FormulaRecalculationOutput | FormulaBatchOutput | DocumentBidiOutput | DocumentShapingOutput | SheetRangeOutput | PivotReportOutput | DrawingMLEffectOutput | TextToColumnsOutput | RemoveDuplicatesOutput
export interface ComputeMetrics {
  elapsedMs: number; inputBytes: number; estimatedPeakBytes: number
  boundary: BoundaryCopyStats; transport: WorkerTransportStats
  /** Copy/ownership preparation and scheduling are added by the client. */
  preparedInputCopies?: number; preparedInputBytes?: number; ownershipTransfers?: number
  queueMs?: number; totalMs?: number
  /** Host callback traffic is separate from JS/Rust copies and final output. */
  formulaFunctions?: FormulaCustomTransportMetrics
}
export interface ComputeResult extends ComputeContext {
  type: 'result'; context: WasmTaskControl; engineVersion: string; output: ComputeOutput; metrics: ComputeMetrics
}
export type ComputeWorkerResult = Omit<ComputeResult, keyof ComputeContext>
export type ComputeWorkerRequest =
  | { type: 'init'; protocolVersion: number; moduleUrl: string }
  | { type: 'run'; context: WasmTaskControl; task: ComputeTask }
  | { type: 'cancel'; context: WasmTaskControl }
  | { type: 'goal-seek-control'; context: WasmTaskControl; action: GoalSeekAction }
  | { type: 'solver-control'; context: WasmTaskControl; action: SolverAction }
  | { type: 'formula-function-result'; context: WasmTaskControl; callId: number; result: FormulaCustomResultPacket }
  | { type: 'formula-function-error'; context: WasmTaskControl; callId: number; error: ComputeErrorData }
export type ComputeWorkerEvent =
  | { type: 'ready'; protocolVersion: number; engineVersion: string }
  | { type: 'init-error'; error: ComputeErrorData }
  | ComputeWorkerProgress | ComputeWorkerResult
  | { type: 'cancelled'; context: WasmTaskControl }
  | { type: 'error'; context: WasmTaskControl; error: ComputeErrorData }
  | { type: 'formula-function'; context: WasmTaskControl; callId: number; call: FormulaCustomCallPacket }

export function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
}
export function isContext(value: Record<string, unknown>): value is Record<string, unknown> & ComputeContext {
  return typeof value.requestId === 'string' && value.requestId.trim().length > 0 && typeof value.documentId === 'string' && value.documentId.trim().length > 0
    && Number.isSafeInteger(value.modelRevision) && Number(value.modelRevision) >= 0
}
