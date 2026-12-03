import type { CellRange, SheetTableModel, SparklineSpec, WorkbookModel } from '../../domain/model.ts'
import type { ExcelSheetView } from '../../services/excelViewAdapter.ts'
import type { ComputeMetrics, ComputeProgress } from '../../compute/protocol.ts'
import type { SparklineSample, SparklineExtrema } from './sparkline-render.ts'
import type { SparklineSourceArea } from './sparkline-source.ts'
import type { FormulaCustomFunctionSnapshot } from '../formula/formula-custom-functions.ts'

/** Views are borrowed. The existing author workbook is optional and only feeds its formula evaluator. */
export interface SparklineWorkbookContext {
  sheets: readonly ExcelSheetView[]
  metadata?: Record<string, unknown>
  tables?: readonly SheetTableModel[]
  formulaWorkbook?: WorkbookModel
  customFunctions?: FormulaCustomFunctionSnapshot
  userId?: string
  externalWorkbooks?: readonly SparklineExternalWorkbook[]
}
export interface SparklineExternalWorkbook extends SparklineWorkbookContext {
  unitId: string
  /** Native [book] qualifiers may use a file name instead of the registered unit id. */
  aliases?: readonly string[]
}
export interface SparklinePreparedSamples {
  sourceStatus?: 'ready' | 'unresolved' | 'broken' | 'denied' | 'invalid'
  diagnostic?: { reason: string; message: string }
  samples: SparklineSample[]
  x: Float64Array
  flags: Uint8Array
  indices: Uint32Array
  extrema?: SparklineExtrema
  sampleCount: number
  numericCount: number
  pieTotal: number | null
  dateAxis: boolean
  /** Real read footprint, including formula parameters, spill owners and date coordinates. */
  sources: readonly SparklineSourceArea<ExcelSheetView>[]
}
export interface SparklinePreparedBatch {
  samples: Map<SparklineSpec, SparklinePreparedSamples>
  groups: Map<string, SparklineExtrema>
  metrics: ComputeMetrics
}
export interface SparklineSamplesPreparationOptions {
  documentId: string
  modelRevision: number
  signal?: AbortSignal
  /** Rechecks Studio/model, current user, history generation and Canvas owner. */
  assertCurrent(): void
  canReadSource?: (sheet: ExcelSheetView, range: CellRange, unitId?: string) => boolean
  maxPoints?: number | ((spec: SparklineSpec) => number)
  memoryBudgetBytes?: number
  timeoutMs?: number
  /** Print/export must reject unavailable sources instead of producing an apparently complete blank result. */
  strictSources?: boolean
  onProgress?: (progress: ComputeProgress) => void
}
