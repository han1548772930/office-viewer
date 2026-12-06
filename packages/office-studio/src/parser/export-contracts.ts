import type { DocumentModel, OfficeKind, WorkbookModel } from '../domain/model'
import type { WasmErrorData, WasmTaskControl, WasmTaskMetrics } from '../platform/wasm/task-protocol.ts'

export type ExportStage = 'loading' | 'writing'
export type OfficeExportFormat = 'xlsx' | 'xlsb' | 'csv' | 'tsv' | 'docx' | 'pdf'
export interface OfficeWriterOptions { format: OfficeExportFormat; sheetId?: string }
export interface ExportProgress { stage: ExportStage; message: string }
export interface ExportWarning { code: string; message: string }
export interface ExportOutcome {
  bytes: Uint8Array; warnings: ExportWarning[]
  context: WasmTaskControl; metrics: WasmTaskMetrics
  /** Native signed save: decoding and the independent parser input copy are
   * outside the JS/WASM boundary; WebCrypto consumes the stated digest input. */
  sourcePreparation?: { decodedBytes: number; parserCopyBytes: number; hashInputBytes: number }
}
export interface ExportRequest {
  type: 'export'
  context: WasmTaskControl
  kind: OfficeKind
  data: string
  prepareNativeSnapshot: boolean
  moduleUrl: string
  options: OfficeWriterOptions
}
export type ExportResponse =
  | { context: WasmTaskControl; type: 'progress'; progress: ExportProgress }
  | { context: WasmTaskControl; type: 'success'; bytes: Uint8Array; warnings: ExportWarning[]; metrics: WasmTaskMetrics }
  | { context: WasmTaskControl; type: 'error'; error: WasmErrorData }
  | { type: 'protocol-error'; error: WasmErrorData }

export function needsNativeWriterSnapshot(model: WorkbookModel | DocumentModel, format: OfficeExportFormat): boolean {
  if (model.kind === 'document') return format === 'docx' && Boolean(model.shapes?.length)
  return format === 'xlsx' && (Boolean(model.charts?.some(chart => chart.ownedPivot || chart.pivotTableId))
    || model.sheets.some(sheet => sheet.shapes?.length || sheet.images?.length))
}

export function isExportWarnings(value: unknown): value is ExportWarning[] {
  return Array.isArray(value) && value.every((item) => typeof item === 'object' && item !== null
    && 'code' in item && typeof item.code === 'string' && 'message' in item && typeof item.message === 'string')
}
