import { type SheetCopyType } from '../domain/sheet-clipboard-modes.ts'
import type { CellRange } from '../domain/model.ts'
import type { SheetBorderFormatAction } from '../features/sheet-workbench/sheet-border-format-command.ts'
import type { SheetFillApplyType } from '../features/sheet-workbench/sheet-fill.ts'
import type { SheetClipboardLocation } from '../features/sheet-workbench/sheet-clipboard-types.ts'
import type { SheetPasteMode } from '../features/sheet-workbench/sheet-paste.ts'
import { formulaWorkbookViews, type FormulaWorkbookSnapshot } from './formula-workbook-protocol.ts'
import type { SheetAutoFillPlan } from '../features/sheet-workbench/sheet-auto-fill.ts'
import type { SheetClipboardPasteResult, SheetClipboardSnapshot } from '../features/sheet-workbench/sheet-clipboard-types.ts'
import type { SheetFontFormatAction, SheetFontPrimaryPosition } from '../features/sheet-workbench/sheet-font-format-command.ts'
import type { SheetLayoutFormatAction, SheetLayoutPrimaryPosition } from '../features/sheet-workbench/sheet-layout-format-command.ts'
import type { SheetNumberFormatAction } from '../features/sheet-workbench/sheet-number-format-command.ts'
import type { SheetFormatPainterResult, SheetFormatPainterSource } from '../features/sheet-workbench/sheet-format-painter.ts'

export type SheetRangeRequest =
  | { operation: 'fill'; sheetId: string; source: CellRange; selection: CellRange; applyType?: SheetFillApplyType; allowClear?: boolean }
  | { operation: 'border'; sheetId: string; ranges: CellRange[]; action: SheetBorderFormatAction }
  | { operation: 'font'; sheetId: string; ranges: CellRange[]; action: SheetFontFormatAction; primary?: SheetFontPrimaryPosition }
  | { operation: 'layout'; sheetId: string; ranges: CellRange[]; action: SheetLayoutFormatAction; primary?: SheetLayoutPrimaryPosition }
  | { operation: 'numberFormat'; sheetId: string; ranges: CellRange[]; action: Exclude<SheetNumberFormatAction, { kind: 'cells' }> | { kind: 'cells' } }
  | { operation: 'textToNumber'; sheetId: string; ranges: CellRange[] }
  | { operation: 'formatPainter'; sheetId: string; ranges: CellRange[]; mergeConfirmed?: boolean }
  | { operation: 'copy'; target: SheetClipboardLocation; id: string; copyType: SheetCopyType; formulaOnly: boolean; historyGeneration: number; serializationOnly?: boolean }
  | { operation: 'crossCut'; target: SheetClipboardLocation; sourceUnitId: string; sourceRevision: number; sourceHistoryGeneration: number }
  | { operation: 'paste'; target: SheetClipboardLocation; mode: SheetPasteMode; sourceHistoryGeneration: number; validateRestoration?: boolean;
    textSize?: { rows: number; columns: number }; linkSourceName?: string }
/** Public planners accept authored per-cell formats; the wire request holds
 * only their operation and the bulk task stores typed coordinates/dictionary. */
export type SheetRangeCommandRequest = Exclude<SheetRangeRequest, { operation: 'numberFormat' | 'formatPainter' }>
  | { operation: 'numberFormat'; sheetId: string; ranges: CellRange[]; action: SheetNumberFormatAction }
  | { operation: 'formatPainter'; sheetId: string; ranges: CellRange[]; source: SheetFormatPainterSource; mergeConfirmed?: boolean }
export interface SheetNumberFormatCells {
  rows: Uint32Array; columns: Uint32Array; patternIndices: Uint32Array; patternOffsets: Uint32Array; patternBytes: Uint8Array
}
/** Sparse source formatting uses typed coordinates and a shared style dictionary;
 * axis defaults, source merges and conditional rules remain a bounded control DTO. */
export interface SheetFormatPainterSourceBytes {
  styleCount: number
  rows: Uint32Array; columns: Uint32Array; styleIndices: Uint32Array; styleOffsets: Uint32Array; styleBytes: Uint8Array; controlBytes: Uint8Array
}
export interface SheetRangeParams {
  sourceCells: number; maxNewCells: number; visitedCells: number; userId: string; region?: string; nowMs: number; randomSeed: number
  request: SheetRangeRequest
}
export interface SheetRangeDetails {
  operation: SheetRangeRequest['operation']
  fill?: Pick<SheetAutoFillPlan, 'result' | 'target'>
  border?: { changed: boolean; ranges: CellRange[]; affectedRanges: CellRange[] }
  font?: { changed: boolean }
  layout?: { changed: boolean }
  numberFormat?: { changed: boolean }
  textToNumber?: { changed: boolean }
  formatPainter?: { result: SheetFormatPainterResult; permissionRanges: CellRange[] }
  copy?: { envelope: Omit<SheetClipboardSnapshot, 'cells'>; plain: string; html: string }
  crossCut?: { result: SheetClipboardPasteResult; sourceRanges: Record<string, CellRange[]>; targetRanges: Record<string, CellRange[]>;
    sourceUnitId: string; sourceRevision: number; sourceHistoryGeneration: number }
  paste?: { result: SheetClipboardPasteResult; affectedRanges: Record<string, CellRange[]>; valueRanges: Record<string, CellRange[]>;
    columnWidthRanges: Record<string, CellRange[]>; originalSheetIds: string[]; metadataChanged: boolean; resourcesChanged: boolean; stylesChanged: boolean;
    envelope?: Omit<SheetClipboardSnapshot, 'cells'> }
}
/** Bulk author cells use the established typed workbook snapshot. Clipboard
 * control excludes its cells; those use a second typed snapshot when needed. */
export interface SheetRangeTask {
  kind: 'sheetRange'; snapshot: FormulaWorkbookSnapshot; clipboard?: FormulaWorkbookSnapshot
  comparison?: FormulaWorkbookSnapshot; clipboardControl?: Uint8Array; clipboardText?: Uint8Array; params: SheetRangeParams
  cutSource?: FormulaWorkbookSnapshot
  numberFormatCells?: SheetNumberFormatCells
  formatPainterSource?: SheetFormatPainterSourceBytes
}
export interface SheetRangeOutput {
  kind: 'sheetRange'; snapshot: FormulaWorkbookSnapshot; clipboard?: FormulaWorkbookSnapshot
  cutSource?: FormulaWorkbookSnapshot
  detailsBytes: Uint8Array; kernelCount: number; visitedCells: number
  envelopeJsonConversions: number
}
export interface SheetRangeCursorParams {
  rowCount: number; columnCount: number; sourceRows: number; sourceColumns: number
  direction: 'copy' | 'up' | 'down' | 'left' | 'right'
  paired?: boolean
}
export function sheetNumberFormatCellsViews(value: SheetNumberFormatCells) {
  return [value.rows, value.columns, value.patternIndices, value.patternOffsets, value.patternBytes]
}
export function sheetFormatPainterSourceViews(value: SheetFormatPainterSourceBytes) {
  return [value.rows, value.columns, value.styleIndices, value.styleOffsets, value.styleBytes, value.controlBytes]
}
export function sheetRangeTaskViews(task: SheetRangeTask) {
  return [...formulaWorkbookViews(task.snapshot), ...(task.cutSource ? formulaWorkbookViews(task.cutSource) : []), ...(task.comparison ? formulaWorkbookViews(task.comparison) : []), ...(task.clipboard ? formulaWorkbookViews(task.clipboard) : []),
    ...(task.clipboardControl ? [task.clipboardControl] : []), ...(task.clipboardText ? [task.clipboardText] : []),
    ...(task.numberFormatCells ? sheetNumberFormatCellsViews(task.numberFormatCells) : []),
    ...(task.formatPainterSource ? sheetFormatPainterSourceViews(task.formatPainterSource) : [])]
}
export function sheetRangeOutputViews(output: SheetRangeOutput) {
  return [...formulaWorkbookViews(output.snapshot), ...(output.cutSource ? formulaWorkbookViews(output.cutSource) : []), ...(output.clipboard ? formulaWorkbookViews(output.clipboard) : []), output.detailsBytes]
}
