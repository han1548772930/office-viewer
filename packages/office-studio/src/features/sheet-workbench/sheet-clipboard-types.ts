import { type SheetCopyType } from '../../domain/sheet-clipboard-modes.ts'
import type { CellRange, SheetConditionalFormatRule, SheetDataValidationRule, SpreadsheetCell, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import type { HistorySavepoint } from '../../platform/history/history-types.ts'
import type { SheetValidationIssue } from '../sheet-validation/validation-engine.ts'
import type { SheetPasteMode } from './sheet-paste.ts'
import type { SheetClipboardPasteType } from './sheet-clipboard-command.ts'
import type { SheetStyleRegionSnapshot } from './sheet-style-region.ts'
import type { SheetImageClipboardEntry } from '../sheet-images/sheet-image-clipboard.ts'
import type { SheetEmbeddingClipboardEntry } from './sheet-embedding-clipboard.ts'
import type { SheetRangeAsyncOptions } from './sheet-range-worker-plan.ts'
import type { SheetCellNote } from '../../domain/sheet-cell-notes.ts'
import type { SheetCellThread } from '../../domain/sheet-cell-threads.ts'
import type { WorkbookExternalLink } from '../../domain/sheet-external-links.ts'
import type { SheetClipboardObjectData } from './sheet-clipboard-object-data.ts'
import type { SheetClipboardObjectFormulas } from './sheet-clipboard-object-formulas.ts'
import type { SheetClipboardSlicerTables } from './sheet-clipboard-slicer-tables.ts'
import type { ClipboardPivotDependencies } from './sheet-clipboard-cross-pivots.ts'
import type { NativeCellMetadataCatalog } from '../formula/native-cell-metadata.ts'

export interface SheetClipboardLocation {
  unitId: string
  sheetId: string
  range: CellRange
}

/** Source name resolution survives source workbook closure and foreign paste. */
export interface SheetClipboardTableFormulaScope {
  version: 1
  sheetNames: string[]
  tables: Array<{ name: string; globalShadowed: boolean; shadowedSheetNames: string[] }>
}

/** Relative sparse cells and source coordinates are serializable clipboard data, separate from the editor view. */
export interface SheetClipboardSnapshot {
  version: 1
  id: string
  copyType: SheetCopyType
  formulaOnly: boolean
  rows: number[]
  columns: number[]
  cells: Record<string, SpreadsheetCell>
  /** Source-scoped native records are retained once, including opaque mixed metadata. */
  nativeCellMetadata?: NativeCellMetadataCatalog
  /** Original opaque sources still present after Rust projected the selected records. */
  nativeCellMetadataRetainedSources?: string[]
  /** Captured inherited formatting for every relative blank cell; no live style IDs. */
  styleRegion?: SheetStyleRegionSnapshot
  merges: CellRange[]
  columnWidths: number[]
  conditionalFormats?: SheetConditionalFormatRule[]
  dataValidations?: SheetDataValidationRule[]
  /** File-owned cell comments at their original coordinates. */
  cellNotes?: SheetCellNote[]
  cellThreads?: SheetCellThread[]
  /** Complete selected table/pivot objects and contained chart/filter drawings. */
  workbookResources?: Omit<SheetClipboardWorkbookResources, 'externalLinks'>
  /** Authorized backing values and visibility for detached objects. */
  objectData?: SheetClipboardObjectData[]
  objectFormulas?: SheetClipboardObjectFormulas
  slicerTables?: SheetClipboardSlicerTables
  pivotDependencies?: ClipboardPivotDependencies
  /** Only slots referenced by copied formulas; sparse slots still refer to the source workbook. */
  externalFormulaLinks?: Array<{ slot: number; link: WorkbookExternalLink }>
  /** Fully selected floating images and their original worksheet bounds. */
  images?: SheetImageClipboardEntry[]
  /** Embedded carriers and authored relationships share the paste transaction. */
  embeddings?: SheetEmbeddingClipboardEntry[]
  /** Header-inclusive, unzoomed source corner used for drawing placement after source closure. */
  sourceOrigin?: { left: number; top: number }
  /** Captured source viewport geometry, used to verify that copied drawings were fully selected. */
  sourceBounds?: { left: number; top: number; width: number; height: number }
  source?: SheetClipboardLocation & {
    sheetName: string
    date1904?: boolean
    revision?: number
    historyGeneration?: number
    fingerprint: string
    tableFormulaScope?: SheetClipboardTableFormulaScope
  }
  /** External text preserves destination formatting unless explicit source HTML supplies cell styles. */
  externalFormat?: 'text' | 'html'
  /** Set by the HTML decoder; workbook and sheet IDs in portable data are not proof of ownership. */
  portable?: true
}

export type SheetClipboardFailure = 'empty-clipboard' | 'stale-target' | 'stale-source' | 'stale-paste' | 'cross-workbook-cut' | 'validation'
export interface SheetClipboardCopyResult {
  accepted: boolean
  clipboard?: SheetClipboardSnapshot
  imageClipboard?: import('../sheet-images/sheet-image-object-clipboard.ts').SheetImageObjectClipboard
  /** Focused image cut removes the selected object immediately, as in the fixed upstream. */
  changed?: boolean
  plain: string
  html: string
}
export interface SheetClipboardPasteResult {
  accepted: boolean
  changed: boolean
  ranges: CellRange[]
  issues: SheetValidationIssue[]
  reason?: SheetClipboardFailure
  imageIds?: string[]
}

export interface SheetClipboardPasteContext {
  userId: string
  region?: string
  sourceHistoryGeneration?: number
  /** Passed only by the command after checking the authorized open workbook, never read from portable clipboard text. */
  linkSourceName?: string
}
export type SheetClipboardWorkbookResources = Pick<WorkbookModel, 'tables' | 'pivotTables' | 'pivotCaches' | 'charts' | 'slicers' | 'slicerCaches' | 'rangeThemes' | 'externalLinks'>
export interface SheetClipboardPastePlan {
  sheetChanges: SpreadsheetSheet[]
  addedSheets?: SpreadsheetSheet[]
  workbookStyles?: NonNullable<WorkbookModel['styles']>
  /** Actual changed cell, range-resource and object locations, grouped by sheet for observers. */
  changedRanges?: Record<string, CellRange[]>
  workbookMetadata?: Record<string, unknown>
  metadataChanged: boolean
  workbookResources?: SheetClipboardWorkbookResources
  result: SheetClipboardPasteResult
}
export interface SheetClipboardRecentPaste {
  clipboard: SheetClipboardSnapshot
  target: SheetClipboardLocation
  ranges: CellRange[]
  mode: SheetPasteMode
  originalSheets: SpreadsheetSheet[]
  addedSheetIds?: string[]
  originalMetadata?: Record<string, unknown>
  metadataChanged: boolean
  originalResources?: SheetClipboardWorkbookResources
  originalStyles?: WorkbookModel['styles']
  stylesChanged?: boolean
  savepoint: HistorySavepoint
  contentRevision: number
}

export interface SheetClipboardCommandInput extends SheetRangeAsyncOptions {
  unitId?: string
  sheetId?: string
  subUnitId?: string
  range?: CellRange | { startRow: number; startColumn: number; endRow: number; endColumn: number }
  target?: { unitId: string; sheetId?: string; subUnitId?: string; range: NonNullable<SheetClipboardCommandInput['range']> }
  clipboardId?: string
  /** Focused drawing copy uses the same clipboard command and history owner as a cell-range copy. */
  imageIds?: readonly string[]
  text?: string
  html?: string
  textContent?: string
  htmlContent?: string
  /** Fixed Univer paste hook name, or the local mode. */
  value?: string
  mode?: SheetPasteMode
  /** Fixed Univer optional-paste enum key. */
  type?: SheetClipboardPasteType
  expectedRevision?: number
  expectedHistoryGeneration?: number
  /** UI captures this before awaiting the system clipboard; API range operations may omit it. */
  host?: { unitId: string; sheetId: string }
}
