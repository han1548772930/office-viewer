import type { CellRange } from './model.ts'
import type { SheetWatermarkModel } from './sheet-watermark.ts'

export const SHEET_PRINT_AREAS = { CurrentSheet: 'CurrentSheet', workbook: 'Workbook', CurrentSelection: 'CurrentSelection', AllSelection: 'AllSelection' } as const
export const SHEET_PRINT_DIRECTIONS = { Portrait: 'Portrait', Landscape: 'Landscape' } as const
export const SHEET_PRINT_SCALES = { Origin: 'Origin', FitWidth: 'FitWidth', FitHeight: 'FitHeight', FitPage: 'FitPage', FitPages: 'FitPages', Custom: 'Custom' } as const
export const SHEET_PRINT_FIT_MAX_PAGES = 0xffffffff
export const SHEET_PRINT_ALIGNS = { Start: 'Start', End: 'End', Middle: 'Middle' } as const
export const SHEET_PRINT_MARGINS = { Normal: 'Normal', Narrow: 'Narrow', Wide: 'Wide', None: 'None', Custom: 'Custom' } as const
export const SHEET_PRINT_FREEZE = { Row: 'Row', Column: 'Column' } as const
export const SHEET_PRINT_HEADER_FOOTER = { PageSize: 'PageSize', WorkbookTitle: 'WorkbookTitle', WorksheetTitle: 'WorksheetTitle', Date: 'Date', Time: 'Time' } as const
export const SHEET_PRINT_HEADER_FOOTER_SYMBOLS = { WorkbookTitle: '@WorkbookTitle', WorksheetTitle: '@WorksheetTitle', DateA: '@DateA', DateB: '@DateB',
  DateC: '@DateC', DateD: '@DateD', DateE: '@DateE', TimeA: '@TimeA', TimeB: '@TimeB', TimeC: '@TimeC', TimeD: '@TimeD',
  Page: '@Page', SheetPage: '@SheetPage', PageTotal: '@TotalPage', SheetPageTotal: '@TotalSheetPage' } as const
export type SheetPrintArea = typeof SHEET_PRINT_AREAS[keyof typeof SHEET_PRINT_AREAS]
export type SheetPrintDirection = typeof SHEET_PRINT_DIRECTIONS[keyof typeof SHEET_PRINT_DIRECTIONS]
export type SheetPrintScale = typeof SHEET_PRINT_SCALES[keyof typeof SHEET_PRINT_SCALES]
export type SheetPrintAlign = typeof SHEET_PRINT_ALIGNS[keyof typeof SHEET_PRINT_ALIGNS]
export type SheetPrintMarginPreset = typeof SHEET_PRINT_MARGINS[keyof typeof SHEET_PRINT_MARGINS]
export type SheetPrintFreeze = typeof SHEET_PRINT_FREEZE[keyof typeof SHEET_PRINT_FREEZE]
export type SheetPrintHeaderFooterPreset = typeof SHEET_PRINT_HEADER_FOOTER[keyof typeof SHEET_PRINT_HEADER_FOOTER]
export type SheetPrintPaperSize = 'A3' | 'A4' | 'A5' | 'B4' | 'B5' | 'Letter' | 'Tabloid' | 'Legal' | 'Statement' | 'Executive' | 'Folio'
/** All physical dimensions are 96-DPI CSS pixels, independently of render DPR. */
export interface SheetPrintMargin { top: number; right: number; bottom: number; left: number }
export interface SheetPrintHeaderFooter { topLeft: string; topCenter: string; topRight: string; bottomLeft: string; bottomCenter: string; bottomRight: string }
export interface SheetPrintTarget { id: string; range: CellRange }
/** Zero leaves that axis unrestricted. */
export interface SheetPrintFitPages { width: number; height: number }
export interface SheetPrintLayoutConfig {
  area: SheetPrintArea; subUnitIds: Array<string | SheetPrintTarget>; paperSize: SheetPrintPaperSize; direction: SheetPrintDirection
  scale: SheetPrintScale; customScale: number; freeze: SheetPrintFreeze[]; margin: SheetPrintMarginPreset; pageSizeCustom?: { w: number; h: number }
  fitToPages?: SheetPrintFitPages
  /** null is unlimited in persisted JSON. Public Infinity input normalizes to null. */
  maxRowsEachPage: number | null; maxColumnsEachPage: number | null; marginCustom: SheetPrintMargin
  /** Local Office-compatible page order. */
  pageOrder: 'downThenOver' | 'overThenDown'
}
export interface SheetPrintRenderConfig {
  gridlines: boolean; hAlign: SheetPrintAlign; vAlign: SheetPrintAlign; headerFooter: SheetPrintHeaderFooterPreset[]
  headerFooterSetting: SheetPrintHeaderFooter; isCustomHeaderFooter: boolean; watermark?: SheetWatermarkModel | null
  rowColumnHeadings: boolean; includeHiddenRows: boolean; includeHiddenColumns: boolean
}
export interface SheetPrintAxisRange { start: number; end: number }
export interface SheetPrintSheetSettings {
  layout?: Partial<Omit<SheetPrintLayoutConfig, 'area' | 'subUnitIds'>>
  render?: Partial<SheetPrintRenderConfig>
  printAreas?: CellRange[]; repeatRows?: SheetPrintAxisRange; repeatColumns?: SheetPrintAxisRange
  /** Break indexes identify the first row/column on the following page. */
  rowBreaks?: number[]; columnBreaks?: number[]; firstPageNumber?: number
  /** SpreadsheetML pageSetup.errors. Omitted when no local instruction exists. */
  printErrors?: 'displayed' | 'blank' | 'dash' | 'NA'
  /** XLSX pageSetup.cellComments. Absence preserves the source default. */
  cellComments?: 'none' | 'asDisplayed' | 'atEnd'
  /** Native printer requests. Explicit false clears the corresponding Office flag. */
  blackAndWhite?: boolean
  draft?: boolean
}
/** Single author source. Layout/output products and browser resources stay outside this DTO. */
export interface SheetPrintSettings {
  version: 1; layout: SheetPrintLayoutConfig; render: SheetPrintRenderConfig; sheets?: Record<string, SheetPrintSheetSettings>
}
export interface SheetPrintSelection { sheetId: string; ranges: CellRange[] }
