import { normalizeNativeEditableRanges, type NativeSheetEditableRange } from '../domain/sheet-native-editable-ranges.ts'
import { normalizeNativeSheetProtection, type NativeSheetProtection } from '../domain/sheet-native-protection.ts'
import { normalizeNativeWorkbookProtection, type NativeWorkbookProtection } from '../domain/workbook-native-protection.ts'
import { readSheetFreeze, type SheetFreezeView } from '../domain/sheet-freeze.ts'
import type { CellScalar, CellStyle, SpreadsheetSheet, ChartModel, PivotCacheModel, PivotTableModel, SheetTableModel, WorkbookModel, SpreadsheetCell, SheetDataValidationRule, SheetRangeProtectionRule, SheetWorksheetProtectionRule, SheetOutlineState, SheetAutoFilter, SparklineSpec, SheetConditionalFormatRule, SlicerCacheModel, SlicerModel } from '../domain/model.ts'
import { normalizeSheetCellNotes, type SheetCellNote } from '../domain/sheet-cell-notes.ts'
import { assertWorkbookCellThreadBudget, normalizeSheetCellThreads, type SheetCellThread } from '../domain/sheet-cell-threads.ts'
import { DEFAULT_SHEET_ROW_COUNT, DEFAULT_SHEET_COLUMN_COUNT } from '../domain/model.ts'
import { normalizeWorkbookExternalLinks, type WorkbookExternalLinksInput } from '../domain/sheet-external-links.ts'
import { normalizeWorkbookCalculationSettings, type IWorkbookCalculationSettings } from '../domain/workbook-calculation.ts'
import { classifySheetNumberFormat, formatSheetValue, isSheetTextNumberFormat, SHEET_NUMBER_FORMATS, type SheetNumberFormat } from '../features/sheet-workbench/sheet-number-format.ts'
import { normalizeLegacySortHint, normalizeWorksheetSortState } from '../parser/workbookSortState.ts'
import { normalizeLegacyQueryTables } from '../features/sheet-workbench/sheet-legacy-queries.ts'
import type { SheetLegacyQueryTable, SheetLegacySortHint, SheetWorksheetSortState } from '../domain/model.ts'
import { refreshAutoFilter } from '../features/sheet-sort-filter/sort-filter-engine.ts'
import { refreshSheetTableFilter } from '../features/sheet-tables/sheet-table-filter.ts'
import { getSheetOutlineHiddenSpans } from '../features/sheet-outline/sheet-outline.ts'
import { inferSheetCellValueType, normalizeSheetCellValueType, parseSheetCellText } from '../domain/sheet-cell-value.ts'
import type { SheetAxisSpan } from '../domain/sheet-axis.ts'
import { cloneModel } from '../domain/serialization.ts'
import { FORMULA_DERIVED_METADATA_KEYS, formulaCellCacheMatches, formulaCellCacheSource, formulaDerivedMetadata,
  type FormulaCellCacheSource } from '../features/formula/formula-cache-provenance.ts'
import { equivalentModelData } from '../platform/commands/model-equivalence.ts'
import { readFormulaSpillOwner } from '../features/formula/formula-spill.ts'
import type { SheetCellStylePatch, SheetCellStyleProperty, SheetStyleSource } from '../domain/model.ts'
import type { SheetRangeThemeRule, SheetRangeThemeStyle } from '../domain/model.ts'
import type { SheetBackgroundImage, SheetCellImage, SheetFloatingImage } from '../domain/sheet-images.ts'
import type { SheetDrawingShapeDTO, SheetDrawingState } from '../domain/sheet-drawings.ts'
import type { SheetWatermarkModel } from '../domain/sheet-watermark.ts'
import type { SheetPrintSettings } from '../domain/sheet-print.ts'
import { normalizeSheetWatermark } from '../features/sheet-watermark/sheet-watermark-model.ts'
import { normalizeSheetPrintSettings } from '../features/sheet-print/sheet-print-model.ts'
import { resetWorkbookPrintSettings } from '../features/sheet-print/sheet-print-resources.ts'
import { sheetShapesFromInput, workbookShapesFromInput } from '../features/sheet-drawings/sheet-drawing-shape-input.ts'
import type { ISlicerStylesDefinition, ITimelineStylesDefinition } from '../domain/slicer-styles.ts'
import { composeSheetCellStyles, mergeSheetCellStylePatch, refreshWorkbookCellStyles, resolveSheetCellStyle, sheetStyleResetsAfterPatch,
  type SheetStyleContext } from '../features/sheet-workbench/sheet-style-inheritance.ts'
import { workbookPreparationSlice, type WorkbookPreparationSliceOptions } from './workbook-preparation-slice.ts'
import { sheetMergedRangeExtent } from '../domain/sheet-merges.ts'
import { CHART_SHEET_METADATA_KEY, readChartSheet, type ChartSheetDescriptor } from '../features/charts/chart-sheet-model.ts'

export interface ExcelCellView {
  value: string
  authoredStyle?: SheetCellStylePatch | null
  authoredStyleReference?: string | null
  clearedStyleProperties?: SheetCellStyleProperty[] | null
  themeStyle?: SheetStyleSource
  formula?: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  align?: CellStyle['horizontal']
  dataType?: string
  cachedDataType?: string | null
  vertical?: 'top' | 'middle' | 'bottom'
  background?: string | null
  patternFill?: CellStyle['patternFill']
  color?: string | null
  fontSize?: number
  fontScript?: CellStyle['font']['script']
  numberFormat?: SheetNumberFormat
  cachedValue?: string
  fontFamily?: string
  rawValue?: CellScalar
  displayValue?: string
  rawNumberFormat?: string
  wrap?: boolean
  wrapStrategy?: 'overflow' | 'wrap' | 'clip'
  border?: Record<string, unknown>
  rotation?: number
  rotationVertical?: boolean
  indent?: number
  protection?: CellStyle['protection'] | null
  shrinkToFit?: boolean
  hyperlink?: string | null
  sparkline?: SparklineSpec
  image?: SheetCellImage | null
  richText?: ReadonlyArray<Record<string, unknown>> | null
  /** Null explicitly clears preserved style metadata when formatting is reset. */
  styleMetadata?: Record<string, unknown> | null
  /** Preserved cell extensions also follow content when a merge moves its first non-empty cell. */
  metadata?: Record<string, unknown> | null
  /** Proves which formula/value generated a detached view's calculated extensions. */
  formulaCacheSource?: FormulaCellCacheSource
}
export interface ExcelSheetView {
  /** Workbook author watermark, distinct from worksheet background images. */
  watermark?: SheetWatermarkModel
  /** Derived visible table-header controls; never authoritatively saved. */
  tableFilterHeaders?: Array<{ row: number; columns: number[] }>
  /** Detached rendering contexts retain table themes for sparse empty cells. */
  tables?: SheetTableModel[]
  id: string
  name: string
  tabColor?: string
  cells: Record<string, ExcelCellView>
  images?: SheetFloatingImage[]
  drawingState?: SheetDrawingState
  shapes?: SheetDrawingShapeDTO[]
  backgroundImage?: SheetBackgroundImage | null
  defaultStyle?: SheetStyleSource
  rowStyles?: Record<number, SheetStyleSource>
  columnStyles?: Record<number, SheetStyleSource>
  rowStyleSpans?: SheetAxisSpan<SheetStyleSource>[]
  columnStyleSpans?: SheetAxisSpan<SheetStyleSource>[]
  rowStylePriority?: boolean
  rangeThemeRules?: SheetRangeThemeRule[]
  rangeThemes?: Record<string, SheetRangeThemeStyle>
  /** Workbook sources are carried with the detached view, including sparse blank-cell presentation. */
  workbookDefaultStyle?: SheetStyleSource
  styles?: Record<string, SheetCellStylePatch>
  rowCount: number
  columnCount: number
  merges?: string[]
  freeze?: SheetFreezeView
  columnWidths?: Record<number, number>
  rowHeights?: Record<number, number>
  axisUnit?: 'cssPixel'
  rowHeightSpans?: SheetAxisSpan<number>[]
  columnWidthSpans?: SheetAxisSpan<number>[]
  rowAutoHeightSpans?: SheetAxisSpan<boolean>[]
  rowAutoHeights?: Record<number, number>
  hiddenRows?: number[]
  rowHiddenSpans?: SheetAxisSpan<boolean>[]
  columnHiddenSpans?: SheetAxisSpan<boolean>[]
  outline?: SheetOutlineState
  /** Derived collapsed rows. The domain outline is the persisted source of truth. */
  outlineHiddenRows?: number[]
  /** Derived collapsed columns. The domain outline is the persisted source of truth. */
  outlineHiddenColumns?: number[]
  /** Compact derived visibility; production views do not enumerate each collapsed index. */
  outlineHiddenRowSpans?: readonly SheetAxisSpan<boolean>[]
  outlineHiddenColumnSpans?: readonly SheetAxisSpan<boolean>[]
  /** Derived view visibility. This must never be written back as manually hidden rows. */
  filteredRows?: number[]
  autoFilter?: SheetAutoFilter
  sortInfo?: SheetWorksheetSortState
  legacySortHint?: SheetLegacySortHint
  legacyQueryTables?: SheetLegacyQueryTable[]
  hiddenColumns?: number[]
  showGridlines?: boolean
  /** Saved worksheet zoom ratio (1 = 100%). */
  zoom?: number
  zoomToFit?: boolean
  chartSheet?: ChartSheetDescriptor
  /** null explicitly clears an existing override in view patches. */
  gridlinesColor?: string | null
  visible?: boolean
  /** Preserved worksheet visibility; very hidden sheets are absent from Unhide. */
  hiddenState?: 0 | 1 | 2
  defaultColumnWidth?: number
  defaultRowHeight?: number
  defaultRowAutoHeight?: boolean
  date1904?: boolean
  dataValidations?: SheetDataValidationRule[]
  rangeProtectionRules?: SheetRangeProtectionRule[]
  /** null explicitly removes protection; an omitted value preserves its source. */
  nativeEditableRanges?: NativeSheetEditableRange[]
  cellNotes?: SheetCellNote[]
  cellThreads?: SheetCellThread[]
  nativeProtection?: NativeSheetProtection | null
  worksheetProtection?: SheetWorksheetProtectionRule | null
  conditionalFormats?: SheetConditionalFormatRule[]
}
export interface ExcelWorkbookView { externalLinks?: WorkbookExternalLinksInput | null; nativeProtection?: NativeWorkbookProtection | null; id?: string; name: string; sheets: ExcelSheetView[]; activeSheetId?: string; watermark?: SheetWatermarkModel | null; printSettings?: SheetPrintSettings | null; charts?: ChartModel[]; pivotTables?: PivotTableModel[]; pivotCaches?: PivotCacheModel[]; slicers?: SlicerModel[]; slicerCaches?: SlicerCacheModel[]; slicerStyles?: ISlicerStylesDefinition; timelineStyles?: ITimelineStylesDefinition; tables?: SheetTableModel[]; date1904?: boolean; calculationMode?: 'automatic' | 'manual'; calculationSettings?: IWorkbookCalculationSettings; metadata?: Record<string, unknown>; defaultStyle?: SheetStyleSource; styles?: Record<string, SheetCellStylePatch>; rangeThemes?: Record<string, SheetRangeThemeStyle> }
export const cellKey = (row: number, col: number): string => {
  let result = ''
  for (let index = col; index >= 0; index = Math.floor(index/26)-1) result = String.fromCharCode(index%26+65)+result
  return result+(row+1)
}
export const parseCellKey = (key: string): { row: number; col: number } | undefined => {
  const match = /^([A-Z]+)(\d+)$/.exec(key.toUpperCase())
  if (!match) return
  let col = 0
  for (const char of match[1]!) col = col*26+char.charCodeAt(0)-64
  return { row: Number(match[2])-1, col: col-1 }
}
export const toExcelCellView = (cell: SpreadsheetCell): ExcelCellView => ({
  authoredStyle: cell.authoredStyle === undefined ? undefined : cloneModel(cell.authoredStyle),
  authoredStyleReference: cell.authoredStyleReference,
  clearedStyleProperties: cell.clearedStyleProperties ? [...cell.clearedStyleProperties] : undefined,
  themeStyle: cell.themeStyle === undefined ? undefined : cloneModel(cell.themeStyle),
  value: cell.formula ? '' : cell.value === null ? '' : String(cell.value), formula: cell.formula ?? undefined,
  bold: cell.style.font.bold, italic: cell.style.font.italic, underline: cell.style.font.underline, strike: cell.style.font.strike,
  align: cell.style.horizontal,
  dataType: cell.dataType, cachedDataType: cell.cachedDataType,
  vertical: cell.style.vertical, background: cell.style.fill, patternFill: cell.style.patternFill, color: cell.style.font.color,
  fontSize: cell.style.font.size, fontFamily: cell.style.font.family, fontScript: cell.style.font.script,
  numberFormat: classifySheetNumberFormat(cell.style.numberFormat) === 'custom' ? undefined : classifySheetNumberFormat(cell.style.numberFormat) as SheetNumberFormat,
  cachedValue: cell.formula ? cell.display : undefined, rawValue: cell.value, displayValue: cell.display,
  rawNumberFormat: cell.style.numberFormat, wrap: cell.style.wrap, wrapStrategy: cell.style.wrapStrategy, border: cell.style.border,
  rotation: cell.style.rotation === 255 ? 0 : cell.style.rotation,
  rotationVertical: cell.style.rotationVertical === true || cell.style.rotation === 255,
  protection: cell.style.protection ? { ...cell.style.protection } : undefined,
  indent: cell.style.indent, shrinkToFit: cell.style.shrinkToFit,
  hyperlink: cell.hyperlink ?? undefined,
  sparkline: cell.sparkline ? { ...cell.sparkline } : undefined,
  image: cell.image ? cloneModel(cell.image) : undefined,
  richText: cell.richText ? cloneModel(cell.richText) : undefined,
  styleMetadata: cell.style.metadata ? cloneModel(cell.style.metadata) : undefined,
  metadata: cell.metadata ? cloneModel(cell.metadata) : undefined,
  formulaCacheSource: formulaCellCacheSource(cell),
})
function emptyExcelWorkbookView(workbook: WorkbookModel): ExcelWorkbookView {
  const shapes = workbookShapesFromInput(workbook.sheets)
  return {
    nativeProtection: workbook.nativeProtection ? normalizeNativeWorkbookProtection(workbook.nativeProtection) : null,
    ...(workbook.externalLinks === undefined ? {} : { externalLinks: cloneModel(workbook.externalLinks) }),
    id: workbook.id, name: workbook.name, activeSheetId: workbook.activeSheetId, date1904: workbook.date1904, calculationMode: workbook.calculationMode ?? 'automatic',
    ...(workbook.calculationSettings === undefined ? {} : { calculationSettings: normalizeWorkbookCalculationSettings(workbook.calculationSettings) }),
    watermark: workbook.watermark ? cloneModel(workbook.watermark) : null,
    printSettings: workbook.printSettings ? cloneModel(workbook.printSettings) : null,
    defaultStyle: workbook.defaultStyle === undefined ? undefined : cloneModel(workbook.defaultStyle),
    styles: workbook.styles ? cloneModel(workbook.styles) : undefined,
    rangeThemes: workbook.rangeThemes ? cloneModel(workbook.rangeThemes) : undefined,
    metadata: workbook.metadata ? cloneModel(workbook.metadata) : undefined,
    charts: workbook.charts?.map(cloneChartModel),
    pivotTables: workbook.pivotTables?.map(clonePivotTableModel),
    pivotCaches: workbook.pivotCaches?.map(cache => cloneModel(cache)),
    slicers: workbook.slicers?.map(slicer => cloneModel(slicer)),
    slicerCaches: workbook.slicerCaches?.map(cache => cloneModel(cache)),
    slicerStyles: workbook.slicerStyles === undefined ? undefined : cloneModel(workbook.slicerStyles),
    timelineStyles: workbook.timelineStyles === undefined ? undefined : cloneModel(workbook.timelineStyles),
    tables: workbook.tables?.map(cloneSheetTable),
    sheets: workbook.sheets.map((sheet, index) => {
      const cells: Record<string, ExcelCellView> = {}
      const mergeExtent = sheetMergedRangeExtent(sheet.mergedRanges)
      let rowCount = Math.max(1, sheet.rowCount ?? DEFAULT_SHEET_ROW_COUNT, mergeExtent.rows)
      let columnCount = Math.max(1, sheet.columnCount ?? DEFAULT_SHEET_COLUMN_COUNT, mergeExtent.columns)
      // An anchor contributes to view extent, not an authored resize in the collaboration log.
      for (const thread of sheet.cellThreads ?? []) {
        rowCount = Math.max(rowCount, thread.row + 1)
        columnCount = Math.max(columnCount, thread.col + 1)
      }
      return {
        id: sheet.id, name: sheet.name, tabColor: sheet.tabColor, cells, rowCount, columnCount,
        watermark: workbook.watermark ? cloneModel(workbook.watermark) : undefined,
        images: sheet.images ? cloneModel(sheet.images) : undefined,
        drawingState: sheet.drawingState ? cloneModel(sheet.drawingState) : undefined,
        shapes: shapes[index],
        backgroundImage: sheet.backgroundImage ? cloneModel(sheet.backgroundImage) : undefined,
        defaultStyle: sheet.defaultStyle === undefined ? undefined : cloneModel(sheet.defaultStyle),
        rowStyles: sheet.rowStyles ? cloneModel(sheet.rowStyles) : undefined,
        columnStyles: sheet.columnStyles ? cloneModel(sheet.columnStyles) : undefined,
        rowStyleSpans: sheet.rowStyleSpans ? cloneModel(sheet.rowStyleSpans) : undefined,
        columnStyleSpans: sheet.columnStyleSpans ? cloneModel(sheet.columnStyleSpans) : undefined,
        rowStylePriority: sheet.rowStylePriority,
        rangeThemeRules: sheet.rangeThemeRules ? cloneModel(sheet.rangeThemeRules) : undefined,
        rangeThemes: workbook.rangeThemes ? cloneModel(workbook.rangeThemes) : undefined,
        tables: workbook.tables?.filter(table => table.sheetId === sheet.id).map(cloneSheetTable),
        workbookDefaultStyle: workbook.defaultStyle === undefined ? undefined : cloneModel(workbook.defaultStyle),
        styles: workbook.styles ? cloneModel(workbook.styles) : undefined,
        merges: sheet.mergedRanges.map((r) => cellKey(r.startRow,r.startCol)+':'+cellKey(r.endRow,r.endCol)),
        freeze: readSheetFreeze(sheet),
        columnWidths: { ...sheet.columnWidths }, rowHeights: { ...sheet.rowHeights },
        axisUnit: sheet.axisUnit ?? 'cssPixel',
        rowHeightSpans: sheet.rowHeightSpans?.map(span => ({ ...span })), columnWidthSpans: sheet.columnWidthSpans?.map(span => ({ ...span })),
        rowAutoHeightSpans: sheet.rowAutoHeightSpans?.map(span => ({ ...span })), rowAutoHeights: sheet.rowAutoHeights ? { ...sheet.rowAutoHeights } : undefined,
        hiddenRows: [...(sheet.hiddenRows ?? [])], hiddenColumns: [...(sheet.hiddenColumns ?? [])],
        rowHiddenSpans: sheet.rowHiddenSpans?.map(span => ({ ...span })), columnHiddenSpans: sheet.columnHiddenSpans?.map(span => ({ ...span })),
        outline: sheet.outline ? { ...sheet.outline, groups: sheet.outline.groups.map(group => ({ ...group })) } : undefined,
        outlineHiddenRowSpans: sheet.outline ? getSheetOutlineHiddenSpans(sheet.outline, 'row', rowCount) : [],
        outlineHiddenColumnSpans: sheet.outline ? getSheetOutlineHiddenSpans(sheet.outline, 'column', columnCount) : [],
        filteredRows: [...new Set([...(sheet.autoFilter?.filteredRows ?? []), ...(workbook.tables ?? []).filter(table => table.sheetId === sheet.id).flatMap(table => {
          if (!table.autoFilter) return []
          return refreshSheetTableFilter(sheet, cloneModel(table), workbook)
        })])],
        autoFilter: sheet.autoFilter ? cloneModel(sheet.autoFilter) : undefined,
        sortInfo: sheet.sortInfo ? cloneModel(sheet.sortInfo) : undefined,
        legacySortHint: sheet.legacySortHint ? cloneModel(sheet.legacySortHint) : undefined,
        legacyQueryTables: sheet.legacyQueryTables ? cloneModel(sheet.legacyQueryTables) : undefined,
        tableFilterHeaders: (workbook.tables ?? []).filter(table => table.sheetId === sheet.id && table.showHeaderRow && table.showAutoFilter !== false)
          .map(table => ({ row: table.range.startRow, columns: table.columns.flatMap((column, index) => column.showFilterButton === false ? [] : [table.range.startCol + index]) })),
        showGridlines: sheet.showGridlines, zoom: sheet.zoom, zoomToFit: sheet.zoomToFit, chartSheet: readChartSheet(sheet),
        gridlinesColor: sheet.gridlinesColor ?? null,
        visible: sheet.visible === false || sheet.metadata?.hiddenState === 1 || sheet.metadata?.hiddenState === 2
          || sheet.metadata?.hiddenState === 'hidden' || sheet.metadata?.hiddenState === 'veryHidden' ? false : sheet.visible,
        hiddenState: sheet.metadata?.hiddenState === 2 || sheet.metadata?.hiddenState === 'veryHidden' ? 2
          : sheet.metadata?.hiddenState === 1 || sheet.metadata?.hiddenState === 'hidden' || sheet.visible === false ? 1 : 0,
        defaultColumnWidth: sheet.defaultColumnWidth, defaultRowHeight: sheet.defaultRowHeight,
        defaultRowAutoHeight: sheet.defaultRowAutoHeight,
        date1904: workbook.date1904,
        dataValidations: sheet.dataValidations ? cloneModel(sheet.dataValidations) : undefined,
        rangeProtectionRules: sheet.rangeProtectionRules?.map(rule => ({ ...rule, ranges: rule.ranges.map(range => ({ ...range })), allowedUserIds: [...rule.allowedUserIds] })),
        nativeEditableRanges: sheet.nativeEditableRanges === undefined ? undefined : normalizeNativeEditableRanges(sheet.nativeEditableRanges),
        cellNotes: sheet.cellNotes === undefined ? undefined : cloneModel(sheet.cellNotes),
        cellThreads: sheet.cellThreads === undefined ? undefined : cloneModel(sheet.cellThreads),
        nativeProtection: sheet.nativeProtection ? normalizeNativeSheetProtection(sheet.nativeProtection) : null,
        worksheetProtection: sheet.worksheetProtection ? { ...sheet.worksheetProtection, allowedUserIds: [...sheet.worksheetProtection.allowedUserIds] } : null,
        conditionalFormats: sheet.conditionalFormats?.map(cloneConditionalFormatRule),
      }
    }),
  }
}
function projectExcelCell(workbook: WorkbookModel, sheet: SpreadsheetSheet, view: ExcelSheetView, cell: SpreadsheetCell): void {
  view.cells[cellKey(cell.row, cell.col)] = toExcelCellView({ ...cell, style: resolveSheetCellStyle(sheet, cell.row, cell.col, cell, workbook) })
  view.rowCount = Math.max(view.rowCount, cell.row + 1)
  view.columnCount = Math.max(view.columnCount, cell.col + 1)
}
function completeExcelSheetView(sheet: SpreadsheetSheet, view: ExcelSheetView): void {
  if (!sheet.outline) return
  view.outlineHiddenRowSpans = getSheetOutlineHiddenSpans(sheet.outline, 'row', view.rowCount)
  view.outlineHiddenColumnSpans = getSheetOutlineHiddenSpans(sheet.outline, 'column', view.columnCount)
}
export function toExcelWorkbookView(workbook: WorkbookModel): ExcelWorkbookView {
  const result = emptyExcelWorkbookView(workbook)
  workbook.sheets.forEach((sheet, index) => {
    const view = result.sheets[index]!
    for (const key in sheet.cells) if (Object.hasOwn(sheet.cells, key)) projectExcelCell(workbook, sheet, view, sheet.cells[key]!)
    completeExcelSheetView(sheet, view)
  })
  return result
}
/** The same projection as the synchronous adapter, prepared in bounded host slices. */
export async function toExcelWorkbookViewAsync(workbook: WorkbookModel, options: WorkbookPreparationSliceOptions = {}): Promise<ExcelWorkbookView> {
  const slice = workbookPreparationSlice(options), result = emptyExcelWorkbookView(workbook)
  for (let index = 0; index < workbook.sheets.length; index++) {
    const sheet = workbook.sheets[index]!, view = result.sheets[index]!
    for (const key in sheet.cells) {
      if (!Object.hasOwn(sheet.cells, key)) continue
      projectExcelCell(workbook, sheet, view, sheet.cells[key]!)
      if (slice.shouldYield()) await slice.yield()
    }
    completeExcelSheetView(sheet, view)
  }
  slice.check()
  return result
}
function rawValue(cell: ExcelCellView, original?: SpreadsheetCell): CellScalar {
  if (cell.formula) {
    if (cell.rawValue !== undefined) return cell.rawValue
    if (original?.formula === cell.formula) return original.value
    if (cell.cachedValue === undefined || cell.cachedValue === '') return null
    const type = cell.cachedDataType ?? (normalizeSheetCellValueType(cell.dataType) === 'formula' ? undefined : cell.dataType)
    return parseSheetCellText(cell.cachedValue, type)
  }
  if (original && cell.rawValue !== undefined && Object.is(cell.rawValue, original.value)
    && cell.value !== String(original.value ?? '') && cell.value !== original.display) {
    return parseSheetCellText(cell.value, cell.dataType)
  }
  if (cell.rawValue !== undefined) return cell.rawValue
  if (original && String(original.value ?? '') === cell.value) return original.value
  return parseSheetCellText(cell.value, cell.dataType ?? (isSheetTextNumberFormat(cell.rawNumberFormat) || cell.numberFormat === 'text' ? 'text' : undefined))
}
function retainsDomainFormulaCache(cell: ExcelCellView, previous?: SpreadsheetCell): boolean {
  if (!cell.formula || cell.formula !== previous?.formula || cell.metadata === null) return false
  if (!cell.formulaCacheSource) return !cell.metadata
    || equivalentModelData(formulaDerivedMetadata(cell.metadata), formulaDerivedMetadata(previous.metadata))
  return formulaCellCacheMatches(cell.formulaCacheSource, {
    formula: cell.formula, value: cell.rawValue === undefined ? previous.value : cell.rawValue,
    dataType: cell.dataType ?? previous.dataType, cachedDataType: cell.cachedDataType === undefined ? previous.cachedDataType : cell.cachedDataType,
  }, cell.metadata)
}
export interface ExcelCellViewMappingOptions {
  date1904?: boolean
  previousDate1904?: boolean
  numberFormatLocale?: string
}

/** The same cell mapping serves a single input command and a complete workbook view update. */
export function applyExcelCellView(position: { row: number; col: number }, cell: ExcelCellView, previous?: SpreadsheetCell,
  options: ExcelCellViewMappingOptions = {}): SpreadsheetCell {
  const { date1904, previousDate1904, numberFormatLocale } = options
  // A projected cache that has not changed since capture cannot replace a newer
  // domain result. A computed view changes its provenance values or derived DTOs.
  if (retainsDomainFormulaCache(cell, previous)) {
    const metadata = cloneModel(cell.metadata ?? previous!.metadata ?? {})
    for (const key of FORMULA_DERIVED_METADATA_KEYS) delete metadata[key]
    Object.assign(metadata, formulaDerivedMetadata(previous!.metadata))
    cell = { ...cell, rawValue: previous!.value, cachedValue: previous!.display, displayValue: previous!.display,
      dataType: previous!.dataType, cachedDataType: previous!.cachedDataType, metadata: Object.keys(metadata).length ? metadata : undefined }
  }
  const id = position.row + ':' + position.col
  const numberFormat = cell.rawNumberFormat ?? (cell.numberFormat ? SHEET_NUMBER_FORMATS[cell.numberFormat] : previous?.style.numberFormat) ?? 'General'
  const value = rawValue(cell, previous)
  const formula = cell.formula ?? null
  const sameContent = previous !== undefined && previous.formula === formula && Object.is(previous.value, value)
  const dataType = sameContent ? cell.dataType ?? previous?.dataType : formula ? 'formula'
    : normalizeSheetCellValueType(cell.dataType) === 'formula' ? inferSheetCellValueType(value) : cell.dataType ?? inferSheetCellValueType(value)
  const cachedDataType = sameContent ? cell.cachedDataType === undefined ? previous?.cachedDataType : cell.cachedDataType
    : formula ? cell.cachedDataType === undefined ? value === null ? null : inferSheetCellValueType(value) : cell.cachedDataType : null
  const samePresentation = sameContent && previous?.style.numberFormat === numberFormat && date1904 === previousDate1904
  const preservedDisplay = samePresentation ? cell.displayValue ?? (formula ? cell.cachedValue : undefined) ?? previous?.display : undefined
  const display = preservedDisplay ?? (formula && value === null ? cell.displayValue ?? cell.cachedValue ?? (sameContent ? previous?.display : undefined) ?? formula
    : formatSheetValue(value, numberFormat, date1904, numberFormatLocale)
      ?? cell.displayValue ?? (formula ? cell.cachedValue ?? formula : sameContent ? previous?.display ?? cell.value : cell.value))
  const metadata = cell.metadata === null ? undefined : cell.metadata ? cloneModel(cell.metadata) : previous?.metadata ? { ...previous.metadata } : undefined
  const cacheMatches = formulaCellCacheMatches(cell.formulaCacheSource, { formula, value, dataType, cachedDataType }, metadata)
  const suppliedCalculation = !!cell.metadata && cell.rawValue !== undefined && !!(formula || readFormulaSpillOwner({ metadata: cell.metadata }))
    && !equivalentModelData(formulaDerivedMetadata(cell.metadata), formulaDerivedMetadata(previous?.metadata))
  if (metadata && !sameContent && !cacheMatches && !suppliedCalculation) {
    for (const key of FORMULA_DERIVED_METADATA_KEYS) delete metadata[key]
  }
  if (metadata && cell.richText === null && !cacheMatches && !suppliedCalculation) delete metadata.formulaError
  if (metadata && (!sameContent && !cacheMatches && !suppliedCalculation || cell.image === null)) {
    delete metadata.publicBody; delete metadata.sheetImagePublicDrawingId
    delete metadata.publicSharedFormulaId
    delete metadata.clipboardHtml; delete metadata.clipboardHtmlOriginal
    delete metadata.officeCellBodySource; delete metadata.officeSheetCellImageProjection
  }
  const rotationVertical = cell.rotationVertical ?? (cell.rotation === 255 ? true : previous?.style.rotationVertical)
  const rotation = cell.rotation === 255 ? 0 : cell.rotation ?? previous?.style.rotation
  const result: SpreadsheetCell = {
    ...previous, id, ...position, value, formula, dataType, cachedDataType, metadata,
    authoredStyle: cell.authoredStyle === null ? {} : cell.authoredStyle !== undefined ? cloneModel(cell.authoredStyle)
      : previous?.authoredStyle !== undefined ? cloneModel(previous.authoredStyle) : previous ? undefined
        : cell.authoredStyleReference ? {} : sheetViewCellStylePatch(cell),
    authoredStyleReference: cell.authoredStyleReference === null ? undefined : cell.authoredStyleReference ?? previous?.authoredStyleReference,
    clearedStyleProperties: cell.clearedStyleProperties === null ? undefined : cell.clearedStyleProperties === undefined
      ? previous?.clearedStyleProperties : [...cell.clearedStyleProperties],
    themeStyle: cell.themeStyle === undefined ? previous?.themeStyle : cell.themeStyle,
    hyperlink: cell.hyperlink === undefined ? previous ? previous.hyperlink : null : cell.hyperlink,
    sparkline: cell.sparkline ? { ...cell.sparkline } : undefined,
    image: cell.image === null ? undefined : cell.image ? cloneModel(cell.image) : sameContent ? previous?.image : undefined,
    richText: cell.richText === null ? undefined : cell.richText ? cloneModel(cell.richText) : sameContent ? previous?.richText : undefined,
    display,
    style: {
      ...previous?.style,
      font: {
        family: cell.fontFamily ?? previous?.style.font.family ?? 'Aptos', size: cell.fontSize ?? previous?.style.font.size ?? 11,
        bold: cell.bold ?? previous?.style.font.bold ?? false, italic: cell.italic ?? previous?.style.font.italic ?? false,
        underline: cell.underline ?? previous?.style.font.underline ?? false, strike: cell.strike ?? previous?.style.font.strike ?? false,
        color: cell.color === undefined ? previous?.style.font.color ?? null : cell.color,
        script: cell.fontScript ?? previous?.style.font.script,
      },
      fill: cell.background === undefined ? previous?.style.fill ?? null : cell.background,
      patternFill: cell.patternFill !== undefined ? cloneModel(cell.patternFill)
        : cell.background !== undefined && cell.background !== previous?.style.fill && previous?.style.patternFill ? null : previous?.style.patternFill,
      horizontal: cell.align ?? previous?.style.horizontal ?? 'general', vertical: cell.vertical ?? previous?.style.vertical ?? 'middle',
      wrap: cell.wrap ?? previous?.style.wrap ?? false, wrapStrategy: cell.wrapStrategy ?? previous?.style.wrapStrategy, border: cell.border ?? previous?.style.border,
      rotation, rotationVertical, indent: cell.indent ?? previous?.style.indent,
      protection: cell.protection === null ? undefined : cell.protection ?? previous?.style.protection,
      shrinkToFit: cell.shrinkToFit ?? previous?.style.shrinkToFit, numberFormat,
      metadata: cell.styleMetadata === null ? undefined : cell.styleMetadata ?? previous?.style.metadata,
    },
  }
  // A new view cell with explicit provenance can contain inherited presentation. Its direct cache starts sparse.
  if (!previous && cell.authoredStyle !== undefined) result.style = composeSheetCellStyles(result.authoredStyle)
  return result
}
export function applyExcelWorkbookView(workbook: WorkbookModel, view: ExcelWorkbookView, numberFormatLocale?: string): WorkbookModel {
  const date1904 = view.date1904 ?? workbook.date1904
  const result: WorkbookModel = {
    ...workbook,
    externalLinks: view.externalLinks === null ? undefined : view.externalLinks === undefined ? workbook.externalLinks : normalizeWorkbookExternalLinks(view.externalLinks),
    nativeProtection: view.nativeProtection === null ? undefined : view.nativeProtection === undefined ? workbook.nativeProtection : normalizeNativeWorkbookProtection(view.nativeProtection), id: view.id ?? workbook.id, name: view.name, activeSheetId: view.activeSheetId ?? workbook.activeSheetId, date1904,
    watermark: view.watermark === null ? undefined : view.watermark === undefined ? workbook.watermark : normalizeSheetWatermark(view.watermark),
    printSettings: view.printSettings === null ? undefined : view.printSettings === undefined ? workbook.printSettings : normalizeSheetPrintSettings(view.printSettings),
    metadata: view.metadata ? cloneModel(view.metadata) : workbook.metadata,
    defaultStyle: view.defaultStyle === undefined ? workbook.defaultStyle : cloneModel(view.defaultStyle),
    styles: view.styles ? cloneModel(view.styles) : workbook.styles,
    rangeThemes: view.rangeThemes === undefined ? workbook.rangeThemes : cloneModel(view.rangeThemes),
    charts: view.charts?.map(cloneChartModel) ?? workbook.charts,
    pivotTables: view.pivotTables?.map(clonePivotTableModel) ?? workbook.pivotTables,
    pivotCaches: view.pivotCaches?.map(cache => cloneModel(cache)) ?? workbook.pivotCaches,
    slicers: view.slicers?.map(slicer => cloneModel(slicer)) ?? workbook.slicers,
    slicerCaches: view.slicerCaches?.map(cache => cloneModel(cache)) ?? workbook.slicerCaches,
    slicerStyles: Object.hasOwn(view, 'slicerStyles') ? view.slicerStyles === undefined ? undefined : cloneModel(view.slicerStyles) : workbook.slicerStyles,
    timelineStyles: Object.hasOwn(view, 'timelineStyles') ? view.timelineStyles === undefined ? undefined : cloneModel(view.timelineStyles) : workbook.timelineStyles,
    tables: view.tables?.map(cloneSheetTable) ?? workbook.tables,
    calculationMode: view.calculationMode === 'manual' ? 'manual' : 'automatic',
    ...(view.calculationSettings === undefined ? {} : { calculationSettings: normalizeWorkbookCalculationSettings(view.calculationSettings) }),
    sheets: view.sheets.map((source) => {
      const original = workbook.sheets.find((sheet) => sheet.id === source.id)
      const shapes = sheetShapesFromInput(source, source.id)
      const cells: Record<string, SpreadsheetCell> = {}
      for (const [key, cell] of Object.entries(source.cells)) {
        const position = parseCellKey(key)
        if (!position) continue
        const id = position.row+':'+position.col
        const previous = original?.cells[id]
        cells[id] = applyExcelCellView(position, cell, previous, { date1904, previousDate1904: workbook.date1904, numberFormatLocale })
      }
      const next: WorkbookModel['sheets'][number] = {
        ...original, id: source.id, name: source.name, tabColor: source.tabColor ?? original?.tabColor, cells, visible: source.visible ?? original?.visible ?? true,
        images: source.images === undefined ? original?.images : cloneModel(source.images),
        drawingState: source.drawingState === undefined ? original?.drawingState : cloneModel(source.drawingState),
        shapes: shapes === undefined ? original ? sheetShapesFromInput(original, original.id) : undefined : shapes,
        backgroundImage: source.backgroundImage === null ? undefined : source.backgroundImage === undefined ? original?.backgroundImage : cloneModel(source.backgroundImage),
        defaultStyle: source.defaultStyle === undefined ? original?.defaultStyle : cloneModel(source.defaultStyle),
        rowStyles: source.rowStyles === undefined ? original?.rowStyles : cloneModel(source.rowStyles),
        columnStyles: source.columnStyles === undefined ? original?.columnStyles : cloneModel(source.columnStyles),
        rowStyleSpans: source.rowStyleSpans === undefined ? original?.rowStyleSpans : cloneModel(source.rowStyleSpans),
        columnStyleSpans: source.columnStyleSpans === undefined ? original?.columnStyleSpans : cloneModel(source.columnStyleSpans),
        rowStylePriority: source.rowStylePriority ?? original?.rowStylePriority,
        rangeThemeRules: source.rangeThemeRules === undefined ? original?.rangeThemeRules : cloneModel(source.rangeThemeRules),
        dataValidations: source.dataValidations ? cloneModel(source.dataValidations) : original?.dataValidations,
        conditionalFormats: (source.conditionalFormats ?? original?.conditionalFormats)?.map(cloneConditionalFormatRule),
        rangeProtectionRules: source.rangeProtectionRules?.map(rule => ({ ...rule, ranges: rule.ranges.map(range => ({ ...range })), allowedUserIds: [...rule.allowedUserIds] })) ?? original?.rangeProtectionRules,
        nativeEditableRanges: source.nativeEditableRanges === undefined ? original?.nativeEditableRanges : normalizeNativeEditableRanges(source.nativeEditableRanges),
        cellNotes: source.cellNotes === undefined ? original?.cellNotes : normalizeSheetCellNotes(source.cellNotes),
        cellThreads: source.cellThreads === undefined ? original?.cellThreads : normalizeSheetCellThreads(source.cellThreads),
        nativeProtection: source.nativeProtection === null ? undefined : source.nativeProtection === undefined ? original?.nativeProtection : normalizeNativeSheetProtection(source.nativeProtection),
        worksheetProtection: source.worksheetProtection === null ? undefined : source.worksheetProtection === undefined ? original?.worksheetProtection
          : { ...source.worksheetProtection, allowedUserIds: [...source.worksheetProtection.allowedUserIds] },
        rowCount: source.rowCount, columnCount: source.columnCount,
        columnWidths: { ...(source.columnWidths ?? original?.columnWidths) }, rowHeights: { ...(source.rowHeights ?? original?.rowHeights) },
        axisUnit: 'cssPixel',
        rowHeightSpans: (source.rowHeightSpans ?? original?.rowHeightSpans)?.map(span => ({ ...span })),
        columnWidthSpans: (source.columnWidthSpans ?? original?.columnWidthSpans)?.map(span => ({ ...span })),
        rowAutoHeightSpans: (source.rowAutoHeightSpans ?? original?.rowAutoHeightSpans)?.map(span => ({ ...span })),
        rowAutoHeights: source.rowAutoHeights ? { ...source.rowAutoHeights } : original?.rowAutoHeights ? { ...original.rowAutoHeights } : undefined,
        hiddenRows: [...(source.hiddenRows ?? original?.hiddenRows ?? [])], hiddenColumns: [...(source.hiddenColumns ?? original?.hiddenColumns ?? [])],
        rowHiddenSpans: (source.rowHiddenSpans ?? original?.rowHiddenSpans)?.map(span => ({ ...span })),
        columnHiddenSpans: (source.columnHiddenSpans ?? original?.columnHiddenSpans)?.map(span => ({ ...span })),
        outline: source.outline ? { ...source.outline, groups: source.outline.groups.map(group => ({ ...group })) } : original?.outline ? { ...original.outline, groups: original.outline.groups.map(group => ({ ...group })) } : undefined,
        showGridlines: source.showGridlines ?? original?.showGridlines ?? true,
        zoom: source.zoom ?? original?.zoom,
        zoomToFit: source.zoomToFit ?? original?.zoomToFit,
        ...(source.chartSheet ? { metadata: { ...original?.metadata, [CHART_SHEET_METADATA_KEY]: cloneModel(source.chartSheet) } } : {}),
        gridlinesColor: source.gridlinesColor === null ? undefined : source.gridlinesColor ?? original?.gridlinesColor,
        defaultColumnWidth: source.defaultColumnWidth ?? original?.defaultColumnWidth,
        defaultRowHeight: source.defaultRowHeight ?? original?.defaultRowHeight,
        defaultRowAutoHeight: source.defaultRowAutoHeight ?? original?.defaultRowAutoHeight,
        frozenRows: source.freeze?.rows ?? original?.frozenRows ?? 0, frozenCols: source.freeze?.columns ?? original?.frozenCols ?? 0,
        frozenFirstRow: source.freeze ? source.freeze.firstRow : original?.frozenFirstRow,
        frozenFirstColumn: source.freeze ? source.freeze.firstColumn : original?.frozenFirstColumn,
        mergedRanges: source.merges?.map((merge) => {
          const [start,end] = merge.split(':')
          const first = parseCellKey(start ?? '') ?? {row:0,col:0}
          const last = parseCellKey(end ?? start ?? '') ?? first
          return { startRow:first.row,startCol:first.col,endRow:last.row,endCol:last.col }
        }) ?? [],
        autoFilter: source.autoFilter ? cloneModel(source.autoFilter)
          : Object.hasOwn(source, 'autoFilter') ? undefined
            : original?.autoFilter ? cloneModel(original.autoFilter) : undefined,
      }
      if (source.hiddenState !== undefined || source.visible !== undefined) {
        if (source.hiddenState !== undefined && source.hiddenState !== 0 && source.hiddenState !== 1 && source.hiddenState !== 2) throw new TypeError('工作表隐藏状态无效。')
        const priorVeryHidden = original?.metadata?.hiddenState === 2 || original?.metadata?.hiddenState === 'veryHidden'
        // Preserve the accepted visible patch contract. hiddenState retains the
        // hidden/veryHidden distinction when the view explicitly stays hidden.
        const hiddenState = source.visible === true ? 0 : source.visible === false
          ? source.hiddenState === 2 || source.hiddenState === undefined && priorVeryHidden ? 2 : 1 : source.hiddenState ?? 0
        if (hiddenState !== 0 || next.metadata?.hiddenState !== undefined) next.metadata = { ...next.metadata, hiddenState }
        next.visible = hiddenState === 0
      }
      const sortInfo = normalizeWorksheetSortState(Object.hasOwn(source, 'sortInfo') ? source.sortInfo : original?.sortInfo)
      const legacySortHint = normalizeLegacySortHint(Object.hasOwn(source, 'legacySortHint') ? source.legacySortHint : original?.legacySortHint)
      const legacyQueryTables = normalizeLegacyQueryTables(Object.hasOwn(source, 'legacyQueryTables') ? source.legacyQueryTables : original?.legacyQueryTables)
      if (sortInfo) {
        next.sortInfo = sortInfo
        next.rowCount = Math.max(source.rowCount, sortInfo.range.endRow + 1)
        next.columnCount = Math.max(source.columnCount, sortInfo.range.endCol + 1)
      } else delete next.sortInfo
      if (legacySortHint) next.legacySortHint = legacySortHint
      else delete next.legacySortHint
      if (legacyQueryTables.length) next.legacyQueryTables = legacyQueryTables
      else delete next.legacyQueryTables
      if (next.autoFilter) {
        next.autoFilter = { ...next.autoFilter, columns: { ...next.autoFilter.columns }, filteredRows: [...next.autoFilter.filteredRows] }
      }
      return next
    }),
  }
  if (view.printSettings === null && workbook.printSettings !== undefined) resetWorkbookPrintSettings(result)
  assertWorkbookCellThreadBudget(result.sheets, result.metadata?.nativeThreadPeople)
  refreshWorkbookCellStyles(result, workbook, true, numberFormatLocale)
  for (const sheet of result.sheets) if (sheet.autoFilter) refreshAutoFilter(sheet, result)
  return result
}

export function sheetViewCellStylePatch(cell: ExcelCellView | undefined): SheetCellStylePatch {
  if (!cell) return {}
  const patch: SheetCellStylePatch = {}, font: SheetCellStylePatch['font'] = {}
  const fontFields = { fontFamily: 'family', fontSize: 'size', fontScript: 'script', bold: 'bold', italic: 'italic', underline: 'underline', strike: 'strike', color: 'color' } as const
  for (const [field, key] of Object.entries(fontFields)) {
    const value = cell[field as keyof typeof fontFields]
    if (value !== undefined) Object.assign(font, { [key]: value })
  }
  if (Object.keys(font).length) patch.font = font
  const fields = { background: 'fill', patternFill: 'patternFill', align: 'horizontal', vertical: 'vertical', wrap: 'wrap', wrapStrategy: 'wrapStrategy',
    border: 'border', rotation: 'rotation', rotationVertical: 'rotationVertical', indent: 'indent', shrinkToFit: 'shrinkToFit', protection: 'protection', styleMetadata: 'metadata' } as const
  for (const [field, key] of Object.entries(fields)) {
    const value = cell[field as keyof typeof fields]
    if (value !== undefined && !((key === 'metadata' || key === 'protection') && value === null)) Object.assign(patch, { [key]: value })
  }
  if (cell.rawNumberFormat !== undefined) patch.numberFormat = cell.rawNumberFormat
  else if (cell.numberFormat !== undefined) patch.numberFormat = SHEET_NUMBER_FORMATS[cell.numberFormat]
  return patch
}

/** Read an effective cell without populating the document's sparse cell map. */
export function sheetViewCellAt(sheet: ExcelSheetView, row: number, col: number, context?: SheetStyleContext): ExcelCellView {
  const cell = sheet.cells[cellKey(row, col)]
  const inherited = sheetViewCellStylePatch(cell)
  const style = resolveSheetCellStyle(sheet, row, col, cell ? { style: composeSheetCellStyles(inherited),
    authoredStyle: cell.authoredStyle === null ? {} : cell.authoredStyle ?? (cell.authoredStyleReference ? {} : inherited),
    authoredStyleReference: cell.authoredStyleReference ?? undefined, clearedStyleProperties: cell.clearedStyleProperties ?? undefined,
    themeStyle: cell.themeStyle } : undefined,
    context ?? { defaultStyle: sheet.workbookDefaultStyle, styles: sheet.styles, rangeThemes: sheet.rangeThemes, tables: sheet.tables })
  const result = toExcelCellView({ id: `${row}:${col}`, row, col, value: cell?.rawValue ?? null, formula: cell?.formula ?? null,
    display: cell?.displayValue ?? cell?.value ?? '', style, authoredStyle: cell ? cell.authoredStyle ?? (cell.authoredStyleReference ? {} : inherited) : {}, themeStyle: cell?.themeStyle,
    authoredStyleReference: cell?.authoredStyleReference ?? undefined, clearedStyleProperties: cell?.clearedStyleProperties ?? undefined })
  return { ...result, ...cell, rawValue: cell ? cell.rawValue : null, fontFamily: style.font.family, fontSize: style.font.size, fontScript: style.font.script, bold: style.font.bold, italic: style.font.italic,
    underline: style.font.underline, strike: style.font.strike, color: style.font.color, background: style.fill, patternFill: style.patternFill, align: style.horizontal,
    vertical: style.vertical, rawNumberFormat: style.numberFormat, numberFormat: classifySheetNumberFormat(style.numberFormat) === 'custom' ? undefined
      : classifySheetNumberFormat(style.numberFormat) as SheetNumberFormat, wrap: style.wrap, wrapStrategy: style.wrapStrategy, border: style.border,
    rotation: style.rotation, rotationVertical: style.rotationVertical, indent: style.indent, shrinkToFit: style.shrinkToFit,
    protection: style.protection, styleMetadata: style.metadata, authoredStyle: cell ? cell.authoredStyle ?? (cell.authoredStyleReference ? {} : inherited) : {}, themeStyle: cell?.themeStyle }
}

export function sheetModelCellViewAt(workbook: WorkbookModel, sheet: SpreadsheetSheet, row: number, col: number): ExcelCellView {
  const cell = sheet.cells[`${row}:${col}`]
  return toExcelCellView({ ...(cell ?? { id: `${row}:${col}`, row, col, value: null, formula: null, display: '', authoredStyle: {} }),
    style: resolveSheetCellStyle(sheet, row, col, cell, workbook) })
}

/** Record explicit view formatting before exposing the composed presentation. */
export function setSheetViewCellStyleProperties(sheet: ExcelSheetView, row: number, col: number, patch: SheetCellStylePatch): void {
  const key = cellKey(row, col), current = sheet.cells[key]
  const authored = mergeSheetCellStylePatch(current?.authoredStyle ?? (current?.authoredStyleReference ? {} : sheetViewCellStylePatch(current)), patch)
  sheet.cells[key] = { ...(current ?? { value: '', rawValue: null }), authoredStyle: authored,
    clearedStyleProperties: sheetStyleResetsAfterPatch(current?.clearedStyleProperties ?? undefined, patch) ?? null }
  sheet.cells[key] = sheetViewCellAt(sheet, row, col)
}

function cloneSheetTable(table: SheetTableModel): SheetTableModel {
  return cloneModel(table)
}

function cloneChartModel(chart: ChartModel): ChartModel {
  return cloneModel(chart)
}

function clonePivotTableModel(pivot: PivotTableModel): PivotTableModel {
  return {
    ...pivot,
    source: { ...pivot.source, range: { ...pivot.source.range } },
    anchor: { ...pivot.anchor },
    fields: pivot.fields.map((field) => ({
      ...field,
      selectedItems: field.selectedItems ? [...field.selectedItems] : undefined,
      valueFilter: field.valueFilter ? { ...field.valueFilter } : undefined,
      numberGroup: field.numberGroup ? { ...field.numberGroup } : undefined,
      manualGroups: field.manualGroups?.map((group) => ({ ...group, members: [...group.members] })),
    })),
    options: { ...pivot.options },
    outputRange: pivot.outputRange ? { ...pivot.outputRange } : undefined,
    generatedCellKeys: pivot.generatedCellKeys ? [...pivot.generatedCellKeys] : undefined,
    axisOutput: pivot.axisOutput ? cloneModel(pivot.axisOutput) : undefined,
    drillDownMap: pivot.drillDownMap ? Object.fromEntries(Object.entries(pivot.drillDownMap).map(([key, entry]) => [key, {
      ...entry,
      fieldFilters: { ...entry.fieldFilters },
      fieldMembers: entry.fieldMembers ? Object.fromEntries(Object.entries(entry.fieldMembers).map(([fieldId, members]) => [fieldId, [...members]])) : undefined,
    }])) : undefined,
  }
}

function cloneConditionalFormatRule(rule: SheetConditionalFormatRule): SheetConditionalFormatRule {
  return cloneModel(rule)
}
