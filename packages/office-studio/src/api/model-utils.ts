import { normalizeSheetFreeze, readSheetFreeze, setSheetFreeze } from '../domain/sheet-freeze.ts'
import {
  createBlankDocument,
  createBlankSheet,
  createBlankWorkbook,
  createCell,
  defaultCellStyle,
  DEFAULT_SHEET_ROW_COUNT,
  DEFAULT_SHEET_COLUMN_COUNT,
  type CellScalar,
  type CellStyle,
  type SheetCellStylePatch,
  type SheetTableModel,
  type DocumentModel,
  type SpreadsheetCell,
  type SpreadsheetSheet,
  type WorkbookModel,
} from '../domain/model'
import { cloneModel } from '../domain/serialization'
import { normalizeOfficeSignedPackageSource } from '../features/signatures/office-signature-source.ts'
import { importOfficeEmbedResource } from '../features/embedding/office-embed-model'
import { importOfficeOleResource } from '../features/attachments/office-ole-resource'
import { hydrateOfficeEmbedWorkbook } from '../features/embedding/office-embed-public'
import { normalizeWorkbookExternalLinks } from '../domain/sheet-external-links.ts'
import { normalizeWorkbookCalculationSettings } from '../domain/workbook-calculation.ts'
import { normalizeSheetZoomRatio } from '../domain/sheet-zoom.ts'
import { normalizeNativeEditableRanges } from '../domain/sheet-native-editable-ranges.ts'
import { normalizeNativeSheetProtection } from '../domain/sheet-native-protection.ts'
import { normalizeSheetCellNotes, SHEET_CELL_NOTE_LIMIT } from '../domain/sheet-cell-notes.ts'
import { assertWorkbookCellThreadBudget, normalizeNativeThreadPeople, normalizeSheetCellThreads } from '../domain/sheet-cell-threads.ts'
import { normalizeNativeWorkbookProtection } from '../domain/workbook-native-protection.ts'
import { normalizeNativeWorkbookViews } from '../domain/workbook-views.ts'
import { normalizeSheetMergedRanges, sheetMergedRangeExtent } from '../domain/sheet-merges.ts'
import { normalizeSheetPublicEmptyRows } from '../domain/sheet-sparse-storage.ts'
import { assertWorkbookSheetCustomMetadata, normalizeSheetCustomMetadataField, type SheetCustomMetadata } from '../features/sheet-workbench/sheet-custom-metadata.ts'
import { normalizeSheetTableMeta } from '../features/sheet-tables/sheet-table-meta.ts'
import { normalizeSheetWatermark } from '../features/sheet-watermark/sheet-watermark-model.ts'
import { normalizeSheetPrintSettings } from '../features/sheet-print/sheet-print-model.ts'
import { restoreLegacySheetPrintFit } from '../parser/workbookPrintSettings.ts'
import { sheetShapesFromInput, workbookShapesFromInput } from '../features/sheet-drawings/sheet-drawing-shape-input.ts'
import { importWorkbookSheetShapeResources } from '../features/sheet-shapes/sheet-shape-public-input.ts'
import { normalizeSheetTableTotalsRowSource, hydrateSheetTableTotalsStyleDependencies } from '../features/sheet-tables/sheet-table-totals-source.ts'
import { inferSheetCellValueType, isForcedSheetCellValueType, normalizeSheetCellValueType, parseSheetCellText, type SheetCellTypeInput } from '../domain/sheet-cell-value.ts'
import { normalizeDocument } from '../features/document/model/document-model.ts'
import { upgradeDocumentLegacyStoryBlocks } from '../parser/documentNormalizer'
import { documentSnapshotNeedsNativePreparation, DocumentSnapshotPreparationRequiredError } from '../features/document/services/document-snapshot-preparation'
import { setWorksheetProtectionRule } from '../features/sheet-protection/range-protection.ts'
import { formatSheetValue } from '../features/sheet-workbench/sheet-number-format.ts'
import { assertWorkbookConditionalFormatBudget } from '../features/conditional-formatting/conditional-format-workbook-budget.ts'
import { normalizeDocumentCustomXmlParts } from '../domain/document-custom-xml'
import { documentFromPublicInput } from './document-input'
import { documentShapeFieldsFromInput } from './document-shape-input.ts'
import { initializeWorkbookCellStyles, normalizeSheetStyleInput, restoreSheetCellStyleSnapshot, resolveSheetCellStyle, resolveSheetStyleSource, setSheetCellStyleProperties,
  type SheetStyleContext, type SheetStyleInput, type SheetStyleSheet } from '../features/sheet-workbench/sheet-style-inheritance.ts'
import { applySheetPublicAxisInput } from '../features/sheet-workbench/sheet-public-axis.ts'
import { normalizeLegacySortHint, normalizeWorksheetSortState } from '../parser/workbookSortState.ts'
import { normalizeWorkbookAutoFilter } from '../parser/workbookAutoFilter.ts'
import { normalizeLegacyQueryTables } from '../features/sheet-workbench/sheet-legacy-queries.ts'
import { normalizeWorkbookSparkline } from '../parser/workbookSparkline.ts'
import { importWorkbookSparklineResources } from '../features/sparkline/sparkline-resources.ts'
import { importWorkbookOutlineResources } from './workbook-outline-resources.ts'
import { initializeWorkbookDrawingStates } from '../features/sheet-drawings/sheet-drawing-model-lifecycle.ts'
import { normalizeSlicerCaches } from '../features/slicer/slicer-connections.ts'
import { importSlicerStyleResources } from '../features/slicer/slicer-style-resources.ts'
import { importSheetRangeThemeResources, normalizeWorkbookRangeThemes } from '../features/sheet-workbench/sheet-range-theme-model.ts'
import { applySheetPublicCellBody, importWorkbookSheetImageResources, normalizeWorkbookSheetImages, sheetBackgroundImageFromPublic,
  type UniverSheetImageBody, type UniverWorkbookData } from '../features/sheet-images/sheet-image-public.ts'
import type { UniverDocumentData } from './document-snapshot-types'

export type WorkbookInput = WorkbookModel | (Partial<WorkbookModel> & Record<string, unknown>) | UniverWorkbookData
export type DocumentInput = DocumentModel | (Partial<DocumentModel> & Record<string, unknown>) | UniverDocumentData

export type ApiCellData = {
  v?: CellScalar
  f?: string | null
  si?: string | null
  custom?: SheetCustomMetadata
  s?: SheetStyleInput
  t?: SheetCellTypeInput
  p?: UniverSheetImageBody | null
  /** Author types retained beside the fixed Univer v/f/s/t projection. */
  dataType?: SpreadsheetCell['dataType']
  cachedDataType?: SpreadsheetCell['cachedDataType']
}

export type ApiCellValue = CellScalar | ApiCellData

export function clone<T>(value: T): T {
  return cloneModel(value)
}

/** Rebuild the bounded, detached state for model and public-snapshot input. */
function restoreWorksheetDataToolState(sheet: SpreadsheetSheet, input: Partial<SpreadsheetSheet>): void {
  const sortInfo = normalizeWorksheetSortState(input.sortInfo), legacySortHint = normalizeLegacySortHint(input.legacySortHint)
  const queries = normalizeLegacyQueryTables(input.legacyQueryTables)
  if (sortInfo) sheet.sortInfo = sortInfo
  else delete sheet.sortInfo
  if (legacySortHint) sheet.legacySortHint = legacySortHint
  else delete sheet.legacySortHint
  if (queries.length) sheet.legacyQueryTables = queries
  else delete sheet.legacyQueryTables
  const lastRow = Math.max(sortInfo?.range.endRow ?? -1, sheet.autoFilter?.range.endRow ?? -1)
  const lastColumn = Math.max(sortInfo?.range.endCol ?? -1, sheet.autoFilter?.range.endCol ?? -1)
  sheet.rowCount = Math.max(sheet.rowCount ?? DEFAULT_SHEET_ROW_COUNT, lastRow + 1)
  sheet.columnCount = Math.max(sheet.columnCount ?? DEFAULT_SHEET_COLUMN_COUNT, lastColumn + 1)
}

export function ensureWorkbookId(model: WorkbookModel): WorkbookModel {
  const signature = model.nativeSignature === undefined ? undefined : normalizeOfficeSignedPackageSource(model.nativeSignature)
  assertWorkbookSheetCustomMetadata(model)
  assertWorkbookConditionalFormatBudget(model.sheets)
  // Validate before JSON cloning can erase undefined/holes/non-finite input.
  const tableMeta = model.tables?.map(table => table.meta === undefined ? undefined : normalizeSheetTableMeta(table.meta))
  const totalsSources = model.tables?.map(table => table.totalsRowSource === undefined ? undefined : normalizeSheetTableTotalsRowSource(table.totalsRowSource, table))
  const watermark = model.watermark === undefined ? undefined : normalizeSheetWatermark(model.watermark)
  const printSettings = model.printSettings === undefined ? undefined : normalizeSheetPrintSettings(model.printSettings)
  const shapes = workbookShapesFromInput(model.sheets)
  const merges = model.sheets.map(sheet => normalizeSheetMergedRanges(sheet.mergedRanges))
  const nativeEditableRanges = model.sheets.map(sheet => sheet.nativeEditableRanges === undefined ? undefined : normalizeNativeEditableRanges(sheet.nativeEditableRanges))
  const nativeProtection = model.sheets.map(sheet => sheet.nativeProtection === undefined ? undefined : normalizeNativeSheetProtection(sheet.nativeProtection))
  const cellNotes = model.sheets.map(sheet => sheet.cellNotes === undefined ? undefined : normalizeSheetCellNotes(sheet.cellNotes))
  const cellThreads = model.sheets.map(sheet => sheet.cellThreads === undefined ? undefined : normalizeSheetCellThreads(sheet.cellThreads))
  if (cellNotes.reduce((count, notes) => count + (notes?.length ?? 0), 0) > SHEET_CELL_NOTE_LIMIT) throw new RangeError('工作簿批注超过上限。')
  const workbookProtection = model.nativeProtection === undefined ? undefined : normalizeNativeWorkbookProtection(model.nativeProtection)
  const nativePeople = normalizeNativeThreadPeople(model.metadata?.nativeThreadPeople)
  const workbookViews = model.metadata?.nativeWorkbookViews === undefined ? undefined : normalizeNativeWorkbookViews(model.metadata.nativeWorkbookViews)
  const next = clone(model)
  if (signature !== undefined) next.nativeSignature = signature
  if (nativePeople.length) next.metadata = { ...next.metadata, nativeThreadPeople: nativePeople }
  else if (next.metadata) delete next.metadata.nativeThreadPeople
  if (workbookViews !== undefined) next.metadata = { ...next.metadata, nativeWorkbookViews: workbookViews }
  if (workbookProtection !== undefined) next.nativeProtection = workbookProtection
  if (watermark !== undefined) next.watermark = watermark
  next.tables?.forEach((table, index) => { const meta = tableMeta?.[index]; if (meta !== undefined) table.meta = meta })
  next.tables?.forEach((table, index) => { const source = totalsSources?.[index]; if (source !== undefined) table.totalsRowSource = source })
  next.id ??= randomId('workbook')
  next.sheets = next.sheets.length ? next.sheets : [createBlankSheet()]
  next.sheets.forEach((sheet, index) => {
    if (nativeProtection[index] !== undefined) sheet.nativeProtection = nativeProtection[index]
    if (nativeEditableRanges[index] !== undefined) sheet.nativeEditableRanges = nativeEditableRanges[index]
    if (cellNotes[index] !== undefined) sheet.cellNotes = cellNotes[index]
    if (cellThreads[index] !== undefined) sheet.cellThreads = cellThreads[index]
    if (shapes[index] !== undefined) sheet.shapes = shapes[index]
    sheet.id ||= randomId(`sheet-${index + 1}`)
    sheet.name ||= `Sheet${index + 1}`
    sheet.cells ||= {}
    sheet.rowCount ??= DEFAULT_SHEET_ROW_COUNT
    sheet.columnCount ??= DEFAULT_SHEET_COLUMN_COUNT
    sheet.mergedRanges = merges[index] ?? []
    const mergeExtent = sheetMergedRangeExtent(sheet.mergedRanges)
    sheet.rowCount = Math.max(sheet.rowCount, mergeExtent.rows)
    sheet.columnCount = Math.max(sheet.columnCount, mergeExtent.columns)
    for (const records of [sheet.cellNotes, sheet.cellThreads]) for (const { row, col } of records ?? []) {
      sheet.rowCount = Math.max(sheet.rowCount, row + 1); sheet.columnCount = Math.max(sheet.columnCount, col + 1)
    }
    restoreWorksheetDataToolState(sheet, model.sheets[index] ?? sheet)
    sheet.columnWidths ||= {}
    sheet.rowHeights ||= {}
    setSheetFreeze(sheet, readSheetFreeze(sheet))
    sheet.visible ??= true
    sheet.showGridlines ??= true
    sheet.rangeProtectionRules ??= []
    for (const cell of Object.values(sheet.cells)) {
      cell.style ??= defaultCellStyle()
      if (cell.sparkline !== undefined) cell.sparkline = normalizeWorkbookSparkline(cell.sparkline, cell.row, cell.col)
    }
    if (sheet.worksheetProtection) setWorksheetProtectionRule(sheet, sheet.worksheetProtection)
  })
  next.activeSheetId = next.sheets.some((sheet) => sheet.id === next.activeSheetId) ? next.activeSheetId : next.sheets[0]!.id
  if (printSettings !== undefined) next.printSettings = restoreLegacySheetPrintFit(printSettings, next.sheets)
  assertWorkbookCellThreadBudget(next.sheets, next.metadata?.nativeThreadPeople)
  if (model.externalLinks !== undefined) next.externalLinks = normalizeWorkbookExternalLinks(model.externalLinks)
  next.calculationMode ??= 'automatic'
  next.calculationSettings = normalizeWorkbookCalculationSettings(model.calculationSettings)
  next.pivotTables ??= []
  // Calculated report matrices are runtime results, never trusted input authors.
  for (const report of next.pivotTables) delete report.calculatedReport
  for (const chart of next.charts ?? []) if (chart.ownedPivot) delete chart.ownedPivot.calculatedReport
  const styles = importSlicerStyleResources(next)
  delete next.slicerStyles
  delete next.timelineStyles
  Object.assign(next, styles)
  normalizeSlicerCaches(next)
  normalizeWorkbookRangeThemes(next)
  hydrateSheetTableTotalsStyleDependencies(next)
  normalizeWorkbookSheetImages(next)
  initializeWorkbookDrawingStates(next)
  initializeWorkbookCellStyles(next)
  return next
}

export function ensureDocumentId(model: DocumentModel): DocumentModel {
  const signature = model.nativeSignature === undefined ? undefined : normalizeOfficeSignedPackageSource(model.nativeSignature)
  const shapeFields = documentShapeFieldsFromInput(model)
  const customXmlParts = model.customXmlParts === undefined ? undefined : normalizeDocumentCustomXmlParts(model.customXmlParts)
  const next = clone(model)
  if (signature !== undefined) next.nativeSignature = signature
  Object.assign(next, shapeFields)
  if (customXmlParts !== undefined) next.customXmlParts = customXmlParts
  next.id ??= randomId('document')
  return next
}

function inputRecord(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === 'object' && !Array.isArray(value)
}
function isInternalWorkbookInput(input: WorkbookInput): input is WorkbookModel {
  const value: unknown = input
  if (!inputRecord(value) || value.kind !== 'workbook' || typeof value.name !== 'string'
    || typeof value.activeSheetId !== 'string' || typeof value.date1904 !== 'boolean'
    || typeof value.modified !== 'boolean' || !Array.isArray(value.sheets)) return false
  return value.sheets.every((sheet: unknown) => inputRecord(sheet) && typeof sheet.id === 'string'
    && typeof sheet.name === 'string' && typeof sheet.visible === 'boolean'
    && typeof sheet.showGridlines === 'boolean' && typeof sheet.frozenRows === 'number'
    && typeof sheet.frozenCols === 'number' && Array.isArray(sheet.mergedRanges)
    && inputRecord(sheet.columnWidths) && inputRecord(sheet.rowHeights) && inputRecord(sheet.cells)
    && Object.values(sheet.cells).every(cell => inputRecord(cell) && typeof cell.id === 'string'
      && typeof cell.row === 'number' && typeof cell.col === 'number' && typeof cell.display === 'string'
      && (cell.formula === null || typeof cell.formula === 'string') && inputRecord(cell.style)
      && (cell.value === null || ['string', 'number', 'boolean'].includes(typeof cell.value))))
}

export function workbookFromInput(value: WorkbookInput = {}): WorkbookModel {
  // Public resources and internal model fields have different contracts. The
  // shallow boundary record preserves both without requiring model indexers.
  const input: Record<string, unknown> = { ...value }
  const resources = 'resources' in input ? input.resources : undefined
  if (isInternalWorkbookInput(value)) {
    const workbook = ensureWorkbookId(value)
    importWorkbookSparklineResources(workbook, resources)
    importWorkbookOutlineResources(workbook, resources)
    importOfficeEmbedResource(workbook, resources)
    importOfficeOleResource(workbook, resources)
    hydrateOfficeEmbedWorkbook(workbook, input.sheets)
    return workbook
  }
  assertWorkbookConditionalFormatBudget(input.sheets)
  const base = createBlankWorkbook()
  base.id = typeof input.id === 'string' ? input.id : randomId('workbook')
  base.name = typeof input.name === 'string' ? input.name : typeof input.title === 'string' ? input.title : base.name
  base.date1904 = input.date1904 === true
  base.calculationMode = input.calculationMode === 'manual' ? 'manual' : 'automatic'
  base.calculationSettings = normalizeWorkbookCalculationSettings(input.calculationSettings)
  if (input.watermark !== undefined) base.watermark = normalizeSheetWatermark(input.watermark)
  if (input.printSettings !== undefined) base.printSettings = normalizeSheetPrintSettings(input.printSettings)
  if (input.metadata) base.metadata = clone(input.metadata) as WorkbookModel['metadata']
  if (input.nativeSignature !== undefined) base.nativeSignature = normalizeOfficeSignedPackageSource(input.nativeSignature)
  if (inputRecord(input.metadata) && input.metadata.nativeWorkbookViews !== undefined) base.metadata = { ...base.metadata, nativeWorkbookViews: normalizeNativeWorkbookViews(input.metadata.nativeWorkbookViews) }
  if (input.externalLinks !== undefined) base.externalLinks = normalizeWorkbookExternalLinks(input.externalLinks)
  if (input.nativeProtection !== undefined) base.nativeProtection = normalizeNativeWorkbookProtection(input.nativeProtection)
  if (Array.isArray(input.tables)) {
    const meta = input.tables.map((table: unknown) => table && typeof table === 'object' && 'meta' in table && table.meta !== undefined
      ? normalizeSheetTableMeta(table.meta) : undefined)
    const sources = input.tables.map((table: unknown) => {
      if (!table || typeof table !== 'object' || !('totalsRowSource' in table) || table.totalsRowSource === undefined) return undefined
      // Full table inputs are normalized below; the footer boundary first
      // prevents JSON cloning from erasing invalid cell scalar/source values.
      return normalizeSheetTableTotalsRowSource(table.totalsRowSource, table as SheetTableModel)
    })
    base.tables = clone(input.tables) as WorkbookModel['tables']
    base.tables?.forEach((table, index) => { if (meta[index] !== undefined) table.meta = meta[index]; if (sources[index] !== undefined) table.totalsRowSource = sources[index] })
  }
  if (Array.isArray(input.charts)) base.charts = clone(input.charts) as WorkbookModel['charts']
  if (Array.isArray(input.pivotTables)) base.pivotTables = clone(input.pivotTables) as WorkbookModel['pivotTables']
  if (Array.isArray(input.pivotCaches)) base.pivotCaches = clone(input.pivotCaches) as WorkbookModel['pivotCaches']
  if (Array.isArray(input.slicers)) base.slicers = clone(input.slicers) as WorkbookModel['slicers']
  if (Array.isArray(input.slicerCaches)) base.slicerCaches = clone(input.slicerCaches) as WorkbookModel['slicerCaches']
  Object.assign(base, importSlicerStyleResources(input))
  if (input.defaultStyle !== undefined) base.defaultStyle = clone(input.defaultStyle) as WorkbookModel['defaultStyle']
  if (input.styles && typeof input.styles === 'object') base.styles = clone(input.styles) as WorkbookModel['styles']
  if (input.rangeThemes !== undefined) base.rangeThemes = clone(input.rangeThemes) as WorkbookModel['rangeThemes']
  if (input.nativeTableThemes !== undefined) base.nativeTableThemes = clone(input.nativeTableThemes) as WorkbookModel['nativeTableThemes']
  const sourceSheets = input.sheets
  if (Array.isArray(sourceSheets)) {
    base.sheets = sourceSheets.map((sheet) => normalizeSheet(sheet as Partial<SpreadsheetSheet> & Record<string, unknown>, base))
  } else if (sourceSheets && typeof sourceSheets === 'object') {
    const sheetMap = sourceSheets as Record<string, Record<string, unknown>>
    const order = Array.isArray(input.sheetOrder) ? input.sheetOrder.filter((id): id is string => typeof id === 'string') : Object.keys(sheetMap)
    base.sheets = order.map((id, index) => {
      const source = sheetMap[id] ?? {}
      const shapes = sheetShapesFromInput(source, id)
      const name = typeof source.name === 'string' ? source.name : `Sheet${index + 1}`
      return normalizeSheet({ ...source, id, name, ...(shapes === undefined ? {} : { shapes }) }, base)
    })
  }
  if (!base.sheets.length) base.sheets = [createBlankSheet()]
  base.activeSheetId = typeof input.activeSheetId === 'string' ? input.activeSheetId : base.sheets[0]!.id
  importSheetRangeThemeResources(base, resources)
  importWorkbookSheetImageResources(base, resources)
  importWorkbookSheetShapeResources(base, resources, { decodeDocument: snapshot => documentFromInput(snapshot) })
  importWorkbookSparklineResources(base, resources)
  importWorkbookOutlineResources(base, resources)
  importOfficeEmbedResource(base, resources)
  importOfficeOleResource(base, resources)
  hydrateOfficeEmbedWorkbook(base, input.sheets)
  return ensureWorkbookId(base)
}

export function documentFromInput(input: DocumentInput = {}): DocumentModel {
  if (documentSnapshotNeedsNativePreparation(input)) throw new DocumentSnapshotPreparationRequiredError()
  if (input.kind === 'document' && Array.isArray(input.blocks)) {
    const model = normalizeDocument(upgradeDocumentLegacyStoryBlocks(ensureDocumentId(input as DocumentModel)))
    const resources = 'resources' in input ? input.resources : undefined
    importOfficeEmbedResource(model, resources)
    importOfficeOleResource(model, resources)
    return model
  }
  const base = createBlankDocument()
  base.id = typeof input.id === 'string' ? input.id : randomId('document')
  base.name = typeof input.name === 'string' ? input.name : 'title' in input && typeof input.title === 'string' ? input.title : base.name
  return documentFromPublicInput({ ...input }, ensureDocumentId(base))
}

function normalizeSheet(input: Partial<SpreadsheetSheet> & Record<string, unknown>, context: SheetStyleContext): SpreadsheetSheet {
  const sheet = createBlankSheet(typeof input.name === 'string' ? input.name : 'Sheet1')
  assertWorkbookSheetCustomMetadata({ sheets: [{ ...sheet, metadata: input.metadata ?? {}, cells: input.cells ?? {} }] })
  sheet.id = typeof input.id === 'string' ? input.id : randomId('sheet')
  sheet.name = typeof input.name === 'string' ? input.name : sheet.name
  if (Array.isArray(input.conditionalFormats)) sheet.conditionalFormats = clone({ conditionalFormats: input.conditionalFormats }).conditionalFormats
  if (Array.isArray(input.dataValidations)) sheet.dataValidations = clone(input.dataValidations)
  if (Array.isArray(input.rangeProtectionRules)) sheet.rangeProtectionRules = clone(input.rangeProtectionRules)
  if (input.nativeEditableRanges !== undefined) sheet.nativeEditableRanges = normalizeNativeEditableRanges(input.nativeEditableRanges)
  if (input.nativeProtection !== undefined) sheet.nativeProtection = normalizeNativeSheetProtection(input.nativeProtection)
  if (input.cellNotes !== undefined) sheet.cellNotes = normalizeSheetCellNotes(input.cellNotes)
  if (input.cellThreads !== undefined) sheet.cellThreads = normalizeSheetCellThreads(input.cellThreads)
  if (input.worksheetProtection && typeof input.worksheetProtection === 'object') {
    setWorksheetProtectionRule(sheet, input.worksheetProtection)
  }
  sheet.rowCount = numberOrUndefined(input.rowCount) ?? DEFAULT_SHEET_ROW_COUNT
  sheet.columnCount = numberOrUndefined(input.columnCount) ?? DEFAULT_SHEET_COLUMN_COUNT
  sheet.mergedRanges = normalizeSheetMergedRanges(input.mergeData ?? input.mergedRanges)
  const mergeExtent = sheetMergedRangeExtent(sheet.mergedRanges)
  sheet.rowCount = Math.max(sheet.rowCount, mergeExtent.rows)
  sheet.columnCount = Math.max(sheet.columnCount, mergeExtent.columns)
  sheet.visible = input.visible !== false
  sheet.showGridlines = input.showGridlines !== false
  const zoom = typeof input.zoomRatio === 'number' && Number.isFinite(input.zoomRatio) ? input.zoomRatio : input.zoom
  if (typeof zoom === 'number' && Number.isFinite(zoom)) sheet.zoom = normalizeSheetZoomRatio(zoom)
  if (typeof input.gridlinesColor === 'string') sheet.gridlinesColor = input.gridlinesColor
  if (input.defaultStyle !== undefined) sheet.defaultStyle = normalizeSheetStyleInput(input.defaultStyle)
  if (input.metadata) sheet.metadata = clone(input.metadata)
  if (Object.hasOwn(input, 'custom')) {
    const custom = normalizeSheetCustomMetadataField(input)
    if (custom !== undefined) sheet.metadata = { ...sheet.metadata, publicCustomMetadata: custom }
    else if (sheet.metadata) delete sheet.metadata.publicCustomMetadata
  }
  const inputZoomToFit: unknown = input.zoomToFit
  if (inputZoomToFit === true || inputZoomToFit === 1) {
    sheet.zoomToFit = true
    if (typeof zoom === 'number' && Number.isFinite(zoom) && zoom > 0) sheet.zoom = zoom
  } else if (inputZoomToFit === false || inputZoomToFit === 0) sheet.zoomToFit = false
  if (Array.isArray(input.images)) sheet.images = clone(input.images)
  if (input.drawingState !== undefined) sheet.drawingState = clone(input.drawingState)
  const shapes = sheetShapesFromInput(input, sheet.id)
  if (shapes !== undefined) sheet.shapes = shapes
  if (input.backgroundImage !== undefined) sheet.backgroundImage = sheetBackgroundImageFromPublic(input.backgroundImage)
  applySheetPublicAxisInput(sheet, input)
  if (input.autoFilter !== undefined) sheet.autoFilter = normalizeWorkbookAutoFilter(input.autoFilter)
  restoreWorksheetDataToolState(sheet, input)
  if (input.rowStyleSpans) sheet.rowStyleSpans = clone(input.rowStyleSpans)
  if (input.columnStyleSpans) sheet.columnStyleSpans = clone(input.columnStyleSpans)
  if (input.rowStylePriority !== undefined) sheet.rowStylePriority = input.rowStylePriority
  if (input.rangeThemeRules !== undefined) sheet.rangeThemeRules = clone(input.rangeThemeRules)
  const freeze = inputRecord(input.freeze) ? input.freeze : undefined
  const rows = numberOrZero(input.frozenRows ?? freeze?.rows ?? freeze?.ySplit)
  const columns = numberOrZero(input.frozenCols ?? freeze?.columns ?? freeze?.xSplit)
  const firstRow = numberOrUndefined(input.frozenFirstRow ?? freeze?.firstRow)
    ?? (numberOrUndefined(freeze?.startRow) ?? rows) - rows
  const firstColumn = numberOrUndefined(input.frozenFirstColumn ?? freeze?.firstColumn)
    ?? (numberOrUndefined(freeze?.startColumn) ?? columns) - columns
  setSheetFreeze(sheet, normalizeSheetFreeze({ rows, columns, firstRow, firstColumn }, sheet.rowCount ?? DEFAULT_SHEET_ROW_COUNT, sheet.columnCount ?? DEFAULT_SHEET_COLUMN_COUNT))
  if (input.cells && typeof input.cells === 'object') sheet.cells = clone(input.cells as Record<string, SpreadsheetCell>)
  const cellData = input.cellData
  if (cellData && typeof cellData === 'object') {
    const emptyRows: number[] = []
    for (const [rowKey, columns] of Object.entries(cellData as Record<string, unknown>)) {
      if (!columns || typeof columns !== 'object' || Array.isArray(columns)) continue
      const row = Number(rowKey)
      if (!Number.isSafeInteger(row) || row < 0 || row >= 1_048_576) throw new RangeError('工作表存储行坐标无效。')
      sheet.rowCount = Math.max(sheet.rowCount, row + 1)
      if (!Object.keys(columns).length) emptyRows.push(row)
      for (const [columnKey, raw] of Object.entries(columns as Record<string, unknown>)) {
        const col = Number(columnKey)
        if (!Number.isSafeInteger(col) || col < 0 || col >= 16_384) throw new RangeError('工作表存储列坐标无效。')
        sheet.columnCount = Math.max(sheet.columnCount, col + 1)
        sheet.cells[`${row}:${col}`] = cellFromApi(row, col, raw, context, sheet)
      }
    }
    if (emptyRows.length) sheet.metadata = { ...sheet.metadata, publicCellDataEmptyRows: normalizeSheetPublicEmptyRows(emptyRows, sheet.rowCount) }
    else if (sheet.metadata) delete sheet.metadata.publicCellDataEmptyRows
  } else {
    const emptyRows = normalizeSheetPublicEmptyRows(sheet.metadata?.publicCellDataEmptyRows, sheet.rowCount)
    if (emptyRows.length) sheet.metadata = { ...sheet.metadata, publicCellDataEmptyRows: emptyRows }
  }
  return sheet
}

function applyApiCellStyle(cell: SpreadsheetCell, source: SheetStyleInput, context: SheetStyleContext, sheet: SheetStyleSheet): void {
  const style = normalizeSheetStyleInput(source)
  if (typeof style === 'string') {
    resolveSheetStyleSource(style, context)
    cell.authoredStyleReference = style; cell.authoredStyle = {}; delete cell.clearedStyleProperties
  } else if (style === null) {
    cell.authoredStyle = {}; delete cell.authoredStyleReference; delete cell.clearedStyleProperties
  } else setSheetCellStyleProperties(cell, style)
  cell.style = resolveSheetCellStyle(sheet, cell.row, cell.col, cell, context)
}

export function cellFromApi(row: number, col: number, raw: unknown, context: SheetStyleContext = {}, sheet: SheetStyleSheet = {}): SpreadsheetCell {
  const source = apiCellSource(raw)
  const scalar = apiCellScalar(source ? source.v : raw, source?.t)
  const cell = createCell(row, col, scalar)
  // Our public snapshots carry the model cell beside its v/f/s/t projection.
  // Preserve source metadata on import, including generated Pivot ownership;
  // otherwise a refreshed report can no longer retire its own previous cells.
  if (source && raw && typeof raw === 'object' && 'metadata' in raw
    && raw.metadata && typeof raw.metadata === 'object' && !Array.isArray(raw.metadata)) {
    normalizeSheetCustomMetadataField(raw.metadata as Record<string, unknown>, 'publicCustomMetadata')
    cell.metadata = clone(raw.metadata) as SpreadsheetCell['metadata']
  }
  if (source && Object.hasOwn(source, 'v') && source.v === null) cell.metadata = { ...cell.metadata, publicTableValueNull: true }
  if (source && source.v === undefined) cell.metadata = { ...cell.metadata, publicTableValueMissing: true }
  if (source?.si !== undefined && source.si !== null) cell.metadata = { ...cell.metadata, publicSharedFormulaId: source.si }
  if (source && Object.hasOwn(source, 'custom')) {
    const custom = normalizeSheetCustomMetadataField(source)
    if (custom !== undefined) cell.metadata = { ...cell.metadata, publicCustomMetadata: custom }
    else if (cell.metadata) delete cell.metadata.publicCustomMetadata
  }
  if (source?.f) {
    cell.formula = source.f
    cell.display = scalar === null ? source.f : String(scalar)
  }
  applyApiCellTypes(cell, source)
  if (source?.s !== undefined) applyApiCellStyle(cell, source.s, context, sheet)
  restoreSheetCellStyleSnapshot(cell, raw)
  cell.style = resolveSheetCellStyle(sheet, row, col, cell, context)
  if (source?.p !== undefined) applySheetPublicCellBody(cell, source.p)
  if (!cell.formula || cell.value !== null) cell.display = formatSheetValue(cell.value, cell.style.numberFormat) ?? cell.display
  return cell
}

export function mergeCellStyle(style: CellStyle, patch: SheetCellStylePatch): CellStyle {
  return {
    ...style,
    ...patch,
    font: { ...style.font, ...(patch.font ?? {}) },
  }
}

export function applyCellValue(cell: SpreadsheetCell | undefined, row: number, col: number, value: unknown,
  context: SheetStyleContext = {}, sheet: SheetStyleSheet = {}): SpreadsheetCell {
  const next = cell ? clone(cell) : createCell(row, col, null)
  const source = apiCellSource(value)
  if (source && Object.hasOwn(source, 'custom') && Object.keys(source).every(key => key === 'custom')) {
    const custom = normalizeSheetCustomMetadataField(source)
    next.metadata = { ...next.metadata }
    if (custom === undefined) delete next.metadata.publicCustomMetadata
    else next.metadata.publicCustomMetadata = custom
    return next
  }
  const scalar = apiCellScalar(source ? source.v : value, source?.t)
  next.formula = source ? source.f ?? null : typeof scalar === 'string' && scalar.startsWith('=') ? scalar : null
  next.value = next.formula && !source ? null : scalar
  next.display = next.formula && next.value === null ? next.formula : next.value === null ? '' : String(next.value)
  delete next.image
  delete next.richText
  if (next.metadata) {
    delete next.metadata.publicBody; delete next.metadata.sheetImagePublicDrawingId; delete next.metadata.publicTableValueNull; delete next.metadata.publicTableValueMissing
    delete next.metadata.publicSharedFormulaId
    delete next.metadata.officeCellBodySource; delete next.metadata.officeSheetCellImageProjection
    delete next.metadata.clipboardHtml; delete next.metadata.clipboardHtmlOriginal
    delete next.metadata.tableCalculatedColumn; delete next.metadata.nativeFormula; delete next.metadata.unresolvedNativeFormula
    delete next.metadata.formulaSpill; delete next.metadata.formulaSpillBlocked; delete next.metadata.formulaSpillOwner
    delete next.metadata.formulaPresentation
    delete next.metadata.formulaError; delete next.metadata.formulaHyperlink; delete next.metadata.formulaImage
    delete next.metadata.chartDependencyDateSource
  }
  if (source && Object.hasOwn(source, 'v') && source.v === null) next.metadata = { ...next.metadata, publicTableValueNull: true }
  if (source && source.v === undefined) next.metadata = { ...next.metadata, publicTableValueMissing: true }
  if (source?.si !== undefined && source.si !== null) next.metadata = { ...next.metadata, publicSharedFormulaId: source.si }
  if (source && Object.hasOwn(source, 'custom')) {
    const custom = normalizeSheetCustomMetadataField(source)
    next.metadata = { ...next.metadata }
    if (custom === undefined) delete next.metadata.publicCustomMetadata
    else next.metadata.publicCustomMetadata = custom
  }
  applyApiCellTypes(next, source)
  if (next.metadata && 'formulaError' in next.metadata) delete next.metadata.formulaError
  if (source?.s !== undefined) applyApiCellStyle(next, source.s, context, sheet)
  else next.style = resolveSheetCellStyle(sheet, row, col, next, context)
  next.styleMaterialized = true
  if (source?.p !== undefined) applySheetPublicCellBody(next, source.p)
  if (!next.formula || next.value !== null) next.display = formatSheetValue(next.value, next.style.numberFormat) ?? next.display
  return next
}

function apiCellSource(value: unknown): ApiCellData | undefined {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return undefined
  const source = value as ApiCellData
  if (Object.hasOwn(source, 'custom')) normalizeSheetCustomMetadataField(source)
  if (source.f !== undefined && source.f !== null && typeof source.f !== 'string') throw new TypeError('单元格公式必须是文本或空值。')
  if (source.si !== undefined && source.si !== null && typeof source.si !== 'string') throw new TypeError('共享公式 ID 必须是文本或空值。')
  if (source.t !== undefined && source.t !== null && typeof source.t !== 'string' && ![1, 2, 3, 4].includes(source.t)) {
    throw new TypeError('单元格数据类型无效。')
  }
  for (const type of [source.dataType, source.cachedDataType]) {
    if (type !== undefined && type !== null && typeof type !== 'string') throw new TypeError('单元格作者数据类型无效。')
  }
  return source
}

function apiCellScalar(value: unknown, type?: SheetCellTypeInput): CellScalar {
  if (value === null || value === undefined) return null
  if (typeof value !== 'string' && typeof value !== 'boolean' && (typeof value !== 'number' || !Number.isFinite(value))) {
    throw new TypeError('单元格值必须是文本、有限数值、布尔值或空值。')
  }
  const kind = normalizeSheetCellValueType(type)
  if (kind === 'text' || kind === 'error') return String(value)
  return typeof value === 'string' && (kind === 'number' || kind === 'boolean') ? parseSheetCellText(value, kind) : value
}

function applyApiCellTypes(cell: SpreadsheetCell, source: ApiCellData | undefined): void {
  const declared = normalizeSheetCellValueType(source?.t)
  const authorType = normalizeSheetCellValueType(cell.formula ? source?.cachedDataType : source?.dataType)
  // Univer has no numeric ERROR enum. Keep the explicit Office error type while
  // its public projection remains STRING; ordinary error-looking text stays text.
  if (authorType === 'error' && (typeof source?.v !== 'string' || isForcedSheetCellValueType(source?.t)
    || declared !== undefined && declared !== 'text' && declared !== 'error')) {
    throw new TypeError('单元格错误类型与公开值或类型不一致。')
  }
  const type = authorType === 'error' ? 'error' : declared === 'formula' ? undefined : declared ?? (typeof source?.t === 'string' ? source.t : undefined)
  cell.dataType = cell.formula ? 'formula' : isForcedSheetCellValueType(source?.t) ? 'force_string' : type ?? inferSheetCellValueType(cell.value)
  cell.cachedDataType = cell.formula ? cell.value === null && source?.cachedDataType === null ? null
    : type ?? (cell.value === null ? null : inferSheetCellValueType(cell.value)) : null
}

export function emptyCellStyle(): CellStyle {
  return defaultCellStyle()
}

function numberOrUndefined(value: unknown): number | undefined {
  return typeof value === 'number' && Number.isFinite(value) ? Math.max(0, Math.floor(value)) : undefined
}

function numberOrZero(value: unknown): number {
  return numberOrUndefined(value) ?? 0
}

export function randomId(prefix: string): string {
  const uuid = globalThis.crypto?.randomUUID?.()
  return `${prefix}-${uuid ?? `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`}`
}

