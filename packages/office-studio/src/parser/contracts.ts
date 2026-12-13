import type { DocumentCustomXmlPart, DocumentModel, FontStyle, ParserDiagnostic, SheetCellStylePatch, WorkbookModel } from '../domain/model.ts'
import type { WasmTaskControl, WasmTaskMetrics } from '../platform/wasm/task-protocol.ts'
import type { DocumentWatermarkImportPayload } from './documentWatermarks.ts'
import type { SheetPrintSettings } from '../domain/sheet-print.ts'
import type { WorkbookPrintImportPayload } from './workbookPrintSettings.ts'

export interface RawParserError {
  code: string
  message: string
  details?: string | null
}

export interface DocumentOfficeXmlPartDto {
  partName: string
  xml: string
}

export interface DocumentNumberingMediaDto {
  partName: string
  contentType: string
  dataBase64: string
}

export interface DocumentNumberingSourceDto extends DocumentOfficeXmlPartDto {
  relationshipsXml?: string | null
  resources?: DocumentNumberingMediaDto[]
}

export type DocumentOfficeSourceResourceDto =
  | { kind: 'xml'; partName: string; xml: string }
  | { kind: 'binary'; streamName: string; offset: number; dataHex: string }

export interface DocumentOfficeSourceOriginDto {
  format: 'doc' | 'odt'
  synthesized: boolean
  resources: DocumentOfficeSourceResourceDto[]
  /** Historical diagnostics do not replace the current Word default-style chain. */
  resourceErrors?: string[]
}

export interface DocumentOfficeSourceDto {
  version: 1
  styles?: DocumentOfficeXmlPartDto | null
  theme?: DocumentOfficeXmlPartDto | null
  numbering?: DocumentNumberingSourceDto | null
  resourceErrors?: string[]
  /** DOCX omits origin; non-OOXML resources never become Word styles implicitly. */
  origin?: DocumentOfficeSourceOriginDto
  /** DOC/ODT resources retained across DOCX export and reopening. */
  legacyOrigins?: DocumentOfficeSourceOriginDto[]
}

export interface RawParserPayloadData extends Record<string, unknown> {
  nativeThreadPeople?: import('../domain/sheet-cell-threads.ts').SheetCellThreadPerson[]
  nativeCellMetadata?: import('../features/formula/native-cell-metadata.ts').NativeCellMetadataCatalog
  calculationMode?: 'automatic' | 'manual'
  calculationSettings?: import('../domain/workbook-calculation.ts').IWorkbookCalculationSettings
  calculationSource?: { version: 1; xml: string }
  documentShapes?: import('../domain/document-shapes.ts').DocumentDrawingShapeDTO[]
  nativeEmbeddingAnchors?: Record<string, import('../domain/office-embedded-anchor').OfficeEmbeddedAnchor>
  documentDrawingState?: import('../domain/document-shapes.ts').DocumentDrawingState
  documentWatermark?: DocumentWatermarkImportPayload
  documentMailMergeConnection?: import('../features/document/model/document-mail-merge-connection').DocumentMailMergeConnection
  printSettings?: SheetPrintSettings | WorkbookPrintImportPayload
  defaultTabStopTwips?: number
  officeSource?: DocumentOfficeSourceDto | null
  customXmlParts?: DocumentCustomXmlPart[]
  nativeContentControls?: NativeDocumentContentControlDto[]
  /** Retained OPC source; field permission comes from the native graph projection on each control. */
  nativeOformSource?: { version: 1; package?: unknown; unavailable?: true }
  glossaryEntries?: { id: string; nativeIndex?: number; name: string; gallery?: string; category?: string; description?: string; blocks: unknown[] }[]
  glossaryNumberingDefinitions?: unknown
  nativeBookmarks?: NativeDocumentBookmarkDto[]
  nativeBookmarkSource?: { version: 1; unmapped: Record<string, unknown>[] }
  dormantStoryOwners?: DocumentDormantStoryOwnerDto[]
  nativeStoryOwnerSource?: { version: 1; unmapped: DocumentNativeStoryOwnerSourceDto[] }
  formulaCalendarSource?: FormulaCalendarSourceDto | null
  sectionLayout?: DocumentSectionLayoutDto[]
  defaultFont?: Partial<FontStyle>
  rangeThemes?: Record<string, unknown>
  rangeThemeOrder?: string[]
  nativeTableThemes?: Record<string, unknown>
}

export interface NativeDocumentBookmarkDto {
  id: string
  name: string
  partName: string
  story: string
  noteId?: number
  nativeId: string
  nativeName: string
  start: { blockId: string; offset: number; noteReferenceCount: number }
  end: { blockId: string; offset: number; noteReferenceCount: number }
  startXml: string
  endXml: string
  metadata?: Record<string, unknown>
}

export interface DocumentNativeStoryOwnerSourceDto {
  sectionId: string
  boundaryParagraphId?: string
  story: 'header' | 'footer' | 'firstPageHeader' | 'firstPageFooter' | 'evenPageHeader' | 'evenPageFooter'
  partName: string
  relationshipId: string
}

export interface DocumentDormantStoryOwnerDto {
  sectionIndex: number
  story: DocumentNativeStoryOwnerSourceDto['story']
  reference: { partName: string; referenceType?: string | null; storyText?: unknown; pageFields?: string[] }
  source: DocumentNativeStoryOwnerSourceDto
}

/** Native cell source, admitted against the real worksheet f element. */
export interface NativeCellFormulaDto {
  type: 'array'
  reference: string
  formula: string
  attributes: Record<string, string>
  cellMetadataIndex?: number
  dynamicArray?: { collapsed: boolean }
}

export const NATIVE_CELL_STYLE_PROPERTIES = ['font', 'fill', 'patternFill', 'border', 'numberFormat', 'horizontal', 'vertical', 'wrap',
  'rotation', 'rotationVertical', 'indent', 'shrinkToFit', 'protection'] as const
export interface NativeCellStyleDto {
  directStyleProperties?: Array<typeof NATIVE_CELL_STYLE_PROPERTIES[number]>
  authoredStyle?: SheetCellStylePatch
}

export interface DocumentSectionLayoutDto {
  marginHeader?: number | null
  marginFooter?: number | null
  startNodeIndex: number
  sectionPropertiesXml?: string | null
  geometry?: DocumentSectionGeometryDto | null
  headerSections?: unknown[]
  footerSections?: unknown[]
  noteProperties?: unknown
  suppressEndnotes?: boolean
}

export interface DocumentSectionGeometryDto {
  version: 1
  gridType?: 0 | 1 | 2 | 3
  gridCharSpace4096?: number
  gridLinePitchTwips?: number
  width?: number
  height?: number
  marginTop?: number
  marginRight?: number
  marginBottom?: number
  marginLeft?: number
  orientation?: 'portrait' | 'landscape'
  columnCount?: number
  columnGap?: number
  columnSeparator?: 'none' | 'line'
  columnProperties?: Array<{ width: number; paddingEnd: number }>
  columnSource?: { version: 1; xml: string }
  pageNumberStart?: number
  sectionStart?: 'nextPage' | 'continuous' | 'nextColumn' | 'evenPage' | 'oddPage'
  unsupportedFeatures?: string[]
}

/** This DTO contains only sources admitted against the native XLSX package. */
export interface FormulaCalendarSourceDto {
  version: 1
  date1904: boolean
  sheets: FormulaCalendarSheetSourceDto[]
  helpers: FormulaCalendarHelperDto[]
  tables: FormulaCalendarTableDto[]
}
export interface FormulaCalendarSheetSourceDto {
  name: string
  sheetId: string
  officeSheetId: number
  import?: Record<string, unknown>
  cells: FormulaCalendarCellSourceDto[]
}
export interface FormulaCalendarCellSourceDto {
  row: number
  col: number
  formula?: string
  projectedFormula?: string
  formulaSource?: { version: 1; formula: string; date1904: boolean; dateResult: boolean; aliasSheetId?: string } & Record<string, unknown>
  dateSource?: { value: number | string; date1904: boolean; targetValue?: number | string; targetDate1904?: boolean; targetFormula?: string | null } & Record<string, unknown>
  calculationSheet?: string
  calculationFormula?: string
}
export interface FormulaCalendarHelperDto {
  name: string
  sheetId: string
  officeSheetId: number
  date1904: boolean
  sourceSheetId?: string
  fingerprint: string
  reclaim?: boolean
}
export interface FormulaCalendarTableDto {
  name: string
  tableId: string
  officeTableId: number
  sheetId: string
  /** Older provenance parts omit columns; native IDs never depend on position. */
  columns?: FormulaCalendarTableColumnDto[]
}
export interface FormulaCalendarTableColumnDto {
  columnId: string
  officeColumnId: number
}

/** Native parser addresses precede stable domain table/row ID normalization. */
export interface NativeDocumentContentControlDto {
  id: string
  parentId?: string
  properties: Record<string, unknown>
  textRanges: Array<{ blockId: string; startOffset: number; endOffset: number; startNoteReferenceCount?: number; endNoteReferenceCount?: number }>
  hasObjectContent?: boolean
  objectContentCount?: number
  blockIds?: string[]
  tableRowRange?: { tableBlockId: string; rowIndexes: number[] }
  partName: string
  story: string
  noteId?: number
  sourceXml: string
}

export interface ParseEnvelope {
  /** Real OPC origin discovery; public-key verification runs separately. */
  nativeSignatures?: import('../features/signatures/office-signature-source.ts').OfficeNativeSignatureInfo
  schemaVersion: 1
  parserVersion: string
  format: string
  fileName: string
  size: number
  model: 'spreadsheet' | 'document'
  payload: { modelType: 'spreadsheet' | 'document'; data: RawParserPayloadData }
  diagnostics: {
    warnings: string[]
    errors: RawParserError[]
    stats: Record<string, unknown>
    capabilities: string[]
  }
}

interface ImportProvenance {
  format: string
  parserVersion: string
  fileName: string
  size: number
  diagnostics: ParserDiagnostic[]
  stats: Record<string, unknown>
  capabilities: string[]
  /** Task provenance stays outside the persistent Office model. */
  task?: { context: WasmTaskControl; metrics: WasmTaskMetrics }
}

export type ImportedOfficeModel = ImportProvenance & (
  { kind: 'workbook'; model: WorkbookModel } | { kind: 'document'; model: DocumentModel }
)

export type ParseStage = 'loading' | 'reading' | 'parsing' | 'normalizing' | 'ready'
export interface ParseProgress { stage: ParseStage; message: string }
export interface ParseRequest { type: 'parse'; context: WasmTaskControl; bytes: ArrayBuffer; fileName: string; moduleUrl: string }
export type ParseResponse =
  | { context: WasmTaskControl; type: 'progress'; progress: ParseProgress }
  | { context: WasmTaskControl; type: 'success'; result: ImportedOfficeModel; metrics: WasmTaskMetrics }
  | { context: WasmTaskControl; type: 'error'; error: RawParserError }
  | { type: 'protocol-error'; error: RawParserError }
