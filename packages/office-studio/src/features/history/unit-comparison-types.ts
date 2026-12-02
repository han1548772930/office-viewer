export type UnitComparisonType = 1 | 2
export const UnitComparisonFidelity = Object.freeze({ HISTORY: 'history', SNAPSHOT: 'snapshot' } as const)
export type UnitComparisonFidelity = typeof UnitComparisonFidelity[keyof typeof UnitComparisonFidelity]
export const UnitComparisonChangeKind = Object.freeze({ DELETE: 'delete', INSERT: 'insert', UPDATE: 'update' } as const)
export type UnitComparisonChangeKind = typeof UnitComparisonChangeKind[keyof typeof UnitComparisonChangeKind]
export const UnitComparisonDetailLevel = Object.freeze({ SUMMARY: 'summary', CHANGES: 'changes', FULL: 'full' } as const)
export type UnitComparisonDetailLevel = typeof UnitComparisonDetailLevel[keyof typeof UnitComparisonDetailLevel]
export const UnitComparisonSegmentKind = Object.freeze({ DELETE: 'delete', EQUAL: 'equal', INSERT: 'insert' } as const)
export type UnitComparisonSegmentKind = typeof UnitComparisonSegmentKind[keyof typeof UnitComparisonSegmentKind]
export const UnitComparisonValueType = Object.freeze({ ARRAY: 'array', BOOLEAN: 'boolean', COLOR: 'color', FORMULA: 'formula', GEOMETRY: 'geometry', NULL: 'null',
  NUMBER: 'number', OBJECT: 'object', POSITION: 'position', REFERENCE: 'reference', STYLE: 'style', TEXT: 'text', UNKNOWN: 'unknown' } as const)
export type UnitComparisonValueType = typeof UnitComparisonValueType[keyof typeof UnitComparisonValueType]
export const UnitComparisonEntityType = Object.freeze({ UNIT: 'unit', WORKBOOK: 'workbook', WORKSHEET: 'worksheet', CELL: 'cell', ROW_COLUMN: 'row-column',
  MOVE: 'move', CONDITION_FORMAT: 'condition-format', DATA_VALIDATION: 'data-validation', SPARKLINE: 'sparkline', TABLE: 'table', SHAPE: 'shape', CHART: 'chart', PIVOT: 'pivot',
  PARAGRAPH: 'paragraph', TEXT_STYLE: 'text-style', SECTION: 'section', BLOCK_RANGE: 'block-range', CUSTOM_RANGE: 'custom-range', TABLE_RANGE: 'table-range',
  CUSTOM_BLOCK: 'custom-block', COLUMN_GROUP: 'column-group', DRAWING: 'drawing', HEADER: 'header', FOOTER: 'footer', DOCUMENT_STYLE: 'document-style', DOCUMENT_SETTING: 'document-setting',
  CUSTOM_DECORATION: 'custom-decoration', DOC_HYPERLINK: 'doc-hyperlink', DOC_CALLOUT: 'doc-callout', DOC_QUOTE: 'doc-quote', DOC_CHART: 'doc-chart', DOC_CHART_DATA: 'doc-chart-data',
  DOC_CODE: 'doc-code', DOC_LATEX: 'doc-latex', DOC_SHAPE_RESOURCE: 'doc-shape-resource', DOC_TABLE_RESOURCE: 'doc-table-resource' } as const)
export type UnitComparisonEntityType = typeof UnitComparisonEntityType[keyof typeof UnitComparisonEntityType]
export const UnitComparisonReadiness = Object.freeze({ DEGRADED: 'degraded', READY: 'ready' } as const)
export type UnitComparisonReadiness = typeof UnitComparisonReadiness[keyof typeof UnitComparisonReadiness]
export const UnitComparisonDiagnosticCode = Object.freeze({ SHEET_SNAPSHOT_AXIS_IDENTITY_AMBIGUOUS: 'sheet-snapshot-axis-identity-ambiguous',
  SHEET_STRUCTURAL_HISTORY_FALLBACK: 'sheet-structural-history-partially-falls-back-to-snapshot-coordinates' } as const)
export type UnitComparisonDiagnosticCode = typeof UnitComparisonDiagnosticCode[keyof typeof UnitComparisonDiagnosticCode]
export interface IUnitComparisonTextSegment { readonly kind: UnitComparisonSegmentKind; readonly text: string }
export interface IUnitComparisonLeafChange {
  readonly path: readonly string[]; readonly sourcePath?: readonly string[]; readonly kind: UnitComparisonChangeKind; readonly valueType: UnitComparisonValueType
  readonly before?: unknown; readonly after?: unknown
  readonly segments?: { readonly left: readonly IUnitComparisonTextSegment[]; readonly right: readonly IUnitComparisonTextSegment[] }
}
export interface IUnitComparisonSheetRange { readonly startRow: number; readonly endRow: number; readonly startColumn: number; readonly endColumn: number }
export interface IUnitComparisonNavigationTarget {
  readonly kind: 'entity' | 'sheet-range' | 'sheet-axis'; readonly entityType: UnitComparisonEntityType
  readonly stableId: string; readonly comparisonStableId: string; readonly parentStableId?: string
  readonly range?: IUnitComparisonSheetRange; readonly ranges?: readonly IUnitComparisonSheetRange[]
  readonly axis?: 'column' | 'row'; readonly start?: number; readonly end?: number
}
export interface IUnitComparisonLocation {
  readonly path: readonly string[]; readonly stableId: string; readonly parentStableId?: string; readonly position?: number | null
  readonly target?: IUnitComparisonNavigationTarget
}
export interface IUnitComparisonScopeReference { readonly entityType: UnitComparisonEntityType; readonly stableId: string }
export interface IUnitComparisonItem {
  readonly id: string; readonly stableId: string; readonly parentStableId?: string; readonly scope?: IUnitComparisonScopeReference
  readonly kind: UnitComparisonChangeKind; readonly entityType: UnitComparisonEntityType; readonly path: readonly string[]
  readonly displayName?: string; readonly moved: boolean; readonly changes: readonly IUnitComparisonLeafChange[]
  readonly locations: { readonly left: IUnitComparisonLocation | null; readonly right: IUnitComparisonLocation | null }
  readonly values?: { readonly left?: unknown; readonly right?: unknown }
}
export interface IUnitComparisonQuery {
  readonly offset?: number; readonly limit?: number; readonly contextOffset?: number; readonly contextLimit?: number
  readonly kinds?: readonly UnitComparisonChangeKind[]; readonly entityTypes?: readonly UnitComparisonEntityType[]
  readonly parentStableId?: string; readonly scope?: IUnitComparisonScopeReference; readonly search?: string; readonly detail?: UnitComparisonDetailLevel
}
export interface IUnitComparisonInput {
  readonly comparisonId: string; readonly unitId: string; readonly unitName?: string; readonly type: UnitComparisonType; readonly fidelity: UnitComparisonFidelity
  readonly commonBaseRevision?: number; readonly stale?: boolean; readonly leftData: unknown; readonly rightData: unknown
  readonly leftChangesets?: readonly unknown[]; readonly rightChangesets?: readonly unknown[]; readonly query?: IUnitComparisonQuery
}
export interface IUnitComparisonScope extends IUnitComparisonScopeReference {
  readonly displayName: string; readonly kind: UnitComparisonChangeKind; readonly changeCount: number; readonly moved: boolean
  readonly locations: { readonly left: IUnitComparisonLocation | null; readonly right: IUnitComparisonLocation | null }
}
export interface IUnitComparisonAxisAlignment { readonly leftStart: number | null; readonly rightStart: number | null; readonly count: number }
export interface IUnitComparisonSheetContextItem {
  readonly sheetId: string; readonly name: string; readonly changeCount: number
  readonly rows: readonly IUnitComparisonAxisAlignment[]; readonly columns: readonly IUnitComparisonAxisAlignment[]
}
export interface IUnitComparisonParagraphAlignment {
  readonly segmentPath?: readonly string[]; readonly stableId: string; readonly leftPosition: number | null; readonly rightPosition: number | null
  readonly leftNativeStableId: string | null; readonly rightNativeStableId: string | null; readonly presence: 'left' | 'paired' | 'right'
}
export interface IUnitComparisonPage { readonly offset: number; readonly limit: number; readonly matched: number; readonly hasMore: boolean }
export type IUnitComparisonProductContext = { readonly type: 2; readonly sheets: readonly IUnitComparisonSheetContextItem[] }
  | { readonly type: 1; readonly paragraphAlignment: readonly IUnitComparisonParagraphAlignment[]; readonly paragraphAlignmentPage?: IUnitComparisonPage }
export interface IUnitComparisonSummary {
  readonly total: number; readonly insert: number; readonly delete: number; readonly update: number; readonly moved: number
  readonly byEntityType: Readonly<Partial<Record<UnitComparisonEntityType, number>>>
}
export interface IUnitComparisonResult {
  readonly schemaVersion: 1; readonly comparisonId: string; readonly unit: { readonly unitId: string; readonly type: UnitComparisonType; readonly name?: string }
  readonly fidelity: UnitComparisonFidelity; readonly commonBaseRevision?: number; readonly stale: boolean; readonly detail: UnitComparisonDetailLevel
  readonly summary: IUnitComparisonSummary; readonly coverage: { readonly supportedEntityTypes: readonly UnitComparisonEntityType[] }
  readonly scopes: readonly IUnitComparisonScope[]; readonly page: IUnitComparisonPage; readonly items: readonly IUnitComparisonItem[]
  readonly diagnostics: { readonly readiness: UnitComparisonReadiness; readonly unsupportedMutationIds: readonly string[]; readonly codes: readonly UnitComparisonDiagnosticCode[] }
  readonly productContext?: IUnitComparisonProductContext
}
