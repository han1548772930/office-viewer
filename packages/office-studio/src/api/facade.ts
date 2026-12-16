import { sheetCellBodyContent } from '../features/sheet-images/sheet-cell-body-content.ts'
import type { DocumentNoteObjectFocus, DocumentNoteTableFocus } from '../features/document/model/document-input-session.ts'
import type { DocumentImageObjectCommand } from '../features/document/commands/document-image-commands.ts'
import { readFormulaDefinedNames } from '../features/formula/formula-defined-names.ts'
import { FLIP_SHEET_DRAWINGS, RESET_SHEET_IMAGE_SIZE, SET_SHEET_DRAWING_PLACEMENT, type SheetDrawingPlacementInput } from './sheet-image-commands.ts'
import { FDefinedName, FDefinedNameBuilder, readableSheetNames } from './sheet-defined-name-facade.ts'
import { SHEET_DEFINED_NAME_COMMANDS, SHEET_NAME_WORKBOOK_SCOPE, type SheetDefinedName } from '../features/sheet-workbench/sheet-defined-names.ts'
import { SHEET_SPARKLINE_OPEN_PANEL, SHEET_SPARKLINE_OPEN_SELECTOR, sheetSparklineUiInput, type SheetSparklineUiInput, type SheetSparklineUiCommand } from './sheet-sparkline-ui-commands.ts'
import { documentRevisionTrackingOverride } from './document-revision-commands.ts'
import { bindDocumentComparisonStorageProvider, DOCUMENT_COMPARISON_COMMANDS, hasDocumentComparisonStorageProvider, withDocumentComparisonSource,
  type DocumentComparisonFileOptions, type DocumentComparisonMode, type DocumentComparisonResult, type DocumentComparisonSource,
  type DocumentComparisonStorageProvider } from './document-comparison-commands'
import { bindDocumentSpellingPanel, canReplaceDocumentSpellingIssue, captureDocumentSpellingContext, DOCUMENT_SPELLING_COMMANDS, suspendDocumentSpelling, watchDocumentSpelling, type DocumentSpellingCommandRequest } from './document-spelling-commands.ts'
import { EMPTY_DOCUMENT_SPELLING_PERSONAL_DICTIONARY, type DocumentSpellingPersonalDictionaryView, type DocumentSpellingPersonalEntry } from '../features/document/spelling/document-spelling-personal-dictionary'
import type { DocumentSpellingIssue, DocumentSpellingOptions, DocumentSpellingScope } from '../features/document/spelling/document-spelling-model'
import type { DocumentProofingLanguage } from '../features/document/spelling/document-proofing-language'
import { EMPTY_DOCUMENT_SPELLING_STATE, type DocumentSpellingState } from '../features/document/spelling/document-spelling-session'
import { SHEET_NATIVE_PROTECTION_COMMANDS, withSheetProtectionPassword } from './sheet-native-protection-commands.ts'
import type { NativeSheetProtection } from '../domain/sheet-native-protection.ts'
import type { SheetCellNote } from '../domain/sheet-cell-notes'
import { SHEET_CELL_NOTE_COMMANDS, type SheetCellNoteChange } from './sheet-cell-note-commands'
import { SHEET_CELL_THREAD_COMMANDS } from './sheet-cell-thread-commands'
import type { SheetCellThread } from '../domain/sheet-cell-threads'
import type { SheetCellThreadChange } from '../features/sheet-workbench/sheet-cell-thread-edit'
import { NATIVE_EDITABLE_RANGE_COMMANDS } from './native-editable-range-commands.ts'
import { SHEET_LEGACY_QUERY_COMMANDS, withLegacyQuerySignal, type SheetLegacyQueryRefreshInput } from './sheet-legacy-query-commands.ts'
import type { SheetLegacyQueryTarget } from '../features/sheet-workbench/sheet-legacy-queries.ts'
import { bindExternalWorkbookLinkRuntime, WORKBOOK_EXTERNAL_LINK_COMMANDS } from './sheet-external-link-commands.ts'
import { externalWorkbookLinkSummaries, type ExternalWorkbookLinkChange } from '../features/sheet-workbench/sheet-external-link-service.ts'
import { nativeFormulaHidden, nativeFormulaValueOnly } from '../features/sheet-protection/sheet-native-capabilities.ts'
import type { NativeEditableRangeChange } from '../features/sheet-protection/native-editable-range-update.ts'
import type { NativeSheetEditableRange } from '../domain/sheet-native-editable-ranges.ts'
import type { NativeWorkbookProtection } from '../domain/workbook-native-protection.ts'
import { WORKBOOK_NATIVE_PROTECTION_COMMANDS, WORKBOOK_WINDOW_COMMANDS, type WorkbookWindowsInput } from './workbook-native-protection-commands.ts'
import { WORKBOOK_REVISION_COMMANDS, type WorkbookRevisionInput } from './workbook-revision-commands.ts'
import type { WorkbookRevisionRow } from '../features/sheet-protection/workbook-revision-review.ts'
import type { NativeWorkbookWindow } from '../domain/workbook-views.ts'
import { workbookWindows } from '../features/sheet-protection/workbook-window-settings.ts'
import { SHEET_GOAL_SEEK_COMMAND, bindSheetGoalSeekRuntime } from './sheet-goal-seek-commands.ts'
import { SHEET_SOLVER_COMMAND, SHEET_SOLVER_SETTINGS_COMMAND, SHEET_SOLVER_RESET_COMMAND, bindSheetSolverRuntime } from './sheet-solver-commands.ts'
import { readSheetSolverSettings } from '../features/sheet-workbench/sheet-solver-persistence.ts'
import type { SolverOptions } from '../compute/solver-protocol.ts'
import type { SheetSolverRuntime, SheetSolverResult } from '../features/sheet-workbench/sheet-solver-service.ts'
import type { SheetGoalSeekRuntime, SheetGoalSeekResult } from '../features/sheet-workbench/sheet-goal-seek-service.ts'
import { slicerCommandContext } from './slicer-command-context.ts'
import type { Component } from 'vue'
import { FMenu, FSubmenu, type IFacadeMenuItem, type IFacadeSubmenuItem } from './menu-facade'
import { workbenchMenuRegistryFor, type WorkbenchMenuConfig, type WorkbenchUiPart } from '../platform/ribbon/workbench-menu-registry'
import type { RibbonVariant } from '../platform/ribbon/ribbon-schema'
import type { WorkbenchTheme } from '../platform/workbench-theme-model'
import { ChartStyleBuilder, ChartStyleFacade } from './chart-style.ts'
import type { IEchartTheme, ChartThemeRegistry } from '../features/charts/chart-theme-registry'
export type { IEchartTheme, IEchartThemeContent, IEchartThemeAxisConfig } from '../features/charts/chart-theme-registry'
import { officeConversionFor } from './office-conversion'
import { activePdfUnitId, hasPdfUnitId, pdfUnitsFor } from './pdf-facade.ts'
import { canOpenOfficeHistory, OFFICE_HISTORY_COMMANDS } from '../features/history/office-history-ui.ts'
import { pdfServerUnitsFor, type PdfConfirmedExportOptions, type PdfServerOpenOptions, type PdfServerOptions } from './pdf-server-facade.ts'
import type { FPdf, PdfAppendOptions, PdfCreateOptions, PdfExportOptions, PdfOpenOptions, PdfPermissionProvider, PdfSnapshot } from './pdf-facade.ts'
import { workbookToPublicSnapshot } from './workbook-snapshot'
import { CHART_SHEET_COMMANDS } from '../features/charts/chart-sheet-plan.ts'
import { INSERT_CHART_SHEET_COMMAND, type InsertChartSheetCommandInput } from './chart-sheet-commands.ts'
import { primaryChartForSheet, readChartSheet, SHEET_TYPES } from '../features/charts/chart-sheet-model.ts'
import { SHEET_STYLE_CATALOG_COMMANDS } from './sheet-style-catalog-commands.ts'
import { SHEET_TEXT_TO_COLUMNS_COMMAND, SHEET_TEXT_TO_COLUMNS_ASYNC_COMMAND, bindSheetTextToColumnsRuntime } from './sheet-text-to-columns-commands.ts'
import { SHEET_REMOVE_DUPLICATES_COMMAND, bindSheetRemoveDuplicatesRuntime } from './sheet-remove-duplicates-commands.ts'
import type { SheetRemoveDuplicatesOptions, SheetRemoveDuplicatesRuntime, SheetRemoveDuplicatesResult } from '../features/sheet-workbench/sheet-remove-duplicates.ts'
import { SheetSplitDelimiterType, type SheetTextToColumnsOptions } from '../features/sheet-workbench/sheet-text-to-columns.ts'
import type { SheetTextToColumnsAsyncOptions } from '../features/sheet-workbench/sheet-text-to-columns-async.ts'
import { SHEET_TEXT_IMPORT_COMMANDS, bindSheetTextImportRuntime, sheetTextImportCommandInput } from './sheet-text-import-commands.ts'
import { SHEET_XML_IMPORT_COMMANDS, bindSheetXmlImportRuntime, sheetXmlImportCommandInput, type SheetXmlImportRuntime } from './sheet-xml-import-commands.ts'
import { SHEET_XML_IMPORT_MAX_BYTES, type SheetXmlDateOrder, type SheetXmlImportResult } from '../features/sheet-workbench/sheet-xml-import.ts'
import { readSheetTextImportSource, type SheetTextImportPreview, type SheetTextImportResult } from '../features/sheet-workbench/sheet-text-import.ts'
import { createComputeDeadline } from '../compute/deadline.ts'
import { sheetDataQuery } from './sheet-data-query'
import { SHEET_CUSTOM_METADATA_COMMANDS } from './sheet-custom-metadata-commands'
import { sheetCustomMetadata, sheetAxisCustomMetadata, sheetCellCustomMetadata, sheetRangeCustomMetadata,
  type SheetCustomMetadata } from '../features/sheet-workbench/sheet-custom-metadata'
import { offsetSheetRange, sheetCellMergeData, sheetDataRegion, sheetMergedData, sheetRangeIsBlank, sheetStoredDataRange } from '../features/sheet-workbench/sheet-data-region'
import { planSheetCurrentCellSelection } from '../features/sheet-workbench/sheet-current-cell-selection'
import { currentDocumentParagraph, documentParagraphListState, documentParagraphOccurrence, findDocumentParagraphTextRanges,
  insertDocumentParagraph, removeDocumentParagraph, setDocumentParagraphTaskChecked,
  type DocumentParagraphFindOptions, type DocumentParagraphFindQuery, type DocumentParagraphTextRange, type DocumentPublicParagraphInfo } from './document-paragraph-actions'
import { deleteDocumentPublicRange, type DocumentPublicDeleteRange } from './document-public-delete'
import { FDocumentPermission, FDocumentObjectPermission } from './document-permission'
import { FDocumentSection, getDocumentSections, insertPublicDocumentSection, insertPublicDocumentColumnBreak, type DocumentInsertSectionBreakOptions } from './document-section-facade'
import { getPublicDocumentFlavor, getDocumentHeaderFooterOptions, setDocumentHeaderFooterOptions, ensureDocumentPageHeaderFooter,
  type DocumentHeaderFooterOptions } from './document-document-properties'
import { insertPublicDocumentHorizontalRule } from './document-horizontal-rule-api'
import { replacePublicDocumentText } from './document-public-text'
import { getDocumentEntityPermissionObjectId, getDocumentParagraphPermissionObjectId, getDocumentSectionPermissionObjectId } from './document-permission-objects'
import { generateSheetRangeHtml, generateSheetRangeHtmlAsync, pasteIntoActiveSheet } from './sheet-clipboard-api'
import { prepareOfficeUnitComparison } from '../features/history/unit-comparison'
import type { IUnitComparisonInput, IUnitComparisonQuery, IUnitComparisonResult } from '../features/history/unit-comparison-types'
import { UnitComparisonFidelity, UnitComparisonChangeKind, UnitComparisonDetailLevel, UnitComparisonSegmentKind,
  UnitComparisonValueType, UnitComparisonEntityType, UnitComparisonReadiness, UnitComparisonDiagnosticCode } from '../features/history/unit-comparison-types'
export * from '../features/history/unit-comparison-types'
export class FUnitComparison {
  private readonly prepared: ReturnType<typeof prepareOfficeUnitComparison>
  constructor(input: Omit<IUnitComparisonInput, 'query'>) { this.prepared = prepareOfficeUnitComparison(input) }
  query(query?: IUnitComparisonQuery): IUnitComparisonResult { return this.prepared.query(query) }
}
import { ExchangeFormat, ExchangeDocType, type IExchangeDocImportOption, type IExchangeOleExportOption,
  type ISnapshotBlockJson, type ISnapshotBlockJsonResponse } from './office-conversion-types'
export { ExchangeFormat, ExchangeDocType } from './office-conversion-types'
export type { IExchangeDocImportOption, IExchangeOleExportOption, ISnapshotBlockJson, ISnapshotBlockJsonResponse } from './office-conversion-types'
import { FEmbed, createOfficeEmbed, type OfficeCreateEmbedParams, type OfficeEmbedTarget, type FUnitFacade } from './office-embeds'
import { FEmbedHostSurface, UniverInstanceType, EmbedError, EmbedErrorCode, type FUnitRef } from '../domain/office-embed'
import { OFFICE_EMBED_COMMANDS, officeEmbedDescriptor } from '../features/embedding/office-embed-commands'
import { OFFICE_OLE_COMMANDS } from '../features/attachments/office-ole-commands'
import { readOfficeEmbedResource } from '../features/embedding/office-embed-model'
import { captureOfficeEmbedSnapshot, officeEmbedRuntimeFor, type OfficeLoadUnitOptions } from '../features/embedding/office-embed-runtime'
import { DEFAULT_SHEET_ROW_COUNT, DEFAULT_SHEET_COLUMN_COUNT } from '../domain/model'
import type { ApiRange } from './events'
import { getPivotGroupedFieldItems } from '../features/pivot/services/pivot-engine'
import { normalizeWorkbookCalculationSettings } from '../domain/workbook-calculation.ts'
import { DocumentChartBuilder, FDocumentChart, insertDocumentChart, getDocumentCharts, getDocumentChart, type DocumentChartInfo } from './document-charts.ts'
import { DOCUMENT_SEARCH_REPLACE_COMMAND, type DocumentSearchQuery, type DocumentSearchReplaceRequest, type DocumentSearchReplaceResult } from './document-search-commands.ts'
import { findDocumentContentMatches, type DocumentContentSearchMatch, type DocumentContentSearchOptions } from '../features/document/services/document-content-search.ts'
import { addDocumentBookmark, getDocumentBookmark, getDocumentBookmarks, goToDocumentBookmark, removeDocumentBookmark, updateDocumentBookmark,
  type DocumentBookmarkCreateOptions, type DocumentBookmarkReadOptions, type DocumentBookmarkUpdateOptions } from './document-bookmarks.ts'
import type { DocumentBookmark } from '../features/document/model/document-bookmark-anchors.ts'
import { bindDocumentHyperlinkEditor, type DocumentHyperlinkEditor } from './document-hyperlink-operations.ts'
export { ChartStyleBuilder, ChartStyleFacade } from './chart-style.ts'
export type { ChartStyleDraft, ChartStyleModel, ChartStylePatch } from './chart-style.ts'
import type { OfficeDirection } from '../i18n/regional-settings.ts'
import type { DocumentCharacterPreferencesStore } from '../features/document/stores/document-character-preferences-store'
import type { CellScalar, ChartModel, ChartSemanticOptions, ChartSource, ChartSourceOrientation, ChartType, CellRange, DocumentContentControl, DocumentContentControlType, DocumentCustomXmlPart, DocumentFootnoteSettings, DocumentEndnoteSettings, DocumentModel, DocumentParagraphStyle, PivotAggregation, PivotChartControls, PivotDateFilter, PivotDateGroupType, PivotDateGroupingMode, PivotFieldArea, PivotFieldFilter, PivotFieldModel, PivotLabelConditionFilter, PivotManualGroup, PivotNumberGroup, PivotRecordSelection, PivotShowDataAsInfo, PivotTableModel, PivotTableOptions, SlicerModel, SheetSlicerConnections, SlicerConnectionCandidate, SlicerTimelineRange, SpreadsheetCell, SpreadsheetSheet, SparklineSpec, SheetDataValidationRule, SheetConditionalFormatRule, SheetRangeProtectionDraft, SheetRangeProtectionRule, SheetFilterCriteria, SheetSortCriterion, SheetTableModel, WorkbookModel } from '../domain/model';
import { cloneModel } from '../domain/serialization'
import { SHEET_TABLE_FILTER_COMMANDS, requireSheetTable, refreshSheetTableFilter, sheetTableColumnIndex,
  type SheetTableFilterTarget, type SheetTableFilterButtonsInput } from '../features/sheet-tables/sheet-table-filter.ts'
import type { SheetTableCommandContext } from '../features/sheet-tables/sheet-table-create.ts'
import { SHEET_TABLE_SELECTION_COLUMN_COMMANDS } from '../features/sheet-tables/sheet-table-context-selection.ts'
import { SHEET_TABLE_COLUMN_COMMANDS, type SheetTableColumnCommandInput } from '../features/sheet-tables/sheet-table-columns.ts'
import { SHEET_TABLE_ROW_COMMANDS, type SheetTableRowCommandInput } from '../features/sheet-tables/sheet-table-rows.ts'
import { SHEET_TABLE_CALCULATED_COLUMN_COMMAND } from '../features/sheet-tables/sheet-table-calculated-columns.ts'
import { SHEET_TABLE_CONFIG_COMMAND, DELETE_SHEET_TABLE_COMMAND, type SheetTableConfigInput, type SheetTableConfigRange } from '../features/sheet-tables/sheet-table-config.ts'
import { SHEET_TABLE_THEME_COMMANDS } from '../features/sheet-tables/sheet-table-theme.ts'
import { SHEET_TABLE_CONVERT_COMMAND, bindSheetTableConvertOptions, type SheetTableConvertInput, type SheetTableConvertOptions } from '../features/sheet-tables/sheet-table-convert.ts'
import { SHEET_TABLE_COMMANDS } from '../features/sheet-tables/sheet-table-create.ts'
import { SHEET_TABLE_DESIGN_COMMAND, type SheetTableDesignInput, type SheetTableDesignColumnInput } from '../features/sheet-tables/sheet-table-design.ts'
import { TableColumnFilterTypeEnum, TableConditionTypeEnum, TableNumberCompareTypeEnum, TableStringCompareTypeEnum, TableDateCompareTypeEnum,
  isSheetTablePublicName, sheetTableInfo, type SheetTableInfoWithUnitId, type SheetTablePublicOptions, type SheetTablePublicFilter } from '../features/sheet-tables/sheet-table-public-api.ts'
import { parseSheetAddress } from '../features/sheet-workbench/sheet-workbench.ts'
import { readSheetFreeze, toSheetFreeze, type SheetFreezeView, type SheetFreeze } from '../domain/sheet-freeze.ts'
import { SET_SHEET_FREEZE_COMMAND } from './sheet-freeze-commands.ts'
import { SET_SHEET_GRIDLINES_COLOR_COMMAND, TOGGLE_SHEET_GRIDLINES_COMMAND } from './sheet-gridline-commands.ts'
import { SHEET_CROSSHAIR_OPERATIONS } from '../features/sheet-crosshair/crosshair-highlight.ts'
import { SHEET_ZOOM_COMMANDS } from '../domain/sheet-zoom.ts'
import { worksheetHiddenState, type WorksheetHiddenState } from '../features/sheet-workbench/sheet-worksheet-lifecycle.ts'
import { SHEET_PERMISSION_OPEN_PANEL, sheetPermissionPanelInput, type SheetPermissionPanelInput, bindSheetTabUiHost, sheetTabUiInput, type SheetTabUiCommandId, type SheetTabUiHostOptions, type SheetTabUiInput } from './sheet-tab-ui-commands.ts'
import { bindSheetPivotChartUiHost, sheetPivotChartUiInput, type SheetPivotChartUiCommandId,
  type SheetPivotChartUiHostOptions, type SheetPivotChartUiInput, type SheetPivotChartUiResult } from './sheet-pivot-chart-ui-commands.ts'
import { SHEET_SLICER_INSERT_DIALOG, captureSheetSlicerUiInput, sheetSlicerUiInput, type SheetSlicerUiInput } from './sheet-slicer-ui-commands.ts'
import { SHEET_PIVOT_TABLE_UI_COMMANDS, bindSheetPivotTableUiHost, sheetPivotTableUiInput, type SheetPivotTableUiCommandId,
  type SheetPivotTableUiHostOptions, type SheetPivotTableUiInput, type SheetPivotTableFilterUiRequest } from './sheet-pivot-table-ui-commands.ts'
import { SHEET_AUTO_FILL_COMMAND } from '../features/sheet-workbench/sheet-auto-fill.ts'
import { resolveSheetFillTarget } from '../features/sheet-workbench/sheet-fill-target.ts'
import { sheetFillApplyType } from '../features/sheet-workbench/sheet-fill-command.ts'
import type { SheetFillApplyType } from '../features/sheet-workbench/sheet-fill.ts'
import { normalizeDocumentCustomXmlParts } from '../domain/document-custom-xml'
import { SET_DOCUMENT_CUSTOM_XML_PARTS_COMMAND, type DocumentCustomXmlPartsWriteOptions } from './document-custom-xml-commands'
import { assertDocumentPermission, permissionTargetsForSelection } from '../features/document/permissions/document-permissions'
import '../features/charts/chart-options';
import { ChartAreaLineStyles, ChartInvalidValueTypes } from '../features/charts/chart-line-and-area';
import { chartTypeSelectOptions, resolveChartType } from '../features/charts/chart-catalog'
import '../features/charts/chart-type-conversion';
import '../features/charts/chart-gauge-api';
import '../features/charts/chart-candlestick-api';
import '../features/charts/chart-histogram-api';
import '../features/charts/chart-treemap-api';
import '../features/charts/chart-sunburst-api';
import '../features/charts/chart-chord-api';
import { ChartGaugeModes, ChartGaugePointerShapes } from '../features/charts/chart-gauge';
import { ChartRadarShapes } from '../features/charts/chart-radar';
import { ChartWordCloudShapes, ChartWordCloudShapeSources } from '../features/charts/chart-word-cloud';
import '../features/charts/chart-image-resources';
import { ChartRelationLayouts } from '../features/charts/chart-relation';
import '../features/charts/chart-waterfall';
import '../features/charts/chart-pareto';
import { ChartVisualMapTypes } from '../features/charts/chart-heatmap-api';
import { ChartAllSeriesStyleTargets, ChartAxisTargets, ChartAxisTitleAlignments, ChartAxisPointerTargets, ChartSeriesClearTargets } from '../features/charts/chart-cartesian-api';
import '../features/charts/chart-series-selector';
import '../features/charts/chart-plot-area';
import '../features/charts/chart-gradient';
import { describeChartConfiguration, type ChartDescription } from '../features/charts/chart-description';
import { chartDescriptionSourceContext } from './chart-description-host'
import type { ChartComputedStatistics } from '../features/charts/chart-derived'
import { assertChartReadPermission, prepareChartReadPermissionGuard, chartStatisticsSignature, type ChartStatisticsRequestContext } from '../features/charts/services/chart-statistics-service'
import { ComputeError } from '../compute/errors'
import { SHEET_DATA_VALIDATION_ASYNC_COMMANDS } from '../features/sheet-validation/validation-rule-command.ts'
import { inspectSheetValidationSelection, type SheetValidationSelection } from '../features/sheet-validation/validation-selection.ts'
import type { SheetDataValidationAsyncOptions } from '../features/sheet-validation/validation-checkbox-rule-cells-async.ts'
import { CONTENT_HISTORY_COMMANDS, ContentHistoryCanceledError, type ContentHistoryDirection } from './content-history-commands.ts'
import {
  getCommonDocumentTextStyle,
  getDocumentParagraphStyle,
  getDocumentTextStyleRuns,
  documentBodyText,
  saveDocumentSnapshot,
  setDocumentTextStyle,
  type DocumentParagraphIdentity,
  type DocumentParagraphInfo,
  type DocumentTextStyle,
  type DocumentTextStylePatch,
  type DocumentTextStyleRun,
} from '../features/document/services/document-facade'
import {
  contentControlRange,
  contentControlText,
  getDocumentContentControl,
  getDocumentContentControls,
  type ContentControlInput,
  type ContentControlPatch,
} from '../features/document/services/content-controls'
import type { OfficeStudio } from './office-studio'
import type { DocumentSnapshotPreparationOptions } from '../features/document/services/document-snapshot-preparation'
import { COMMIT_SHEET_CELL_INPUT_COMMAND, type SheetCellInputCommandResult,
  type SheetCellInputOptions } from '../features/sheet-workbench/sheet-cell-input-command.ts'
import { SHEET_AXIS_DIMENSION_COMMANDS } from '../features/sheet-workbench/sheet-axis-dimensions.ts'
import { SHEET_CELL_SHIFT_COMMANDS, SheetCellShiftDimensions, type SheetCellShiftDimension } from '../features/sheet-workbench/sheet-cell-shift-command.ts'
import type { SheetAxisStructureCommandInput } from '../features/sheet-workbench/sheet-axis-structure-command.ts'
import { SHEET_AXIS_VISIBILITY_COMMANDS } from '../features/sheet-workbench/sheet-axis-visibility.ts'
import { SET_SHEET_CONDITIONAL_FORMATS_COMMAND } from '../features/conditional-formatting/conditional-format-command.ts'
import { sheetRowHeight, sheetColumnWidth, sheetRowIsAutoHeight } from '../domain/sheet-axis.ts'
import type { DocumentCommand } from '../features/document/commands/document-commands.ts'
import type { DocumentFontSizeDirection } from '../features/document/model/document-font-size.ts'
import type { DocumentParagraphSpacingPosition } from '../features/document/model/document-paragraph-spacing.ts'
import { textTargets, type DocumentSelection, type RunPatch } from '../features/document/model/document-model.ts'
import type { DocumentStoryFieldRefreshRequest } from '../features/document/services/document-story-fields.ts'
import type { DocumentStoryRange } from '../features/document/model/document-story.ts'
import type { DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import { FDocumentTable, getDocumentTables, findDocumentTables, getDocumentTableAtSelection, insertDocumentTable,
  DocsTableSelectionKinds, DocsTableRowInsertPositions, DocsTableColumnInsertPositions, DocsTableSortDirections,
  DocsTableColumnTypes, DocsTableRowHeightRules, DocsTableBorderPresets,
  type DocumentTableFindQuery } from './document-tables.ts'
import type { DocumentNoteTableCommand, DocumentTableInsertOptions } from '../features/document/commands/table-command-types.ts'
import { assertDocumentTableRequestData } from './document-table-command-host.ts'
import { documentShapePermissionTargets } from '../features/document/shapes/document-shape-permissions.ts'
import { insertWorksheetShape, getWorksheetShape, getWorksheetShapes, type SheetShapePublicCreateInput,
  type FSheetShape, type FConnectorShape } from './sheet-shapes.ts'
import { FDocumentQuote, FDocumentCallout, FDocumentCode, documentStructuredSelection, documentStructuredBlocks, findDocumentStructuredBlocks, documentStructuredBlockAt,
  insertDocumentQuote, insertDocumentCallout, insertDocumentCode, type DocumentStructuredFindQuery,
  type DocumentQuoteInsertOptions, type DocumentCalloutInsertOptions, type DocumentCodeInsertOptions } from './document-structured-blocks'
import { FDocumentColumnGroup, insertDocumentColumnGroup, insertDocumentColumnGroupFromMenu, type DocumentColumnMenuInsertOptions, type DocumentColumnFindQuery, type DocumentColumnInsertOptions } from './document-columns'
import { FDocumentLatex, documentLatexFormulaTargets, documentLatexRangeAt, findDocumentLatexFormulas, insertDocumentLatexAtRange,
  insertDocumentLatexAtSelection, type DocumentLatexCreateOptions, type DocumentLatexInsertOptions, type DocumentLatexFindQuery } from './document-latex'
import { resolveDocumentSegmentHost } from './document-segments'
import { registerDocumentLatexTemplateEditor, type DocumentLatexTemplateEditorHandle } from './document-latex-template-editors'
import { registerDocumentLatexPopupEditor, type DocumentLatexPopupEditor, type DocumentLatexPopupEditorHandle } from './document-latex-popup-editors'
import { registerDocumentHeaderFooterEditor, type DocumentHeaderFooterEditor, type DocumentHeaderFooterEditorHandle } from './document-header-footer-editors'
import { bindWorkbookCommandGuard, workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards'
import { DOCUMENT_LATEX_POPUP_OPERATIONS, type DocumentLatexPopupOperationRequest } from '../features/document/controllers/document-latex-popup'
import { DOCUMENT_LATEX_TEMPLATE_OPERATION } from '../features/document/latex/latex-templates'
import { documentBlockHostId, sameDocumentBlockHost } from '../features/document/model/document-block-host'
import { parseSheetA1Range, splitSheetA1Reference } from '../features/sheet-workbench/sheet-a1-reference.ts'
import type { DocumentEditorCommandResult } from './document-editor-commands.ts'
import type { DocumentClipboardCommand } from './document-paste-command'
import { DocumentNoteCommandRejectedError, type DocumentNoteCommandResult } from './document-note-commands'
import { assertDocumentPublicRange, documentPublicBodyIndex, documentPublicOffsetAtFlat, documentPublicParagraphs, documentPublicRangeToFlat,
  documentSelectionAtPublicBodyRange, type DocumentPublicBodyIndex } from './document-public-body'
import type { UniverDocumentBody, UniverDocumentBodyData } from './document-body-types'
import type { UniverDocumentData } from './document-snapshot-types'
import { documentToPublicSnapshot } from './document-output'
import { assertDocumentSnapshotViewPermission } from './document-snapshot-permissions'
import { bindDocumentTocLayout, type DocumentTocLayoutProvider, type DocumentTocLayoutHandle } from './document-toc-layout'
import { bindDocumentTocDialogEditor, DOCUMENT_TOC_DIALOG_OPERATION, type DocumentTocDialogEditor, type DocumentTocDialogEditorHandle } from './document-toc-dialog-editors'
import { SET_DOCUMENT_HEADING_COLLAPSED_COMMAND } from './document-heading-commands'
import { commonPublicDocumentExplicitTextStyle, isLocalDocumentTextStyle, publicDocumentExplicitTextStyleRuns,
  setPublicDocumentTextStyle, validatePublicDocumentTextStyle, type UniverDocumentTextStyle, type UniverDocumentTextStyleRun,
  type UniverDocumentTextRangeDescription } from './document-text-style'
import type { DocumentNoteKind, DocumentNoteMutationRequest } from '../features/document/notes/document-note-types'
import { DOCUMENT_PARAGRAPH_STYLE_COMMAND, type UniverDocumentParagraphStyle } from './document-paragraph-style'
import type { DocumentParagraphStylePatch } from '../features/document/services/document-settings'
import { getDocumentNotesInReferenceOrder } from '../features/document/notes/document-note-references'
import { getDocumentNoteSettings } from '../features/document/notes/document-note-settings'
import { documentNotePermissionTargets } from '../features/document/permissions/document-note-permissions'
import { applyDocumentBlockHostModel, documentModelForBlockHost } from '../features/document/services/document-block-host'
import { documentNoteInputFromPublic, documentNoteSettingsFromPublic, documentNoteSettingsToPublic, documentNoteToPublic,
  type DocumentNoteContentInput, type DocumentNoteInfo, type DocumentNoteSettingsInput, type PublicDocumentFootnoteSettings,
  type PublicDocumentEndnoteSettings } from './document-note-body'
export type { DocumentNoteInfo, DocumentNoteContentInput, PublicDocumentNoteInput, PublicDocumentNoteDecoration,
  PublicDocumentFootnoteSettings, PublicDocumentEndnoteSettings } from './document-note-body'
import { FEventName, type ApiEventMap, type Disposable } from './events'
import { applyCellValue, randomId, type ApiCellValue, type DocumentInput, type WorkbookInput } from './model-utils'
import { SHEET_IMAGE_COMMANDS } from '../features/sheet-images/sheet-image-commands.ts'
import { sheetBackgroundImageFromPublic, sheetBackgroundImageToPublic, sheetCellDataWithPublicImage,
  SheetImageSourceTypes, type SheetImageSourceType, type UniverWorksheetBackgroundImage, type UniverWorkbookData, type UniverSheetCellData,
  type UniverSheetImageDrawing } from '../features/sheet-images/sheet-image-public.ts'
import { sheetImageSaveConfig, type SaveCellImagesOptions } from '../features/sheet-images/sheet-image-save.ts'
import type { SheetImageInputPreparationOptions } from '../features/sheet-images/sheet-image-input-preparation.ts'
import { FOverGridImage, FOverGridImageBuilder, canViewSheetImage, insertWorksheetImage, preparedSheetImages, type SheetImageAsyncOptions } from './sheet-images.ts'
import { SheetDrawingAnchorTypes, type SheetFloatingImage } from '../domain/sheet-images.ts'
import { SHEET_IMAGE_CROP_TYPES } from '../features/sheet-images/sheet-image-crop.ts'
import { SHEET_IMAGE_ALIGN_TYPES, SHEET_IMAGE_ALIGN_OPERATIONS, type SheetImageAlignType } from '../features/sheet-images/sheet-image-selection.ts'
import { FDocumentImage, insertDocumentImage, getDocumentImage, getDocumentImages, alignDocumentImages, transformDocumentImages,
  arrangeDocumentImages, removeDocumentImages, type DocumentImageInsertOptions } from './document-images'
import { insertDocumentShape, getDocumentShape, getDocumentShapes,
  type DocumentShapePublicCreateInput, type FDocumentShape, type FDocumentConnectorShape } from './document-shapes'
import { bindDocumentShapeEditor, type DocumentShapeUiRequest } from './document-shape-editors'
import { bindDocumentContentControlEditor, type DocumentContentControlUiRequest } from './document-content-control-ribbon-commands.ts'
import { bindDocumentTableEditor, documentTableUiInput, type DocumentTableUiRequest, type DocumentTableUiCommandId,
  type DocumentTableUiInput } from './document-table-ui-commands.ts'
import { getActiveDocumentListSelection, bindDocumentWorkbenchUiEditor, documentWorkbenchUiInput, DOCUMENT_WORKBENCH_UI_COMMANDS,
  type DocumentWorkbenchUiCommandId, type DocumentWorkbenchUiEditor, type DocumentWorkbenchUiInput } from './document-workbench-ui-commands.ts'
import { bindDocumentChartUiEditor, documentChartUiInput, type DocumentChartUiCommandId,
  type DocumentChartUiEditor, type DocumentChartUiInput } from './document-chart-ui-commands.ts'
import { DEFAULT_PDF_TABLE_THEME_PRESETS, type PdfTableThemePreset } from '../features/pdf/pdf-table-theme.ts'
import { DOCUMENT_IMAGE_ALIGN_TYPES, type DocumentImageAlign, type DocumentImageBatchTransform } from '../features/document/images/document-image-batch'
import type { DocumentImageGeometryReadOptions } from './document-image-layout'
import type { DocumentImageArrange } from '../features/document/images/document-image-model'
import { SHEET_DRAWING_ALIGN_TYPES, type SheetDrawingAlignType, type SheetDrawingRef, type SheetDrawingAffineGeometry, type SheetDrawingMatrix, type SheetDrawingMoveDirection } from '../domain/sheet-drawings.ts'
import { SHEET_DRAWING_GROUP_COMMAND_IDS, drawingPaintOrder, planDrawingArrange, type SheetDrawingArrangeType } from '../features/drawing-groups/index.ts'
import { createSheetDrawingScene } from '../features/sheet-drawings/sheet-drawing-host.ts'
import { registerDocumentImageEditor, type DocumentImageEditor, type DocumentImageEditorHandle } from './document-image-editors'
import { createSparklineGroupPatches, readSparklineGroups, type SparklineGroupInfo, type SparklineGroupRequest, type SparklineMutationRequest } from '../features/sparkline/sparkline-model.ts'
import { SET_SPARKLINES_COMMAND, SET_SPARKLINES_ASYNC_COMMAND, assertSparklineReadPermission, type SparklineMutationContext } from '../features/sparkline/sparkline-command.ts'
import type { SparklineAsyncMutationContext } from './sparkline-async-commands.ts'
import { createSparklineGroupId } from '../features/sparkline/sparkline-model.ts'
import { SparklineTypeEnum, SparklineThemeTypeEnum, SparklineExtremumTypeEnum, SpacialShowAsEnum, sparklineTypeFromPublic, type ISparklineGroup } from '../features/sparkline/sparkline-api-types.ts'
import { FSparkline, FSparklineGroup, sparklineApiRangeReference, sparklineGroupToPublic } from './sparklines.ts'
import { sparklineCellAddress } from '../features/sparkline/sparkline-reference.ts'
import { getSheetDimensionOutlines, sheetOutlinePublicAddRange, sheetOutlineScope } from '../features/sheet-outline/sheet-outline-resources.ts'
import { DimensionOutlineAxis, isIgnoredOutlineAddError, type IDimensionOutline } from '../features/sheet-outline/sheet-outline-types.ts'
import { sheetHyperlinkTargetIncludesSelection, parseSheetHyperlinkTarget, sheetDefinedNameHyperlink, readSheetHyperlinkTooltip, SET_SHEET_HYPERLINK_COMMAND, REMOVE_SHEET_HYPERLINK_COMMAND, type SheetHyperlinkDraft, type SheetPictureLinkSelection } from '../features/sheet-workbench/sheet-hyperlink.ts'
import { sheetNameDestinations } from '../features/sheet-workbench/sheet-name-destinations.ts'
import { SHEET_SET_PROTECTION_COMMAND, type SheetProtectionRule } from '../features/sheet-protection/sheet-protection-replacement.ts'
import { formatProtectionRange } from '../features/sheet-protection/range-protection.ts'
import { sheetRichTextHyperlinks, type SheetHyperlinkSpan, type SheetRichTextHyperlink } from '../features/sheet-workbench/sheet-cell-rich-text-hyperlinks.ts'
import { SHEET_NUMBER_FORMAT_COMMANDS, type SheetNumberFormatCellInput } from '../features/sheet-workbench/sheet-number-format-command.ts'
import { SHEET_TEXT_TO_NUMBER_COMMAND } from '../features/sheet-workbench/sheet-text-to-number-command.ts'
import { yieldFormulaHost } from '../compute/formula-workbook-codec.ts'
import { SHEET_FONT_FORMAT_COMMANDS } from '../features/sheet-workbench/sheet-font-format-command.ts'
import { SHEET_DEFAULT_STYLE_COMMANDS } from './sheet-default-style-commands.ts'
import { SHEET_RANGE_THEME_COMMANDS } from './sheet-range-theme-commands.ts'
import { RangeThemeStyle, sheetRangeThemeToJson, type SheetRangeThemeStyleJson } from '../features/sheet-workbench/sheet-range-theme-style.ts'
import { SHEET_BUILTIN_RANGE_THEME_NAMES } from '../features/sheet-workbench/sheet-range-theme-presets.ts'
import { sheetRangeThemeByName, sheetUsedRangeThemeRule } from '../features/sheet-workbench/sheet-range-theme-resolver.ts'
import { resolveSheetCellStyle, resolveSheetStyleSource, sheetAxisStyleSource, sheetCellDirectStyle, type SheetStyleInput } from '../features/sheet-workbench/sheet-style-inheritance.ts'
import type { CellStyle, SheetStyleSource } from '../domain/model.ts'
import { sheetStyleDataWithPublicFields, type SheetApiStyleData } from '../features/sheet-workbench/sheet-public-style.ts'
import { FORMAT_SHEET_CELL_RICH_TEXT_COMMAND, type SheetCellInlineStylePatch } from '../features/sheet-workbench/sheet-cell-inline-format-command.ts'
import { SHEET_BORDER_FORMAT_COMMANDS } from '../features/sheet-workbench/sheet-border-format-command.ts'
import { SheetBorderTypes, SheetBorderStyleTypes, type SheetBorderType, type SheetBorderPreset, type SheetBorderStyleType, type SheetBorderLineStyle } from '../features/sheet-workbench/sheet-cell-border.ts'
import { SHEET_LAYOUT_FORMAT_COMMANDS, sheetCellTextRotation, sheetCellWrapStrategy, type SheetTextRotation, type SheetWrapStrategy } from '../features/sheet-workbench/sheet-layout-format-command.ts'
import { SHEET_MERGE_COMMANDS, type SheetMergeMode, type SheetMergeOptions } from '../features/sheet-workbench/sheet-merge-command.ts'
import { SHEET_CLEAR_COMMANDS, type SheetClearOptions } from '../features/sheet-workbench/sheet-clear-command.ts'
import { expandSheetMergedCommandRange, sheetRangesEqual, sheetRangesIntersect } from '../features/sheet-workbench/sheet-range-command.ts'
import { normalizeSheetSelection, type SheetSelectionOptions } from '../features/sheet-workbench/sheet-selection.ts'
import { nextSheetSelectionCell, SheetSelectionDirections, type SheetSelectionDirection } from '../features/sheet-workbench/sheet-selection-navigation.ts'
import { formatSheetValue } from '../features/sheet-workbench/sheet-number-format.ts'

export type {
  DocumentBodySegment,
  DocumentBodySnapshot,
  DocumentParagraphIdentity,
  DocumentParagraphInfo,
  DocumentParagraphQuery,
  DocumentTextRange,
  DocumentTextStyle,
  DocumentTextStylePatch,
  DocumentTextStyleRun,
} from '../features/document/services/document-facade'
import {
  getPivotSourceFields,
  getPivotShowDataAs,
  getPivotShowDataAsBaseItems,
  getPivotShowDataAsBaseItemOptions,
  getPivotAxisState,
  getPivotCollapse,
  getPivotCollapseItems,
  getPivotDateFilter,
  getPivotLabelConditionFilter,
  getPivotManualFilterItemState,
  getPivotFieldFilterCapabilities,
  getPivotTableAtCell,
  pivotDrillDown,
  pivotFieldIds,
  pivotOutputValues,
  type PivotTableAnchorInput,
  type PivotTableSourceInput,
} from '../features/pivot/services/pivot-engine'
import { getPivotChartReport, getPivotChartConfiguredField, getPivotChartFieldItems, getPivotChartShowDataAsBaseItems, getPivotChartAxisState, getPivotChartCollapseItems, type PivotChartFieldsConfig, type PivotChartFieldSetting,
  type PivotChartReportEdit } from '../features/pivot/services/pivot-chart-engine.ts'
import { PIVOT_CHART_COMMANDS, type PivotChartCommandContext, type PivotChartConfigureInput,
  type PivotChartInfo, type PivotChartInsertInfo, type PivotChartInsertOptions, type PivotChartSourceSpec, type PivotChartTableReference } from '../features/pivot/services/pivot-chart-api-types.ts'
import { assertPivotReportReadPermission } from '../features/pivot/services/pivot-report-permissions.ts'
import { PIVOT_HIERARCHY_COMMANDS } from '../features/pivot/services/pivot-hierarchy-api-types.ts'
import { PIVOT_CHART_FIELD_COMMANDS } from '../features/pivot/services/pivot-chart-field-command-types.ts'
import type { PivotDateFilterInput, PivotLabelConditionInput } from '../features/pivot/services/pivot-filter-api.ts'
import { PIVOT_TABLE_COMMANDS, type PivotReportCommandContext } from '../features/pivot/services/pivot-report-api-types.ts'
import {
  normalizePivotTableArea, normalizePivotTableLayout, pivotFieldFilterFromRule, pivotTableSourceInfo, pivotTableValueFilter,
  readPivotTableFieldSetting, readPivotTableFieldsConfig, readPivotTableMatrix, readPivotTableSourceFields, readPreviousPivotMatrix, PivotTableFieldAreas, PivotTableLayouts,
  type PivotTableConfig, type PivotTableFieldAreaInput, type PivotTableFieldsConfig, type PivotTableLayoutInput, type PivotTableMatrix, type PivotTableValueFilterRule,
} from '../features/pivot/services/pivot-table-configuration.ts'
import { FGenericPivotTable, normalizePivotSubtotal, PivotFilterTypes, PivotSubtotalTypes,
  type GenericPivotDataManager, type GenericPivotSourceData, type PivotSubtotalInput } from '../features/pivot/services/generic-pivot-table.ts'
import { PivotNumericFilterOperators } from '../features/pivot/services/pivot-filter-predicate.ts'
import { PIVOT_REPORT_FILTER_COMMANDS } from './pivot-filter-commands.ts'
import type { PivotAxisArea, PivotAxisState } from '../features/pivot/services/pivot-axis-state.ts'
import { pivotChartControls } from '../features/pivot/services/pivot-chart-controls.ts'
import { chartLayout, chartRenderCommands, createChartSettingsSourceDefinition, readChartData, type ChartData, type ChartConfig } from '../features/charts/chart-engine';
import { ChartLegendPositions, ChartLegendSelectModes, type ChartLegendSpec } from '../features/charts/chart-legend';
import { ChartTitlePositions, ChartTextAlignments, type ChartTitleSpec, type ChartSubtitleSpec } from '../features/charts/chart-titles';
import { getSlicerItems, readSlicerItemState, readSlicerRecordSelection, readSlicerSelection, type SlicerCreateInput } from '../features/slicer/slicer-engine';
import { RecordValueType, FilterSelectionMode, isRecordValue, normalizeRecordSelection, type RecordSelection } from '../domain/record-value.ts'
import { getPivotValuesPosition, normalizePivotValuesPosition, normalizePivotValuePositionInput, PIVOT_VALUE_POSITIONS } from '../features/pivot/services/pivot-values-position.ts'
import type { PivotValuePosition } from '../domain/model.ts'
import { getSlicerCache, getSlicerConnectionCandidates, getSlicerPivotSource, getSlicerSourceValues,
  getSlicerSourceRecordValues, getSlicerTableNativeFilter, SlicerConnectionError } from '../features/slicer/slicer-connections.ts'
import { slicerPublicRecordSelection } from '../features/slicer/slicer-record-selection.ts'
import { SlicerMemberQueryError, getSlicerDisplayMembers, type SlicerDisplayMember, type ISheetSlicerItemsRequest, type ISlicerSourceMemberWindow, type ISlicerSourceMetadata,
  type SlicerMemberQueryContext } from '../features/slicer/slicer-member-query.ts'
import { normalizeSlicerCacheOptions } from '../features/slicer/slicer-cache-options.ts'
import { readSlicerSettings, type SheetSlicerSettings } from '../features/slicer/slicer-settings.ts'
import { listSlicerStyleNames } from '../features/slicer/slicer-style-catalog.ts'
import { FSheetSlicerBuilder, FSheetTimelineBuilder, type FBoundSheetSlicerBuilder, type FBoundSheetTimelineBuilder } from './slicer-builders.ts'
import { readTimelineSettings, type SheetTimelineSettings, type TimelineSettingsInputPatch } from '../features/slicer/timeline-settings.ts'
import { readTimelineDateCondition, readTimelineDateRange } from '../features/slicer/timeline-filter.ts'
import { readSheetSlicerDrawing, readSheetSlicerInfo, readSheetSlicerSource, readSheetTimelineInfo, sheetSlicerCacheDefinition, sheetTimelineCacheDefinition, SLICER_PUBLIC_COMMANDS,
  type ISheetSlicerDrawing, type ISheetSlicerInfo, type ISheetTimelineInfo, type ITimelineCacheDefinition, type SheetSlicerAnchorSpec,
  type SheetSlicerPlacement, type SheetSlicerSourceSpec, type SlicerCacheDefinition, type TimelinePresentationPatch } from '../features/slicer/slicer-public-info.ts'
import type { ITimelineDateCondition, ITimelineRange, TimelinePublicLevel } from '../domain/timeline-filters.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../features/sheet-protection/range-protection.ts'
import { assertSlicerSourceReadPermission, assertSlicerViewPermission } from '../features/slicer/slicer-permissions.ts'
import { expandVisibleSortOrder, getFilteredRows, getNumericSortColumns, sheetSortSliceCount, getSortedRowOrder, type SortRangeOptions } from '../features/sheet-sort-filter/sort-filter-engine'
import { createSheetDataValidationRule, sheetDataValidationOptions, validateSheetDataValidationChanges, type SheetDataValidationDraft, type SheetValidationIssue } from '../features/sheet-validation/validation-engine.ts'
import { sheetValidationSourceReader } from '../features/sheet-validation/validation-value-read.ts'
import { copyWorkbookFormulaClock } from '../features/formula/workbook-formula-clock.ts'
import { createSheetRangeProtectionRule } from '../features/sheet-protection/range-protection.ts'

export interface CreateUnitOptions { makeCurrent?: boolean }
import { SHEET_WATERMARK_TYPES, type SheetWatermarkModel, type SheetWatermarkTextConfig, type SheetWatermarkImageConfig } from '../domain/sheet-watermark.ts'
import { createSheetWatermark, normalizeSheetWatermark } from '../features/sheet-watermark/sheet-watermark-model.ts'
import { SHEET_WATERMARK_COMMANDS } from '../features/sheet-watermark/sheet-watermark-commands.ts'
import { SHEET_INSTANCE_WATERMARK_COMMANDS } from '../features/sheet-watermark/sheet-watermark-instance.ts'
import type { WorkbookOutputPermissions } from '../features/sheet-protection/workbook-output-permissions.ts'
import type { WorkbookProtectionPermissions } from '../features/sheet-protection/workbook-protection-permissions'
import type { DocumentWatermarkModel } from '../domain/document-watermark.ts'
import { normalizeDocumentWatermark } from '../features/document/watermark/document-watermark-model.ts'
import { documentWatermarkRuleTargets } from '../features/document/watermark/document-watermark-permissions.ts'
import { DOCUMENT_WATERMARK_EDITOR_OPERATION } from '../features/document/watermark/document-watermark.ts'
import { bindDocumentPrintEditor, type DocumentPrintEditor, type DocumentPrintEditorHandle } from './document-print-editors'
import { DOCUMENT_PRINT_COMMAND, type DocumentPrintSettings } from '../features/document/printing/document-print-task'
import { assertDocumentPrintCommandParams } from './document-print-commands'
import type { DocumentOutputPermissions } from './office-studio'
import { FFormula } from './formula-facade.ts'
import { bindDocumentWatermarkEditor, type DocumentWatermarkEditor, type DocumentWatermarkEditorHandle } from './document-watermark-editors.ts'
import { SHEET_PRINT_AREAS, SHEET_PRINT_DIRECTIONS, SHEET_PRINT_SCALES, SHEET_PRINT_ALIGNS, SHEET_PRINT_MARGINS,
  SHEET_PRINT_FREEZE, SHEET_PRINT_HEADER_FOOTER, SHEET_PRINT_HEADER_FOOTER_SYMBOLS, type SheetPrintRenderConfig } from '../domain/sheet-print.ts'
import { SHEET_PRINT_COMMANDS } from '../features/sheet-print/sheet-print-commands.ts'
import type { PublicSheetPrintLayoutInput } from './sheet-print-public.ts'
import { requestSheetPrintScreenshot, requestSheetPrintClipboardScreenshot } from './sheet-print-editors.ts'
/** Local asynchronous read options. Identity, revision and permission checks
 * come from the Facade host and cannot be replaced by caller options. */
export type ChartComputationReadOptions = Omit<ChartStatisticsRequestContext, 'documentId' | 'modelRevision' | 'userId' | 'assertCurrent'>
export interface FRangeCoordinates { startRow: number; startColumn: number; endRow: number; endColumn: number; rangeType?: 0 | 1 | 2 | 3 }
export interface SheetRangeHyperlink { id: string; row: number; column: number; url: string; label: string; tooltip?: string }
export interface FSelectionCell extends FRangeCoordinates { actualRow: number; actualColumn: number; isMerged: boolean; isMergedMainCell: boolean }
export type PivotTableSourceInfo = PivotTableSourceInput
export type PivotTableAnchorInfo = PivotTableAnchorInput & { sheetName?: string }
export type ChartInfo = ChartConfig
export type ChartPatch = Partial<Omit<ChartModel, 'id' | 'sheetId' | 'revision'>>
export type SlicerInfo = Omit<SlicerCreateInput, 'id' | 'unitId' | 'hostSheetId'> & { id?: string }
export interface SortRangeApiOptions extends SortRangeOptions {
  signal?: AbortSignal
  timeoutMs?: number
  onProgress?: (progress: import('../compute/protocol.ts').ComputeProgress) => void
  /** Local workbench owner/selection guard; never serialized in the command. */
  assertCurrent?: () => void
}
export type DataValidationRuleInput = SheetDataValidationDraft
export type DataValidationRule = SheetDataValidationRule
export type DataValidationError = SheetValidationIssue
export type SortColumnSpec = { column: number; ascending: boolean } | number
export type DocumentContentControlInfo = DocumentContentControl
export type DocumentContentControlCreateInfo = Omit<ContentControlInput, 'id'> & { id?: string }
export type DocumentContentControlPatch = ContentControlPatch

/**
 * Public root facade for the headless OfficeStudio runtime.
 */
export class FOffice {
  openEmbeddedWorkbook(unitId: string, carrierId: string): Promise<boolean> {
    return this.studio.executeCommand(OFFICE_OLE_COMMANDS.editWorkbook, { unitId, carrierId })
  }
  saveEmbeddedWorkbook(unitId: string, carrierId: string): Promise<boolean> {
    return this.studio.executeCommand(OFFICE_OLE_COMMANDS.saveWorkbook, { unitId, carrierId })
  }
  openEmbeddedDocument(unitId: string, carrierId: string): Promise<boolean> {
    return this.studio.executeCommand(OFFICE_OLE_COMMANDS.editDocument, { unitId, carrierId })
  }
  saveEmbeddedDocument(unitId: string, carrierId: string): Promise<boolean> {
    return this.studio.executeCommand(OFFICE_OLE_COMMANDS.saveDocument, { unitId, carrierId })
  }
  createExternalAccess(unitId: string, create: import('../features/collaboration/office-external-access').OfficeExternalAccessCreate): Promise<import('../features/collaboration/office-external-access').OfficeExternalAccess | false> {
    return this.studio.executeCommand('office.operation.create-external-access', { unitId, create })
  }
  updateExternalAccess(unitId: string, accessId: string, update: import('../features/collaboration/office-external-access').OfficeExternalAccessUpdate): Promise<import('../features/collaboration/office-external-access').OfficeExternalAccess | false> {
    return this.studio.executeCommand('office.operation.update-external-access', { unitId, accessId, update })
  }
  getUnreadPdfMentions(unitId: string): readonly import('../features/pdf/pdf-annotation-mentions.ts').PdfMentionNotice[] {
    return pdfServerUnitsFor(this.studio).unread(unitId)
  }
  markPdfMentionRead(unitId: string, pageId: string, annotationId: string): boolean {
    return this.studio.executeCommandSync('office.operation.read-pdf-mention', { unitId, pageId, annotationId })
  }
  queryCollaborationMembers(unitId: string, query: import('../features/collaboration/office-external-access').OfficeDirectoryQuery): Promise<import('../features/collaboration/office-external-access').OfficeDirectoryPage | false> {
    return this.studio.executeCommand('office.operation.query-members', { unitId, query })
  }
  renameGuest(unitId: string, displayName: string): Promise<boolean> { return this.studio.executeCommand('office.operation.rename-guest', { unitId, displayName }) }
  loadExternalAccess(unitId: string, append = false): Promise<boolean> { return this.studio.executeCommand('office.operation.list-external-access', { unitId, append }) }
  sendChatMessage(unitId: string, text: string): Promise<boolean> { return this.studio.executeCommand('office.operation.send-chat', { unitId, text }) }
  refreshChatMessages(unitId: string): Promise<boolean> { return this.studio.executeCommand('office.operation.refresh-chat', { unitId }) }
  loadEarlierChatMessages(unitId: string): Promise<boolean> { return this.studio.executeCommand('office.operation.chat-earlier', { unitId }) }
  markChatMessagesRead(unitId: string, sequence: number): Promise<boolean> { return this.studio.executeCommand('office.operation.mark-chat-read', { unitId, sequence }) }
  openSignatures(unitId?: string): boolean { return this.studio.executeCommandSync('office.operation.open-signatures', { unitId }) }
  verifyOfficeSignatures(unitId: string, options?: import('./office-signature-commands.ts').OfficeSignatureCommandOptions) {
    return this.studio.verifyOfficeSignatures(unitId, options)
  }
  addOfficeSignature(unitId: string, creation: import('../features/signatures/office-signature-types.ts').OfficeSignatureCreation,
    options?: import('./office-signature-commands.ts').OfficeSignatureCommandOptions) {
    return this.studio.addOfficeSignature(unitId, creation, options)
  }
  removeOfficeSignatures(unitId: string, partNames?: readonly string[], options?: import('./office-signature-commands.ts').OfficeSignatureCommandOptions) {
    return this.studio.removeOfficeSignatures(unitId, partNames, options)
  }
  archiveOfficeSignature(unitId: string, request: import('../features/signatures/office-signature-types.ts').OfficeSignatureArchiveRequest,
    options?: import('./office-signature-commands.ts').OfficeSignatureCommandOptions) {
    return this.studio.archiveOfficeSignature(unitId, request, options)
  }
  readonly Event = new FEventName()
  readonly Enum = Object.freeze({ SheetTypes: Object.freeze(SHEET_TYPES), SplitDelimiterType: SheetSplitDelimiterType, ChartMoveTargetType: Object.freeze({ NewSheet: 1, ExistingSheet: 2 }), BorderType: SheetBorderTypes, BorderStyleTypes: SheetBorderStyleTypes, Direction: SheetSelectionDirections,
    TableColumnFilterTypeEnum, TableConditionTypeEnum, TableNumberCompareTypeEnum, TableStringCompareTypeEnum, TableDateCompareTypeEnum,
    SparklineTypeEnum, SparklineThemeTypeEnum, SparklineExtremumTypeEnum, SpacialShowAsEnum, DimensionOutlineAxis,
    RecordValueType: Object.freeze(RecordValueType), FilterSelectionMode: Object.freeze(FilterSelectionMode), PivotValuePosition: PivotValuePositions,
    PositionTypeEnum, PivotTableValuePositionEnum: PivotValuePositions, PivotTableFiledAreaEnum: PivotTableFieldAreas,
    PivotLayoutTypeEnum: PivotTableLayouts, PivotSubtotalTypeEnum: PivotSubtotalTypes,
    PivotFilterTypeEnum: PivotFilterTypes, PivotFilterOperatorEnum: PivotNumericFilterOperators,
    SlicerCacheSortOrder: Object.freeze({ Ascending: 'ascending', Descending: 'descending' } as const),
    SlicerCacheCrossFilter: Object.freeze({ None: 'none', ShowItemsWithDataAtTop: 'showItemsWithDataAtTop', ShowItemsWithNoData: 'showItemsWithNoData' } as const),
    ImageSourceType: SheetImageSourceTypes, SheetDrawingAnchorType: Object.freeze(SheetDrawingAnchorTypes), CropType: Object.freeze(SHEET_IMAGE_CROP_TYPES),
    IWatermarkTypeEnum: Object.freeze({ ...SHEET_WATERMARK_TYPES }),
    PrintArea: Object.freeze({ ...SHEET_PRINT_AREAS }), PrintDirection: Object.freeze({ ...SHEET_PRINT_DIRECTIONS }),
    PrintScale: Object.freeze({ ...SHEET_PRINT_SCALES }), PrintAlign: Object.freeze({ ...SHEET_PRINT_ALIGNS }),
    PrintPaperMargin: Object.freeze({ ...SHEET_PRINT_MARGINS }), PrintFreeze: Object.freeze({ ...SHEET_PRINT_FREEZE }),
    PrintHeaderFooter: Object.freeze({ ...SHEET_PRINT_HEADER_FOOTER }), PrintHeaderFooterSymbol: Object.freeze({ ...SHEET_PRINT_HEADER_FOOTER_SYMBOLS }),
    PrintPaperSize: Object.freeze({ Letter: 'Letter', Tabloid: 'Tabloid', Legal: 'Legal', Statement: 'Statement', Executive: 'Executive',
      Folio: 'Folio', A3: 'A3', A4: 'A4', A5: 'A5', B4: 'B4', B5: 'B5' } as const),
    ArrangeType: Object.freeze({ forward: 0, backward: 1, front: 2, back: 3 } as const), AlignType: SHEET_IMAGE_ALIGN_TYPES,
    DocumentImageAlignType: DOCUMENT_IMAGE_ALIGN_TYPES, DrawingAlignType: SHEET_DRAWING_ALIGN_TYPES, DrawingType: Object.freeze({ UNRECOGNIZED: -1, DRAWING_IMAGE: 0, DRAWING_SHAPE: 1,
      DRAWING_CHART: 2, DRAWING_TABLE: 3, DRAWING_SMART_ART: 4, DRAWING_VIDEO: 5, DRAWING_GROUP: 6, DRAWING_UNIT: 7,
      DRAWING_DOM: 8, DRAWING_BLOCK: 9, DRAWING_SLICER: 10, DRAWING_TIMELINE: 11, DRAWING_OLE: 12 } as const),
    Dimension: SheetCellShiftDimensions,
    FEmbedHostSurface, UniverInstanceType, ExchangeFormat, ExchangeDocType,
    UnitComparisonFidelity, UnitComparisonChangeKind, UnitComparisonDetailLevel, UnitComparisonSegmentKind,
    UnitComparisonValueType, UnitComparisonEntityType, UnitComparisonReadiness, UnitComparisonDiagnosticCode,
    WorksheetHiddenState: Object.freeze({ VISIBLE: 0, HIDDEN: 1, VERY_HIDDEN: 2 } as const),
    AUTO_FILL_APPLY_TYPE: Object.freeze({ COPY: 'COPY', SERIES: 'SERIES', ONLY_FORMAT: 'ONLY_FORMAT', NO_FORMAT: 'NO_FORMAT' } as const),
    ChartGaugeMode: ChartGaugeModes, ChartGaugePointerShape: ChartGaugePointerShapes, ChartRadarShape: ChartRadarShapes,
    ChartWordCloudShapeEnum: ChartWordCloudShapes, ChartWordCloudShapeSource: ChartWordCloudShapeSources,
    ChartRelationChartLayoutEnum: ChartRelationLayouts,
    ChartVisualMapType: ChartVisualMapTypes,
    ChartSelectModeEnum: ChartLegendSelectModes,
    ChartAreaLineStyle: ChartAreaLineStyles, ChartInvalidValueType: ChartInvalidValueTypes,
    ChartLegendPositionEnum: ChartLegendPositions,
    ChartTitlePositionEnum: ChartTitlePositions,
    ChartLabelAlignEnum: ChartTextAlignments,
    ChartSunburstLabelPosition: Object.freeze({ Inside: 'inside', Outside: 'outside' } as const),
    ChartChordLabelPosition: Object.freeze({ Inside: 'inside', Outside: 'outside' } as const),
    ChartChordRibbonColorMode: Object.freeze({ Source: 'source', Target: 'target', Gradient: 'gradient' } as const),
    ChartChordFocusMode: Object.freeze({ Adjacency: 'adjacency', Self: 'self', None: 'none' } as const),
    ChartAxisTarget: ChartAxisTargets, ChartSeriesClearTarget: ChartSeriesClearTargets, ChartAllSeriesStyleTarget: ChartAllSeriesStyleTargets,
    ChartAxisPointerTarget: ChartAxisPointerTargets, AxisAlignEnum: ChartAxisTitleAlignments,
    DocsTableSelectionKind: DocsTableSelectionKinds, DocsTableRowInsertPosition: DocsTableRowInsertPositions,
    DocsTableColumnInsertPosition: DocsTableColumnInsertPositions, DocsTableSortDirection: DocsTableSortDirections,
    DocsTableColumnType: DocsTableColumnTypes, DocsTableRowHeightRule: DocsTableRowHeightRules,
    DocsTableBorderPreset: DocsTableBorderPresets })
  readonly studio: OfficeStudio

  private constructor(studio: OfficeStudio) {
    this.studio = studio
  }

  static newAPI(studio: OfficeStudio): FOffice {
    return new FOffice(studio)
  }

  setLocale(locale: string): void { this.studio.regionalSettings.setLocale(locale) }
  getCurrentTheme(): WorkbenchTheme { return this.studio.getCurrentTheme() }
  setTheme(value: WorkbenchTheme): void { this.studio.setTheme(value) }
  isDarkMode(): boolean { return this.studio.isDarkMode() }
  toggleDarkMode(value: boolean): void { this.studio.toggleDarkMode(value) }
  registerTheme(name: string, theme: IEchartTheme): void { this.studio.chartThemes.registerTheme(name, theme) }
  compareUnitData(input: IUnitComparisonInput): IUnitComparisonResult { return this.prepareUnitComparison(input).query(input.query) }
  prepareUnitComparison(input: Omit<IUnitComparisonInput, 'query'>): FUnitComparison {
    if (this.studio.isDisposed) throw new Error('工作台已释放。')
    return new FUnitComparison(input)
  }
  downloadFile(file: File | Blob, filename: string, fileExt: string): void { officeConversionFor(this.studio).downloadFile(file, filename, fileExt) }
  importSheetToUnitIdAsync(file: File | string): Promise<string | undefined> { return officeConversionFor(this.studio).importSheetToUnitId(file) }
  importSheetToSnapshotAsync(file: File | string): Promise<UniverWorkbookData | undefined> { return officeConversionFor(this.studio).importSheetToSnapshot(file) }
  exportSheetByUnitIdAsync(unitId: string, format: ExchangeFormat = ExchangeFormat.XLSX, sheetId?: string, options?: IExchangeOleExportOption): Promise<File | undefined> {
    return officeConversionFor(this.studio).exportSheetByUnitId(unitId, format, sheetId, options)
  }
  exportSheetBySnapshotAsync(snapshot: WorkbookInput, format: ExchangeFormat = ExchangeFormat.XLSX, sheetId?: string, options?: IExchangeOleExportOption): Promise<File | undefined> {
    return officeConversionFor(this.studio).exportSheetBySnapshot(snapshot, format, sheetId, options)
  }
  transformSnapshotJsonToWorkbookDataAsync(json: ISnapshotBlockJsonResponse): Promise<UniverWorkbookData> { return officeConversionFor(this.studio).transformSnapshotJsonToWorkbookData(json) }
  transformWorkbookDataToSnapshotJsonAsync(workbookData: WorkbookInput): Promise<ISnapshotBlockJson> { return officeConversionFor(this.studio).transformWorkbookDataToSnapshotJson(workbookData) }
  bindDocumentComparisonStorageProvider(load: DocumentComparisonStorageProvider): { dispose(): void } {
    return bindDocumentComparisonStorageProvider(this.studio, load)
  }
  importDocToUnitIdAsync(file: File | string, options?: IExchangeDocImportOption): Promise<string | undefined> { return officeConversionFor(this.studio).importDocToUnitId(file, options) }
  importDocToSnapshotAsync(file: File | string, options?: IExchangeDocImportOption): Promise<UniverDocumentData | undefined> { return officeConversionFor(this.studio).importDocToSnapshot(file, options) }
  exportDocByUnitIdAsync(unitId: string, options?: IExchangeOleExportOption): Promise<File | undefined> { return officeConversionFor(this.studio).exportDocByUnitId(unitId, options) }
  createPdf(snapshot: PdfSnapshot, options?: PdfOpenOptions): Promise<FPdf>
  createPdf(options?: PdfCreateOptions): FPdf
  createPdf(input?: PdfCreateOptions | PdfSnapshot, options?: PdfOpenOptions): FPdf | Promise<FPdf> {
    return input && 'version' in input ? pdfUnitsFor(this.studio).restore(input, options) : pdfUnitsFor(this.studio).create(input)
  }
  openPdf(file: File, options?: PdfOpenOptions): Promise<FPdf> { return pdfUnitsFor(this.studio).open(file, options) }
  /** Returns detached Univer 1.6.3 preset identities in gallery order. */
  getPdfTableThemePresets(): readonly Readonly<PdfTableThemePreset>[] {
    return Object.freeze(DEFAULT_PDF_TABLE_THEME_PRESETS.map(preset => Object.freeze({ ...preset })))
  }
  restorePdf(snapshot: PdfSnapshot, options?: PdfOpenOptions): Promise<FPdf> { return pdfUnitsFor(this.studio).restore(snapshot, options) }
  importPdfToSnapshotAsync(source: File | string, options?: PdfOpenOptions): Promise<PdfSnapshot> {
    return pdfUnitsFor(this.studio).importSnapshot(source, options)
  }
  importPdfToUnitIdAsync(source: File | string, options?: PdfOpenOptions & Partial<PdfServerOptions>): Promise<string> {
    return pdfServerUnitsFor(this.studio).import(source, options)
  }
  appendPdfAsync(source: File | string, unitId?: string, options?: PdfAppendOptions): Promise<boolean> {
    return pdfUnitsFor(this.studio).appendSource(source, unitId, options)
  }
  loadPdfAsync(unitId: string, options: PdfServerOpenOptions): Promise<FPdf> {
    return pdfServerUnitsFor(this.studio).load(unitId, options)
  }
  savePdfToServerAsync(unitId: string, options: PdfServerOpenOptions): Promise<void> {
    return pdfServerUnitsFor(this.studio).persist(unitId, options)
  }
  getPdfSyncState(unitId: string) {
    return pdfServerUnitsFor(this.studio).binding(unitId)?.state ?? null
  }
  flushPdfAsync(unitId: string): Promise<void> {
    return pdfServerUnitsFor(this.studio).flush(unitId)
  }
  exportPdfBySnapshotAsync(snapshot: PdfSnapshot, options?: PdfExportOptions): Promise<File> {
    return pdfUnitsFor(this.studio).exportSnapshot(snapshot, options)
  }
  exportPdfByUnitIdAsync(unitId: string, options?: PdfConfirmedExportOptions): Promise<File> {
    return pdfServerUnitsFor(this.studio).export(unitId, options)
  }
  getPdfVersionHistoryAsync(unitId: string, beforeRevision?: number, signal?: AbortSignal) {
    return pdfServerUnitsFor(this.studio).history(unitId, beforeRevision, signal)
  }
  previewPdfVersionAsync(unitId: string, sourceRevision: number, signal?: AbortSignal): Promise<{ pdf: FPdf; dispose(): void }> {
    return pdfServerUnitsFor(this.studio).previewVersion(unitId, sourceRevision, signal)
  }
  restorePdfVersionAsync(unitId: string, sourceRevision: number, signal?: AbortSignal): Promise<number> {
    return pdfServerUnitsFor(this.studio).restore(unitId, sourceRevision, signal)
  }
  getPdf(unitId: string): FPdf | null { return pdfUnitsFor(this.studio).get(unitId) }
  getActivePdf(): FPdf | null { return pdfUnitsFor(this.studio).get() }
  setActivePdf(unitId: string): void { pdfUnitsFor(this.studio).setActive(unitId) }
  closePdf(unitId: string): boolean { return hasPdfUnitId(this.studio, unitId) && this.studio.disposeUnit(unitId) }
  registerPdfPermissionProvider(unitId: string, provider: PdfPermissionProvider): Disposable {
    return pdfUnitsFor(this.studio).providePermission(unitId, provider)
  }
  exportPdfAsync(unitId?: string, options: IExchangeOleExportOption = {}): Promise<File> {
    const pdfId = unitId ?? activePdfUnitId(this.studio)
    if (pdfId !== undefined && hasPdfUnitId(this.studio, pdfId)) {
      const pdf = this.getPdf(pdfId)
      if (!pdf) return Promise.reject(new Error('PDF unit is still opening.'))
      return pdfServerUnitsFor(this.studio).export(pdfId, { signal: options.signal })
    }
    const id = unitId ?? (this.studio.editor.state.activeKind === 'workbook' ? this.studio.activeWorkbookId : this.studio.activeDocumentId)
    if (this.studio.getWorkbookModel(id)) return officeConversionFor(this.studio).exportSheetByUnitId(id, ExchangeFormat.PDF, undefined, options)
    const document = this.studio.getDocumentModel(id)
    if (!document?.id) throw new Error('没有可导出 PDF 的文档。')
    return officeConversionFor(this.studio).exportDocByUnitId(document.id, { ...options, format: ExchangeFormat.PDF })
  }
  exportDocBySnapshotAsync(snapshot: DocumentInput, options?: IExchangeOleExportOption): Promise<File | undefined> { return officeConversionFor(this.studio).exportDocBySnapshot(snapshot, options) }
  transformSnapshotJsonToDocumentDataAsync(json: ISnapshotBlockJsonResponse): Promise<UniverDocumentData> { return officeConversionFor(this.studio).transformSnapshotJsonToDocumentData(json) }
  transformDocumentDataToSnapshotJsonAsync(documentData: DocumentInput): Promise<ISnapshotBlockJson> { return officeConversionFor(this.studio).transformDocumentDataToSnapshotJson(documentData) }
  addWatermark(type: 'text', config: Partial<SheetWatermarkTextConfig>): this
  addWatermark(type: 'image', config: Partial<SheetWatermarkImageConfig>): this
  addWatermark(type: 'text' | 'image', config: Partial<SheetWatermarkTextConfig> | Partial<SheetWatermarkImageConfig>): this {
    if (type !== 'text' && type !== 'image') throw new TypeError('Unknown watermark type')
    this.studio.executeCommandSync(SHEET_INSTANCE_WATERMARK_COMMANDS.set, { watermark: createSheetWatermark(type, config) })
    return this
  }
  deleteWatermark(): this { this.studio.executeCommandSync(SHEET_INSTANCE_WATERMARK_COMMANDS.remove, {}); return this }
  useWorkbookWatermark(): this { this.studio.executeCommandSync(SHEET_INSTANCE_WATERMARK_COMMANDS.reset, {}); return this }
  setRegion(region: string): void { this.studio.regionalSettings.setRegion(region) }
  setDirection(direction: OfficeDirection): void { this.studio.regionalSettings.setDirection(direction) }
  getCurrentLocale(): string { return this.studio.regionalSettings.locale.value.replace('-', '') }
  getCurrentRegion(): string { return this.studio.regionalSettings.region.value.replace('-', '') }
  getFormula(): FFormula { return new FFormula(this.studio) }
  getURL(): URL { return new URL(globalThis.location.href) }
  createMenu(item: IFacadeMenuItem): FMenu { return new FMenu(this.studio, item) }
  createSubmenu(item: IFacadeSubmenuItem): FSubmenu { return new FSubmenu(this.studio, item) }
  updateMenuConfig(config: WorkbenchMenuConfig): this { workbenchMenuRegistryFor(this.studio).updateMenuConfig(config); return this }
  acquireCommandLock(commandIds: readonly string[], reason: import('../platform/commands/command-availability.ts').OfficeCommandDisableReason,
    options?: import('../platform/commands/command-availability.ts').OfficeCommandLockOptions): Disposable {
    return this.studio.acquireCommandLock(commandIds, reason, options)
  }
  getCommandDisabledReasons(commandId: string, unitId?: string) { return this.studio.getCommandDisabledReasons(commandId, unitId) }
  setRibbonType(type: RibbonVariant): this { workbenchMenuRegistryFor(this.studio).setRibbonType(type); return this }
  setUIVisible(part: WorkbenchUiPart, visible: boolean): this { workbenchMenuRegistryFor(this.studio).setUIVisible(part, visible); return this }
  isUIVisible(part: WorkbenchUiPart): boolean { return workbenchMenuRegistryFor(this.studio).isUIVisible(part) }
  registerComponent(name: string, component: Component, options?: { override?: boolean }): Disposable {
    return workbenchMenuRegistryFor(this.studio).registerComponent(name, component, options)
  }
  getComponentManager() {
    const registry = workbenchMenuRegistryFor(this.studio)
    return { register: (name: string, component: Component, options?: { override?: boolean }) => registry.registerComponent(name, component, options),
      get: (name: string) => registry.getComponent(name), has: (name: string) => registry.hasComponent(name), getNames: () => registry.componentNames() }
  }
  addFonts(fonts: readonly import('../platform/ribbon/workbench-font-catalog').OfficeFontCatalogInput[]): Disposable {
    return workbenchMenuRegistryFor(this.studio).addFonts(fonts)
  }
  getFonts(): import('../platform/ribbon/ribbon-fonts').OfficeFontList['families'] { return workbenchMenuRegistryFor(this.studio).fonts().families }
  getShortcut() { return workbenchMenuRegistryFor(this.studio).shortcuts }
  registerPlugin(plugin: import('./office-plugins').OfficePlugin, config?: Record<string, unknown>): Promise<Disposable> { return this.studio.registerPlugin(plugin, config) }
  unregisterPlugin(id: string): void { this.studio.unregisterPlugin(id) }
  getInstalledPlugins(): string[] { return this.studio.getInstalledPlugins() }
  registerUIPart(part: WorkbenchUiPart, component: string | Component, options?: import('../platform/ribbon/workbench-ui-extensions').OfficeUIPartOptions): Disposable {
    return workbenchMenuRegistryFor(this.studio).registerUIPart(part, component, options)
  }
  openSidebar(options: import('../platform/ribbon/workbench-ui-extensions').OfficeOverlayOptions): Disposable {
    return workbenchMenuRegistryFor(this.studio).ui.open('sidebar', options)
  }
  openDialog(options: import('../platform/ribbon/workbench-ui-extensions').OfficeOverlayOptions): Disposable {
    return workbenchMenuRegistryFor(this.studio).ui.open('dialog', options)
  }
  showMessage(options: string | import('../platform/ribbon/workbench-ui-extensions').OfficeMessageOptions): Disposable {
    return workbenchMenuRegistryFor(this.studio).ui.message(typeof options === 'string' ? { content: options } : options)
  }
  setCurrent(unitId: string): void {
    if (this.studio.getWorkbookModel(unitId)) this.studio.activateWorkbook(unitId)
    else if (this.studio.getDocumentModel(unitId)) this.studio.activateDocument(unitId)
    else if (hasPdfUnitId(this.studio, unitId)) this.setActivePdf(unitId)
    else throw new Error(`Unit not found: ${unitId}`)
  }
  pasteIntoSheet(htmlContent?: string, textContent?: string, files?: File[]): Promise<boolean> {
    return pasteIntoActiveSheet(this.studio, { htmlContent, textContent, files })
  }

  generatePivotTable(data: GenericPivotSourceData, dataManager?: new () => GenericPivotDataManager): FGenericPivotTable {
    return new FGenericPivotTable(data, dataManager ? new dataManager() : undefined)
  }

  createWorkbook(data: WorkbookInput = {}, options: CreateUnitOptions = {}): FWorkbook {
    const model = this.studio.createWorkbook(data, options.makeCurrent ?? true)
    return new FWorkbook(this.studio, model.id!)
  }
  async createWorkbookAsync(data: WorkbookInput = {}, options: CreateUnitOptions & SheetImageInputPreparationOptions = {}): Promise<FWorkbook> {
    const model = await this.studio.createWorkbookAsync(data, options.makeCurrent ?? true, options)
    return new FWorkbook(this.studio, model.id!)
  }

  getActiveWorkbook(): FWorkbook | null {
    return this.getWorkbook(this.studio.activeWorkbookId)
  }

  getWorkbook(id: string): FWorkbook | null {
    return this.studio.getWorkbookModel(id) ? new FWorkbook(this.studio, id) : null
  }

  createDocument(data: DocumentInput = {}, options: CreateUnitOptions = {}): FDocument {
    const model = this.studio.createDocument(data, options.makeCurrent ?? true)
    return new FDocument(this.studio, model.id!)
  }

  async createDocumentAsync(data: DocumentInput = {}, options: CreateUnitOptions & DocumentSnapshotPreparationOptions = {}): Promise<FDocument> {
    const model = await this.studio.createDocumentAsync(data, options.makeCurrent ?? true, options)
    return new FDocument(this.studio, model.id!)
  }

  getActiveDocument(): FDocument | null {
    return this.getDocument(this.studio.activeDocumentId)
  }

  getDocument(id: string): FDocument | null {
    return this.studio.getDocumentModel(id) ? new FDocument(this.studio, id) : null
  }

  /** The crosshair is an editor-instance preference, independent of worksheet write permission. */
  setCrosshairHighlightEnabled(enabled: boolean): this {
    this.studio.executeCommandSync(enabled ? SHEET_CROSSHAIR_OPERATIONS.enable : SHEET_CROSSHAIR_OPERATIONS.disable, undefined)
    return this
  }
  getCrosshairHighlightEnabled(): boolean { return this.studio.getSheetCrosshairState().enabled }

  getActiveSheet(): { workbook: FWorkbook; worksheet: FWorksheet } | null {
    const workbook = this.getActiveWorkbook()
    const worksheet = workbook?.getActiveSheet() ?? null
    return workbook && worksheet ? { workbook, worksheet } : null
  }

  createEmbed<TFacade = never, TChildType extends 1 | 2 = 1 | 2>(params: OfficeCreateEmbedParams<TChildType>): FEmbed<[TFacade] extends [never] ? FUnitFacade<TChildType> : TFacade> {
    return createOfficeEmbed(this.studio, this, params) as FEmbed<[TFacade] extends [never] ? FUnitFacade<TChildType> : TFacade>
  }
  removeEmbed(params: OfficeEmbedTarget): boolean { return this.studio.executeCommandSync(OFFICE_EMBED_COMMANDS.remove, params) }
  getEmbed(params: OfficeEmbedTarget): FEmbed | null {
    const descriptor = officeEmbedDescriptor(this.studio, params.hostUnitId, params.embedId)
    return descriptor && descriptor.lifecycle !== 'soft-deleted' ? new FEmbed(this.studio, this, descriptor) : null
  }
  listEmbeds(params: { hostUnitId?: string } = {}): FEmbed[] {
    const ids = params.hostUnitId ? [params.hostUnitId] : [...this.studio.getWorkbookIds(), ...this.studio.getDocumentIds()]
    return ids.flatMap(id => {
      const model = this.studio.getWorkbookModel(id) ?? this.studio.getDocumentModel(id)
      return model ? Object.values(readOfficeEmbedResource(model).embeds).filter(value => value.lifecycle !== 'soft-deleted')
        .map(value => new FEmbed(this.studio, this, value)) : []
    })
  }
  async loadUnitAsync<TFacade = never, TUnitType extends 1 | 2 | undefined = 1 | 2 | undefined>(ref: FUnitRef,
    options: OfficeLoadUnitOptions & { unitType?: TUnitType } = {}): Promise<[TFacade] extends [never] ? FUnitFacade<TUnitType> : TFacade> {
    const result = await officeEmbedRuntimeFor(this.studio).loadUnit(ref, options)
    const facade = result.unitType === 1 ? this.getDocument(result.unitId) : this.getWorkbook(result.unitId)
    if (!facade) throw new EmbedError(EmbedErrorCode.MaterializedChildUnitNotLoaded, result)
    // The public override is caller-selected; the runtime validates the concrete
    // unit type before constructing its matching facade.
    return facade as [TFacade] extends [never] ? FUnitFacade<TUnitType> : TFacade
  }

  getSheetCommandTarget(params: { unitId?: string; subUnitId?: string; sheetId?: string } = {}): { workbook: FWorkbook; worksheet: FWorksheet; unitId: string; subUnitId: string } | null {
    const workbook = params.unitId ? this.getWorkbook(params.unitId) : this.getActiveWorkbook()
    if (!workbook) return null
    const sheet = params.subUnitId || params.sheetId
    const worksheet = sheet ? workbook.getSheetBySheetId(sheet) : workbook.getActiveSheet()
    return worksheet ? { workbook, worksheet, unitId: workbook.getId(), subUnitId: worksheet.getSheetId() } : null
  }

  getPivotTableByCell(unitId: string, subUnitId: string, row: number, col: number): FPivotTable | null {
    const workbook = this.getWorkbook(unitId)
    return workbook?.getPivotTableByCell(subUnitId, row, col) ?? null
  }

  disposeUnit(unitId: string): boolean { return this.studio.disposeUnit(unitId) }
  addEvent<K extends keyof ApiEventMap>(event: K, listener: (payload: ApiEventMap[K]) => void): Disposable { return this.studio.events.addEvent(event, listener) }
  registerCommand<P, R>(id: string, handler: (params: P) => R): Disposable { return this.studio.registerCommand(id, handler) }
  executeCommand<P = Record<string, unknown>, R = boolean>(id: string, params?: P): Promise<R> { return this.studio.executeCommand(id, params) }
  executeCommandSync<P, R>(id: string, params: P): R { return this.studio.executeCommandSync(id, params) }
  undo(): Promise<boolean> { return this.replayFocusedHistory('undo') }
  redo(): Promise<boolean> { return this.replayFocusedHistory('redo') }
  private replayFocusedHistory(direction: ContentHistoryDirection): Promise<boolean> {
    return this.studio.executeCommand(CONTENT_HISTORY_COMMANDS[direction]).catch((error: unknown) => {
      if (error instanceof ContentHistoryCanceledError) return false
      throw error
    })
  }
  setActiveKind(kind: 'workbook' | 'document'): void { this.studio.setActiveKind(kind) }
  getCurrentLifecycleStage(): 'ready' | 'disposed' { return this.studio.isDisposed ? 'disposed' : 'ready' }
  dispose(): void { this.studio.dispose() }
}

export class FWorkbook {
  /** A persistent history service is connected and permits reading this unit. */
  hasHistory(): boolean { return !this.released && canOpenOfficeHistory(this.studio, this.id) }
  /** Availability of this workbook's persistent edit-history panel. */
  canOpenHistory(): boolean {
    return this.hasHistory()
      && this.studio.getCommandDisabledReasons(OFFICE_HISTORY_COMMANDS.sheets, this.id).length === 0
  }
  openHistory(): boolean {
    this.model()
    return this.api.executeCommandSync(OFFICE_HISTORY_COMMANDS.sheets, { unitId: this.id })
  }
  openSignatures(): boolean { this.model(); return this.api.executeCommandSync('office.operation.open-signatures', { unitId: this.id }) }
  verifySignatures(options?: import('./office-signature-commands.ts').OfficeSignatureCommandOptions) {
    this.model(); return this.api.verifyOfficeSignatures(this.id, options)
  }
  addSignature(creation: import('../features/signatures/office-signature-types.ts').OfficeSignatureCreation,
    options?: import('./office-signature-commands.ts').OfficeSignatureCommandOptions) {
    this.model(); return this.api.addOfficeSignature(this.id, creation, options)
  }
  removeSignatures(partNames?: readonly string[], options?: import('./office-signature-commands.ts').OfficeSignatureCommandOptions) {
    this.model(); return this.api.removeOfficeSignatures(this.id, partNames, options)
  }
  archiveSignature(request: import('../features/signatures/office-signature-types.ts').OfficeSignatureArchiveRequest,
    options?: import('./office-signature-commands.ts').OfficeSignatureCommandOptions) {
    this.model(); return this.api.archiveOfficeSignature(this.id, request, options)
  }
  private readonly studio: OfficeStudio
  private released = false
  private readonly tabUiBindings = new Set<Disposable>()
  private readonly pivotChartUiBindings = new Set<Disposable>()
  private readonly pivotTableUiBindings = new Set<Disposable>()
  readonly id: string

  constructor(api: OfficeStudio, id: string) {
    this.studio = api
    this.id = id
  }

  getId(): string { return this.id }
  /** Release this facade; the document remains owned by OfficeStudio. */
  dispose(): void {
    this.released = true
    for (const binding of this.tabUiBindings) binding.dispose()
    this.tabUiBindings.clear()
    for (const binding of this.pivotChartUiBindings) binding.dispose()
    this.pivotChartUiBindings.clear()
    for (const binding of this.pivotTableUiBindings) binding.dispose()
    this.pivotTableUiBindings.clear()
  }
  /** Bind this workbook's tab operations to one mounted workbench. */
  bindTabUiHost(options: SheetTabUiHostOptions): Disposable {
    this.model()
    const api = this.api
    api.editor.history.captureSavepoint(this.id)
    const unitOwner = api.editor.history.units[this.id]
    if (!options || typeof options.active !== 'function' || typeof options.focused !== 'function' || typeof options.run !== 'function') {
      throw new TypeError('页签界面需要有效的宿主回调。')
    }
    const active = options.active.bind(options), focused = options.focused.bind(options), run = options.run.bind(options)
    let mounted = true
    const current = () => mounted && !this.released && !api.isDisposed && !!api.getWorkbookModel(this.id)
      && api.editor.history.units[this.id] === unitOwner
    const owner = bindSheetTabUiHost(api, this.id, { id: options.id,
      active: () => current() && active() && current(),
      focused: () => current() && focused() && current(),
      run: request => {
        if (!current()) return false
        request.assertCurrent()
        return run(request)
      },
    })
    const bindings = this.tabUiBindings
    const binding = { dispose() { mounted = false; owner.dispose(); bindings.delete(binding) } }
    bindings.add(binding)
    return binding
  }
  executeTabUiCommand(id: SheetTabUiCommandId, params: SheetTabUiInput = {}): boolean {
    const source = this.model(), api = this.api, guard = workbookCommandGuard(params)
    const data = sheetTabUiInput(params), signature = workbookCommandParamsSignature(params)
    const input = bindWorkbookCommandGuard({ ...data, unitId: this.id }, () => {
      guard?.()
      sheetTabUiInput(params)
      if (this.released || api.isDisposed || api.getWorkbookModel(this.id) !== source || workbookCommandParamsSignature(params) !== signature) {
        throw new RangeError('页签界面命令的 Facade 或工作簿已释放或替换。')
      }
    })
    return api.executeCommandSync<SheetTabUiInput, boolean>(id, input)
  }
  /** Bind the fixed pivot-chart content creation commands to this workbook's mounted UI. */
  bindPivotChartUiHost(options: SheetPivotChartUiHostOptions): Disposable {
    this.model()
    const api = this.api
    api.editor.history.captureSavepoint(this.id)
    const unitOwner = api.editor.history.units[this.id]
    if (!options || typeof options.active !== 'function' || typeof options.focused !== 'function' || typeof options.run !== 'function') {
      throw new TypeError('透视图界面需要有效的宿主回调。')
    }
    const active = options.active.bind(options), focused = options.focused.bind(options), run = options.run.bind(options)
    let mounted = true
    const current = () => mounted && !this.released && !api.isDisposed && !!api.getWorkbookModel(this.id)
      && api.editor.history.units[this.id] === unitOwner
    const owner = bindSheetPivotChartUiHost(api, this.id, { id: options.id,
      active: () => current() && active() && current(), focused: () => current() && focused() && current(),
      run: request => { if (!current()) return false; request.assertCurrent(); return run(request) },
    })
    const bindings = this.pivotChartUiBindings
    const binding = { dispose() { mounted = false; owner.dispose(); bindings.delete(binding) } }
    bindings.add(binding)
    return binding
  }
  /** Publish through the same async command and ownership checks as the pivot-chart menu. */
  executePivotChartUiCommand(id: SheetPivotChartUiCommandId, params: SheetPivotChartUiInput = {}): Promise<SheetPivotChartUiResult> {
    const source = this.model(), api = this.api, guard = workbookCommandGuard(params)
    const data = sheetPivotChartUiInput(params), signature = workbookCommandParamsSignature(params)
    const input = bindWorkbookCommandGuard({ ...data, unitId: this.id }, () => {
      guard?.(); sheetPivotChartUiInput(params)
      if (this.released || api.isDisposed || api.getWorkbookModel(this.id) !== source || workbookCommandParamsSignature(params) !== signature) {
        throw new RangeError('透视图界面命令的 Facade、参数或工作簿已释放或替换。')
      }
    })
    return api.executeCommand<SheetPivotChartUiInput, SheetPivotChartUiResult>(id, input)
  }
  /** Bind report inspection to one mounted workbench without creating content history. */
  bindPivotTableUiHost(options: SheetPivotTableUiHostOptions): Disposable {
    this.model()
    const api = this.api
    api.editor.history.captureSavepoint(this.id)
    const unitOwner = api.editor.history.units[this.id]
    if (!options || typeof options.active !== 'function' || typeof options.focused !== 'function' || typeof options.open !== 'function'
      || options.openFilter !== undefined && typeof options.openFilter !== 'function') {
      throw new TypeError('透视表界面需要有效的宿主回调。')
    }
    const active = options.active.bind(options), focused = options.focused.bind(options), open = options.open.bind(options)
    const openFilter = options.openFilter?.bind(options)
    let mounted = true
    const current = () => mounted && !this.released && !api.isDisposed && !!api.getWorkbookModel(this.id)
      && api.editor.history.units[this.id] === unitOwner
    const owner = bindSheetPivotTableUiHost(api, this.id, { id: options.id,
      active: () => current() && active() && current(), focused: () => current() && focused() && current(),
      open: request => { if (!current()) return false; request.assertCurrent(); return open(request) },
      ...(openFilter ? { openFilter: (request: SheetPivotTableFilterUiRequest) => {
        if (!current()) return false; request.assertCurrent(); return openFilter(request)
      } } : {}),
    })
    const bindings = this.pivotTableUiBindings
    const binding = { dispose() { mounted = false; owner.dispose(); bindings.delete(binding) } }
    bindings.add(binding)
    return binding
  }
  executePivotTableUiCommand(id: SheetPivotTableUiCommandId, params: SheetPivotTableUiInput = {}): Promise<boolean> {
    const source = this.model(), api = this.api, guard = workbookCommandGuard(params)
    const data = sheetPivotTableUiInput(params), signature = workbookCommandParamsSignature(params)
    const input = bindWorkbookCommandGuard({ ...data, unitId: this.id }, () => {
      guard?.(); sheetPivotTableUiInput(params)
      if (this.released || api.isDisposed || api.getWorkbookModel(this.id) !== source || workbookCommandParamsSignature(params) !== signature) {
        throw new RangeError('透视表界面命令的 Facade、参数或工作簿已释放或替换。')
      }
    })
    return api.executeCommand<SheetPivotTableUiInput, boolean>(id, input)
  }
  /** Open the active worksheet's protection list, new rule, or a live rule by identity. */
  openPermissionPanel(params: Omit<SheetPermissionPanelInput, 'unitId'> = {}): boolean {
    const source = this.model(), api = this.api, guard = workbookCommandGuard(params)
    const data = sheetPermissionPanelInput(params), signature = workbookCommandParamsSignature(data)
    if (data.unitId !== undefined && data.unitId !== this.id) return false
    const input = bindWorkbookCommandGuard({ ...data, unitId: this.id }, () => {
      guard?.()
      if (this.released || api.isDisposed || api.getWorkbookModel(this.id) !== source
        || workbookCommandParamsSignature(sheetPermissionPanelInput(params)) !== signature) {
        throw new RangeError('保护侧栏的 Facade、参数或工作簿已更改。')
      }
    })
    return api.executeCommandSync<SheetPermissionPanelInput, boolean>(SHEET_PERMISSION_OPEN_PANEL, input)
  }
  /** Open group settings on the active worksheet, optionally anchored to a specific sparkline. */
  openSparklinePanel(params: Omit<SheetSparklineUiInput, 'unitId'> = {}): boolean {
    return this.executeSparklineUiCommand(SHEET_SPARKLINE_OPEN_PANEL, params)
  }
  openSparklineSelector(params: Omit<SheetSparklineUiInput, 'unitId' | 'primary' | 'groupId'> = {}): boolean {
    return this.executeSparklineUiCommand(SHEET_SPARKLINE_OPEN_SELECTOR, params)
  }
  private executeSparklineUiCommand(command: SheetSparklineUiCommand, params: SheetSparklineUiInput): boolean {
    const model = this.model(), api = this.api, guard = workbookCommandGuard(params)
    const data = sheetSparklineUiInput(params), signature = workbookCommandParamsSignature(data)
    if (data.unitId !== undefined && data.unitId !== this.id) return false
    const input = bindWorkbookCommandGuard({ ...data, unitId: this.id }, () => {
      guard?.()
      if (this.released || api.isDisposed || api.getWorkbookModel(this.id) !== model
        || workbookCommandParamsSignature(sheetSparklineUiInput(params)) !== signature) {
        throw new RangeError('迷你图入口的 Facade、参数或工作簿已更改。')
      }
    })
    return api.executeCommandSync<SheetSparklineUiInput, boolean>(command, input)
  }
  /** Choose fields on the active table, pivot table or pivot chart in a mounted workbook view. */
  openSlicerInsertDialog(params: Omit<SheetSlicerUiInput, 'unitId'> = {}): boolean {
    const source = this.model(), api = this.api, guard = workbookCommandGuard(params)
    const data = sheetSlicerUiInput(params), guardInput = captureSheetSlicerUiInput(params)
    if (data.unitId !== undefined && data.unitId !== this.id) return false
    const input = bindWorkbookCommandGuard({ ...data, unitId: this.id }, () => {
      guard?.()
      guardInput()
      if (this.released || api.isDisposed || api.getWorkbookModel(this.id) !== source) {
        throw new RangeError('切片器入口的 Facade、参数或工作簿已更改。')
      }
    })
    return api.executeCommandSync<SheetSlicerUiInput, boolean>(SHEET_SLICER_INSERT_DIALOG, input)
  }
  /** Open the existing report through the same command as the Canvas selection. */
  openPivotTablePanel(pivotTableId: string, options: Omit<SheetPivotTableUiInput, 'unitId' | 'pivotTableId'> = {}): Promise<boolean> {
    return this.executePivotTableUiCommand(SHEET_PIVOT_TABLE_UI_COMMANDS.openPanel, { ...sheetPivotTableUiInput(options), pivotTableId })
  }
  private get api(): OfficeStudio {
    if (this.released) throw new Error('Workbook facade has been disposed')
    return this.studio
  }
  getName(): string { return this.model().name }
  getNativeProtection(): NativeWorkbookProtection | undefined {
    const model = this.model(); for (const sheet of model.sheets) this.api.assertCanViewWorksheet(this.id, sheet.id)
    return model.nativeProtection ? cloneModel(model.nativeProtection) : undefined
  }
  getNativeWorkbookWindows(): NativeWorkbookWindow[] {
    const model = this.model()
    for (const sheet of model.sheets) this.api.assertCanViewWorksheet(this.id, sheet.id)
    return workbookWindows(model)
  }
  setNativeWorkbookWindows(windows: readonly NativeWorkbookWindow[]): boolean {
    this.model()
    return this.api.executeCommandSync<WorkbookWindowsInput, boolean>(WORKBOOK_WINDOW_COMMANDS.set, { unitId: this.id, windows })
  }
  protectStructure(password = ''): Promise<boolean> {
    this.model(); return this.api.executeCommand(WORKBOOK_NATIVE_PROTECTION_COMMANDS.protect, withSheetProtectionPassword({ unitId: this.id }, password))
  }
  unprotectStructure(password = ''): Promise<boolean> {
    this.model(); return this.api.executeCommand(WORKBOOK_NATIVE_PROTECTION_COMMANDS.unprotect, withSheetProtectionPassword({ unitId: this.id }, password))
  }
  protectWindows(password = ''): Promise<boolean> {
    this.model(); return this.api.executeCommand(WORKBOOK_NATIVE_PROTECTION_COMMANDS.protect, withSheetProtectionPassword({ unitId: this.id, target: 'windows' }, password))
  }
  unprotectWindows(password = ''): Promise<boolean> {
    this.model(); return this.api.executeCommand(WORKBOOK_NATIVE_PROTECTION_COMMANDS.unprotect, withSheetProtectionPassword({ unitId: this.id, target: 'windows' }, password))
  }
  protectRevisions(password = ''): Promise<boolean> {
    this.model(); return this.api.executeCommand(WORKBOOK_NATIVE_PROTECTION_COMMANDS.protect, withSheetProtectionPassword({ unitId: this.id, target: 'revisions' }, password))
  }
  unprotectRevisions(password = ''): Promise<boolean> {
    this.model(); return this.api.executeCommand(WORKBOOK_NATIVE_PROTECTION_COMMANDS.unprotect, withSheetProtectionPassword({ unitId: this.id, target: 'revisions' }, password))
  }
  getNativeWorkbookRevisions(): WorkbookRevisionRow[] {
    this.model()
    return this.api.executeCommandSync<{ unitId: string }, WorkbookRevisionRow[]>(WORKBOOK_REVISION_COMMANDS.list, { unitId: this.id })
  }
  reviewNativeWorkbookRevision(input: Omit<WorkbookRevisionInput, 'unitId'>): boolean {
    this.model()
    return this.api.executeCommandSync<WorkbookRevisionInput, boolean>(WORKBOOK_REVISION_COMMANDS.decide, { ...input, unitId: this.id })
  }
  async insertChartSheet(info: ChartInfo, options: { name?: string; index?: number } = {}): Promise<FWorksheet> {
    this.model()
    const sheetId = await this.api.executeCommand<InsertChartSheetCommandInput, string>(INSERT_CHART_SHEET_COMMAND,
      { unitId: this.id, chart: cloneModel(info), name: options.name, index: options.index })
    if (!sheetId || !this.model().sheets.some(sheet => sheet.id === sheetId && readChartSheet(sheet))) throw new Error('图表工作表未能创建。')
    return new FWorksheet(this.api, this.id, sheetId)
  }
  getOutputPermissions(): WorkbookOutputPermissions { return this.api.getWorkbookOutputPermissions(this.id) }
  getProtectionPermissions(): WorkbookProtectionPermissions { return this.api.getWorkbookProtectionPermissions(this.id) }
  setProtectionPermissions(permissions: Partial<WorkbookProtectionPermissions>): this { this.api.setWorkbookProtectionPermissions(this.id, permissions); return this }
  setOutputPermissions(permissions: Partial<WorkbookOutputPermissions>): this { this.api.setWorkbookOutputPermissions(this.id, permissions); return this }
  updatePrintConfig(config: PublicSheetPrintLayoutInput): this {
    this.api.executeCommandSync(SHEET_PRINT_COMMANDS.updateLayout, { unitId: this.id, layoutConfig: config }); return this
  }
  updatePrintRenderConfig(config: Partial<SheetPrintRenderConfig>): this {
    this.api.executeCommandSync(SHEET_PRINT_COMMANDS.updateRender, { unitId: this.id, renderConfig: config }); return this
  }
  print(): void { void this.api.executeCommandSync(SHEET_PRINT_COMMANDS.print, { unitId: this.id }) }
  async openPrintDialog(): Promise<boolean> { return await this.api.executeCommand<{ unitId: string }, boolean>(SHEET_PRINT_COMMANDS.open, { unitId: this.id }) }
  closePrintDialog(): void { void this.api.executeCommandSync(SHEET_PRINT_COMMANDS.cancel, { unitId: this.id }) }
  saveScreenshotToClipboard(): Promise<boolean> { return requestSheetPrintClipboardScreenshot(this.api, this.id) }
  getTableInfo(tableId: string): SheetTableInfoWithUnitId | undefined {
    const table = this.model().tables?.find(table => table.id === tableId)
    if (!table) return undefined
    this.api.assertCanViewWorksheet(this.id, table.sheetId); this.api.assertCanViewRange(this.id, table.sheetId, table.range)
    return sheetTableInfo(table, this.id)
  }
  getTableInfoByName(tableName: string): SheetTableInfoWithUnitId | undefined {
    const table = this.model().tables?.find(table => table.name === tableName)
    return table ? this.getTableInfo(table.id) : undefined
  }
  getTableList(): SheetTableInfoWithUnitId[] { return (this.model().tables ?? []).map(table => this.getTableInfo(table.id)!) }
  async addTable(subUnitId: string, tableName: string, rangeInfo: SheetTableConfigRange, tableId?: string, options?: SheetTablePublicOptions): Promise<string | undefined> {
    const workbook = this.model(), sheet = this.getSheetBySheetId(subUnitId)
    if (!sheet || !isSheetTablePublicName(workbook, tableName)) return undefined
    const id = tableId ?? randomId('table')
    return await sheet.addTable(tableName, rangeInfo, id, options) ? id : undefined
  }
  async setTableFilter(tableId: string, column: number, filter: SheetTablePublicFilter | undefined): Promise<boolean> {
    const table = this.getTableInfo(tableId)
    return table ? this.getSheetBySheetId(table.subUnitId)!.setTableFilter(tableId, column, filter) : false
  }
  async removeTable(tableId: string): Promise<boolean> {
    const table = this.getTableInfo(tableId)
    return table ? this.getSheetBySheetId(table.subUnitId)!.removeTable(tableId) : false
  }
  getDefaultStyle(): SheetStyleSource { return cloneModel(this.model().defaultStyle ?? null) }
  addStyles(styles: Record<string, SheetStyleInput>): void {
    this.model(); this.api.executeCommandSync(SHEET_STYLE_CATALOG_COMMANDS.add, { unitId: this.id, styles })
  }
  removeStyles(styleKeys: string[]): void {
    this.model(); this.api.executeCommandSync(SHEET_STYLE_CATALOG_COMMANDS.remove, { unitId: this.id, styleKeys })
  }
  getWatermark(): SheetWatermarkModel | undefined {
    const model = this.model(); for (const sheet of model.sheets) this.api.assertCanViewWorksheet(this.id, sheet.id)
    return model.watermark ? cloneModel(model.watermark) : undefined
  }
  setWatermark(watermark: SheetWatermarkModel): this {
    this.api.executeCommandSync(SHEET_WATERMARK_COMMANDS.set, { unitId: this.id, watermark: normalizeSheetWatermark(watermark) }); return this
  }
  addWatermark(type: 'text', config: Partial<SheetWatermarkTextConfig>): this
  addWatermark(type: 'image', config: Partial<SheetWatermarkImageConfig>): this
  addWatermark(type: 'text' | 'image', config: Partial<SheetWatermarkTextConfig> | Partial<SheetWatermarkImageConfig>): this {
    if (type !== 'text' && type !== 'image') throw new TypeError('Unknown watermark type')
    return this.setWatermark(createSheetWatermark(type, config))
  }
  deleteWatermark(): this { this.api.executeCommandSync(SHEET_WATERMARK_COMMANDS.remove, { unitId: this.id }); return this }
  getRegisteredRangeThemes(): string[] { return [...SHEET_BUILTIN_RANGE_THEME_NAMES] }
  getCustomRangeThemes(): string[] { return Object.keys(this.model().rangeThemes ?? {}) }
  createRangeThemeStyle(name: string, options?: Omit<SheetRangeThemeStyleJson, 'name'>): RangeThemeStyle { return new RangeThemeStyle(name, options) }
  getRangeThemeStyle(name: string): RangeThemeStyle | null {
    const style = sheetRangeThemeByName(name, this.model())
    return style ? new RangeThemeStyle(style.name, sheetRangeThemeToJson(style)) : null
  }
  registerRangeTheme(style: RangeThemeStyle): void {
    if (!(style instanceof RangeThemeStyle)) throw new TypeError('请提供 RangeThemeStyle 配置。')
    const model = this.model(), expectedRevision = this.api.getWorkbookRevision(this.id)
    const expectedHistoryGeneration = this.api.editor.history.captureSavepoint(this.id).generation, userId = this.api.currentUserId
    const rangeThemeStyleJson = style.toJson()
    if (this.api.isDisposed || this.api.getWorkbookModel(this.id) !== model || this.api.getWorkbookRevision(this.id) !== expectedRevision
      || this.api.editor.history.captureSavepoint(this.id).generation !== expectedHistoryGeneration || this.api.currentUserId !== userId) {
      throw new Error('工作簿内容或历史已更改，请重新配置范围主题。')
    }
    this.api.executeCommandSync(SHEET_RANGE_THEME_COMMANDS.register, { unitId: this.id, rangeThemeStyleJson, expectedRevision, expectedHistoryGeneration })
  }
  unregisterRangeTheme(name: string): void { this.api.executeCommandSync(SHEET_RANGE_THEME_COMMANDS.unregister, { unitId: this.id, themeName: name }) }
  setDefaultStyle(style: SheetStyleInput): this {
    this.api.executeCommandSync(SHEET_DEFAULT_STYLE_COMMANDS.workbook, { unitId: this.id, style })
    return this
  }
  getCalculationMode(): 'automatic' | 'manual' { return this.model().calculationMode ?? 'automatic' }
  getCalculationSettings(): import('../domain/workbook-calculation.ts').IWorkbookCalculationSettings {
    return normalizeWorkbookCalculationSettings(this.model().calculationSettings)
  }
  setCalculationSettings(settings: import('../domain/workbook-calculation.ts').IWorkbookCalculationSettings): boolean {
    return this.api.executeCommandSync('sheet.command.set-workbook-calculation-settings', { unitId: this.id, settings })
  }
  setCalculationMode(mode: 'automatic' | 'manual'): this {
    this.api.executeCommandSync('sheet.command.set-calculation-mode', { unitId: this.id, mode })
    return this
  }
  recalculate(): this {
    this.api.executeCommandSync('sheet.command.recalculate-workbook', { unitId: this.id })
    return this
  }
  async waitForCalculation(timeoutMs?: number): Promise<void> { await this.api.waitForWorkbookFormulas(this.id, { timeoutMs }) }
  setName(name: string): this {
    this.api.executeCommandSync('sheet.command.set-workbook-name', { unitId: this.id, name })
    return this
  }
  save(): WorkbookModel {
    for (const sheet of this.model().sheets) this.api.assertCanViewWorksheet(this.id, sheet.id)
    const snapshot = this.api.applyInstanceSheetWatermark(this.api.workbookWithSheetZoom(captureOfficeEmbedSnapshot(this.api, this.model()).model))
    snapshot.modified = false
    this.api.markSaved('workbook', this.id)
    return snapshot
  }
  getExternalWorkbookLinks(): ReturnType<typeof externalWorkbookLinkSummaries> {
    const model = this.model()
    this.api.assertContentReadAllowed(this.id)
    if (!model.sheets.some(sheet => canViewWorksheetProtection(sheet, this.api.currentUserId))) throw new Error('无权查看此工作簿的链接。')
    return externalWorkbookLinkSummaries(model)
  }
  openExternalWorkbookLinks(): boolean {
    return this.api.executeCommandSync(WORKBOOK_EXTERNAL_LINK_COMMANDS.open, { unitId: this.id })
  }
  changeExternalWorkbookLink(change: ExternalWorkbookLinkChange, selection?: File | readonly File[], signal?: AbortSignal): Promise<boolean> {
    const runtime = selection instanceof File ? { file: selection, signal } : { files: selection, signal }
    return this.api.executeCommand(WORKBOOK_EXTERNAL_LINK_COMMANDS.change, bindExternalWorkbookLinkRuntime({ ...change, unitId: this.id }, runtime))
  }

  getSnapshot(): UniverWorkbookData {
    for (const sheet of this.model().sheets) this.api.assertCanViewWorksheet(this.id, sheet.id)
    const workbook = this.api.workbookWithSheetZoom(captureOfficeEmbedSnapshot(this.api, this.model()).model)
    for (const sheet of workbook.sheets) assertSparklineReadPermission(sheet, readSparklineGroups(sheet).flatMap(group => group.targetRanges), this.api.currentUserId)
    for (const sheet of workbook.sheets) new FWorksheet(this.api, this.id, sheet.id).getDimensionOutlines()
    return this.api.applyInstanceSheetWatermark(workbookToPublicSnapshot(workbook))
  }
  savePublicSnapshot(): UniverWorkbookData {
    const snapshot = this.getSnapshot()
    snapshot.modified = false
    this.api.markSaved('workbook', this.id)
    return snapshot
  }
  undo(): this { this.api.undo('workbook', this.id); return this }
  redo(): this { this.api.redo('workbook', this.id); return this }
  getActiveSheet(): FWorksheet | null {
    const sheet = this.model().sheets.find((item) => item.id === this.model().activeSheetId)
    return sheet ? new FWorksheet(this.api, this.id, sheet.id) : null
  }
  getActiveRange(): FRange | null { return this.getActiveSheet()?.getActiveRange() ?? null }
  getActiveRangeList(): FRange[] { return this.getActiveSheet()?.getActiveRangeList() ?? [] }
  getActiveCell(): FRange | null { return this.getActiveSheet()?.getActiveCell() ?? null }
  getSheets(): FWorksheet[] { return this.model().sheets.map((sheet) => new FWorksheet(this.api, this.id, sheet.id)) }
  getSheetBySheetId(sheetId: string): FWorksheet | null {
    return this.model().sheets.some((sheet) => sheet.id === sheetId) ? new FWorksheet(this.api, this.id, sheetId) : null
  }
  getSheetByName(name: string): FWorksheet | null {
    const sheet = this.model().sheets.find((item) => item.name === name)
    return sheet ? new FWorksheet(this.api, this.id, sheet.id) : null
  }
  setActiveSheet(sheet: FWorksheet | string): FWorksheet {
    const id = typeof sheet === 'string' ? sheet : sheet.getSheetId()
    const target = this.model().sheets.find(item => item.id === id)
    if (!target) throw new Error(`Worksheet not found: ${id}`)
    this.api.assertCanViewWorksheet(this.id, id)
    if (target.visible === false) throw new Error('工作表已隐藏，请先取消隐藏再激活。')
    if (!this.api.executeCommandSync('sheet.operation.set-active-sheet', { unitId: this.id, subUnitId: id, activateUnit: true })) {
      throw new Error(`Worksheet activation was canceled: ${id}`)
    }
    return new FWorksheet(this.api, this.id, id)
  }
  navigateToSheetHyperlink(hyperlink: string): this {
    const user = this.api.currentUserId
    const resolve = () => parseSheetHyperlinkTarget(hyperlink, this.model(), id => this.api.getWorkbookModel(id))
    const target = resolve()
    if (!target || target.type !== 'internal') throw new Error('Invalid internal worksheet hyperlink')
    const destinationId = target.unitId ?? this.id
    const destination = destinationId === this.id ? this : new FWorkbook(this.api, destinationId)
    const select = sheetHyperlinkTargetIncludesSelection(hyperlink)
    const captureRange = () => {
      const sheet = destination.model().sheets.find(candidate => candidate.id === target.sheetId)
      if (!sheet || sheet.visible === false || this.api.currentUserId !== user) throw new Error('Worksheet hyperlink target is unavailable')
      this.api.assertCanViewWorksheet(destinationId, sheet.id)
      if (!select) return
      const range = expandSheetMergedCommandRange(sheet, target.range)
      this.api.assertCanViewRange(destinationId, sheet.id, range)
      return range
    }
    const before = captureRange()
    destination.setActiveSheet(target.sheetId)
    const current = resolve()
    if (this.api.activeWorkbookId !== destinationId || destination.model().activeSheetId !== target.sheetId
      || current?.type !== 'internal' || (current.unitId ?? this.id) !== destinationId || current.sheetId !== target.sheetId
      || current.definedNameId !== target.definedNameId || !sheetRangesEqual(current.range, target.range)) {
      throw new Error('Worksheet hyperlink target changed during navigation')
    }
    const range = captureRange()
    if (range && before) {
      if (!sheetRangesEqual(range, before)) throw new Error('Worksheet hyperlink merge changed during navigation')
      this.api.setSelection(destinationId, target.sheetId, {
        startRow: range.startRow, startColumn: range.startCol, endRow: range.endRow, endColumn: range.endCol,
      })
    }
    return this
  }
  getUrlOfDefineName(name: string): string {
    const url = sheetDefinedNameHyperlink(this.model(), name)
    if (!url) throw new Error(`Defined name not found or not a worksheet range: ${name}`)
    return url
  }
  parseSheetHyperlink(hyperlink: string): { type: 'gid' | 'range' | 'rangeid' | 'url' | 'invalid'; name: string; url: string;
    searchObj: { gid: string; range: string; rangeid: string; unitid: string } | null } {
    const target = parseSheetHyperlinkTarget(hyperlink, this.model(), id => this.api.getWorkbookModel(id))
    if (!hyperlink.startsWith('#')) return { type: target?.type === 'external' ? 'url' : 'invalid', name: hyperlink, url: hyperlink, searchObj: null }
    const params = new URLSearchParams(hyperlink.slice(1))
    const searchObj = { gid: params.get('gid') ?? '', range: params.get('range') ?? '', rangeid: params.get('rangeid') ?? '', unitid: params.get('unitid') ?? '' }
    if (!target || target.type !== 'internal') return { type: 'invalid', name: '#REF!', url: hyperlink, searchObj }
    const model = target.definedNameId ? this.api.getWorkbookModel(target.unitId ?? this.id) : undefined
    const definition = model && target.definedNameId ? sheetNameDestinations(model)
      .hyperlink(target.definedNameId, target.definedNameScopeId ?? model.activeSheetId) : undefined
    return { type: target.definedNameId ? 'rangeid' : searchObj.range || !hyperlink.includes('=') ? 'range' : 'gid',
      name: target.definedNameId ? definition?.expression ?? '#REF!'
        : searchObj.range || !hyperlink.includes('=') ? `'${target.sheetName.replace(/'/g, "''")}'!${formatProtectionRange(target.range)}` : target.sheetName,
      url: hyperlink, searchObj }
  }
  insertSheet(sheetName?: string, options: { index?: number; sheet?: Partial<SpreadsheetSheet> } = {}): FWorksheet {
    const sheet = { ...(options.sheet ?? {}), id: options.sheet?.id ?? randomId('sheet') }
    const changed = this.api.executeCommandSync('sheet.command.insert-sheet', { unitId: this.id, name: sheetName, index: options.index, sheet })
    if (!changed || !this.api.getWorkbookModel(this.id)?.sheets.some(item => item.id === sheet.id)) throw new Error('工作表插入未完成。')
    return new FWorksheet(this.api, this.id, sheet.id)
  }
  deleteSheet(sheet: FWorksheet | string): boolean {
    const id = typeof sheet === 'string' ? sheet : sheet.getSheetId()
    if (typeof sheet !== 'string' && sheet.getWorkbook().getId() !== this.id) throw new Error('工作表必须属于当前工作簿。')
    if (!this.model().sheets.some(item => item.id === id)) return false
    return this.api.executeCommandSync('sheet.command.remove-sheet', { unitId: this.id, subUnitId: id })
  }
  getNumSheets(): number { return this.model().sheets.length }

  duplicateSheet(sheet: FWorksheet | string): FWorksheet {
    const sourceSheetId = typeof sheet === 'string' ? sheet : sheet.getSheetId()
    if (typeof sheet !== 'string' && sheet.getWorkbook().getId() !== this.id) throw new Error('工作表必须属于当前工作簿。')
    const targetSheetId = randomId('sheet')
    const changed = this.api.executeCommandSync('sheet.command.copy-sheet', { unitId: this.id, subUnitId: sourceSheetId, targetSheetId })
    if (!changed || !this.api.getWorkbookModel(this.id)?.sheets.some(item => item.id === targetSheetId)) throw new Error('工作表复制未完成。')
    return new FWorksheet(this.api, this.id, targetSheetId)
  }
  duplicateActiveSheet(): FWorksheet {
    const sheet = this.getActiveSheet()
    if (!sheet) throw new Error('当前没有活动工作表。')
    return this.duplicateSheet(sheet)
  }
  copySheet(sheet: FWorksheet | string): FWorksheet { return this.duplicateSheet(sheet) }

  async addPivotTable(
    sourceInfo: PivotTableSourceInfo,
    positionType: PositionTypeEnum | string = PositionTypeEnum.Existing,
    anchorCellInfo: PivotTableAnchorInfo,
  ): Promise<FPivotTable> {
    if (!sourceInfo || !anchorCellInfo) throw new TypeError('Pivot source and anchor are required')
    if (positionType !== PositionTypeEnum.Existing && positionType !== PositionTypeEnum.New) throw new Error(`Unsupported pivot table position: ${positionType}`)
    const pivotTableId = randomId('pivot')
    const commandId = positionType === PositionTypeEnum.New ? PIVOT_TABLE_COMMANDS.addOnNewSheet : 'sheet.command.add-pivot-table'
    const { sheetName, ...anchor } = normalizePivotAnchorInfo(anchorCellInfo, this.id)
    const changed = await this.api.executeCommand(commandId, {
      unitId: this.id,
      pivotTableId,
      source: normalizePivotSourceInfo(sourceInfo, this.id),
      anchor,
      ...(sheetName === undefined ? {} : { sheetName }),
    })
    if (!changed) throw new Error('数据透视表未创建。')
    return new FPivotTable(this.api, this.id, pivotTableId)
  }

  getPivotTables(): FPivotTable[] {
    return (this.model().pivotTables ?? []).map((pivot) => new FPivotTable(this.api, this.id, pivot.id))
  }

  getPivotTableById(pivotTableId: string): FPivotTable | undefined {
    return this.model().pivotTables?.some(pivot => pivot.id === pivotTableId) ? new FPivotTable(this.api, this.id, pivotTableId) : undefined
  }

  getPivotChartById(pivotChartId: string): FSheetPivotChart | null {
    const chart = this.model().charts?.find(candidate => candidate.id === pivotChartId && (candidate.ownedPivot || candidate.pivotTableId))
    return chart ? new FSheetPivotChart(this.api, this.id, chart.id) : null
  }

  getPivotCharts(): FSheetPivotChart[] {
    return (this.model().charts ?? []).filter(chart => chart.ownedPivot || chart.pivotTableId)
      .map(chart => new FSheetPivotChart(this.api, this.id, chart.id))
  }

  getSlicers(): FSheetSlicer[] {
    return this.getSheets().flatMap(sheet => sheet.getSlicers())
  }

  getSlicer(slicerId: string): FSheetSlicer | null {
    return this.model().slicers?.some(view => view.id === slicerId && view.type === 'slicer') ? new FSheetSlicer(this.api, this.id, slicerId) : null
  }
  getSlicerById(slicerId: string): FSheetSlicer | null { return this.getSlicer(slicerId) }
  getTimelines(): FSheetTimeline[] { return this.getSheets().flatMap(sheet => sheet.getTimelines()) }
  getTimeline(timelineId: string): FSheetTimeline | null {
    return this.model().slicers?.some(view => view.id === timelineId && view.type === 'timeline') ? new FSheetTimeline(this.api, this.id, timelineId) : null
  }
  getTimelineById(timelineId: string): FSheetTimeline | null { return this.getTimeline(timelineId) }
  getSlicerStyleNames(): string[] { return listSlicerStyleNames(this.model(), 'slicer') }
  getTimelineStyleNames(): string[] { return listSlicerStyleNames(this.model(), 'timeline') }
  /** Local mixed drawing API for Canvas and property panels. */
  getSlicerControls(): FSheetSlicer[] { return this.getSheets().flatMap(sheet => sheet.getSlicerControls()) }
  getSlicerControl(controlId: string): FSheetSlicer | null {
    return this.model().slicers?.some(view => view.id === controlId) ? new FSheetSlicer(this.api, this.id, controlId) : null
  }

  getPivotTableByCell(subUnitId: string, row: number, col: number): FPivotTable | null
  getPivotTableByCell(unitId: string, subUnitId: string, row: number, col: number): FPivotTable | null
  getPivotTableByCell(unitIdOrSheetId: string, subUnitIdOrRow: string | number, rowOrCol: number, col?: number): FPivotTable | null {
    const sheetId = col == null ? unitIdOrSheetId : String(subUnitIdOrRow)
    const row = col == null ? Number(subUnitIdOrRow) : rowOrCol
    const column = col ?? rowOrCol
    if (col != null && unitIdOrSheetId !== this.id) return null
    const pivot = getPivotTableAtCell(this.model(), sheetId, row, column)
    return pivot ? new FPivotTable(this.api, this.id, pivot.id) : null
  }

  getDefinedName(name: string): FDefinedName | null {
    this.api.assertContentReadAllowed(this.id)
    const model = this.model(), lower = name.toLowerCase()
    const local = readFormulaDefinedNames(model).some(item => item.owner === model.activeSheetId && item.name.toLowerCase() === lower)
    const scope = local ? model.activeSheetId : SHEET_NAME_WORKBOOK_SCOPE
    const entry = readableSheetNames(this.api, this.id).find(item => item.name.toLowerCase() === lower && item.localSheetId === scope)
    return entry ? new FDefinedName(this.api, this.id, entry.id) : null
  }
  getDefinedNames(): FDefinedName[] { return readableSheetNames(this.api, this.id).map(entry => new FDefinedName(this.api, this.id, entry.id)) }
  newDefinedNameBuilder() { this.model(); return new FDefinedNameBuilder(this.api, this.id) }
  insertDefinedNameBuilder(param: SheetDefinedName) {
    if (param.unitId !== this.id || !this.api.executeCommandSync(SHEET_DEFINED_NAME_COMMANDS.insert, param)) throw new Error('无法新建定义名称。')
  }
  updateDefinedNameBuilder(param: SheetDefinedName) {
    if (param.unitId !== this.id || !this.api.executeCommandSync(SHEET_DEFINED_NAME_COMMANDS.set, param)) throw new Error('无法修改定义名称。')
  }
  insertDefinedName(name: string, formulaOrRefString: string) {
    this.insertDefinedNameBuilder(this.newDefinedNameBuilder().setName(name).setRef(formulaOrRefString).build())
    return this
  }
  deleteDefinedName(name: string) { return this.getDefinedName(name)?.delete() ?? false }
  showDefinedNameSidebar(open = true) {
    return this.api.executeCommandSync<unknown, boolean>(SHEET_DEFINED_NAME_COMMANDS.sidebar, { unitId: this.id, value: open ? 'open' : 'close' })
  }

  private model(): WorkbookModel {
    const model = this.api.getWorkbookModel(this.id)
    if (!model) throw new Error(`Workbook not found: ${this.id}`)
    return model
  }
}

const worksheetOwners = new WeakMap<FWorksheet, OfficeStudio>()
export class FWorksheet {
  getLegacyQueryTables(): SheetLegacyQueryTarget[] {
    return this.api.executeCommandSync(SHEET_LEGACY_QUERY_COMMANDS.read, { unitId: this.unitId, sheetId: this.id })
  }
  refreshLegacyQueryTable(name: string, signal?: AbortSignal): Promise<boolean> {
    return this.api.executeCommand<SheetLegacyQueryRefreshInput, boolean>(SHEET_LEGACY_QUERY_COMMANDS.refresh,
      withLegacyQuerySignal({ unitId: this.unitId, sheetId: this.id, name }, signal))
  }
  /** Open the legacy note editor owned by this workbook's current host. */
  openCellNote(row: number, col: number): boolean {
    return this.api.executeCommandSync(SHEET_CELL_NOTE_COMMANDS.open, { unitId: this.unitId, sheetId: this.id, row, col })
  }
  getCellNote(row: number, col: number): SheetCellNote | undefined {
    return this.api.executeCommandSync(SHEET_CELL_NOTE_COMMANDS.read, { unitId: this.unitId, sheetId: this.id, row, col })
  }
  setCellNote(row: number, col: number, change: SheetCellNoteChange): boolean {
    return this.api.executeCommandSync(SHEET_CELL_NOTE_COMMANDS.set, { unitId: this.unitId, sheetId: this.id, row, col, change })
  }
  removeCellNote(row: number, col: number): boolean {
    return this.api.executeCommandSync(SHEET_CELL_NOTE_COMMANDS.remove, { unitId: this.unitId, sheetId: this.id, row, col })
  }
  /** Native XLSX discussion, distinct from legacy Notes and server discussions. */
  getCellThread(row: number, col: number): SheetCellThread | undefined {
    return this.api.executeCommandSync(SHEET_CELL_THREAD_COMMANDS.read, { unitId: this.unitId, sheetId: this.id, row, col })
  }
  openCellThread(row: number, col: number): boolean {
    return this.api.executeCommandSync(SHEET_CELL_THREAD_COMMANDS.open, { unitId: this.unitId, sheetId: this.id, row, col })
  }
  changeCellThread(row: number, col: number, change: SheetCellThreadChange): boolean {
    return this.api.executeCommandSync(SHEET_CELL_THREAD_COMMANDS.change, { unitId: this.unitId, sheetId: this.id, row, col, change })
  }
  /** Native file protection is separate from per-user permissions. */
  getNativeProtection(): NativeSheetProtection | undefined {
    const value = this.api.getWorkbookModel(this.unitId)?.sheets.find(sheet => sheet.id === this.id)?.nativeProtection
    this.api.assertCanViewWorksheet(this.unitId, this.id)
    return value ? cloneModel(value) : undefined
  }
  getNativeEditableRanges(): NativeSheetEditableRange[] {
    this.api.assertCanViewWorksheet(this.unitId, this.id)
    const rules = this.api.getWorkbookModel(this.unitId)?.sheets.find(sheet => sheet.id === this.id)?.nativeEditableRanges ?? []
    return cloneModel(rules.filter(rule => rule.ranges.every(range => {
      try { this.api.assertCanViewRange(this.unitId, this.id, range); return true } catch { return false }
    })))
  }
  changeNativeEditableRange(change: NativeEditableRangeChange, password = ''): Promise<boolean> {
    return this.api.executeCommand(NATIVE_EDITABLE_RANGE_COMMANDS.change,
      withSheetProtectionPassword({ unitId: this.unitId, sheetId: this.id, change }, password))
  }
  unlockNativeEditableRange(name: string, password: string): Promise<boolean> {
    return this.api.executeCommand(NATIVE_EDITABLE_RANGE_COMMANDS.unlock,
      withSheetProtectionPassword({ unitId: this.unitId, sheetId: this.id, name }, password))
  }
  protectSheet(password = '', flags: NativeSheetProtection['flags'] = {}): Promise<boolean> {
    return this.api.executeCommand(SHEET_NATIVE_PROTECTION_COMMANDS.protect,
      withSheetProtectionPassword({ unitId: this.unitId, sheetId: this.id, flags }, password))
  }
  unprotectSheet(password = ''): Promise<boolean> {
    return this.api.executeCommand(SHEET_NATIVE_PROTECTION_COMMANDS.unprotect,
      withSheetProtectionPassword({ unitId: this.unitId, sheetId: this.id }, password))
  }

  private readonly api: OfficeStudio
  readonly unitId: string
  readonly id: string

  constructor(api: OfficeStudio, unitId: string, id: string) {
    this.api = api
    this.unitId = unitId
    this.id = id
    worksheetOwners.set(this, api)
  }

  getUnitId(): string { return this.unitId }
  getSheetId(): string { return this.id }
  getWorkbook(): FWorkbook { return new FWorkbook(this.api, this.unitId) }
  getUrl(): string { return `#gid=${encodeURIComponent(this.id)}` }
  getSheetName(): string { return this.sheet().name }
  getSheetType(): 0 | 3 { return readChartSheet(this.sheet()) ? SHEET_TYPES.CHART : SHEET_TYPES.GRID }
  getPrimaryChart(): FChart | null {
    this.sheet()
    const primary = primaryChartForSheet(this.workbook(), this.id)
    return primary ? new FChart(this.api, this.unitId, primary.id) : null
  }
  zoom(zoomRatio: number): this {
    this.api.executeCommandSync(SHEET_ZOOM_COMMANDS.set, { unitId: this.unitId, subUnitId: this.id, zoomRatio })
    return this
  }
  getZoom(): number { this.api.assertCanViewWorksheet(this.unitId, this.id); return this.api.getWorksheetZoomRatio(this.unitId, this.id) }
  insertShape(input: SheetShapePublicCreateInput): FSheetShape | FConnectorShape | null {
    return insertWorksheetShape(this.api, this.unitId, this.id, input)
  }
  getShape(shapeId: string): FSheetShape | FConnectorShape | null { return getWorksheetShape(this.api, this.unitId, this.id, shapeId) }
  getShapes(): Array<FSheetShape | FConnectorShape> { return getWorksheetShapes(this.api, this.unitId, this.id) }
  getBackgroundImage(): UniverWorksheetBackgroundImage | null {
    this.api.assertCanViewWorksheet(this.unitId, this.id)
    const image = this.sheet().backgroundImage
    return image ? sheetBackgroundImageToPublic(image) : null
  }
  setBackgroundImage(source: string, imageSourceType: SheetImageSourceType = 'URL'): this {
    const backgroundImage = sheetBackgroundImageFromPublic({ source, imageSourceType })
    this.api.executeCommandSync(SHEET_IMAGE_COMMANDS.setBackground, { unitId: this.unitId, sheetId: this.id, backgroundImage })
    return this
  }
  async setBackgroundImageAsync(source: string | File, options: SheetImageAsyncOptions = {}): Promise<boolean> {
    return this.api.executeCommand(SHEET_IMAGE_COMMANDS.addBackground, { ...options, unitId: this.unitId, sheetId: this.id,
      ...(typeof source === 'string' ? { source } : { files: [source] }) })
  }
  deleteBackgroundImage(): this { this.api.executeCommandSync(SHEET_IMAGE_COMMANDS.deleteBackground, { unitId: this.unitId, sheetId: this.id }); return this }
  insertImage(source: string | File, column = 0, row = 0, offsetX = 0, offsetY = 0, options: SheetImageAsyncOptions = {}): Promise<boolean> {
    return insertWorksheetImage(this.api, this.unitId, this.id, source, column, row, offsetX, offsetY, options)
  }
  newOverGridImage(): FOverGridImageBuilder { this.sheet(); return new FOverGridImageBuilder(this.api, this.unitId, this.id) }
  insertImages(images: readonly (SheetFloatingImage | UniverSheetImageDrawing)[]): this {
    this.api.executeCommandSync(SHEET_IMAGE_COMMANDS.insertPrepared, { unitId: this.unitId, sheetId: this.id, images: preparedSheetImages(this.api, this.unitId, this.id, images) })
    return this
  }
  updateImages(images: readonly (SheetFloatingImage | UniverSheetImageDrawing)[]): this {
    this.api.executeCommandSync(SHEET_IMAGE_COMMANDS.updateBatch, { unitId: this.unitId, sheetId: this.id, images: preparedSheetImages(this.api, this.unitId, this.id, images) })
    return this
  }
  flipImages(imageIds: readonly string[], flipH: boolean, flipV: boolean): boolean {
    const drawings = imageIds.map(drawingId => ({ unitId: this.unitId, subUnitId: this.id, drawingId }))
    return this.api.executeCommandSync(FLIP_SHEET_DRAWINGS, { unitId: this.unitId, drawings, flipH, flipV })
  }
  resetImageSizes(imageIds: readonly string[]): boolean {
    return this.api.executeCommandSync(RESET_SHEET_IMAGE_SIZE, imageIds.map(drawingId => ({ unitId: this.unitId, subUnitId: this.id, drawingId })))
  }
  setImagePlacements(drawings: SheetDrawingPlacementInput['drawings']): boolean {
    return this.api.executeCommandSync(SET_SHEET_DRAWING_PLACEMENT, { unitId: this.unitId, subUnitId: this.id, drawings })
  }
  getImages(): FOverGridImage[] {
    const workbook = this.workbook(), sheet = this.sheet(workbook)
    return (sheet.images ?? []).filter(image => canViewSheetImage(this.api, workbook, sheet, image))
      .map(image => new FOverGridImage(this.api, this.unitId, this.id, image.id))
  }
  getImageById(id: string): FOverGridImage | null {
    const workbook = this.workbook(), sheet = this.sheet(workbook), image = sheet.images?.find(item => item.id === id)
    return image && canViewSheetImage(this.api, workbook, sheet, image) ? new FOverGridImage(this.api, this.unitId, this.id, id) : null
  }
  deleteImages(images: readonly FOverGridImage[]): this {
    if (images.some(image => image.getUnitId() !== this.unitId || image.getSubUnitId() !== this.id)) throw new Error('图片必须属于当前工作表。')
    this.api.executeCommandSync(SHEET_IMAGE_COMMANDS.remove, { unitId: this.unitId, sheetId: this.id, imageIds: images.map(image => image.getId()) })
    return this
  }
  alignImages(images: readonly FOverGridImage[], alignType: SheetImageAlignType): this {
    if (images.some(image => image.getUnitId() !== this.unitId || image.getSubUnitId() !== this.id)) throw new Error('图片必须属于当前工作表。')
    this.api.executeCommandSync(SHEET_IMAGE_ALIGN_OPERATIONS.align, { unitId: this.unitId, sheetId: this.id,
      drawings: images.map(image => ({ unitId: this.unitId, subUnitId: this.id, drawingId: image.getId() })), alignType })
    return this
  }
  groupDrawings(selection: readonly SheetDrawingRef[], groupId?: string): this {
    this.api.executeCommandSync(SHEET_DRAWING_GROUP_COMMAND_IDS.group, { unitId: this.unitId, sheetId: this.id,
      selection: selection.map(ref => ({ ...ref })), ...(groupId === undefined ? {} : { groupId }) })
    return this
  }
  ungroupDrawings(selection: readonly SheetDrawingRef[]): this {
    this.api.executeCommandSync(SHEET_DRAWING_GROUP_COMMAND_IDS.ungroup, { unitId: this.unitId, sheetId: this.id, selection: selection.map(ref => ({ ...ref })) })
    return this
  }
  transformDrawings(selection: readonly SheetDrawingRef[], transform: { frame?: SheetDrawingAffineGeometry; delta?: SheetDrawingMatrix }): this {
    this.api.executeCommandSync(SHEET_DRAWING_GROUP_COMMAND_IDS.transform, { ...transform, unitId: this.unitId, sheetId: this.id,
      selection: selection.map(ref => ({ ...ref })) })
    return this
  }
  arrangeDrawings(selection: readonly SheetDrawingRef[], arrangeType: SheetDrawingArrangeType | 0 | 1 | 2 | 3): this {
    this.api.executeCommandSync(SHEET_DRAWING_GROUP_COMMAND_IDS.arrange, { unitId: this.unitId, sheetId: this.id,
      selection: selection.map(ref => ({ ...ref })), arrangeType })
    return this
  }
  alignDrawings(selection: readonly SheetDrawingRef[], alignType: SheetDrawingAlignType): this {
    this.api.executeCommandSync(SHEET_DRAWING_GROUP_COMMAND_IDS.align, { unitId: this.unitId, sheetId: this.id,
      selection: selection.map(ref => ({ ...ref })), alignType })
    return this
  }
  moveDrawings(selection: readonly SheetDrawingRef[], direction: SheetDrawingMoveDirection, step: 1 | 10 = 1): this {
    this.api.executeCommandSync(SHEET_DRAWING_GROUP_COMMAND_IDS.move, { unitId: this.unitId, sheetId: this.id,
      selection: selection.map(ref => ({ ...ref })), direction, step })
    return this
  }
  removeDrawings(selection: readonly SheetDrawingRef[]): this {
    this.api.executeCommandSync(SHEET_DRAWING_GROUP_COMMAND_IDS.remove, { unitId: this.unitId, sheetId: this.id, selection: selection.map(ref => ({ ...ref })) })
    return this
  }
  saveCellImagesAsync(options: SaveCellImagesOptions = {}, ranges?: readonly FRange[]): Promise<boolean> {
    if (ranges?.some(range => range.getUnitId() !== this.unitId || range.getSheetId() !== this.id)) throw new Error('图片范围必须属于当前工作表。')
    return this.api.executeCommand(SHEET_IMAGE_COMMANDS.saveCell, { unitId: this.unitId, sheetId: this.id, saveConfig: sheetImageSaveConfig(options),
      ranges: ranges ? ranges.map(range => toCellRange(range.getRange())) : [{ startRow: 0, startCol: 0, endRow: 1_048_575, endCol: 16_383 }] })
  }
  getDefaultStyle(): SheetStyleSource { return cloneModel(this.sheet().defaultStyle ?? null) }
  setDefaultStyle(style: SheetStyleInput): this {
    this.api.executeCommandSync(SHEET_DEFAULT_STYLE_COMMANDS.worksheet, { unitId: this.unitId, subUnitId: this.id, defaultStyle: style })
    return this
  }
  getRowDefaultStyle(index: number, keepRaw = false): SheetStyleSource {
    return this.axisDefaultStyle(index, 'rowStyles', keepRaw)
  }
  getColumnDefaultStyle(index: number, keepRaw = false): SheetStyleSource {
    return this.axisDefaultStyle(index, 'columnStyles', keepRaw)
  }
  setRowDefaultStyle(index: number, style: SheetStyleInput): this {
    this.api.executeCommandSync(SHEET_DEFAULT_STYLE_COMMANDS.row, { unitId: this.unitId, subUnitId: this.id, index, style })
    return this
  }
  setColumnDefaultStyle(index: number, style: SheetStyleInput): this {
    this.api.executeCommandSync(SHEET_DEFAULT_STYLE_COMMANDS.column, { unitId: this.unitId, subUnitId: this.id, index, style })
    return this
  }
  setRowStylePriority(rowPriority: boolean): this {
    this.api.executeCommandSync(SHEET_DEFAULT_STYLE_COMMANDS.rowPriority, { unitId: this.unitId, subUnitId: this.id, rowPriority })
    return this
  }
  private axisDefaultStyle(index: number, key: 'rowStyles' | 'columnStyles', keepRaw: boolean): SheetStyleSource {
    if (!Number.isSafeInteger(index) || index < 0 || index >= (key === 'rowStyles' ? 1_048_576 : 16_384)) throw new RangeError('默认样式的行列索引越界。')
    const style = sheetAxisStyleSource(this.sheet(), key === 'rowStyles' ? 'row' : 'column', index)
    return cloneModel((keepRaw ? style : resolveSheetStyleSource(style, this.workbook())) ?? null)
  }
  getDataValidations(): DataValidationRule[] {
    this.api.assertCanViewWorksheet(this.unitId, this.id)
    const sheet = this.sheet(), canRead = sheetValidationSourceReader(this.api.currentUserId)!
    return cloneModel((sheet.dataValidations ?? []).filter(rule => rule.ranges.every(range => canRead(sheet, range))))
  }
  getDataValidation(range: FRange | FRangeCoordinates | string): DataValidationRule | null {
    const bounds = this.ownedRange(range)
    this.api.assertCanViewRange(this.unitId, this.id, bounds)
    return this.getDataValidations().find(rule => rule.ranges.some(item => rangesIntersect(item, bounds))) ?? null
  }
  getDataValidationSelection(range: FRange | FRangeCoordinates | string): SheetValidationSelection {
    const bounds = this.ownedRange(range)
    this.api.assertCanViewRange(this.unitId, this.id, bounds)
    const rules = this.sheet().dataValidations ?? []
    for (const rule of rules) if (rule.ranges.some(area => rangesIntersect(area, bounds))) {
      for (const area of rule.ranges) this.api.assertCanViewRange(this.unitId, this.id, area)
    }
    return inspectSheetValidationSelection(rules, [bounds])
  }
  /** Update all equivalent rules atomically; checkbox scalar migration shares the same transaction. */
  async updateMatchingDataValidations(ruleId: string, input: DataValidationRuleInput,
    options: SheetDataValidationAsyncOptions = {}): Promise<this> {
    this.api.assertCanViewWorksheet(this.unitId, this.id)
    const expectedRevision = this.api.getWorkbookRevision(this.unitId), expectedUserId = this.api.currentUserId,
      expectedHistoryGeneration = this.api.editor.history.captureSavepoint(this.unitId).generation
    const expectedRulesSignature = JSON.stringify(this.sheet().dataValidations ?? [])
    const previous = this.sheet().dataValidations?.find(rule => rule.id === ruleId)
    if (!previous) throw new RangeError('相同设置的来源规则不存在。')
    for (const area of previous.ranges) this.api.assertCanViewRange(this.unitId, this.id, area)
    const rule = createSheetDataValidationRule({ ...cloneModel(previous), ...input, id: ruleId }, previous.ranges, previous)
    await this.api.executeCommand(SHEET_DATA_VALIDATION_ASYNC_COMMANDS.replace,
      { ...options, unitId: this.unitId, sheetId: this.id, rule, applyToMatchingRuleId: ruleId,
        expectedRevision, expectedUserId, expectedHistoryGeneration, expectedRulesSignature })
    return this
  }
  setDataValidation(range: FRange | FRangeCoordinates | string, input: DataValidationRuleInput | null): this {
    const bounds = this.ownedRange(range)
    if (input === null) this.api.executeCommandSync('sheet.command.clear-data-validation', { unitId: this.unitId, sheetId: this.id, ranges: [bounds] })
    else {
      const rule = createSheetDataValidationRule(input, [bounds])
      this.api.executeCommandSync('sheet.command.set-data-validation', { unitId: this.unitId, sheetId: this.id, rule })
    }
    return this
  }
  /** Large checkbox rules use the shared cancellable compute transaction. */
  async setDataValidationAsync(range: FRange | FRangeCoordinates | string, input: DataValidationRuleInput | null,
    options: SheetDataValidationAsyncOptions = {}): Promise<this> {
    if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '数据验证操作已取消。')
    const bounds = this.ownedRange(range)
    if (input === null) await this.api.executeCommand('sheet.command.clear-data-validation', { ...options, unitId: this.unitId, sheetId: this.id, ranges: [bounds] })
    else {
      const rule = createSheetDataValidationRule(input, [bounds])
      await this.api.executeCommand(SHEET_DATA_VALIDATION_ASYNC_COMMANDS.set, { ...options, unitId: this.unitId, sheetId: this.id, rule })
    }
    return this
  }
  getDataValidationErrors(range: FRange | FRangeCoordinates | string): DataValidationError[] {
    const bounds = this.ownedRange(range)
    this.api.assertCanViewRange(this.unitId, this.id, bounds)
    const count = (bounds.endRow - bounds.startRow + 1) * (bounds.endCol - bounds.startCol + 1)
    if (!Number.isSafeInteger(count) || count > 250_000) throw new RangeError('数据验证错误查询超出 250000 格预算，请按区域查询。')
    const positions: Array<{ row: number; column: number }> = []
    for (let row = bounds.startRow; row <= bounds.endRow; row++) for (let column = bounds.startCol; column <= bounds.endCol; column++) positions.push({ row, column })
    return validateSheetDataValidationChanges(this.workbook(), this.id, positions, sheetValidationSourceReader(this.api.currentUserId), this.api.regionalSettings.region.value).issues
  }
  addRowOutline(startRow: number, numRows: number): this { return this.addDimensionOutline(DimensionOutlineAxis.ROW, startRow, numRows) }
  addColumnOutline(startColumn: number, numColumns: number): this { return this.addDimensionOutline(DimensionOutlineAxis.COLUMN, startColumn, numColumns) }
  private addDimensionOutline(axis: DimensionOutlineAxis, start: number, count: number): this {
    const sheet = this.sheet()
    try {
      const range = sheetOutlinePublicAddRange(axis, start, count, axis === DimensionOutlineAxis.ROW
        ? sheet.rowCount ?? DEFAULT_SHEET_ROW_COUNT : sheet.columnCount ?? DEFAULT_SHEET_COLUMN_COUNT)
      this.api.executeCommandSync('sheet.command.add-dimension-outline', { unitId: this.unitId, subUnitId: this.id, ...range,
        expectedRevision: this.api.getWorkbookRevision(this.unitId), expectedHistoryGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation,
        expectedUserId: this.api.currentUserId, host: 'api' })
    } catch (error) { if (!isIgnoredOutlineAddError(error)) throw error }
    return this
  }
  removeDimensionOutline(outlineId: string): this {
    this.sheet()
    this.api.executeCommandSync('sheet.command.remove-dimension-outline', { unitId: this.unitId, subUnitId: this.id, outlineId,
      expectedRevision: this.api.getWorkbookRevision(this.unitId), expectedHistoryGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation,
      expectedUserId: this.api.currentUserId, host: 'api' })
    return this
  }
  setDimensionOutlineCollapsed(outlineId: string, collapsed: boolean): this {
    this.sheet()
    this.api.executeCommandSync('sheet.command.set-dimension-outline-collapsed', { unitId: this.unitId, subUnitId: this.id, outlineId, collapsed,
      expectedRevision: this.api.getWorkbookRevision(this.unitId), expectedHistoryGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation,
      expectedUserId: this.api.currentUserId, host: 'api' })
    return this
  }
  clearDimensionOutlines(axis: DimensionOutlineAxis, start: number, end: number): this {
    this.sheet()
    this.api.executeCommandSync('sheet.command.clear-dimension-outlines', { unitId: this.unitId, subUnitId: this.id, axis, start, end,
      expectedRevision: this.api.getWorkbookRevision(this.unitId), expectedHistoryGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation,
      expectedUserId: this.api.currentUserId, host: 'api' })
    return this
  }
  getDimensionOutlines(axis?: DimensionOutlineAxis): IDimensionOutline[] {
    const sheet = this.sheet(), outlines = getSheetDimensionOutlines(sheet.outline, sheetOutlineScope(this.workbook(), sheet), axis)
    for (const group of outlines) this.api.assertCanViewRange(this.unitId, this.id, group.axis === 'row'
      ? { startRow: group.start, endRow: group.end, startCol: 0, endCol: (sheet.columnCount ?? DEFAULT_SHEET_COLUMN_COUNT) - 1 }
      : { startRow: 0, endRow: (sheet.rowCount ?? DEFAULT_SHEET_ROW_COUNT) - 1, startCol: group.start, endCol: group.end })
    return outlines
  }
  getSparkline(address: string): SparklineSpec | null {
    const cell = parseA1Cell(address)
    const sheet = this.sheet()
    assertSparklineReadPermission(sheet, [cellAddress(cell.row, cell.column)], this.api.currentUserId)
    const value = sheet.cells[`${cell.row}:${cell.column}`]?.sparkline
    return cloneModel(value ?? null)
  }
  getSparklineGroups(ranges?: readonly string[]): SparklineGroupInfo[] {
    const sheet = this.sheet(), groups = readSparklineGroups(sheet, ranges)
    assertSparklineReadPermission(sheet, groups.flatMap(group => group.members.map(member => member.address)), this.api.currentUserId)
    return cloneModel(groups)
  }
  addSparkline(sourceRanges: ApiRange[], targetRanges: ApiRange[], type: SparklineTypeEnum = SparklineTypeEnum.LINE_CHART): FSparklineGroup | undefined {
    this.sheet()
    if (!Array.isArray(sourceRanges) || !Array.isArray(targetRanges)) throw new TypeError('迷你图 API 须提供源数据和放置区域数组。')
    const groupId = createSparklineGroupId()
    const changed = this.applySparklineMutation({ kind: 'insert', groupId, settings: { type: sparklineTypeFromPublic(type) },
      sourceRanges: sourceRanges.map(range => sparklineApiRangeReference(this.api, this.unitId, this.id, range)),
      targetRanges: targetRanges.map(range => sparklineApiRangeReference(this.api, this.unitId, this.id, range, true)) })
    return changed ? new FSparklineGroup(this.api, this, groupId) : undefined
  }
  getAllSubSparkline(): Map<string, ISparklineGroup> | undefined {
    const groups = this.getSparklineGroups(), workbook = this.workbook()
    if (!groups.length) return undefined
    return new Map(groups.map(group => [group.groupId, sparklineGroupToPublic(group,
      name => workbook.sheets.find(sheet => sheet.id === name || sheet.name.toLocaleLowerCase() === name.toLocaleLowerCase())?.id,
      { host: this.sheet(), workbook })]))
  }
  composeSparkline(ranges: ApiRange[]): void {
    if (!Array.isArray(ranges)) throw new TypeError('迷你图组合 API 须提供区域数组。')
    this.applySparklineMutation({ kind: 'combine', ranges: ranges.map(range => sparklineApiRangeReference(this.api, this.unitId, this.id, range, true)) })
  }
  unComposeSparkline(ranges: ApiRange[]): void {
    if (!Array.isArray(ranges)) throw new TypeError('迷你图取消组合 API 须提供区域数组。')
    this.applySparklineMutation({ kind: 'uncombine', ranges: ranges.map(range => sparklineApiRangeReference(this.api, this.unitId, this.id, range, true)) })
  }
  getSparklineByCell(row: number, col: number): FSparkline | undefined {
    const address = sparklineCellAddress(row, col), group = this.getSparklineGroups([address])[0]
    return group ? new FSparkline(this.api, this, group.groupId, row, col) : undefined
  }
  getSparklineGroupByCell(row: number, col: number): FSparklineGroup | undefined {
    const group = this.getSparklineGroups([sparklineCellAddress(row, col)])[0]
    return group ? new FSparklineGroup(this.api, this, group.groupId) : undefined
  }
  applySparklineMutation(request: SparklineMutationRequest, context: SparklineMutationContext = {}): boolean {
    this.sheet()
    return this.api.executeCommandSync(SET_SPARKLINES_COMMAND, { unitId: this.unitId, sheetId: this.id, request,
      expectedRevision: context.expectedRevision ?? this.api.getWorkbookRevision(this.unitId),
      historyGeneration: context.historyGeneration ?? this.api.editor.history.captureSavepoint(this.unitId).generation,
      expectedUserId: context.expectedUserId ?? this.api.currentUserId, host: context.host })
  }
  /** Resolve asynchronous formula sources and publish one undoable edit. */
  applySparklineMutationAsync(request: SparklineMutationRequest, context: SparklineAsyncMutationContext = {}): Promise<boolean> {
    this.sheet()
    return this.api.executeCommand(SET_SPARKLINES_ASYNC_COMMAND, { ...context, unitId: this.unitId, sheetId: this.id, request,
      expectedRevision: context.expectedRevision ?? this.api.getWorkbookRevision(this.unitId),
      historyGeneration: context.historyGeneration ?? this.api.editor.history.captureSavepoint(this.unitId).generation,
      expectedUserId: context.expectedUserId ?? this.api.currentUserId })
  }
  setSparklines(request: SparklineGroupRequest): this {
    const patches = createSparklineGroupPatches(request)
    this.api.executeCommandSync(SET_SPARKLINES_COMMAND, { unitId: this.unitId, sheetId: this.id, patches,
      expectedRevision: this.api.getWorkbookRevision(this.unitId), historyGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation,
      expectedUserId: this.api.currentUserId })
    return this
  }
  async setSparklinesAsync(request: SparklineGroupRequest, context: SparklineAsyncMutationContext = {}): Promise<this> {
    this.sheet()
    await this.api.executeCommand(SET_SPARKLINES_ASYNC_COMMAND, { ...context, unitId: this.unitId, sheetId: this.id,
      patches: createSparklineGroupPatches(request),
      expectedRevision: context.expectedRevision ?? this.api.getWorkbookRevision(this.unitId),
      historyGeneration: context.historyGeneration ?? this.api.editor.history.captureSavepoint(this.unitId).generation,
      expectedUserId: context.expectedUserId ?? this.api.currentUserId })
    return this
  }
  clearSparklines(range: FRange | FRangeCoordinates | string): this {
    const bounds = this.ownedRange(range)
    const patches: Record<string, null> = {}
    for (const cell of Object.values(this.sheet().cells)) if (cell.sparkline && cell.row >= bounds.startRow && cell.row <= bounds.endRow
      && cell.col >= bounds.startCol && cell.col <= bounds.endCol) patches[cellAddress(cell.row, cell.col)] = null
    this.api.executeCommandSync(SET_SPARKLINES_COMMAND, { unitId: this.unitId, sheetId: this.id, patches,
      expectedRevision: this.api.getWorkbookRevision(this.unitId), historyGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation,
      expectedUserId: this.api.currentUserId })
    return this
  }
  getRangeProtectionRules(): SheetRangeProtectionRule[] { return cloneModel(this.sheet().rangeProtectionRules ?? []) }
  getRangeProtectionRulesForRange(range: FRange | FRangeCoordinates | string): SheetRangeProtectionRule[] {
    const bounds = this.ownedRange(range)
    return cloneModel((this.sheet().rangeProtectionRules ?? []).filter(rule => rule.ranges.some(item => rangesIntersect(item, bounds))))
  }
  setRangeProtection(range: FRange | FRangeCoordinates | string, draft: SheetRangeProtectionDraft): SheetRangeProtectionRule {
    return this.setRangeProtectionRanges([this.ownedRange(range)], draft)
  }
  setRangeProtectionRanges(ranges: readonly CellRange[], draft: SheetRangeProtectionDraft): SheetRangeProtectionRule {
    const normalized = ranges.map(range => this.ownedRange({ startRow: range.startRow, endRow: range.endRow,
      startColumn: range.startCol, endColumn: range.endCol }))
    const rule = createSheetRangeProtectionRule(draft, normalized, this.api.currentUserId)
    this.api.executeCommandSync('sheet.command.set-range-protection', { unitId: this.unitId, sheetId: this.id, rule,
      expectedRevision: this.api.getWorkbookRevision(this.unitId), expectedHistoryGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation,
      expectedUserId: this.api.currentUserId })
    return cloneModel(rule)
  }
  setProtection(rule: SheetProtectionRule, oldRule?: SheetProtectionRule): boolean {
    return this.api.executeCommandSync(SHEET_SET_PROTECTION_COMMAND, { unitId: this.unitId, sheetId: this.id,
      rule: cloneModel(rule), ...(oldRule && { oldRule: cloneModel(oldRule) }),
      expectedRevision: this.api.getWorkbookRevision(this.unitId), expectedHistoryGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation,
      expectedPermissionGeneration: this.api.getWorkbookProtectionPermissionGeneration(this.unitId), expectedUserId: this.api.currentUserId })
  }
  removeRangeProtection(ruleId: string): boolean {
    return this.api.executeCommandSync('sheet.command.remove-range-protection', { unitId: this.unitId, sheetId: this.id, ruleId })
  }
  getCellValidationOptions(row: number, column: number): string[] {
    const bounds = this.ownedRange({ startRow: row, endRow: row, startColumn: column, endColumn: column })
    this.api.assertCanViewRange(this.unitId, this.id, bounds)
    const merge = this.sheet().mergedRanges.find(range => rangesIntersect(range, bounds))
    const position = merge ? { row: merge.startRow, column: merge.startCol } : { row, column }
    const rules = this.getDataValidations().filter(rule => rule.ranges.some(range => position.row >= range.startRow && position.row <= range.endRow
      && position.column >= range.startCol && position.column <= range.endCol))
    return rules.flatMap(rule => sheetDataValidationOptions(rule, this.workbook(), this.id, sheetValidationSourceReader(this.api.currentUserId), this.api.regionalSettings.region.value))
  }
  setAutoFilter(range: CellRange | FRangeCoordinates | FRange | string | null): this {
    const normalized = range === null ? null : this.ownedRange(typeof range === 'object' && !(range instanceof FRange) && 'startCol' in range
      ? { startRow: range.startRow, startColumn: range.startCol, endRow: range.endRow, endColumn: range.endCol } : range)
    this.api.executeCommandSync('sheet.command.set-auto-filter', { unitId: this.unitId, sheetId: this.id, range: normalized })
    return this
  }
  getAutoFilter(): { range: CellRange; columns: Record<number, SheetFilterCriteria>; filteredRows: number[] } | null {
    const filter = this.sheet().autoFilter
    return filter ? cloneModel({ ...filter, filteredRows: getFilteredRows(this.sheet(), this.workbook()) }) : null
  }
  setFilterCriteria(column: number, criteria: SheetFilterCriteria | null): this {
    this.api.executeCommandSync('sheet.command.set-filter-criteria', { unitId: this.unitId, sheetId: this.id, column, criteria })
    return this
  }
  clearFilter(column?: number): this {
    this.api.executeCommandSync('sheet.command.clear-filter', { unitId: this.unitId, sheetId: this.id, column })
    return this
  }
  getFilteredRows(): number[] { return getFilteredRows(this.sheet(), this.workbook()) }
  getTables(): FSheetTable[] {
    this.api.assertCanViewWorksheet(this.unitId, this.id)
    return (this.workbook().tables ?? []).filter(table => table.sheetId === this.id).map(table => new FSheetTable(this.api, this.unitId, table.id))
  }
  getSubTableInfos(): SheetTableInfoWithUnitId[] {
    this.api.assertCanViewWorksheet(this.unitId, this.id)
    return (this.workbook().tables ?? []).filter(table => table.sheetId === this.id).map(table => {
      this.api.assertCanViewRange(this.unitId, this.id, table.range); return sheetTableInfo(table, this.unitId)
    })
  }
  addTable(tableName: string, rangeInfo: SheetTableConfigRange, tableId?: string, options?: SheetTablePublicOptions): Promise<boolean> | boolean {
    if (!isSheetTablePublicName(this.workbook(), tableName)) return false
    return this.api.executeCommand(SHEET_TABLE_COMMANDS.add, { unitId: this.unitId, subUnitId: this.id, name: tableName, id: tableId, range: rangeInfo, options,
      expectedRevision: this.api.getWorkbookRevision(this.unitId), expectedHistoryGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation, expectedUserId: this.api.currentUserId })
  }
  async setTableFilter(tableId: string, column: number, filter: SheetTablePublicFilter | undefined): Promise<boolean> {
    if (!this.getTableById(tableId)) return false
    return this.api.executeCommand(SHEET_TABLE_FILTER_COMMANDS.setColumn, { unitId: this.unitId, subUnitId: this.id, tableId, column, tableFilter: filter,
      expectedRevision: this.api.getWorkbookRevision(this.unitId), expectedHistoryGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation, expectedUserId: this.api.currentUserId })
  }
  resetFilter(tableId: string, column: number): Promise<boolean> { return this.setTableFilter(tableId, column, undefined) }
  getTableById(tableId: string): FSheetTable | null {
    const table = this.workbook().tables?.find(table => table.id === tableId && table.sheetId === this.id)
    if (!table) return null
    this.api.assertCanViewRange(this.unitId, this.id, table.range)
    return new FSheetTable(this.api, this.unitId, table.id)
  }
  /** Fixed public table API; columnId is stable and formula is anchored at the first data row. */
  setTableColumnFormula(tableId: string, columnId: string, formula: string): boolean {
    if (!this.getTableById(tableId)) return false
    return this.api.executeCommandSync(SHEET_TABLE_CALCULATED_COLUMN_COMMAND, { unitId: this.unitId, subUnitId: this.id, tableId,
      calculatedColumn: { columnId, formula }, expectedRevision: this.api.getWorkbookRevision(this.unitId),
      expectedHistoryGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation, expectedUserId: this.api.currentUserId })
  }
  setTableName(tableId: string, name: string): Promise<boolean> | boolean {
    if (!this.getTableById(tableId) || !isSheetTablePublicName(this.workbook(), name)) return false
    return this.api.executeCommand(SHEET_TABLE_CONFIG_COMMAND, { unitId: this.unitId, subUnitId: this.id, tableId, name,
      expectedRevision: this.api.getWorkbookRevision(this.unitId), expectedHistoryGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation, expectedUserId: this.api.currentUserId })
  }
  async setTableRange(tableId: string, range: SheetTableConfigRange): Promise<boolean> {
    if (!this.getTableById(tableId)) return false
    return this.api.executeCommand(SHEET_TABLE_CONFIG_COMMAND, { unitId: this.unitId, subUnitId: this.id, tableId, updateRange: { newRange: range },
      expectedRevision: this.api.getWorkbookRevision(this.unitId), expectedHistoryGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation, expectedUserId: this.api.currentUserId })
  }
  /** Fixed public API: catalog registration and table selection have one undo record. */
  async addTableTheme(tableId: string, themeStyleJSON: SheetRangeThemeStyleJson): Promise<boolean> {
    if (!this.getTableById(tableId)) return false
    return this.api.executeCommand(SHEET_TABLE_THEME_COMMANDS.add, { unitId: this.unitId, subUnitId: this.id, tableId, themeStyleJson: themeStyleJSON,
      expectedRevision: this.api.getWorkbookRevision(this.unitId), expectedHistoryGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation, expectedUserId: this.api.currentUserId })
  }
  async removeTableTheme(tableId: string, themeName: string): Promise<boolean> {
    if (!this.getTableById(tableId)) return false
    return this.api.executeCommand(SHEET_TABLE_THEME_COMMANDS.remove, { unitId: this.unitId, subUnitId: this.id, tableId, themeName,
      expectedRevision: this.api.getWorkbookRevision(this.unitId), expectedHistoryGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation, expectedUserId: this.api.currentUserId })
  }
  setTableFilterButtons(tableId: string, filterButtons: Pick<SheetTableFilterButtonsInput, 'showAutoFilter' | 'columns'>): boolean {
    if (!this.getTableById(tableId)) return false
    return this.api.executeCommandSync(SHEET_TABLE_CONFIG_COMMAND, { unitId: this.unitId, subUnitId: this.id, tableId, filterButtons,
      expectedRevision: this.api.getWorkbookRevision(this.unitId), expectedHistoryGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation, expectedUserId: this.api.currentUserId })
  }
  async removeTable(tableId: string): Promise<boolean> {
    if (!this.getTableById(tableId)) return false
    return this.api.executeCommand(DELETE_SHEET_TABLE_COMMAND, { unitId: this.unitId, subUnitId: this.id, tableId,
      expectedRevision: this.api.getWorkbookRevision(this.unitId), expectedHistoryGeneration: this.api.editor.history.captureSavepoint(this.unitId).generation, expectedUserId: this.api.currentUserId })
  }
  async convertTableToRange(tableId: string, options: SheetTableConvertOptions & Pick<SheetTableConvertInput, 'maxMaterializationBytes' | 'timeoutMs'> = {}): Promise<boolean> {
    const table = this.getTableById(tableId)
    return table ? table.convertToRange(options) : false
  }
  getTableByCell(row: number, column: number): SheetTableInfoWithUnitId | undefined {
    const table = this.getTableHandleByCell(row, column)
    return table?.getInfo()
  }
  /** Local handle extension retained separately from the fixed detached-info API. */
  getTableHandleByCell(row: number, column: number): FSheetTable | null {
    if (!Number.isSafeInteger(row) || !Number.isSafeInteger(column) || row < 0 || column < 0) throw new RangeError('表格单元格坐标无效。')
    this.api.assertCanViewWorksheet(this.unitId, this.id)
    const table = this.workbook().tables?.find(table => table.sheetId === this.id && row >= table.range.startRow && row <= table.range.endRow
      && column >= table.range.startCol && column <= table.range.endCol)
    return table ? this.getTableById(table.id) : null
  }
  async sortRange(range: FRange | FRangeCoordinates | string, criteria: readonly SheetSortCriterion[], options: SortRangeApiOptions = {}): Promise<this> {
    options.signal?.throwIfAborted()
    options.assertCurrent?.()
    const normalized = this.ownedRange(range)
    const sheet = this.sheet()
    const expectedRevision = this.api.getWorkbookRevision(this.unitId)
    const generation = this.api.editor.history.captureSavepoint(this.unitId).generation
    const userId = this.api.currentUserId
    const assertCurrent = (): void => {
      options.signal?.throwIfAborted()
      options.assertCurrent?.()
      if (this.api.currentUserId !== userId || this.sheet() !== sheet || this.api.getWorkbookRevision(this.unitId) !== expectedRevision
        || this.api.editor.history.captureSavepoint(this.unitId).generation !== generation) {
        throw new Error('排序的工作簿、用户或内容版本已更改，请重新执行。')
      }
    }
    assertCurrent()
    const numeric = getNumericSortColumns(sheet, normalized, criteria, options, this.workbook())
    let order: number[] | undefined
    if (numeric && numeric.rowCount > 0) {
      const result = await this.api.numericIndexService.sortRows(numeric, {
        documentId: this.unitId,
        modelRevision: expectedRevision,
        signal: options.signal,
        timeoutMs: options.timeoutMs,
        onProgress: options.onProgress,
      })
      assertCurrent()
      if (result) {
        const dataRowCount = sheetSortSliceCount(normalized, options)
        order = expandVisibleSortOrder(dataRowCount, numeric.destinationOffsets, Array.from(result.indices))
      }
    }
    assertCurrent()
    order ??= getSortedRowOrder(sheet, normalized, criteria, options, this.workbook())
    assertCurrent()
    this.api.executeCommandSync('sheet.command.sort-range', bindWorkbookCommandGuard({ unitId: this.unitId, sheetId: this.id, range: normalized,
      criteria: [...criteria], options: { hasHeader: options.hasHeader, locale: options.locale, orientation: options.orientation, caseSensitive: options.caseSensitive }, order, expectedRevision }, assertCurrent))
    return this
  }
  getPivotTableByCell(row: number, col: number): FPivotTable | null {
    const pivot = getPivotTableAtCell(this.workbook(), this.id, row, col)
    return pivot ? new FPivotTable(this.api, this.unitId, pivot.id) : null
  }
  getChartTypes(): ReturnType<typeof chartTypeSelectOptions> { return chartTypeSelectOptions() }
  newChart(type: ChartType): ChartConfigBuilder { return new ChartConfigBuilder(type) }
  newPivotChart(type: ChartType): PivotChartConfigBuilder { return new PivotChartConfigBuilder(this.api, this.unitId, this.id, type) }
  /** Local draft-source read; it never inserts a chart or changes content history. */
  async getChartSettingsData(config: ChartConfig, options: ChartComputationReadOptions = {}): Promise<ChartData> {
    const { workbook, chart, context } = await this.chartSettingsReadContext(config, options)
    const data = await this.api.chartStatisticsService.requestSourceData(workbook, chart, context).promise
    context.assertCurrent?.()
    // This request owns its ephemeral data; no cache or other consumer shares it.
    return data
  }
  /** Local read of materialized statistical identities for an unpublished draft. */
  async getChartSettingsStatistics(config: ChartConfig, options: ChartComputationReadOptions = {}): Promise<ChartComputedStatistics> {
    const { workbook, chart, context } = await this.chartSettingsReadContext(config, options)
    const snapshot = await this.api.chartStatisticsService.requestSettingsStatistics(workbook, chart, context).promise
    context.assertCurrent?.()
    return snapshot.statistics
  }
  private async chartSettingsReadContext(config: ChartConfig, options: ChartComputationReadOptions): Promise<{
    workbook: WorkbookModel; chart: ChartModel; context: ChartStatisticsRequestContext
  }> {
    const workbook = this.workbook(), sheet = this.sheet(), userId = this.api.currentUserId
    const modelRevision = this.api.getWorkbookRevision(this.unitId)
    const chart = createChartSettingsSourceDefinition(workbook, this.id, config, randomId('chart-source-read'))
    const context: ChartStatisticsRequestContext = { ...options, documentId: this.unitId, modelRevision, userId,
      priority: options.priority ?? 'interactive', assertCurrent: () => {
        if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '图表设置数据读取已取消')
        const current = this.api.getWorkbookModel(this.unitId)
        if (current !== workbook || current.sheets.find(candidate => candidate.id === this.id) !== sheet
          || this.api.currentUserId !== userId || this.api.getWorkbookRevision(this.unitId) !== modelRevision) {
          throw new ComputeError('COMPUTE_STALE_RESULT', '图表设置来源已在数据准备期间更新')
        }
        this.api.assertCanViewWorksheet(this.unitId, this.id)
        assertChartReadPermission(current, chart, userId, null)
      } }
    context.assertCurrent?.()
    const guard = await prepareChartReadPermissionGuard(workbook, chart, userId, { ...context, assertCurrent: context.assertCurrent! })
    context.assertCurrent = guard.assertAllowed
    context.nativeSourceTrace = guard.nativeSourceTrace
    return { workbook, chart, context }
  }
  async insertChart(info: ChartInfo): Promise<FChart> {
    const chartId = randomId('chart')
    await this.api.executeCommand('sheet.command.add-chart', { unitId: this.unitId, sheetId: this.id, chartId, chart: info })
    return new FChart(this.api, this.unitId, chartId)
  }
  async insertPivotChart(info: PivotChartInsertInfo, context: PivotChartCommandContext = {}, options?: PivotChartInsertOptions): Promise<FSheetPivotChart> {
    const chartId = randomId('pivot-chart')
    const accepted = await this.api.executeCommand(PIVOT_CHART_COMMANDS.insert, { ...context, unitId: this.unitId, sheetId: this.id, pivotChartId: chartId, chart: info, options })
    if (!accepted || !this.workbook().charts?.some(chart => chart.id === chartId && chart.sheetId === this.id)) throw new Error('透视图插入未能提交。')
    return new FSheetPivotChart(this.api, this.unitId, chartId)
  }
  getPivotCharts(): FSheetPivotChart[] { return (this.workbook().charts ?? []).filter(chart => chart.sheetId === this.id && (chart.ownedPivot || chart.pivotTableId))
    .map(chart => new FSheetPivotChart(this.api, this.unitId, chart.id)) }
  getPivotChart(pivotChartId: string): FSheetPivotChart | null { return this.workbook().charts?.some(chart => chart.id === pivotChartId
    && chart.sheetId === this.id && (chart.ownedPivot || chart.pivotTableId)) ? new FSheetPivotChart(this.api, this.unitId, pivotChartId) : null }
  getCharts(): FChart[] { return (this.workbook().charts ?? []).filter((chart) => chart.sheetId === this.id).map((chart) => new FChart(this.api, this.unitId, chart.id)) }
  getChartById(chartId: string): FChart | null { return this.workbook().charts?.some((chart) => chart.id === chartId && chart.sheetId === this.id) ? new FChart(this.api, this.unitId, chartId) : null }
  getChart(chartId: string): FChart | null { return this.getChartById(chartId) }
  newSlicer(fieldId: string): FSheetSlicerBuilder { return new FSheetSlicerBuilder(this.api, this.unitId, fieldId) }
  newTimeline(fieldId: string): FSheetTimelineBuilder { return new FSheetTimelineBuilder(this.api, this.unitId, fieldId) }
  async insertSlicer(info: ISheetSlicerInfo, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<FSheetSlicer> {
    const slicerId = randomId('slicer')
    const accepted = await this.api.executeCommand(SLICER_PUBLIC_COMMANDS.insert, { unitId: this.unitId, hostSheetId: this.id, slicerId, info,
      ...slicerCommandContext(context) })
    if (!accepted || !this.getSlicer(slicerId)) throw new Error('切片器插入未能提交。')
    return new FSheetSlicer(this.api, this.unitId, slicerId)
  }
  async insertTimeline(info: ISheetTimelineInfo, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<FSheetTimeline> {
    const slicerId = randomId('timeline')
    const accepted = await this.api.executeCommand(SLICER_PUBLIC_COMMANDS.insertTimeline, { unitId: this.unitId, hostSheetId: this.id, slicerId, info,
      ...slicerCommandContext(context) })
    if (!accepted || !this.getTimeline(slicerId)) throw new Error('时间线插入未能提交。')
    return new FSheetTimeline(this.api, this.unitId, slicerId)
  }
  /** Local model-based insertion shared by existing Canvas/Ribbon adapters. */
  async insertSlicerControl(info: SlicerInfo, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<FSheetSlicer> {
    const slicerId = info.id ?? randomId(info.type === 'timeline' ? 'timeline' : 'slicer')
    const slicer: SlicerCreateInput = { ...info, id: slicerId, unitId: this.unitId, hostSheetId: this.id }
    const accepted = await this.api.executeCommand('sheet.command.add-slicer', { unitId: this.unitId, slicer,
      ...slicerCommandContext(context) })
    if (!accepted || !this.getSlicerControl(slicerId)) throw new Error('切片器或时间线插入未能提交。')
    return new FSheetSlicer(this.api, this.unitId, slicerId)
  }
  getSlicers(): FSheetSlicer[] { return this.orderedSlicerIds('slicer').map(id => new FSheetSlicer(this.api, this.unitId, id)) }
  getSlicer(slicerId: string): FSheetSlicer | null { return this.workbook().slicers?.some(slicer => slicer.hostSheetId === this.id && slicer.id === slicerId && slicer.type === 'slicer')
    ? new FSheetSlicer(this.api, this.unitId, slicerId) : null }
  getSlicerById(slicerId: string): FSheetSlicer | null { return this.getSlicer(slicerId) }
  getTimelines(): FSheetTimeline[] { return this.orderedSlicerIds('timeline').map(id => new FSheetTimeline(this.api, this.unitId, id)) }
  getTimeline(timelineId: string): FSheetTimeline | null { return this.workbook().slicers?.some(slicer => slicer.hostSheetId === this.id && slicer.id === timelineId && slicer.type === 'timeline')
    ? new FSheetTimeline(this.api, this.unitId, timelineId) : null }
  getTimelineById(timelineId: string): FSheetTimeline | null { return this.getTimeline(timelineId) }
  getSlicerControls(): FSheetSlicer[] { return this.orderedSlicerIds().map(id => new FSheetSlicer(this.api, this.unitId, id)) }
  getSlicerControl(controlId: string): FSheetSlicer | null { return this.workbook().slicers?.some(slicer => slicer.hostSheetId === this.id && slicer.id === controlId)
    ? new FSheetSlicer(this.api, this.unitId, controlId) : null }
  private orderedSlicerIds(type?: 'slicer' | 'timeline'): string[] {
    this.api.assertCanViewWorksheet(this.unitId, this.id)
    return drawingPaintOrder(createSheetDrawingScene(this.workbook(), this.id))
      .filter(ref => (ref.kind === 'slicer' || ref.kind === 'timeline') && (type === undefined || ref.kind === type)).map(ref => ref.id)
  }
  setName(name: string): this {
    const oldName = this.sheet().name
    const changed = this.api.executeCommandSync('sheet.command.set-worksheet-name', { unitId: this.unitId, sheetId: this.id, name })
    if (!changed && oldName !== name) throw new Error('Worksheet name change was canceled')
    return this
  }
  getTabColor(): string | undefined { return this.sheet().tabColor }
  setTabColor(value: string): this {
    this.api.executeCommandSync('sheet.command.set-tab-color', { unitId: this.unitId, subUnitId: this.id, value })
    return this
  }
  getHiddenState(): WorksheetHiddenState { return worksheetHiddenState(this.sheet()) }
  isSheetHidden(): boolean { return this.getHiddenState() !== 0 }
  hideSheet(): this { return this.isSheetHidden() ? this : this.setHiddenState(1) }
  showSheet(): this {
    this.api.executeCommandSync('sheet.command.set-worksheet-show', { unitId: this.unitId, subUnitId: this.id })
    return this
  }
  setHiddenState(hidden: WorksheetHiddenState): this {
    if (hidden === 0) return this.showSheet()
    if (hidden !== 1 && hidden !== 2) throw new RangeError('工作表隐藏状态无效。')
    this.api.executeCommandSync('sheet.command.set-worksheet-hidden', { unitId: this.unitId, subUnitId: this.id, hidden })
    return this
  }
  setIndex(order: number): this {
    this.api.executeCommandSync('sheet.command.set-worksheet-order', { unitId: this.unitId, subUnitId: this.id, order })
    return this
  }
  getIndex(): number { return this.workbook().sheets.findIndex((sheet) => sheet.id === this.id) }
  getMaxRows(): number { return this.sheet().rowCount ?? 1_048_576 }
  getMaxColumns(): number { return this.sheet().columnCount ?? 16_384 }
  insertRowBefore(beforePosition: number): this { return this.insertRowsBefore(beforePosition, 1) }
  insertRowAfter(afterPosition: number): this { return this.insertRowsAfter(afterPosition, 1) }
  insertRows(rowIndex: number, numRows = 1): this { return this.insertRowsBefore(rowIndex, numRows) }
  insertRowsBefore(beforePosition: number, howMany: number): this { return this.insertAxes('row', beforePosition, howMany, false) }
  insertRowsAfter(afterPosition: number, howMany: number): this { return this.insertAxes('row', afterPosition, howMany, true) }
  insertColumnBefore(beforePosition: number): this { return this.insertColumnsBefore(beforePosition, 1) }
  insertColumnAfter(afterPosition: number): this { return this.insertColumnsAfter(afterPosition, 1) }
  insertColumns(columnIndex: number, numColumns = 1): this { return this.insertColumnsBefore(columnIndex, numColumns) }
  insertColumnsBefore(beforePosition: number, howMany: number): this { return this.insertAxes('column', beforePosition, howMany, false) }
  insertColumnsAfter(afterPosition: number, howMany: number): this { return this.insertAxes('column', afterPosition, howMany, true) }
  deleteRow(rowPosition: number): this { return this.deleteRows(rowPosition, 1) }
  deleteRows(rowPosition: number, howMany: number): this {
    return this.executeAxisStructure('sheet.command.remove-row-by-range', { range: this.axisDimensionRange('row', rowPosition, howMany) })
  }
  deleteColumn(columnPosition: number): this { return this.deleteColumns(columnPosition, 1) }
  deleteColumns(columnPosition: number, howMany: number): this {
    return this.executeAxisStructure('sheet.command.remove-col-by-range', { range: this.axisDimensionRange('column', columnPosition, howMany) })
  }
  deleteRowsByPoints(points: readonly (number | readonly [number, number])[]): this { return this.deleteAxesByPoints('row', points) }
  deleteColumnsByPoints(points: readonly (number | readonly [number, number])[]): this { return this.deleteAxesByPoints('column', points) }
  moveRows(rowSpec: FRange, destinationIndex: number): this { return this.transferAxes('row', rowSpec, destinationIndex, false) }
  moveColumns(columnSpec: FRange, destinationIndex: number): this { return this.transferAxes('column', columnSpec, destinationIndex, false) }
  copyRows(rowSpec: FRange, destinationIndex: number): this { return this.transferAxes('row', rowSpec, destinationIndex, true) }
  copyColumns(columnSpec: FRange, destinationIndex: number): this { return this.transferAxes('column', columnSpec, destinationIndex, true) }
  hideRow(row: FRange): this { return this.setAxesVisibleRange('row', row, false) }
  unhideRow(row: FRange): this { return this.setAxesVisibleRange('row', row, true) }
  hideRows(rowIndex: number, numRows = 1): this { return this.setAxesVisible('row', rowIndex, numRows, false) }
  showRows(rowIndex: number, numRows = 1): this { return this.setAxesVisible('row', rowIndex, numRows, true) }
  hideColumn(column: FRange): this { return this.setAxesVisibleRange('column', column, false) }
  unhideColumn(column: FRange): this { return this.setAxesVisibleRange('column', column, true) }
  hideColumns(columnIndex: number, numColumns = 1): this { return this.setAxesVisible('column', columnIndex, numColumns, false) }
  showColumns(columnIndex: number, numColumns = 1): this { return this.setAxesVisible('column', columnIndex, numColumns, true) }
  getConditionalFormats(): SheetConditionalFormatRule[] { return cloneModel(this.sheet().conditionalFormats ?? []) }
  setConditionalFormats(rules: readonly SheetConditionalFormatRule[], expectedRevision?: number): this {
    this.api.executeCommandSync(SET_SHEET_CONDITIONAL_FORMATS_COMMAND, { unitId: this.unitId, sheetId: this.id, rules, expectedRevision })
    return this
  }
  private executeAxisStructure(commandId: string, input: SheetAxisStructureCommandInput): this {
    this.api.executeCommandSync(commandId, { ...input, unitId: this.unitId, sheetId: this.id })
    return this
  }
  private setAxesVisible(axis: 'row' | 'column', index: number, count: number, visible: boolean): this {
    const range = this.axisDimensionRange(axis, index, count)
    const command = axis === 'row' ? visible ? SHEET_AXIS_VISIBILITY_COMMANDS.showRows : SHEET_AXIS_VISIBILITY_COMMANDS.hideRows
      : visible ? SHEET_AXIS_VISIBILITY_COMMANDS.showColumns : SHEET_AXIS_VISIBILITY_COMMANDS.hideColumns
    this.api.executeCommandSync(command, { unitId: this.unitId, sheetId: this.id, ranges: [range] })
    return this
  }
  private setAxesVisibleRange(axis: 'row' | 'column', source: FRange, visible: boolean): this {
    if (!(source instanceof FRange) || source.getUnitId() !== this.unitId || source.getSheetId() !== this.id) throw new Error('目标选区必须属于当前工作表。')
    const range = source.getRange(), index = axis === 'row' ? range.startRow : range.startColumn, end = axis === 'row' ? range.endRow : range.endColumn
    return this.setAxesVisible(axis, index, end - index + 1, visible)
  }
  private insertAxes(axis: 'row' | 'column', position: number, count: number, after: boolean): this {
    const anchor = this.axisDimensionRange(axis, position, 1)
    validateSize(count, 'count')
    const start = position + (after ? 1 : 0)
    const range: CellRange = axis === 'row' ? { ...anchor, startRow: start, endRow: start + count - 1 }
      : { ...anchor, startCol: start, endCol: start + count - 1 }
    return this.executeAxisStructure(axis === 'row' ? 'sheet.command.insert-row-by-range' : 'sheet.command.insert-col-by-range', {
      range, direction: axis === 'row' ? after ? 2 : 0 : after ? 1 : 3,
    })
  }
  private deleteAxesByPoints(axis: 'row' | 'column', points: readonly (number | readonly [number, number])[]): this {
    if (!Array.isArray(points)) throw new TypeError('行列删除位置必须是数组。')
    const ranges = points.map(point => {
      if (typeof point === 'number') return this.axisDimensionRange(axis, point, 1)
      if (!Array.isArray(point) || point.length !== 2) throw new TypeError('行列删除区间必须包含开始和结束位置。')
      return this.axisDimensionRange(axis, point[0], point[1] - point[0] + 1)
    })
    if (!ranges.length) return this
    // Overlapping points are merged and removed in reverse order by one transaction.
    return this.executeAxisStructure(axis === 'row' ? 'sheet.command.remove-row' : 'sheet.command.remove-col', { ranges })
  }
  private transferAxes(axis: 'row' | 'column', source: FRange, destinationIndex: number, copy: boolean): this {
    if (!(source instanceof FRange) || source.getUnitId() !== this.unitId || source.getSheetId() !== this.id) throw new Error('源选区必须属于当前工作表。')
    const range = source.getRange(), start = axis === 'row' ? range.startRow : range.startColumn
    const end = axis === 'row' ? range.endRow : range.endColumn
    const fromRange = this.axisDimensionRange(axis, start, end - start + 1)
    return this.executeAxisStructure(`sheet.command.${copy ? 'copy' : 'move'}-${axis === 'row' ? 'rows' : 'cols'}`, { fromRange, destinationIndex })
  }
  getRowHeight(row: number): number { this.axisDimensionRange('row', row, 1); return sheetRowHeight(this.sheet(), row) }
  getColumnWidth(column: number): number { this.axisDimensionRange('column', column, 1); return sheetColumnWidth(this.sheet(), column) }
  getRowIsAutoHeight(row: number): boolean { this.axisDimensionRange('row', row, 1); return sheetRowIsAutoHeight(this.sheet(), row) }
  setRowHeight(row: number, height: number): this { return this.setRowHeights(row, 1, height) }
  setRowHeights(startRow: number, numRows: number, height: number): this {
    this.api.executeCommandSync(SHEET_AXIS_DIMENSION_COMMANDS.growingRowHeight, { unitId: this.unitId, sheetId: this.id,
      ranges: [this.axisDimensionRange('row', startRow, numRows)], value: height })
    return this
  }
  setRowHeightsForced(startRow: number, numRows: number, height: number): this {
    this.api.executeCommandSync(SHEET_AXIS_DIMENSION_COMMANDS.rowHeight, { unitId: this.unitId, sheetId: this.id,
      ranges: [this.axisDimensionRange('row', startRow, numRows)], value: height })
    return this
  }
  setRowAutoHeight(startRow: number, numRows = 1): this {
    this.api.executeCommandSync(SHEET_AXIS_DIMENSION_COMMANDS.rowAutoHeight, { unitId: this.unitId, sheetId: this.id,
      ranges: [this.axisDimensionRange('row', startRow, numRows)] })
    return this
  }
  setRangesAutoHeight(ranges: readonly (CellRange | FRangeCoordinates)[]): this {
    this.api.executeCommandSync(SHEET_AXIS_DIMENSION_COMMANDS.rowAutoHeight, { unitId: this.unitId, sheetId: this.id, ranges })
    return this
  }
  setColumnWidth(column: number, width: number): this { return this.setColumnWidths(column, 1, width) }
  setColumnWidths(startColumn: number, numColumns: number, width: number): this {
    this.api.executeCommandSync(SHEET_AXIS_DIMENSION_COMMANDS.columnWidth, { unitId: this.unitId, sheetId: this.id,
      ranges: [this.axisDimensionRange('column', startColumn, numColumns)], value: width })
    return this
  }
  setColumnAutoWidth(startColumn: number, numColumns = 1): this {
    this.api.executeCommandSync(SHEET_AXIS_DIMENSION_COMMANDS.columnAutoWidth, { unitId: this.unitId, sheetId: this.id,
      ranges: [this.axisDimensionRange('column', startColumn, numColumns)] })
    return this
  }
  private axisDimensionRange(axis: 'row' | 'column', start: number, count: number): CellRange {
    const sheet = this.sheet(), rows = sheet.rowCount ?? 1_048_576, columns = sheet.columnCount ?? 16_384
    if (!Number.isSafeInteger(start) || start < 0 || !Number.isSafeInteger(count) || count <= 0 || start + count > (axis === 'row' ? rows : columns)) throw new RangeError('行列尺寸目标超出工作表。')
    return axis === 'row' ? { startRow: start, endRow: start + count - 1, startCol: 0, endCol: columns - 1 }
      : { startRow: 0, endRow: rows - 1, startCol: start, endCol: start + count - 1 }
  }
  getRange(row: number, column: number): FRange
  getRange(row: number, column: number, numRows: number): FRange
  getRange(row: number, column: number, numRows: number, numColumns: number): FRange
  getRange(a1Notation: string): FRange
  getRange(range: FRangeCoordinates): FRange
  getRange(rowOrRange: number | string | FRangeCoordinates, column?: number, numRows = 1, numColumns = 1): FRange {
    if (typeof rowOrRange === 'string') {
      const { sheetName } = splitSheetA1Reference(rowOrRange)
      const sheet = sheetName === undefined ? this.sheet() : this.workbook().sheets.find(candidate => candidate.name.toLocaleLowerCase() === sheetName.toLocaleLowerCase())
      if (!sheet) throw new Error(`找不到范围所在的工作表：${sheetName}`)
      this.api.assertCanViewWorksheet(this.unitId, sheet.id)
      return new FRange(this.api, this.unitId, sheet.id, parseSheetA1Range(rowOrRange, sheet))
    }
    if (typeof rowOrRange === 'object') return new FRange(this.api, this.unitId, this.id, normalizeRange(rowOrRange))
    if (column == null) throw new TypeError('A column index is required')
    validateIndex(rowOrRange, 'row')
    validateIndex(column, 'column')
    validateSize(numRows, 'numRows')
    validateSize(numColumns, 'numColumns')
    return new FRange(this.api, this.unitId, this.id, {
      startRow: rowOrRange,
      startColumn: column,
      endRow: rowOrRange + numRows - 1,
      endColumn: column + numColumns - 1,
    })
  }
  getDataRange(): FRange {
    const { sheet, access } = sheetDataQuery(this.api, this.unitId, this.id)
    return new FRange(this.api, this.unitId, this.id, fromCellRange(sheetStoredDataRange(sheet, access)))
  }
  getLastRow(): number { return this.getDataRange().getLastRow() }
  getLastColumn(): number { return this.getDataRange().getLastColumn() }
  getCustomMetadata(): SheetCustomMetadata | undefined {
    const { sheet, access } = sheetDataQuery(this.api, this.unitId, this.id)
    return sheetCustomMetadata(sheet, access)
  }
  setCustomMetadata(custom: SheetCustomMetadata | undefined): this {
    this.api.executeCommandSync(SHEET_CUSTOM_METADATA_COMMANDS.worksheet, { unitId: this.unitId, subUnitId: this.id, custom }); return this
  }
  getRowCustomMetadata(index: number): SheetCustomMetadata | undefined {
    const { sheet, access } = sheetDataQuery(this.api, this.unitId, this.id)
    return sheetAxisCustomMetadata(sheet, 'row', index, access)
  }
  getColumnCustomMetadata(index: number): SheetCustomMetadata | undefined {
    const { sheet, access } = sheetDataQuery(this.api, this.unitId, this.id)
    return sheetAxisCustomMetadata(sheet, 'column', index, access)
  }
  setRowCustomMetadata(index: number, custom: SheetCustomMetadata | undefined): this {
    this.api.executeCommandSync(SHEET_CUSTOM_METADATA_COMMANDS.row, { unitId: this.unitId, subUnitId: this.id, index, custom }); return this
  }
  setColumnCustomMetadata(index: number, custom: SheetCustomMetadata | undefined): this {
    this.api.executeCommandSync(SHEET_CUSTOM_METADATA_COMMANDS.column, { unitId: this.unitId, subUnitId: this.id, index, custom }); return this
  }
  setRowCustom(customs: Record<number, SheetCustomMetadata | undefined>): this {
    this.api.executeCommandSync(SHEET_CUSTOM_METADATA_COMMANDS.row, { unitId: this.unitId, subUnitId: this.id, customs }); return this
  }
  setColumnCustom(customs: Record<number, SheetCustomMetadata | undefined>): this {
    this.api.executeCommandSync(SHEET_CUSTOM_METADATA_COMMANDS.column, { unitId: this.unitId, subUnitId: this.id, customs }); return this
  }
  getMergeData(): FRange[] {
    const { sheet, access } = sheetDataQuery(this.api, this.unitId, this.id)
    return sheetMergedData(sheet, access).map(range => new FRange(this.api, this.unitId, this.id, fromCellRange(range)))
  }
  getMergedRanges(): FRange[] { return this.getMergeData() }
  getCellMergeData(row: number, column: number): FRange | undefined {
    const { sheet, access } = sheetDataQuery(this.api, this.unitId, this.id)
    const range = sheetCellMergeData(sheet, row, column, access)
    return range ? new FRange(this.api, this.unitId, this.id, fromCellRange(range)) : undefined
  }
  getActiveRange(): FRange | null {
    const selection = this.api.getSelection()
    if (!selection || selection.sheetId !== this.id || selection.unitId !== this.unitId) return null
    return new FRange(this.api, this.unitId, this.id, {
      startRow: selection.startRow,
      startColumn: selection.startColumn,
      endRow: selection.endRow,
      endColumn: selection.endColumn,
      ...(selection.rangeType === undefined ? {} : { rangeType: selection.rangeType }),
    })
  }
  getActiveRangeList(): FRange[] {
    const active = this.api.getSelection()
    if (active?.unitId !== this.unitId || active.sheetId !== this.id) return []
    return this.api.getSelections().map(range => new FRange(this.api, this.unitId, this.id, range))
  }
  getPrimaryCell(): FSelectionCell | null {
    const active = this.api.getSelection(), primary = this.api.getSelectionState()?.primary
    if (active?.unitId !== this.unitId || active.sheetId !== this.id || !primary) return null
    const merge = this.sheet().mergedRanges.find(range => primary.row >= range.startRow && primary.row <= range.endRow
      && primary.column >= range.startCol && primary.column <= range.endCol)
    const main = Boolean(merge && primary.row === merge.startRow && primary.column === merge.startCol)
    return { startRow: merge?.startRow ?? primary.row, endRow: merge?.endRow ?? primary.row,
      startColumn: merge?.startCol ?? primary.column, endColumn: merge?.endCol ?? primary.column,
      actualRow: primary.row, actualColumn: primary.column, rangeType: 0, isMerged: Boolean(merge), isMergedMainCell: main }
  }
  getActiveCell(): FRange | null {
    const primary = this.getPrimaryCell()
    return primary ? this.getRange({ startRow: primary.startRow, endRow: primary.endRow,
      startColumn: primary.startColumn, endColumn: primary.endColumn, rangeType: 0 }) : null
  }
  setActiveRange(range: FRange): this {
    this.ownedRange(range)
    this.api.setSelection(this.unitId, this.id, range.getRange())
    return this
  }
  setActiveRangeList(ranges: readonly FRange[], options: SheetSelectionOptions = {}): this {
    if (!Array.isArray(ranges)) throw new TypeError('选区必须是范围数组。')
    for (const range of ranges) this.ownedRange(range)
    this.api.setSelections(this.unitId, this.id, ranges.map(range => range.getRange()), options)
    return this
  }
  getSelection(): FSelection {
    const active = this.api.getSelection()
    const index = active?.unitId === this.unitId && active.sheetId === this.id ? this.api.getSelectionState()?.activeRangeIndex : -1
    return new FSelection(this, index)
  }
  /** @internal Resolve a captured Facade selection against the current sheet geometry. */
  nextSelectionRange(ranges: readonly FRange[], active: FRange | null, primary: FSelectionCell | null, direction: SheetSelectionDirection): FRange | null {
    if (!active || !primary) return null
    const sheet = this.sheet(), workbook = this.workbook()
    const filtered = (workbook.tables ?? []).filter(table => table.sheetId === this.id).flatMap(table => table.autoFilter?.filteredRows ?? [])
    const next = nextSheetSelectionCell({ ranges: ranges.map(range => ({ ...toCellRange(range.getRange()), rangeType: range.getRange().rangeType })),
      activeRangeIndex: ranges.indexOf(active), primary: { row: primary.actualRow, column: primary.actualColumn } }, direction,
      { ...sheet, rowCount: sheet.rowCount ?? 1_048_576, columnCount: sheet.columnCount ?? 16_384, filteredRows: sheet.autoFilter?.filteredRows }, filtered)
    return next ? this.getRange({ startRow: next.range.startRow, endRow: next.range.endRow, startColumn: next.range.startCol,
      endColumn: next.range.endCol, rangeType: 0 }) : null
  }
  setFrozenRows(rows: number): this
  setFrozenRows(first: number, last: number): this
  setFrozenRows(rowsOrFirst: number, last?: number): this {
    validateIndex(rowsOrFirst, 'rows', true)
    if (last !== undefined) validateIndex(last, 'last row', true)
    return this.setFreeze({ ...readSheetFreeze(this.sheet()), rows: last === undefined ? rowsOrFirst : Math.abs(last - rowsOrFirst) + 1,
      firstRow: last === undefined ? 0 : Math.min(rowsOrFirst, last) })
  }
  setFrozenColumns(columns: number): this
  setFrozenColumns(first: number, last: number): this
  setFrozenColumns(columnsOrFirst: number, last?: number): this {
    validateIndex(columnsOrFirst, 'columns', true)
    if (last !== undefined) validateIndex(last, 'last column', true)
    return this.setFreeze({ ...readSheetFreeze(this.sheet()), columns: last === undefined ? columnsOrFirst : Math.abs(last - columnsOrFirst) + 1,
      firstColumn: last === undefined ? 0 : Math.min(columnsOrFirst, last) })
  }
  getFreeze(): SheetFreeze { return toSheetFreeze(readSheetFreeze(this.sheet())) }
  setFreeze(freeze: Partial<SheetFreezeView> | SheetFreeze): this {
    this.api.executeCommandSync(SET_SHEET_FREEZE_COMMAND, { unitId: this.unitId, subUnitId: this.id,
      ...('xSplit' in freeze ? freeze : toSheetFreeze({ rows: 0, columns: 0, ...freeze })) })
    return this
  }
  cancelFreeze(): this { return this.setFreeze({ rows: 0, columns: 0 }) }
  getFrozenRows(): number { return Math.max(0, this.getFreeze().startRow) }
  getFrozenColumns(): number { return Math.max(0, this.getFreeze().startColumn) }
  getFrozenRowRange(): { startRow: number; endRow: number } {
    const { startRow, ySplit } = this.getFreeze()
    return { startRow: startRow - ySplit, endRow: startRow - 1 }
  }
  getFrozenColumnRange(): { startColumn: number; endColumn: number } {
    const { startColumn, xSplit } = this.getFreeze()
    return { startColumn: startColumn - xSplit, endColumn: startColumn - 1 }
  }
  setHiddenGridlines(hidden: boolean): this {
    this.api.executeCommandSync(TOGGLE_SHEET_GRIDLINES_COMMAND, { unitId: this.unitId, subUnitId: this.id, showGridlines: hidden ? 0 : 1 })
    return this
  }
  hasHiddenGridLines(): boolean { return this.sheet().showGridlines === false }
  getHiddenGridlines(): boolean { return this.hasHiddenGridLines() }
  setGridLinesColor(color: string | null | undefined): this {
    this.api.executeCommandSync(SET_SHEET_GRIDLINES_COLOR_COMMAND, { unitId: this.unitId, subUnitId: this.id, color })
    return this
  }
  getGridLinesColor(): string | undefined { return this.sheet().gridlinesColor }
  activate(): this { new FWorkbook(this.api, this.unitId).setActiveSheet(this); return this }

  /** Sheet-scoped commands must keep the identity resolved by the A1/FRange boundary. */
  private ownedRange(value: FRange | FRangeCoordinates | string): CellRange {
    const range = value instanceof FRange ? value : typeof value === 'string' ? this.getRange(value) : this.getRange(value)
    if (range.getUnitId() !== this.unitId || range.getSheetId() !== this.id) throw new Error('目标选区必须属于当前工作表。')
    return toCellRange(range.getRange())
  }

  private workbook(): WorkbookModel {
    const model = this.api.getWorkbookModel(this.unitId)
    if (!model) throw new Error(`Workbook not found: ${this.unitId}`)
    return model
  }
  private sheet(model = this.workbook()): SpreadsheetSheet {
    const sheet = model.sheets.find((item) => item.id === this.id)
    if (!sheet) throw new Error(`Worksheet not found: ${this.id}`)
    this.api.assertCanViewWorksheet(this.unitId, this.id)
    return sheet
  }
}

export class FSelection {
  private readonly worksheet: FWorksheet
  private readonly ranges: FRange[]
  private readonly active: FRange | null
  private readonly primary: FSelectionCell | null

  constructor(worksheet: FWorksheet, activeRangeIndex?: number) {
    this.worksheet = worksheet
    this.ranges = worksheet.getActiveRangeList()
    const active = worksheet.getActiveRange()?.getRange()
    this.active = activeRangeIndex === undefined ? this.ranges.find(range => {
      const value = range.getRange()
      return active && value.startRow === active.startRow && value.endRow === active.endRow
        && value.startColumn === active.startColumn && value.endColumn === active.endColumn
    }) ?? null : this.ranges[activeRangeIndex] ?? null
    this.primary = worksheet.getPrimaryCell()
  }
  getActiveRange(): FRange | null { return this.active }
  getCurrentCell(): FSelectionCell | null { return this.primary ? { ...this.primary } : null }
  getCurrentCellRange(): FRange | null { return this.primary ? this.worksheet.getRange({ startRow: this.primary.startRow, endRow: this.primary.endRow,
    startColumn: this.primary.startColumn, endColumn: this.primary.endColumn, rangeType: 0 }) : null }
  getActiveRangeList(): FRange[] { return [...this.ranges] }
  getActiveSheet(): FWorksheet { return this.worksheet }
  updatePrimaryCell(cell: FRange): FSelection {
    if (cell.getUnitId() !== this.worksheet.getUnitId() || cell.getSheetId() !== this.worksheet.getSheetId()) throw new Error('活动单元格必须属于当前工作表。')
    const next = cell.getRange()
    let index = -1
    for (let candidate = this.ranges.length - 1; candidate >= 0; candidate--) {
      const range = this.ranges[candidate]!.getRange()
      if (next.startRow >= range.startRow && next.endRow <= range.endRow && next.startColumn >= range.startColumn && next.endColumn <= range.endColumn) {
        index = candidate; break
      }
    }
    this.worksheet.setActiveRangeList(index < 0 ? [cell] : this.ranges,
      { activeRangeIndex: index < 0 ? 0 : index, primary: { row: next.startRow, column: next.startColumn } })
    return this.worksheet.getSelection()
  }
  getNextDataRange(direction: SheetSelectionDirection): FRange | null {
    return this.worksheet.nextSelectionRange(this.ranges, this.active, this.primary, direction)
  }
}

export class ChartConfigBuilder extends ChartStyleBuilder<ChartConfig> {
  constructor(type: ChartType) {
    resolveChartType(type)
    super({ type, source: { range: { startRow: 0, startCol: 0, endRow: 1, endCol: 1 }, orientation: 'columns' }, position: { x: 0, y: 0 }, size: { width: 480, height: 300 } })
  }
  setSource(range: string | ChartSource, orientation: ChartSourceOrientation = 'columns'): this {
    const source = typeof range === 'string' ? { range: parseChartA1Range(range), orientation } : range
    this.value = { ...this.value, source: { ...source, range: { ...source.range } } }
    return this
  }
  setPosition(cell: string): this {
    parseA1Cell(cell)
    this.value = { ...this.value, positionCell: cell }
    return this
  }
  setAbsolutePosition(x: number, y: number): this { this.value = { ...this.value, position: { x, y }, positionCell: undefined }; return this }
  setSize(width: number, height: number): this { this.value = { ...this.value, size: { width, height } }; return this }
  setPivotTableId(pivotTableId: string): this {
    if (!pivotTableId.trim()) throw new TypeError('Pivot table id is required')
    this.value = { ...this.value, pivotTableId }
    return this
  }
  build(): ChartInfo { return cloneModel(this.value) }
}

class ChartVisualFacade extends ChartStyleFacade<ChartModel> {
  protected readonly api: OfficeStudio
  protected readonly unitId: string
  readonly id: string
  constructor(api: OfficeStudio, unitId: string, id: string) { super(); this.api = api; this.unitId = unitId; this.id = id }
  getChartId(): string { return this.id }
  getWorksheet(): FWorksheet | null {
    const workbook = this.api.getWorkbookModel(this.unitId), chart = workbook?.charts?.find(item => item.id === this.id)
    if (!chart || !workbook?.sheets.some(sheet => sheet.id === chart.sheetId)) return null
    this.api.assertCanViewWorksheet(this.unitId, chart.sheetId)
    return new FWorksheet(this.api, this.unitId, chart.sheetId)
  }
  isPrimary(): boolean {
    const workbook = this.api.getWorkbookModel(this.unitId), chart = workbook?.charts?.find(item => item.id === this.id)
    return !!workbook && !!chart && primaryChartForSheet(workbook, chart.sheetId)?.id === chart.id
  }
  async moveTo(target: FWorksheet): Promise<this> {
    const chart = this.model()
    if (!(target instanceof FWorksheet) || worksheetOwners.get(target) !== this.api || target.unitId !== this.unitId) {
      throw new Error('图表只能移动到同一实例和工作簿的工作表。')
    }
    const accepted = await this.api.executeCommand(CHART_SHEET_COMMANDS.move, { unitId: this.unitId,
      subUnitId: chart.sheetId, chartId: chart.id, target: { type: 2, subUnitId: target.id } })
    if (!accepted) throw new Error('图表未能移动。')
    return this
  }
  getInfo(): ChartModel { return cloneModel(this.model()) }
  /** Local live description API; upstream names describe() on its builder. */
  getDescription(): ChartDescription {
    const model = this.model()
    this.assertCanReadSource(model)
    return describeChartConfiguration(model, chartDescriptionSourceContext(this.workbook(), model))
  }
  getDataSource(): ChartSource { return cloneModel(this.model().source) }
  getData(): ReturnType<typeof readChartData> { const model = this.model(); this.assertCanReadSource(model); return readChartData(this.workbook(), model) }
  getLayout(): ReturnType<typeof chartLayout> {
    const model = this.model(); this.assertCanReadSource(model)
    const computed = this.api.chartStatisticsService.getCached(model, this.computationContext(model), this.workbook())?.statistics
    return cloneModel(chartLayout(this.workbook(), model, computed))
  }
  getRenderCommands(): ReturnType<typeof chartRenderCommands> {
    const model = this.model(); this.assertCanReadSource(model)
    const computed = this.api.chartStatisticsService.getCached(model, this.computationContext(model), this.workbook())?.statistics
    return cloneModel(chartRenderCommands(this.workbook(), model, computed))
  }
  async getComputedData(options: ChartComputationReadOptions = {}): Promise<ReturnType<typeof readChartData>> {
    const model = this.model(), context = await this.preparedComputationContext(model, options)
    const snapshot = await this.api.chartStatisticsService.request(this.workbook(), model, context).promise
    context.assertCurrent?.()
    return cloneModel(snapshot.statistics.preparedData ?? readChartData(this.workbook(), model))
  }
  async getComputedLayout(options: ChartComputationReadOptions = {}): Promise<ReturnType<typeof chartLayout>> {
    const model = this.model(), context = await this.preparedComputationContext(model, options)
    const snapshot = await this.api.chartStatisticsService.request(this.workbook(), model, context).promise
    context.assertCurrent?.()
    return cloneModel(chartLayout(this.workbook(), model, snapshot.statistics))
  }
  async getComputedRenderCommands(options: ChartComputationReadOptions = {}): Promise<ReturnType<typeof chartRenderCommands>> {
    const model = this.model(), context = await this.preparedComputationContext(model, options)
    const snapshot = await this.api.chartStatisticsService.request(this.workbook(), model, context).promise
    context.assertCurrent?.()
    return cloneModel(chartRenderCommands(this.workbook(), model, snapshot.statistics))
  }
  async update(info: ChartPatch): Promise<this> {
    this.model()
    const committed = await this.api.executeCommand('sheet.command.update-chart', { unitId: this.unitId, chartId: this.id, patch: info })
    if (!committed) throw new Error('图表设置未能提交。')
    return this
  }
  async setDataSource(source: ChartSource): Promise<this> { return this.update({ source }) }
  async setAbsolutePosition(x: number, y: number): Promise<this> { return this.update({ position: { x, y } }) }
  async setSize(width: number, height: number): Promise<this> { return this.update({ size: { width, height } }) }
  async remove(): Promise<boolean> { return this.api.executeCommand('sheet.command.remove-chart', { unitId: this.unitId, chartId: this.id }) }
  protected model(): ChartModel {
    const chart = this.workbook().charts?.find((item) => item.id === this.id)
    if (!chart) throw new Error(`Chart not found: ${this.id}`)
    this.api.assertCanViewWorksheet(this.unitId, chart.sheetId)
    return chart
  }
  protected assertCanReadSource(chart: ChartModel): void {
    assertChartReadPermission(this.workbook(), chart, this.api.currentUserId)
    const sourceSheetId = chart.pivotTableId ? this.workbook().pivotTables?.find(pivot => pivot.id === chart.pivotTableId)?.source.subUnitId : chart.ownedPivot?.source.subUnitId ?? chart.source.sheetId ?? chart.sheetId
    if (sourceSheetId) this.api.assertCanViewWorksheet(this.unitId, sourceSheetId)
  }
  private async preparedComputationContext(chart: ChartModel, options: ChartComputationReadOptions): Promise<ChartStatisticsRequestContext> {
    const workbook = this.workbook(), context = this.computationContext(chart, options, true)
    const guard = await prepareChartReadPermissionGuard(workbook, chart, context.userId!, { ...context, assertCurrent: context.assertCurrent! })
    return { ...context, assertCurrent: guard.assertAllowed, nativeSourceTrace: guard.nativeSourceTrace }
  }
  private computationContext(chart: ChartModel, options: ChartComputationReadOptions = {}, preparing = false): ChartStatisticsRequestContext {
    if (preparing) assertChartReadPermission(this.workbook(), chart, this.api.currentUserId, null)
    else this.assertCanReadSource(chart)
    const modelRevision = this.api.getWorkbookRevision(this.unitId), signature = chartStatisticsSignature(chart)
    const signal = options.signal, userId = this.api.currentUserId
    return { ...options, documentId: this.unitId, modelRevision, userId,
      assertCurrent: () => {
        if (signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '图表计算读取已取消')
        const workbook = this.api.getWorkbookModel(this.unitId), current = workbook?.charts?.find(candidate => candidate.id === this.id)
        if (!workbook || !current || this.api.currentUserId !== userId || this.api.getWorkbookRevision(this.unitId) !== modelRevision || chartStatisticsSignature(current) !== signature) {
          throw new ComputeError('COMPUTE_STALE_RESULT', '图表或来源已在计算期间更新')
        }
        if (preparing) assertChartReadPermission(workbook, current, userId, null)
        else this.assertCanReadSource(current)
      } }
  }
  protected workbook(): WorkbookModel {
    const workbook = this.api.getWorkbookModel(this.unitId)
    if (!workbook) throw new Error(`Workbook not found: ${this.unitId}`)
    return workbook
  }
}

export class FChart extends ChartVisualFacade {
  getOptions(): ChartSemanticOptions { return this.chartOptions() }
  async setOptions(options: ChartSemanticOptions): Promise<this> { return this.updateChartOptions(options) }
}

/** A Pivot report facade over the same drawing, chart engine and content history. */
export class FSheetPivotChart extends ChartVisualFacade {
  getId(): string { return this.id }
  getUnitId(): string { return this.unitId }
  getSubUnitId(): string { return this.model().sheetId }
  getSourceKind(): 'range' | 'pivotTable' { return this.model().ownedPivot ? 'range' : 'pivotTable' }
  isLinkedToPivotTable(): boolean { return this.getSourceKind() === 'pivotTable' }
  getSourceRangeInfo(): PivotTableSourceInput {
    const report = this.reportModel(), source = report.source
    return { unitId: source.unitId, subUnitId: source.subUnitId, sheetName: source.sheetName,
      ...(report.pivotCacheId ? { pivotCacheId: report.pivotCacheId } : {}),
      range: { startRow: source.range.startRow, startColumn: source.range.startCol, endRow: source.range.endRow, endColumn: source.range.endCol } }
  }
  getPivotTableReference(): PivotChartTableReference | undefined {
    const chart = this.model()
    if (!chart.pivotTableId) return undefined
    const report = this.reportModel()
    return { unitId: this.unitId, subUnitId: report.anchor.subUnitId, pivotTableId: report.id }
  }
  getPivotTable(): FPivotTable | null {
    const reference = this.getPivotTableReference()
    return reference ? new FPivotTable(this.api, this.unitId, reference.pivotTableId) : null
  }
  getFieldsConfig(): PivotChartFieldsConfig {
    const report = this.reportModel()
    return cloneModel({ fields: report.fields, options: report.options, valuePosition: report.options.valuePosition, valueIndex: report.options.valueIndex ?? -1,
      ...(report.dateGroupingMode ? { dateGroupingMode: report.dateGroupingMode } : {}),
      ...(report.collapseInfo ? { collapseInfo: report.collapseInfo } : {}) })
  }
  getSourceFieldsInfo(): Array<{ id: string; name: string; fieldId: string; fieldName: string; sourceColumn: number }> {
    return getPivotSourceFields(this.workbook(), this.reportModel()).map(field => ({ ...field, id: field.fieldId, name: field.fieldName }))
  }
  getFieldItems(fieldId: string): string[] {
    const chart = this.model()
    this.assertCanReadSource(chart)
    return getPivotChartFieldItems(this.workbook(), chart, fieldId)
  }
  getFieldSetting(fieldId: string): PivotFieldModel | undefined {
    const chart = this.model()
    this.assertCanReadSource(chart)
    const field = getPivotChartConfiguredField(this.workbook(), chart, fieldId)
    return field ? cloneModel(field) : undefined
  }
  getFieldIdsByArea(area: PivotFieldArea): string[] { return pivotFieldIds(this.reportModel(), area) }
  getOptions(): PivotTableOptions { return cloneModel(this.reportModel().options) }
  getReportOptions(): PivotTableOptions { return cloneModel(this.reportModel().options) }
  getChartOptions(): ChartSemanticOptions { return this.chartOptions() }
  getControls(): PivotChartControls { return pivotChartControls(this.model()) }
  getManualFilterItemState(fieldId: string): { checkedItems: string[]; partialItems: string[] } {
    return getPivotManualFilterItemState(this.workbook(), this.reportModel(), fieldId)
  }
  getFilterCapabilities(fieldId: string): { supportsDateFilter: boolean; date1904: boolean } {
    return getPivotFieldFilterCapabilities(this.workbook(), this.reportModel(), fieldId)
  }
  getDateFilter(fieldId: string): PivotDateFilter | undefined { return getPivotDateFilter(this.reportModel(), fieldId) }
  getLabelConditionFilter(fieldId: string): PivotLabelConditionFilter | undefined { return getPivotLabelConditionFilter(this.reportModel(), fieldId) }
  async setControls(controls: Partial<PivotChartControls>, context: PivotChartCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand(PIVOT_CHART_COMMANDS.setControls, this.commandTarget(context, { controls }))
  }
  getValueFilter(fieldId: string): PivotFieldFilter | undefined { return this.getFieldSetting(fieldId)?.valueFilter }
  getValueFilters(): Array<{ fieldId: string; filter: PivotFieldFilter }> {
    return this.reportModel().fields.filter(field => field.valueFilter).map(field => ({ fieldId: field.id, filter: cloneModel(field.valueFilter!) }))
  }
  async applyReportEdit(edit: PivotChartReportEdit, context: PivotChartCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand(PIVOT_CHART_COMMANDS.edit, this.commandTarget(context, { edit }))
  }
  async configure(input: PivotChartConfigureInput, context: PivotChartCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand(PIVOT_CHART_COMMANDS.configure, this.commandTarget(context, input))
  }
  override async update(info: ChartPatch): Promise<this> {
    if (!await this.configure({ patch: info })) throw new Error('透视图设置未能提交。')
    return this
  }
  async setFieldsConfig(config: PivotChartFieldsConfig, context: PivotChartCommandContext = {}): Promise<boolean> { return this.api.executeCommand(PIVOT_CHART_FIELD_COMMANDS.setFieldsConfig, this.commandTarget(context, { pivotTableConfig: config })) }
  async resetFields(area?: PivotFieldArea, context: PivotChartCommandContext = {}): Promise<boolean> { return this.applyReportEdit({ type: 'resetFields', area }, context) }
  async addField(dataFieldId: string | number, fieldArea: PivotFieldArea, index?: number, context: PivotChartCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand(PIVOT_CHART_FIELD_COMMANDS.add, this.commandTarget(context, { dataFieldId, fieldArea, index }))
  }
  async removeField(fieldIds: string[], context: PivotChartCommandContext = {}): Promise<boolean> { return this.api.executeCommand(PIVOT_CHART_FIELD_COMMANDS.remove, this.commandTarget(context, { fieldIds })) }
  async updateFieldPosition(fieldId: string, fieldArea: PivotFieldArea, index: number, context: PivotChartCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand(PIVOT_CHART_FIELD_COMMANDS.move, this.commandTarget(context, { fieldId, fieldArea, index }))
  }
  async setOptions(options: Partial<PivotTableOptions>, context: PivotChartCommandContext = {}): Promise<boolean> { return this.api.executeCommand(PIVOT_CHART_FIELD_COMMANDS.setOptions, this.commandTarget(context, { options })) }
  async setReportOptions(options: Partial<PivotTableOptions>, context: PivotChartCommandContext = {}): Promise<boolean> { return this.setOptions(options, context) }
  async setChartOptions(options: ChartSemanticOptions): Promise<this> { return this.updateChartOptions(options) }
  async setFieldSetting(fieldId: string, setting: PivotChartFieldSetting, context: PivotChartCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand(PIVOT_CHART_FIELD_COMMANDS.setFieldSetting, this.commandTarget(context, { fieldId, setting }))
  }
  async renameField(fieldId: string, displayName: string, context: PivotChartCommandContext = {}): Promise<boolean> { return this.setFieldSetting(fieldId, { displayName }, context) }
  async setSubtotalType(fieldId: string, subtotalType: PivotAggregation, context: PivotChartCommandContext = {}): Promise<boolean> { return this.setFieldSetting(fieldId, { subtotalType }, context) }
  getShowDataAs(fieldId: string): PivotShowDataAsInfo | undefined { return this.getFieldSetting(fieldId)?.showDataAs }
  getShowDataAsBaseItems(baseFieldId: string): string[] {
    const chart = this.model()
    this.assertCanReadSource(chart)
    return getPivotChartShowDataAsBaseItems(this.workbook(), chart, baseFieldId)
  }
  getShowDataAsBaseItemOptions(baseFieldId: string): ReturnType<typeof getPivotShowDataAsBaseItemOptions> {
    const chart = this.model(), workbook = this.workbook()
    this.assertCanReadSource(chart)
    return getPivotShowDataAsBaseItemOptions(workbook, getPivotChartReport(workbook, chart), baseFieldId)
  }
  async setShowDataAs(fieldId: string, showDataAs: PivotShowDataAsInfo | null, context: PivotChartCommandContext = {}): Promise<boolean> {
    return this.applyReportEdit({ type: 'setShowDataAs', fieldId, showDataAs }, context)
  }
  async resetShowDataAs(fieldId: string, context: PivotChartCommandContext = {}): Promise<boolean> { return this.setShowDataAs(fieldId, null, context) }
  getAxisState(area: PivotAxisArea = 'row'): PivotAxisState {
    const chart = this.model()
    this.assertCanReadSource(chart)
    return cloneModel(getPivotChartAxisState(this.workbook(), chart, area))
  }
  getCollapse(fieldId: string, item?: string): boolean {
    const report = this.reportModel(), field = getPivotChartConfiguredField(this.workbook(), this.model(), fieldId)
    if (!field || field.area !== 'row') throw new Error('透视图展开折叠需要行字段。')
    return getPivotCollapse(report, field.id, item)
  }
  getCollapseItems(fieldId: string): string[] {
    const chart = this.model()
    this.assertCanReadSource(chart)
    return getPivotChartCollapseItems(this.workbook(), chart, fieldId)
  }
  async setCollapse(fieldId: string, collapse: boolean, item?: string, context: PivotChartCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand(PIVOT_HIERARCHY_COMMANDS.chartSetCollapse, { ...this.commandTarget(context), fieldId, collapse, item })
  }
  async setCategoryLevel(fieldId: string, context: PivotChartCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand(PIVOT_HIERARCHY_COMMANDS.chartSetCategoryLevel, { ...this.commandTarget(context), fieldId })
  }
  async stepCategoryLevel(direction: 'expand' | 'collapse', context: PivotChartCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand(PIVOT_HIERARCHY_COMMANDS.chartStepCategoryLevel, { ...this.commandTarget(context), direction })
  }
  async setLabelSort(fieldId: string, info: { type: 'ascending' | 'descending' }, context: PivotChartCommandContext = {}): Promise<boolean> { return this.api.executeCommand(PIVOT_CHART_FIELD_COMMANDS.setSort, this.commandTarget(context, { fieldId, info })) }
  async clearLabelSort(fieldId: string, context: PivotChartCommandContext = {}): Promise<boolean> { return this.api.executeCommand(PIVOT_CHART_FIELD_COMMANDS.setSort, this.commandTarget(context, { fieldId })) }
  async setLabelManualFilter(fieldId: string, items: string[] | null, isAll = false, context: PivotChartCommandContext = {}, partialItems?: string[]): Promise<boolean> {
    return this.api.executeCommand(PIVOT_CHART_FIELD_COMMANDS.setFilter, this.commandTarget(context, { fieldId, items, isAll, partialItems }))
  }
  async clearFilters(fieldId: string, context: PivotChartCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand(PIVOT_CHART_FIELD_COMMANDS.setFilter, this.commandTarget(context, { fieldId, items: [], clearAllFilters: true }))
  }
  async setDateFilter(fieldId: string, filterInfo?: PivotDateFilterInput | null, context: PivotChartCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand(PIVOT_CHART_FIELD_COMMANDS.setDateFilter, this.commandTarget(context, { fieldId, filterInfo }))
  }
  async clearDateFilter(fieldId: string, context: PivotChartCommandContext = {}): Promise<boolean> { return this.setDateFilter(fieldId, undefined, context) }
  async setLabelConditionFilter(fieldId: string, filterInfo?: PivotLabelConditionInput | null, context: PivotChartCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand(PIVOT_CHART_FIELD_COMMANDS.setLabelConditionFilter, this.commandTarget(context, { fieldId, filterInfo }))
  }
  async clearLabelConditionFilter(fieldId: string, context: PivotChartCommandContext = {}): Promise<boolean> { return this.setLabelConditionFilter(fieldId, undefined, context) }
  async setValueFilter(fieldId: string, filter: PivotFieldFilter | null, context: PivotChartCommandContext = {}): Promise<boolean> { return this.api.executeCommand(PIVOT_CHART_FIELD_COMMANDS.setValueFilter, this.commandTarget(context, { fieldId, valueFilterInfo: filter })) }
  async clearValueFilter(fieldId: string, context: PivotChartCommandContext = {}): Promise<boolean> { return this.setValueFilter(fieldId, null, context) }
  async setNumberGroup(fieldId: string, group: PivotNumberGroup | null, context: PivotChartCommandContext = {}): Promise<boolean> { return this.applyReportEdit({ type: 'setNumberGroup', fieldId, group }, context) }
  async setDateGroupingMode(mode: PivotDateGroupingMode, context: PivotChartCommandContext = {}): Promise<boolean> { return this.applyReportEdit({ type: 'setDateGroupingMode', mode }, context) }
  async setDateGroupType(fieldId: string, dateType: PivotDateGroupType | null, context: PivotChartCommandContext = {}): Promise<boolean> { return this.api.executeCommand(PIVOT_CHART_FIELD_COMMANDS.setDateGroup, this.commandTarget(context, { fieldId, dateType })) }
  async setExcelDateGroup(fieldId: string, dateType: PivotDateGroupType, context: PivotChartCommandContext = {}): Promise<boolean> { return this.applyReportEdit({ type: 'setDateGroup', fieldId, dateType, excelLike: true }, context) }
  async setManualGroups(fieldId: string, groups: PivotManualGroup[], context: PivotChartCommandContext = {}): Promise<boolean> { return this.applyReportEdit({ type: 'setManualGroups', fieldId, groups }, context) }
  getValuesPosition(): { position: PivotValuePosition; index: number } { return getPivotValuesPosition(this.reportModel()) }
  async updateValuePosition(position: PivotValuePositionInput, indexOrContext: number | PivotChartCommandContext = -1,
    context: PivotChartCommandContext = {}): Promise<boolean> {
    const index = typeof indexOrContext === 'number' ? indexOrContext : -1
    const target = typeof indexOrContext === 'number' ? context : indexOrContext
    const state = normalizePivotValuesPosition(normalizePivotValuePositionInput(position), index)
    return this.applyReportEdit({ type: 'updateValuePosition', position: state.position, index: state.index }, target)
  }
  async refresh(context: PivotChartCommandContext = {}): Promise<boolean> { return this.api.executeCommand(PIVOT_CHART_COMMANDS.refresh, this.commandTarget(context)) }
  override async remove(context: PivotChartCommandContext = {}): Promise<boolean> { return this.api.executeCommand(PIVOT_CHART_COMMANDS.remove, this.commandTarget(context)) }
  private reportModel(): PivotTableModel {
    const chart = this.model()
    this.assertCanReadSource(chart)
    return getPivotChartReport(this.workbook(), chart)
  }
  private commandTarget(context: PivotChartCommandContext, extra: object = {}): object {
    const chart = this.model()
    return { ...context, ...extra, unitId: this.unitId, sheetId: chart.sheetId, pivotChartId: this.id }
  }
}

/** Visual configuration delegates to the existing Chart builder. Report source remains typed. */
export class PivotChartConfigBuilder {
  private readonly visual: ChartConfigBuilder
  private source?: PivotChartSourceSpec
  private fields?: PivotChartFieldsConfig
  private readonly api: OfficeStudio;
  private readonly unitId: string;
  private readonly sheetId: string;
  constructor(api: OfficeStudio, unitId: string, sheetId: string, type: ChartType) {
    this.api = api; this.unitId = unitId; this.sheetId = sheetId;
     this.visual = new ChartConfigBuilder(type) }
  setSource(input: string | FRange | FRangeCoordinates | PivotTableSourceInput): this {
    if (typeof input === 'object' && !(input instanceof FRange) && 'subUnitId' in input) {
      if (input.unitId !== this.unitId) throw new Error('透视图来源必须属于同一工作簿。')
      this.source = { kind: 'range', sourceRangeInfo: cloneModel(input) }
      return this
    }
    const range = input instanceof FRange ? input : typeof input === 'string'
      ? new FWorksheet(this.api, this.unitId, this.sheetId).getRange(input) : new FWorksheet(this.api, this.unitId, this.sheetId).getRange(input)
    if (range.getUnitId() !== this.unitId) throw new Error('透视图来源必须属于同一工作簿。')
    const sheet = this.api.getWorkbookModel(this.unitId)?.sheets.find(candidate => candidate.id === range.getSheetId())
    if (!sheet) throw new Error('透视图来源工作表不存在。')
    this.source = { kind: 'range', sourceRangeInfo: { unitId: this.unitId, subUnitId: sheet.id, sheetName: sheet.name, range: range.getRange() } }
    return this
  }
  setPivotTable(pivot: FPivotTable): this { return this.setPivotTableReference({ unitId: pivot.getUnitId(), subUnitId: pivot.getSubUnitId(), pivotTableId: pivot.getPivotTableId() }) }
  setPivotTableReference(reference: PivotChartTableReference): this {
    if (reference.unitId !== this.unitId) throw new Error('关联透视表必须属于同一工作簿。')
    this.source = { kind: 'pivotTable', pivotTableRef: cloneModel(reference) }
    return this
  }
  setInitialFieldsConfig(fields: PivotChartFieldsConfig): this { this.fields = cloneModel(fields); return this }
  setType(type: ChartType): this { this.visual.setType(type); return this }
  setPosition(cell: string): this { this.visual.setPosition(cell); return this }
  setAbsolutePosition(x: number, y: number): this { this.visual.setAbsolutePosition(x, y); return this }
  setSize(width: number, height: number): this { this.visual.setSize(width, height); return this }
  setTitle(title: ChartTitleSpec | undefined): this { this.visual.setTitle(title); return this }
  clearTitle(): this { this.visual.clearTitle(); return this }
  setSubtitle(title: ChartSubtitleSpec | undefined): this { this.visual.setSubtitle(title); return this }
  clearSubtitle(): this { this.visual.clearSubtitle(); return this }
  setLegend(legend: ChartLegendSpec): this { this.visual.setLegend(legend); return this }
  clearLegend(): this { this.visual.clearLegend(); return this }
  setPalette(palette: readonly string[]): this { this.visual.setPalette(palette); return this }
  setVisualOptions(options: ChartSemanticOptions): this { this.visual.setOptions(options); return this }
  build(): PivotChartInfo {
    if (!this.source) throw new TypeError('请选择独立范围或关联透视表来源。')
    const { source: _source, pivotTableId: _pivotTableId, ownedPivot: _ownedPivot, ...visual } = this.visual.build()
    return { ...visual, source: cloneModel(this.source), ...(this.fields ? { initialFieldsConfig: cloneModel(this.fields) } : {}) }
  }
}

/** Structured-table filter and sort facade. Numeric filter indices are relative; sort criteria use absolute columns. */
export class FSheetTable {
  private readonly api: OfficeStudio;
  readonly unitId: string;
  readonly id: string;
  constructor(api: OfficeStudio, unitId: string, id: string) {
    this.api = api; this.unitId = unitId; this.id = id;
    }
  private model(): { workbook: WorkbookModel; sheet: SpreadsheetSheet; table: SheetTableModel } {
    const workbook = this.api.getWorkbookModel(this.unitId)
    if (!workbook) throw new Error('表格工作簿已关闭。')
    const table = requireSheetTable(workbook, this.id), sheet = workbook.sheets.find(sheet => sheet.id === table.sheetId)
    if (!sheet) throw new Error('表格工作表已关闭。')
    this.api.assertCanViewRange(this.unitId, sheet.id, table.range)
    return { workbook, sheet, table }
  }
  private target(context: SheetTableCommandContext = {}): SheetTableFilterTarget {
    const { table } = this.model()
    return { unitId: this.unitId, sheetId: table.sheetId, tableId: table.id,
      expectedRevision: context.expectedRevision ?? this.api.getWorkbookRevision(this.unitId),
      expectedHistoryGeneration: context.expectedHistoryGeneration ?? this.api.editor.history.captureSavepoint(this.unitId).generation,
      expectedUserId: context.expectedUserId ?? this.api.currentUserId, host: context.host }
  }
  getId(): string { return this.model().table.id }
  getInfo(): SheetTableInfoWithUnitId { return sheetTableInfo(this.model().table, this.unitId) }
  getName(): string { return this.model().table.name }
  getStyleName(): string { return this.model().table.styleName }
  isShowHeader(): boolean { return this.model().table.showHeaderRow }
  setConfig(config: Omit<SheetTableConfigInput, keyof SheetTableFilterTarget>, context: SheetTableCommandContext = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_CONFIG_COMMAND, { ...config, ...this.target(context) })
    return this
  }
  setName(name: string, context: SheetTableCommandContext = {}): this { return this.setConfig({ name }, context) }
  setTheme(theme: string, context: SheetTableCommandContext = {}): this { return this.setConfig({ theme }, context) }
  addTheme(themeStyle: RangeThemeStyle | SheetRangeThemeStyleJson, context: SheetTableCommandContext = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_THEME_COMMANDS.add, { ...this.target(context),
      ...(themeStyle instanceof RangeThemeStyle ? { themeStyle } : { themeStyleJson: themeStyle }) })
    return this
  }
  removeTheme(themeName: string, context: SheetTableCommandContext = {}): boolean {
    return this.api.executeCommandSync(SHEET_TABLE_THEME_COMMANDS.remove, { ...this.target(context), themeName })
  }
  setHeaderVisible(showHeader: boolean, context: SheetTableCommandContext = {}): this { return this.setConfig({ options: { showHeader } }, context) }
  setDesign(config: Omit<SheetTableDesignInput, keyof SheetTableFilterTarget>, context: SheetTableCommandContext = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_DESIGN_COMMAND, { ...config, ...this.target(context) }); return this
  }
  setTotalsRowVisible(visible: boolean, context: SheetTableCommandContext = {}): this { return this.setDesign({ showTotalsRow: visible }, context) }
  setTotalsRowColumn(config: SheetTableDesignColumnInput, context: SheetTableCommandContext = {}): this { return this.setDesign({ totalsColumns: [config] }, context) }
  setRowStripes(visible: boolean, context: SheetTableCommandContext = {}): this { return this.setDesign({ showRowStripes: visible }, context) }
  setColumnStripes(visible: boolean, context: SheetTableCommandContext = {}): this { return this.setDesign({ showColumnStripes: visible }, context) }
  setFirstColumnEmphasis(visible: boolean, context: SheetTableCommandContext = {}): this { return this.setDesign({ showFirstColumn: visible }, context) }
  setLastColumnEmphasis(visible: boolean, context: SheetTableCommandContext = {}): this { return this.setDesign({ showLastColumn: visible }, context) }
  setRange(range: SheetTableConfigRange | string, context: SheetTableCommandContext = {}): this {
    const parsed = typeof range === 'string' ? parseSheetAddress(range, { rowCount: 1_048_576, columnCount: 16_384 }) : undefined
    if (typeof range === 'string' && !parsed) throw new RangeError('表格新范围无效。')
    const bounds = parsed ? { startRow: parsed.range.startRow, endRow: parsed.range.endRow, startCol: parsed.range.startColumn, endCol: parsed.range.endColumn }
      : range as SheetTableConfigRange
    return this.setConfig({ updateRange: { newRange: bounds } }, context)
  }
  remove(context: SheetTableCommandContext = {}): boolean { return this.api.executeCommandSync(DELETE_SHEET_TABLE_COMMAND, this.target(context)) }
  /** Office-compatible extension; conversion preserves formatting and makes table references ordinary A1. */
  async convertToRange(options: SheetTableConvertOptions & Pick<SheetTableConvertInput, 'maxMaterializationBytes' | 'timeoutMs'> = {}, context: SheetTableCommandContext = {}): Promise<boolean> {
    const params = bindSheetTableConvertOptions({ ...this.target(context), maxMaterializationBytes: options.maxMaterializationBytes, timeoutMs: options.timeoutMs }, options)
    return this.api.executeCommand(SHEET_TABLE_CONVERT_COMMAND, params)
  }
  getSheetId(): string { return this.model().table.sheetId }
  getRange(): FRange {
    const { table } = this.model()
    return new FRange(this.api, this.unitId, table.sheetId, { startRow: table.range.startRow, endRow: table.range.endRow,
      startColumn: table.range.startCol, endColumn: table.range.endCol })
  }
  getColumns(): SheetTableModel['columns'] { return cloneModel(this.model().table.columns) }
  getAutoFilter(): SheetTableModel['autoFilter'] {
    const { workbook, sheet, table } = this.model(), copy = cloneModel(table)
    refreshSheetTableFilter(sheet, copy, workbook)
    return copy.autoFilter === undefined ? undefined : cloneModel(copy.autoFilter)
  }
  getSortInfo(): SheetTableModel['sortInfo'] { const info = this.model().table.sortInfo; return info === undefined ? undefined : cloneModel(info) }
  clearSortState(context: SheetTableCommandContext = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_FILTER_COMMANDS.setSortState, { ...this.target(context) })
    return this
  }
  isShowAutoFilter(): boolean { return this.model().table.showAutoFilter !== false }
  setFilterCriteria(column: string | number, criteria: SheetFilterCriteria | null, context: SheetTableCommandContext = {}): this {
    const target = this.target(context), field = typeof column === 'string' ? { columnId: column } : { column }
    sheetTableColumnIndex(this.model().table, field)
    this.api.executeCommandSync(SHEET_TABLE_FILTER_COMMANDS.setColumn, { ...target, ...field, criteria })
    return this
  }
  /** Public condition DTO accepts Date inputs at this boundary and stores canonical ISO text. */
  setCondition(column: string | number, filterInfo: unknown, context: SheetTableCommandContext = {}): this {
    const field = typeof column === 'string' ? { columnId: column } : { column }
    this.api.executeCommandSync(SHEET_TABLE_FILTER_COMMANDS.setColumn, { ...this.target(context), ...field,
      tableFilter: { filterType: 'condition', filterInfo } })
    return this
  }
  insertSelectedColumns(context: SheetTableCommandContext & Pick<SheetTableColumnCommandInput, 'dismantlePartialMerges'> = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_SELECTION_COLUMN_COMMANDS.insert, { ...this.target(context), dismantlePartialMerges: context.dismantlePartialMerges })
    return this
  }
  removeSelectedColumns(context: SheetTableCommandContext & Pick<SheetTableColumnCommandInput, 'dismantlePartialMerges'> = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_SELECTION_COLUMN_COMMANDS.remove, { ...this.target(context), dismantlePartialMerges: context.dismantlePartialMerges })
    return this
  }
  /** Absolute worksheet index; inserts only through the table's row band and its trailing content. */
  insertColumnsAt(index: number, count = 1, context: SheetTableCommandContext & Pick<SheetTableColumnCommandInput, 'dismantlePartialMerges'> = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_COLUMN_COMMANDS.insert, { ...this.target(context), index, count, dismantlePartialMerges: context.dismantlePartialMerges })
    return this
  }
  removeColumnsAt(index: number, count = 1, context: SheetTableCommandContext & Pick<SheetTableColumnCommandInput, 'dismantlePartialMerges'> = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_COLUMN_COMMANDS.remove, { ...this.target(context), index, count, dismantlePartialMerges: context.dismantlePartialMerges })
    return this
  }
  /** Local explicit-row API. Indices are absolute; header and totals are excluded. */
  insertRowsAt(index: number, count = 1, context: SheetTableCommandContext & Pick<SheetTableRowCommandInput, 'dismantlePartialMerges'> = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_ROW_COMMANDS.insert, { ...this.target(context), index, count, dismantlePartialMerges: context.dismantlePartialMerges })
    return this
  }
  removeRowsAt(index: number, count = 1, context: SheetTableCommandContext & Pick<SheetTableRowCommandInput, 'dismantlePartialMerges'> = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_ROW_COMMANDS.remove, { ...this.target(context), index, count, dismantlePartialMerges: context.dismantlePartialMerges })
    return this
  }
  /** Append data immediately before a visible totals row. */
  appendRows(count = 1, context: SheetTableCommandContext & Pick<SheetTableRowCommandInput, 'dismantlePartialMerges'> = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_ROW_COMMANDS.append, { ...this.target(context), count, dismantlePartialMerges: context.dismantlePartialMerges })
    return this
  }
  setColumnFormula(columnId: string, formula: string, formulaIsArray?: boolean, context: SheetTableCommandContext = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_CALCULATED_COLUMN_COMMAND, { ...this.target(context), calculatedColumn: { columnId, formula, formulaIsArray } })
    return this
  }
  clearFilter(column?: string | number, context: SheetTableCommandContext = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_FILTER_COMMANDS.clear, { ...this.target(context),
      ...(typeof column === 'string' ? { columnId: column } : column === undefined ? {} : { column }) })
    return this
  }
  removeFilter(context: SheetTableCommandContext = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_FILTER_COMMANDS.configure, { ...this.target(context), columns: {}, remove: true })
    return this
  }
  reapplyFilter(context: SheetTableCommandContext = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_FILTER_COMMANDS.reapply, this.target(context))
    return this
  }
  setShowAutoFilter(visible: boolean, context: SheetTableCommandContext = {}): this {
    return this.setFilterButtons({ showAutoFilter: visible }, context)
  }
  setFilterButtons(config: Pick<SheetTableFilterButtonsInput, 'showAutoFilter' | 'columns'>, context: SheetTableCommandContext = {}): this {
    this.api.executeCommandSync(SHEET_TABLE_CONFIG_COMMAND, { ...this.target(context), filterButtons: config })
    return this
  }
  async sort(criteria: readonly SheetSortCriterion[], options: SortRangeApiOptions = {}, context: SheetTableCommandContext = {}): Promise<this> {
    options.signal?.throwIfAborted(); options.assertCurrent?.()
    const accepted = await this.api.executeCommand(SHEET_TABLE_FILTER_COMMANDS.sort, { ...this.target(context), criteria,
      locale: options.locale, signal: options.signal, timeoutMs: options.timeoutMs, onProgress: options.onProgress, assertCurrent: options.assertCurrent })
    if (!accepted) throw new Error('表格排序未提交。')
    return this
  }
}

export class FRange {
  private readonly api: OfficeStudio
  readonly unitId: string
  readonly sheetId: string
  private readonly range: FRangeCoordinates

  constructor(
    api: OfficeStudio,
    unitId: string,
    sheetId: string,
    range: FRangeCoordinates
  ) {
    this.api = api
    this.unitId = unitId
    this.sheetId = sheetId
    this.range = normalizeRange(range)
  }

  getUnitId(): string { return this.unitId }
  getSheetId(): string { return this.sheetId }
  getRange(): FRangeCoordinates { return { ...this.range } }
  getCustomMetaData(): SheetCustomMetadata {
    const { sheet, access } = sheetDataQuery(this.api, this.unitId, this.sheetId)
    return sheetCellCustomMetadata(sheet, this.range.startRow, this.range.startColumn, access)
  }
  getCustomMetaDatas(): SheetCustomMetadata[][] {
    const { sheet, access } = sheetDataQuery(this.api, this.unitId, this.sheetId)
    return sheetRangeCustomMetadata(sheet, toCellRange(this.range), access)
  }
  setCustomMetaData(custom: SheetCustomMetadata): this {
    this.api.executeCommandSync(SHEET_CUSTOM_METADATA_COMMANDS.range, { unitId: this.unitId, subUnitId: this.sheetId,
      range: this.range, customMetadata: { custom } }); return this
  }
  setCustomMetaDatas(customs: SheetCustomMetadata[][]): this {
    assertMatrixSize(customs, this.getHeight(), this.getWidth())
    this.api.executeCommandSync(SHEET_CUSTOM_METADATA_COMMANDS.range, { unitId: this.unitId, subUnitId: this.sheetId,
      range: this.range, customMetadata: customs.map(row => row.map(custom => ({ custom }))) }); return this
  }
  isBlank(): boolean {
    const { sheet, access } = sheetDataQuery(this.api, this.unitId, this.sheetId)
    return sheetRangeIsBlank(sheet, toCellRange(this.range), access)
  }
  getDataRegion(dimension?: SheetCellShiftDimension): FRange {
    const { sheet, access } = sheetDataQuery(this.api, this.unitId, this.sheetId)
    return new FRange(this.api, this.unitId, this.sheetId, fromCellRange(sheetDataRegion(sheet, toCellRange(this.range), dimension, access)))
  }
  offset(rowOffset: number, columnOffset: number, numRows?: number, numColumns?: number): FRange {
    return new FRange(this.api, this.unitId, this.sheetId, fromCellRange(offsetSheetRange(toCellRange(this.range), rowOffset, columnOffset, numRows, numColumns)))
  }
  activateAsCurrentCell(): this {
    const { sheet, access } = sheetDataQuery(this.api, this.unitId, this.sheetId)
    const active = this.api.getSelection()
    const current = this.api.editor.state.activeKind === 'workbook' && active?.unitId === this.unitId && active.sheetId === this.sheetId
      ? this.api.getSelectionState(this.unitId, this.sheetId) : null
    access.assertReadable?.(toCellRange(this.range))
    access.assertCurrent?.()
    const selected = current ? normalizeSheetSelection(
      current.ranges.map(range => ({ ...toCellRange(range), ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) })),
      sheet, { activeRangeIndex: current.activeRangeIndex, primary: current.primary },
    ) : undefined
    const state = planSheetCurrentCellSelection(sheet, toCellRange(this.range), selected)
    access.assertCurrent?.()
    this.api.setSelections(this.unitId, this.sheetId, state.ranges.map(range => ({ ...fromCellRange(range),
      ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) })), { activeRangeIndex: state.activeRangeIndex, primary: state.primary })
    return this
  }
  generateHTML(): string { return generateSheetRangeHtml(this.api, { unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range) }) }
  generateHTMLAsync(options: { signal?: AbortSignal } = {}): Promise<string> {
    return generateSheetRangeHtmlAsync(this.api, { unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range) }, options.signal)
  }
  getScreenshot(options: { includeHeaders?: boolean } = {}): string | false {
    if (!options || typeof options !== 'object' || Array.isArray(options) || ![Object.prototype, null].includes(Object.getPrototypeOf(options))
      || Object.getOwnPropertySymbols(options).length || Object.values(Object.getOwnPropertyDescriptors(options)).some(property => !property.enumerable || !('value' in property))
      || Object.keys(options).some(key => key !== 'includeHeaders') || options.includeHeaders !== undefined && typeof options.includeHeaders !== 'boolean') throw new TypeError('截图选项无效。')
    const range = toCellRange(this.range)
    this.api.assertCanViewRange(this.unitId, this.sheetId, range)
    return requestSheetPrintScreenshot(this.api, this.unitId, { sheetId: this.sheetId, range, includeHeaders: options.includeHeaders })
  }
  insertCells(shiftDimension: SheetCellShiftDimension): void {
    if (shiftDimension !== SheetCellShiftDimensions.ROWS && shiftDimension !== SheetCellShiftDimensions.COLUMNS) throw new TypeError('单元格插入方向无效。')
    this.api.executeCommandSync(shiftDimension === SheetCellShiftDimensions.ROWS ? SHEET_CELL_SHIFT_COMMANDS.down : SHEET_CELL_SHIFT_COMMANDS.right,
      { unitId: this.unitId, subUnitId: this.sheetId, range: this.range })
  }
  deleteCells(shiftDimension: SheetCellShiftDimension): void {
    if (shiftDimension !== SheetCellShiftDimensions.ROWS && shiftDimension !== SheetCellShiftDimensions.COLUMNS) throw new TypeError('单元格删除方向无效。')
    this.api.executeCommandSync(shiftDimension === SheetCellShiftDimensions.ROWS ? SHEET_CELL_SHIFT_COMMANDS.up : SHEET_CELL_SHIFT_COMMANDS.left,
      { unitId: this.unitId, subUnitId: this.sheetId, range: this.range })
  }
  useThemeStyle(themeName: string | null | undefined): void {
    this.api.executeCommandSync(SHEET_RANGE_THEME_COMMANDS.set, { unitId: this.unitId, subUnitId: this.sheetId, range: this.range, themeName })
  }
  removeThemeStyle(themeName: string): void {
    this.api.executeCommandSync(SHEET_RANGE_THEME_COMMANDS.remove, { unitId: this.unitId, subUnitId: this.sheetId, range: this.range, themeName })
  }
  getUsedThemeStyle(): string | undefined { return sheetUsedRangeThemeRule(this.sheet(), toCellRange(this.range))?.themeName }
  getRow(): number { return this.range.startRow }
  getLastRow(): number { return this.range.endRow }
  getColumn(): number { return this.range.startColumn }
  getLastColumn(): number { return this.range.endColumn }
  getHeight(): number { return this.range.endRow - this.range.startRow + 1 }
  getWidth(): number { return this.range.endColumn - this.range.startColumn + 1 }
  getA1Notation(withSheet = false): string {
    const first = cellAddress(this.range.startRow, this.range.startColumn)
    const last = cellAddress(this.range.endRow, this.range.endColumn)
    const ref = this.range.rangeType === 1 ? `${this.range.startRow + 1}:${this.range.endRow + 1}`
      : this.range.rangeType === 2 ? `${first.replace(/\d+$/, '')}:${last.replace(/\d+$/, '')}`
        : first === last ? first : `${first}:${last}`
    const sheetName = this.sheet().name.replaceAll("'", "''")
    return withSheet ? `'${sheetName}'!${ref}` : ref
  }
  getValue(): CellScalar { return this.cellAt(this.range.startRow, this.range.startColumn)?.value ?? null }
  getValues(): CellScalar[][] { return this.mapCells((cell) => cell?.value ?? null) }
  getRawValue(): CellScalar { return this.getValue() }
  getRawValues(): CellScalar[][] { return this.getValues() }
  getDisplayValue(): string { return this.formattedCell(this.cellAt(this.range.startRow, this.range.startColumn)) }
  getDisplayValues(): string[][] { return this.mapCells(cell => this.formattedCell(cell)) }
  getFormula(): string { return this.cellAt(this.range.startRow, this.range.startColumn)?.formula ?? '' }
  getFormulas(): string[][] { return this.mapCells((cell) => cell?.formula ?? '', true) }
  getUrl(): string {
    const first = cellAddress(this.range.startRow, this.range.startColumn), last = cellAddress(this.range.endRow, this.range.endColumn)
    return `#gid=${encodeURIComponent(this.sheetId)}&range=${encodeURIComponent(first === last ? first : `${first}:${last}`)}`
  }
  getHyperLinks(): SheetRangeHyperlink[] {
    const bounds = toCellRange(this.range)
    this.api.assertCanViewRange(this.unitId, this.sheetId, bounds)
    const result: SheetRangeHyperlink[] = []
    for (const cell of Object.values(this.sheet().cells)) {
      if (cell.row < bounds.startRow || cell.row > bounds.endRow || cell.col < bounds.startCol || cell.col > bounds.endCol || cell.formula) continue
      const text = String(cell.value ?? '')
      const first = cell.hyperlink ? { id: cell.id, target: cell.hyperlink, display: text, tooltip: readSheetHyperlinkTooltip(cell) }
        : sheetRichTextHyperlinks(cell.richText, text)[0]
      if (first) result.push({ id: first.id ?? `${cell.id}:0`, row: cell.row, column: cell.col, url: first.target,
        label: first.display, tooltip: first.tooltip })
    }
    return result.sort((left, right) => left.row - right.row || left.column - right.column)
  }
  setHyperLink(url: string, label?: string, tooltip?: string): Promise<boolean> {
    return this.setHyperlinkAtTopLeft({ target: url, display: label ?? '', tooltip })
  }
  async updateHyperLink(url: string, label?: string, tooltip?: string): Promise<boolean> {
    const { startRow: row, startColumn: column } = this.range
    this.api.assertCanViewRange(this.unitId, this.sheetId, { startRow: row, endRow: row, startCol: column, endCol: column })
    const cell = this.sheet().cells[`${row}:${column}`], text = String(cell?.value ?? '')
    const link = cell?.hyperlink ? undefined : sheetRichTextHyperlinks(cell?.richText, text)[0]
    if (!cell?.hyperlink && !link || cell?.formula) throw new Error('No hyperlink found in the top left cell of the range')
    return this.setHyperlinkAtTopLeft({ target: url, display: label ?? link?.display ?? text, tooltip,
      span: link ? { start: link.start, end: link.end, expectedText: text, linkId: link.id } : undefined })
  }
  cancelHyperLink(hyperlink?: SheetRangeHyperlink): boolean {
    const links = this.getHyperLinks(), sheet = this.sheet()
    const selected = hyperlink ? links.filter(link => link.id === hyperlink.id && link.row === hyperlink.row && link.column === hyperlink.column) : links
    if (!selected.length) return hyperlink === undefined
    const targets = selected.map(({ row, column }) => {
      const cell = sheet.cells[`${row}:${column}`]!, text = String(cell.value ?? '')
      const link = cell.hyperlink ? undefined : sheetRichTextHyperlinks(cell.richText, text)[0]
      return { row, col: column, span: link ? { start: link.start, end: link.end, expectedText: text, linkId: link.id } : undefined }
    })
    return this.api.executeCommandSync(REMOVE_SHEET_HYPERLINK_COMMAND, { unitId: this.unitId, sheetId: this.sheetId, targets })
  }
  getRichTextHyperLinks(): SheetRichTextHyperlink[] {
    const { startRow: row, startColumn: col } = this.range
    this.api.assertCanViewRange(this.unitId, this.sheetId, { startRow: row, endRow: row, startCol: col, endCol: col })
    const cell = this.sheet().cells[`${row}:${col}`]
    return cell?.formula ? [] : sheetRichTextHyperlinks(cell?.richText, String(cell?.value ?? ''))
  }
  /** Visible pictures in the top-left cell, in public body order. Includes unlinked targets. */
  getPictureHyperLinks(): SheetPictureLinkSelection[] {
    const cell = this.cellAt(this.range.startRow, this.range.startColumn)
    if (!cell || cell.formula) return []
    if (!cell.metadata?.publicBody && cell.image?.id) {
      if ((cell.image.metadata?.publicDrawing as { visible?: boolean } | undefined)?.visible === false) return []
      return [{ pictureId: cell.image.id, expectedTarget: cell.hyperlink ?? null }]
    }
    const result: SheetPictureLinkSelection[] = []
    for (const atom of sheetCellBodyContent(cell)?.atoms ?? []) {
      if (atom.kind !== 'image' || (atom.image.metadata?.publicDrawing as { visible?: boolean } | undefined)?.visible === false) continue
      result.push({ pictureId: atom.image.id, expectedTarget: atom.link?.hyperlink ?? cell.hyperlink ?? null,
        ...(atom.link?.hyperlinkId !== undefined && { linkId: atom.link.hyperlinkId }) })
    }
    return result
  }
  setPictureHyperLink(selection: SheetPictureLinkSelection, url: string, tooltip?: string): Promise<boolean> {
    return this.setHyperlinkAtTopLeft({ target: url, display: '', tooltip, span: { ...selection } })
  }
  cancelPictureHyperLink(selection: SheetPictureLinkSelection): boolean {
    return this.api.executeCommandSync(REMOVE_SHEET_HYPERLINK_COMMAND, { unitId: this.unitId, sheetId: this.sheetId,
      row: this.range.startRow, col: this.range.startColumn, span: { ...selection } })
  }
  setRichTextHyperLink(span: SheetHyperlinkSpan, url: string, label?: string, tooltip?: string): Promise<boolean> {
    return this.setHyperlinkAtTopLeft({ target: url, display: label ?? '', tooltip, span })
  }
  cancelRichTextHyperLink(span: SheetHyperlinkSpan): boolean {
    return this.api.executeCommandSync(REMOVE_SHEET_HYPERLINK_COMMAND, { unitId: this.unitId, sheetId: this.sheetId,
      row: this.range.startRow, col: this.range.startColumn, span })
  }
  autoFill(targetRange: FRange, applyType?: SheetFillApplyType): Promise<boolean> {
    if (!(targetRange instanceof FRange) || targetRange.api !== this.api || targetRange.unitId !== this.unitId || targetRange.sheetId !== this.sheetId) {
      throw new TypeError('自动填充的源范围和目标范围必须属于同一工作簿及工作表。')
    }
    const source = toCellRange(this.range), target = toCellRange(targetRange.getRange())
    if (target.startRow > source.startRow || target.endRow < source.endRow || target.startCol > source.startCol || target.endCol < source.endCol) {
      throw new RangeError('自动填充的目标必须包含源范围。')
    }
    resolveSheetFillTarget(source, target, false)
    const command = (target.endRow - target.startRow + 1) * (target.endCol - target.startCol + 1) > 100_000
      ? `${SHEET_AUTO_FILL_COMMAND}-async` : SHEET_AUTO_FILL_COMMAND
    return this.api.executeCommand(command, { unitId: this.unitId, subUnitId: this.sheetId,
      sourceRange: source, targetRange: target, applyType: sheetFillApplyType(applyType) })
  }
  autoFillAsync(targetRange: FRange, applyType?: SheetFillApplyType,
    options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<boolean> {
    if (!(targetRange instanceof FRange) || targetRange.api !== this.api || targetRange.unitId !== this.unitId || targetRange.sheetId !== this.sheetId) {
      throw new TypeError('自动填充的源范围和目标范围必须属于同一工作簿及工作表。')
    }
    const source = toCellRange(this.range), target = toCellRange(targetRange.getRange())
    if (target.startRow > source.startRow || target.endRow < source.endRow || target.startCol > source.startCol || target.endCol < source.endCol) throw new RangeError('自动填充的目标必须包含源范围。')
    resolveSheetFillTarget(source, target, false)
    return this.api.executeCommand(`${SHEET_AUTO_FILL_COMMAND}-async`, { ...options, unitId: this.unitId, sheetId: this.sheetId,
      sourceRange: source, targetRange: target, applyType: sheetFillApplyType(applyType) })
  }
  copyAsync(options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions
    & { copyType?: 'copy' | 'cut'; formulaOnly?: boolean } = {}): Promise<import('../features/sheet-workbench/sheet-clipboard-types.ts').SheetClipboardCopyResult> {
    const command = options.copyType === 'cut' ? 'sheet.command.cut-async' : options.formulaOnly ? 'sheet.command.copy-formulas-async' : 'sheet.command.copy-async'
    return this.api.executeCommand(command, { ...options, unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range) })
  }
  pasteAsync(options: Omit<import('../features/sheet-workbench/sheet-clipboard-types.ts').SheetClipboardCommandInput,
    'unitId' | 'sheetId' | 'subUnitId' | 'range' | 'target' | 'host'> = {}): Promise<import('../features/sheet-workbench/sheet-clipboard-types.ts').SheetClipboardPasteResult> {
    return this.api.executeCommand('sheet.command.paste-async', { ...options, unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range) })
  }
  pasteLinkAsync(options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions & { clipboardId?: string } = {}): Promise<import('../features/sheet-workbench/sheet-clipboard-types.ts').SheetClipboardPasteResult> {
    return this.api.executeCommand('sheet.command.paste-link-async', { ...options, unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range) })
  }
  getDataValidation(): DataValidationRule | null { return new FWorksheet(this.api, this.unitId, this.sheetId).getDataValidation(this.range) }
  getDataValidationSelection(): SheetValidationSelection { return new FWorksheet(this.api, this.unitId, this.sheetId).getDataValidationSelection(this.range) }
  setDataValidation(rule: DataValidationRuleInput | null): this {
    new FWorksheet(this.api, this.unitId, this.sheetId).setDataValidation(this.range, rule)
    return this
  }
  async setDataValidationAsync(rule: DataValidationRuleInput | null, options: SheetDataValidationAsyncOptions = {}): Promise<this> {
    await new FWorksheet(this.api, this.unitId, this.sheetId).setDataValidationAsync(this.range, rule, options)
    return this
  }
  getDataValidationErrors(): DataValidationError[] { return new FWorksheet(this.api, this.unitId, this.sheetId).getDataValidationErrors(this.range) }
  getRangeProtectionRules(): SheetRangeProtectionRule[] { return new FWorksheet(this.api, this.unitId, this.sheetId).getRangeProtectionRulesForRange(this.range) }
  setRangeProtection(draft: SheetRangeProtectionDraft): this {
    new FWorksheet(this.api, this.unitId, this.sheetId).setRangeProtection(this.range, draft)
    return this
  }
  sort(column: SortColumnSpec | SortColumnSpec[], options: SortRangeOptions = {}): this {
    const specs = Array.isArray(column) ? column : [column]
    const criteria: SheetSortCriterion[] = specs.map((spec) => {
      const relative = typeof spec === 'number' ? { column: spec, direction: 'ascending' as const } : { column: spec.column, direction: spec.ascending ? 'ascending' as const : 'descending' as const }
      if (!Number.isInteger(relative.column) || relative.column < 0 || relative.column >= this.getWidth()) throw new RangeError('Sort column must be relative to the range')
      return { column: this.range.startColumn + relative.column, direction: relative.direction }
    })
    const range: CellRange = { startRow: this.range.startRow, startCol: this.range.startColumn, endRow: this.range.endRow, endCol: this.range.endColumn }
    const order = getSortedRowOrder(this.sheet(), range, criteria, options, this.api.getWorkbookModel(this.unitId))
    this.api.executeCommandSync('sheet.command.sort-range', { unitId: this.unitId, sheetId: this.sheetId, range, criteria, options, order })
    return this
  }
  getCellData(): (SpreadsheetCell & UniverSheetCellData) | null { const cell = this.cellAt(this.range.startRow, this.range.startColumn); return cell ? sheetCellDataWithPublicImage(cell) : null }
  getCellDatas(): ((SpreadsheetCell & UniverSheetCellData) | null)[][] { return this.mapCells((cell) => cell ? sheetCellDataWithPublicImage(cell) : null, true) }
  insertCellImageAsync(source: string | File, options: SheetImageAsyncOptions = {}): Promise<boolean> {
    return this.api.executeCommand(SHEET_IMAGE_COMMANDS.insertCell, { ...options, unitId: this.unitId, sheetId: this.sheetId,
      row: this.range.startRow, column: this.range.startColumn, ranges: [toCellRange(this.range)],
      ...(typeof source === 'string' ? { source } : { files: [source] }) })
  }
  saveCellImagesAsync(options: SaveCellImagesOptions = {}): Promise<boolean> {
    return this.api.executeCommand(SHEET_IMAGE_COMMANDS.saveCell, { unitId: this.unitId, sheetId: this.sheetId,
      ranges: [toCellRange(this.range)], saveConfig: sheetImageSaveConfig(options) })
  }
  /** Explicit editor-text interpretation; setValue/setValues retain their scalar/DTO API semantics. */
  setInputText(input: string, options: SheetCellInputOptions = {}): SheetCellInputCommandResult {
    if (this.getHeight() !== 1 || this.getWidth() !== 1) {
      const merge = this.sheet().mergedRanges.find(item => item.startRow === this.range.startRow && item.endRow === this.range.endRow
        && item.startCol === this.range.startColumn && item.endCol === this.range.endColumn)
      if (!merge) throw new RangeError('编辑文本需要单个单元格或完整合并区。')
    }
    return this.api.executeCommandSync(COMMIT_SHEET_CELL_INPUT_COMMAND, { ...options, unitId: this.unitId, sheetId: this.sheetId,
      row: this.range.startRow, column: this.range.startColumn, input })
  }
  /** Commit one native fixed array over this rectangle; an empty formula clears the entire rectangle. */
  setArrayFormula(formula: string): SheetCellInputCommandResult {
    return this.api.executeCommandSync(COMMIT_SHEET_CELL_INPUT_COMMAND, { unitId: this.unitId, sheetId: this.sheetId,
      row: this.range.startRow, column: this.range.startColumn, input: formula, arrayRange: toCellRange(this.range) })
  }
  setValue(value: ApiCellValue): this { return this.setValues(this.fill(value)) }
  setValues(values: ApiCellValue[][]): this {
    assertMatrixSize(values, this.getHeight(), this.getWidth())
    const current = this.api.getWorkbookModel(this.unitId)
    if (!current) throw new Error(`Workbook not found: ${this.unitId}`)
    const candidate = copyWorkbookFormulaClock(current, cloneModel(current))
    const candidateSheet = candidate.sheets.find(sheet => sheet.id === this.sheetId)
    if (!candidateSheet) throw new Error(`Worksheet not found: ${this.sheetId}`)
    const positions: Array<{ row: number; column: number }> = []
    for (let row = 0; row < this.getHeight(); row++) for (let column = 0; column < this.getWidth(); column++) {
      const targetRow = this.range.startRow + row
      const targetColumn = this.range.startColumn + column
      candidateSheet.cells[`${targetRow}:${targetColumn}`] = applyCellValue(candidateSheet.cells[`${targetRow}:${targetColumn}`], targetRow, targetColumn, values[row]![column]!, candidate, candidateSheet)
      positions.push({ row: targetRow, column: targetColumn })
    }
    const validation = validateSheetDataValidationChanges(candidate, this.sheetId, positions, sheetValidationSourceReader(this.api.currentUserId), this.api.regionalSettings.region.value)
    if (validation.blocked) throw new Error(validation.issues.find(issue => issue.severity === 'stop')?.message ?? 'Input violates data validation')
    this.mutate('sheet.command.set-range-values', 'Set range values', (model) => {
      const sheet = this.sheet(model)
      for (let row = 0; row < this.getHeight(); row++) for (let column = 0; column < this.getWidth(); column++) {
        const targetRow = this.range.startRow + row
        const targetColumn = this.range.startColumn + column
        const key = `${targetRow}:${targetColumn}`
        sheet.cells[key] = applyCellValue(sheet.cells[key], targetRow, targetColumn, values[row]![column]!, model, sheet)
      }
    }, { range: this.range, values })
    this.api.events.emit('SheetValueChanged', { workbookId: this.unitId, sheetId: this.sheetId, ranges: [{ ...this.range, sheetId: this.sheetId, unitId: this.unitId }] })
    return this
  }
  setFormula(formula: string): this { return this.setValue({ f: formula }) }
  setFormulas(formulas: string[][]): this { return this.setValues(formulas.map((row) => row.map((formula) => ({ f: formula || null }))) as ApiCellValue[][]) }
  convertToNumber(): this {
    this.api.executeCommandSync(SHEET_TEXT_TO_NUMBER_COMMAND, { unitId: this.unitId, sheetId: this.sheetId, ranges: [toCellRange(this.range)] })
    return this
  }
  splitTextToColumns(treatMultipleDelimitersAsOne = false, delimiter?: SheetSplitDelimiterType, customDelimiter?: string): this {
    this.api.executeCommandSync(SHEET_TEXT_TO_COLUMNS_COMMAND, { unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range),
      treatMultipleDelimitersAsOne, delimiter, customDelimiter })
    return this
  }
  /** Read the worksheet's persisted native Solver model. */
  getSolverSettings(): SolverOptions | undefined {
    const query = sheetDataQuery(this.api, this.unitId, this.sheetId)
    query.access.assertCurrent?.()
    const workbook = this.api.getWorkbookModel(this.unitId)!, settings = readSheetSolverSettings(workbook, this.sheetId)
    query.access.assertCurrent?.(); return settings
  }
  /** Remove only this worksheet's managed native Solver parameters. */
  resetSolverSettings(): this {
    this.api.executeCommandSync(SHEET_SOLVER_RESET_COMMAND, { unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range) })
    return this
  }
  /** Persist worksheet Solver parameters without changing any variable value. */
  setSolverSettings(settings: Omit<SolverOptions, 'objective'>): this {
    if (this.range.startRow !== this.range.endRow || this.range.startColumn !== this.range.endColumn) throw new RangeError('规划求解的目标范围必须只有一个单元格。')
    this.api.executeCommandSync(SHEET_SOLVER_SETTINGS_COMMAND, { ...settings, unitId: this.unitId,
      objective: { sheetId: this.sheetId, row: this.range.startRow, column: this.range.startColumn } })
    return this
  }
  /** Optimize this formula cell using a bounded affine model and constraints. */
  async solve(settings: Omit<SolverOptions, 'objective'>, runtime: SheetSolverRuntime = {}): Promise<SheetSolverResult | false> {
    if (this.range.startRow !== this.range.endRow || this.range.startColumn !== this.range.endColumn) throw new RangeError('规划求解的目标范围必须只有一个单元格。')
    const input = bindSheetSolverRuntime({ ...settings, unitId: this.unitId,
      objective: { sheetId: this.sheetId, row: this.range.startRow, column: this.range.startColumn } }, runtime)
    return this.api.executeCommand<typeof input, SheetSolverResult | false>(SHEET_SOLVER_COMMAND, input)
  }
  /** Solve this single formula cell by changing one numeric or empty cell. */
  async goalSeek(targetValue: number, changingCell: string, options: SheetGoalSeekRuntime & { tolerance?: number; maxIterations?: number } = {}): Promise<SheetGoalSeekResult | false> {
    if (this.range.startRow !== this.range.endRow || this.range.startColumn !== this.range.endColumn) throw new RangeError('单变量求解的公式范围必须只有一个单元格。')
    const reference = splitSheetA1Reference(changingCell), workbook = this.api.getWorkbookModel(this.unitId)
    const sheet = workbook?.sheets.find(sheet => reference.sheetName === undefined ? sheet.id === this.sheetId : sheet.name === reference.sheetName)
    if (!sheet) throw new RangeError('可变格的工作表不存在。')
    const range = parseSheetA1Range(reference.reference, sheet)
    if (range.startRow !== range.endRow || range.startColumn !== range.endColumn) throw new RangeError('可变格必须只有一个单元格。')
    const { tolerance, maxIterations, ...runtime } = options
    const input = bindSheetGoalSeekRuntime({ unitId: this.unitId, formulaCell: { sheetId: this.sheetId, row: this.range.startRow, column: this.range.startColumn },
      changingCell: { sheetId: sheet.id, row: range.startRow, column: range.startColumn }, targetValue, tolerance, maxIterations }, runtime)
    return this.api.executeCommand<typeof input, SheetGoalSeekResult | false>(SHEET_GOAL_SEEK_COMMAND, input)
  }
  /** Remove repeated formatted rows in this rectangle, preserving the first occurrence. */
  async removeDuplicates(options: SheetRemoveDuplicatesOptions & SheetRemoveDuplicatesRuntime = {}): Promise<SheetRemoveDuplicatesResult | false> {
    const { signal, timeoutMs, onProgress, ...settings } = options
    const input = bindSheetRemoveDuplicatesRuntime({ ...settings, unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range) },
      { signal, timeoutMs, onProgress })
    return this.api.executeCommand<typeof input, SheetRemoveDuplicatesResult | false>(SHEET_REMOVE_DUPLICATES_COMMAND, input)
  }
  /** Preview external records at this origin without creating content history. */
  async previewTextImport(text: string, options: SheetTextToColumnsOptions & SheetTextToColumnsAsyncOptions = {}): Promise<SheetTextImportPreview | false> {
    const { signal, timeoutMs, onProgress, ...settings } = options
    const input = bindSheetTextImportRuntime({ ...settings, text, unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range) }, { signal, timeoutMs, onProgress })
    return this.api.executeCommand<typeof input, SheetTextImportPreview | false>(SHEET_TEXT_IMPORT_COMMANDS.preview, input)
  }
  async importText(text: string, options: SheetTextToColumnsOptions & SheetTextToColumnsAsyncOptions & { allowOverwrite?: boolean } = {}): Promise<SheetTextImportResult | false> {
    const { signal, timeoutMs, onProgress, ...settings } = options
    const input = bindSheetTextImportRuntime({ ...settings, text, unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range) }, { signal, timeoutMs, onProgress })
    return this.api.executeCommand<typeof input, SheetTextImportResult | false>(SHEET_TEXT_IMPORT_COMMANDS.apply, input)
  }
  async importTextFile(source: Blob | string, options: SheetTextToColumnsOptions & SheetTextToColumnsAsyncOptions & { encoding?: string; allowOverwrite?: boolean } = {}): Promise<SheetTextImportResult | false> {
    const query = sheetDataQuery(this.api, this.unitId, this.sheetId), revision = this.api.getWorkbookRevision(this.unitId)
    const { signal, timeoutMs, onProgress, encoding, ...settings } = options
    const prepared = sheetTextImportCommandInput({ ...settings, expectedRevision: revision, unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range) })
    const current = () => {
      query.access.assertCurrent?.()
      if (readChartSheet(query.sheet)) throw new Error('图表工作表不能导入单元格数据。')
      this.api.assertCanEditWorksheet(this.unitId, this.sheetId)
      this.api.assertCanViewRange(this.unitId, this.sheetId, prepared.range)
      this.api.assertCanEditRange(this.unitId, this.sheetId, prepared.range)
      query.access.assertCurrent?.()
    }
    current()
    const deadline = createComputeDeadline(timeoutMs)
    const text = await readSheetTextImportSource(source, { signal, timeoutMs: deadline.remainingMs(), encoding, assertCurrent: current })
    current()
    const input = bindWorkbookCommandGuard(bindSheetTextImportRuntime({ ...prepared, text }, { signal, timeoutMs: deadline.remainingMs(), onProgress }), current)
    return this.api.executeCommand<typeof input, SheetTextImportResult | false>(SHEET_TEXT_IMPORT_COMMANDS.apply, input)
  }
  openTextImportDialog(options: SheetTextToColumnsOptions & { text?: string } = {}): boolean {
    return this.api.executeCommandSync(SHEET_TEXT_IMPORT_COMMANDS.open, { ...options, unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range) })
  }
  /** XML data shares the parser Worker and publishes one workbook transaction. */
  async importXml(text: string, options: SheetXmlImportRuntime & { newWorksheet?: boolean; name?: string; dateOrder?: SheetXmlDateOrder; allowOverwrite?: boolean } = {}): Promise<SheetXmlImportResult | false> {
    const { signal, timeoutMs, onProgress, ...settings } = options
    const input = bindSheetXmlImportRuntime({ ...settings, text, unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range) }, { signal, timeoutMs, onProgress })
    return this.api.executeCommand<typeof input, SheetXmlImportResult | false>(SHEET_XML_IMPORT_COMMANDS.apply, input)
  }
  async previewXmlImport(text: string, options: SheetXmlImportRuntime & { newWorksheet?: boolean; name?: string; dateOrder?: SheetXmlDateOrder } = {}): Promise<SheetTextImportPreview | false> {
    const { signal, timeoutMs, onProgress, ...settings } = options
    const input = bindSheetXmlImportRuntime({ ...settings, text, unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range) }, { signal, timeoutMs, onProgress })
    return this.api.executeCommand<typeof input, SheetTextImportPreview | false>(SHEET_XML_IMPORT_COMMANDS.preview, input)
  }
  async importXmlFile(source: Blob | string, options: SheetXmlImportRuntime & { encoding?: string; newWorksheet?: boolean; name?: string; dateOrder?: SheetXmlDateOrder; allowOverwrite?: boolean } = {}): Promise<SheetXmlImportResult | false> {
    const { signal, timeoutMs, onProgress, encoding, ...settings } = options
    const query = sheetDataQuery(this.api, this.unitId, this.sheetId), revision = this.api.getWorkbookRevision(this.unitId)
    const prepared = sheetXmlImportCommandInput({ ...settings, unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range), expectedRevision: revision })
    const current = () => {
      query.access.assertCurrent?.(); this.api.assertCanViewWorksheet(this.unitId, this.sheetId)
      if (!prepared.newWorksheet) {
        if (readChartSheet(query.sheet)) throw new Error('图表工作表不能导入单元格数据。')
        this.api.assertCanEditWorksheet(this.unitId, this.sheetId); this.api.assertCanViewRange(this.unitId, this.sheetId, prepared.range)
        this.api.assertCanEditRange(this.unitId, this.sheetId, prepared.range)
      }
      query.access.assertCurrent?.()
    }
    current()
    const deadline = createComputeDeadline(timeoutMs)
    const text = await readSheetTextImportSource(source, { signal, timeoutMs: deadline.remainingMs(), encoding, maxBytes: SHEET_XML_IMPORT_MAX_BYTES, assertCurrent: current })
    current()
    const input = bindWorkbookCommandGuard(bindSheetXmlImportRuntime({ ...prepared, text }, { signal, timeoutMs: deadline.remainingMs(), onProgress }), current)
    return this.api.executeCommand<typeof input, SheetXmlImportResult | false>(SHEET_XML_IMPORT_COMMANDS.apply, input)
  }
  openXmlImportDialog(options: { text?: string; newWorksheet?: boolean; name?: string; dateOrder?: SheetXmlDateOrder } = {}): boolean {
    return this.api.executeCommandSync(SHEET_XML_IMPORT_COMMANDS.open, { ...options, unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range) })
  }
  /** Local async extension for qualified text, explicit overwrite and large data. */
  async splitTextToColumnsAsync(options: SheetTextToColumnsOptions & SheetTextToColumnsAsyncOptions & { allowOverwrite?: boolean } = {}): Promise<this> {
    const { signal, timeoutMs, onProgress, ...settings } = options
    const input = bindSheetTextToColumnsRuntime({ ...settings, unitId: this.unitId, sheetId: this.sheetId, range: toCellRange(this.range) }, { signal, timeoutMs, onProgress })
    await this.api.executeCommand(SHEET_TEXT_TO_COLUMNS_ASYNC_COMMAND, input)
    return this
  }
  async convertToNumberAsync(options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> {
    await this.api.executeCommand(`${SHEET_TEXT_TO_NUMBER_COMMAND}-async`, { ...options, unitId: this.unitId, sheetId: this.sheetId,
      ranges: [toCellRange(this.range)] })
    return this
  }
  setNumberFormat(pattern: string): this {
    this.api.executeCommandSync(SHEET_NUMBER_FORMAT_COMMANDS.set, { unitId: this.unitId, sheetId: this.sheetId, ranges: [toCellRange(this.range)], pattern })
    return this
  }
  async setNumberFormatAsync(pattern: string, options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> {
    await this.api.executeCommand(`${SHEET_NUMBER_FORMAT_COMMANDS.set}-async`, { ...options, unitId: this.unitId, sheetId: this.sheetId,
      ranges: [toCellRange(this.range)], pattern })
    return this
  }
  setNumberFormats(patterns: string[][]): this {
    assertMatrixSize(patterns, this.getHeight(), this.getWidth())
    const values: SheetNumberFormatCellInput[] = []
    for (let row = 0; row < this.getHeight(); row += 1) for (let col = 0; col < this.getWidth(); col += 1) {
      const pattern = patterns[row]![col]!
      if (typeof pattern !== 'string') throw new TypeError('数字格式矩阵必须包含字符串。')
      values.push({ row: this.range.startRow + row, col: this.range.startColumn + col, pattern })
    }
    this.api.executeCommandSync(SHEET_NUMBER_FORMAT_COMMANDS.setCells, { unitId: this.unitId, subUnitId: this.sheetId, values })
    return this
  }
  async setNumberFormatsAsync(patterns: string[][], options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> {
    assertMatrixSize(patterns, this.getHeight(), this.getWidth())
    const source = patterns.map(row => [...row]), model = this.api.getWorkbookModel(this.unitId)
    if (!model) throw new Error(`Workbook not found: ${this.unitId}`)
    const revision = this.api.getWorkbookRevision(this.unitId), history = this.api.editor.history.captureSavepoint(this.unitId).generation,
      userId = this.api.currentUserId, region = this.api.regionalSettings.region.value
    const assertCurrent = () => {
      if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '数字格式矩阵已取消')
      if (this.api.isDisposed || this.api.getWorkbookModel(this.unitId) !== model || this.api.getWorkbookRevision(this.unitId) !== revision
        || this.api.editor.history.captureSavepoint(this.unitId).generation !== history || this.api.currentUserId !== userId
        || this.api.regionalSettings.region.value !== region) throw new ComputeError('COMPUTE_STALE_RESULT', '数字格式矩阵的工作簿、历史或权限已更改')
    }
    assertCurrent()
    const values: SheetNumberFormatCellInput[] = []
    for (let row = 0; row < this.getHeight(); row++) for (let col = 0; col < this.getWidth(); col++) {
      const pattern = source[row]![col]!
      if (typeof pattern !== 'string') throw new TypeError('数字格式矩阵必须包含字符串。')
      values.push({ row: this.range.startRow + row, col: this.range.startColumn + col, pattern })
      if (values.length % 512 === 0) { await yieldFormulaHost(); assertCurrent() }
    }
    assertCurrent()
    await this.api.executeCommand(`${SHEET_NUMBER_FORMAT_COMMANDS.setCells}-async`, { ...options, unitId: this.unitId, sheetId: this.sheetId,
      expectedRevision: revision, expectedHistoryGeneration: history, values })
    return this
  }
  getNumberFormat(): string {
    const pattern = this.styleAt(this.range.startRow, this.range.startColumn).numberFormat
    return !pattern || /^general$/i.test(pattern) ? '' : pattern
  }
  getNumberFormats(): string[][] { return this.mapStyles(style => /^general$/i.test(style.numberFormat) ? '' : style.numberFormat) }
  getCellStyleData(type: 'row' | 'col' | 'cell' = 'row'): SheetApiStyleData | null {
    if (!['row', 'col', 'cell'].includes(type)) throw new TypeError('单元格样式读取类型无效。')
    const sheet = this.sheet(), row = this.range.startRow, col = this.range.startColumn, cell = sheet.cells[`${row}:${col}`]
    if (type === 'cell') return cell ? sheetStyleDataWithPublicFields(sheetCellDirectStyle(cell, this.api.getWorkbookModel(this.unitId)) ?? {}) : null
    return sheetStyleDataWithPublicFields(resolveSheetCellStyle({ ...sheet, rowStylePriority: type === 'row' }, row, col, cell, this.api.getWorkbookModel(this.unitId)))
  }
  getFontFamily(type: 'row' | 'col' | 'cell' = 'row'): string | null { return this.getCellStyleData(type)?.ff ?? null }
  getFontSize(type: 'row' | 'col' | 'cell' = 'row'): number | null { return this.getCellStyleData(type)?.fs ?? null }
  setFontWeight(weight: 'normal' | 'bold' | null): this { return this.formatFont(SHEET_FONT_FORMAT_COMMANDS.fontWeight, weight) }
  setFontStyle(style: 'normal' | 'italic' | null): this { return this.formatFont(SHEET_FONT_FORMAT_COMMANDS.fontStyle, style) }
  setFontFamily(family: string | null): this { return this.formatFont(SHEET_FONT_FORMAT_COMMANDS.fontFamily, family) }
  setFontSize(size: number | null): this { return this.formatFont(SHEET_FONT_FORMAT_COMMANDS.fontSize, size) }
  setFontScript(script: import('../domain/model').SheetFontScript | null): this { return this.formatFont(SHEET_FONT_FORMAT_COMMANDS.fontScript, script) }
  getFontScript(): import('../domain/model').SheetFontScript { return this.styleAt(this.range.startRow, this.range.startColumn).font.script ?? 'baseline' }
  setFontWeightAsync(weight: 'normal' | 'bold' | null, options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> { return this.formatFontAsync(SHEET_FONT_FORMAT_COMMANDS.fontWeight, weight, options) }
  setFontStyleAsync(style: 'normal' | 'italic' | null, options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> { return this.formatFontAsync(SHEET_FONT_FORMAT_COMMANDS.fontStyle, style, options) }
  setFontFamilyAsync(family: string | null, options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> { return this.formatFontAsync(SHEET_FONT_FORMAT_COMMANDS.fontFamily, family, options) }
  setFontSizeAsync(size: number | null, options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> { return this.formatFontAsync(SHEET_FONT_FORMAT_COMMANDS.fontSize, size, options) }
  setFontScriptAsync(script: import('../domain/model').SheetFontScript | null, options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> { return this.formatFontAsync(SHEET_FONT_FORMAT_COMMANDS.fontScript, script, options) }
  /** UTF-16 offsets in a text cell; shares the editor's font/runs planner and workbook history. */
  setRichTextStyle(start: number, end: number, style: SheetCellInlineStylePatch): SheetCellInputCommandResult {
    if (this.getHeight() !== 1 || this.getWidth() !== 1) {
      const merge = this.sheet().mergedRanges.find(item => item.startRow === this.range.startRow && item.endRow === this.range.endRow
        && item.startCol === this.range.startColumn && item.endCol === this.range.endColumn)
      if (!merge) throw new RangeError('局部文字格式需要单个文本单元格或完整合并区。')
    }
    return this.api.executeCommandSync(FORMAT_SHEET_CELL_RICH_TEXT_COMMAND, { unitId: this.unitId, sheetId: this.sheetId,
      row: this.range.startRow, column: this.range.startColumn, start, end, style })
  }
  setFontColor(color: string | null): this { return this.formatFont(color === null ? SHEET_FONT_FORMAT_COMMANDS.resetTextColor : SHEET_FONT_FORMAT_COMMANDS.fontColor, color) }
  setBackground(color: string | null): this { return this.formatFont(color === null ? SHEET_FONT_FORMAT_COMMANDS.resetBackground : SHEET_FONT_FORMAT_COMMANDS.background, color) }
  setFontColorAsync(color: string | null, options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> { return this.formatFontAsync(color === null ? SHEET_FONT_FORMAT_COMMANDS.resetTextColor : SHEET_FONT_FORMAT_COMMANDS.fontColor, color, options) }
  setBackgroundAsync(color: string | null, options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> { return this.formatFontAsync(color === null ? SHEET_FONT_FORMAT_COMMANDS.resetBackground : SHEET_FONT_FORMAT_COMMANDS.background, color, options) }
  /** Border topology is relative to this complete range, including merged cells and shared edges. */
  setBorder(type: SheetBorderType | SheetBorderPreset, style: SheetBorderStyleType | SheetBorderLineStyle, color?: string): this {
    this.api.executeCommandSync(SHEET_BORDER_FORMAT_COMMANDS.basic, {
      unitId: this.unitId, subUnitId: this.sheetId, ranges: [toCellRange(this.range)], value: { type, style, ...(color !== undefined ? { color } : {}) },
    })
    return this
  }
  async setBorderAsync(type: SheetBorderType | SheetBorderPreset, style: SheetBorderStyleType | SheetBorderLineStyle, color?: string,
    options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> {
    await this.api.executeCommand(`${SHEET_BORDER_FORMAT_COMMANDS.basic}-async`, { ...options, unitId: this.unitId, sheetId: this.sheetId,
      ranges: [toCellRange(this.range)], value: { type, style, ...(color !== undefined ? { color } : {}) } })
    return this
  }
  private formatFont(command: string, value: unknown): this {
    this.api.executeCommandSync(command, { unitId: this.unitId, sheetId: this.sheetId, ranges: [toCellRange(this.range)], value })
    return this
  }
  private async formatFontAsync(command: string, value: unknown, options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions): Promise<this> {
    await this.api.executeCommand(`${command}-async`, { ...options, unitId: this.unitId, sheetId: this.sheetId, ranges: [toCellRange(this.range)], value })
    return this
  }
  setCellProtection(value: { locked?: boolean; hidden?: boolean }): this { return this.formatLayout(SHEET_LAYOUT_FORMAT_COMMANDS.protection, value) }
  setCellProtectionAsync(value: { locked?: boolean; hidden?: boolean }, options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> {
    return this.formatLayoutAsync(SHEET_LAYOUT_FORMAT_COMMANDS.protection, value, options)
  }
  setHorizontalAlignment(alignment: 'general' | 'left' | 'center' | 'right' | 'justify'): this { return this.formatLayout('sheet.command.set-horizontal-alignment', alignment) }
  setVerticalAlignment(alignment: 'top' | 'middle' | 'bottom'): this { return this.formatLayout('sheet.command.set-vertical-alignment', alignment) }
  setWrap(enabled: boolean): this { return this.formatLayout(SHEET_LAYOUT_FORMAT_COMMANDS.wrap, enabled) }
  setWrapStrategy(strategy: SheetWrapStrategy): this { return this.formatLayout(SHEET_LAYOUT_FORMAT_COMMANDS.wrapStrategy, strategy) }
  setShrinkToFit(enabled: boolean): this { return this.formatLayout(SHEET_LAYOUT_FORMAT_COMMANDS.shrink, enabled) }
  setTextRotation(rotation: SheetTextRotation): this { return this.formatLayout(SHEET_LAYOUT_FORMAT_COMMANDS.rotation, rotation) }
  setHorizontalAlignmentAsync(alignment: 'general' | 'left' | 'center' | 'right' | 'justify', options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> { return this.formatLayoutAsync('sheet.command.set-horizontal-alignment', alignment, options) }
  setVerticalAlignmentAsync(alignment: 'top' | 'middle' | 'bottom', options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> { return this.formatLayoutAsync('sheet.command.set-vertical-alignment', alignment, options) }
  setWrapAsync(enabled: boolean, options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> { return this.formatLayoutAsync(SHEET_LAYOUT_FORMAT_COMMANDS.wrap, enabled, options) }
  setWrapStrategyAsync(strategy: SheetWrapStrategy, options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> { return this.formatLayoutAsync(SHEET_LAYOUT_FORMAT_COMMANDS.wrapStrategy, strategy, options) }
  setShrinkToFitAsync(enabled: boolean, options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> { return this.formatLayoutAsync(SHEET_LAYOUT_FORMAT_COMMANDS.shrink, enabled, options) }
  setTextRotationAsync(rotation: SheetTextRotation, options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions = {}): Promise<this> { return this.formatLayoutAsync(SHEET_LAYOUT_FORMAT_COMMANDS.rotation, rotation, options) }
  getHorizontalAlignment(): 'general' | 'left' | 'center' | 'right' | 'justify' { return this.styleAt(this.range.startRow, this.range.startColumn).horizontal }
  getVerticalAlignment(): 'top' | 'middle' | 'bottom' { return this.styleAt(this.range.startRow, this.range.startColumn).vertical }
  getWrap(): boolean { return this.getWrapStrategy() === 'wrap' }
  getWrapStrategy(): SheetWrapStrategy { return sheetCellWrapStrategy(this.styleAt(this.range.startRow, this.range.startColumn)) }
  getTextRotation(): SheetTextRotation { return sheetCellTextRotation(this.styleAt(this.range.startRow, this.range.startColumn)) }
  private formatLayout(command: string, value: unknown): this {
    this.api.executeCommandSync(command, { unitId: this.unitId, sheetId: this.sheetId, ranges: [toCellRange(this.range)], value })
    return this
  }
  private async formatLayoutAsync(command: string, value: unknown, options: import('../features/sheet-workbench/sheet-range-worker-plan.ts').SheetRangeAsyncOptions): Promise<this> {
    await this.api.executeCommand(`${command}-async`, { ...options, unitId: this.unitId, sheetId: this.sheetId, ranges: [toCellRange(this.range)], value })
    return this
  }
  getBackground(): string { return this.styleAt(this.range.startRow, this.range.startColumn).fill ?? '#ffffff' }
  getFontWeight(): 'normal' | 'bold' { return this.styleAt(this.range.startRow, this.range.startColumn).font.bold ? 'bold' : 'normal' }
  merge(options: SheetMergeOptions = {}): this { return this.mergeWithMode('all', options) }
  mergeAcross(options: SheetMergeOptions = {}): this { return this.mergeWithMode('horizontal', options) }
  mergeVertically(options: SheetMergeOptions = {}): this { return this.mergeWithMode('vertical', options) }
  private mergeWithMode(mode: SheetMergeMode, options: SheetMergeOptions): this {
    this.api.executeCommandSync(SHEET_MERGE_COMMANDS.merge, { unitId: this.unitId, sheetId: this.sheetId, ranges: [toCellRange(this.range)],
      mode, defaultMerge: options.defaultMerge ?? true, isForceMerge: options.isForceMerge ?? false })
    return this
  }
  breakApart(): this {
    this.api.executeCommandSync(SHEET_MERGE_COMMANDS.unmerge, { unitId: this.unitId, sheetId: this.sheetId, ranges: [toCellRange(this.range)] })
    return this
  }
  isMerged(): boolean { return this.sheet().mergedRanges.some(range => sheetRangesEqual(range, toCellRange(this.range))) }
  isPartOfMerge(): boolean { return this.sheet().mergedRanges.some(range => sheetRangesIntersect(range, toCellRange(this.range))) }
  clear(options: SheetClearOptions = {}): this {
    this.api.executeCommandSync(SHEET_CLEAR_COMMANDS.range, { unitId: this.unitId, sheetId: this.sheetId, ranges: [toCellRange(this.range)], options })
    return this
  }
  clearContent(): this {
    this.api.executeCommandSync(SHEET_CLEAR_COMMANDS.content, { unitId: this.unitId, sheetId: this.sheetId, ranges: [toCellRange(this.range)] })
    return this
  }
  clearFormat(): this {
    this.api.executeCommandSync(SHEET_CLEAR_COMMANDS.format, { unitId: this.unitId, sheetId: this.sheetId, ranges: [toCellRange(this.range)] })
    return this
  }
  activate(): this { this.api.setSelection(this.unitId, this.sheetId, this.range); return this }

  private formattedCell(cell: SpreadsheetCell | undefined): string {
    if (!cell) return ''
    if (cell.formula && cell.value === null) return cell.display
    const workbook = this.api.getWorkbookModel(this.unitId)
    return formatSheetValue(cell.value, cell.style.numberFormat, workbook?.date1904, this.api.regionalSettings.region.value) ?? cell.display
  }
  private mutate(id: string, label: string, update: (model: WorkbookModel) => void, params: unknown = { range: this.range }): void {
    this.api.mutateWorkbook(this.unitId, id, label, update, { ...asRecord(params), unitId: this.unitId, sheetId: this.sheetId })
  }
  private mapCells<T>(read: (cell: SpreadsheetCell | undefined) => T, redactNativeFormula = false): T[][] {
    this.api.assertCanViewRange(this.unitId, this.sheetId, toCellRange(this.range))
    const model = this.api.getWorkbookModel(this.unitId), sheet = this.sheet(model)
    return Array.from({ length: this.getHeight() }, (_, offsetRow) => Array.from({ length: this.getWidth() }, (_, offsetColumn) => {
      const row = this.range.startRow + offsetRow, column = this.range.startColumn + offsetColumn
      const cell = sheet.cells[`${row}:${column}`]
      return read(cell && redactNativeFormula && nativeFormulaHidden(model!, sheet, row, column) ? nativeFormulaValueOnly(cell) : cell)
    }))
  }
  private assertCellReadable(row: number, column: number): void {
    this.api.assertCanViewRange(this.unitId, this.sheetId, { startRow: row, endRow: row, startCol: column, endCol: column })
  }
  private styleAt(row: number, column: number): CellStyle {
    this.assertCellReadable(row, column)
    const sheet = this.sheet()
    return resolveSheetCellStyle(sheet, row, column, sheet.cells[`${row}:${column}`], this.api.getWorkbookModel(this.unitId))
  }
  private mapStyles<T>(read: (style: CellStyle) => T): T[][] {
    this.api.assertCanViewRange(this.unitId, this.sheetId, toCellRange(this.range))
    const model = this.api.getWorkbookModel(this.unitId), sheet = this.sheet(model)
    return Array.from({ length: this.getHeight() }, (_, y) => Array.from({ length: this.getWidth() }, (_, x) => {
      const row = this.range.startRow + y, column = this.range.startColumn + x
      return read(resolveSheetCellStyle(sheet, row, column, sheet.cells[`${row}:${column}`], model))
    }))
  }
  private cellAt(row: number, column: number): SpreadsheetCell | undefined {
    this.assertCellReadable(row, column)
    const model = this.api.getWorkbookModel(this.unitId), sheet = this.sheet(model), cell = sheet.cells[`${row}:${column}`]
    if (!cell) return undefined
    const view = { ...cell, style: resolveSheetCellStyle(sheet, row, column, cell, model) }
    return nativeFormulaHidden(model!, sheet, row, column) ? nativeFormulaValueOnly(view) : view
  }
  private setHyperlinkAtTopLeft(draft: SheetHyperlinkDraft): Promise<boolean> {
    return this.api.executeCommand(SET_SHEET_HYPERLINK_COMMAND, { unitId: this.unitId, sheetId: this.sheetId,
      row: this.range.startRow, col: this.range.startColumn, draft })
  }
  private sheet(model = this.api.getWorkbookModel(this.unitId)): SpreadsheetSheet {
    if (!model) throw new Error(`Workbook not found: ${this.unitId}`)
    const sheet = model.sheets.find((item) => item.id === this.sheetId)
    if (!sheet) throw new Error(`Worksheet not found: ${this.sheetId}`)
    this.api.assertCanViewWorksheet(this.unitId, this.sheetId)
    return sheet
  }
  private fill(value: ApiCellValue): ApiCellValue[][] {
    return Array.from({ length: this.getHeight() }, () => Array.from({ length: this.getWidth() }, () => value))
  }
}

export const PositionTypeEnum = { Existing: 'existing', New: 'new' } as const
export type PositionTypeEnum = typeof PositionTypeEnum[keyof typeof PositionTypeEnum]
export const PivotValuePositions = PIVOT_VALUE_POSITIONS
export type PivotValuePositionInput = PivotValuePosition | typeof PivotValuePositions[keyof typeof PivotValuePositions]

export class FPivotTable {
  private readonly api: OfficeStudio
  private readonly unitId: string
  readonly id: string

  constructor(api: OfficeStudio, unitId: string, id: string) {
    this.api = api
    this.unitId = unitId
    this.id = id
  }

  getId(): string { return this.id }
  getPivotTableId(): string { return this.id }
  getUnitId(): string { return this.unitId }
  getSubUnitId(): string { return this.model().anchor.subUnitId }
  getConfig(): PivotTableConfig | null {
    const workbook = this.api.getWorkbookModel(this.unitId)
    const report = this.readableReport(workbook)
    if (!report || !workbook) return null
    const sourceRangeInfo = pivotTableSourceInfo(report)
    const targetCellInfo = { ...report.anchor, sheetName: workbook.sheets.find(sheet => sheet.id === report.anchor.subUnitId)?.name }
    return { targetCellInfo, sourceRangeInfo, pivotCacheId: sourceRangeInfo.pivotCacheId, fieldsConfig: readPivotTableFieldsConfig(workbook, report),
      isEmpty: !report.fields.some(field => field.area === 'value') }
  }
  getSourceRangeInfo(): PivotTableSourceInfo | undefined {
    const report = this.readableReport(this.api.getWorkbookModel(this.unitId))
    return report && pivotTableSourceInfo(report)
  }
  getTargetCellInfo(): PivotTableConfig['targetCellInfo'] | undefined {
    const workbook = this.api.getWorkbookModel(this.unitId), report = this.readableReport(workbook)
    return report && { ...report.anchor, sheetName: workbook?.sheets.find(sheet => sheet.id === report.anchor.subUnitId)?.name }
  }
  getDateGroupingMode(): PivotDateGroupingMode { return this.model().dateGroupingMode ?? 'derived' }
  getLayout(): typeof PivotTableLayouts[keyof typeof PivotTableLayouts] { return PivotTableLayouts[this.model().options.layout ?? 'tabular'] }
  getPivotTableMatrixInfo(): { matrix: PivotTableMatrix; oldMatrix: PivotTableMatrix } | undefined {
    const workbook = this.workbook(), report = this.model(workbook)
    const matrix = readPivotTableMatrix(workbook, report)
    return matrix ? { matrix, oldMatrix: readPreviousPivotMatrix(workbook, report.id, this.api.currentUserId) } : undefined
  }
  getPivotTableRangeInfo(): FRangeCoordinates[] | undefined {
    const range = this.model().outputRange
    return range ? [{ startRow: range.startRow, startColumn: range.startCol, endRow: range.endRow, endColumn: range.endCol }] : undefined
  }
  getFieldSetting(fieldId: string): ReturnType<typeof readPivotTableFieldSetting> | undefined {
    const workbook = this.workbook(), report = this.model(workbook)
    const field = report.fields.find(candidate => candidate.id === fieldId)
    if (!field) return undefined
    const sourceId = field.sourceFieldId ?? getPivotSourceFields(workbook, report).find(source => source.sourceColumn === field.sourceColumn)?.fieldId
    return readPivotTableFieldSetting(field, sourceId ?? field.id)
  }
  getValueFilter(fieldId: string): PivotTableValueFilterRule | undefined {
    return pivotTableValueFilter(this.model().fields.find(field => field.id === fieldId)?.valueFilter)
  }
  getValueFilters(): PivotTableFieldsConfig['valueFilter'] {
    return this.model().fields.flatMap(field => {
      const filterInfo = pivotTableValueFilter(field.valueFilter)
      return filterInfo ? [{ fieldId: field.id, filterInfo }] : []
    })
  }
  async setLayout(layout: PivotTableLayoutInput, context: PivotReportCommandContext = {}): Promise<this> {
    return this.setOptions({ layout: normalizePivotTableLayout(layout) }, context)
  }
  async setFieldsConfig(config: PivotTableFieldsConfig, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute(PIVOT_TABLE_COMMANDS.setFieldsConfig, { ...context, config })
  }
  async setSourceRange(source: PivotTableSourceInfo, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute(PIVOT_TABLE_COMMANDS.setSourceRange, { ...context, source: normalizePivotSourceInfo(source, this.unitId) })
  }
  async updateSourceRange(source: PivotTableSourceInfo, context: PivotReportCommandContext = {}): Promise<this> {
    return this.setSourceRange(source, context)
  }
  async move(sheetName: string, row: number, col: number, context: PivotReportCommandContext = {}): Promise<this> {
    const sheet = this.workbook().sheets.find(item => item.name === sheetName)
    if (!sheet) throw new Error(`Worksheet not found: ${sheetName}`)
    const anchor = normalizePivotAnchorInfo({ unitId: this.unitId, subUnitId: sheet.id, row, col }, this.unitId)
    return this.execute(PIVOT_TABLE_COMMANDS.move, { ...context, anchor })
  }
  async reset(area?: PivotTableFieldAreaInput, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute(PIVOT_TABLE_COMMANDS.reset, { ...context, area })
  }
  async updateFieldPosition(fieldId: string, area: PivotTableFieldAreaInput, index: number, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute(PIVOT_TABLE_COMMANDS.moveField, { ...context, fieldId, area, index })
  }
  async renameField(fieldId: string, name: string, context: PivotReportCommandContext = {}): Promise<this> {
    if (typeof name !== 'string' || !name.trim()) throw new TypeError('Pivot field name is required')
    return this.setFieldSetting(fieldId, { displayName: name }, context)
  }
  async setCellCollapse(row: number, col: number, collapse: boolean, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute(PIVOT_TABLE_COMMANDS.setCellCollapse, { ...context, row, col, collapse })
  }
  async drillDownToSheet(row: number, col: number, context: PivotReportCommandContext = {}): Promise<FWorksheet> {
    const sheetId = randomId('sheet')
    await this.execute(PIVOT_TABLE_COMMANDS.drillDown, { ...context, row, col, sheetId })
    return new FWorksheet(this.api, this.unitId, sheetId)
  }
  newChart(type: ChartType): ChartConfigBuilder { return new ChartConfigBuilder(type).setPivotTableId(this.id) }
  async insertChart(info: ChartInfo, context: PivotChartCommandContext = {}): Promise<FSheetPivotChart> {
    const sheet = new FWorksheet(this.api, this.unitId, this.model().anchor.subUnitId)
    return sheet.insertPivotChart({ ...info, pivotTableId: this.id }, context)
  }
  getSourceFieldsInfo(): ReturnType<typeof readPivotTableSourceFields> {
    const workbook = this.workbook()
    return readPivotTableSourceFields(workbook, this.model(workbook))
  }
  getFieldIdsByArea(area: PivotTableFieldAreaInput): string[] { return pivotFieldIds(this.model(), normalizePivotTableArea(area)) }
  getData(): CellScalar[][] { return pivotOutputValues(this.workbook(), this.model()) }
  getRange(): FRange | null {
    const range = this.model().outputRange
    return range ? new FRange(this.api, this.unitId, this.model().anchor.subUnitId, {
      startRow: range.startRow,
      startColumn: range.startCol,
      endRow: range.endRow,
      endColumn: range.endCol,
    }) : null
  }
  getOptions(): PivotTableOptions { return cloneModel(this.model().options) }
  getFieldItems(fieldId: string): string[] {
    const workbook = this.workbook()
    return getPivotGroupedFieldItems(workbook, this.model(workbook), fieldId)
  }
  getManualFilterItemState(fieldId: string): { checkedItems: string[]; partialItems: string[] } {
    const workbook = this.workbook()
    return getPivotManualFilterItemState(workbook, this.model(workbook), fieldId)
  }
  getFilterCapabilities(fieldId: string): { supportsDateFilter: boolean; date1904: boolean } {
    const workbook = this.workbook()
    return getPivotFieldFilterCapabilities(workbook, this.model(workbook), fieldId)
  }
  getDateFilter(fieldId: string): PivotDateFilter | undefined {
    return getPivotDateFilter(this.model(), fieldId)
  }
  getLabelConditionFilter(fieldId: string): PivotLabelConditionFilter | undefined {
    return getPivotLabelConditionFilter(this.model(), fieldId)
  }
  async setManualFilterItems(fieldId: string, items: string[] | null, isAll = false, partialItems?: string[], context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute(PIVOT_REPORT_FILTER_COMMANDS.setFilter, { ...context, tableFieldId: fieldId, items, isAll, partialItems })
  }
  async clearFilters(fieldId: string, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute(PIVOT_REPORT_FILTER_COMMANDS.setFilter, { ...context, tableFieldId: fieldId, items: [], clearAllFilters: true })
  }
  async setDateFilter(fieldId: string, filterInfo?: PivotDateFilterInput | null, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute(PIVOT_REPORT_FILTER_COMMANDS.setDateFilter, { ...context, tableFieldId: fieldId, filterInfo })
  }
  async clearDateFilter(fieldId: string, context: PivotReportCommandContext = {}): Promise<this> { return this.setDateFilter(fieldId, undefined, context) }
  async setLabelConditionFilter(fieldId: string, filterInfo?: PivotLabelConditionInput | null, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute(PIVOT_REPORT_FILTER_COMMANDS.setLabelConditionFilter, { ...context, tableFieldId: fieldId, filterInfo })
  }
  async clearLabelConditionFilter(fieldId: string, context: PivotReportCommandContext = {}): Promise<this> { return this.setLabelConditionFilter(fieldId, undefined, context) }
  async addField(fieldIdOrIndex: string | number, area: PivotTableFieldAreaInput, index?: number, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute('sheet.command.set-pivot-field', { ...context, fieldId: fieldIdOrIndex, area: normalizePivotTableArea(area), index, separateInstance: true })
  }
  async removeField(fieldIds: string | string[], context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute('sheet.command.remove-pivot-field', { ...context, fieldIds: Array.isArray(fieldIds) ? fieldIds : [fieldIds] })
  }
  async setOptions(options: Partial<PivotTableOptions>, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute('sheet.command.set-pivot-options', { ...context, options })
  }
  async setLabelSort(fieldId: string, options: { type: 'ascending' | 'descending' }, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute('sheet.command.set-pivot-label-sort', { ...context, fieldId, direction: options.type })
  }
  async clearLabelSort(fieldId: string, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute('sheet.command.set-pivot-label-sort', { ...context, fieldId, direction: null })
  }
  async setLabelManualFilter(fieldId: string, selectedItems: string[] | null, isAll = false, context: PivotReportCommandContext = {}, partialItems?: string[]): Promise<this> {
    return this.setManualFilterItems(fieldId, selectedItems, isAll, partialItems, context)
  }
  async setFieldSetting(fieldId: string, setting: { displayName?: string; format?: string; subtotalType?: PivotAggregation; showDataAs?: PivotShowDataAsInfo | null }, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute('sheet.command.set-pivot-field-setting', { ...context, fieldId, setting })
  }
  async setSubtotalType(fieldId: string, subtotalType: PivotSubtotalInput, context: PivotReportCommandContext = {}): Promise<this> {
    return this.setFieldSetting(fieldId, { subtotalType: normalizePivotSubtotal(subtotalType) }, context)
  }
  getShowDataAs(fieldId: string): PivotShowDataAsInfo | undefined {
    const info = getPivotShowDataAs(this.model(), fieldId)
    return info ? cloneModel(info) : undefined
  }
  getShowDataAsBaseItems(baseFieldId: string): string[] {
    const workbook = this.workbook()
    return getPivotShowDataAsBaseItems(workbook, this.model(workbook), baseFieldId)
  }
  getShowDataAsBaseItemOptions(baseFieldId: string): ReturnType<typeof getPivotShowDataAsBaseItemOptions> {
    const workbook = this.workbook()
    return getPivotShowDataAsBaseItemOptions(workbook, this.model(workbook), baseFieldId)
  }
  async setShowDataAs(fieldId: string, showDataAs: PivotShowDataAsInfo | null, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute('sheet.command.set-pivot-show-data-as', { ...context, fieldId, showDataAs })
  }
  async resetShowDataAs(fieldId: string, context: PivotReportCommandContext = {}): Promise<this> { return this.setShowDataAs(fieldId, null, context) }
  getAxisState(area: PivotAxisArea = 'row'): PivotAxisState {
    const workbook = this.workbook()
    return cloneModel(getPivotAxisState(workbook, this.model(workbook), area))
  }
  getCollapse(fieldId: string, item?: string): boolean {
    return getPivotCollapse(this.model(), fieldId, item)
  }
  getCollapseItems(fieldId: string): string[] {
    const workbook = this.workbook()
    return getPivotCollapseItems(workbook, this.model(workbook), fieldId)
  }
  async setCollapse(fieldId: string, collapse: boolean, item?: string, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute(PIVOT_HIERARCHY_COMMANDS.setCollapse, { ...context, fieldId, collapse, item })
  }
  async setCategoryLevel(fieldId: string, context: PivotReportCommandContext = {}): Promise<this> { return this.execute(PIVOT_HIERARCHY_COMMANDS.setCategoryLevel, { ...context, fieldId }) }
  async stepCategoryLevel(direction: 'expand' | 'collapse', context: PivotReportCommandContext = {}): Promise<this> { return this.execute(PIVOT_HIERARCHY_COMMANDS.stepCategoryLevel, { ...context, direction }) }
  async setValueFilter(fieldId: string, filter?: PivotFieldFilter | Omit<PivotTableValueFilterRule, 'type'> | null, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute('sheet.command.set-pivot-value-filter', { ...context, fieldId, filter: filter ? pivotFieldFilterFromRule(filter) : null })
  }
  async clearValueFilter(fieldId: string, context: PivotReportCommandContext = {}): Promise<this> { return this.setValueFilter(fieldId, null, context) }
  async setNumberGroup(fieldId: string, settings: PivotNumberGroup | null, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute('sheet.command.set-pivot-number-group', { ...context, fieldId, settings })
  }
  async setDateGroupingMode(mode: PivotDateGroupingMode, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute('sheet.command.set-pivot-date-grouping-mode', { ...context, mode })
  }
  async setDateGroupType(fieldId: string, type: PivotDateGroupType | null, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute('sheet.command.set-pivot-date-group-type', { ...context, fieldId, type })
  }
  async setExcelDateGroup(fieldId: string, type: PivotDateGroupType, context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute('sheet.command.set-pivot-excel-date-group', { ...context, fieldId, type })
  }
  async setManualGroups(fieldId: string, groups: PivotManualGroup[], context: PivotReportCommandContext = {}): Promise<this> {
    return this.execute('sheet.command.set-pivot-manual-groups', { ...context, fieldId, groups })
  }
  getValuesPosition(): { position: PivotValuePosition; index: number } { return getPivotValuesPosition(this.model()) }
  async updateValuePosition(position: PivotValuePositionInput, index = -1, context: PivotReportCommandContext = {}): Promise<this> {
    const state = normalizePivotValuesPosition(normalizePivotValuePositionInput(position), index)
    return this.execute('sheet.command.update-pivot-value-position', { ...context, position: state.position, index: state.index })
  }
  async refresh(context: PivotReportCommandContext = {}): Promise<this> { return this.execute('sheet.command.refresh-pivot-table', { ...context }) }
  async remove(context: PivotReportCommandContext = {}): Promise<void> {
    await this.execute('sheet.command.remove-pivot-table', { ...context })
  }
  drillDown(rowOffset: number, columnOffset: number): { headers: string[]; rows: CellScalar[][] } {
    return pivotDrillDown(this.workbook(), this.model(), rowOffset, columnOffset)
  }

  private async execute(commandId: string, params: Record<string, unknown>): Promise<this> {
    const execution = { cancelled: false }
    await this.api.executeCommand(commandId, { ...params, unitId: this.unitId, pivotTableId: this.id }, execution)
    if (execution.cancelled) throw new DOMException('透视报告命令已取消。', 'AbortError')
    return this
  }
  private model(workbook = this.workbook()): PivotTableModel {
    const model = this.readableReport(workbook)
    if (!model) throw new Error(`Pivot table not found: ${this.id}`)
    return model
  }
  private readableReport(workbook: WorkbookModel | undefined): PivotTableModel | undefined {
    if (!workbook) return undefined
    const report = workbook.pivotTables?.find(pivot => pivot.id === this.id)
    if (report) assertPivotReportReadPermission(workbook, report, this.api.currentUserId)
    return report
  }
  private workbook(): WorkbookModel {
    const workbook = this.api.getWorkbookModel(this.unitId)
    if (!workbook) throw new Error(`Workbook not found: ${this.unitId}`)
    return workbook
  }
}

export class FSheetSlicer {
  private readonly api: OfficeStudio
  readonly unitId: string
  readonly subUnitId: string
  readonly id: string

  constructor(api: OfficeStudio, unitId: string, id: string) {
    this.api = api
    this.unitId = unitId
    this.id = id
    this.subUnitId = api.getWorkbookModel(unitId)?.slicers?.find(control => control.id === id)?.hostSheetId ?? ''
  }

  getId(): string { return this.id }
  getUnitId(): string { return this.unitId }
  getSubUnitId(): string { return this.subUnitId }
  getDrawingId(): string { return this.id }
  /** Local hosted-model projection. It remains readable when a source/cache is unavailable. */
  getModel(): SlicerModel { return cloneModel(this.model()) }
  getInfo(): ISheetSlicerInfo { return readSheetSlicerInfo(this.workbook(), this.model()) }
  getDrawing(): ISheetSlicerDrawing | undefined {
    const model = this.optionalModel()
    return model?.drawing ? readSheetSlicerDrawing(this.workbook(), model) : undefined
  }
  getSource(): SheetSlicerSourceSpec | undefined {
    const model = this.optionalModel()
    return model ? readSheetSlicerSource(this.workbook(), model) : undefined
  }
  getCache(): SlicerCacheDefinition | undefined {
    const cache = this.optionalCache()
    return cache?.type === 'slicer' ? sheetSlicerCacheDefinition(this.workbook(), cache) : undefined
  }
  /** Local retained cache projection used by the independent Timeline facade. */
  getCacheModel(): import('../domain/model.ts').SlicerCacheModel | undefined {
    const cache = this.optionalCache()
    return cache ? cloneModel(cache) : undefined
  }
  toBuilder(): FBoundSheetSlicerBuilder { return FSheetSlicerBuilder.fromInfo(this.api, this.unitId, this.getInfo()) }
  async update(info: ISheetSlicerInfo, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<this> {
    const accepted = await this.api.executeCommand(SLICER_PUBLIC_COMMANDS.update, { unitId: this.unitId, slicerId: this.id, info,
      ...slicerCommandContext(context) })
    if (!accepted) throw new Error('切片器信息更新未能提交。')
    return this
  }
  /** Local display projection shares raw identity and cross-filter availability with public member windows. */
  getDisplayMembers(): SlicerDisplayMember[] {
    const workbook = this.workbook(), model = this.model()
    assertSlicerSourceReadPermission(workbook, model, this.api.currentUserId)
    return getSlicerDisplayMembers(workbook, model, this.api.regionalSettings.locale.value)
  }
  /** Local Canvas/panel label projection; public getItems is an asynchronous typed window. */
  getItemLabels(): string[] {
    const workbook = this.workbook(), model = this.model()
    assertSlicerSourceReadPermission(workbook, model, this.api.currentUserId)
    return getSlicerItems(workbook, model, this.api.regionalSettings.locale.value)
  }
  async getItems(request: ISheetSlicerItemsRequest = {}): Promise<ISlicerSourceMemberWindow> {
    const workbook = this.workbook(), model = this.model(), context = this.queryContext(workbook, model)
    return this.api.slicerMemberQueryService.getItems(workbook, model, request, context)
  }
  /** Local Canvas window folds raw captions and retains checked/partial states; the public typed member API is independent. */
  async getDisplayMemberWindow(request: ISheetSlicerItemsRequest = {}): Promise<import('../features/slicer/slicer-member-query.ts').ISlicerDisplayMemberWindow> {
    const workbook = this.workbook(), model = this.model(), context = this.queryContext(workbook, model)
    return this.api.slicerMemberQueryService.getDisplayMemberWindow(workbook, model, request, context)
  }
  async getSourceMetadata(): Promise<ISlicerSourceMetadata> {
    const workbook = this.workbook(), model = this.model(), context = this.queryContext(workbook, model)
    return this.api.slicerMemberQueryService.getSourceMetadata(workbook, model, context)
  }
  /** Owner-bound Canvas reads can cancel their own query without cancelling another API caller's task. */
  async getCanvasSourceMetadata(signal?: AbortSignal): Promise<ISlicerSourceMetadata> {
    const workbook = this.workbook(), model = this.model(), context = this.queryContext(workbook, model)
    return this.api.slicerMemberQueryService.getSourceMetadata(workbook, model, context, signal)
  }
  getSelection(): RecordSelection | { mode: 'condition' | 'color' | 'manual' } | undefined {
    const workbook = this.api.getWorkbookModel(this.unitId), model = this.optionalModel()
    if (!workbook || !model || model.type !== 'slicer') return undefined
    assertSlicerViewPermission(workbook, model, this.api.currentUserId, false)
    const retained = this.optionalCache()
    let cache: import('../domain/model.ts').SlicerCacheModel
    try { cache = getSlicerCache(workbook, model) }
    catch (error) {
      if (!(error instanceof SlicerConnectionError)) throw error
      if (error.code === 'source-missing' || error.code === 'field-missing') {
        return retained?.source.kind === 'pivot' ? slicerPublicRecordSelection(retained.recordSelection) : undefined
      }
      if (error.code === 'invalid-resource' && !retained) return undefined
      throw error
    }
    assertSlicerSourceReadPermission(workbook, model, this.api.currentUserId)
    if (cache.source.kind === 'table') {
      const filter = getSlicerTableNativeFilter(workbook, model)
      if (filter?.kind === 'condition') return { mode: 'condition' }
    }
    const selection = readSlicerRecordSelection(workbook, model)
    if (selection && selection.mode !== 'all' && selection.values.every(isRecordValue)) return normalizeRecordSelection(selection)
    return slicerPublicRecordSelection(selection, getSlicerSourceValues(workbook, model), getSlicerSourceRecordValues(workbook, model))
  }
  getSelectedItems(): string[] | undefined {
    const workbook = this.workbook(), model = this.model()
    assertSlicerSourceReadPermission(workbook, model, this.api.currentUserId)
    return readSlicerSelection(workbook, model)
  }
  getRecordSelection(): PivotRecordSelection | undefined {
    const workbook = this.workbook(), model = this.model()
    assertSlicerSourceReadPermission(workbook, model, this.api.currentUserId)
    return readSlicerRecordSelection(workbook, model)
  }
  getItemState(): { checkedItems: string[]; partialItems: string[] } {
    const workbook = this.workbook(), model = this.model()
    assertSlicerSourceReadPermission(workbook, model, this.api.currentUserId)
    return readSlicerItemState(workbook, model)
  }
  getCacheId(): string | undefined { return this.optionalCache()?.id }
  getConnections(): SheetSlicerConnections | undefined {
    const cache = this.optionalCache()
    return cache?.source.kind === 'pivot' ? cloneModel(cache.connections ?? { pivotTables: [] }) : undefined
  }
  getSettings(): SheetSlicerSettings | undefined {
    const model = this.optionalModel()
    if (!model || model.type !== 'slicer') return undefined
    return readSlicerSettings(model)
  }
  getCacheOptions(): import('../domain/model.ts').SheetSlicerCacheOptions | undefined {
    const cache = this.optionalCache()
    return cache?.type === 'slicer' ? normalizeSlicerCacheOptions(cache.options) : undefined
  }
  async updateSettings(patch: Partial<SheetSlicerSettings>, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand('sheet.command.update-slicer-settings', { unitId: this.unitId, slicerId: this.id, patch,
      ...slicerCommandContext(context) })
  }
  async setCacheOptions(patch: Partial<import('../domain/model.ts').SheetSlicerCacheOptions>, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand('sheet.command.patch-slicer-cache-options', { unitId: this.unitId, slicerId: this.id, patch,
      ...slicerCommandContext(context) })
  }
  setName(name: string): Promise<boolean> { return this.updateSettings({ name }) }
  setCaption(caption: string): Promise<boolean> { return this.updateSettings({ caption }) }
  setStyle(style: string): Promise<boolean> { return this.updateSettings({ style }) }
  clearStyle(): Promise<boolean> { return this.updateSettings({ style: undefined }) }
  setColumnCount(columnCount: number): Promise<boolean> { return this.updateSettings({ columnCount }) }
  setRowHeight(rowHeight: number): Promise<boolean> { return this.updateSettings({ rowHeight }) }
  setShowCaption(showCaption: boolean): Promise<boolean> { return this.updateSettings({ showCaption }) }
  setLockedPosition(lockedPosition: boolean): Promise<boolean> { return this.updateSettings({ lockedPosition }) }
  setStartItem(startItem: number): Promise<boolean> { return this.updateSettings({ startItem }) }
  setPosition(anchor: SheetSlicerAnchorSpec): this { return this.setPlacement({ anchor }) }
  setAbsolutePosition(x: number, y: number): this { return this.setPlacement({ position: { x, y } }) }
  setSize(width: number, height: number): this { return this.setPlacement({ size: { width, height } }) }
  bringToFront(): this { return this.setOrder({ arrangeType: 'front' }) }
  bringForward(): this { return this.setOrder({ arrangeType: 'forward' }) }
  sendBackward(): this { return this.setOrder({ arrangeType: 'backward' }) }
  sendToBack(): this { return this.setOrder({ arrangeType: 'back' }) }
  setZOrder(index: number): this {
    if (typeof index !== 'number' || !Number.isFinite(index)) throw new TypeError('绘图层级必须是有限数值。')
    return this.setOrder({ zOrder: index })
  }
  private setPlacement(placement: SheetSlicerPlacement): this {
    this.model()
    const accepted = this.api.executeCommandSync(SLICER_PUBLIC_COMMANDS.placement, { unitId: this.unitId, slicerId: this.id, placement })
    if (!accepted) throw new Error('切片器或时间线绘图位置更新未能提交。')
    return this
  }
  private setOrder(order: { arrangeType: SheetDrawingArrangeType; zOrder?: never } | { zOrder: number; arrangeType?: never }): this {
    const workbook = this.workbook(), model = this.model(), selection: SheetDrawingRef[] = [{ kind: model.type, id: this.id }]
    assertSlicerViewPermission(workbook, model, this.api.currentUserId, true)
    const plan = planDrawingArrange(createSheetDrawingScene(workbook, this.subUnitId), { selection, ...order })
    const accepted = this.api.executeCommandSync(SHEET_DRAWING_GROUP_COMMAND_IDS.arrange, { unitId: this.unitId, sheetId: this.subUnitId, selection, ...order })
    if (!accepted && plan.status !== 'noop') throw new Error('切片器或时间线绘图层级更新未能提交。')
    return this
  }
  async getConnectionCandidates(): Promise<SlicerConnectionCandidate[]> {
    const workbook = this.workbook(), model = this.model(), cache = getSlicerCache(workbook, model)
    this.api.assertCanViewWorksheet(this.unitId, model.hostSheetId)
    if (cache.source.kind === 'table') return []
    const source = getSlicerPivotSource(workbook, model)
    this.api.assertCanViewWorksheet(this.unitId, source.subUnitId)
    const sourceSheet = workbook.sheets.find(sheet => sheet.id === source.subUnitId)!
    if (!canViewProtectedRanges(sourceSheet, [source.range], this.api.currentUserId)) throw new SlicerConnectionError('permission-denied', '没有查看切片器来源范围的权限。')
    return getSlicerConnectionCandidates(workbook, model).filter(candidate => {
      const sheet = workbook.sheets.find(item => item.id === candidate.subUnitId)
      return sheet && canViewWorksheetProtection(sheet, this.api.currentUserId)
    })
  }
  async setConnections(connections: SheetSlicerConnections, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand('sheet.command.set-slicer-connections', { unitId: this.unitId, slicerId: this.id, connections,
      ...slicerCommandContext(context) })
  }
  async setItems(items: string[] | null, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<this> {
    const accepted = await this.api.executeCommand('sheet.command.set-slicer-items', { unitId: this.unitId, slicerId: this.id, selectedItems: items,
      ...slicerCommandContext(context) })
    if (!accepted) throw new Error('切片器成员筛选未能提交。')
    return this
  }
  async setSelection(selection: RecordSelection, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<boolean> {
    let normalized: RecordSelection
    try { normalized = normalizeRecordSelection(selection) }
    catch (error) { if (error instanceof TypeError || error instanceof RangeError) return false; throw error }
    return this.setRecordSelection(normalized, context)
  }
  async setItemStates(checkedItems: string[], partialItems: string[], context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand('sheet.command.set-slicer-item-states', { unitId: this.unitId, slicerId: this.id, checkedItems, partialItems,
      ...slicerCommandContext(context) })
  }
  async setRecordSelection(selection: PivotRecordSelection | null, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand('sheet.command.set-slicer-record-selection', { unitId: this.unitId, slicerId: this.id, selection,
      ...slicerCommandContext(context) })
  }
  async setTimelineRange(range: SlicerTimelineRange | null, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<this> {
    const accepted = await this.api.executeCommand('sheet.command.set-timeline-range', { unitId: this.unitId, slicerId: this.id, range,
      ...slicerCommandContext(context) })
    if (!accepted) throw new Error('时间线筛选未能提交。')
    return this
  }
  async updatePresentation(patch: import('../features/slicer/slicer-engine').SlicerPresentationPatch, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<this> {
    const accepted = await this.api.executeCommand('sheet.command.update-slicer-presentation', { unitId: this.unitId, slicerId: this.id, patch,
      ...slicerCommandContext(context) })
    if (!accepted) throw new Error('切片器显示设置未能提交。')
    return this
  }
  async clearFilter(context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand('sheet.command.clear-slicer-filter', { unitId: this.unitId, slicerId: this.id,
      ...slicerCommandContext(context) })
  }
  async remove(context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand('sheet.command.remove-slicer', { unitId: this.unitId, slicerId: this.id,
      ...slicerCommandContext(context) })
  }
  private optionalCache(): import('../domain/model.ts').SlicerCacheModel | undefined {
    const workbook = this.api.getWorkbookModel(this.unitId), model = this.optionalModel()
    if (!workbook || !model) return undefined
    if (model.cacheId) return workbook.slicerCaches?.find(cache => cache.id === model.cacheId && cache.unitId === this.unitId && cache.type === model.type
      && (cache.source.kind === 'table' ? cache.source.columnId : cache.source.sourceFieldId) === model.sourceFieldId)
    try { return getSlicerCache(workbook, model) }
    catch (error) { if (error instanceof SlicerConnectionError) return undefined; throw error }
  }
  private queryContext(workbook: WorkbookModel, model: SlicerModel): SlicerMemberQueryContext {
    assertSlicerSourceReadPermission(workbook, model, this.api.currentUserId)
    const revision = this.api.getWorkbookRevision(this.unitId), userId = this.api.currentUserId
    const cache = getSlicerCache(workbook, model), identity = JSON.stringify({ cacheId: cache.id, source: cache.source, hostSheetId: model.hostSheetId })
    return { unitId: this.unitId, baseRevision: revision, locale: this.api.regionalSettings.locale.value, assertCurrent: () => {
      if (this.api.isDisposed) throw new SlicerMemberQueryError('SLICER_RPC_DISPOSED', '切片器工作台已释放。')
      const current = this.api.getWorkbookModel(this.unitId), view = current?.slicers?.find(control => control.id === this.id)
      if (!current || !view) throw new SlicerMemberQueryError('SLICER_RPC_UNIT_DISPOSED', '切片器所属工作簿或对象已关闭。')
      if (view.hostSheetId !== this.subUnitId) throw new SlicerMemberQueryError('SLICER_SOURCE_INVALIDATED', '切片器所属工作表已更改。')
      if (current !== workbook || this.api.getWorkbookRevision(this.unitId) !== revision || this.api.currentUserId !== userId) {
        throw new SlicerMemberQueryError('SLICER_SOURCE_INVALIDATED', '切片器或其来源已在查询期间更改。')
      }
      const liveCache = getSlicerCache(current, view)
      if (JSON.stringify({ cacheId: liveCache.id, source: liveCache.source, hostSheetId: view.hostSheetId }) !== identity) {
        throw new SlicerMemberQueryError('SLICER_SOURCE_INVALIDATED', '切片器来源身份已更改。')
      }
      assertSlicerSourceReadPermission(current, view, userId)
    } }
  }
  private model(): SlicerModel {
    const model = this.optionalModel()
    if (!model) throw new Error(`Slicer not found: ${this.id}`)
    return model
  }
  private optionalModel(): SlicerModel | undefined {
    const workbook = this.api.getWorkbookModel(this.unitId), model = workbook?.slicers?.find(control => control.id === this.id)
    if (!workbook || !model) return undefined
    if (model.unitId !== this.unitId || model.hostSheetId !== this.subUnitId || !workbook.sheets.some(sheet => sheet.id === this.subUnitId)) {
      throw new SlicerConnectionError('invalid-target', '切片器的工作簿或绘图宿主已更改。')
    }
    assertSlicerViewPermission(workbook, model, this.api.currentUserId, false)
    return model
  }
  private workbook(): WorkbookModel {
    const workbook = this.api.getWorkbookModel(this.unitId)
    if (!workbook) throw new Error(`Workbook not found: ${this.unitId}`)
    return workbook
  }
}

/** The fixed public Timeline contract has date filtering and per-view settings, independently of Slicer member selections. */
export class FSheetTimeline {
  private readonly control: FSheetSlicer
  readonly subUnitId: string
  private readonly api: OfficeStudio;
  readonly unitId: string;
  readonly id: string;
  constructor(api: OfficeStudio, unitId: string, id: string) {
    this.api = api; this.unitId = unitId; this.id = id;
    
    this.control = new FSheetSlicer(api, unitId, id)
    this.subUnitId = this.control.getSubUnitId()
  }
  getId(): string { return this.id }
  getUnitId(): string { return this.unitId }
  getSubUnitId(): string { return this.subUnitId }
  getDrawingId(): string { return this.id }
  getModel(): SlicerModel {
    const model = this.control.getModel()
    if (model.type !== 'timeline') throw new SlicerConnectionError('invalid-target', '该对象不是时间线。')
    return model
  }
  private optionalModel(): SlicerModel | undefined {
    const model = this.api.getWorkbookModel(this.unitId)?.slicers?.find(view => view.id === this.id)
    return model ? this.getModel() : undefined
  }
  private workbook(): WorkbookModel {
    const workbook = this.api.getWorkbookModel(this.unitId)
    if (!workbook) throw new Error(`Workbook not found: ${this.unitId}`)
    return workbook
  }
  getDrawing(): ISheetSlicerDrawing | undefined { return this.optionalModel() ? this.control.getDrawing() : undefined }
  getSource(): SheetSlicerSourceSpec | undefined { return this.optionalModel() ? this.control.getSource() : undefined }
  getCacheId(): string | undefined { return this.optionalModel() ? this.control.getCacheId() : undefined }
  getCache(): ITimelineCacheDefinition | undefined {
    if (!this.optionalModel()) return undefined
    const cache = this.control.getCacheModel()
    return cache ? sheetTimelineCacheDefinition(this.workbook(), cache) : undefined
  }
  getSettings(): SheetTimelineSettings | undefined {
    const model = this.optionalModel()
    return model ? readTimelineSettings(model) : undefined
  }
  getInfo(): ISheetTimelineInfo { return readSheetTimelineInfo(this.workbook(), this.getModel()) }
  getSourceMetadata(): Promise<ISlicerSourceMetadata> { this.getModel(); return this.control.getSourceMetadata() }
  toBuilder(): FBoundSheetTimelineBuilder { return FSheetTimelineBuilder.fromInfo(this.api, this.unitId, this.getInfo()) }
  async update(info: ISheetTimelineInfo, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<this> {
    const accepted = await this.api.executeCommand(SLICER_PUBLIC_COMMANDS.updateTimeline, { unitId: this.unitId, slicerId: this.id, info,
      ...slicerCommandContext(context) })
    if (!accepted) throw new Error('时间线信息更新未能提交。')
    return this
  }
  updateSettings(patch: TimelineSettingsInputPatch, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand(SLICER_PUBLIC_COMMANDS.timelineSettings, { unitId: this.unitId, slicerId: this.id, patch,
      ...slicerCommandContext(context) })
  }
  setName(name: string): Promise<boolean> { return this.updateSettings({ name }) }
  setCaption(caption: string): Promise<boolean> { return this.updateSettings({ caption }) }
  setStyle(style: string): Promise<boolean> { return this.updateSettings({ style }) }
  clearStyle(): Promise<boolean> { return this.updateSettings({ style: undefined }) }
  setLevel(level: TimelinePublicLevel | import('../domain/model.ts').TimelineLevel): Promise<boolean> { return this.updateSettings({ level }) }
  setSelectionLevel(selectionLevel: TimelinePublicLevel | import('../domain/model.ts').TimelineLevel): Promise<boolean> { return this.updateSettings({ selectionLevel }) }
  setScrollPosition(scrollPosition: number): Promise<boolean> { return this.updateSettings({ scrollPosition }) }
  setShowHeader(showHeader: boolean): Promise<boolean> { return this.updateSettings({ showHeader }) }
  setShowSelectionLabel(showSelectionLabel: boolean): Promise<boolean> { return this.updateSettings({ showSelectionLabel }) }
  setShowTimeLevel(showTimeLevel: boolean): Promise<boolean> { return this.updateSettings({ showTimeLevel }) }
  setShowHorizontalScrollbar(showHorizontalScrollbar: boolean): Promise<boolean> { return this.updateSettings({ showHorizontalScrollbar }) }
  getConnections(): SheetSlicerConnections | undefined { return this.optionalModel() ? this.control.getConnections() : undefined }
  getConnectionCandidates(): Promise<SlicerConnectionCandidate[]> { this.getModel(); return this.control.getConnectionCandidates() }
  setConnections(connections: SheetSlicerConnections, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<boolean> {
    this.getModel(); return this.control.setConnections(connections, context)
  }
  setPosition(anchor: SheetSlicerAnchorSpec): this { this.getModel(); this.control.setPosition(anchor); return this }
  setAbsolutePosition(x: number, y: number): this { this.getModel(); this.control.setAbsolutePosition(x, y); return this }
  setSize(width: number, height: number): this { this.getModel(); this.control.setSize(width, height); return this }
  bringToFront(): this { this.getModel(); this.control.bringToFront(); return this }
  bringForward(): this { this.getModel(); this.control.bringForward(); return this }
  sendBackward(): this { this.getModel(); this.control.sendBackward(); return this }
  sendToBack(): this { this.getModel(); this.control.sendToBack(); return this }
  setZOrder(index: number): this { this.getModel(); this.control.setZOrder(index); return this }
  getDateRange(): ITimelineRange | undefined {
    const model = this.optionalModel()
    return model ? readTimelineDateRange(this.workbook(), model) : undefined
  }
  getDateCondition(): ITimelineDateCondition | undefined {
    const model = this.optionalModel()
    return model ? readTimelineDateCondition(this.workbook(), model) : undefined
  }
  setDateRange(range: ITimelineRange | undefined, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<boolean> {
    return this.api.executeCommand(SLICER_PUBLIC_COMMANDS.dateRange, { unitId: this.unitId, slicerId: this.id, range,
      ...slicerCommandContext(context) })
  }
  async getDateBounds(): Promise<{ minDate?: number; maxDate?: number; dateSystem: 'date1900' | 'date1904' }> {
    const dateSystem = this.workbook().date1904 ? 'date1904' : 'date1900'
    const metadata = await this.getSourceMetadata()
    return { dateSystem, ...(metadata.timeline?.minDate === undefined ? {} : { minDate: metadata.timeline.minDate }),
      ...(metadata.timeline?.maxDate === undefined ? {} : { maxDate: metadata.timeline.maxDate }) }
  }
  /** Local combined properties transaction for Canvas/property-panel geometry and settings. */
  async updatePresentation(patch: TimelinePresentationPatch, context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<this> {
    const accepted = await this.api.executeCommand('sheet.command.update-slicer-presentation', { unitId: this.unitId, slicerId: this.id, patch,
      ...slicerCommandContext(context) })
    if (!accepted) throw new Error('时间线显示设置未能提交。')
    return this
  }
  clearFilter(context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<boolean> { return this.setDateRange(undefined, context) }
  remove(context: import('./slicer-command-context.ts').SlicerCommandContext = {}): Promise<boolean> { this.getModel(); return this.control.remove(context) }
}

export class FDocument {
  createComputeClient(options?: import('../compute/client.ts').ComputeClientOptions): import('../compute/client.ts').OfficeComputeClient {
    this.model(); return this.api.createComputeClient(options)
  }
  createParserClient(): import('../services/wasmAdapter.ts').OfficeParserClient {
    this.model(); return this.api.createParserClient()
  }
  createWriterClient(): import('../services/exportService.ts').OfficeWriterClient {
    this.model(); return this.api.createWriterClient()
  }
  canRunChartUpdate(): boolean {
    return !this.isDisposed && !this.api.isReadOnly && !this.api.getCommandDisabledReasons('doc.command.update-chart', this.id).length
  }
  createAuxiliaryWorker(kind: import('./office-platform-services.ts').OfficeAuxiliaryWorkerKind): Worker {
    this.model(); return this.api.createAuxiliaryWorker(kind, this.id)
  }
  openSignatures(): boolean { this.model(); return this.api.executeCommandSync('office.operation.open-signatures', { unitId: this.id }) }
  verifySignatures(options?: import('./office-signature-commands.ts').OfficeSignatureCommandOptions) {
    this.model(); return this.api.verifyOfficeSignatures(this.id, options)
  }
  addSignature(creation: import('../features/signatures/office-signature-types.ts').OfficeSignatureCreation,
    options?: import('./office-signature-commands.ts').OfficeSignatureCommandOptions) {
    this.model(); return this.api.addOfficeSignature(this.id, creation, options)
  }
  removeSignatures(partNames?: readonly string[], options?: import('./office-signature-commands.ts').OfficeSignatureCommandOptions) {
    this.model(); return this.api.removeOfficeSignatures(this.id, partNames, options)
  }
  archiveSignature(request: import('../features/signatures/office-signature-types.ts').OfficeSignatureArchiveRequest,
    options?: import('./office-signature-commands.ts').OfficeSignatureCommandOptions) {
    this.model(); return this.api.archiveOfficeSignature(this.id, request, options)
  }
  getChartThemeRegistry(): ChartThemeRegistry { this.model(); return this.api.chartThemes }
  get isDisposed(): boolean {
    return this.released || this.studio.isDisposed || !this.studio.hasDocument(this.id)
      || this.studio.editor.history.units[this.id] !== this.unitOwner
  }
  get regionalSettings() { return this.api.regionalSettings }
  get workbenchTheme() { return this.api.workbenchTheme }
  workbenchUiHost() { return this.api.workbenchUiHost(this.id) }
  private readonly studio: OfficeStudio
  private readonly unitOwner: object | undefined
  private released = false
  private readonly uiBindings = new Set<Disposable>()
  readonly id: string

  constructor(api: OfficeStudio, id: string) {
    this.studio = api
    this.id = id
    if (api.getDocumentModel(id)) api.editor.history.captureSavepoint(id)
    this.unitOwner = api.editor.history.units[id]
  }

  getId(): string { return this.id }
  /** Release this facade while OfficeStudio retains ownership of the document. */
  dispose(): void {
    this.released = true
    for (const binding of this.uiBindings) binding.dispose()
    this.uiBindings.clear()
  }
  private ownUiBinding(owner: Disposable): Disposable {
    const bindings = this.uiBindings
    const binding = { dispose() { owner.dispose(); bindings.delete(binding) } }
    bindings.add(binding)
    return binding
  }
  private uiCommandParams<T extends object>(params: T, normalize: (raw: unknown) => T): T & { unitId: string } {
    const source = this.model(), api = this.api, guard = workbookCommandGuard(params)
    const data = normalize(params), signature = workbookCommandParamsSignature(params)
    return bindWorkbookCommandGuard({ ...data, unitId: this.id }, () => {
      guard?.()
      normalize(params)
      if (this.released || api.isDisposed || api.getDocumentModel(this.id) !== source || workbookCommandParamsSignature(params) !== signature) {
        throw new RangeError('文档界面命令的参数、Facade 或文档已释放或替换。')
      }
    })
  }
  private get api(): OfficeStudio {
    if (this.isDisposed) throw new Error('Document facade has been disposed')
    return this.studio
  }
  getCurrentUserId(): string { return this.api.currentUserId }
  /** A persistent history service is connected and permits reading this unit. */
  hasHistory(): boolean { return !this.isDisposed && canOpenOfficeHistory(this.studio, this.id) }
  /** Availability of this document's persistent edit-history panel. */
  canOpenHistory(): boolean {
    return this.hasHistory() && this.api.getCommandDisabledReasons(OFFICE_HISTORY_COMMANDS.docs, this.id).length === 0
  }
  openHistory(): boolean {
    this.model()
    return this.api.executeCommandSync(OFFICE_HISTORY_COMMANDS.docs, { unitId: this.id })
  }
  getDocumentFormRoles(): readonly string[] | undefined { return this.api.getDocumentFormRoles(this.id) }
  getOutputPermissions(): DocumentOutputPermissions { return this.api.getDocumentOutputPermissions(this.id) }
  get outputPermissionGeneration(): number { return this.api.getDocumentOutputPermissionGeneration(this.id) }
  assertCanPrint(): void { this.api.assertCanPrintDocument(this.id) }
  assertCanExport(): void { this.api.assertCanExportDocument(this.id) }
  bindPrintEditor(editor: DocumentPrintEditor): DocumentPrintEditorHandle { this.model(); return bindDocumentPrintEditor(this.api, this.id, editor) }
  print(settings?: Partial<DocumentPrintSettings>): boolean {
    const input = { unitId: this.id, ...(settings === undefined ? {} : { settings }) }
    assertDocumentPrintCommandParams(input)
    return this.api.executeCommandSync(DOCUMENT_PRINT_COMMAND, input)
  }
  /** The shared instance layer is presentation state, outside document history. */
  getInstanceWatermark(): SheetWatermarkModel | null | undefined { this.model(); return this.api.getInstanceSheetWatermark() }
  get instanceWatermarkGeneration(): number { this.model(); return this.api.instanceSheetWatermarkGeneration }
  bindWatermarkEditor(editor: DocumentWatermarkEditor): DocumentWatermarkEditorHandle { this.model(); return bindDocumentWatermarkEditor(this.api, this.id, editor) }
  openWatermarkEditor(): boolean { return this.api.executeCommandSync(DOCUMENT_WATERMARK_EDITOR_OPERATION, { unitId: this.id }) }
  getWatermark(): DocumentWatermarkModel | undefined {
    const model = this.model(), value = model.watermark
    assertDocumentPermission(model.permissionRules ?? [], { documentId: this.id, userId: this.getCurrentUserId() }, 'view',
      value?.rules.flatMap(rule => documentWatermarkRuleTargets(model, rule)) ?? [])
    return value === undefined ? undefined : normalizeDocumentWatermark(value)
  }
  setWatermark(watermark: DocumentWatermarkModel | null): this {
    this.api.executeCommandSync('doc.command.set-document-watermarks', { unitId: this.id,
      watermark: watermark === null ? null : normalizeDocumentWatermark(watermark) }); return this
  }
  getPermissionAdminUserId(): string { return this.api.permissionAdminUserId }
  getName(): string { return this.model().name }
  setName(name: string): this { this.api.executeCommandSync('doc.command.set-name', { unitId: this.id, name }); return this }
  getCommandDisabledReasons(commandId: string) { return this.api.getCommandDisabledReasons(commandId, this.id) }
  getZoomRatio(): number { return this.api.getDocumentZoomRatio(this.id) }
  getCharacterPreferences(): DocumentCharacterPreferencesStore {
    this.model()
    return this.api.documentCharacterPreferences
  }
  setZoomRatio(ratio: number): boolean { return this.api.setDocumentZoomRatio(this.id, ratio) }
  onZoomRatioChanged(listener: (event: ApiEventMap['DocumentZoomRatioChanged']) => void): Disposable {
    return this.api.events.addEvent('DocumentZoomRatioChanged', event => { if (event.documentId === this.id) listener(event) })
  }
  /** Read the complete detached public snapshot without creating a savepoint. */
  getSnapshot(): UniverDocumentData {
    const model = this.model()
    assertDocumentSnapshotViewPermission(model, this.getCurrentUserId())
    for (const shape of model.shapes ?? []) assertDocumentPermission(model.permissionRules ?? [], { documentId: this.id, userId: this.getCurrentUserId() }, 'view', documentShapePermissionTargets(model, shape.id))
    return documentToPublicSnapshot(captureOfficeEmbedSnapshot(this.api, model).model, this.getModelRevision())
  }
  save(): UniverDocumentData {
    const snapshot = this.getSnapshot()
    this.api.markSaved('document', this.id)
    return snapshot
  }
  /** Project model snapshot for internal persistence and native Office writing. */
  saveModel(): DocumentModel {
    assertDocumentSnapshotViewPermission(this.model(), this.getCurrentUserId())
    const snapshot = saveDocumentSnapshot(captureOfficeEmbedSnapshot(this.api, this.model()).model)
    this.api.markSaved('document', this.id)
    return snapshot
  }
  undo(): boolean { return this.api.undo('document', this.id) }
  redo(): boolean { return this.api.redo('document', this.id) }
  getText(): string { return documentBodyText(this.model()) }
  getBody(segmentId = ''): UniverDocumentBody { return this.getBodyData(segmentId).body }
  getCustomBlockLayout(): { blocks: Array<{ blockId: string; startIndex: number; index: number }> } {
    return { blocks: (this.getBody().customBlocks ?? []).map(({ blockId, startIndex }, index) => ({ blockId, startIndex, index })) }
  }
  getBodyData(segmentId = ''): UniverDocumentBodyData { return this.getPublicBodyIndex(segmentId).data }
  getPublicBodyIndex(segmentId = ''): DocumentPublicBodyIndex {
    this.getSegmentModel(segmentId)
    return documentPublicBodyIndex(this.model(), this.getSegmentHost(segmentId))
  }
  getTextRange(startOffset: number, endOffset: number, segmentId = ''): FDocumentTextRange {
    assertDocumentPublicRange(this.getPublicBodyIndex(segmentId), startOffset, endOffset)
    return new FDocumentTextRange(this, startOffset, endOffset, segmentId)
  }
  insertText(index: number, text: string, segmentId = ''): boolean {
    return replacePublicDocumentText(this, index, index, text, segmentId)
  }
  getParagraphInfos(segmentId = ''): DocumentParagraphInfo[] { return documentPublicParagraphs(this.getPublicBodyIndex(segmentId)) }
  getSections(): FDocumentSection[] { return getDocumentSections(this.api, this) }
  getDocumentFlavor(): number { return getPublicDocumentFlavor(this) }
  isTraditional(): boolean { return this.getDocumentFlavor() === 1 }
  isModern(): boolean { return this.getDocumentFlavor() === 2 }
  ensurePageHeader(pageIndex = 0): string { return ensureDocumentPageHeaderFooter(this.api, this, 'header', pageIndex) }
  ensurePageFooter(pageIndex = 0): string { return ensureDocumentPageHeaderFooter(this.api, this, 'footer', pageIndex) }
  getHeaderFooterOptions(): DocumentHeaderFooterOptions { return getDocumentHeaderFooterOptions(this) }
  setHeaderFooterOptions(options: DocumentHeaderFooterOptions): boolean { return setDocumentHeaderFooterOptions(this.api, this, options) }
  insertHorizontalRule(offset: number, border?: import('../features/document/model/document-horizontal-line').DocumentParagraphBorderValue, segmentId = ''): FDocumentParagraph | null {
    const info = insertPublicDocumentHorizontalRule(this, offset, border, segmentId)
    return info ? new FDocumentParagraph(this, info, segmentId) : null
  }
  getSection(index: number): FDocumentSection | null { return this.getSections()[index] ?? null }
  getSectionAt(offset: number): FDocumentSection | null {
    return this.getSections().find(section => offset >= section.getRange().startOffset && offset < section.getRange().endOffset) ?? null
  }
  insertSectionBreak(offset: number, options: DocumentInsertSectionBreakOptions = {}): FDocumentSection | null { return insertPublicDocumentSection(this.api, this, offset, options) }
  insertColumnBreak(offset: number): boolean { return insertPublicDocumentColumnBreak(this.api, this, offset) }
  deleteRange(range: DocumentPublicDeleteRange): boolean { return deleteDocumentPublicRange(this, range) }
  getParagraphs(segmentId = ''): FDocumentParagraph[] { return this.getParagraphInfos(segmentId).map((item) => new FDocumentParagraph(this, item, segmentId)) }
  /** Paragraph APIs and the settings panel share the registered content command. */
  formatParagraph(paragraphId: string, patch: DocumentParagraphStylePatch, segmentId = ''): boolean {
    const scoped = this.getSegmentModel(segmentId), target = textTargets(scoped).find(candidate => (candidate.cellBlockId ?? candidate.blockId) === paragraphId)
    if (!target) throw new RangeError(`Document paragraph with id ${paragraphId} not found`)
    const host = this.getSegmentHost(segmentId)
    const effectivePatch = Object.fromEntries(Object.entries(patch).filter(([, value]) => value !== undefined)) as Partial<DocumentParagraphStyle>
    return this.executeCommand({ id: 'doc.command.format-paragraph', patch: effectivePatch, ...(host ? { host } : {}) },
      { anchor: { ...target, offset: 0 }, focus: { ...target, offset: 0 } }).changed
  }
  setParagraphPublicStyle(paragraphId: string, style: UniverDocumentParagraphStyle, segmentId = ''): boolean {
    const info = this.getParagraphInfos(segmentId).find(paragraph => paragraph.paragraphId === paragraphId)
    return !!info && Boolean(this.api.executeCommandSync(DOCUMENT_PARAGRAPH_STYLE_COMMAND, { unitId: this.id, segmentId,
      paragraphId, startOffset: info.startOffset, endOffset: info.endOffset, style }))
  }
  getParagraph(paragraphId: string, segmentId = ''): FDocumentParagraph | null { return this.findParagraphs({ paragraphId }, segmentId)[0] ?? null }
  findParagraphByText(text: string, segmentId = ''): FDocumentParagraph | null { return this.findParagraphs({ text, segmentId })[0] ?? null }
  findParagraphs(query: string | DocumentParagraphFindQuery, segmentId = ''): FDocumentParagraph[] {
    const match = typeof query === 'string' ? { text: query } : query
    segmentId = match.segmentId ?? segmentId
    return this.getParagraphInfos(segmentId).filter(info => (!match.text || info.text.includes(match.text))
      && (!match.paragraphId || info.paragraphId === match.paragraphId) && (!match.blockId || info.blockId === match.blockId))
      .map(info => new FDocumentParagraph(this, info, segmentId))
  }
  appendParagraph(text = '', segmentId = ''): FDocumentParagraph {
    return this.insertParagraph(this.getParagraphInfos(segmentId).length, text, segmentId)
  }
  insertParagraph(index: number, text = '', segmentId = ''): FDocumentParagraph {
    return new FDocumentParagraph(this, insertDocumentParagraph(this, index, text, segmentId), segmentId)
  }
  getModel(): DocumentModel { return this.model() }
  assertCanCopyContent(): void { this.api.assertCanCopyContent(this.id) }
  /** Bind the actual renderer; public TOC commands await this layout instead of estimating pages. */
  bindTocLayout(provider: DocumentTocLayoutProvider): DocumentTocLayoutHandle { return bindDocumentTocLayout(this.api, this.id, provider) }
  bindTocDialogEditor(editor: DocumentTocDialogEditor): DocumentTocDialogEditorHandle { return bindDocumentTocDialogEditor(this.api, this.id, editor) }
  openTableOfContentsDialog(): boolean { return this.api.executeCommandSync(DOCUMENT_TOC_DIALOG_OPERATION, { unitId: this.id }) }
  setHeadingCollapsed(paragraphId: string, collapsed: boolean): boolean {
    return this.api.executeCommandSync(SET_DOCUMENT_HEADING_COLLAPSED_COMMAND, { unitId: this.id, paragraphId, collapsed })
  }
  getLatexFormulas(segmentId = ''): FDocumentLatex[] { return documentLatexFormulaTargets(this, segmentId).map(item => new FDocumentLatex(this, item.rangeId, segmentId)) }
  getLatexFormula(rangeId: string, segmentId = ''): FDocumentLatex | null { return this.findLatexFormulas({ rangeId }, segmentId)[0] ?? null }
  getLatexFormulaAt(offset: number, segmentId = ''): FDocumentLatex | null {
    const id = documentLatexRangeAt(this.getPublicBodyIndex(segmentId), offset)
    return id ? this.getLatexFormula(id, segmentId) : null
  }
  findLatexFormulaByText(latex: string, segmentId = ''): FDocumentLatex | null { return this.findLatexFormulas(latex, segmentId)[0] ?? null }
  findLatexFormulas(query: string | DocumentLatexFindQuery, segmentId = ''): FDocumentLatex[] { return findDocumentLatexFormulas(this, query, segmentId) }
  insertLatexAtOffset(offset: number, latex: string, options: DocumentLatexInsertOptions = {}): FDocumentLatex | null { return insertDocumentLatexAtRange(this, offset, offset, latex, options) }
  insertLatexAtSelection(latex: string, options: DocumentLatexCreateOptions = {}): FDocumentLatex | null { return insertDocumentLatexAtSelection(this, latex, options) }
  /** Local UI binding; source drafts are not persisted until a formula command applies them. */
  bindLatexTemplateEditor(insert: (templateId: string) => boolean): DocumentLatexTemplateEditorHandle {
    return registerDocumentLatexTemplateEditor(this.api, this.id, insert)
  }
  /** Local UI binding; the fixed upstream contract is the popup operation IDs. */
  bindLatexPopupEditor(editor: DocumentLatexPopupEditor): DocumentLatexPopupEditorHandle {
    return registerDocumentLatexPopupEditor(this.api, this.id, editor)
  }
  bindImageEditor(editor: DocumentImageEditor): DocumentImageEditorHandle { return registerDocumentImageEditor(this.api, this.id, editor) }
  bindShapeEditor(open: (request: DocumentShapeUiRequest) => boolean): Disposable { return bindDocumentShapeEditor(this.api, this.id, open) }
  /** Binds the selected content control's properties and picture editor to this document. */
  bindContentControlEditor(open: (request: DocumentContentControlUiRequest) => boolean): Disposable {
    return bindDocumentContentControlEditor(this.api, this.id, open)
  }
  /** Binds table properties and floating toolbar operations to this document's UI owner. */
  bindTableEditor(open: (request: DocumentTableUiRequest) => boolean): Disposable {
    this.model()
    if (typeof open !== 'function') throw new TypeError('文档表格需要有效的界面宿主。')
    return this.ownUiBinding(bindDocumentTableEditor(this.api, this.id, request => {
      if (this.isDisposed) return false
      request.assertCurrent()
      return open(request)
    }))
  }
  /** Opens table UI through the workbench's registered commands and context checks. */
  executeTableUiCommand(id: DocumentTableUiCommandId, params: DocumentTableUiInput = {}): boolean {
    const input = this.uiCommandParams(params, documentTableUiInput)
    return this.api.executeCommandSync<DocumentTableUiInput, boolean>(id, input)
  }
  /** Bind the chart picker and chart editor to this mounted document. */
  bindChartUiEditor(editor: DocumentChartUiEditor): Disposable {
    this.model()
    const api = this.api, unitOwner = this.unitOwner
    if (!editor || typeof editor.execute !== 'function') throw new TypeError('文档图表需要有效的界面宿主。')
    const execute = editor.execute.bind(editor)
    let mounted = true
    const owner = bindDocumentChartUiEditor(api, this.id, { execute: request => {
      if (!mounted || this.released || api.isDisposed || !api.getDocumentModel(this.id) || api.editor.history.units[this.id] !== unitOwner) return false
      request.assertCurrent()
      return execute(request)
    } })
    const bindings = this.uiBindings
    const binding = { dispose() { mounted = false; owner.dispose(); bindings.delete(binding) } }
    bindings.add(binding)
    return binding
  }
  /** Open a chart draft through the same command and permissions as the ribbon. */
  executeChartUiCommand(id: DocumentChartUiCommandId, params: DocumentChartUiInput = {}): boolean {
    const source = this.model(), api = this.api, guard = workbookCommandGuard(params)
    const data = documentChartUiInput(params), signature = workbookCommandParamsSignature(params)
    const input = bindWorkbookCommandGuard({ ...data, unitId: this.id }, () => {
      guard?.()
      documentChartUiInput(params)
      if (this.released || api.isDisposed || api.getDocumentModel(this.id) !== source || workbookCommandParamsSignature(params) !== signature) {
        throw new RangeError('图表界面命令的 Facade 或文档已释放或替换。')
      }
    })
    return api.executeCommandSync<DocumentChartUiInput, boolean>(id, input)
  }
  /** Binds view and font resource operations to this document's workbench owner. */
  bindWorkbenchUiEditor(editor: DocumentWorkbenchUiEditor): Disposable {
    this.model()
    if (!editor || typeof editor.execute !== 'function' || editor.fullscreen !== undefined && typeof editor.fullscreen !== 'function') {
      throw new TypeError('文档工作台需要有效的界面宿主。')
    }
    const execute = editor.execute.bind(editor), fullscreen = editor.fullscreen?.bind(editor)
    const list = editor.getListSelection?.bind(editor)
    return this.ownUiBinding(bindDocumentWorkbenchUiEditor(this.api, this.id, {
      ...(list ? { getListSelection: () => this.isDisposed ? undefined : list() } : {}),
      execute: request => { if (this.isDisposed) return false; request.assertCurrent(); return execute(request) },
      ...(fullscreen ? { fullscreen: (request: Parameters<NonNullable<DocumentWorkbenchUiEditor['fullscreen']>>[0]) => {
        if (this.isDisposed) return false
        request.assertCurrent()
        return fullscreen(request)
      } } : {}),
    }))
  }
  /** Insert at the live header/footer selection. Stale selections are refused by the owning editor. */
  insertHeaderFooterField(input: import('../features/document/controllers/document-header-footer-field.ts').DocumentHeaderFooterFieldInput): boolean {
    return this.executeWorkbenchUiCommand(DOCUMENT_WORKBENCH_UI_COMMANDS.insertHeaderFooterField, input)
  }
  selectList(params: import('../features/document/commands/document-list-marker.ts').DocumentListRangeRequest) {
    return this.executeWorkbenchUiCommand(DOCUMENT_WORKBENCH_UI_COMMANDS.selectList, params)
  }
  getListSelection() { return getActiveDocumentListSelection(this.api, this.id) }
  /** Runs a cancellable synchronous workbench operation for this document. */
  executeWorkbenchUiCommand(id: Exclude<DocumentWorkbenchUiCommandId, typeof DOCUMENT_WORKBENCH_UI_COMMANDS.fullscreen>, params: DocumentWorkbenchUiInput = {}): boolean {
    const input = this.uiCommandParams(params, raw => documentWorkbenchUiInput(raw, id))
    return this.api.executeCommandSync<DocumentWorkbenchUiInput, boolean>(id, input)
  }
  /** Runs workbench operations including the browser's asynchronous fullscreen request. */
  executeWorkbenchUiCommandAsync(id: DocumentWorkbenchUiCommandId, params: DocumentWorkbenchUiInput = {}): Promise<boolean> {
    const input = this.uiCommandParams(params, raw => documentWorkbenchUiInput(raw, id))
    return this.api.executeCommand<DocumentWorkbenchUiInput, boolean>(id, input)
  }
  /** Local UI owner for story navigation and the fixed desktop context ribbon. */
  bindHeaderFooterEditor(editor: DocumentHeaderFooterEditor): DocumentHeaderFooterEditorHandle {
    return registerDocumentHeaderFooterEditor(this.api, this.id, editor)
  }
  insertImage(options: DocumentImageInsertOptions): Promise<FDocumentImage | null> { return insertDocumentImage(this, options) }
  getImage(imageId: string, segmentId = ''): FDocumentImage | null { return getDocumentImage(this, imageId, segmentId) }
  getImages(segmentId = ''): FDocumentImage[] { return getDocumentImages(this, segmentId) }
  insertShape(input: DocumentShapePublicCreateInput): FDocumentShape | FDocumentConnectorShape | null { return insertDocumentShape(this, input) }
  getShape(shapeId: string): FDocumentShape | FDocumentConnectorShape | null { return getDocumentShape(this, shapeId) }
  getShapes(): Array<FDocumentShape | FDocumentConnectorShape> { return getDocumentShapes(this) }
  newChart(type: ChartType): DocumentChartBuilder { this.model(); return new DocumentChartBuilder(type) }
  insertChart(info: DocumentChartInfo): Promise<FDocumentChart | null> { return insertDocumentChart(this, info) }
  getCharts(): FDocumentChart[] { return getDocumentCharts(this) }
  getChart(id: string): FDocumentChart | null { return getDocumentChart(this, id) }
  alignImages(images: readonly (FDocumentImage | string)[], align: DocumentImageAlign, segmentId = '', options: DocumentImageGeometryReadOptions = {}): boolean {
    return alignDocumentImages(this, images, align, segmentId, options)
  }
  transformImages(images: readonly (FDocumentImage | string)[], transform: DocumentImageBatchTransform, segmentId = '', options: DocumentImageGeometryReadOptions = {}): boolean {
    return transformDocumentImages(this, images, transform, segmentId, options)
  }
  arrangeImages(images: readonly (FDocumentImage | string)[], arrange: DocumentImageArrange | number, segmentId = ''): boolean {
    return arrangeDocumentImages(this, images, arrange, segmentId)
  }
  removeImages(images: readonly (FDocumentImage | string)[], segmentId = ''): boolean { return removeDocumentImages(this, images, segmentId) }
  openLatexPopup(request: Omit<DocumentLatexPopupOperationRequest, 'unitId'> = {}): boolean {
    return this.api.executeCommandSync(DOCUMENT_LATEX_POPUP_OPERATIONS.open, { ...request, unitId: this.id })
  }
  closeLatexPopup(): boolean {
    return this.api.executeCommandSync(DOCUMENT_LATEX_POPUP_OPERATIONS.close, { unitId: this.id })
  }
  insertLatexTemplate(templateId: string): boolean {
    return this.api.executeCommandSync(DOCUMENT_LATEX_TEMPLATE_OPERATION, { unitId: this.id, templateId })
  }
  getQuotes(segmentId = ''): FDocumentQuote[] { return documentStructuredBlocks(this, 'quote', segmentId).map(block => new FDocumentQuote(this, block.id, segmentId)) }
  getQuote(blockId: string, segmentId = ''): FDocumentQuote | null { return this.findQuotes({ blockId }, segmentId)[0] ?? null }
  getQuoteAt(offset: number, segmentId = ''): FDocumentQuote | null {
    const block = documentStructuredBlockAt(this, 'quote', offset, segmentId); return block ? new FDocumentQuote(this, block.id, segmentId) : null
  }
  findQuotes(query: string | DocumentStructuredFindQuery, segmentId = ''): FDocumentQuote[] { return findDocumentStructuredBlocks(this, 'quote', query, segmentId).map(block => new FDocumentQuote(this, block.id, segmentId)) }
  findQuoteByText(text: string, segmentId = ''): FDocumentQuote | null { return this.findQuotes(text, segmentId)[0] ?? null }
  insertQuote(paragraph: FDocumentParagraph, options?: DocumentQuoteInsertOptions): FDocumentQuote | null
  insertQuote(options?: DocumentQuoteInsertOptions): FDocumentQuote | null
  insertQuote(paragraphOrOptions: FDocumentParagraph | DocumentQuoteInsertOptions = {}, options: DocumentQuoteInsertOptions = {}): FDocumentQuote | null { return insertDocumentQuote(this, paragraphOrOptions, options) }
  getCallouts(segmentId = ''): FDocumentCallout[] { return documentStructuredBlocks(this, 'callout', segmentId).map(block => new FDocumentCallout(this, block.id, segmentId)) }
  getCallout(blockId: string, segmentId = ''): FDocumentCallout | null { return this.findCallouts({ blockId }, segmentId)[0] ?? null }
  getCalloutAt(offset: number, segmentId = ''): FDocumentCallout | null {
    const block = documentStructuredBlockAt(this, 'callout', offset, segmentId); return block ? new FDocumentCallout(this, block.id, segmentId) : null
  }
  findCallouts(query: string | DocumentStructuredFindQuery, segmentId = ''): FDocumentCallout[] { return findDocumentStructuredBlocks(this, 'callout', query, segmentId).map(block => new FDocumentCallout(this, block.id, segmentId)) }
  findCalloutByText(text: string, segmentId = ''): FDocumentCallout | null { return this.findCallouts(text, segmentId)[0] ?? null }
  insertCallout(paragraph: FDocumentParagraph, options?: DocumentCalloutInsertOptions): FDocumentCallout | null
  insertCallout(options?: DocumentCalloutInsertOptions): FDocumentCallout | null
  insertCallout(paragraphOrOptions: FDocumentParagraph | DocumentCalloutInsertOptions = {}, options: DocumentCalloutInsertOptions = {}): FDocumentCallout | null { return insertDocumentCallout(this, paragraphOrOptions, options) }
  getCodes(segmentId = ''): FDocumentCode[] { return documentStructuredBlocks(this, 'code', segmentId).map(block => new FDocumentCode(this, block.id, segmentId)) }
  getCode(blockId: string, segmentId = ''): FDocumentCode | null { return this.findCodes({ blockId }, segmentId)[0] ?? null }
  getCodeAt(offset: number, segmentId = ''): FDocumentCode | null {
    const block = documentStructuredBlockAt(this, 'code', offset, segmentId); return block ? new FDocumentCode(this, block.id, segmentId) : null
  }
  findCodes(query: string | DocumentStructuredFindQuery, segmentId = ''): FDocumentCode[] { return findDocumentStructuredBlocks(this, 'code', query, segmentId).map(block => new FDocumentCode(this, block.id, segmentId)) }
  findCodeByText(text: string, segmentId = ''): FDocumentCode | null { return this.findCodes(text, segmentId)[0] ?? null }
  insertCode(paragraph: FDocumentParagraph, options?: DocumentCodeInsertOptions): FDocumentCode | null
  insertCode(options?: DocumentCodeInsertOptions): FDocumentCode | null
  insertCode(paragraphOrOptions: FDocumentParagraph | DocumentCodeInsertOptions = {}, options: DocumentCodeInsertOptions = {}): FDocumentCode | null { return insertDocumentCode(this, paragraphOrOptions, options) }
  getColumnGroups(segmentId = ''): FDocumentColumnGroup[] { return documentStructuredBlocks(this, 'columns', segmentId).map(block => new FDocumentColumnGroup(this, block.id, segmentId)) }
  getColumnGroup(columnGroupId: string, segmentId = ''): FDocumentColumnGroup | null { return this.findColumnGroups({ columnGroupId }, segmentId)[0] ?? null }
  getColumnGroupAt(offset: number, segmentId = ''): FDocumentColumnGroup | null {
    const block = documentStructuredBlockAt(this, 'columns', offset, segmentId); return block ? new FDocumentColumnGroup(this, block.id, segmentId) : null
  }
  findColumnGroups(query: string | DocumentColumnFindQuery, segmentId = ''): FDocumentColumnGroup[] {
    const filter: DocumentColumnFindQuery = typeof query === 'string' ? { text: query } : query
    if (!filter || typeof filter !== 'object' || Array.isArray(filter)
      || [filter.columnGroupId, filter.text].some(value => value !== undefined && typeof value !== 'string')) throw new TypeError('多栏组查询参数无效。')
    return findDocumentStructuredBlocks(this, 'columns', { blockId: filter.columnGroupId, text: filter.text }, segmentId).map(block => new FDocumentColumnGroup(this, block.id, segmentId))
  }
  findColumnGroupByText(text: string, segmentId = ''): FDocumentColumnGroup | null { return this.findColumnGroups(text, segmentId)[0] ?? null }
  moveBlock(blockId: string, targetBlockId: string, position: 'before' | 'after', segmentId = ''): boolean {
    const host = this.getSegmentHost(segmentId)
    return this.executeCommand({ id: 'doc.command.move-block', blockId, targetBlockId, position, ...(host ? { host } : {}) },
      documentStructuredSelection(this, undefined, segmentId)).changed
  }
  normalizeColumnGroups(segmentId = ''): boolean {
    const host = this.getSegmentHost(segmentId)
    return this.executeCommand({ id: 'doc.command.normalize-column-groups', ...(host ? { host } : {}) },
      documentStructuredSelection(this, undefined, segmentId)).changed
  }
  insertColumnGroupFromMenu(columnCount: number, options: DocumentColumnMenuInsertOptions = {}): FDocumentColumnGroup | null {
    return insertDocumentColumnGroupFromMenu(this, columnCount, options)
  }
  insertColumnGroup(columnCount: number, options: DocumentColumnInsertOptions = {}): FDocumentColumnGroup | null { return insertDocumentColumnGroup(this, columnCount, options) }
  getTables(segmentId = ''): FDocumentTable[] { return getDocumentTables(this, segmentId) }
  getTable(tableId: string, segmentId = ''): FDocumentTable | null {
    return findDocumentTables(this, { tableId }, segmentId)[0] ?? null
  }
  /** index is the table ordinal in recursive body order, not a text offset. */
  getTableAt(index: number, segmentId = ''): FDocumentTable | null {
    return Number.isSafeInteger(index) && index >= 0 ? getDocumentTables(this, segmentId)[index] ?? null : null
  }
  getTableAtSelection(): FDocumentTable | null { return getDocumentTableAtSelection(this) }
  findTableByText(text: string, segmentId = ''): FDocumentTable | null { return findDocumentTables(this, text, segmentId)[0] ?? null }
  findTables(query: string | DocumentTableFindQuery, segmentId = ''): FDocumentTable[] { return findDocumentTables(this, query, segmentId) }
  insertTable(rows: number, columns: number, options: DocumentTableInsertOptions = {}): FDocumentTable | null {
    return insertDocumentTable(this, rows, columns, options)
  }
  insertTableFromData(data: string[][], options: Omit<DocumentTableInsertOptions, 'values'> = {}): FDocumentTable | null {
    assertDocumentTableRequestData(options)
    return insertDocumentTable(this, undefined, undefined, { ...options, values: data })
  }
  executeCommand(command: DocumentCommand, selection: DocumentSelection, sourceCommandId?: 'doc.command.insert-special-character'): DocumentEditorCommandResult {
    return this.api.executeDocumentEditorCommand(this.id, command, selection, sourceCommandId)
  }
  executeClipboardCommand(command: DocumentClipboardCommand, selection: DocumentSelection) {
    return this.api.executeDocumentClipboardCommand(this.id, command, selection)
  }
  changePasteMode(receipt: string, command: DocumentClipboardCommand): DocumentEditorCommandResult {
    return this.api.changeDocumentPasteMode(this.id, receipt, command)
  }
  getBookmarks(options: DocumentBookmarkReadOptions = {}): DocumentBookmark[] { return getDocumentBookmarks(this, options) }
  getBookmark(idOrName: string): DocumentBookmark | null { return getDocumentBookmark(this, idOrName) }
  addBookmark(name: string, options: DocumentBookmarkCreateOptions = {}): DocumentBookmark | null { return addDocumentBookmark(this, name, options) }
  updateBookmark(idOrName: string, options: DocumentBookmarkUpdateOptions): boolean { return updateDocumentBookmark(this, idOrName, options) }
  removeBookmark(idOrName: string): boolean { return removeDocumentBookmark(this, idOrName) }
  goToBookmark(idOrName: string, select = false): boolean { return goToDocumentBookmark(this, idOrName, select) }
  bindHyperlinkEditor(editor: DocumentHyperlinkEditor): Disposable { return bindDocumentHyperlinkEditor(this.api, this.id, editor) }
  executeNoteCommand(request: DocumentNoteMutationRequest): DocumentNoteCommandResult { return this.api.executeDocumentNoteCommand(this.id, request) }
  insertFootnote(offset: number, content?: DocumentNoteContentInput): string | null { return this.insertNote('footnote', offset, content) }
  insertEndnote(offset: number, content?: DocumentNoteContentInput): string | null { return this.insertNote('endnote', offset, content) }
  getFootnotes(): DocumentNoteInfo[] { return this.getNotes('footnote') }
  getEndnotes(): DocumentNoteInfo[] { return this.getNotes('endnote') }
  deleteFootnote(noteId: string): boolean { return this.tryNoteMutation({ type: 'delete', kind: 'footnote', noteId })?.changed ?? false }
  deleteEndnote(noteId: string): boolean { return this.tryNoteMutation({ type: 'delete', kind: 'endnote', noteId })?.changed ?? false }
  getFootnoteSettings(sectionId?: string): PublicDocumentFootnoteSettings | undefined { return this.readNoteSettings('footnote', sectionId) as PublicDocumentFootnoteSettings | undefined }
  getEndnoteSettings(sectionId?: string): PublicDocumentEndnoteSettings | undefined { return this.readNoteSettings('endnote', sectionId) as PublicDocumentEndnoteSettings | undefined }
  setFootnoteSettings(settings: DocumentFootnoteSettings | PublicDocumentFootnoteSettings | null, sectionId?: string): boolean {
    return this.setNoteSettings('footnote', settings, sectionId)
  }
  setEndnoteSettings(settings: DocumentEndnoteSettings | PublicDocumentEndnoteSettings | null, sectionId?: string, suppressEndnotes?: boolean): boolean {
    return this.setNoteSettings('endnote', settings, sectionId, suppressEndnotes)
  }
  /** Pending input overrides; clearing color/highlight preserves an own undefined property. */
  getInputMarks(selection?: DocumentSelection, story?: DocumentStoryRange, host?: DocumentAuxiliaryBlockHost): RunPatch { return this.api.getDocumentInputMarks(this.id, selection, story, host) }
  getModelRevision(): number { return this.api.getDocumentRevision(this.id) }
  getHistoryGeneration(): number { return this.api.editor.history.captureSavepoint(this.id).generation }
  private spellingRequest(host?: DocumentAuxiliaryBlockHost): DocumentSpellingCommandRequest {
    return { unitId: this.id, host, expectedRevision: this.getModelRevision(), expectedHistoryGeneration: this.getHistoryGeneration(), expectedUserId: this.getCurrentUserId() }
  }
  watchSpelling(listener: (state: DocumentSpellingState) => void): () => void { return watchDocumentSpelling(this.api, this.id, listener) }
  suspendSpelling(): void { if (!this.isDisposed) suspendDocumentSpelling(this.api, this.id) }
  bindSpellingPanel(open: (point?: DocumentSelection['focus'], host?: DocumentAuxiliaryBlockHost) => boolean): () => void {
    return bindDocumentSpellingPanel(this.api, this.id, open)
  }
  openSpelling(point?: DocumentSelection['focus'], host?: DocumentAuxiliaryBlockHost): boolean {
    return this.api.executeCommandSync(DOCUMENT_SPELLING_COMMANDS.open, { ...this.spellingRequest(host), point })
  }
  async checkSpelling(host?: DocumentAuxiliaryBlockHost, options: { refresh?: boolean; debounce?: boolean; scope?: DocumentSpellingScope } = {}): Promise<DocumentSpellingState> {
    const request = { ...this.spellingRequest(host), ...options }
    return await this.api.executeCommand<typeof request, DocumentSpellingState | false>(DOCUMENT_SPELLING_COMMANDS.scan, request) || EMPTY_DOCUMENT_SPELLING_STATE
  }
  async configureSpelling(options: Partial<DocumentSpellingOptions>, host?: DocumentAuxiliaryBlockHost, scope?: DocumentSpellingScope): Promise<DocumentSpellingState> {
    const request = { ...this.spellingRequest(host), options, scope }
    return await this.api.executeCommand<typeof request, DocumentSpellingState | false>(DOCUMENT_SPELLING_COMMANDS.configure, request) || EMPTY_DOCUMENT_SPELLING_STATE
  }
  async spellingSuggestions(issueId: string, host?: DocumentAuxiliaryBlockHost): Promise<string[]> {
    const request = { ...this.spellingRequest(host), issueId }
    return await this.api.executeCommand<typeof request, string[] | false>(DOCUMENT_SPELLING_COMMANDS.suggest, request) || []
  }
  ignoreSpelling(issueId: string, all = false, host?: DocumentAuxiliaryBlockHost): boolean {
    return this.api.executeCommandSync(DOCUMENT_SPELLING_COMMANDS.ignore, { ...this.spellingRequest(host), issueId, all })
  }
  getSpellingPersonalDictionary(): DocumentSpellingPersonalDictionaryView {
    const request = this.spellingRequest()
    return this.api.executeCommandSync<typeof request, DocumentSpellingPersonalDictionaryView | false>(DOCUMENT_SPELLING_COMMANDS.getDictionary, request)
      || EMPTY_DOCUMENT_SPELLING_PERSONAL_DICTIONARY
  }
  addSpellingIssueToDictionary(issueId: string, host?: DocumentAuxiliaryBlockHost): boolean {
    return this.api.executeCommandSync(DOCUMENT_SPELLING_COMMANDS.addDictionaryWord, { ...this.spellingRequest(host), issueId })
  }
  addSpellingDictionaryWord(entry: DocumentSpellingPersonalEntry): boolean {
    return this.api.executeCommandSync(DOCUMENT_SPELLING_COMMANDS.addDictionaryWord, { ...this.spellingRequest(), entry })
  }
  removeSpellingDictionaryWord(entry: DocumentSpellingPersonalEntry): boolean {
    return this.api.executeCommandSync(DOCUMENT_SPELLING_COMMANDS.removeDictionaryWord, { ...this.spellingRequest(), entry })
  }
  importSpellingDictionary(text: string, language?: string): number {
    const request = { ...this.spellingRequest(), text, language }
    return this.api.executeCommandSync<typeof request, number | false>(DOCUMENT_SPELLING_COMMANDS.importDictionary, request) || 0
  }
  canReplaceSpelling(issue: DocumentSpellingIssue): boolean {
    try { return canReplaceDocumentSpellingIssue(this.api, captureDocumentSpellingContext(this.api, this.spellingRequest(issue.host)), issue) } catch { return false }
  }
  replaceSpelling(issueId: string, replacement: string, host?: DocumentAuxiliaryBlockHost): DocumentEditorCommandResult | false {
    return this.api.executeCommandSync(DOCUMENT_SPELLING_COMMANDS.replace, { ...this.spellingRequest(host), issueId, replacement })
  }
  setProofingLanguage(selection: DocumentSelection, proofing: DocumentProofingLanguage, host?: DocumentAuxiliaryBlockHost): DocumentEditorCommandResult {
    return this.executeCommand({ id: 'doc.command.set-proofing-language', proofing, ...(host ? { host } : {}) }, selection)
  }
  /** Local multi-content search uses stable block/cell coordinates and detached results. */
  findMatches(query: string, options: Omit<DocumentContentSearchOptions, 'permissionContext'> = {}): DocumentContentSearchMatch[] {
    return cloneModel(findDocumentContentMatches(this.model(), query, { locale: this.regionalSettings.locale.value.replaceAll('_', '-'),
      ...options, permissionContext: { documentId: this.id, userId: this.getCurrentUserId() } }))
  }
  /** Search options use the fixed public query contract. All successful hits are
   * committed together; non-editable matches contribute to the failure count. */
  replaceMatches(query: string | DocumentSearchQuery, replacement: string,
    options: Omit<DocumentSearchReplaceRequest, 'unitId' | 'query' | 'replaceString'> = {}): DocumentSearchReplaceResult {
    const request: DocumentSearchReplaceRequest = { expectedRevision: this.getModelRevision(), expectedHistoryGeneration: this.getHistoryGeneration(),
      inputGeneration: this.getInputState()?.generation, locale: this.regionalSettings.locale.value.replaceAll('_', '-'), ...options,
      unitId: this.id, query: typeof query === 'string' ? { findString: query } : query, replaceString: replacement }
    const result = this.api.executeCommandSync<DocumentSearchReplaceRequest, DocumentSearchReplaceResult>(DOCUMENT_SEARCH_REPLACE_COMMAND, request)
    const state = this.getInputState()
    return { ...result, selectionCurrent: result.selectionCurrent && result.modelRevision === this.getModelRevision()
      && result.inputGeneration === state?.generation && (!result.selection || state?.valid === true && state.location.kind === 'body'
        && sameDocumentBlockHost(state.location.host, result.host) && JSON.stringify(state.location.selection) === JSON.stringify(result.selection)) }
  }
  /** Async drawing preparation is bound to the same content and input owner. */
  captureDrawingOwner(): { assertCurrent(): void } {
    const api = this.api, id = this.id, source = api.getDocumentModel(id)
    if (api.isDisposed || !source) throw new Error('文档已关闭。')
    const revision = api.getDocumentRevision(id), history = api.editor.history.units[id], point = api.editor.history.captureSavepoint(id)
    const user = api.currentUserId, active = api.activeDocumentId, kind = api.editor.state.activeKind
    const generation = api.getDocumentInputState(id)?.generation
    return { assertCurrent() {
      const latest = api.editor.history.captureSavepoint(id)
      if (api.isDisposed || api.getDocumentModel(id) !== source || api.getDocumentRevision(id) !== revision
        || api.editor.history.units[id] !== history || latest.generation !== point.generation || latest.revision !== point.revision
        || api.currentUserId !== user || api.activeDocumentId !== active || api.editor.state.activeKind !== kind
        || api.getDocumentInputState(id)?.generation !== generation) throw new Error('准备绘图期间文档内容、输入目标或历史已改变，请重新操作。')
    } }
  }
  getFieldCacheAdapter() { return this.api.getDocumentFieldCacheAdapter(this.id) }
  clearNoteFocus(): boolean { return this.api.clearDocumentNoteFocus(this.id) }
  setNoteTableFocus(focus: DocumentNoteTableFocus): boolean { return this.api.setDocumentNoteTableFocus(this.id, focus) }
  setNoteObjectFocus(focus: DocumentNoteObjectFocus): boolean { return this.api.setDocumentNoteObjectFocus(this.id, focus) }
  executeNoteTableCommand(command: DocumentNoteTableCommand): boolean { return this.api.executeDocumentNoteTableCommand(this.id, command) }
  executeNoteImageCommand(command: DocumentImageObjectCommand): boolean { return this.api.executeDocumentNoteImageCommand(this.id, command) }
  getInputState() { return this.api.getDocumentInputState(this.id) }
  onInputStateChanged(listener: (event: ApiEventMap['DocumentInputStateChanged']) => void): Disposable {
    return this.api.events.addEvent('DocumentInputStateChanged', event => { if (event.unitId === this.id) listener(event) })
  }
  setInputSelection(selection: DocumentSelection, story?: DocumentStoryRange, host?: DocumentAuxiliaryBlockHost, stored = false): boolean {
    return this.api.setDocumentInputSelection(this.id, selection, story, host, stored)
  }
  clearInputMarks(): boolean { return this.api.clearDocumentInputMarks(this.id) }
  advanceInputMarks(selection: DocumentSelection, story?: DocumentStoryRange, host?: DocumentAuxiliaryBlockHost): boolean { return this.api.advanceDocumentInputMarks(this.id, selection, story, host) }
  clearFormatting(selection: DocumentSelection, story?: DocumentStoryRange): DocumentEditorCommandResult {
    return this.executeCommand({ id: 'doc.command.clear-formatting', ...(story ? { story } : {}) }, selection)
  }
  /** Step each selected run, the enclosing word, or pending input through the Office size ladder. */
  changeFontSize(direction: DocumentFontSizeDirection, selection: DocumentSelection,
    target: { story?: DocumentStoryRange; host?: DocumentAuxiliaryBlockHost } = {}): DocumentEditorCommandResult {
    return this.executeCommand({ id: 'doc.command.change-font-size', direction,
      ...(target.story ? { story: target.story } : {}), ...(target.host ? { host: target.host } : {}) }, selection)
  }
  toggleParagraphSpacing(position: DocumentParagraphSpacingPosition, selection: DocumentSelection, host?: DocumentAuxiliaryBlockHost): DocumentEditorCommandResult {
    return this.executeCommand({ id: 'doc.command.toggle-paragraph-spacing', position, ...(host ? { host } : {}) }, selection)
  }
  refreshFields(options: Partial<Omit<DocumentStoryFieldRefreshRequest, 'stories' | 'bodySelection'>> & { selection?: DocumentSelection } = {}): DocumentEditorCommandResult {
    const state = this.getInputState(), target = textTargets(this.model())[0]
    const selection = options.selection ?? (state?.location.kind === 'body' ? state.location.selection : undefined)
      ?? (target ? { anchor: { ...target, offset: 0 }, focus: { ...target, offset: 0 } } : undefined)
    if (!selection) throw new Error('文档没有可定位的字段更新范围。')
    return this.executeCommand({ id: 'doc.command.refresh-header-footer-fields',
      locale: options.locale ?? this.regionalSettings.locale.value.replaceAll('_', '-'), timestamp: options.timestamp ?? Date.now(),
      ...(options.onOpen === undefined ? {} : { onOpen: options.onOpen }) }, selection)
  }
  updateSelectedFields(selection: DocumentSelection, options: Partial<DocumentStoryFieldRefreshRequest> = {}): DocumentEditorCommandResult {
    return this.executeCommand({ id: 'doc.command.update-selected-fields',
      locale: options.locale ?? this.regionalSettings.locale.value.replaceAll('_', '-'), timestamp: options.timestamp ?? Date.now(),
      ...(options.stories === undefined ? {} : { stories: options.stories }),
      ...(options.bodySelection === undefined ? {} : { bodySelection: options.bodySelection }),
      ...(options.onOpen === undefined ? {} : { onOpen: options.onOpen }) }, selection)
  }
  getPermissionRules(): DocumentModel['permissionRules'] { return cloneModel(this.model().permissionRules ?? []) }
  getPermission(): FDocumentPermission { return new FDocumentPermission(this.api, this.id) }
  getParagraphPermission(paragraphId: string, segmentId = ''): FDocumentObjectPermission {
    return new FDocumentObjectPermission(this.api, this.id, getDocumentParagraphPermissionObjectId(segmentId, paragraphId))
  }
  getSectionPermission(sectionId: string, segmentId = ''): FDocumentObjectPermission {
    return new FDocumentObjectPermission(this.api, this.id, getDocumentSectionPermissionObjectId(segmentId, sectionId))
  }
  getEntityPermission(segmentId: string, entityType: string, entityId: string): FDocumentObjectPermission {
    return new FDocumentObjectPermission(this.api, this.id, getDocumentEntityPermissionObjectId(segmentId, entityType, entityId))
  }
  setPermissionRules(rules: NonNullable<DocumentModel['permissionRules']>): this {
    this.api.executeCommandSync('doc.command.set-document-permission-rules', { unitId: this.id, rules })
    return this
  }
  /** Local source API. Returned resources are detached from the live document. */
  getCustomXmlParts(): DocumentCustomXmlPart[] {
    const model = this.model()
    assertDocumentPermission(model.permissionRules ?? [], { documentId: this.id, userId: this.getCurrentUserId() }, 'view')
    return normalizeDocumentCustomXmlParts(model.customXmlParts)
  }
  /** Replace sources and refresh mapped controls in one guarded content-history transaction. */
  setCustomXmlParts(parts: readonly DocumentCustomXmlPart[], options: DocumentCustomXmlPartsWriteOptions = {}): this {
    this.api.executeCommandSync(SET_DOCUMENT_CUSTOM_XML_PARTS_COMMAND, {
      expectedRevision: this.getModelRevision(), expectedHistoryGeneration: this.getHistoryGeneration(), ...options, unitId: this.id, parts,
    })
    return this
  }
  getContentControls(): FDocumentContentControl[] {
    return getDocumentContentControls(this.model()).map((control) => new FDocumentContentControl(this, control.id))
  }
  validateForms(): import('../features/document/services/document-form-validation').DocumentFormValidationResult {
    return this.api.executeCommandSync('doc.operation.validate-form', { unitId: this.id, expectedRevision: this.getModelRevision() })
  }
  completeForms(): import('../features/document/services/document-form-validation').DocumentFormCompletionResult {
    return this.api.executeCommandSync('doc.command.complete-form', { unitId: this.id, expectedRevision: this.getModelRevision() })
  }
  getAutoCorrectSettings(): import('../features/document/model/document-auto-correct').DocumentAutoCorrectSettings {
    return this.api.executeCommandSync('doc.operation.get-auto-correct-settings', { unitId: this.id, expectedRevision: this.getModelRevision() })
  }
  setAutoCorrectSettings(settings: import('../features/document/model/document-auto-correct').DocumentAutoCorrectSettings,
    expectedRevision = this.getModelRevision()): boolean {
    return this.api.executeCommandSync('doc.command.set-auto-correct-settings', { unitId: this.id, expectedRevision, settings })
  }
  /** Edit a document thread without requesting permission to edit its anchor text. */
  editThreadComment(edit: import('../features/document/comments/document-comment-edit').DocumentCommentEdit,
    expectedRevision = this.getModelRevision()): import('./document-comment-commands').DocumentCommentCommandResult {
    return this.api.executeCommandSync('doc.command.edit-thread-comment', { unitId: this.id, expectedRevision, edit })
  }
  getReviewState(): import('../features/document/services/document-review').DocumentReviewState {
    return this.api.executeCommandSync('doc.operation.review-state', { unitId: this.id, expectedRevision: this.getModelRevision() })
  }
  setRevisionTracking(enabled: boolean, expectedRevision = this.getModelRevision()): boolean {
    return this.api.executeCommandSync('doc.command.set-revision-tracking', { unitId: this.id, expectedRevision,
      expectedHistoryGeneration: this.getHistoryGeneration(), enabled })
  }
  /** Restrict edits to tracked changes, or remove that native Word restriction. */
  async setReviewProtection(enforced: boolean, password = '', options: import('../features/document/services/document-review-password').DocumentReviewProtectionRuntime = {}): Promise<boolean> {
    if (typeof enforced !== 'boolean') throw new TypeError('文档保护开关必须为布尔值。')
    const input = { unitId: this.id, expectedRevision: this.getModelRevision(), expectedHistoryGeneration: this.getHistoryGeneration(),
      expectedUserId: this.getCurrentUserId() }
    const { DOCUMENT_REVIEW_PROTECTION_COMMANDS, withDocumentReviewPassword } = await import('./document-review-protection-commands')
    return this.api.executeCommand<typeof input, boolean>(enforced ? DOCUMENT_REVIEW_PROTECTION_COMMANDS.protect : DOCUMENT_REVIEW_PROTECTION_COMMANDS.unprotect,
      withDocumentReviewPassword(input, password, options))
  }
  /** Set the native DOCX editing mode. Pass null to stop protection. */
  async setDocumentProtection(mode: import('../features/document/model/document-review-protection').DocumentProtectionMode | null,
    password = '', options: import('../features/document/services/document-review-password').DocumentReviewProtectionRuntime = {}): Promise<boolean> {
    const input = { unitId: this.id, expectedRevision: this.getModelRevision(), expectedHistoryGeneration: this.getHistoryGeneration(),
      expectedUserId: this.getCurrentUserId(), ...(mode === null ? {} : { mode }) }
    const { DOCUMENT_REVIEW_PROTECTION_COMMANDS, withDocumentReviewPassword } = await import('./document-review-protection-commands')
    return this.api.executeCommand<typeof input, boolean>(mode === null ? DOCUMENT_REVIEW_PROTECTION_COMMANDS.unprotectEditing
      : DOCUMENT_REVIEW_PROTECTION_COMMANDS.protectEditing, withDocumentReviewPassword(input, password, options))
  }
  getRevisionTrackingOverride(): boolean | undefined { return documentRevisionTrackingOverride(this.api, this.id) }
  setLocalRevisionTracking(enabled: boolean | null, expectedRevision = this.getModelRevision()): boolean {
    return this.api.executeCommandSync('doc.operation.set-local-revision-tracking', { unitId: this.id, expectedRevision,
      expectedHistoryGeneration: this.getHistoryGeneration(), enabled })
  }
  resolveRevisions(decision: import('../features/document/services/document-review').DocumentRevisionDecision,
    scope: import('../features/document/services/document-review').DocumentRevisionScope,
    expectedRevision = this.getModelRevision()): import('../features/document/services/document-review').DocumentRevisionDecisionResult {
    return this.api.executeCommandSync('doc.command.resolve-revisions', { unitId: this.id, expectedRevision,
      expectedHistoryGeneration: this.getHistoryGeneration(), decision, scope })
  }
  previewRevisions(mode: import('../features/document/services/document-review').DocumentRevisionPreviewMode): DocumentModel {
    return this.api.executeCommandSync('doc.operation.preview-revisions', { unitId: this.id, expectedRevision: this.getModelRevision(), mode })
  }
  hasDocumentComparisonStorage(): boolean { return hasDocumentComparisonStorageProvider(this.api) }
  compareDocument(source: DocumentComparisonSource, options: DocumentComparisonFileOptions = {}): Promise<DocumentComparisonResult | false> {
    return this.applyDocumentComparison('compare', source, options)
  }
  combineDocument(source: DocumentComparisonSource, options: DocumentComparisonFileOptions = {}): Promise<DocumentComparisonResult | false> {
    return this.applyDocumentComparison('combine', source, options)
  }
  private async applyDocumentComparison(mode: DocumentComparisonMode, source: DocumentComparisonSource,
    options: DocumentComparisonFileOptions): Promise<DocumentComparisonResult | false> {
    const { granularity, reviewer, acceptExistingChanges, expectedRevision = this.getModelRevision(), signal, onProgress } = options
    const input = { unitId: this.id, expectedRevision, expectedHistoryGeneration: this.getHistoryGeneration(), expectedUserId: this.getCurrentUserId(),
      granularity, reviewer, acceptExistingChanges }
    return this.api.executeCommand<typeof input, DocumentComparisonResult | false>(DOCUMENT_COMPARISON_COMMANDS[mode],
      withDocumentComparisonSource(input, source, { signal, onProgress }))
  }
  getMailMergeData(): import('../features/document/services/document-mail-merge-data').DocumentMailMergeData | undefined {
    return this.api.executeCommandSync('doc.operation.get-mail-merge-data', { unitId: this.id, expectedRevision: this.getModelRevision() })
  }
  getMailMergeConnection(): import('../features/document/model/document-mail-merge-connection').DocumentMailMergeConnection | undefined {
    return this.api.executeCommandSync('doc.operation.get-mail-merge-connection', { unitId: this.id, expectedRevision: this.getModelRevision() })
  }
  importMailMergeConnection(options: import('../features/document/services/document-mail-merge-import').DocumentMailMergeImportOptions = {}): Promise<import('../features/document/services/document-mail-merge-data').DocumentMailMergeData> {
    return this.api.executeCommand('doc.operation.import-mail-merge-connection', { ...options, unitId: this.id, expectedRevision: this.getModelRevision(),
      expectedHistoryGeneration: this.getHistoryGeneration(), locale: options.locale ?? this.regionalSettings.locale.value.replaceAll('_', '-') })
  }
  setMailMergeData(data: import('../features/document/services/document-mail-merge-data').DocumentMailMergeData | undefined): boolean {
    return this.api.executeCommandSync('doc.command.set-mail-merge-data', { unitId: this.id, expectedRevision: this.getModelRevision(), data })
  }
  insertMailMergeField(name: string, selection: DocumentSelection, host?: DocumentAuxiliaryBlockHost): { id: string; selection: DocumentSelection } {
    return this.api.executeCommandSync('doc.command.insert-mail-merge-field', { unitId: this.id, expectedRevision: this.getModelRevision(), name, selection, host })
  }
  previewMailMerge(recordIndex: number): import('../features/document/services/document-mail-merge').DocumentMailMergeOutput {
    return this.api.executeCommandSync('doc.operation.preview-mail-merge', { unitId: this.id, expectedRevision: this.getModelRevision(), recordIndex,
      locale: this.regionalSettings.locale.value.replaceAll('_', '-') })
  }
  createMailMergeDocument(recordIndex: number): FDocument {
    const id = this.api.executeCommandSync<unknown, string>('doc.command.create-mail-merge-document', { unitId: this.id,
      expectedRevision: this.getModelRevision(), recordIndex, locale: this.regionalSettings.locale.value.replaceAll('_', '-') })
    return new FDocument(this.api, id)
  }
  generateMailMerge(options: import('../features/document/services/document-mail-merge').DocumentMailMergeGenerateOptions = {}): Promise<import('../features/document/services/document-mail-merge').DocumentMailMergeOutput[]> {
    return this.api.executeCommand('doc.operation.generate-mail-merge', { ...options, unitId: this.id, expectedRevision: this.getModelRevision(),
      expectedHistoryGeneration: this.getHistoryGeneration(), locale: options.locale ?? this.regionalSettings.locale.value.replaceAll('_', '-') })
  }
  importMailMergeData(source: Blob | string, options: import('../features/document/services/document-mail-merge-import').DocumentMailMergeImportOptions = {}): Promise<import('../features/document/services/document-mail-merge-data').DocumentMailMergeData> {
    return this.api.executeCommand('doc.operation.import-mail-merge-data', { ...options, unitId: this.id, expectedRevision: this.getModelRevision(),
      expectedHistoryGeneration: this.getHistoryGeneration(), source, locale: options.locale ?? this.regionalSettings.locale.value.replaceAll('_', '-') })
  }
  getContentControl(id: string): FDocumentContentControl | null {
    return getDocumentContentControl(this.model(), id) ? new FDocumentContentControl(this, id) : null
  }
  addContentControl(info: DocumentContentControlCreateInfo): FDocumentContentControl {
    const id = info.id ?? randomId('content-control')
    this.api.executeCommandSync('doc.command.add-content-control', { unitId: this.id, control: { ...info, id } })
    return new FDocumentContentControl(this, id)
  }
  replaceRange(startOffset: number, endOffset: number, text: string, segmentId = ''): boolean {
    return replacePublicDocumentText(this, startOffset, endOffset, text, segmentId)
  }
  mutate(label: string, commandId: string, update: (model: DocumentModel) => void): boolean {
    return this.api.mutateDocument(this.id, commandId, label, update)
  }
  getSegmentModel(segmentId = ''): DocumentModel {
    if (!segmentId) {
      const model = this.model()
      assertDocumentPermission(model.permissionRules ?? [], { documentId: this.id, userId: this.getCurrentUserId() }, 'view')
      return model
    }
    const model = this.model(), host = this.getSegmentHost(segmentId)!, scoped = documentModelForBlockHost(model, host)
    const targets = textTargets(scoped), first = targets[0], last = targets.at(-1)
    assertDocumentPermission(model.permissionRules ?? [], { documentId: this.id, userId: this.getCurrentUserId() }, 'view', host.kind === 'note'
      ? documentNotePermissionTargets(model, host.noteKind, host.noteId)
      : [{ scope: 'entity', id: documentBlockHostId(host) }, ...(first && last ? permissionTargetsForSelection(scoped,
        { anchor: { ...first, offset: 0 }, focus: { ...last, offset: 0 } }) : [])])
    return scoped
  }
  getSegmentHost(segmentId = ''): DocumentAuxiliaryBlockHost | undefined { return resolveDocumentSegmentHost(this.model(), segmentId) }
  mutateSegment(label: string, commandId: string, update: (model: DocumentModel) => void, segmentId = ''): boolean {
    if (!segmentId) return this.mutate(label, commandId, update)
    const host = this.getSegmentHost(segmentId)!
    return this.mutate(label, commandId, model => {
      const scoped = documentModelForBlockHost(model, host, true)
      update(scoped); applyDocumentBlockHostModel(model, host, scoped)
    })
  }
  executeContentControlCommand<P extends Record<string, unknown>>(commandId: string, params: P): boolean {
    return this.api.executeCommandSync(commandId, { ...params, unitId: this.id })
  }

  private insertNote(kind: DocumentNoteKind, offset: number, input?: DocumentNoteContentInput): string | null {
    let selection: DocumentSelection | undefined, options: ReturnType<typeof documentNoteInputFromPublic>
    try {
      selection = documentSelectionAtPublicBodyRange(this.model(), offset, offset)
      options = documentNoteInputFromPublic(this.model(), input, { kind })
    } catch (error) { if (error instanceof TypeError || error instanceof RangeError) return null; throw error }
    if (!selection) return null
    const result = this.tryNoteMutation({ type: 'insert', kind, selection, ...(options === undefined ? {} : { options }) })
    return result?.changed ? result.noteId ?? null : null
  }
  private tryNoteMutation(request: DocumentNoteMutationRequest): DocumentNoteCommandResult | undefined {
    try { return this.executeNoteCommand(request) }
    catch (error) { if (error instanceof DocumentNoteCommandRejectedError) return undefined; throw error }
  }
  private getNotes(kind: DocumentNoteKind): DocumentNoteInfo[] {
    const model = this.model(), permission = { documentId: this.id, userId: this.getCurrentUserId() }
    assertDocumentPermission(model.permissionRules ?? [], permission, 'view')
    return getDocumentNotesInReferenceOrder(model, kind).map(note => {
      assertDocumentPermission(model.permissionRules ?? [], permission, 'view', documentNotePermissionTargets(model, kind, note.id))
      return documentNoteToPublic(model, note, kind)
    })
  }
  private setNoteSettings(kind: DocumentNoteKind, input: DocumentNoteSettingsInput | null, sectionId?: string, suppressEndnotes?: boolean): boolean {
    let normalized: ReturnType<typeof documentNoteSettingsFromPublic>
    try { normalized = documentNoteSettingsFromPublic(this.model(), input) }
    catch (error) { if (error instanceof TypeError || error instanceof RangeError) return false; throw error }
    return this.tryNoteMutation({ type: 'settings', kind, ...normalized, ...(sectionId === undefined ? {} : { sectionId }),
      ...(suppressEndnotes === undefined ? {} : { suppressEndnotes }) })?.changed ?? false
  }
  private readNoteSettings(kind: DocumentNoteKind, sectionId?: string): PublicDocumentFootnoteSettings | PublicDocumentEndnoteSettings | undefined {
    const model = this.model()
    assertDocumentPermission(model.permissionRules ?? [], { documentId: this.id, userId: this.getCurrentUserId() }, 'view', sectionId === undefined ? [] : [{ scope: 'section', id: sectionId }])
    const settings = getDocumentNoteSettings(model, kind, sectionId)
    return settings === undefined ? undefined : documentNoteSettingsToPublic(model, settings)
  }

  private model(): DocumentModel {
    const model = this.api.getDocumentModel(this.id)
    if (!model) throw new Error(`Document not found: ${this.id}`)
    return model
  }
}

export class FDocumentContentControl {
  private readonly document: FDocument
  readonly id: string

  constructor(document: FDocument, id: string) {
    this.document = document
    this.id = id
  }
  getId(): string { return this.id }
  getInfo(): DocumentContentControlInfo {
    const control = getDocumentContentControl(this.document.getModel(), this.id)
    if (!control) throw new Error(`Content control not found: ${this.id}`)
    return control
  }
  getType(): DocumentContentControlType { return this.getInfo().type }
  getText(): string { return contentControlText(this.document.getModel(), this.getInfo()) }
  getRange(): { blockId: string; startOffset: number; endOffset: number } { return contentControlRange(this.getInfo()) }
  setValue(value: string): this { this.document.executeContentControlCommand('doc.command.set-content-control-value', { controlId: this.id, value }); return this }
  replacePicture(image: { src: string; alt: string; width: number; height: number }): boolean { return this.document.executeContentControlCommand('doc.command.replace-picture-content-control-image', { controlId: this.id, image }) }
  setSignature(image: { src: string; alt: string; width: number; height: number }): boolean { return this.document.executeContentControlCommand('doc.command.set-signature-form-image', { controlId: this.id, image }) }
  clearSignature(): boolean { return this.document.executeContentControlCommand('doc.command.clear-signature-form', { controlId: this.id }) }
  setChecked(checked: boolean): this { this.document.executeContentControlCommand('doc.command.set-content-control-checked', { controlId: this.id, checked }); return this }
  resetPlaceholder(): boolean { return this.document.executeContentControlCommand('doc.command.reset-content-control-placeholder', { controlId: this.id }) }
  duplicateRepeatingItem(): boolean { return this.document.executeContentControlCommand('doc.command.duplicate-repeating-section-item', { controlId: this.id }) }
  deleteRepeatingItem(): boolean { return this.document.executeContentControlCommand('doc.command.delete-repeating-section-item', { controlId: this.id }) }
  selectItem(value: string): this { this.document.executeContentControlCommand('doc.command.select-content-control-item', { controlId: this.id, value }); return this }
  update(patch: DocumentContentControlPatch): this { this.document.executeContentControlCommand('doc.command.update-content-control', { controlId: this.id, patch }); return this }
  remove(): boolean { return this.document.executeContentControlCommand('doc.command.remove-content-control', { controlId: this.id }) }
}

export class FDocumentTextRange {
  private readonly document: FDocument
  readonly startOffset: number
  readonly endOffset: number
  readonly segmentId: string

  constructor(document: FDocument, startOffset: number, endOffset: number, segmentId = '') {
    this.document = document
    this.startOffset = startOffset
    this.endOffset = endOffset
    this.segmentId = segmentId
  }
  getRange(): { startOffset: number; endOffset: number; segmentId: string } { return { startOffset: this.startOffset, endOffset: this.endOffset, segmentId: this.segmentId } }
  getText(): string {
    const index = this.document.getPublicBodyIndex(this.segmentId)
    assertDocumentPublicRange(index, this.startOffset, this.endOffset)
    return index.data.body.dataStream.slice(this.startOffset, this.endOffset)
  }
  setText(text: string): boolean { return this.document.replaceRange(this.startOffset, this.endOffset, text, this.segmentId) }
  replaceWithLatex(latex: string, options: DocumentLatexCreateOptions = {}): FDocumentLatex | null {
    return insertDocumentLatexAtRange(this.document, this.startOffset, this.endOffset, latex, { ...options, segmentId: this.segmentId })
  }
  getTextStyleRuns(): DocumentTextStyleRun[] {
    const index = this.document.getPublicBodyIndex(this.segmentId), range = documentPublicRangeToFlat(index, this.startOffset, this.endOffset)
    return getDocumentTextStyleRuns(index.model, range.startOffset, range.endOffset).map(run => ({ ...run,
      startOffset: Math.max(this.startOffset, documentPublicOffsetAtFlat(index, run.startOffset)),
      endOffset: Math.min(this.endOffset, documentPublicOffsetAtFlat(index, run.endOffset, 'end')) }))
  }
  getTextStyle(): DocumentTextStyle {
    const index = this.document.getPublicBodyIndex(this.segmentId), range = documentPublicRangeToFlat(index, this.startOffset, this.endOffset)
    return getCommonDocumentTextStyle(index.model, range.startOffset, range.endOffset)
  }
  getExplicitTextStyleRuns(): UniverDocumentTextStyleRun[] {
    return publicDocumentExplicitTextStyleRuns(this.document.getPublicBodyIndex(this.segmentId), this.startOffset, this.endOffset)
  }
  getCommonExplicitTextStyle(): UniverDocumentTextStyle {
    return commonPublicDocumentExplicitTextStyle(this.document.getPublicBodyIndex(this.segmentId), this.startOffset, this.endOffset)
  }
  describe(): UniverDocumentTextRangeDescription {
    return { ...this.getRange(), text: this.getText(), length: this.endOffset - this.startOffset,
      explicitTextStyleRuns: this.getExplicitTextStyleRuns(), commonExplicitTextStyle: this.getCommonExplicitTextStyle() }
  }
  setTextStyle(style: UniverDocumentTextStyle | DocumentTextStylePatch): boolean {
    if (this.startOffset === this.endOffset) return false
    const local = isLocalDocumentTextStyle(style), patch = local ? style : validatePublicDocumentTextStyle(style)
    const index = this.document.getPublicBodyIndex(this.segmentId), range = documentPublicRangeToFlat(index, this.startOffset, this.endOffset)
    return this.document.mutateSegment('Set document text style', 'doc.command.set-text-style', (model) => {
      if (local) setDocumentTextStyle(model, range.startOffset, range.endOffset, patch as DocumentTextStylePatch)
      else setPublicDocumentTextStyle(model, index, this.startOffset, this.endOffset, patch as UniverDocumentTextStyle)
    }, this.segmentId)
  }
}

export class FDocumentParagraph {
  private readonly document: FDocument
  private readonly info: DocumentParagraphInfo
  readonly segmentId: string

  constructor(document: FDocument, info: DocumentParagraphInfo, segmentId = '') {
    this.document = document
    this.info = info
    this.segmentId = segmentId
  }
  getId(): string { return this.info.paragraphId }
  getDocumentId(): string { return this.document.getId() }
  getSegmentId(): string { return this.segmentId }
  getPermission(): FDocumentObjectPermission { return this.document.getParagraphPermission(this.getId(), this.segmentId) }
  getInfo(): DocumentPublicParagraphInfo {
    return currentDocumentParagraph(this.document.getPublicBodyIndex(this.segmentId), this.info.paragraphId)
  }
  getRange(): DocumentParagraphTextRange {
    const { startOffset, endOffset } = this.getInfo()
    return { startOffset, endOffset, segmentId: this.segmentId }
  }
  getText(): string { return this.getInfo().text }
  findText(text: string, options: DocumentParagraphFindOptions = {}): FDocumentTextRange | null {
    const occurrence = documentParagraphOccurrence(options)
    return this.findAllText(text, options)[occurrence] ?? null
  }
  findAllText(text: string, options: Omit<DocumentParagraphFindOptions, 'occurrence'> = {}): FDocumentTextRange[] {
    return findDocumentParagraphTextRanges(this.getInfo(), text, this.segmentId, options)
      .map(range => this.document.getTextRange(range.startOffset, range.endOffset, range.segmentId))
  }
  isListItem(): boolean { return documentParagraphListState(this.document.getPublicBodyIndex(this.segmentId), this.info.paragraphId).isListItem }
  isTask(): boolean { return documentParagraphListState(this.document.getPublicBodyIndex(this.segmentId), this.info.paragraphId).isTask }
  setTaskChecked(checked: boolean): boolean { return setDocumentParagraphTaskChecked(this.document, this.info.paragraphId, checked, this.segmentId) }
  remove(): boolean { return removeDocumentParagraph(this.document, this.info.paragraphId, this.segmentId) }
  getTextRange(): FDocumentTextRange {
    const info = this.getInfo()
    return this.document.getTextRange(info.startOffset, info.endOffset, this.segmentId)
  }
  setText(text: string): boolean { return this.getTextRange().setText(text) }
  appendText(text: string): boolean { return this.document.insertText(this.getInfo().endOffset, text, this.segmentId) }
  appendLatex(latex: string, options: DocumentLatexCreateOptions = {}): FDocumentLatex | null {
    return this.document.insertLatexAtOffset(this.getInfo().endOffset, latex, { ...options, segmentId: this.segmentId })
  }
  getTextStyle(): DocumentTextStyle { return this.getTextRange().getTextStyle() }
  setTextStyle(style: UniverDocumentTextStyle | DocumentTextStylePatch): boolean { return this.getTextRange().setTextStyle(style) }
  getParagraphStyle(): DocumentParagraphStyle {
    const style = getDocumentParagraphStyle(this.document.getSegmentModel(this.segmentId), this.identity())
    if (!style) throw new Error(`Document paragraph with id ${this.info.paragraphId} not found`)
    return style
  }
  setParagraphStyle(style: DocumentParagraphStylePatch): boolean {
    return this.document.formatParagraph(this.info.paragraphId, style, this.segmentId)
  }
  setStyle(style: UniverDocumentParagraphStyle): boolean {
    return this.document.setParagraphPublicStyle(this.info.paragraphId, style, this.segmentId)
  }

  private identity(): DocumentParagraphIdentity {
    return { paragraphId: this.info.paragraphId }
  }
}

export class FBlob {
  private value: Blob | undefined
  constructor(value?: Blob | Uint8Array | string, contentType = 'text/plain') {
    if (value instanceof Blob) this.value = value
    else if (typeof value === 'string') this.value = new Blob([value], { type: contentType })
    else if (value) this.setBytes(value)
  }
  copyBlob(): FBlob { return new FBlob(this.value) }
  getAs(contentType: string): FBlob { const blob = this.copyBlob(); blob.setContentType(contentType); return blob }
  getDataAsString(charset?: string): Promise<string> {
    if (!this.value) return Promise.resolve('')
    if (!charset) return this.value.text()
    return this.value.arrayBuffer().then((buffer) => new TextDecoder(charset).decode(buffer))
  }
  getBytes(): Promise<Uint8Array> {
    if (!this.value) return Promise.reject(new Error('Blob is undefined or null.'))
    return this.value.arrayBuffer().then((buffer) => new Uint8Array(buffer))
  }
  setBytes(bytes: Uint8Array): this { this.value = new Blob([Uint8Array.from(bytes)]); return this }
  setDataFromString(data: string, contentType = 'text/plain'): this { this.value = new Blob([data], { type: contentType }); return this }
  getContentType(): string | undefined { return this.value?.type }
  setContentType(contentType: string): this { if (this.value) this.value = this.value.slice(0, this.value.size, contentType); return this }
  getBlob(): Blob { if (!this.value) throw new Error('Blob is undefined or null.'); return this.value }
  getSize(): number { return this.value?.size ?? 0 }
}

function normalizeRange(range: FRangeCoordinates): FRangeCoordinates {
  if (!range || typeof range !== 'object' || Array.isArray(range)) throw new TypeError('Range specification is invalid')
  if (range.rangeType !== undefined && ![0, 1, 2, 3].includes(range.rangeType)) throw new TypeError('Range type is invalid')
  const next = { startRow: range.startRow, startColumn: range.startColumn, endRow: range.endRow, endColumn: range.endColumn,
    ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) }
  validateIndex(next.startRow, 'startRow')
  validateIndex(next.startColumn, 'startColumn')
  validateIndex(next.endRow, 'endRow')
  validateIndex(next.endColumn, 'endColumn')
  if (next.endRow < next.startRow || next.endColumn < next.startColumn) throw new RangeError('Range end must not precede its start')
  if (next.endRow >= 1_048_576 || next.endColumn >= 16_384) throw new RangeError('Range exceeds the Office row or column limit')
  return next
}

function fromCellRange(range: CellRange): FRangeCoordinates {
  return { startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol }
}

function normalizePivotSourceInfo(source: PivotTableSourceInfo, workbookId: string): PivotTableSourceInfo {
  if (source.unitId !== workbookId) throw new Error('Pivot source must belong to the target workbook')
  const sheet = source.subUnitId
  if (!sheet || !source.sheetName) throw new TypeError('Pivot source worksheet identity is required')
  const range = source.range
  for (const [name, value] of Object.entries({
    startRow: range.startRow,
    startColumn: range.startColumn,
    endRow: range.endRow,
    endColumn: range.endColumn,
  })) validateIndex(value, `pivot source ${name}`)
  if (range.endRow < range.startRow || range.endColumn < range.startColumn) throw new RangeError('Invalid pivot source range')
  return { ...source, range: { ...range } }
}

function normalizePivotAnchorInfo(anchor: PivotTableAnchorInfo, workbookId: string): PivotTableAnchorInfo {
  if (anchor.unitId !== workbookId) throw new Error('Pivot anchor must belong to the target workbook')
  validateIndex(anchor.row, 'pivot anchor row')
  validateIndex(anchor.col, 'pivot anchor column')
  return { ...anchor }
}

function toCellRange(range: FRangeCoordinates): CellRange {
  const normalized = normalizeToCellRange(range)
  return normalized
}

function rangesIntersect(left: CellRange, right: CellRange): boolean {
  return left.startRow <= right.endRow && left.endRow >= right.startRow
    && left.startCol <= right.endCol && left.endCol >= right.startCol
}

function normalizeToCellRange(range: FRangeCoordinates): CellRange {
  const normalized = normalizeRange(range)
  return { startRow: normalized.startRow, startCol: normalized.startColumn, endRow: normalized.endRow, endCol: normalized.endColumn }
}

function parseA1Range(value: string): FRangeCoordinates {
  return parseSheetA1Range(value)
}

function parseChartA1Range(value: string): ChartSource['range'] {
  const range = parseA1Range(value)
  return { startRow: range.startRow, startCol: range.startColumn, endRow: range.endRow, endCol: range.endColumn }
}

function parseA1Cell(value: string): { row: number; column: number } {
  const match = /^\$?([A-Z]+)\$?(\d+)$/i.exec(value.trim())
  if (!match) throw new TypeError(`Invalid A1 cell: ${value}`)
  let column = 0
  for (const letter of match[1]!.toUpperCase()) column = column * 26 + letter.charCodeAt(0) - 64
  const row = Number(match[2])
  if (row < 1) throw new RangeError(`Invalid A1 row: ${row}`)
  return { row: row - 1, column: column - 1 }
}

function cellAddress(row: number, column: number): string {
  let letters = ''
  for (let value = column + 1; value > 0; value = Math.floor((value - 1) / 26)) letters = String.fromCharCode(65 + ((value - 1) % 26)) + letters
  return `${letters}${row + 1}`
}

function validateIndex(value: number, name: string, allowZero = false): void {
  if (!Number.isSafeInteger(value) || value < (allowZero ? 0 : 0)) throw new RangeError(`${name} must be a non-negative safe integer`)
}

function validateSize(value: number, name: string): void {
  if (!Number.isSafeInteger(value) || value < 1) throw new RangeError(`${name} must be a positive safe integer`)
}

function assertMatrixSize(values: unknown[][], rows: number, columns: number): void {
  if (values.length !== rows || values.some((row) => row.length !== columns)) throw new RangeError(`Expected a ${rows}x${columns} value matrix`)
}

function asRecord(value: unknown): Record<string, unknown> {
  return value && typeof value === 'object' ? value as Record<string, unknown> : {}
}
