import type { PdfSigner } from '../features/pdf/pdf-certificate-signing.ts'
import type { PdfRevocationProvider, PdfTimestampProvider } from '../features/pdf/pdf-signature-verification.ts'
import { isDocumentNoteTableCommand, type DocumentNoteTableCommand } from '../features/document/commands/table-command-types.ts'
import { CLEAR_DOCUMENT_NOTE_FOCUS_OPERATION, captureNoteObjectRequest, editNoteTable, type DocumentNoteTableCommandRequest, editNoteImage, EDIT_DOCUMENT_NOTE_IMAGE_COMMAND, type DocumentNoteImageRequest, type DocumentNoteTableRequest, type DocumentNoteObjectRequest } from './document-note-object.ts'
import { SET_DOCUMENT_NOTE_OBJECT_FOCUS_OPERATION, SET_DOCUMENT_NOTE_TABLE_FOCUS_OPERATION, sameDocumentNoteTableFocus, type DocumentNoteTableFocus, type DocumentNoteObjectFocus } from '../features/document/model/document-input-session.ts'
import { resolveDocumentNoteObjectFocus, resolveDocumentNoteTableFocus } from '../features/document/controllers/document-note-navigation.ts'
import type { DocumentImageObjectCommand } from '../features/document/commands/document-image-commands.ts'
import { pdfCertificatePins } from '../features/pdf/pdf-signature-verification.ts'
import { captureSheetSparklineUiCommandTarget, SHEET_SPARKLINE_OPEN_PANEL, SHEET_SPARKLINE_OPEN_SELECTOR } from './sheet-sparkline-ui-commands.ts'
import { prepareDocumentRevisionActor, registerDocumentRevisionCommands } from './document-revision-commands.ts'
import { captureOfficeHistoryCommandTarget, registerOfficeHistoryCommands } from './office-history-commands.ts'
import { captureSheetActivationTarget, registerSheetActivationCommands } from './sheet-activation-commands.ts'
import { captureSheetSlicerUiCommandTarget, SHEET_SLICER_INSERT_DIALOG } from './sheet-slicer-ui-commands.ts'
import { captureSheetHyperlinkUiCommandTarget } from './sheet-hyperlink-ui-commands.ts'
import { SHEET_PERMISSION_OPEN_PANEL, captureSheetTabUiCommandTarget, clearSheetTabUiHosts, isSheetTabUiCommand, registerSheetTabUiCommands } from './sheet-tab-ui-commands.ts'
import { captureSheetPivotChartUiCommandTarget, clearSheetPivotChartUiHosts, isSheetPivotChartUiCommand,
  registerSheetPivotChartUiCommands } from './sheet-pivot-chart-ui-commands.ts'
import { captureSheetPivotTableUiCommandTarget, clearSheetPivotTableUiHosts, isSheetPivotTableUiCommand,
  registerSheetPivotTableUiCommands } from './sheet-pivot-table-ui-commands.ts'
import { captureDocumentContentControlRibbonCommandTarget, clearDocumentContentControlEditors, registerDocumentContentControlRibbonCommands } from './document-content-control-ribbon-commands.ts'
import { captureDocumentTableUiCommandTarget, clearDocumentTableEditors, isDocumentTableUiCommand,
  registerDocumentTableUiCommands } from './document-table-ui-commands.ts'
import { captureDocumentWorkbenchUiCommandTarget, clearDocumentWorkbenchUiEditors, isDocumentWorkbenchUiCommand,
  registerDocumentWorkbenchUiCommands } from './document-workbench-ui-commands.ts'
import { captureDocumentChartUiCommandTarget, clearDocumentChartUiEditors, isDocumentChartUiCommand,
  registerDocumentChartUiCommands } from './document-chart-ui-commands.ts'
import { OFFICE_HISTORY_COMMANDS } from '../features/history/office-history-ui.ts'
import { disposeDocumentSpelling, registerDocumentSpellingCommands } from './document-spelling-commands'
import { disposeSheetCellNoteEditor, registerSheetCellNoteCommands, sheetCellNoteRange } from './sheet-cell-note-commands'
import { disposeSheetCellThreadEditor, registerSheetCellThreadCommands } from './sheet-cell-thread-commands'
import { assertWorkbookCellThreadBudget, changedSheetCommentRanges, type SheetThreadWriteScope } from '../domain/sheet-cell-threads'
import { applySheetCellThreadChange, type SheetCellThreadChange } from '../features/sheet-workbench/sheet-cell-thread-edit'
import type { DocumentSpellingWorkerOptions } from '../features/document/spelling/document-spelling-dictionaries'
import { reconcileDocumentRevisionsAfterEdit, transferDocumentRevisionTextEdits } from '../features/document/model/document-revisions.ts'
import { assertDocumentReviewProtectionPublication, nativeDocumentReviewProtection, prepareDocumentReviewProtectionCommit,
  type DocumentReviewProtectionPublication } from '../features/document/model/document-review-protection'
import { registerDocumentMailMergeCommands } from './document-mail-merge-commands.ts'
import { registerSheetNativeProtectionCommands } from './sheet-native-protection-commands.ts'
import { registerNativeEditableRangeCommands } from './native-editable-range-commands.ts'
import { NativeEditableRangeSessions, type NativeEditableRangeAccess } from '../features/sheet-protection/sheet-native-editable-range-access.ts'
import { registerWorkbookNativeProtectionCommands, WORKBOOK_WINDOW_COMMANDS, workbookWindowsCommandInput } from './workbook-native-protection-commands.ts'
import { registerWorkbookRevisionCommands } from './workbook-revision-commands.ts'
import { registerSheetLegacyQueryCommands, type SheetLegacyQueryProvider } from './sheet-legacy-query-commands.ts'
import { registerWorkbookExternalLinkCommands, workbookExternalLinkTaskRunning, type WorkbookExternalLinkSourceResolver } from './sheet-external-link-commands.ts'
import { registerWorkbookExternalLinkRefresh } from './sheet-external-link-refresh.ts'
import { WORKBOOK_EXTERNAL_LINK_REFRESH_INTERVAL } from '../features/sheet-workbench/sheet-external-link-refresh.ts'
import { assertNativeWorkbookStructure } from '../features/sheet-protection/workbook-native-capabilities.ts'
import { assertNativeWorkbookChanges, assertNativeSheetOperation, canNativeRangeSelect, isAuthorizedNativeAxisPlan, copyNativeAxisPlan, copyNativeEditableRangeTransition, authorizeNativeAxisPlan } from '../features/sheet-protection/sheet-native-capabilities.ts'
import { registerSheetGoalSeekCommands, sheetGoalSeekCommandInput, SHEET_GOAL_SEEK_COMMAND } from './sheet-goal-seek-commands.ts'
import { OPEN_SHEET_GOAL_SEEK_OPERATION } from './sheet-goal-seek-editors.ts'
import { disposeOfficePlugins, officePluginsFor, type OfficePlugin, type OfficeServiceKey } from './office-plugins'
import { OFFICE_DATA_SOURCE_SERVICES } from './office-data-source-services.ts'
import { OFFICE_PLATFORM_SERVICES, type OfficeParserFactory, type OfficeWriterFactory, type OfficeComputeWorkerFactory, type OfficeSignatureFactory } from './office-platform-services.ts'
import type { PdfImageResolver } from '../features/pdf/pdf-image-source.ts'
import type { PdfOcrServiceFactory } from '../features/pdf/pdf-ocr-model.ts'
import { createStudioComputeClient, disposeStudioComputeClients, forgetStudioComputeDocument } from './office-compute-service.ts'
import { createStudioParserClient, disposeStudioParserClients } from './office-parser-service.ts'
import type { OfficeParserClient } from '../services/wasmAdapter.ts'
import { createStudioWriterClient, disposeStudioWriterClients } from './office-writer-service.ts'
import type { OfficeWriterClient } from '../services/exportService.ts'
import { createStudioSignatureClient, disposeStudioSignatureClients } from './office-signature-service.ts'
import { createStudioAuxiliaryWorker, defaultAuxiliaryWorkerRequest, disposeStudioAuxiliaryWorkers } from './office-auxiliary-worker-service.ts'
import { registerOfficeChatCommands } from './office-chat-commands.ts'
import { registerOfficeExternalAccessCommands } from './office-external-access-commands'
import type { OfficeAuxiliaryWorkerFactory, OfficeAuxiliaryWorkerKind, OfficeAuxiliaryWorkerRequest } from './office-platform-services.ts'
import type { OfficeSignatureArchiveRequest, OfficeSignatureClient, OfficeSignatureCreation } from '../features/signatures/office-signature-types.ts'
import { OfficeSignatureError } from '../features/signatures/office-signature-types.ts'
import { assertOfficeSignatureContentWrite, discardChangedUnsignedSignatureSource, takeOfficeSignatureMutation, withOfficeSignaturePublication, withOfficeSignatureRestorePublication } from '../features/signatures/office-signature-publication.ts'
import { isConfirmedSyncPublication } from '../features/collaboration/sync-confirmed-publication.ts'
import type { OfficeSignatureMutation } from '../features/signatures/office-signature-publication.ts'
import { normalizeOfficeSignedPackageSource, officeSignatureContentEquivalent, officeSignatureSourcesEqual } from '../features/signatures/office-signature-source.ts'
import { OFFICE_SIGNATURE_COMMANDS, registerOfficeSignatureCommands, captureOfficeSignatureCommandTarget, officeSignatureCommandInput, officeSignatureCommandData, isOfficeSignatureCommand, disposeOfficeSignatureTasks, releaseOfficeSignatureCommandInput } from './office-signature-commands.ts'
import type { OfficeSignatureCommandOptions, OfficeSignatureCommandOutcome } from './office-signature-commands.ts'
import type { NativeSheetRangeIdentityProvider } from '../features/sheet-protection/sheet-native-editable-range-access.ts'
import { registerSheetSolverCommands, sheetSolverCommandInput, SHEET_SOLVER_COMMAND, SHEET_SOLVER_SETTINGS_COMMAND, SHEET_SOLVER_RESET_COMMAND } from './sheet-solver-commands.ts'
import { OPEN_SHEET_SOLVER_OPERATION } from './sheet-solver-editors.ts'
import { createPinia, disposePinia } from 'pinia'
import { ChartThemeRegistry } from '../features/charts/chart-theme-registry'
import { WorkbenchThemeService } from '../platform/workbench-theme-service'
import type { WorkbenchTheme } from '../platform/workbench-theme-model'
import { executeSheetBorderFormatAsync } from './sheet-border-async-command.ts'
import { createOfficeStudioContext, type OfficeStudioContextOptions } from './office-studio-context'
import { registerOfficeEmbedCommands } from '../features/embedding/office-embed-commands'
import { registerOfficeOleCommands } from '../features/attachments/office-ole-commands'
import { disposeOfficeOleFor, type OfficeOleConfig } from '../features/attachments/office-ole-runtime'
import { reconcileDocumentWatermarkPlacementSources } from '../features/document/watermark/document-watermark-placement'
import { officeEmbedRuntimeFor, type OfficeEmbedResourceRefUnitProviderRegistration } from '../features/embedding/office-embed-runtime'
import { prepareDocumentSnapshotInput, type DocumentSnapshotPreparationOptions } from '../features/document/services/document-snapshot-preparation'
import type { Pinia } from 'pinia'
import { shallowReactive, shallowRef, watch } from 'vue'
import { CommandAvailability, OfficeCommandDisabledError, type OfficeCommandDisableReason, type OfficeCommandLockOptions } from '../platform/commands/command-availability.ts'
import { OfficeRegionalSettings } from '../i18n/regional-settings.ts'
import type { ChartModel, CellRange, DocumentModel, OfficeKind, PivotAggregation, PivotDateGroupType, PivotDateGroupingMode, PivotFieldArea, PivotFieldFilter, PivotManualGroup, PivotNumberGroup, PivotTableOptions, SheetFilterCriteria, SheetRangeProtectionRule, SheetWorksheetProtectionRule, SheetSortCriterion, SheetSlicerConnections, SlicerTimelineRange, WorkbookModel } from '../domain/model'
import type { SpreadsheetSheet } from '../domain/model'
import { cloneModel } from '../domain/serialization'
import { cloneOptionValue } from '../features/charts/chart-options'
import { cloneCommandPayload } from '../platform/commands/command-payload'
import { canonicalSyncContent, synchronizedModelInput } from '../features/collaboration/sync-content-model'
import { syncRecord, type SyncRecord } from '../features/collaboration/office-server-protocol'
import { OfficeKinds, isOfficeKind } from '../domain/office-kind.ts'
import { registerSparklineCommands } from '../features/sparkline/sparkline-command.ts'
import { registerSparklineAsyncCommands } from './sparkline-async-commands.ts'
import { publishWorkbookSparklineChanges } from './sparkline-events.ts'
import { registerPublicSparklineCommands } from './sparkline-public-commands.ts'
import { applySheetFontFormatCommand, assertSheetFontFormatRanges, fontFormatActionForCommand, SHEET_FONT_FORMAT_COMMAND_IDS, SHEET_FONT_SCRIPT_INLINE_COMMAND_IDS, sheetFontFormatCommandInput, sheetFontFormatInputRanges, type SheetFontFormatCommandParams } from '../features/sheet-workbench/sheet-font-format-command.ts'
import { sheetFormatTaskLabel } from '../features/sheet-workbench/sheet-format-task.ts'
import { FORMAT_SHEET_CELL_INPUT_OPERATION, type SheetCellInlineFontFormatResult } from '../features/sheet-workbench/sheet-cell-inline-format-command.ts'
import { applySheetNumberFormatCommand, numberFormatActionForCommand, SHEET_NUMBER_FORMAT_ALIASES, SHEET_NUMBER_FORMAT_COMMANDS, type SheetNumberFormatCommandInput } from '../features/sheet-workbench/sheet-number-format-command.ts'
import { applySheetLayoutFormatCommand, assertSheetLayoutFormatRanges, layoutFormatActionForCommand, SHEET_LAYOUT_FORMAT_COMMAND_IDS, sheetLayoutFormatInputRanges, type SheetLayoutFormatCommandInput } from '../features/sheet-workbench/sheet-layout-format-command.ts'
import { executeSheetFormatAsync } from './sheet-format-async-command.ts'
import { applySheetTextToNumberCommand, SHEET_TEXT_TO_NUMBER_COMMAND } from '../features/sheet-workbench/sheet-text-to-number-command.ts'
import { applySheetBorderFormatCommand, borderFormatActionForCommand, createSheetBorderFormatState, SHEET_BORDER_FORMAT_COMMAND_IDS, sheetBorderFormatCommandInput, sheetBorderFormatInputRanges, type SheetBorderFormatCommandInput, type SheetBorderFormatState } from '../features/sheet-workbench/sheet-border-format-command.ts'
import { SET_SHEET_HYPERLINK_COMMAND, REMOVE_SHEET_HYPERLINK_COMMAND, setSheetCellHyperlink, removeSheetCellHyperlink, type SheetHyperlinkDraft, type RemoveSheetHyperlinkInput } from '../features/sheet-workbench/sheet-hyperlink.ts'
import { equivalentModelData } from '../platform/commands/model-equivalence'
import { workbookTaskLifecycle } from '../platform/commands/workbook-task-lifecycle.ts'
import { withDeferredPivotRendering } from '../features/pivot/services/pivot-calculation-runtime.ts'
import { invalidateStaleOwnedPivotReports, pendingPivotReports, prepareCandidatePivotReports } from '../features/pivot/services/pivot-computation.ts'
import { commandPreparesWorkbook } from './workbook-preparation-commands.ts'
import { clonePivotCommandInput, pivotCommandParts } from './pivot-command-runtime.ts'
import { OPEN_FEATURE_SEARCH, TOGGLE_SHORTCUT_PANEL, WorkbenchUiBindings, type WorkbenchUiHost } from '../platform/ribbon/workbench-operations'
import { workbenchMenuRegistryFor, disposeWorkbenchMenuRegistry, INVOKE_WORKBENCH_MENU } from '../platform/ribbon/workbench-menu-registry'
import { registerSheetCustomMetadataCommands, sheetCustomMetadataCommandInput, SHEET_CUSTOM_METADATA_COMMANDS } from './sheet-custom-metadata-commands'
import type { DocumentCommand } from '../features/document/commands/document-commands.ts'
import { prepareDocumentStoryFieldRefresh, type DocumentStoryFieldRefreshPlan, type DocumentStoryFieldRefreshRequest } from '../features/document/services/document-story-fields.ts'
import { applyDocumentFieldRefreshPlan, bindDocumentPasteHistorySelection, createDocumentSnapshotHistory, documentHistoryBefore, prepareDocumentHistoryCacheRebase, prepareDocumentSnapshotHistoryAmend } from '../features/document/services/document-history-cache.ts'
import { CHANGE_DOCUMENT_PASTE_MODE, isDocumentClipboardCommand, type DocumentClipboardCommand, type DocumentPasteModeCommandRequest } from './document-paste-command'
import type { DocumentFieldCacheAdapter, DocumentFieldCacheState } from '../features/document/services/document-field-open-refresh.ts'
import { clampPoint, createParagraph, runText, runsForTarget, sameTarget, textTargets, type DocumentSelection, type RunPatch } from '../features/document/model/document-model.ts'
import { documentEffectiveZoomRatio, equivalentDocumentContent, preserveDocumentZoomRatio } from '../features/document/services/document-zoom'
import { DOCUMENT_ZOOM_COMMANDS, registerDocumentZoomCommands, resolveDocumentZoomCommand, type DocumentZoomOperationParams } from './document-zoom-commands'
import { DOCUMENT_PAGE_SETUP_COMMAND, registerDocumentPageSetupCommand } from './document-page-setup-commands'
import { registerDocumentWatermarkCommand, assertDocumentWatermarkCommandParams } from './document-watermark-commands'
import { clearDocumentWatermarkEditors } from './document-watermark-editors'
import { DOCUMENT_WATERMARK_COMMAND } from '../features/document/watermark/document-watermark'
import { registerDocumentPrintCommand, assertDocumentPrintCommandParams } from './document-print-commands'
import { clearDocumentPrintEditors, getDocumentPrintEditorOwner } from './document-print-editors'
import { DOCUMENT_PRINT_COMMAND } from '../features/document/printing/document-print-task'
import { assertDocumentSnapshotViewPermission } from './document-snapshot-permissions'
import { sheetShapesFromInput } from '../features/sheet-drawings/sheet-drawing-shape-input.ts'
import { assertDocumentTableRequestData, documentTableInsertionHost, isDocumentTableInsertion, isDocumentTableMutation, resolveDocumentTableEditorRequest,
  type DocumentTableInsertionCommand } from './document-table-command-host.ts'
import { documentBlockHostId } from '../features/document/model/document-block-host.ts'
import { DOCUMENT_TOC_INSERT_COMMAND, registerDocumentTocInsertCommand } from './document-toc-commands'
import { DOCUMENT_TOC_UPDATE_COMMAND, DOCUMENT_TOC_DELETE_COMMAND, registerDocumentTocActionCommands } from './document-toc-action-commands'
import { DOCUMENT_TOC_DIALOG_OPERATION, registerDocumentTocDialogOperation, disposeDocumentTocDialogEditors } from './document-toc-dialog-editors'
import { SET_DOCUMENT_HEADING_COLLAPSED_COMMAND, registerDocumentHeadingCollapseCommand } from './document-heading-commands'
import { disposeDocumentTocLayouts } from './document-toc-layout'
import { cancelDocumentTocPagination } from './document-toc-pagination'
import { registerDocumentHeaderFooterCommands } from './document-header-footer-commands'
import { DOCUMENT_HYPERLINK_OPERATIONS, disposeDocumentHyperlinkEditors, getDocumentHyperlinkEditorOwner,
  registerDocumentHyperlinkOperations, resolveDocumentHyperlinkOperationUnitId } from './document-hyperlink-operations'
import { captureDocumentHeaderFooterEditorTarget, documentHeaderFooterEditorTargetCurrent, disposeDocumentHeaderFooterEditors } from './document-header-footer-editors'
import { isDocumentHeaderFooterCommand, resolveDocumentHeaderFooterRequest } from '../features/document/controllers/document-header-footer-editor'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards'
import { cloneDocumentSelection } from '../features/document/model/document-table-selection.ts'
import type { DocumentStoryRange } from '../features/document/model/document-story.ts'
import { resolveSectionHeaderFooter } from '../features/document/services/section-header-footer'
import { replaceStoryRange } from '../features/document/services/story-editor'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host.ts'
import { documentModelForBlockHost, documentModelForStoredBlockHost, validateDocumentBlockHost } from '../features/document/services/document-block-host.ts'
import { useDocumentInputStore } from '../features/document/stores/document-input-store.ts'
import { useDocumentCharacterPreferencesStore, type DocumentCharacterPreferencesStore } from '../features/document/stores/document-character-preferences-store'
import { ADVANCE_DOCUMENT_INPUT_MARKS_OPERATION, CLEAR_DOCUMENT_INPUT_MARKS_OPERATION, SET_DOCUMENT_INPUT_SELECTION_OPERATION,
  documentInputLocation, mergeDocumentInputMarks, sameDocumentInputLocation, sanitizeDocumentInputSelection, type DocumentInputLocation,
  type DocumentInputSession } from '../features/document/model/document-input-session.ts'
import { cloneDocumentInputSession } from '../features/document/model/document-input-session.ts'
import { mapDocumentApiInputLocation } from './document-api-input-selection'
import { captureDocumentPermissionCommandTarget, registerDocumentPermissionCommands, SET_DOCUMENT_PERMISSION_COMMAND, SET_DOCUMENT_PERMISSIONS_COMMAND } from './document-permission'
import { captureDocumentSectionApiTarget, registerDocumentSectionApiCommand, DOCUMENT_SECTION_API_COMMAND } from './document-section-commands'
import { parseDocumentInputSelectionRequest, prepareCollapsedDocumentInputFormat, prepareDocumentClearFormattingInput, prepareDocumentStoryInputAdvance, resolveDocumentInputLocation,
  type DocumentInputSelectionRequest } from './document-input-commands.ts'
import { documentSelectionAtBodyRange } from './document-indexed-input.ts'
import { documentContentControlCommandIsTextInput } from '../features/document/services/content-control-editing.ts'
import { isDocumentBookmarkCommand } from '../features/document/services/document-bookmarks'
import { assertDocumentBodySerializable } from './document-body-codec'
import { DOCUMENT_PARAGRAPH_STYLE_COMMAND, registerDocumentParagraphStyleCommand, captureDocumentParagraphStyleCommandTarget } from './document-paragraph-style'
import { applyDocumentEditorCommand, assertDocumentEditorCommandRequest, DOCUMENT_EDITOR_COMMAND_LABELS, resolveDocumentEditorSelection,
  type DocumentEditorCommandRequest, type DocumentEditorCommandResult } from './document-editor-commands.ts'

import { useScopedEditorStore } from '../stores/editorStore'
import { applyCellValue, documentFromInput, workbookFromInput, type DocumentInput, type WorkbookInput } from './model-utils'
import { prepareWorkbookSheetImageInput, type SheetImageInputPreparationOptions } from '../features/sheet-images/sheet-image-input-preparation.ts'
import { EventHub, type ApiEventMap, type ApiRange, type ApiSheetSelection, type Disposable } from './events'
import { registerSheetRangeEditorCommands } from './sheet-range-editor-commands.ts'
import { registerSheetTextToColumnsCommands, sheetTextToColumnsCommandInput, SHEET_TEXT_TO_COLUMNS_COMMAND, SHEET_TEXT_TO_COLUMNS_ASYNC_COMMAND } from './sheet-text-to-columns-commands.ts'
import { OPEN_SHEET_TEXT_TO_COLUMNS_OPERATION } from './sheet-text-to-columns-editors.ts'
import { registerSheetTextImportCommands, sheetTextImportCommandInput, sheetTextImportParamsSignature, SHEET_TEXT_IMPORT_COMMANDS } from './sheet-text-import-commands.ts'
import { registerSheetXmlImportCommands, sheetXmlImportCommandInput, sheetXmlImportParamsSignature, SHEET_XML_IMPORT_COMMANDS } from './sheet-xml-import-commands.ts'
import { registerSheetRemoveDuplicatesCommands, sheetRemoveDuplicatesCommandInput, SHEET_REMOVE_DUPLICATES_COMMAND } from './sheet-remove-duplicates-commands.ts'
import { OPEN_SHEET_REMOVE_DUPLICATES_OPERATION } from './sheet-remove-duplicates-editors.ts'
import { registerSheetCellInputCommands } from './sheet-cell-input-commands.ts'
import { COMMIT_SHEET_CELL_INPUT_COMMAND } from '../features/sheet-workbench/sheet-cell-input-command.ts'
import { registerSheetFilterPanelCommands, disposeSheetFilterPanelEditors, SHEET_FILTER_PANEL_COMMANDS } from './sheet-filter-panel-commands.ts'
import { registerSheetFunctionCommands, disposeSheetFunctionEditors } from './sheet-function-commands.ts'
import { sheetFilterCommandContext } from './sheet-filter-command-context.ts'
import { registerSheetCellInlineFormatCommands } from './sheet-cell-inline-format-commands.ts'
import { registerSheetDefaultStyleCommands } from './sheet-default-style-commands.ts'
import { SHEET_STYLE_CATALOG_COMMANDS, registerSheetStyleCatalogCommands, sheetStyleCatalogCommandInput } from './sheet-style-catalog-commands.ts'
import { registerSheetRangeThemeCommands } from './sheet-range-theme-commands.ts'
import { registerSheetImageCommands } from './sheet-image-commands.ts'
import { registerSheetDrawingCommands } from './sheet-drawing-commands.ts'
import { registerSheetShapeCommands, sheetShapeCommandInput, SHEET_SHAPE_COMMANDS } from './sheet-shape-commands.ts'
import { clearSheetShapeEditors, getSheetShapeEditorOwner } from './sheet-shape-editors.ts'
import { clearDocumentShapeEditors, DOCUMENT_SHAPE_UI_COMMANDS, getDocumentShapeEditorOwner } from './document-shape-editors.ts'
import { registerDocumentShapeUiCommands, resolveDocumentShapeUiTarget } from './document-shape-ui-commands.ts'
import { getSheetDrawingSelection, getSheetDrawingSelectionGeneration } from './sheet-drawing-selection.ts'
import { documentShapeFieldsFromInput } from './document-shape-input.ts'
import { assertDocumentShapeRequestData, isDocumentShapeCommandId, resolveDocumentShapeEditorRequest } from './document-shape-command-host.ts'
import { reconcileDocumentShapesAfterTextEdit, assertDocumentShapePlaceholders } from '../features/document/shapes/document-shape-anchors.ts'
import { reconcileDocumentChartsAfterTextEdit, documentChartPermissionTargets } from '../features/document/charts/document-chart-model.ts'
import { SHEET_DRAWING_PROPERTIES_COMMAND } from './sheet-drawing-property-commands.ts'
import { documentShapeMutationPermissionTargets, documentShapePermissionTargets } from '../features/document/shapes/document-shape-permissions.ts'
import { slicerCommandContext, type SlicerCommandContext } from './slicer-command-context.ts'
import { reconcileWorkbookDrawingStates } from '../features/sheet-drawings/sheet-drawing-model-lifecycle.ts'
import { refreshWorkbookCellStyles, refreshWorkbookCellStylesAsync } from '../features/sheet-workbench/sheet-style-inheritance.ts'
import { cloneWorkbookModelAsync } from '../services/workbook-snapshot-preparation.ts'
import { prepareWorkbookViewPublication } from '../services/workbook-view-publication.ts'
import { registerSheetClipboardCommands } from './sheet-clipboard-commands.ts'
import { registerPivotChartCommands } from './pivot-chart-commands.ts'
import { registerPivotChartFieldCommands } from './pivot-chart-field-commands.ts'
import { registerPivotHierarchyCommands } from './pivot-hierarchy-commands.ts'
import { registerPivotFilterCommands } from './pivot-filter-commands.ts'
import { registerPivotTableFacadeCommands } from './pivot-table-commands.ts'
import { retainPreviousPivotMatrices } from '../features/pivot/services/pivot-table-configuration.ts'
import type { PivotReportCommandContext } from '../features/pivot/services/pivot-report-api-types.ts'
import type { PivotChartCommandContext } from '../features/pivot/services/pivot-chart-api-types.ts'
import type { PivotRecordSelection, PivotShowDataAsInfo, PivotTableModel } from '../domain/model.ts'
import { assertPivotReportEditPermission } from '../features/pivot/services/pivot-report-permissions.ts'
import { synchronizeLinkedPivotChartReports } from '../features/pivot/services/pivot-chart-report-lifecycle.ts'
import { registerSheetFillCommands } from './sheet-fill-commands.ts'
import { captureSheetLifecycleCommandTarget, registerSheetLifecycleCommands } from './sheet-lifecycle-commands.ts'
import { registerSheetGridlineCommands } from './sheet-gridline-commands.ts'
import { captureSheetZoomTarget, registerSheetViewOperations } from './sheet-view-operations.ts'
import { normalizeSheetZoomRatio } from '../domain/sheet-zoom.ts'
import { primaryChartForSheet, readChartSheet } from '../features/charts/chart-sheet-model.ts'
import { fitChartSheetChild } from '../features/charts/chart-sheet-presentation.ts'
import { registerChartSheetCommands } from './chart-sheet-commands.ts'
import { applySheetCrosshairOperation, DEFAULT_SHEET_CROSSHAIR_STATE, type SheetCrosshairOperation } from '../features/sheet-crosshair/crosshair-highlight.ts'
import { registerSheetFreezeCommands } from './sheet-freeze-commands.ts'
import { CONTENT_HISTORY_COMMAND_IDS, CONTENT_HISTORY_COMMANDS, ContentHistoryCanceledError, contentHistoryCommandAction, resolveContentHistoryTarget } from './content-history-commands.ts'
import { MOVE_SHEET_SELECTION_ENTER_TAB_COMMAND, parseSheetSelectionOperation, parseSheetSelectionShortcut, SELECT_SHEET_RANGE_COMMAND, SET_SHEET_SELECTIONS_OPERATION } from './sheet-selection-commands.ts'
import { registerSheetAxisDimensionCommands } from './sheet-axis-dimension-commands.ts'
import { registerSheetAxisVisibilityCommands } from './sheet-axis-visibility-commands.ts'
import { registerSheetAxisStructureCommands } from './sheet-axis-structure-commands.ts'
import { registerSheetCellShiftCommands } from './sheet-cell-shift-commands.ts'
import { registerSheetConditionalFormattingCommands } from './sheet-conditional-formatting-commands.ts'
import { registerSheetTableCommands } from './sheet-table-commands.ts'
import { SHEET_TABLE_COMMANDS } from '../features/sheet-tables/sheet-table-create.ts'
import { registerSheetTableFilterCommands } from './sheet-table-filter-commands.ts'
import { SHEET_TABLE_FILTER_COMMANDS, refreshSheetTableFilter } from '../features/sheet-tables/sheet-table-filter.ts'
import { registerSheetTableColumnCommands } from './sheet-table-column-commands.ts'
import { SHEET_TABLE_SELECTION_COLUMN_COMMANDS } from '../features/sheet-tables/sheet-table-context-selection.ts'
import { SHEET_TABLE_COLUMN_COMMANDS } from '../features/sheet-tables/sheet-table-columns.ts'
import { registerSheetTableRowCommands } from './sheet-table-row-commands.ts'
import { registerSheetTableConfigCommands } from './sheet-table-config-commands.ts'
import { registerSheetTableThemeCommands } from './sheet-table-theme-commands.ts'
import { SHEET_TABLE_THEME_COMMANDS } from '../features/sheet-tables/sheet-table-theme.ts'
import { registerSheetTableConvertCommands } from './sheet-table-convert-commands.ts'
import { registerSheetTableDesignCommands } from './sheet-table-design-commands.ts'
import { registerSheetWatermarkCommands } from './sheet-watermark-commands.ts'
import { clearSheetWatermarkEditors } from './sheet-watermark-editors.ts'
import { normalizeSheetWatermark } from '../features/sheet-watermark/sheet-watermark-model.ts'
import type { SheetWatermarkModel } from '../domain/sheet-watermark.ts'
import { normalizeDefaultNoteSize, type SheetNoteSize, type SheetNoteUiOptions } from '../features/sheet-workbench/sheet-note-options.ts'
import { SHEET_INSTANCE_WATERMARK_COMMANDS, sheetInstanceWatermarkCommandInput, useSheetWatermarkInstance, type SheetWatermarkInstanceOptions } from '../features/sheet-watermark/sheet-watermark-instance.ts'
import { SHEET_WATERMARK_COMMANDS, sheetWatermarkCommandInput } from '../features/sheet-watermark/sheet-watermark-commands.ts'
import { normalizeSheetPrintSettings } from '../features/sheet-print/sheet-print-model.ts'
import { SHEET_PRINT_COMMANDS, sheetPrintCommandInput } from '../features/sheet-print/sheet-print-commands.ts'
import { registerSheetPrintCommands } from './sheet-print-commands.ts'
import { clearSheetPrintEditors } from './sheet-print-editors.ts'
import { WORKBOOK_OUTPUT_PERMISSION_COMMAND, useWorkbookOutputPermissions, workbookOutputPermissionCommandInput,
  workbookOutputPermissionDefaults, workbookOutputPermissionPatch, normalizeWorkbookOutputTargets, type WorkbookOutputPermissions, type WorkbookOutputTarget } from '../features/sheet-protection/workbook-output-permissions.ts'
import { SHEET_TABLE_DESIGN_COMMAND } from '../features/sheet-tables/sheet-table-design.ts'
import { normalizeSheetTableTotalsRowSource, hydrateSheetTableTotalsStyleDependencies } from '../features/sheet-tables/sheet-table-totals-source.ts'
import { SHEET_TABLE_CONVERT_COMMAND, sheetTableConvertOptions } from '../features/sheet-tables/sheet-table-convert.ts'
import { SHEET_TABLE_CONFIG_COMMAND, DELETE_SHEET_TABLE_COMMAND } from '../features/sheet-tables/sheet-table-config.ts'
import { SHEET_TABLE_ROW_COMMANDS } from '../features/sheet-tables/sheet-table-rows.ts'
import { registerSheetValidationInputCommands } from './sheet-validation-input-commands.ts'
import { registerSheetDataValidationCommands } from './sheet-data-validation-commands.ts'
import { registerSheetValidationDropdownOperations } from './sheet-validation-dropdown-operations.ts'
import { assertWorkbookConditionalFormatBudget } from '../features/conditional-formatting/conditional-format-workbook-budget.ts'
import { refreshWorkbookAutoRowHeights } from '../features/sheet-workbench/sheet-axis-dimensions.ts'
import type { SheetTextMeasure } from '../features/sheet-workbench/sheet-cell-text-layout.ts'
import { measureSpreadsheetText } from '../rendering/spreadsheet/text-metrics.ts'
import { registerSheetFormatPainterCommands } from './sheet-format-painter-commands.ts'
import { OFFICE_EXPORT_COMMANDS, registerOfficeExportCommands, captureOfficeExportCommandTarget, officeExportCommandData } from './office-export-commands.ts'
import { clearPdfSessionClipboard } from '../features/pdf/pdf-object-clipboard.ts'
import { activePdfUnitId, pdfUnitsFor, captureQueuedPdfRequest, capturePdfCommandTarget, deactivatePdfUnit, disposePdfUnit, disposePdfUnitsFor, hasPdfUnitId } from './pdf-facade.ts'
import { useSheetFormatPainterStore } from '../features/sheet-workbench/sheet-format-painter-store.ts'
import { useSheetSelectionStore } from '../features/sheet-workbench/sheet-selection-store.ts'
import { useSheetClipboardStore } from '../features/sheet-workbench/sheet-clipboard-store.ts'
import { useSheetFillStore } from '../features/sheet-workbench/sheet-fill-store.ts'
import type { HistorySavepoint, HistorySnapshotPublication, LinkedHistoryChange } from '../platform/history/history-types.ts'
import { normalizeSheetSelection, resolveVisibleSheetSelection, type SheetSelectionOptions, type SheetSelectionState } from '../features/sheet-workbench/sheet-selection.ts'
import { planSheetSelectionShortcut } from '../features/sheet-workbench/sheet-selection-navigation.ts'
import {
  createDetachedPivotReport,
  createPivotTable,
  refreshPivotTable,
  removePivotFields,
  setPivotField,
  setPivotFieldSetting,
  setPivotShowDataAs,
  setPivotLabelFilter,
  setPivotOptions,
  setPivotValuesPosition,
  setPivotSort,
  setPivotValueFilter,
  setPivotNumberGroup,
  setPivotDateGroupingMode,
  setPivotDateGroupType,
  setPivotExcelDateGroup,
  setPivotManualGroups,
  type PivotTableAnchorInput,
  type PivotTableSourceInput,
} from '../features/pivot/services/pivot-engine'
import { normalizePivotValuePositionInput } from '../features/pivot/services/pivot-values-position.ts'
import { createChartDefinition, updateChartDefinition, type ChartConfig, type ChartUpdatePatch } from '../features/charts/chart-engine'
import { publishChartImageResourceCandidate, pruneChartImageResources } from '../features/charts/chart-image-resources.ts'
import { CHART_OBJECT_COMMANDS, PASTE_COPIED_CHART_COMMAND, assertChartObjectAction, assertChartObjectRevision, chartObjectSheetId,
  chartObjectUIHost, chartObjectUISession, clearChartObjectUIHosts, isPrimaryChartObject, resolveChartObjectTarget, type ChartObjectCommandInput, type ChartObjectPasteInput } from '../features/charts/chart-object-commands.ts'
import { assertChartObjectClipboardSource, captureChartObjectClipboard, chartObjectClipboardContent, chartObjectPasteDefinition, createChartObjectId } from '../features/charts/chart-object-clipboard.ts'
import { assertChartSourceImportSource, planChartSourceImportAsync, type ChartSourceImportPlan } from '../features/charts/chart-source-import.ts'
import { normalizeChartEditPanelRoute, planChartEditPanelRoute } from '../features/charts/chart-edit-panel-route.ts'
import { chartObjectClipboardStore } from '../features/charts/chart-object-clipboard-store.ts'
import { CONFIGURE_PIVOT_COMMAND, configurePivotFromPanel, type ConfigurePivotFromPanelInput } from '../features/pivot/services/pivot-panel-state'
import { clearSlicerFilter, createSlicer, patchSlicerSettings, removeSlicer, setSlicerConnections, setSlicerItems, setSlicerItemStates, setSlicerRecordSelection, setSlicerTimelineRange, synchronizeSlicerSelections, updateSlicerPresentation, type SlicerCreateInput, type SlicerPresentationInputPatch } from '../features/slicer/slicer-engine'
import { patchSlicerCacheOptions } from '../features/slicer/slicer-cache-options.ts'
import type { SheetSlicerSettings } from '../features/slicer/slicer-settings.ts'
import { patchTimelineSettings, type TimelineSettingsInputPatch } from '../features/slicer/timeline-settings.ts'
import { setTimelineDateCondition, setTimelineDateRange } from '../features/slicer/timeline-filter.ts'
import { normalizeTimelineDateCondition, normalizeTimelineDateRange } from '../features/slicer/timeline-date-filter.ts'
import type { ITimelineDateCondition, ITimelineRange } from '../domain/timeline-filters.ts'
import { createSheetSlicerFromInfo, updateSheetSlicerFromInfo } from '../features/slicer/slicer-public-control.ts'
import { SLICER_PUBLIC_COMMANDS, sheetSlicerPlacementPatch, type ISheetSlicerInfo, type ISheetTimelineInfo,
  type SheetSlicerPlacement } from '../features/slicer/slicer-public-info.ts'
import { normalizeSlicerCaches, planSlicerConnections, SlicerConnectionError } from '../features/slicer/slicer-connections.ts'
import { SlicerMemberQueryService, type SlicerMemberQueryOptions } from '../features/slicer/slicer-member-query.ts'
import { reconcileSlicerConnectionResources } from '../features/slicer/slicer-connections-lifecycle.ts'
import { assertSlicerFilterPermission, assertSlicerViewPermission } from '../features/slicer/slicer-permissions.ts'
import { FormulaRecalculationService, type FormulaRecalculationCandidate, type FormulaRecalculationServiceOptions } from '../features/formula/formula-recalculation-service.ts'
import type { FormulaDependencyGraph } from '../features/formula/formula-types.ts'
import { useFormulaTaskStore } from '../features/formula/formula-task-store.ts'
import { WorkbookFormulaCoordinator, type FormulaRecalculationPort, type WorkbookFormulaContext, type WaitForWorkbookFormulaOptions } from '../features/formula/workbook-formula-coordinator.ts'
import { copyWorkbookFormulaClock, preserveWorkbookFormulaClock, workbookFormulaClockOptions } from '../features/formula/workbook-formula-clock.ts'
import { createWorkbookSnapshotHistory, workbookSnapshotHistoryModel, prepareWorkbookSnapshotHistoryAmend, prepareWorkbookFormulaHistoryRebase,
  rebaseWorkbookFormulaAdapterSnapshot } from '../features/formula/workbook-formula-history.ts'
import { captureFormulaCalculationResult } from './formula-results.ts'
import type { ComputeProgress } from '../compute/protocol.ts'
import { FormulaCustomFunctionRegistry, type FormulaCustomFunctionSnapshot, type FormulaCustomFunctionDescription,
  type IRegisterFunction, type IRegisterAsyncFunction } from '../features/formula/formula-custom-functions.ts'
import { CalculationMode } from './formula-public-contract.ts'
import { normalizeWorkbookCalculationSettings, type IWorkbookCalculationSettings } from '../domain/workbook-calculation.ts'
import { FormulaPublicQueryService } from './formula-public-queries.ts'
import { assertFormulaSpillContentEdit } from '../features/sheet-workbench/sheet-formula-spill-protection.ts'
import { clearFilter, refreshAutoFilter, setAutoFilter, setFilterCriteria, sortRange, type SortRangeOptions } from '../features/sheet-sort-filter/sort-filter-engine'
import { CONFIGURE_SHEET_FILTER_COMMAND, configureFilterFromPanel, type ConfigureSheetFilterInput } from '../features/sheet-sort-filter/sheet-data-panel-state'
import { OfficeComputeClient, type ComputeClientOptions } from '../compute/client.ts'
import { ComputeError, normalizeComputeError } from '../compute/errors.ts'
import { NumericIndexService } from '../features/sheet-compute/numeric-index-service.ts'
import { SparklineSamplesService } from '../features/sparkline/sparkline-samples-service.ts'
import { assertChartReadPermission, prepareChartReadPermissionGuard, ChartStatisticsService, type ChartAuthoringPlan, type ChartStatisticsServiceOptions } from '../features/charts/services/chart-statistics-service.ts'
import { chartPreparationBudget } from '../features/charts/chart-compute-lifecycle.ts'
import { translateFormulaReferences } from '../features/formula/formula-references.ts'
import { registerSheetOutlineCommands } from './sheet-outline-commands.ts'
import { validateSheetDataValidationChanges } from '../features/sheet-validation/validation-engine.ts'
import { hasVolatileValidationSource, sheetValidationSourceReader } from '../features/sheet-validation/validation-value-read.ts'
import { assertRangeProtectionChanges, assertWorksheetProtectionChanges, canEditProtectedRanges, canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection, removeSheetRangeProtectionRule, setSheetRangeProtectionRule, setWorksheetProtectionRule } from '../features/sheet-protection/range-protection.ts'
import { SHEET_SET_PROTECTION_COMMAND, replaceSheetProtection, type SheetSetProtectionParams } from '../features/sheet-protection/sheet-protection-replacement.ts'
import { assertNativeProtectionHistoryAccess, assertWorkbookProtectionCapabilityChanges, sheetProtectionCommandContext, type SheetProtectionCommandTarget } from '../features/sheet-protection/sheet-protection-command-context'
import { WORKBOOK_PROTECTION_PERMISSION_COMMAND, useWorkbookProtectionPermissions, workbookProtectionPermissionCommandInput,
  workbookProtectionPermissionDefaults, workbookProtectionPermissionPatch, type WorkbookProtectionPermissions } from '../features/sheet-protection/workbook-protection-permissions'
import { assertDocumentPermission, resolveDocumentPermission, permissionTargetsForRange, permissionTargetsForChangedParagraphRevisions,
  permissionTargetsForChangedTableFormatRevisions, permissionTargetsForChangedTableRowRevisions,
  validateDocumentPermissionRules } from '../features/document/permissions/document-permissions.ts'
import { registerDocumentContentControlCommands } from './document-content-control-commands'
import { registerDocumentCustomXmlCommands } from './document-custom-xml-commands'
import { registerDocumentLatexCommands } from './document-latex-commands'
import { disposeDocumentLatexTemplateEditors } from './document-latex-template-editors'
import { disposeDocumentLatexPopupEditors } from './document-latex-popup-editors'
import { registerDocumentImageCommands } from './document-image-commands'
import { DOCUMENT_SEARCH_REPLACE_COMMAND, assertDocumentSearchReplaceRequest, registerDocumentSearchCommands,
  type DocumentSearchReplaceRequest, type DocumentSearchReplaceResult } from './document-search-commands'
import type { DocumentContentSearchReplacement } from '../features/document/services/document-content-search'
import { disposeDocumentImageEditors, cancelDocumentImageTasksForSource } from './document-image-editors'
import { documentNoteCommandId, DocumentNoteCommandRejectedError, mapDocumentNoteLocation, registerDocumentNoteCommands,
  type DocumentNoteCommandContext, type DocumentNoteCommandParams, type DocumentNoteCommandResult } from './document-note-commands'
import { prepareDocumentNoteMutation, type DocumentNoteMutationRequest } from '../features/document/notes/document-note-mutations'
import { documentNoteReferenceRecords } from '../features/document/notes/document-note-references.ts'
import { documentNoteMutationPermissionTargets, permissionTargetsForChangedNoteRevisions } from '../features/document/permissions/document-note-permissions'
import { DocumentPermissionError } from '../features/document/permissions/document-permissions'
import { prepareDocumentCustomXmlCandidate } from '../features/document/services/document-custom-xml-candidate'
import { assertDocumentCustomXmlBindings, validateDocumentCustomXmlParts } from '../features/document/services/document-custom-xml-validation'

/** Trusted host role assignment for the active identity; never read from document or command data. */
export type ResolveDocumentFormRoles = (documentId: string, userId: string) => readonly string[] | undefined

export interface OfficeStudioOptions {
  sheetsNoteUi?: SheetNoteUiOptions
  theme?: WorkbenchTheme
  darkMode?: boolean
  ole?: OfficeOleConfig
  embedding?: { resourceRefUnitProviderRegistrations?: readonly OfficeEmbedResourceRefUnitProviderRegistration[] }
  /** Host-authorized output capabilities for this studio's current user. */
  workbookOutputPermissions?: Record<string, Partial<WorkbookOutputPermissions>>
  workbookProtectionPermissions?: Record<string, Partial<WorkbookProtectionPermissions>>
  /** Optional instance-local authorization of external workbook sources; defaults to no automatic access. */
  workbookExternalLinkSourceResolver?: WorkbookExternalLinkSourceResolver
  /** Completion-based automatic refresh interval; 0 disables periodic updates.
   * Only workbooks with updateMode="always" and an authorized source participate. */
  workbookExternalLinkRefreshIntervalMs?: number
  sheetLegacyQueryProvider?: SheetLegacyQueryProvider
  /** Optional trusted identity mapping over the imported Windows protection descriptor. */
  nativeSheetRangeIdentityProvider?: NativeSheetRangeIdentityProvider
  resolveDocumentFormRoles?: ResolveDocumentFormRoles
  /** Shared Sheets/Docs layer; fixed plugin user/text/image startup precedence. */
  watermark?: SheetWatermarkInstanceOptions
  locale?: string
  region?: string
  workbook?: WorkbookInput
  document?: DocumentInput
  /** Externally owned client; an instance never reconfigures or disposes it. */
  computeClient?: OfficeComputeClient
  /** Budget/module configuration for the instance-owned shared client. */
  computeOptions?: ComputeClientOptions
  /** Instance default Worker transport; plugins may replace it for owned clients. */
  computeWorkerFactory?: OfficeComputeWorkerFactory
  /** Independently owned parser clients; plugins may replace the registered port. */
  parserFactory?: OfficeParserFactory
  writerFactory?: OfficeWriterFactory
  signatureFactory?: OfficeSignatureFactory
  /** Configure a PDF viewer for this instance. PDF editing is enabled by default. */
  pdfEditor?: {
    /** Opt into the project-specific command recorder on the File tab. */
    commandRecording?: boolean
    readonly enabled?: boolean
    /** Module URL or host-owned dedicated Worker implementing the studio PDF native protocol. */
    readonly thumbnailWorkerURL?: string | URL | Worker
    /** Use the mobile page drawer and touch selection instead of the desktop rail. */
    readonly mobilePagePanel?: boolean
    /** Opt into mobile PDF canvas gestures independently of the page drawer. */
    readonly mobileNavigation?: boolean
  }
  pdfImageResolver?: PdfImageResolver
  pdfSigner?: PdfSigner
  /** When configured, signed delivery requires a current positive status from this provider. */
  pdfRevocationProvider?: PdfRevocationProvider
  /** When configured, a signed copy also requires independently verified time evidence. */
  pdfTimestampProvider?: PdfTimestampProvider
  pdfOcrFactory?: PdfOcrServiceFactory
  auxiliaryWorkerFactory?: OfficeAuxiliaryWorkerFactory
  /** Public trust anchors are runtime configuration, never document content. */
  signatureTrustedCertificates?: readonly Uint8Array[]
  /** Pinned PDF signer DER SHA-256 fingerprints, in hexadecimal. Never read from a document. */
  pdfTrustedSignerFingerprints?: readonly string[]
  /** SHA-256 of explicitly trusted CA certificates for detached PDF signatures. */
  pdfTrustedAuthorityFingerprints?: readonly string[]
  /** Locally blocked signer or verified authority DER SHA-256 fingerprints. Overrides trust pins. */
  pdfBlockedCertificateFingerprints?: readonly string[]
  /** Optional public DER certificate or PEM chain. Only configured CA pins establish trust. */
  pdfAuthorityCertificates?: Blob
  /** Per-instance dictionary assets and spelling Worker boundary. */
  documentSpelling?: DocumentSpellingWorkerOptions
  numericIndexMinRows?: number
  chartStatisticsOptions?: ChartStatisticsServiceOptions
  slicerOptions?: SlicerMemberQueryOptions
  currentUserId?: string
  /** A standalone workbench may bind its initial identity on the first verified service login. */
  bindServerIdentityOnFirstLogin?: boolean
  /** Local permission-rule manager. Defaults to currentUserId and is not server authorization. */
  permissionAdminUserId?: string
  /** Inject font measurement for deterministic/headless axis layout. Browser defaults to shared Canvas metrics. */
  sheetTextMeasure?: SheetTextMeasure
  formulaRecalculationOptions?: FormulaRecalculationServiceOptions
  /** Fixed initialization policy; later edits use the workbook's own calculation mode. */
  initialFormulaComputing?: CalculationMode
  /** Injectable runtime boundary; both purposes use the same evaluator protocol. */
  formulaServiceFactory?: (purpose: 'live' | 'candidate') => FormulaRecalculationPort
}
export interface DocumentOutputPermissions { print: boolean; export: boolean }

export type OfficeCommandHandler<P = unknown, R = unknown> = (params: P) => R

type ContentWriteGuard = (candidate?: WorkbookModel | DocumentModel, threadScope?: SheetThreadWriteScope) => void

export interface WorkbookCommitOptions {
  recalculate?: boolean
  /** Axis relocation already carries authored formatting; recomposition must not freeze inherited values. */
  preserveStyleInheritance?: boolean
  expectedRevision?: number
  expectedHistoryGeneration?: number
  /** Runtime owner/cancellation context; excluded from history snapshots. */
  assertCurrent?: () => void
  /** Full author-content check at publication boundaries, outside cooperative preparation slices. */
  assertPublicationCurrent?: () => void
  signal?: AbortSignal
  timeoutMs?: number
  onFormulaProgress?: (progress: ComputeProgress) => void
  onPivotProgress?: (progress: ComputeProgress) => void
  /** Recent paste options or a continuous drawing move retain the first undo and publish the newest snapshot. */
  amend?: HistorySavepoint
  /** Receives the committed entry even if a settled listener immediately makes another edit. */
  onHistoryCommitted?: (savepoint: HistorySavepoint) => void
  selection?: { sheetId: string; before: ApiRange | null; after: ApiRange }
  selections?: { sheetId: string; before: ApiSheetSelection; after: ApiSheetSelection }
  /** Prepare detached view data before the model and history become observable. */
  prepareView?: (model: WorkbookModel) => void
  /** Asynchronous commits prepare a detached Canvas view by default; false opts out. */
  prepareAsyncView?: boolean
}

type LinkedWorkbookCollector = (change: LinkedHistoryChange, completed: (receipt: HistorySavepoint) => void) => void
export interface LinkedWorkbookCandidate {
  unitId: string
  candidate: WorkbookModel
  options?: Omit<WorkbookCommitOptions, 'amend'>
}
interface PreparedWorkbookChange {
  readonly candidate: WorkbookModel
  baseRevision: number
  assertCurrent(): void
  readonly signal?: AbortSignal
  remainingTimeoutMs(): number | undefined
  calculate(): Promise<void>
  cancelCalculation(error?: unknown): void
  preparePublication(): Promise<void>
  publish(collect?: LinkedWorkbookCollector): boolean
}

export interface WorkbookCandidatePreparationOptions extends WaitForWorkbookFormulaOptions {
  previous?: WorkbookModel
  recalculate?: boolean
  expectedRevision?: number
  expectedHistoryGeneration?: number
  assertCurrent?: () => void
  onProgress?: (progress: ComputeProgress) => void
}
export interface PreparedWorkbookCandidate {
  workbook: WorkbookModel
  baseRevision: number
  graph?: FormulaDependencyGraph
  /** Present only when an actual Worker calculation was performed. */
  calculation?: FormulaRecalculationCandidate
  assertCurrent(): void
}

const embeddedTransportBinding = Symbol('embeddedTransportBinding')
type EmbeddedStudioOptions = OfficeStudioOptions & { [embeddedTransportBinding]?: (studio: OfficeStudio) => void }

/** Internal construction path. Register before even the initial model can
 * create a worker, and detach observers if construction fails halfway. */
export function createEmbeddedOfficeStudio(parent: OfficeStudio, options: OfficeStudioOptions = {}): OfficeStudio {
  if (parent.isDisposed) throw new Error('嵌入工作台宿主已关闭。')
  const scoped: EmbeddedStudioOptions = { ...options, currentUserId: parent.currentUserId,
    [embeddedTransportBinding](child) {
      officePluginsFor(child).inheritTransports(officePluginsFor(parent.authority))
    },
  }
  const child = new OfficeStudio(scoped)
  try {
    if (parent.isDisposed) throw new Error('嵌入工作台宿主已关闭。')
    const binding = parent.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') child.dispose() })
    child.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') binding.dispose() })
    return child
  } catch (error) {
    child.dispose()
    throw error
  }
}

export class OfficeStudio {
  readonly oleOptions: OfficeOleConfig
  readonly signatureTrustedCertificates: readonly Uint8Array[]
  readonly pdfTrustedSignerFingerprints: readonly string[]
  readonly pdfTrustedAuthorityFingerprints: readonly string[]
  readonly pdfBlockedCertificateFingerprints: readonly string[]
  readonly pdfRevocationProvider?: PdfRevocationProvider
  readonly pdfTimestampProvider?: PdfTimestampProvider
  readonly pdfAuthorityCertificates?: Blob
  private readonly nativeSheetRangeIdentityProvider: NativeSheetRangeIdentityProvider | undefined
  private readonly documentFormRoleResolver: ResolveDocumentFormRoles | undefined
  private readonly instanceNoteSize: SheetNoteSize
  get defaultNoteSize(): SheetNoteSize {
    return this.authority === this ? this.instanceNoteSize : this.authority.defaultNoteSize
  }
  private readonly instanceThumbnailWorker?: string | Worker
  get pdfThumbnailWorkerURL(): string | Worker | undefined {
    return this.authority === this ? this.instanceThumbnailWorker : this.authority.pdfThumbnailWorkerURL
  }
  private readonly instanceMobileNavigation: boolean
  get pdfMobileNavigation(): boolean {
    return this.authority === this ? this.instanceMobileNavigation : this.authority.pdfMobileNavigation
  }
  private readonly instanceMobilePagePanel: boolean
  get pdfMobilePagePanel(): boolean {
    return this.authority === this ? this.instanceMobilePagePanel : this.authority.pdfMobilePagePanel
  }
  private readonly instancePdfCommandRecording: boolean
  get pdfCommandRecording(): boolean {
    return this.authority === this ? this.instancePdfCommandRecording : this.authority.pdfCommandRecording
  }
  private readonly instancePdfEditorEnabled: boolean
  get pdfEditorEnabled(): boolean {
    return this.authority === this ? this.instancePdfEditorEnabled : this.authority.pdfEditorEnabled
  }
  get workbookExternalLinkSourceResolver(): WorkbookExternalLinkSourceResolver | undefined {
    return this.isDisposed ? undefined : officePluginsFor(this).findService(OFFICE_DATA_SOURCE_SERVICES.workbookExternalLinks)
  }
  get sheetLegacyQueryProvider(): SheetLegacyQueryProvider | undefined {
    return this.isDisposed ? undefined : officePluginsFor(this).findService(OFFICE_DATA_SOURCE_SERVICES.sheetLegacyQueries)
  }
  get pdfOcrFactory(): PdfOcrServiceFactory | undefined {
    return this.isDisposed ? undefined : officePluginsFor(this).findService(OFFICE_PLATFORM_SERVICES.pdfOcr)
  }
  readonly regionalSettings: OfficeRegionalSettings
  readonly workbenchTheme: WorkbenchThemeService
  readonly pinia: Pinia
  readonly editor: ReturnType<typeof useScopedEditorStore>
  readonly sheetFormatPainter: ReturnType<typeof useSheetFormatPainterStore>
  readonly sheetSelections: ReturnType<typeof useSheetSelectionStore>
  readonly sheetClipboard: ReturnType<typeof useSheetClipboardStore>
  private readonly instanceSheetWatermark: ReturnType<typeof useSheetWatermarkInstance>
  private readonly workbookOutputPermissions: ReturnType<typeof useWorkbookOutputPermissions>
  private readonly configuredWorkbookOutputPermissions: Map<string, Partial<WorkbookOutputPermissions>>
  private readonly nativeEditableRangeSessions = new NativeEditableRangeSessions()
  private readonly workbookProtectionPermissions: ReturnType<typeof useWorkbookProtectionPermissions>
  private readonly configuredWorkbookProtectionPermissions: Map<string, Partial<WorkbookProtectionPermissions>>
  private readonly protectionPermissionProviders = new Map<string, Set<() => WorkbookProtectionPermissions & { generation?: number }>>()
  private readonly effectiveProtectionPermissions = shallowReactive(new Map<string, { signature: string; value: WorkbookProtectionPermissions; generation: number }>())
  private protectionPermissionCounter = 0
  readonly sheetFill: ReturnType<typeof useSheetFillStore>
  readonly documentInput: ReturnType<typeof useDocumentInputStore>
  readonly documentCharacterPreferences: DocumentCharacterPreferencesStore
  readonly formulaTasks: ReturnType<typeof useFormulaTaskStore>
  readonly events = new EventHub<ApiEventMap>()
  readonly numericIndexService: NumericIndexService
  readonly chartStatisticsService: ChartStatisticsService
  readonly sparklineSamplesService: SparklineSamplesService
  readonly chartThemes = new ChartThemeRegistry()
  readonly slicerMemberQueryService: SlicerMemberQueryService
  private readonly localUserId: string
  private readonly localPermissionAdminUserId?: string
  private readonly bindServerIdentityOnFirstLogin: boolean
  private readonly authenticatedUserId = shallowRef<string>()
  readonly sheetTextMeasure: SheetTextMeasure
  private readonly workbooks = shallowReactive(new Map<string, WorkbookModel>())
  private readonly documents = shallowReactive(new Map<string, DocumentModel>())
  private readonly sheetCrosshair = shallowRef(DEFAULT_SHEET_CROSSHAIR_STATE)
  private readonly worksheetZoom = shallowReactive(new Map<string, ReadonlyMap<string, number>>())
  private readonly worksheetZoomToFit = shallowReactive(new Map<string, ReadonlyMap<string, boolean>>())
  private readonly worksheetZoomGuards = new Map<string, Set<() => boolean>>()
  private readonly commands = new Map<string, OfficeCommandHandler<never, unknown>>()
  private readonly commandAvailabilityRevision = shallowRef(0)
  private readonly commandAvailability = new CommandAvailability(() => { this.commandAvailabilityRevision.value++ })
  private readonly asynchronousCommands = new Set<string>()
  private readonly workbenchUiOwners = new WorkbenchUiBindings()
  private readonly workbookCreationTasks = new Set<AbortController>()
  private readonly documentCreationTasks = new Set<AbortController>()
  private _activeWorkbookId: string
  private _activeDocumentId: string
  private disposed = false
  private disposing = false
  private _workbenchNavigationGeneration = 0
  private readonly workbookRevisions = shallowReactive(new Map<string, number>())
  private readonly documentRevisions = shallowReactive(new Map<string, number>())
  private documentInputCommandDepth = 0
  private readonly documentFieldCacheAdapters = new Map<string, DocumentFieldCacheAdapter>()
  private readonly recentDocumentPastes = new Map<string, {
    token: string; snapshot: HistorySavepoint; revision: number; generation?: number; userId: string;
    source: DocumentSelection; result: DocumentSelection; host?: DocumentAuxiliaryBlockHost; marks?: RunPatch;
    controlId?: string; activeDocumentId: string; activeKind: string;
  }>()
  private readonly borderFormatStates = new Map<string, Map<string, SheetBorderFormatState>>()
  private readonly computeClient: OfficeComputeClient
  private readonly ownsComputeClient: boolean
  private readonly formulaCandidateService: FormulaRecalculationPort
  private readonly formulaCoordinator: WorkbookFormulaCoordinator
  private readonly formulaFunctions = new FormulaCustomFunctionRegistry()
  private initialFormulaComputing: CalculationMode = CalculationMode.WHEN_EMPTY
  private formulaReturnDependencyTree = false
  private formulaDependencySettingsGeneration = 0
  private readonly formulaGraphs = new Map<string, { context: WorkbookFormulaContext; graph: FormulaDependencyGraph }>()
  private readonly formulaCachePublications = new Set<string>()
  private readonly stopModelSync: Array<() => void> = []
  private workbookSelectionPublicationDepth = 0
  private workbookWindowSelection?: (unitId: string, sheetId: string) => boolean
  private selectionPublication = 0
  private pendingSheetSelection: { unitId: string; sheetId: string } | undefined
  private readonly pendingDocumentInputPublications = new Set<string>()
  private readonly contentWriteGuards = new Map<string, Set<ContentWriteGuard>>()
  private readonly outputPermissionGuards = new Map<string, Set<(action: 'export' | 'print' | 'copy') => void>>()
  private readonly contentReadGuards = new Map<string, Set<() => void>>()
  private readonly contentPublications = new Map<string, 'workbook' | 'document'>()
  private contentPublicationScheduled = false
  private publishedSheetSelection: { unitId: string; sheetId: string; selection: ApiSheetSelection | null } | undefined
  private readonly eventListenerErrors: ApiEventMap['EventListenerError'][] = []
  private readonly documentSpellingOptions: DocumentSpellingWorkerOptions | undefined
  private readonly workbookExternalLinkRefreshIntervalMs: number

  constructor(options: OfficeStudioOptions = {}) {
    const refreshInterval = options.workbookExternalLinkRefreshIntervalMs ?? WORKBOOK_EXTERNAL_LINK_REFRESH_INTERVAL
    if (!Number.isSafeInteger(refreshInterval) || refreshInterval < 0 || refreshInterval > 2_147_483_647) throw new TypeError('外部链接刷新间隔无效。')
    this.workbookExternalLinkRefreshIntervalMs = refreshInterval
    this.instanceNoteSize = normalizeDefaultNoteSize(options.sheetsNoteUi?.defaultNoteSize)
    const recording = options.pdfEditor?.commandRecording
    if (recording !== undefined && typeof recording !== 'boolean') throw new TypeError('Invalid PDF recorder configuration.')
    this.instancePdfCommandRecording = recording === true
    const pdfEditorEnabled = options.pdfEditor?.enabled
    if (pdfEditorEnabled !== undefined && typeof pdfEditorEnabled !== 'boolean') throw new TypeError('Invalid PDF editor configuration.')
    this.instancePdfEditorEnabled = pdfEditorEnabled ?? true
    const mobilePagePanel = options.pdfEditor?.mobilePagePanel
    if (mobilePagePanel !== undefined && typeof mobilePagePanel !== 'boolean') throw new TypeError('Invalid PDF page panel configuration.')
    this.instanceMobilePagePanel = mobilePagePanel ?? false
    const mobileNavigation = options.pdfEditor?.mobileNavigation
    if (mobileNavigation !== undefined && typeof mobileNavigation !== 'boolean') throw new TypeError('Invalid PDF mobile navigation configuration.')
    this.instanceMobileNavigation = mobileNavigation ?? false
    const thumbnailWorker = options.pdfEditor?.thumbnailWorkerURL
    if (typeof thumbnailWorker === 'string' || thumbnailWorker instanceof URL) {
      if (!String(thumbnailWorker).trim()) throw new TypeError('Invalid PDF thumbnail worker URL.')
      this.instanceThumbnailWorker = new URL(thumbnailWorker, globalThis.document?.baseURI || globalThis.location?.href || import.meta.url).href
    } else if (thumbnailWorker !== undefined) {
      if (!thumbnailWorker || typeof thumbnailWorker.postMessage !== 'function' || typeof thumbnailWorker.addEventListener !== 'function'
        || typeof thumbnailWorker.removeEventListener !== 'function' || typeof thumbnailWorker.terminate !== 'function') {
        throw new TypeError('Invalid PDF thumbnail worker.')
      }
      this.instanceThumbnailWorker = thumbnailWorker
    }
    this.oleOptions = { ...options.ole }
    this.pdfTrustedSignerFingerprints = pdfCertificatePins(options.pdfTrustedSignerFingerprints)
    this.pdfTrustedAuthorityFingerprints = pdfCertificatePins(options.pdfTrustedAuthorityFingerprints)
    this.pdfBlockedCertificateFingerprints = pdfCertificatePins(options.pdfBlockedCertificateFingerprints)
    if (options.pdfRevocationProvider !== undefined && typeof options.pdfRevocationProvider !== 'function') throw new TypeError('Invalid PDF revocation provider.')
    this.pdfRevocationProvider = options.pdfRevocationProvider
    if (options.pdfTimestampProvider !== undefined && typeof options.pdfTimestampProvider !== 'function') throw new TypeError('Invalid PDF timestamp provider.')
    this.pdfTimestampProvider = options.pdfTimestampProvider
    const supplemental = options.pdfAuthorityCertificates
    if (supplemental !== undefined) {
      if (!(supplemental instanceof Blob) || !supplemental.size || supplemental.size > 256 * 1024 || !this.pdfTrustedAuthorityFingerprints.length) {
        throw new TypeError('请配置 PDF 颁发机构指纹和不超过 256 KiB 的公开 DER 证书或 PEM 证书链。')
      }
      this.pdfAuthorityCertificates = supplemental
    }
    this.signatureTrustedCertificates = (options.signatureTrustedCertificates ?? []).map(certificate => certificate.slice())
    const bindTransports = (options as EmbeddedStudioOptions)[embeddedTransportBinding]
    let liveFormulaService: FormulaRecalculationPort | undefined
    try {
      bindTransports?.(this)
      if (options.workbookExternalLinkSourceResolver) this.provideService(OFFICE_DATA_SOURCE_SERVICES.workbookExternalLinks, options.workbookExternalLinkSourceResolver)
      if (options.sheetLegacyQueryProvider) this.provideService(OFFICE_DATA_SOURCE_SERVICES.sheetLegacyQueries, options.sheetLegacyQueryProvider)
      if (options.parserFactory !== undefined) this.provideService(OFFICE_PLATFORM_SERVICES.parser, options.parserFactory)
      if (options.writerFactory !== undefined) this.provideService(OFFICE_PLATFORM_SERVICES.writer, options.writerFactory)
      if (options.signatureFactory !== undefined) this.provideService(OFFICE_PLATFORM_SERVICES.signatures, options.signatureFactory)
      if (options.pdfImageResolver !== undefined) this.provideService(OFFICE_PLATFORM_SERVICES.pdfImageResolver, options.pdfImageResolver)
      if (options.pdfSigner !== undefined) this.provideService(OFFICE_PLATFORM_SERVICES.pdfSigner, options.pdfSigner)
      if (options.pdfOcrFactory !== undefined) this.provideService(OFFICE_PLATFORM_SERVICES.pdfOcr, options.pdfOcrFactory)
      if (options.auxiliaryWorkerFactory !== undefined) this.provideService(OFFICE_PLATFORM_SERVICES.auxiliaryWorker, options.auxiliaryWorkerFactory)
      if (options.computeWorkerFactory !== undefined) this.provideService(OFFICE_PLATFORM_SERVICES.computeWorker, options.computeWorkerFactory)
      if (options.nativeSheetRangeIdentityProvider !== undefined && typeof options.nativeSheetRangeIdentityProvider !== 'function') throw new TypeError('原生区域身份映射必须是函数。')
      this.nativeSheetRangeIdentityProvider = options.nativeSheetRangeIdentityProvider
      if (options.resolveDocumentFormRoles !== undefined && typeof options.resolveDocumentFormRoles !== 'function') throw new TypeError('Invalid OFORM role resolver')
      this.documentFormRoleResolver = options.resolveDocumentFormRoles
      this.documentSpellingOptions = options.documentSpelling
      this.setInitialFormulaComputing(options.initialFormulaComputing ?? CalculationMode.WHEN_EMPTY)
      this.regionalSettings = new OfficeRegionalSettings(options.locale, options.region)
      this.pinia = createPinia()
      this.workbenchTheme = new WorkbenchThemeService(this.pinia, options.theme, options.darkMode)
      this.editor = useScopedEditorStore(this.pinia)
      this.stopModelSync.push(this.editor.parser.bindParserFactory(() => this.createParserClient(), () => this.createAuxiliaryWorker('documentSnapshot')))
      this.sheetFormatPainter = useSheetFormatPainterStore(this.pinia)
      this.sheetSelections = useSheetSelectionStore(this.pinia)
      this.sheetClipboard = useSheetClipboardStore(this.pinia)
      this.instanceSheetWatermark = useSheetWatermarkInstance(this.pinia)
      this.instanceSheetWatermark.initialize(options.watermark)
      this.workbookOutputPermissions = useWorkbookOutputPermissions(this.pinia)
      this.configuredWorkbookOutputPermissions = workbookOutputPermissionDefaults(options.workbookOutputPermissions ?? {})
      for (const [unitId, permissions] of this.configuredWorkbookOutputPermissions) this.workbookOutputPermissions.set(unitId, permissions)
      this.workbookProtectionPermissions = useWorkbookProtectionPermissions(this.pinia)
      this.configuredWorkbookProtectionPermissions = workbookProtectionPermissionDefaults(options.workbookProtectionPermissions ?? {})
      for (const [unitId, permissions] of this.configuredWorkbookProtectionPermissions) this.workbookProtectionPermissions.set(unitId, permissions)
      this.sheetFill = useSheetFillStore(this.pinia)
      this.documentInput = useDocumentInputStore(this.pinia)
      this.documentCharacterPreferences = useDocumentCharacterPreferencesStore(this.pinia)
      this.formulaTasks = useFormulaTaskStore(this.pinia)
      const workbook = workbookFromInput(options.workbook ?? this.editor.workbook.model)
      const document = documentFromInput(options.document ?? this.editor.document.model)
      if (document.customXmlParts !== undefined) document.customXmlParts = validateDocumentCustomXmlParts(document.customXmlParts)
      assertDocumentCustomXmlBindings(document)
      if (workbook.id === document.id) throw new TypeError('工作簿与文档必须使用不同标识，不能共用内容历史。')
      this._activeWorkbookId = workbook.id!
      this._activeDocumentId = document.id!
      this.localUserId = options.currentUserId?.trim() || 'local-user'
      this.localPermissionAdminUserId = options.permissionAdminUserId?.trim() || undefined
      this.bindServerIdentityOnFirstLogin = options.bindServerIdentityOnFirstLogin === true && !options.currentUserId?.trim()
      workbook.activeSheetId = this.activeWorksheetIdForView(workbook)
      this.sheetTextMeasure = options.sheetTextMeasure ?? measureSpreadsheetText
      this.workbooks.set(workbook.id!, workbook)
      this.workbookOutputPermissions.ensure(workbook.id!)
      this.workbookRevisions.set(workbook.id!, 0)
      this.ownsComputeClient = options.computeClient === undefined
      this.computeClient = options.computeClient ?? this.createComputeClient(options.computeOptions)
      this.numericIndexService = new NumericIndexService(this.computeClient, { minRows: options.numericIndexMinRows })
      this.chartStatisticsService = new ChartStatisticsService(this.computeClient, options.chartStatisticsOptions)
      this.sparklineSamplesService = new SparklineSamplesService(this.computeClient)
      this.slicerMemberQueryService = new SlicerMemberQueryService({ ...options.slicerOptions,
        computeClient: options.slicerOptions?.computeClient ?? this.computeClient })
      const createFormulaCompute = (computeOptions: ComputeClientOptions) => this.createComputeClient(computeOptions)
      liveFormulaService = options.formulaServiceFactory?.('live') ?? new FormulaRecalculationService(options.formulaRecalculationOptions, createFormulaCompute)
      this.formulaCandidateService = options.formulaServiceFactory?.('candidate') ?? new FormulaRecalculationService(options.formulaRecalculationOptions, createFormulaCompute)
      this.formulaCoordinator = new WorkbookFormulaCoordinator(liveFormulaService, {
        read: id => this.getWorkbookModel(id), capture: id => this.captureWorkbookFormulaContext(id),
        current: context => this.workbookFormulaContextCurrent(context),
        customFunctions: () => this.formulaFunctions.capture(),
        publish: (source, candidate, context) => this.publishWorkbookFormulaCaches(source, candidate, context),
        state: (id, state) => { if (!this.disposed && this.getWorkbookModel(id)) this.formulaTasks.set(id, state) },
        started: (context, generation, forceCalculation) => this.publishObserverEvent('FormulaCalculationStarted',
          () => ({ unitId: context.documentId, modelRevision: context.modelRevision, generation, forceCalculation })),
        progress: (context, generation, progress) => this.publishObserverEvent('FormulaCalculationProgress',
          () => ({ unitId: context.documentId, modelRevision: context.modelRevision, generation, progress: cloneModel(progress) })),
        applied: (context, generation, modelRevision, candidate, source) => {
          this.publishObserverEvent('FormulaCalculationResultApplied',
            () => ({ unitId: context.documentId, baseRevision: context.modelRevision, modelRevision, historyGeneration: context.history.generation,
              generation, requestId: candidate.requestId, recalculatedCells: cloneModel(candidate.recalculatedCells),
              diagnostics: cloneModel(candidate.diagnostics), metrics: { ...candidate.metrics },
              ...captureFormulaCalculationResult(candidate.workbook, candidate.recalculatedCells, source) }))
          this.publishWorkbookFormulaDependencyTrees(context.documentId, modelRevision, generation)
        },
        ended: (context, generation, status, error) => this.publishObserverEvent('FormulaCalculationEnded',
          () => ({ unitId: context.documentId, modelRevision: context.modelRevision, generation, status, ...(error ? { error: error.toJSON() } : {}) })),
      })
      this.numericIndexService.setDocumentRevision(workbook.id!, 0)
      this.chartStatisticsService.setDocumentRevision(workbook.id!, 0)
      this.documents.set(document.id!, document)
      this.documentRevisions.set(document.id!, 0)
      this.editor.workbook.replace(workbook)
      this.editor.document.replace(document)
      this.editor.setActiveKind('workbook')
      this.editor.history.activate(workbook.id!)
      const initialSheet = workbook.sheets.find(sheet => sheet.id === workbook.activeSheetId)
      if (initialSheet && initialSheet.visible !== false && canViewWorksheetProtection(initialSheet, this.currentUserId)) {
        this.sheetSelections.set(workbook.id!, workbook.activeSheetId,
          this.selectionStateForSheet(workbook, workbook.activeSheetId,
            normalizeSheetSelection([{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }], initialSheet)))
      }
      this.registerBuiltinCommands()
      for (const registration of options.embedding?.resourceRefUnitProviderRegistrations ?? []) officeEmbedRuntimeFor(this).registerUnitProvider(registration)
      const functionSubscription = this.formulaFunctions.onChanged(() => {
        for (const id of [...this.workbooks.keys()]) {
          if (this.disposed) break
          this.formulaGraphs.delete(id)
          this.formulaCoordinator.invalidate(id, this.getWorkbookRevision(id))
          this.formulaCandidateService.cancel(id)
          if (!this.disposed && this.getWorkbookModel(id)) this.scheduleWorkbookFormulas(id)
        }
      })
      this.stopModelSync.push(() => functionSubscription.dispose())
      this.stopModelSync.push(
        watch(() => this.editor.state.activeKind === OfficeKinds.Workbook
          ? ['workbook', this.editor.workbook.model.id, this.editor.workbook.model.activeSheetId, this.currentUserId]
          : ['document', this.editor.document.model.id, this.currentUserId], (next, previous) => {
          if (next.length !== previous.length || next.some((value, index) => value !== previous[index])) this._workbenchNavigationGeneration++
        }, { flush: 'sync' }),
        watch(() => this.editor.history.isApplying, applying => {
          if (applying || this.disposed) return
          const documentIds = [...this.pendingDocumentInputPublications]
          this.pendingDocumentInputPublications.clear()
          if (this.pendingSheetSelection) {
            this.pendingSheetSelection = undefined
            // History callbacks may switch the active unit or sheet. Publish after the stack settles.
            const workbook = this.getWorkbookModel(this._activeWorkbookId)
            if (workbook && this.editor.state.activeKind === OfficeKinds.Workbook) this.publishSheetSelection(this._activeWorkbookId, workbook.activeSheetId)
          }
          for (const id of documentIds) if (this.getDocumentModel(id)) this.publishDocumentInputState(id)
        }, { flush: 'sync' }),
        watch(() => this.editor.workbook.model, (next, previous) => {
          const id = next.id
          if (!id || this.disposed) return
          next.activeSheetId = this.activeWorksheetIdForView(next)
          if (id !== this._activeWorkbookId) {
            this.workbooks.set(this._activeWorkbookId, copyWorkbookFormulaClock(previous, cloneModel(previous)))
            const created = !this.workbooks.has(id)
            this._activeWorkbookId = id
            this.workbooks.set(id, next)
            this.advanceWorkbookRevision(id)
            if (created) this.events.emit('WorkbookCreated', { workbookId: id })
          } else {
            this.workbooks.set(id, next)
            if (previous.id === id && !equivalentModelData(next, previous, ['modified', 'activeSheetId'])) this.advanceWorkbookRevision(id)
          }
          this.nativeEditableRangeSessions.reconcile(id, next)
          this.reconcileWorkbookSelections(id, next)
          if (!this.editor.history.isApplying && !this.formulaCachePublications.has(id)
            && (previous.id !== id || !equivalentModelData(next, previous, ['modified', 'activeSheetId']))) this.scheduleWorkbookFormulas(id, previous.id === id ? previous : undefined)
          if (!this.workbookSelectionPublicationDepth) this.publishSheetSelection(id, next.activeSheetId)
        }, { flush: 'sync' }),
        watch(() => this.editor.document.model, (next, previous) => {
          const id = next.id
          if (!id || this.disposed) return
          if (previous !== next) cancelDocumentImageTasksForSource(previous)
          if (id !== this._activeDocumentId) {
            this.documents.set(this._activeDocumentId, cloneModel(previous))
            const created = !this.documents.has(id)
            this._activeDocumentId = id
            this.documents.set(id, next)
            if (!this.documentRevisions.has(id)) this.documentRevisions.set(id, 0)
            this.documentInput.clearMarks(previous.id ?? '')
            this.documentInput.clearMarks(id)
            if (created) this.events.emit('DocCreated', { unitId: id, documentId: id })
          } else this.documents.set(id, next)
          if (previous.id === id && !equivalentDocumentContent(next, previous)) this.advanceDocumentRevision(id)
        }, { flush: 'sync' }),
        watch(() => this.editor.state.activeKind, (kind, previous) => {
          if (kind !== previous && this.documentInput.clearMarks(this._activeDocumentId)) this.publishDocumentInputState(this._activeDocumentId)
        }, { flush: 'sync' }),
        watch(() => this.regionalSettings.region.value, () => {
          for (const id of this.workbooks.keys()) {
            this.formulaCoordinator.invalidate(id, this.getWorkbookRevision(id))
            this.formulaCandidateService.cancel(id)
            this.scheduleWorkbookFormulas(id)
          }
        }, { flush: 'sync' }),
        this.editor.history.onSettled(event => {
          if (this.disposed || !this.getWorkbookModel(event.unitId)) return
          if (event.action === 'undo' || event.action === 'redo' || event.action === 'clear') this.scheduleWorkbookFormulas(event.unitId)
        }, error => this.reportObserverError('FormulaCalculationEnded', error)),
      )
      this.initializeWorkbookFormulas(workbook.id!)
      this.events.emit('LifeCycleChanged', { stage: 'ready' })
    } catch (error) {
      this.releaseFailedConstruction(liveFormulaService)
      throw error
    }
  }

  /** A constructor can fail before all stores exist. No unit was published at
   * that point, so release only acquired resources and never a borrowed client. */
  private releaseFailedConstruction(live: FormulaRecalculationPort | undefined): void {
    const release = (fn: () => void) => {
      try { fn() } catch (error) { this.reportObserverError('LifeCycleChanged', error) }
    }
    if (this.formulaCoordinator) {
      release(() => this.dispose())
      return
    }
    this.disposed = true
    for (const stop of this.stopModelSync.splice(0)) release(stop)
    for (const service of [live, this.formulaCandidateService, this.slicerMemberQueryService,
      this.chartStatisticsService, this.chartThemes, this.workbenchTheme, this.formulaFunctions]) {
      if (service) release(() => service.dispose())
    }
    for (const cleanup of [disposeStudioParserClients, disposeStudioWriterClients, disposeStudioComputeClients,
      disposeStudioSignatureClients, disposeStudioAuxiliaryWorkers, disposeOfficePlugins]) release(() => cleanup(this))
    if (this.documentCharacterPreferences) release(() => this.documentCharacterPreferences.releaseStorage())
    if (this.pinia) release(() => disposePinia(this.pinia))
    this.events.clear()
  }

  get activeWorkbookId(): string { return this._activeWorkbookId }
  get activeDocumentId(): string { return this._activeDocumentId }
  get workbenchNavigationGeneration(): number { return this._workbenchNavigationGeneration }
  get isDisposed(): boolean { return this.disposed || this.disposing }
  get isReadOnly(): boolean { return false }
  /** Reads application appearance independently of document snapshots/history. */
  getCurrentTheme(): WorkbenchTheme { this.assertAlive(); return this.workbenchTheme.getCurrentTheme() }
  setTheme(value: WorkbenchTheme): void { this.assertAlive(); this.workbenchTheme.setTheme(value) }
  isDarkMode(): boolean { this.assertAlive(); return this.workbenchTheme.isDarkMode() }
  toggleDarkMode(value: boolean): void { this.assertAlive(); this.workbenchTheme.toggleDarkMode(value) }
  /** Computation, persisted models and history callbacks have this single owner. */
  get authority(): OfficeStudio { return this }
  /** UI context stores are separate; runtime feature stores use `pinia`. */
  get workbenchPinia(): Pinia { return this.pinia }
  createWorkbenchContext(unitId: string, options: OfficeStudioContextOptions = {}): OfficeStudio {
    this.assertAlive()
    const kind = this.getWorkbookModel(unitId) ? 'workbook' : this.getDocumentModel(unitId) ? 'document' : undefined
    if (!kind) throw new Error('子工作台文档尚未加载。')
    return createOfficeStudioContext(this.authority, kind, unitId, {
      initialize: context => {
        context.stopModelSync.push(context.editor.parser.bindParserFactory(() => context.createParserClient(), () => context.createAuxiliaryWorker('documentSnapshot')))
        context.registerBuiltinCommands()
        // Install context-owned UI dispatch before the authority's fallback is attached.
        // A mounted parent already owns this command; the embedded workbench needs its own receiver.
        workbenchMenuRegistryFor(context)
      },
      settled: context => {
        const ids = [...context.pendingDocumentInputPublications]
        context.pendingDocumentInputPublications.clear()
        for (const id of ids) if (context.getDocumentModel(id)) context.publishDocumentInputState(id)
        if (context.pendingSheetSelection) {
          context.pendingSheetSelection = undefined
          const workbook = context.getWorkbookModel(context.activeWorkbookId)
          if (workbook && context.editor.state.activeKind === OfficeKinds.Workbook) context.publishSheetSelection(workbook.id!, workbook.activeSheetId)
        }
      },
      release: context => context.disposeWorkbenchContextEditors(),
    }, options)
  }
  get currentUserId(): string { return this.authenticatedUserId.value ?? this.localUserId }
  get permissionAdminUserId(): string { return this.localPermissionAdminUserId ?? this.currentUserId }
  get needsServerIdentity(): boolean { return this.bindServerIdentityOnFirstLogin && !this.authenticatedUserId.value }

  getDocumentFormRoles(documentId: string): readonly string[] | undefined {
    const provider = this.documentFormRoleResolver
    if (!provider || this.isDisposed) return undefined
    const document = this.getDocumentModel(documentId), user = this.currentUserId
    if (!document) return undefined
    try {
      const roles = provider(documentId, user)
      if (!Array.isArray(roles) || roles.length > 1024 || this.isDisposed || this.currentUserId !== user
        || this.getDocumentModel(documentId) !== document) return undefined
      const assigned = [...roles]
      return assigned.every(role => typeof role === 'string' && role.trim().length > 0 && role.length <= 1024)
        ? Object.freeze(assigned) : undefined
    } catch { return undefined }
  }

  /** Binds a verified service user before any collaboration session starts. */
  bindAuthenticatedServerIdentity(userId: string): boolean {
    this.assertAlive()
    if (!userId.trim()) return false
    if (this.needsServerIdentity) {
      clearPdfSessionClipboard(this.authority)
      this.authenticatedUserId.value = userId
      this.nativeEditableRangeSessions.setPrincipal(userId)
    }
    return this.currentUserId === userId
  }
  getSheetCrosshairState() { this.assertAlive(); return this.sheetCrosshair.value }
  runSheetCrosshairOperation(id: SheetCrosshairOperation, token?: unknown): boolean {
    this.assertAlive()
    const current = this.sheetCrosshair.value, next = applySheetCrosshairOperation(current, id, token)
    if (current === next) return false
    this.sheetCrosshair.value = Object.freeze(next)
    return true
  }
  getWorksheetZoomRatio(unitId: string, sheetId: string, fallback = 1): number {
    const ratio = this.worksheetZoom.get(unitId)?.get(sheetId) ?? this.getWorkbookModel(unitId)?.sheets.find(sheet => sheet.id === sheetId)?.zoom
    if (this.getWorksheetZoomToFit(unitId, sheetId) && typeof ratio === 'number' && Number.isFinite(ratio) && ratio > 0) return ratio
    return normalizeSheetZoomRatio(ratio, fallback)
  }
  getWorksheetZoomToFit(unitId: string, sheetId: string): boolean {
    const sheet = this.getWorkbookModel(unitId)?.sheets.find(sheet => sheet.id === sheetId)
    if (!sheet) return false
    const chartSheet = readChartSheet(sheet)
    return !!chartSheet && (this.worksheetZoomToFit.get(unitId)?.get(sheetId) ?? sheet.zoomToFit ?? chartSheet.zoomToFit ?? true)
  }
  setWorksheetZoomRatio(unitId: string, sheetId: string, ratio: number, zoomToFit = false): boolean {
    this.assertAlive()
    if (!Number.isFinite(ratio) || ratio <= 0 || !this.getWorkbookModel(unitId)?.sheets.some(sheet => sheet.id === sheetId)) return false
    this.assertCanViewWorksheet(unitId, sheetId)
    const exitFill = this.sheetFill.captureViewExit(unitId, sheetId, this.currentUserId)
    const ratios = this.worksheetZoom.get(unitId)
    const chartSheet = readChartSheet(this.getWorkbookModel(unitId)!.sheets.find(sheet => sheet.id === sheetId)!)
    const fit = zoomToFit && !!chartSheet
    const zoom = fit ? ratio : normalizeSheetZoomRatio(ratio)
    if (ratios?.get(sheetId) !== zoom) this.worksheetZoom.set(unitId, new Map(ratios).set(sheetId, zoom))
    const fits = this.worksheetZoomToFit.get(unitId)
    if (chartSheet && fits?.get(sheetId) !== fit) this.worksheetZoomToFit.set(unitId, new Map(fits).set(sheetId, fit))
    exitFill()
    return true
  }
  registerWorksheetZoomGuard(unitId: string, isEditing: () => boolean): Disposable {
    const guards = this.worksheetZoomGuards.get(unitId) ?? new Set<() => boolean>()
    guards.add(isEditing); this.worksheetZoomGuards.set(unitId, guards)
    return { dispose: () => {
      guards.delete(isEditing)
      if (!guards.size && this.worksheetZoomGuards.get(unitId) === guards) this.worksheetZoomGuards.delete(unitId)
    } }
  }
  isWorksheetZoomBlocked(unitId: string): boolean {
    for (const isEditing of this.worksheetZoomGuards.get(unitId) ?? []) if (isEditing()) return true
    return false
  }
  /** Zoom is not an edit, but a saved/exported worksheet carries its current view scale. */
  workbookWithSheetZoom(snapshot: WorkbookModel): WorkbookModel {
    const ratios = snapshot.id ? this.worksheetZoom.get(snapshot.id) : undefined
    const fits = snapshot.id ? this.worksheetZoomToFit.get(snapshot.id) : undefined
    if (!ratios?.size && !fits?.size) return snapshot
    return { ...snapshot, sheets: snapshot.sheets.map(sheet => {
      const zoom = ratios?.get(sheet.id), zoomToFit = fits?.get(sheet.id)
      return (zoom === undefined || zoom === sheet.zoom) && (zoomToFit === undefined || zoomToFit === sheet.zoomToFit)
        ? sheet : { ...sheet, ...(zoom === undefined ? {} : { zoom }), ...(zoomToFit === undefined ? {} : { zoomToFit }) }
    }) }
  }
  getInstanceSheetWatermark(): SheetWatermarkModel | null | undefined { return this.instanceSheetWatermark.snapshot() }
  get instanceSheetWatermarkGeneration(): number { return this.instanceSheetWatermark.generation }
  setInstanceSheetWatermark(value: SheetWatermarkModel | null | undefined): void {
    this.assertAlive()
    const generation = this.instanceSheetWatermark.generation
    this.instanceSheetWatermark.set(value)
    if (this.instanceSheetWatermark.generation !== generation) this.publishObserverEvent('SheetWatermarkChanged', () => ({
      scope: 'instance', watermark: this.instanceSheetWatermark.snapshot(),
    }))
  }
  /** Apply the effective presentation to a detached save/export snapshot. */
  applyInstanceSheetWatermark<T extends object>(snapshot: T): T {
    const override = this.instanceSheetWatermark.snapshot()
    if (override === undefined) return snapshot
    const next = { ...snapshot } as T & { watermark?: SheetWatermarkModel }
    if (override === null) delete next.watermark
    else next.watermark = override
    return next
  }
  getEventListenerErrors(): ApiEventMap['EventListenerError'][] { return this.eventListenerErrors.map(failure => ({ ...failure })) }

  /** Feature observations report subscriber failures without turning a completed edit into a failed command. */
  publishObserverEvent<K extends keyof ApiEventMap>(eventName: K, payload: () => ApiEventMap[K], shouldContinue?: () => boolean): void {
    const failures = this.events.emitSettled(eventName, payload, shouldContinue)
    for (const failure of failures) this.reportObserverError(failure.eventName, failure.error)
  }

  /** Feature payload preparation has the same failure isolation as listeners. */
  reportObserverError<K extends keyof ApiEventMap>(eventName: K, error: unknown): void {
    const failure: ApiEventMap['EventListenerError'] = { eventName, error }
    this.eventListenerErrors.push(failure)
    this.eventListenerErrors.push(...this.events.emitSettled('EventListenerError', () => ({ ...failure })))
    if (this.eventListenerErrors.length > 50) this.eventListenerErrors.splice(0, this.eventListenerErrors.length - 50)
  }

  getWorkbookRevision(id: string): number {
    if (!this.getWorkbookModel(id)) throw new Error(`Workbook not found: ${id}`)
    return this.workbookRevisions.get(id) ?? 0
  }

  getWorkbookIds(): string[] { this.assertAlive(); return [...this.workbooks.keys()] }
  getDocumentIds(): string[] { this.assertAlive(); return [...this.documents.keys()] }

  registerFormulaFunction(name: string, callback: IRegisterFunction, description?: FormulaCustomFunctionDescription): Disposable {
    this.assertAlive(); return this.formulaFunctions.register(name, callback, description)
  }
  registerAsyncFormulaFunction(name: string, callback: IRegisterAsyncFunction, description?: FormulaCustomFunctionDescription): Disposable {
    this.assertAlive(); return this.formulaFunctions.registerAsync(name, callback, description)
  }
  getFormulaCustomFunctions(): FormulaCustomFunctionSnapshot { this.assertAlive(); return this.formulaFunctions.capture() }
  getFormulaCustomFunctionGeneration(): number { this.assertAlive(); return this.formulaFunctions.generation }
  setInitialFormulaComputing(mode: CalculationMode): void {
    this.assertAlive()
    if (mode !== CalculationMode.FORCED && mode !== CalculationMode.WHEN_EMPTY && mode !== CalculationMode.NO_CALCULATION) {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '初始化公式计算模式无效。')
    }
    this.initialFormulaComputing = mode
  }
  setFormulaReturnDependencyTree(value: boolean): void {
    this.assertAlive()
    if (typeof value !== 'boolean') throw new ComputeError('COMPUTE_INVALID_INPUT', '公式依赖树回传设置必须为布尔值。')
    if (this.formulaReturnDependencyTree !== value) {
      this.formulaReturnDependencyTree = value
      this.formulaDependencySettingsGeneration++
    }
  }

  private publishWorkbookFormulaDependencyTrees(unitId: string, modelRevision: number, generation: number): void {
    if (this.disposed || !this.formulaReturnDependencyTree || !this.getWorkbookModel(unitId)
      || this.getWorkbookRevision(unitId) !== modelRevision || !this.readWorkbookFormulaGraph(unitId)) return
    const context = this.captureWorkbookFormulaContext(unitId), settings = this.formulaDependencySettingsGeneration
    const current = () => !this.disposed && this.formulaReturnDependencyTree && this.formulaDependencySettingsGeneration === settings
      && this.workbookFormulaContextCurrent(context) && this.formulaTasks.units[unitId]?.generation === generation
    // The calculation's own promise must settle before a query waits for it.
    queueMicrotask(() => {
      if (!current()) return
      void new FormulaPublicQueryService(this).unit(unitId).then(result => {
        if (!current()) return
        this.publishObserverEvent('FormulaDependencyCalculationResultApplied',
          () => ({ unitId, modelRevision, generation, result: cloneModel(result) }), current)
        if (current()) this.publishObserverEvent('CommandExecuted', () => ({
          id: 'formula.mutation.set-formula-dependency-calculation-result', unitId, kind: 'workbook', params: { result: cloneModel(result) },
        }), current)
      }).catch(error => { if (current()) this.reportObserverError('FormulaDependencyCalculationResultApplied', error) })
    })
  }

  /** Public query data is detached from the engine and bound to its exact
   * author/history/permission context. Map and Set never pass through JSON. */
  readWorkbookFormulaGraph(unitId: string): FormulaDependencyGraph | undefined {
    this.assertAlive()
    const value = this.formulaGraphs.get(unitId)
    if (!value || !this.workbookFormulaContextCurrent(value.context)) return undefined
    return this.cloneFormulaGraph(value.graph)
  }

  private cloneFormulaGraph(graph: FormulaDependencyGraph): FormulaDependencyGraph {
    return { dependencies: new Map([...graph.dependencies].map(([key, references]) => [key, cloneModel(references)])),
      dependents: new Map([...graph.dependents].map(([key, dependents]) => [key, new Set(dependents)])),
      diagnostics: cloneModel(graph.diagnostics) }
  }

  private cacheWorkbookFormulaGraph(context: WorkbookFormulaContext, graph: FormulaDependencyGraph): void {
    if (this.workbookFormulaContextCurrent(context)) this.formulaGraphs.set(context.documentId, { context, graph: this.cloneFormulaGraph(graph) })
  }

  private captureWorkbookFormulaContext(id: string): WorkbookFormulaContext {
    this.assertAlive(); this.assertContentUnitIdentity('workbook', id)
    const modelRevision = this.getWorkbookRevision(id), history = this.editor.history.captureSavepoint(id)
    return { documentId: id, modelRevision, history, historyOwner: this.editor.history.units[id]!,
      userId: this.currentUserId, region: this.regionalSettings.region.value, customFunctionGeneration: this.formulaFunctions.generation }
  }

  private workbookFormulaContextCurrent(context: WorkbookFormulaContext): boolean {
    const history = this.editor.history.units[context.documentId]
    return !this.disposed && !!history && !!this.getWorkbookModel(context.documentId)
      && this.workbookRevisions.get(context.documentId) === context.modelRevision
      && history === context.historyOwner && history.generation === context.history.generation && history.revision === context.history.revision
      && this.currentUserId === context.userId && this.regionalSettings.region.value === context.region
      && (context.customFunctionGeneration === undefined || context.customFunctionGeneration === this.formulaFunctions.generation)
  }

  private initializeWorkbookFormulas(id: string): void {
    if (this.initialFormulaComputing === CalculationMode.NO_CALCULATION) return
    const forced = this.initialFormulaComputing === CalculationMode.FORCED
    this.scheduleWorkbookFormulas(id, undefined, forced, forced ? 'forced' : 'whenEmpty')
  }

  private scheduleWorkbookFormulas(id: string, previous?: WorkbookModel, forceCalculation = false,
    initialCalculation?: 'forced' | 'whenEmpty'): void {
    const model = this.getWorkbookModel(id)
    if (!model || initialCalculation === undefined && model.calculationMode === 'manual' && !forceCalculation) return
    if (!forceCalculation && !hasVolatileValidationSource(model)
      && !model.sheets.some(sheet => Object.values(sheet.cells).some(cell => cell.formula || cell.metadata?.formulaSpillOwner))) return
    void this.formulaCoordinator.request(id, { previous, forceCalculation, initialCalculation }).catch(error => {
      if (!this.disposed) this.reportObserverError('FormulaCalculationEnded', error)
    })
  }

  /** Fixed Facade mutations remain synchronous; calculation is a derived task. */
  executeFormulaCalculation(unitId?: string): void {
    this.assertAlive()
    for (const id of unitId === undefined ? this.getWorkbookIds() : [unitId]) {
      this.assertContentUnitIdentity('workbook', id); this.getWorkbookRevision(id)
      this.scheduleWorkbookFormulas(id, undefined, true)
    }
  }

  stopFormulaCalculation(unitId?: string): void {
    this.assertAlive(); this.formulaCoordinator.stop(unitId); this.formulaCandidateService.cancel(unitId)
  }

  async waitForWorkbookFormulas(unitId: string, options: WaitForWorkbookFormulaOptions = {}): Promise<void> {
    this.assertAlive(); await this.formulaCoordinator.wait(unitId, options)
  }

  /** Read-only preparation used by validation, charts and workbench previews.
   * A manual cache path has no fabricated calculation envelope or metrics. */
  async prepareWorkbookCandidate(workbook: WorkbookModel, options: WorkbookCandidatePreparationOptions = {}): Promise<PreparedWorkbookCandidate> {
    const id = workbook.id
    if (!id) throw new TypeError('工作簿候选缺少标识。')
    const context = this.captureWorkbookFormulaContext(id)
    const customFunctions = this.formulaFunctions.capture()
    if (options.expectedRevision !== undefined && (!Number.isSafeInteger(options.expectedRevision) || options.expectedRevision !== context.modelRevision)
      || options.expectedHistoryGeneration !== undefined && (!Number.isSafeInteger(options.expectedHistoryGeneration)
        || options.expectedHistoryGeneration !== context.history.generation)) throw new ComputeError('COMPUTE_STALE_RESULT', '工作簿候选的模型或历史版本已失效')
    const assertCurrent = () => {
      this.assertAlive(); options.assertCurrent?.()
      if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '工作簿候选已取消')
      if (!this.workbookFormulaContextCurrent(context)) throw new ComputeError('COMPUTE_STALE_RESULT', '候选准备期间工作簿、历史宿主、用户或区域已变化')
      customFunctions.assertCurrent()
    }
    assertCurrent()
    const candidate = copyWorkbookFormulaClock(workbook, cloneModel(workbook))
    const hasFormulaAuthors = (model: WorkbookModel | undefined) => model?.sheets.some(sheet => Object.values(sheet.cells)
      .some(cell => cell.formula || cell.metadata?.formulaSpillOwner)) === true
    if (options.recalculate === false || options.recalculate === undefined && candidate.calculationMode === 'manual'
      || !hasFormulaAuthors(candidate) && !hasFormulaAuthors(options.previous)) {
      return { workbook: candidate, baseRevision: context.modelRevision, assertCurrent }
    }
    const calculation = await this.formulaCandidateService.recalculate(candidate, { ...workbookFormulaClockOptions(candidate),
      documentId: id, modelRevision: context.modelRevision,
      previous: options.previous, userId: context.userId, numberFormatLocale: context.region, signal: options.signal,
      timeoutMs: options.timeoutMs, onProgress: options.onProgress, customFunctions })
    assertCurrent()
    if (calculation.documentId !== id || calculation.modelRevision !== context.modelRevision || !this.formulaCandidateService.isCurrent(calculation)) {
      throw new ComputeError('COMPUTE_STALE_RESULT', '工作簿候选不属于当前公式请求')
    }
    return { workbook: calculation.workbook, graph: calculation.graph, calculation, baseRevision: context.modelRevision,
      assertCurrent: () => { assertCurrent(); if (!this.formulaCandidateService.isCurrent(calculation)) throw new ComputeError('COMPUTE_STALE_RESULT', '公式候选已被新请求取代') } }
  }

  private refreshWorkbookDerivedState(after: WorkbookModel, before: WorkbookModel): void {
    for (const sheet of after.sheets) if (sheet.autoFilter) refreshAutoFilter(sheet, after)
    const now = Date.now(), sheets = new Map(after.sheets.map(sheet => [sheet.id, sheet]))
    for (const table of after.tables ?? []) if (table.autoFilter) {
      const sheet = sheets.get(table.sheetId)
      if (!sheet) throw new TypeError('表格筛选没有对应的工作表。')
      refreshSheetTableFilter(sheet, table, after, now)
    }
    refreshWorkbookAutoRowHeights(after, before, { measure: this.sheetTextMeasure, region: this.regionalSettings.region.value })
    reconcileWorkbookDrawingStates(before, after)
  }

  private publishWorkbookFormulaCaches(source: WorkbookModel, candidate: FormulaRecalculationCandidate, context: WorkbookFormulaContext): number {
    if (!this.workbookFormulaContextCurrent(context)) throw new ComputeError('COMPUTE_STALE_RESULT', '公式缓存的发布宿主已失效')
    const id = context.documentId, current = this.getWorkbookModel(id)!
    const result = copyWorkbookFormulaClock(candidate.workbook, cloneModel(candidate.workbook))
    invalidateStaleOwnedPivotReports(source, result)
    if (result.id !== id) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式缓存的工作簿标识无效')
    this.refreshWorkbookDerivedState(result, source)
    result.activeSheetId = current.activeSheetId; result.modified = current.modified
    this.assertContentWriteAllowed(id, result)
    const history = this.editor.history.units[id]!
    const rebaseCallbacks = prepareWorkbookFormulaHistoryRebase([...history.undo, ...history.redo], source, result, context.history.revision)
    const rebaseAdapters = this.editor.history.prepareDerivedCacheRebase(id, (snapshot, revision) =>
      revision === context.history.revision ? rebaseWorkbookFormulaAdapterSnapshot(snapshot, source, result) : snapshot)
    if (!this.workbookFormulaContextCurrent(context)) throw new ComputeError('COMPUTE_STALE_RESULT', '公式缓存准备期间内容已变化')
    let publishedRevision = context.modelRevision
    this.editor.history.publishDerived(id, () => {
      this.formulaCachePublications.add(id)
      try {
        rebaseAdapters.commit(); rebaseCallbacks.commit()
        if (!equivalentModelData(current, result, ['modified', 'activeSheetId']) || hasVolatileValidationSource(result)) {
          this.replaceWorkbookModel(id, result, false)
        }
        publishedRevision = this.getWorkbookRevision(id)
      } catch (error) {
        rebaseCallbacks.rollback(); rebaseAdapters.rollback()
        const live = this.getWorkbookModel(id)
        if (live && this.editor.history.units[id] === context.historyOwner
          && equivalentModelData(live, result, ['modified', 'activeSheetId']) && !equivalentModelData(live, current, ['modified', 'activeSheetId'])) {
          this.replaceWorkbookModel(id, current, false)
        }
        throw error
      } finally { this.formulaCachePublications.delete(id) }
    })
    this.cacheWorkbookFormulaGraph({ ...context, modelRevision: publishedRevision }, candidate.graph)
    return publishedRevision
  }

  /** Reactive presence lets mounted hosts stop reading a closing unit before
   * their next Vue render replaces its facade and model props. */
  hasDocument(id: string): boolean {
    return !this.disposed && this.documentRevisions.has(id) && this.documents.has(id)
  }

  getDocumentRevision(id: string): number {
    if (!this.getDocumentModel(id)) throw new Error(`Document not found: ${id}`)
    return this.documentRevisions.get(id) ?? 0
  }

  /** Optional service adapters subscribe to settled author changes. No server
   * connection is created by the core editor. */
  registerContentWriteGuard(unitId: string, guard: ContentWriteGuard): Disposable {
    this.assertAlive()
    const guards = this.contentWriteGuards.get(unitId) ?? new Set<ContentWriteGuard>()
    guards.add(guard); this.contentWriteGuards.set(unitId, guards)
    return { dispose: () => { guards.delete(guard); if (!guards.size && this.contentWriteGuards.get(unitId) === guards) this.contentWriteGuards.delete(unitId) } }
  }
  private assertContentWriteAllowed(unitId: string, candidate?: WorkbookModel | DocumentModel, threadScope?: SheetThreadWriteScope): void {
    assertOfficeSignatureContentWrite(this, unitId, candidate)
    for (const guard of this.contentWriteGuards.get(unitId) ?? []) guard(candidate, threadScope)
  }

  assertNativeSignatureReadAllowed(unitId: string): void {
    this.assertContentReadAllowed(unitId)
    const model = this.getWorkbookModel(unitId) ?? this.getDocumentModel(unitId)
    if (!model) throw new OfficeSignatureError('SIGNATURE_UNIT_MISSING', '签名文档已关闭。')
    if (model.kind === OfficeKinds.Document) assertDocumentSnapshotViewPermission(model, this.currentUserId)
    else for (const sheet of model.sheets) {
      if (!canViewWorksheetProtection(sheet, this.currentUserId)
        || !canViewProtectedRanges(sheet, [{ startRow: 0, endRow: 1048575, startCol: 0, endCol: 16383 }], this.currentUserId)) {
        throw new OfficeSignatureError('PERMISSION_DENIED', '无法查看完整的受保护工作表签名来源。')
      }
    }
  }
  assertNativeSignatureWriteAllowed(unitId: string, action: 'add' | 'remove' | 'archive'): void {
    this.assertAlive()
    if (this.isReadOnly) throw new OfficeSignatureError('PERMISSION_DENIED', '当前工作台只读。')
    this.assertNativeSignatureReadAllowed(unitId)
    const model = (this.getWorkbookModel(unitId) ?? this.getDocumentModel(unitId))!
    for (const guard of this.contentWriteGuards.get(unitId) ?? []) guard(model)
    if (model.kind === OfficeKinds.Document) assertDocumentSnapshotViewPermission(model, this.currentUserId, 'edit')
    else if (!this.getWorkbookProtectionPermissions(unitId)[action === 'add' ? 'createProtect' : 'manageProtect']) {
      throw new OfficeSignatureError('PERMISSION_DENIED', '当前用户没有管理此工作簿数字签名的权限。')
    }
  }
  verifyOfficeSignatures(unitId: string, options: OfficeSignatureCommandOptions = {}): Promise<OfficeSignatureCommandOutcome> {
    return this.executeCommand(OFFICE_SIGNATURE_COMMANDS.inspect, officeSignatureCommandInput({ unitId }, {
      trustedCertificates: this.signatureTrustedCertificates, ...options }))
  }
  addOfficeSignature(unitId: string, creation: OfficeSignatureCreation, options: OfficeSignatureCommandOptions = {}): Promise<OfficeSignatureCommandOutcome> {
    return this.executeCommand(OFFICE_SIGNATURE_COMMANDS.add, officeSignatureCommandInput({ unitId }, {
      trustedCertificates: this.signatureTrustedCertificates, ...options }, creation))
  }
  removeOfficeSignatures(unitId: string, partNames?: readonly string[], options: OfficeSignatureCommandOptions = {}): Promise<OfficeSignatureCommandOutcome> {
    return this.executeCommand(OFFICE_SIGNATURE_COMMANDS.remove, officeSignatureCommandInput({ unitId, partNames }, {
      trustedCertificates: this.signatureTrustedCertificates, ...options }))
  }
  archiveOfficeSignature(unitId: string, archive: OfficeSignatureArchiveRequest, options: OfficeSignatureCommandOptions = {}): Promise<OfficeSignatureCommandOutcome> {
    return this.executeCommand(OFFICE_SIGNATURE_COMMANDS.archive, officeSignatureCommandInput({ unitId, partNames: [archive.partName] }, {
      trustedCertificates: this.signatureTrustedCertificates, ...options }, undefined, archive))
  }
  /** Signature history changes source provenance only. Every direction
   * rechecks author data, permissions and the content transaction owner. */
  commitOfficeSignatureSource(token: OfficeSignatureMutation): boolean {
    const plan = takeOfficeSignatureMutation(token), id = plan.unitId
    const current = this.getWorkbookModel(id) ?? this.getDocumentModel(id)
    if (!current || current !== plan.current) throw new OfficeSignatureError('SIGNATURE_STALE_RESULT', '签名提交的作者来源已改变。')
    const before = current.nativeSignature && normalizeOfficeSignedPackageSource(current.nativeSignature)
    const after = plan.source && normalizeOfficeSignedPackageSource(plan.source)
    if (JSON.stringify(before) === JSON.stringify(after)) return false
    const user = this.currentUserId, history = this.editor.history.units[id]
    let initial = true
    const publish = (source: typeof before) => {
      this.assertAlive()
      const live = this.getWorkbookModel(id) ?? this.getDocumentModel(id)
      if (!live || live.kind !== current.kind || this.currentUserId !== user || this.editor.history.units[id] !== history
        || !officeSignatureContentEquivalent(current, live)) throw new OfficeSignatureError('SIGNATURE_STALE_RESULT', '签名历史的作者内容、用户或文档所有者已改变。')
      if (initial) plan.assertCurrent()
      const candidate = cloneModel(live)
      if (source) candidate.nativeSignature = normalizeOfficeSignedPackageSource(source); else delete candidate.nativeSignature
      const action = (source?.partNames.length ?? 0) > (live.nativeSignature?.partNames.length ?? 0) ? 'add' : 'remove'
      withOfficeSignaturePublication(this, candidate, () => {
        this.assertNativeSignatureWriteAllowed(id, action)
        this.assertContentWriteAllowed(id, candidate)
        if ((this.getWorkbookModel(id) ?? this.getDocumentModel(id)) !== live || this.currentUserId !== user
          || this.editor.history.units[id] !== history) throw new OfficeSignatureError('SIGNATURE_STALE_RESULT', '签名发布前文档或身份已改变。')
        candidate.modified = true
        if (candidate.kind === OfficeKinds.Workbook) this.replaceWorkbookModel(id, candidate, false); else this.replaceDocumentModel(id, candidate)
      })
      initial = false
    }
    this.editor.history.execute(id, plan.label, () => publish(after), () => publish(before))
    return true
  }

  /** Thread comments use a distinct collaboration capability, but cannot bypass authored grid/objects protection. */
  assertSheetThreadWriteAllowed(unitId: string, scope: SheetThreadWriteScope): void {
    this.assertAlive()
    if (this.isReadOnly) throw new Error('当前工作台只读。')
    this.assertContentReadAllowed(unitId)
    const workbook = this.getWorkbookModel(unitId)
    if (!workbook) throw new Error(`Workbook not found: ${unitId}`)
    const sheet = requireSheet(workbook, scope.sheetId), range = sheetCellNoteRange(sheet, scope.row, scope.col)
    this.assertCanViewRange(unitId, scope.sheetId, range)
    this.assertCanEditRange(unitId, scope.sheetId, range)
    assertNativeSheetOperation(sheet, 'objects')
    this.assertContentWriteAllowed(unitId, undefined, { ...scope, range })
  }
  /** Entry authorization only; publication still checks the candidate and its changed scopes. */
  assertContentEditAllowed(unitId: string): void {
    this.assertAlive()
    if (this.isReadOnly) throw new Error('当前工作台只读。')
    this.assertContentWriteAllowed(unitId)
  }
  /** Service authorization is checked alongside the model's scoped view rules. */
  registerContentReadGuard(unitId: string, guard: () => void): Disposable {
    this.assertAlive()
    const guards = this.contentReadGuards.get(unitId) ?? new Set<() => void>()
    guards.add(guard); this.contentReadGuards.set(unitId, guards)
    return { dispose: () => {
      guards.delete(guard)
      if (!guards.size && this.contentReadGuards.get(unitId) === guards) this.contentReadGuards.delete(unitId)
    } }
  }
  assertContentReadAllowed(unitId: string): void {
    this.assertAlive()
    for (const guard of this.contentReadGuards.get(unitId) ?? []) guard()
  }
  notifyContentReadPermissionChanged(unitId: string): void {
    if (!this.disposed && this.getWorkbookModel(unitId)) this.getWorkbookProtectionPermissions(unitId)
    this.publishObserverEvent('ContentReadPermissionChanged', () => ({ unitId }))
  }
  registerProtectionPermissionProvider(unitId: string, provider: () => WorkbookProtectionPermissions & { generation?: number }): Disposable {
    this.assertAlive()
    if (!this.getWorkbookModel(unitId)) throw new Error(`Workbook not found: ${unitId}`)
    const providers = this.protectionPermissionProviders.get(unitId) ?? new Set<() => WorkbookProtectionPermissions & { generation?: number }>()
    // Each registration owns its entry, even when one host reuses a callback.
    const read = () => provider()
    providers.add(read); this.protectionPermissionProviders.set(unitId, providers)
    try { this.notifyContentReadPermissionChanged(unitId) }
    catch (error) {
      providers.delete(read)
      if (!providers.size && this.protectionPermissionProviders.get(unitId) === providers) this.protectionPermissionProviders.delete(unitId)
      throw error
    }
    return { dispose: () => {
      if (!providers.delete(read)) return
      if (!providers.size && this.protectionPermissionProviders.get(unitId) === providers) this.protectionPermissionProviders.delete(unitId)
      if (!this.disposed && this.getWorkbookModel(unitId)) this.notifyContentReadPermissionChanged(unitId)
    } }
  }
  registerOutputPermissionGuard(unitId: string, guard: (action: 'export' | 'print') => void, copyGuard?: () => void): Disposable {
    this.assertAlive()
    const guards = this.outputPermissionGuards.get(unitId) ?? new Set<(action: 'export' | 'print' | 'copy') => void>()
    const check = (action: 'export' | 'print' | 'copy') => action === 'copy' ? copyGuard?.() : guard(action)
    guards.add(check); this.outputPermissionGuards.set(unitId, guards)
    return { dispose: () => { guards.delete(check); if (!guards.size && this.outputPermissionGuards.get(unitId) === guards) this.outputPermissionGuards.delete(unitId) } }
  }
  assertRegisteredOutputPermission(unitId: string, action: 'export' | 'print'): void {
    this.assertAlive()
    for (const guard of this.outputPermissionGuards.get(unitId) ?? []) guard(action)
  }
  assertCanCopyContent(unitId: string): void {
    this.assertAlive()
    const model = this.getDocumentModel(unitId)
    const userId = this.currentUserId
    if (model) assertDocumentPermission(model.permissionRules ?? [], { documentId: unitId, userId: this.currentUserId }, 'copy')
    for (const guard of this.outputPermissionGuards.get(unitId) ?? []) guard('copy')
    if (model && (this.getDocumentModel(unitId) !== model || this.currentUserId !== userId)) throw new Error('复制内容的文档或权限已更改。')
  }
  getSynchronizedContent(unitId: string): SyncRecord {
    this.assertAlive()
    const model = this.getWorkbookModel(unitId) ?? this.getDocumentModel(unitId)
    if (!model) throw new Error('同步文档不存在。')
    return canonicalSyncContent(model)
  }
  /** Receive an acknowledged candidate without creating a second undo stack.
   * The adapter must hold this exact runtime history generation and revision. */
  applySynchronizedContent(input: SyncRecord, expected: { modelRevision: number; historyGeneration: number; localHistory?: boolean }): void {
    this.assertAlive(); syncRecord(input)
    const unitId = input.id, kind = input.kind
    if (typeof unitId !== 'string' || !isOfficeKind(kind)) throw new TypeError('同步文档身份无效。')
    const current = kind === OfficeKinds.Workbook ? this.getWorkbookModel(unitId) : this.getDocumentModel(unitId)
    if (!current) throw new Error('同步文档已关闭。')
    const revision = kind === OfficeKinds.Workbook ? this.getWorkbookRevision(unitId) : this.getDocumentRevision(unitId), history = this.editor.history.captureSavepoint(unitId)
    if (revision !== expected.modelRevision || history.generation !== expected.historyGeneration) throw new Error('同步候选的本地版本或宿主已失效。')
    const confirmed = !expected.localHistory && isConfirmedSyncPublication(this, input), userId = this.currentUserId
    const publishCandidate = (candidate: WorkbookModel | DocumentModel, publish: () => void): void => {
      if (!confirmed) { publish(); return }
      withOfficeSignatureRestorePublication(this, candidate, () => {
        this.assertNativeSignatureReadAllowed(unitId)
        if ((this.getWorkbookModel(unitId) ?? this.getDocumentModel(unitId)) !== current || this.currentUserId !== userId
          || this.editor.history.captureSavepoint(unitId).generation !== expected.historyGeneration
          || (kind === OfficeKinds.Workbook ? this.getWorkbookRevision(unitId) : this.getDocumentRevision(unitId)) !== revision)
          throw new OfficeSignatureError('SIGNATURE_STALE_RESULT', '同步历史发布前文档或身份已改变。')
        disposeOfficeSignatureTasks(this, unitId)
        publish()
      })
    }
    const signatureCandidate = kind === OfficeKinds.Workbook ? workbookFromInput(synchronizedModelInput(input,
      current.kind === OfficeKinds.Workbook ? current.activeSheetId : undefined)) : documentFromInput(input)
    if (signatureCandidate.kind === OfficeKinds.Document && current.kind === OfficeKinds.Document) preserveDocumentZoomRatio(signatureCandidate, current)
    if (!confirmed && !officeSignatureSourcesEqual(current.nativeSignature, signatureCandidate.nativeSignature)
      && officeSignatureContentEquivalent(current, signatureCandidate)) {
      // A confirmed remote source is still unverified cryptographically, like a
      // newly opened signed file. Verification/export reparse the actual bytes.
      // Admission here only permits the exact unchanged-author candidate.
      const user = this.currentUserId
      const publish = () => withOfficeSignaturePublication(this, signatureCandidate, () => {
        if (expected.localHistory) {
          this.assertNativeSignatureWriteAllowed(unitId, (signatureCandidate.nativeSignature?.partNames.length ?? 0)
            > (current.nativeSignature?.partNames.length ?? 0) ? 'add' : 'remove')
          this.assertContentWriteAllowed(unitId, signatureCandidate)
        } else this.assertNativeSignatureReadAllowed(unitId)
        if ((this.getWorkbookModel(unitId) ?? this.getDocumentModel(unitId)) !== current || this.currentUserId !== user
          || this.editor.history.captureSavepoint(unitId).generation !== expected.historyGeneration
          || (kind === OfficeKinds.Workbook ? this.getWorkbookRevision(unitId) : this.getDocumentRevision(unitId)) !== revision)
          throw new OfficeSignatureError('SIGNATURE_STALE_RESULT', '同步签名发布前文档或身份已改变。')
        signatureCandidate.modified = this.editor.history.isDirty(unitId)
        disposeOfficeSignatureTasks(this, unitId)
        if (signatureCandidate.kind === OfficeKinds.Workbook) this.replaceWorkbookModel(unitId, signatureCandidate)
        else this.replaceDocumentModel(unitId, signatureCandidate)
      })
      if (this.editor.history.isApplying) publish(); else this.editor.history.publishDerived(unitId, publish)
      return
    }
    if (expected.localHistory) this.assertContentWriteAllowed(unitId, input.kind === OfficeKinds.Workbook ? workbookFromInput(synchronizedModelInput(input)) : documentFromInput(input))
    if (kind === OfficeKinds.Workbook) {
      const before = this.getWorkbookModel(unitId)!, candidate = workbookFromInput(synchronizedModelInput(input, before.activeSheetId))
      assertWorkbookConditionalFormatBudget(candidate.sheets)
      for (const sheet of candidate.sheets) if (!canViewWorksheetProtection(sheet, this.currentUserId)
        || !canViewProtectedRanges(sheet, [{ startRow: 0, endRow: 1_048_575, startCol: 0, endCol: 16_383 }], this.currentUserId)) throw new Error('同步快照包含当前用户不可查看的工作表或范围。')
      if (expected.localHistory) { assertNativeWorkbookChanges(before, candidate, true, this.nativeEditableRangeAccess(unitId)); assertNativeProtectionHistoryAccess(this, before, candidate); assertWorkbookProtectionCapabilityChanges(this, before, candidate); assertWorksheetProtectionChanges(before, candidate, this.currentUserId); assertRangeProtectionChanges(before, candidate, this.currentUserId); this.assertChartHostChanges(before, candidate); this.assertSheetCommentChanges(before, candidate) }
      candidate.modified = this.editor.history.isDirty(unitId)
      const publish = () => publishCandidate(candidate, () => this.replaceWorkbookModel(unitId, candidate))
      if (this.editor.history.isApplying) publish(); else this.editor.history.publishDerived(unitId, publish)
    } else {
      const before = this.getDocumentModel(unitId)!, candidate = documentFromInput(input)
      assertDocumentSnapshotViewPermission(candidate, this.currentUserId)
      assertDocumentShapePlaceholders(candidate)
      if (candidate.customXmlParts !== undefined) candidate.customXmlParts = validateDocumentCustomXmlParts(candidate.customXmlParts)
      assertDocumentCustomXmlBindings(candidate)
      preserveDocumentZoomRatio(candidate, before); candidate.modified = this.editor.history.isDirty(unitId)
      const publish = () => publishCandidate(candidate, () => {
        if (expected.localHistory) this.replaceDocumentHistorySnapshot(unitId, candidate, false)
        else {
          assertDocumentReviewProtectionPublication(before, candidate)
          this.replaceDocumentModel(unitId, candidate)
        }
      })
      if (this.editor.history.isApplying) publish(); else this.editor.history.publishDerived(unitId, publish)
    }
  }

  getDocumentZoomRatio(id: string = this._activeDocumentId): number {
    this.assertAlive()
    const model = this.getDocumentModel(id)
    if (!model) throw new Error(`Document not found: ${id}`)
    assertDocumentPermission(model.permissionRules ?? [], { documentId: id, userId: this.currentUserId }, 'view')
    return documentEffectiveZoomRatio(model)
  }

  setDocumentZoomRatio(id: string, zoomRatio: number): boolean {
    return this.executeCommandSync<DocumentZoomOperationParams, boolean>(DOCUMENT_ZOOM_COMMANDS.SetRatio, { unitId: id, zoomRatio })
  }

  private publishDocumentZoomRatio({ unitId, zoomRatio }: DocumentZoomOperationParams): boolean {
    this.assertContentUnitIdentity('document', unitId)
    const model = this.getDocumentModel(unitId)
    if (!model) return false
    assertDocumentPermission(model.permissionRules ?? [], { documentId: unitId, userId: this.currentUserId }, 'view')
    const previousZoomRatio = documentEffectiveZoomRatio(model)
    if (previousZoomRatio === zoomRatio) return true
    // The model remains the same owner; view publication does not revalidate or
    // invalidate the input session, create a savepoint, or mark content dirty.
    model.metadata = { ...model.metadata, documentZoomRatio: zoomRatio }
    if (unitId === this._activeDocumentId) this.editor.document.notifyViewChange()
    this.publishObserverEvent('DocumentZoomRatioChanged', () => ({ documentId: unitId, previousZoomRatio, zoomRatio }),
      () => this.getDocumentModel(unitId) === model && documentEffectiveZoomRatio(model) === zoomRatio)
    return true
  }

  getDocumentInputMarks(unitId: string, selection?: DocumentSelection, story?: DocumentStoryRange, host?: DocumentAuxiliaryBlockHost): RunPatch {
    if (!this.getDocumentModel(unitId)) return {}
    if (host) validateDocumentBlockHost(host)
    if (story && host) throw new RangeError('输入选区不能同时指定旧文字范围和块内容区。')
    const sessionLocation = this.documentInput.get(unitId)?.location
    if (host && !selection && (sessionLocation?.kind !== 'body' || !sameDocumentBlockHost(sessionLocation.host, host))) return {}
    const location = story ? { kind: 'story' as const, range: { ...story, start: Math.min(story.start, story.end), end: Math.max(story.start, story.end) } }
      : selection ? documentInputLocation(selection, undefined, host) : host ? sessionLocation : undefined
    return this.documentInput.getMarks(unitId, this.getDocumentRevision(unitId), location)
  }

  getDocumentInputState(unitId: string): DocumentInputSession | undefined {
    if (!this.getDocumentModel(unitId)) return undefined
    const state = this.documentInput.get(unitId)
    return state ? { ...state, marks: this.getDocumentInputMarks(unitId) } : undefined
  }

  /** Hosts without FDocument still publish automatic fields through the same
   * command, permissions and derived-history transaction as the workbench. */
  getDocumentFieldCacheAdapter(unitId: string = this._activeDocumentId): DocumentFieldCacheAdapter {
    this.assertAlive()
    if (!this.documents.has(unitId)) throw new Error(`Document not found: ${unitId}`)
    const existing = this.documentFieldCacheAdapters.get(unitId)
    if (existing) return existing
    const getState = (): DocumentFieldCacheState | undefined => {
      // During DocDisposed the editor can still hold the outgoing model.
      if (this.disposed || !this.documents.has(unitId)) return undefined
      const model = this.getDocumentModel(unitId)
      if (!model) return undefined
      return { unitId, model, modelRevision: this.getDocumentRevision(unitId),
        historyGeneration: this.editor.history.captureSavepoint(unitId).generation,
        inputGeneration: this.documentInput.get(unitId)?.generation }
    }
    const adapter: DocumentFieldCacheAdapter = {
      identity: this.regionalSettings,
      getState,
      refresh: request => {
        const source = getState()
        if (!source || request.unitId !== unitId || request.expectedRevision !== source.modelRevision
          || request.expectedHistoryGeneration !== source.historyGeneration || request.inputGeneration !== source.inputGeneration) {
          return { accepted: false, changed: false }
        }
        const activeId = this._activeDocumentId, activeKind = this.editor.state.activeKind
        const result = this.executeCommandSync<DocumentEditorCommandRequest, DocumentEditorCommandResult>('doc.command.refresh-header-footer-fields', {
          unitId, command: { id: 'doc.command.refresh-header-footer-fields', locale: request.locale, timestamp: request.timestamp, onOpen: true },
          selection: request.selection, expectedRevision: request.expectedRevision,
          expectedHistoryGeneration: request.expectedHistoryGeneration, inputGeneration: request.inputGeneration,
        })
        const committed = result.fieldCache
        if (!committed) throw new Error('字段缓存命令没有返回已提交的缓存状态。')
        const latest = getState()
        return { accepted: true, changed: result.changed, model: committed.model, selection: result.selection,
          modelRevision: committed.modelRevision, historyGeneration: committed.historyGeneration,
          selectionCurrent: result.selectionCurrent === true && latest !== undefined
            && this._activeDocumentId === activeId && this.editor.state.activeKind === activeKind
            && latest.modelRevision === committed.modelRevision && latest.historyGeneration === committed.historyGeneration
            && latest.inputGeneration === committed.inputGeneration }
      },
    }
    this.documentFieldCacheAdapters.set(unitId, adapter)
    return adapter
  }

  clearDocumentNoteFocus(unitId: string): boolean {
    return this.executeCommandSync<{ unitId: string }, boolean>(CLEAR_DOCUMENT_NOTE_FOCUS_OPERATION, { unitId })
  }

  setDocumentNoteTableFocus(unitId: string, focus: DocumentNoteTableFocus): boolean {
    return this.executeCommandSync<DocumentNoteTableRequest, boolean>(SET_DOCUMENT_NOTE_TABLE_FOCUS_OPERATION, { unitId, focus })
  }

  setDocumentNoteObjectFocus(unitId: string, focus: DocumentNoteObjectFocus): boolean {
    return this.executeCommandSync<DocumentNoteObjectRequest, boolean>(SET_DOCUMENT_NOTE_OBJECT_FOCUS_OPERATION, { unitId, focus })
  }

  executeDocumentNoteTableCommand(unitId: string, command: DocumentNoteTableCommand): boolean {
    assertDocumentTableRequestData(command)
    const session = this.getDocumentInputState(unitId)
    if (!session?.noteTable || !command || !isDocumentNoteTableCommand(command)) return false
    return this.executeCommandSync<DocumentNoteTableCommandRequest, boolean>(command.id, {
      unitId, command, noteTable: session.noteTable, generation: session.generation, revision: session.modelRevision,
    })
  }

  executeDocumentNoteImageCommand(unitId: string, command: DocumentImageObjectCommand): boolean {
    const session = this.getDocumentInputState(unitId)
    if (!session?.noteObject) return false
    return this.executeCommandSync<DocumentNoteImageRequest, boolean>(EDIT_DOCUMENT_NOTE_IMAGE_COMMAND, {
      unitId, command, focus: session.noteObject, generation: session.generation, revision: session.modelRevision,
    })
  }

  setDocumentInputSelection(unitId: string, selection: DocumentSelection, story?: DocumentStoryRange, host?: DocumentAuxiliaryBlockHost, stored = false): boolean {
    return this.executeCommandSync<DocumentInputSelectionRequest, boolean>(SET_DOCUMENT_INPUT_SELECTION_OPERATION, { unitId, selection, story, host, ...(stored ? { stored } : {}) })
  }

  clearDocumentInputMarks(unitId: string): boolean {
    return this.executeCommandSync<{ unitId: string }, boolean>(CLEAR_DOCUMENT_INPUT_MARKS_OPERATION, { unitId })
  }

  /** Consume a checked input commit once; navigation or a subsequent edit invalidates its caret and overrides. */
  advanceDocumentInputMarks(unitId: string, selection: DocumentSelection, story?: DocumentStoryRange, host?: DocumentAuxiliaryBlockHost): boolean {
    return this.executeCommandSync<DocumentInputSelectionRequest, boolean>(ADVANCE_DOCUMENT_INPUT_MARKS_OPERATION, { unitId, selection, story, host })
  }

  getWorkbookModel(id: string): WorkbookModel | undefined {
    if (this.disposed) return undefined
    // Activation sets the target ID before the editor store is replaced. During
    // that transition the previous editor model still belongs to its own unit.
    return id === this._activeWorkbookId && this.editor.workbook.model.id === id
      ? this.editor.workbook.model : this.workbooks.get(id)
  }

  nativeEditableRangeAccess(unitId: string): NativeEditableRangeAccess {
    const userId = this.currentUserId, passwordGrant = this.nativeEditableRangeSessions.access(unitId, userId)
    const provider = this.nativeSheetRangeIdentityProvider
    if (!provider) return passwordGrant
    return (sheet, rule) => {
      if (this.isDisposed || this.currentUserId !== userId) return false
      if (passwordGrant(sheet, rule)) return true
      if (!rule.securityDescriptors?.length || sheet.nativeProtection?.flags.sheet !== true) return false
      try {
        return provider(Object.freeze({ unitId, sheetId: sheet.id, userId, name: rule.name,
          ranges: Object.freeze(rule.ranges.map(range => Object.freeze({ ...range }))),
          securityDescriptors: Object.freeze([...rule.securityDescriptors]) })) === true && !this.isDisposed && this.currentUserId === userId
      } catch { return false }
    }
  }

  assertCanEditRange(unitId: string, sheetId: string, range: CellRange): void {
    const workbook = this.getWorkbookModel(unitId)
    if (!workbook) throw new Error(`Workbook not found: ${unitId}`)
    const sheet = requireSheet(workbook, sheetId)
    const scopes = [range, ...sheet.mergedRanges.filter(merge => merge.startRow <= range.endRow && merge.endRow >= range.startRow
      && merge.startCol <= range.endCol && merge.endCol >= range.startCol)]
    if (!canEditWorksheetProtection(sheet, this.currentUserId) || !canEditProtectedRanges(sheet, scopes, this.currentUserId)) {
      throw new Error('该区域受保护，当前用户没有编辑权限。')
    }
  }

  assertCanViewWorksheet(unitId: string, sheetId: string): void {
    const workbook = this.getWorkbookModel(unitId)
    if (!workbook) throw new Error(`Workbook not found: ${unitId}`)
    if (!canViewWorksheetProtection(requireSheet(workbook, sheetId), this.currentUserId)) {
      throw new Error('该工作表受保护，当前用户没有查看权限。')
    }
  }

  getWorkbookOutputPermissions(unitId: string): WorkbookOutputPermissions {
    this.assertAlive()
    if (!this.getWorkbookModel(unitId)) throw new Error(`Workbook not found: ${unitId}`)
    if (this.workbookOutputPermissions.generation(unitId) === 0) {
      this.workbookOutputPermissions.ensure(unitId)
      const configured = this.configuredWorkbookOutputPermissions.get(unitId)
      if (configured) this.workbookOutputPermissions.set(unitId, configured)
    }
    return this.workbookOutputPermissions.snapshot(unitId)
  }
  getWorkbookProtectionPermissions(unitId: string): WorkbookProtectionPermissions {
    this.assertAlive()
    if (!this.getWorkbookModel(unitId)) throw new Error(`Workbook not found: ${unitId}`)
    if (!this.workbookProtectionPermissions.generation(unitId)) {
      this.workbookProtectionPermissions.ensure(unitId)
      const configured = this.configuredWorkbookProtectionPermissions.get(unitId)
      if (configured) this.workbookProtectionPermissions.set(unitId, configured)
    }
    const value = this.workbookProtectionPermissions.snapshot(unitId), signatures: unknown[] = [this.workbookProtectionPermissions.generation(unitId)]
    for (const provider of this.protectionPermissionProviders.get(unitId) ?? []) {
      const permissions = provider()
      if (!permissions || typeof permissions.createProtect !== 'boolean' || typeof permissions.manageProtect !== 'boolean'
        || permissions.generation !== undefined && (!Number.isSafeInteger(permissions.generation) || permissions.generation < 0)) throw new TypeError('保护权限提供方返回了无效能力。')
      value.createProtect &&= permissions.createProtect; value.manageProtect &&= permissions.manageProtect
      signatures.push(permissions.generation, permissions.createProtect, permissions.manageProtect)
    }
    const signature = JSON.stringify(signatures), previous = this.effectiveProtectionPermissions.get(unitId)
    if (previous?.signature !== signature) this.effectiveProtectionPermissions.set(unitId, { signature, value, generation: ++this.protectionPermissionCounter })
    return { ...value }
  }
  getWorkbookProtectionPermissionGeneration(unitId: string): number {
    this.getWorkbookProtectionPermissions(unitId)
    return this.effectiveProtectionPermissions.get(unitId)!.generation
  }
  setWorkbookProtectionPermissions(unitId: string, permissions: Partial<WorkbookProtectionPermissions>): boolean {
    return this.executeCommandSync(WORKBOOK_PROTECTION_PERMISSION_COMMAND, { unitId, permissions: workbookProtectionPermissionPatch(permissions),
      expectedGeneration: this.getWorkbookProtectionPermissionGeneration(unitId) })
  }
  assertCanCreateProtection(unitId: string, sheetId?: string): void {
    if (this.protectionPermissionProviders.has(unitId)) this.assertContentReadAllowed(unitId)
    else this.assertContentWriteAllowed(unitId)
    if (!this.getWorkbookProtectionPermissions(unitId).createProtect) throw new Error('当前用户没有新建保护规则的权限。')
    if (sheetId) this.assertCanViewWorksheet(unitId, sheetId)
  }
  assertCanManageProtection(unitId: string, sheetId?: string): void {
    if (this.protectionPermissionProviders.has(unitId)) this.assertContentReadAllowed(unitId)
    else this.assertContentWriteAllowed(unitId)
    if (!this.getWorkbookProtectionPermissions(unitId).manageProtect) throw new Error('当前用户没有管理保护规则的权限。')
    if (sheetId) this.assertCanViewWorksheet(unitId, sheetId)
  }
  getWorkbookOutputPermissionGeneration(unitId: string): number {
    this.getWorkbookOutputPermissions(unitId)
    return this.workbookOutputPermissions.generation(unitId)
  }
  setWorkbookOutputPermissions(unitId: string, permissions: Partial<WorkbookOutputPermissions>): boolean {
    return this.executeCommandSync(WORKBOOK_OUTPUT_PERMISSION_COMMAND, { unitId, permissions: workbookOutputPermissionPatch(permissions),
      expectedGeneration: this.getWorkbookOutputPermissionGeneration(unitId) })
  }
  assertCanPrintWorkbook(unitId: string, targets?: readonly WorkbookOutputTarget[]): void { this.assertWorkbookOutput('print', unitId, targets) }
  assertCanExportWorkbook(unitId: string, targets?: readonly WorkbookOutputTarget[]): void { this.assertWorkbookOutput('export', unitId, targets) }
  private assertWorkbookOutput(action: keyof WorkbookOutputPermissions, unitId: string, targets?: readonly WorkbookOutputTarget[]): void {
    for (const guard of this.outputPermissionGuards.get(unitId) ?? []) guard(action)
    if (!this.getWorkbookOutputPermissions(unitId)[action]) throw new Error(action === 'print' ? '当前用户没有工作簿打印权限。' : '当前用户没有工作簿导出权限。')
    const workbook = this.getWorkbookModel(unitId)!
    const scopes: WorkbookOutputTarget[] = targets === undefined ? workbook.sheets.filter(sheet => action === 'export' || sheet.visible !== false).map(sheet => ({ sheetId: sheet.id })) : normalizeWorkbookOutputTargets(targets)
    if (!scopes.length) throw new Error('没有可输出的工作表。')
    for (const target of scopes) {
      this.assertCanViewWorksheet(unitId, target.sheetId)
      this.assertCanViewRange(unitId, target.sheetId, 'range' in target && target.range ? target.range : { startRow: 0, endRow: 1_048_575, startCol: 0, endCol: 16_383 })
    }
  }

  assertCanViewRange(unitId: string, sheetId: string, range: CellRange): void {
    const workbook = this.getWorkbookModel(unitId)
    if (!workbook) throw new Error(`Workbook not found: ${unitId}`)
    const sheet = requireSheet(workbook, sheetId)
    const scopes = [range, ...sheet.mergedRanges.filter(merge => merge.startRow <= range.endRow && merge.endRow >= range.startRow
      && merge.startCol <= range.endCol && merge.endCol >= range.startCol)]
    if (!canViewWorksheetProtection(sheet, this.currentUserId) || !canViewProtectedRanges(sheet, scopes, this.currentUserId)) {
      throw new Error('该区域受保护，当前用户没有查看权限。')
    }
  }

  assertCanEditWorksheet(unitId: string, sheetId: string): void {
    const workbook = this.getWorkbookModel(unitId)
    if (!workbook) throw new Error(`Workbook not found: ${unitId}`)
    if (!canEditWorksheetProtection(requireSheet(workbook, sheetId), this.currentUserId)) {
      throw new Error('该工作表受保护，当前用户没有编辑权限。')
    }
  }

  getDocumentModel(id: string): DocumentModel | undefined {
    if (this.disposed) return undefined
    return id === this._activeDocumentId ? this.editor.document.model : this.documents.get(id)
  }

  getDocumentOutputPermissions(unitId: string): DocumentOutputPermissions {
    this.assertAlive()
    const model = this.getDocumentModel(unitId)
    if (!model) throw new Error(`Document not found: ${unitId}`)
    const context = { documentId: unitId, userId: this.currentUserId, permissionAdminUserId: this.permissionAdminUserId }
    return { print: resolveDocumentPermission(model.permissionRules ?? [], context, 'print').allowed,
      export: resolveDocumentPermission(model.permissionRules ?? [], context, 'export').allowed }
  }
  getDocumentOutputPermissionGeneration(unitId: string): number {
    this.getDocumentOutputPermissions(unitId)
    return this.getDocumentRevision(unitId)
  }
  assertCanPrintDocument(unitId: string): void { this.assertDocumentOutput('print', unitId) }
  assertCanExportDocument(unitId: string): void { this.assertDocumentOutput('export', unitId) }
  private assertDocumentOutput(action: keyof DocumentOutputPermissions, unitId: string): void {
    this.assertAlive()
    for (const guard of this.outputPermissionGuards.get(unitId) ?? []) guard(action)
    const model = this.getDocumentModel(unitId)
    if (!model) throw new Error(`Document not found: ${unitId}`)
    const context = { documentId: unitId, userId: this.currentUserId, permissionAdminUserId: this.permissionAdminUserId }
    assertDocumentPermission(model.permissionRules ?? [], context, action)
    for (const shape of model.shapes ?? []) assertDocumentPermission(model.permissionRules ?? [], context, 'view', documentShapePermissionTargets(model, shape.id))
    for (const chart of model.charts ?? []) assertDocumentPermission(model.permissionRules ?? [], context, 'view', documentChartPermissionTargets(model, chart.id))
    assertDocumentPermission(model.permissionRules ?? [], context, 'view')
    // Physical-page print preparation checks its selected content scopes.
    // Office export includes every stored/hidden story and author watermark.
    if (action === 'export') assertDocumentSnapshotViewPermission(model, this.currentUserId)
  }

  createWorkbook(input: WorkbookInput = {}, makeCurrent = true): WorkbookModel {
    this.assertAlive()
    const model = workbookFromInput(input)
    if (this.workbooks.has(model.id!)) throw new Error(`Workbook id already exists: ${model.id}`)
    this.assertContentUnitIdentity('workbook', model.id!)
    model.activeSheetId = this.activeWorksheetIdForView(model)
    this.workbooks.set(model.id!, model)
    this.workbookOutputPermissions.ensure(model.id!)
    const configuredOutput = this.configuredWorkbookOutputPermissions.get(model.id!)
    if (configuredOutput) this.workbookOutputPermissions.set(model.id!, configuredOutput)
    this.workbookRevisions.set(model.id!, 0)
    this.formulaCandidateService.setRevision(model.id!, 0)
    this.numericIndexService.setDocumentRevision(model.id!, 0)
    this.chartStatisticsService.setDocumentRevision(model.id!, 0)
    if (makeCurrent) this.activateWorkbook(model.id!)
    this.initializeWorkbookFormulas(model.id!)
    this.events.emit('WorkbookCreated', { workbookId: model.id! })
    return model
  }

  async createWorkbookAsync(input: WorkbookInput = {}, makeCurrent = true, options: SheetImageInputPreparationOptions = {}): Promise<WorkbookModel> {
    this.assertAlive()
    const controller = new AbortController(), cancel = () => controller.abort()
    this.workbookCreationTasks.add(controller)
    options.signal?.addEventListener('abort', cancel, { once: true })
    if (options.signal?.aborted) controller.abort()
    try {
      const prepared = await prepareWorkbookSheetImageInput({ ...input }, { ...options, signal: controller.signal,
        current: () => !this.disposed && (options.current?.() ?? true) })
      this.assertAlive()
      if (controller.signal.aborted) throw new DOMException('工作簿图片读取已取消。', 'AbortError')
      return this.createWorkbook(prepared, makeCurrent)
    } finally { options.signal?.removeEventListener('abort', cancel); this.workbookCreationTasks.delete(controller) }
  }

  async createDocumentAsync(input: DocumentInput = {}, makeCurrent = true, options: DocumentSnapshotPreparationOptions = {}): Promise<DocumentModel> {
    this.assertAlive()
    const controller = new AbortController(), cancel = () => controller.abort()
    this.documentCreationTasks.add(controller); options.signal?.addEventListener('abort', cancel, { once: true })
    if (options.signal?.aborted) controller.abort()
    try {
      const prepared = await prepareDocumentSnapshotInput(input, { ...options, owner: options.owner ?? controller, workerFactory: options.workerFactory ?? (() => this.createAuxiliaryWorker('documentSnapshot', input.id)), signal: controller.signal,
        current: () => !this.disposed && (options.current?.() ?? true) })
      this.assertAlive()
      if (controller.signal.aborted) throw new DOMException('文档快照打开已取消。', 'AbortError')
      if (options.current && !options.current()) throw new Error('文档快照打开上下文已失效。')
      return this.createDocument(prepared, makeCurrent)
    } finally { options.signal?.removeEventListener('abort', cancel); this.documentCreationTasks.delete(controller) }
  }

  createDocument(input: DocumentInput = {}, makeCurrent = true): DocumentModel {
    this.assertAlive()
    const model = documentFromInput(input)
    if (this.documents.has(model.id!)) throw new Error(`Document id already exists: ${model.id}`)
    this.assertContentUnitIdentity('document', model.id!)
    if (model.customXmlParts !== undefined) model.customXmlParts = validateDocumentCustomXmlParts(model.customXmlParts)
    assertDocumentCustomXmlBindings(model)
    this.documents.set(model.id!, model)
    this.documentRevisions.set(model.id!, 0)
    if (makeCurrent) this.activateDocument(model.id!)
    this.events.emit('DocCreated', { unitId: model.id!, documentId: model.id! })
    return model
  }

  activateWorkbook(id: string): void {
    this.assertAlive()
    this.assertContentUnitIdentity('workbook', id)
    const current = this.getWorkbookModel(id)
    if (!current) throw new Error(`Workbook not found: ${id}`)
    deactivatePdfUnit(this)
    if (this.workbookWindowSelection?.(id, this.activeWorksheetIdForView(current))) {
      this.publishSheetSelection(id, current.activeSheetId)
      return
    }
    if (this.editor.state.activeKind === OfficeKinds.Document && this.documentInput.clearMarks(this._activeDocumentId)) this.publishDocumentInputState(this._activeDocumentId)
    const activeSheetId = this.activeWorksheetIdForView(current)
    const model = current.activeSheetId === activeSheetId ? current : { ...current, activeSheetId }
    if (this._activeWorkbookId !== id && this.workbooks.has(this._activeWorkbookId)) this.workbooks.set(this._activeWorkbookId, this.editor.workbook.model)
    this._activeWorkbookId = id
    this.workbooks.set(id, model)
    const modified = this.editor.history.isDirty(id)
    if (this.editor.workbook.model !== model || model.modified !== modified) {
      this.replaceWorkbookModel(id, { ...model, modified }, false)
    }
    this.editor.setActiveKind('workbook')
    this.editor.history.activate(id)
    this.publishSheetSelection(id, model.activeSheetId)
  }

  activateDocument(id: string): void {
    this.assertAlive()
    this.assertContentUnitIdentity('document', id)
    const model = this.getDocumentModel(id)
    if (!model) throw new Error(`Document not found: ${id}`)
    deactivatePdfUnit(this)
    if (id !== this._activeDocumentId || this.editor.state.activeKind !== OfficeKinds.Document) {
      if (this.documentInput.clearMarks(this._activeDocumentId)) this.publishDocumentInputState(this._activeDocumentId)
      if (id !== this._activeDocumentId && this.documentInput.clearMarks(id)) this.publishDocumentInputState(id)
    }
    if (this._activeDocumentId !== id && this.documents.has(this._activeDocumentId)) this.documents.set(this._activeDocumentId, this.editor.document.model)
    this._activeDocumentId = id
    this.documents.set(id, model)
    this.editor.document.replace({ ...model, modified: this.editor.history.isDirty(id) })
    this.editor.setActiveKind('document')
    this.editor.history.activate(id)
  }

  setActiveKind(kind: OfficeKind): void {
    this.assertAlive()
    this.assertContentUnitIdentity(kind, kind === OfficeKinds.Workbook ? this._activeWorkbookId : this._activeDocumentId)
    deactivatePdfUnit(this)
    this.editor.setActiveKind(kind)
    this.editor.history.activate(kind === OfficeKinds.Workbook ? this._activeWorkbookId : this._activeDocumentId)
    if (kind === OfficeKinds.Workbook) this.publishSheetSelection(this._activeWorkbookId, this.editor.workbook.model.activeSheetId)
  }

  getWorkbook(id: string): WorkbookModel | undefined {
    return this.getWorkbookModel(id)
  }

  getDocument(id: string): DocumentModel | undefined {
    return this.getDocumentModel(id)
  }

  getSelection(): ApiRange | null {
    const selection = this.getSelectionState()
    return selection?.ranges[selection.activeRangeIndex] ?? null
  }

  getSelectionState(unitId = this._activeWorkbookId, sheetId?: string): ApiSheetSelection | null {
    const workbook = this.getWorkbookModel(unitId)
    if (!workbook) return null
    const sheet = workbook.sheets.find(item => item.id === (sheetId ?? workbook.activeSheetId))
    if (!sheet || sheet.visible === false || !canViewWorksheetProtection(sheet, this.currentUserId)) return null
    const saved = this.sheetSelections.get(unitId, sheet.id)
    const state = this.restrictSavedSheetSelection(workbook, sheet.id, this.selectionStateForSheet(workbook, sheet.id,
      saved ?? normalizeSheetSelection([{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }], sheet)))
    return this.apiSheetSelection(unitId, sheet.id, state)
  }

  getSelections(unitId = this._activeWorkbookId, sheetId?: string): ApiRange[] {
    return this.getSelectionState(unitId, sheetId)?.ranges ?? []
  }

  private commandSelectionRanges(unitId: string, sheetId: string): CellRange[] {
    const active = this.getSelection()
    return active?.unitId === unitId && active.sheetId === sheetId ? this.getSelections().map(range => ({
      startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn,
    })) : []
  }

  getSheetBorderFormatState(unitId: string, sheetId: string): SheetBorderFormatState {
    this.assertCanViewWorksheet(unitId, sheetId)
    return { ...(this.borderFormatStates.get(unitId)?.get(sheetId) ?? createSheetBorderFormatState()) }
  }

  setSelection(unitId: string, sheetId: string, range: ApiRange): void {
    this.executeCommandSync(SELECT_SHEET_RANGE_COMMAND, { unitId, sheetId, range })
  }

  setSelections(unitId: string, sheetId: string, ranges: readonly ApiRange[], options: SheetSelectionOptions = {}): void {
    this.executeCommandSync(SET_SHEET_SELECTIONS_OPERATION, { unitId, sheetId, ranges, options })
  }

  private applySelections(unitId: string, sheetId: string, ranges: readonly ApiRange[], options: SheetSelectionOptions): boolean {
    this.assertAlive()
    const workbook = this.getWorkbookModel(unitId)
    if (!workbook) throw new Error(`Workbook not found: ${unitId}`)
    if (!workbook.sheets.some((sheet) => sheet.id === sheetId)) throw new Error(`Worksheet not found: ${sheetId}`)
    this.assertCanViewWorksheet(unitId, sheetId)
    if (requireSheet(workbook, sheetId).visible === false) throw new Error('工作表已隐藏，请先取消隐藏再选择。')
    if (!Array.isArray(ranges)) throw new TypeError('选区必须是范围数组。')
    for (const range of ranges) if (!range || range.unitId !== undefined && range.unitId !== unitId || range.sheetId !== undefined && range.sheetId !== sheetId) {
      throw new Error('选区必须属于指定的工作簿和工作表。')
    }
    const requested = normalizeSheetSelection(ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow,
      startCol: range.startColumn, endCol: range.endColumn, ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) })), requireSheet(workbook, sheetId), options)
    const next = this.selectionStateForSheet(workbook, sheetId, requested)
    if (next.ranges.some(range => !canNativeRangeSelect(workbook, requireSheet(workbook, sheetId), {
      startRow: range.startRow, endRow: range.endRow, startCol: range.startCol, endCol: range.endCol,
    }))) throw new Error('工作表保护不允许选择此范围内的单元格。')
    const switched = unitId !== this._activeWorkbookId || workbook.activeSheetId !== sheetId || this.editor.state.activeKind !== OfficeKinds.Workbook
    // Complete the model operation's validation before publishing any selection state.
    const selectedInWindow = this.workbookWindowSelection?.(unitId, sheetId) === true
    if (!selectedInWindow && workbook.activeSheetId !== sheetId) {
      this.workbookSelectionPublicationDepth++
      try { this.applyWorkbookOperation(unitId, draft => { draft.activeSheetId = sheetId }) }
      finally { this.workbookSelectionPublicationDepth-- }
    }
    const changed = this.sheetSelections.set(unitId, sheetId, next)
    this.sheetSelections.setTabStart(unitId, sheetId)
    if (switched && !selectedInWindow) this.activateWorkbook(unitId)
    else if (switched) this.publishSheetSelection(unitId, sheetId)
    else if (changed) this.publishSheetSelection(unitId, sheetId)
    return changed || switched
  }

  private selectionStateForSheet(workbook: WorkbookModel, sheetId: string, state: SheetSelectionState): SheetSelectionState {
    const sheet = requireSheet(workbook, sheetId)
    const filtered = (workbook.tables ?? []).filter(table => table.sheetId === sheetId).flatMap(table => table.autoFilter?.filteredRows ?? [])
    return resolveVisibleSheetSelection(state, { ...sheet, rowCount: sheet.rowCount ?? 1_048_576, columnCount: sheet.columnCount ?? 16_384,
      filteredRows: sheet.autoFilter?.filteredRows }, filtered)
  }

  private restrictSavedSheetSelection(workbook: WorkbookModel, sheetId: string, state: SheetSelectionState): SheetSelectionState {
    const sheet = requireSheet(workbook, sheetId)
    const ranges = state.ranges.filter(range => canNativeRangeSelect(workbook, sheet, range))
    if (ranges.length === state.ranges.length) return state
    const primary = state.primary
    if (primary) {
      const index = ranges.findIndex(range => range.startRow <= primary.row && primary.row <= range.endRow
        && range.startCol <= primary.column && primary.column <= range.endCol)
      if (index !== -1) return normalizeSheetSelection(ranges, sheet, { primary, activeRangeIndex: index })
      if (!ranges.length) {
        const point = { startRow: primary.row, endRow: primary.row, startCol: primary.column, endCol: primary.column }
        if (canNativeRangeSelect(workbook, sheet, point)) return normalizeSheetSelection([point], sheet)
      }
    }
    return this.selectionStateForSheet(workbook, sheetId, normalizeSheetSelection(ranges, sheet))
  }

  private reconcileWorkbookSelections(unitId: string, workbook: WorkbookModel): void {
    this.sheetSelections.retainSheets(unitId, workbook.sheets.map(sheet => sheet.id))
    for (const sheet of workbook.sheets) {
      const saved = this.sheetSelections.get(unitId, sheet.id)
      if (saved) this.sheetSelections.set(unitId, sheet.id, this.restrictSavedSheetSelection(workbook, sheet.id, this.selectionStateForSheet(workbook, sheet.id, saved)))
    }
  }

  private apiSheetSelection(unitId: string, sheetId: string, state: SheetSelectionState): ApiSheetSelection {
    return { ranges: state.ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol,
      unitId, sheetId, ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) })), activeRangeIndex: state.activeRangeIndex,
      ...(state.primary ? { primary: { ...state.primary } } : {}) }
  }

  private activeWorksheetIdForView(workbook: WorkbookModel): string {
    const available = (sheet: WorkbookModel['sheets'][number]) => sheet.visible !== false && canViewWorksheetProtection(sheet, this.currentUserId)
    return workbook.sheets.find(sheet => sheet.id === workbook.activeSheetId && available(sheet))?.id
      ?? workbook.sheets.find(available)?.id ?? workbook.activeSheetId
  }

  private publishSheetSelection(unitId: string, sheetId: string, publishEvents = true): void {
    if (unitId !== this._activeWorkbookId || this.editor.state.activeKind !== OfficeKinds.Workbook
      || this.getWorkbookModel(unitId)?.activeSheetId !== sheetId) return
    if (this.editor.history.isApplying) { this.pendingSheetSelection = { unitId, sheetId }; return }
    const selection = this.getSelectionState(unitId, sheetId)
    const notification = { unitId, sheetId, selection }
    if (JSON.stringify(notification) === JSON.stringify(this.publishedSheetSelection)) return
    const publication = ++this.selectionPublication
    this.publishedSheetSelection = cloneModel(notification)
    const range = selection ? selection.ranges[selection.activeRangeIndex] : undefined
    this.editor.setSelection({
      startRow: range?.startRow ?? 0,
      startCol: range?.startColumn ?? 0,
      endRow: range?.endRow ?? 0,
      endCol: range?.endColumn ?? 0,
    })
    if (!selection || !publishEvents) return
    const legacyRange = range ? { ...range } : undefined
    const current = () => publication === this.selectionPublication && unitId === this._activeWorkbookId
      && this.editor.state.activeKind === OfficeKinds.Workbook && this.getWorkbookModel(unitId)?.activeSheetId === sheetId
    this.publishObserverEvent('SelectionsChanged', () => ({ workbookId: unitId, sheetId, selection: cloneModel(selection) }), current)
    if (legacyRange && current()) this.publishObserverEvent('SelectionChanged',
      () => ({ workbookId: unitId, sheetId, range: { ...legacyRange } }), current)
  }

  mutateWorkbook(
    id: string,
    commandId: string,
    label: string,
    update: (draft: WorkbookModel) => void,
    params: unknown = {},
  ): boolean {
    const event: ApiEventMap['BeforeCommandExecute'] = {
      id: commandId,
      params,
      unitId: id,
      kind: 'workbook',
    }
    this.events.emit('BeforeCommandExecute', event)
    if (event.cancel) throw new Error(`Command was canceled: ${commandId}`)
    const rangeEdit = rangeEditFromParams(params)
    if (rangeEdit) this.assertCanEditRange(id, rangeEdit.sheetId, rangeEdit.range)
    const changed = commandId.includes('.operation.')
      ? this.applyWorkbookOperation(id, update)
      : this.commitWorkbook(id, label, update)
    if (changed) this.publishObserverEvent('CommandExecuted', () => ({ id: commandId, params: cloneModel(params), unitId: id, kind: 'workbook' }))
    return changed
  }

  mutateDocument(
    id: string,
    commandId: string,
    label: string,
    update: (draft: DocumentModel) => void,
    params: unknown = {},
  ): boolean {
    const event: ApiEventMap['BeforeCommandExecute'] = {
      id: commandId,
      params,
      unitId: id,
      kind: 'document',
    }
    this.events.emit('BeforeCommandExecute', event)
    if (event.cancel) throw new Error(`Command was canceled: ${commandId}`)
    const changed = this.commitDocument(id, label, update)
    if (changed) this.publishObserverEvent('CommandExecuted', () => ({ id: commandId, params: cloneModel(params), unitId: id, kind: 'document' }))
    return changed
  }

  /** @internal Bounded mutation for the registered thread command; not a general authoring override. */
  commitSheetThread(id: string, scope: SheetThreadWriteScope, change: SheetCellThreadChange, assertCurrent: () => void): boolean {
    this.assertContentUnitIdentity('workbook', id)
    const current = this.getWorkbookModel(id)
    if (!current) throw new Error(`Workbook not found: ${id}`)
    const before = cloneModel(current), after = copyWorkbookFormulaClock(current, cloneModel(current)), user = this.currentUserId
    assertCurrent()
    this.assertSheetThreadWriteAllowed(id, scope)
    if (!applySheetCellThreadChange(after, scope.sheetId, scope.row, scope.col, user, change)) return false
    this.assertSheetCommentChanges(before, after)
    after.modified = true
    const assertOwner = (): void => {
      if (this.currentUserId !== user) throw new Error('评论历史的原操作者已更改。')
      this.assertContentReadAllowed(id)
    }
    let initial = true
    this.editor.history.execute(id, '编辑单元格线程评论', () => {
      assertOwner()
      this.assertContentWriteAllowed(id, after, initial ? scope : undefined)
      if (initial) {
        assertCurrent()
        this.replaceWorkbookModel(id, copyWorkbookFormulaClock(after, cloneModel(after)))
        initial = false
      } else this.replaceWorkbookHistorySnapshot(id, after)
    }, () => {
      assertOwner()
      this.assertContentWriteAllowed(id, before)
      this.replaceWorkbookHistorySnapshot(id, before)
    })
    return true
  }

  commitWorkbook(id: string, label: string, update: (draft: WorkbookModel) => void, options: boolean | WorkbookCommitOptions = false): boolean {
    return this.prepareWorkbookChange(id, label, update, options)?.publish() ?? false
  }

  /** Publish an already planned workbook through the ordinary normalization,
   * permission, revision, derived-state and history pipeline. The candidate is
   * cloned once at entry, so neither callers nor retained history share it. */
  commitWorkbookCandidate(id: string, label: string, candidate: WorkbookModel,
    options: boolean | WorkbookCommitOptions = false): boolean {
    if (!candidate || candidate.kind !== OfficeKinds.Workbook || candidate.id !== id) throw new TypeError('工作簿候选必须属于当前内容单元。')
    return this.prepareWorkbookChange(id, label, undefined, options, candidate)?.publish() ?? false
  }

  /** Shared publication for operations such as moving content between open
   * workbooks. Every participant goes through normal candidate preparation. */
  commitWorkbookCandidates(label: string, candidates: readonly LinkedWorkbookCandidate[]): boolean {
    const captured = this.captureLinkedWorkbookCandidates(candidates)
    const plans = captured.flatMap(input => {
      const plan = this.prepareWorkbookChange(input.unitId, label, undefined, input.options ?? false, input.candidate)
      return plan ? [plan] : []
    })
    for (const input of captured) input.options.assertCurrent()
    return this.publishLinkedWorkbookChanges(label, plans)
  }

  async commitWorkbookCandidatesAsync(label: string, candidates: readonly LinkedWorkbookCandidate[]): Promise<boolean> {
    const captured = this.captureLinkedWorkbookCandidates(candidates)
    const plans: PreparedWorkbookChange[] = []
    try {
      for (const input of captured) {
        const plan = await this.prepareWorkbookChangeAsync(input.unitId, label, draft => {
          for (const key of Object.keys(draft)) if (!Object.hasOwn(input.candidate, key)) Reflect.deleteProperty(draft, key)
          Object.assign(draft, cloneModel(input.candidate))
          copyNativeAxisPlan(input.candidate, draft); copyNativeEditableRangeTransition(input.candidate, draft)
        }, input.options)
        if (plan) plans.push(plan)
      }
      for (const plan of plans) { await plan.calculate(); await plan.preparePublication() }
      for (const input of captured) input.options.assertCurrent()
      return this.publishLinkedWorkbookChanges(label, plans)
    } catch (error) { for (const plan of plans) plan.cancelCalculation(error); throw error }
    finally { for (const plan of plans) plan.cancelCalculation() }
  }

  private captureLinkedWorkbookCandidates(candidates: readonly LinkedWorkbookCandidate[]) {
    this.assertAlive()
    if (!Array.isArray(candidates) || candidates.length < 2 || candidates.length > 100
      || candidates.some(input => !input || typeof input.unitId !== 'string' || !input.candidate
        || input.candidate.kind !== OfficeKinds.Workbook || input.candidate.id !== input.unitId || input.options && 'amend' in input.options)
      || new Set(candidates.map(input => input.unitId)).size !== candidates.length) throw new TypeError('联合提交需要不同工作簿的完整候选，不能合并单簿历史。')
    const userId = this.currentUserId, region = this.regionalSettings.region.value
    const captured = candidates.map(input => {
      const model = this.getWorkbookModel(input.unitId), revision = this.getWorkbookRevision(input.unitId)
      const savepoint = this.editor.history.captureSavepoint(input.unitId), original = { ...input.options }
      const assertCurrent = () => {
        this.assertAlive(); original.assertCurrent?.()
        const latest = this.editor.history.captureSavepoint(input.unitId)
        if (this.getWorkbookModel(input.unitId) !== model || this.getWorkbookRevision(input.unitId) !== revision
          || latest.revision !== savepoint.revision || latest.generation !== savepoint.generation
          || this.currentUserId !== userId || this.regionalSettings.region.value !== region) throw new Error('联合候选准备期间工作簿、用户或历史已更改。')
      }
      const candidate = copyWorkbookFormulaClock(input.candidate, cloneModel(input.candidate))
      copyNativeAxisPlan(input.candidate, candidate); copyNativeEditableRangeTransition(input.candidate, candidate)
      return { unitId: input.unitId, candidate, options: { ...original,
        expectedRevision: original.expectedRevision ?? revision, expectedHistoryGeneration: original.expectedHistoryGeneration ?? savepoint.generation, assertCurrent } }
    })
    return captured.map(input => ({ ...input, options: { ...input.options, assertPublicationCurrent: () => {
      input.options.assertPublicationCurrent?.()
      for (const participant of captured) participant.options.assertCurrent()
    } } }))
  }

  private publishLinkedWorkbookChanges(label: string, plans: readonly PreparedWorkbookChange[]): boolean {
    if (!plans.length) return false
    if (plans.length === 1) return plans[0]!.publish()
    const changes: LinkedHistoryChange[] = [], callbacks = new Map<string, (receipt: HistorySavepoint) => void>()
    for (const plan of plans) plan.publish((change, completed) => { changes.push(change); callbacks.set(change.unitId, completed) })
    if (!changes.length) return false
    if (changes.length === 1) return plans.find(plan => plan.candidate.id === changes[0]!.unitId)!.publish()
    const receipts = this.editor.history.executeLinked(label, changes)
    for (const receipt of receipts) callbacks.get(receipt.unitId)?.(receipt)
    return true
  }

  /** Prepare formula and report dependencies before publishing one history entry. */
  async commitWorkbookAsync(id: string, label: string, update: (draft: WorkbookModel) => void,
    options: boolean | WorkbookCommitOptions = false): Promise<boolean> {
    const plan = await this.prepareWorkbookChangeAsync(id, label, update, options)
    if (!plan) return false
    try { await plan.calculate(); await plan.preparePublication(); return plan.publish() }
    catch (error) { plan.cancelCalculation(error); throw error }
    finally { plan.cancelCalculation() }
  }

  async commitChartChange(id: string, label: string, chartId: string, update: (draft: WorkbookModel) => void,
    authoring: ChartAuthoringPlan, assertHostCurrent?: () => void, options: boolean | WorkbookCommitOptions = false,
    retainedReadBytes = 0): Promise<boolean> {
    if (!Number.isSafeInteger(retainedReadBytes) || retainedReadBytes < 0) throw new TypeError('图表来源保留内存预算无效。')
    this.assertAlive()
    this.assertContentUnitIdentity('workbook', id)
    const userId = this.currentUserId, savepoint = this.editor.history.captureSavepoint(id)
    // Prepare source-free configuration and the normal formula/filter candidate
    // first. No chart source arrays are allocated by this synchronous mutator.
    const plan = await this.prepareWorkbookChangeAsync(id, label, update, options)
    if (!plan) return false
    try {
    await plan.calculate()
    const seed = requireChart(plan.candidate, chartId)
    const captured = this.getWorkbookModel(id)!, previous = captured.charts?.find(chart => chart.id === chartId)
    const assertOwner = (): void => {
      plan.assertCurrent()
      this.assertAlive()
      assertHostCurrent?.()
      const current = this.getWorkbookModel(id), latestSavepoint = this.editor.history.captureSavepoint(id)
      if (!current || current !== captured || this.currentUserId !== userId || this.getWorkbookRevision(id) !== plan.baseRevision
        || previous && current.charts?.find(chart => chart.id === chartId) !== previous
        || latestSavepoint.revision !== savepoint.revision || latestSavepoint.generation !== savepoint.generation) {
        throw new ComputeError('COMPUTE_STALE_RESULT', '图表准备期间工作簿、用户或内容历史已更新')
      }
      this.assertCanEditWorksheet(id, seed.sheetId)
    }
    const guardContext = { signal: plan.signal, assertCurrent: assertOwner }
    const previousGuard = previous ? await prepareChartReadPermissionGuard(captured, previous, userId, guardContext) : undefined
    const retainedPermissionBytes = retainedReadBytes + (previousGuard?.estimatedBytes ?? 0) + plan.candidate.sheets.length * 256
    const memoryBudgetBytes = chartPreparationBudget({}) - retainedPermissionBytes
    if (memoryBudgetBytes <= 0) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '图表权限来源占用了候选准备预算。')
    const seedGuard = await prepareChartReadPermissionGuard(plan.candidate, seed, userId, { ...guardContext, memoryBudgetBytes })
    // Reference formulas and source values belong to the candidate; existing
    // worksheet/range permissions are always refreshed from the live owner.
    const permissionWorkbook: WorkbookModel = { ...plan.candidate, sheets: plan.candidate.sheets.map(sheet => ({ ...sheet })) }
    const assertCurrent = (): void => {
      assertOwner(); previousGuard?.assertAllowed(); seedGuard.assertAllowed()
      for (const sheet of permissionWorkbook.sheets) {
        const live = captured.sheets.find(owner => owner.id === sheet.id)
        if (live) { sheet.worksheetProtection = live.worksheetProtection; sheet.rangeProtectionRules = live.rangeProtectionRules }
      }
      assertChartReadPermission(permissionWorkbook, seed, userId, seedGuard.nativeSourceTrace)
    }
    assertCurrent()
    const chart = await this.chartStatisticsService.requestAuthoredCandidate(plan.candidate, seed,
      { documentId: id, modelRevision: plan.baseRevision, userId, priority: 'interactive', assertCurrent,
        signal: plan.signal, timeoutMs: plan.remainingTimeoutMs(), memoryBudgetBytes,
        nativeSourceTrace: seedGuard.nativeSourceTrace }, authoring).promise
    assertCurrent()
    // Check complete content equivalence once at publication, rather than
    // serializing the whole workbook at each cooperative preparation boundary.
    plan.assertCurrent()
    if (chart.id !== seed.id || chart.sheetId !== seed.sheetId || chart.revision !== seed.revision) {
      throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '图表准备结果与候选身份不匹配')
    }
    Object.assign(seed, cloneModel(chart))
    publishChartImageResourceCandidate(plan.candidate, seed)
    assertHostCurrent?.()
    await plan.preparePublication()
    return plan.publish()
    } catch (error) { plan.cancelCalculation(error); throw error }
    finally { plan.cancelCalculation() }
  }

  async commitWorkbookWithValidation(id: string, label: string, update: (draft: WorkbookModel) => void,
    validate: (candidate: WorkbookModel, context: { baseRevision: number; assertCurrent(): void; signal?: AbortSignal; timeoutMs?: number }) => Promise<void>,
    options: boolean | WorkbookCommitOptions = false): Promise<boolean> {
    const plan = await this.prepareWorkbookChangeAsync(id, label, update, options)
    if (!plan) return false
    try {
    await plan.calculate()
    const candidateSignature = JSON.stringify(plan.candidate)
    await validate(plan.candidate, { baseRevision: plan.baseRevision, assertCurrent: () => plan.assertCurrent(),
      signal: plan.signal, timeoutMs: plan.remainingTimeoutMs() })
    if (JSON.stringify(plan.candidate) !== candidateSignature) throw new Error('异步校验修改了工作簿候选，请重新准备编辑。')
    await plan.preparePublication()
    return plan.publish()
    } catch (error) { plan.cancelCalculation(error); throw error }
    finally { plan.cancelCalculation() }
  }

  private async prepareWorkbookChangeAsync(id: string, label: string, update: (draft: WorkbookModel) => void,
    options: boolean | WorkbookCommitOptions): Promise<PreparedWorkbookChange | undefined> {
    this.assertAlive(); this.assertContentWriteAllowed(id); this.assertContentUnitIdentity('workbook', id)
    const current = this.getWorkbookModel(id)
    if (!current) throw new Error(`Workbook not found: ${id}`)
    const revision = this.getWorkbookRevision(id), savepoint = this.editor.history.captureSavepoint(id),
      userId = this.currentUserId, region = this.regionalSettings.region.value
    const lifecycle = workbookTaskLifecycle(typeof options === 'boolean' ? {} : options, () => {
      this.assertAlive()
      if (typeof options !== 'boolean') options.assertCurrent?.()
      const history = this.editor.history.captureSavepoint(id)
      if (this.getWorkbookModel(id) !== current || this.getWorkbookRevision(id) !== revision || history.revision !== savepoint.revision
        || history.generation !== savepoint.generation || this.currentUserId !== userId || this.regionalSettings.region.value !== region) {
        throw new ComputeError('COMPUTE_STALE_RESULT', '快照准备期间工作簿、历史、用户或区域已更改')
      }
    })
    try {
      const before = await cloneWorkbookModelAsync(current, { check: lifecycle.check })
      const after = await cloneWorkbookModelAsync(current, { check: lifecycle.check })
      lifecycle.check()
      const plan = this.prepareWorkbookChange(id, label, update, options, undefined, true, { before, after, check: lifecycle.check })
      if (!plan) { lifecycle.dispose(); return undefined }
      const cancel = plan.cancelCalculation
      plan.cancelCalculation = error => { cancel(error); if (error !== undefined) lifecycle.cancel(error); lifecycle.dispose() }
      return plan
    } catch (error) { lifecycle.cancel(error); lifecycle.dispose(); throw error }
  }

  private prepareWorkbookChange(id: string, label: string, update: ((draft: WorkbookModel) => void) | undefined,
    options: boolean | WorkbookCommitOptions, preparedCandidate?: WorkbookModel, asynchronousPreparation = false,
    preparedSnapshots?: { before: WorkbookModel; after: WorkbookModel; check(): void }): PreparedWorkbookChange | undefined {
    this.assertAlive()
    this.assertContentWriteAllowed(id)
    this.assertContentUnitIdentity('workbook', id)
    const current = this.getWorkbookModel(id)
    if (!current) throw new Error(`Workbook not found: ${id}`)
    const baseRevision = this.getWorkbookRevision(id), baseSavepoint = this.editor.history.captureSavepoint(id),
      historyOwner = this.editor.history.units[id], userId = this.currentUserId, region = this.regionalSettings.region.value
    if (typeof options !== 'boolean') {
      options.assertCurrent?.()
      if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '工作簿准备已取消')
      if (options.expectedRevision !== undefined && (!Number.isSafeInteger(options.expectedRevision) || options.expectedRevision < 0)) throw new TypeError('工作簿版本无效。')
      if (options.expectedHistoryGeneration !== undefined && (!Number.isSafeInteger(options.expectedHistoryGeneration) || options.expectedHistoryGeneration <= 0)) throw new TypeError('工作簿历史版本无效。')
      if (options.expectedRevision !== undefined && options.expectedRevision !== baseRevision
        || options.expectedHistoryGeneration !== undefined && options.expectedHistoryGeneration !== baseSavepoint.generation) throw new Error('工作簿内容或历史已更改，请重新执行。')
      if (options.amend && !this.editor.history.canAmend(id, options.amend)) return undefined
    }
    if (preparedCandidate !== undefined && (!preparedCandidate || preparedCandidate.kind !== OfficeKinds.Workbook || preparedCandidate.id !== id)) {
      throw new TypeError('工作簿候选必须属于当前内容单元。')
    }
    const before = preparedSnapshots?.before ?? cloneModel(current)
    const after = copyWorkbookFormulaClock(preparedCandidate ?? current, preparedSnapshots?.after ?? cloneModel(preparedCandidate ?? current))
    if (preparedCandidate) { copyNativeAxisPlan(preparedCandidate, after); copyNativeEditableRangeTransition(preparedCandidate, after) }
    const explicitRecalculate = typeof options === 'boolean' ? options : options.recalculate === true
    const updateCandidate = () => update?.(after)
    if (asynchronousPreparation) withDeferredPivotRendering(after, updateCandidate)
    else updateCandidate()
    // Capture the command's checked author transform before style/cache
    // normalization changes its complete candidate signature.
    const nativeAxisHistory = isAuthorizedNativeAxisPlan(before, after) ? before : undefined
    if (equivalentModelData(before, after)) {
      if (explicitRecalculate) this.scheduleWorkbookFormulas(id, before, true)
      return undefined
    }
    if (after.watermark !== undefined) after.watermark = normalizeSheetWatermark(after.watermark)
    if (after.printSettings !== undefined) after.printSettings = normalizeSheetPrintSettings(after.printSettings)
    for (const sheet of after.sheets) {
      const shapes = sheetShapesFromInput(sheet, sheet.id)
      if (shapes !== undefined) sheet.shapes = shapes
    }
    for (const table of after.tables ?? []) if (table.totalsRowSource) normalizeSheetTableTotalsRowSource(table.totalsRowSource, table)
    hydrateSheetTableTotalsStyleDependencies(after)
    const removedReportResource = (['pivotTables', 'charts', 'tables'] as const).some(key => {
      const surviving = new Set((after[key] ?? []).map(resource => resource.id))
      return (before[key] ?? []).some(resource => !surviving.has(resource.id))
    })
    if (removedReportResource) reconcileSlicerConnectionResources(before, after)
    normalizeSlicerCaches(after)
    const synchronizeReports = () => {
      synchronizeSlicerSelections(after, before)
      synchronizeLinkedPivotChartReports(before, after)
    }
    if (asynchronousPreparation) withDeferredPivotRendering(after, synchronizeReports)
    else synchronizeReports()
    invalidateStaleOwnedPivotReports(before, after)
    for (const source of [before, after]) for (const control of source.slicers ?? []) {
      const peer = (source === before ? after : before).slicers?.find(view => view.id === control.id)
      if (!equivalentModelData(control, peer)) assertSlicerViewPermission(source, control, this.currentUserId, true)
    }
    const validateNormalizedCandidate = (): void => {
      assertWorkbookConditionalFormatBudget(after.sheets)
      if (nativeAxisHistory) authorizeNativeAxisPlan(before, after)
      assertNativeWorkbookChanges(before, after, false, this.nativeEditableRangeAccess(id))
      assertWorksheetProtectionChanges(before, after, this.currentUserId)
      assertWorkbookProtectionCapabilityChanges(this, before, after)
      assertRangeProtectionChanges(before, after, this.currentUserId)
      this.assertChartHostChanges(before, after)
      this.assertSheetCommentChanges(before, after)
    }
    if (!asynchronousPreparation) {
      refreshWorkbookCellStyles(after, before, typeof options === 'boolean' || options.preserveStyleInheritance !== true, this.regionalSettings.region.value)
      validateNormalizedCandidate()
    }
    if (!asynchronousPreparation && equivalentModelData(before, after)) {
      if (explicitRecalculate) this.scheduleWorkbookFormulas(id, before, true)
      return undefined
    }
    const automatic = before.calculationMode !== 'manual' || after.calculationMode !== 'manual'
    const shouldRecalculate = typeof options === 'boolean' ? options || automatic : options.recalculate ?? automatic
    let recalculated = after
    let preparedCalculation: FormulaRecalculationCandidate | undefined
    let preparedCalculationCurrent: (() => void) | undefined
    let preparationComplete = false
    let normalizationNoop = false
    let initialSnapshot: WorkbookModel | undefined
    let taskLifecycle: ReturnType<typeof workbookTaskLifecycle> | undefined
    let preparedLifecycle: { context: WorkbookFormulaContext; generation: number; ended: boolean } | undefined
    const finishPreparedCalculation = (status: 'applied' | 'cancelled' | 'failed', error?: ComputeError): void => {
      if (!preparedLifecycle || preparedLifecycle.ended || this.disposed) return
      preparedLifecycle.ended = true
      const { context, generation } = preparedLifecycle
      this.publishObserverEvent('FormulaCalculationEnded', () => ({ unitId: id, modelRevision: context.modelRevision,
        generation, status, ...(error ? { error: error.toJSON() } : {}) }))
    }
    const cancelCalculation = (error?: unknown): void => {
      taskLifecycle?.cancel(error ?? new ComputeError('COMPUTE_CANCELLED', '工作簿准备已结束'))
      taskLifecycle?.dispose()
      const failure = error === undefined ? undefined : normalizeComputeError(error)
      const cancelled = !failure || failure.code === 'COMPUTE_CANCELLED' || failure.code === 'COMPUTE_STALE_RESULT' || failure.code === 'COMPUTE_DISPOSED'
      finishPreparedCalculation(cancelled ? 'cancelled' : 'failed', cancelled ? undefined : failure)
    }
    if (!asynchronousPreparation) this.refreshWorkbookDerivedState(recalculated, before)
    recalculated.id = id
    this.assertContentWriteAllowed(id, recalculated)
    if (equivalentModelData(before, recalculated)) return undefined
    if (!asynchronousPreparation) recalculated.modified = true
    const single = typeof options === 'boolean' ? undefined : options.selection
    const currentSelection = this.getSelectionState(id, current.activeSheetId)
    const selectedSheetId = current.activeSheetId
    const defaultSelections = currentSelection && recalculated.sheets.some(sheet => sheet.id === selectedSheetId)
      ? { sheetId: selectedSheetId, before: currentSelection, after: this.apiSheetSelection(id, selectedSheetId,
        this.selectionStateForSheet(recalculated, selectedSheetId, {
          ranges: currentSelection.ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn,
            endCol: range.endColumn, ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) })),
          activeRangeIndex: currentSelection.activeRangeIndex, primary: currentSelection.primary,
        })) }
      : undefined
    const historySelection = typeof options === 'boolean' ? undefined : options.selections ?? (single ? { sheetId: single.sheetId,
      before: { ranges: single.before ? [{ ...single.before }] : [], activeRangeIndex: single.before ? 0 : -1 },
      after: { ranges: [{ ...single.after }], activeRangeIndex: 0 } } : undefined)
    const selectedHistory = historySelection ?? defaultSelections
    const selectionSnapshot = selectedHistory ? cloneModel(selectedHistory) : undefined
    if (selectionSnapshot) {
      for (const [model, state] of [[before, selectionSnapshot.before], [recalculated, selectionSnapshot.after]] as const) {
        for (const range of state.ranges) if (range.unitId !== undefined && range.unitId !== id || range.sheetId !== undefined && range.sheetId !== selectionSnapshot.sheetId) {
          throw new Error('历史选区必须属于目标工作簿和工作表。')
        }
        normalizeSheetSelection(state.ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn,
          ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) })), requireSheet(model, selectionSnapshot.sheetId), state)
      }
    }
    const restoreSelection = (state: ApiSheetSelection): void => {
      const model = this.getWorkbookModel(id)
      if (selectionSnapshot && model?.sheets.some(sheet => sheet.id === selectionSnapshot.sheetId)) {
        const normalized = normalizeSheetSelection(state.ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow,
          startCol: range.startColumn, endCol: range.endColumn, ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) })),
          requireSheet(model, selectionSnapshot.sheetId), state)
        this.sheetSelections.set(id, selectionSnapshot.sheetId, this.selectionStateForSheet(model, selectionSnapshot.sheetId, normalized))
      }
      if (id === this._activeWorkbookId && model) this.publishSheetSelection(id, model.activeSheetId)
    }
    const assertOwnerCurrent = (): void => {
      preparedSnapshots?.check()
      this.assertAlive()
      if (typeof options !== 'boolean') {
        options.assertCurrent?.()
        if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '工作簿准备已取消')
      }
      const latest = this.getWorkbookModel(id)
      const latestSavepoint = this.editor.history.captureSavepoint(id)
      if (!latest || this.getWorkbookRevision(id) !== baseRevision
        || latestSavepoint.revision !== baseSavepoint.revision || latestSavepoint.generation !== baseSavepoint.generation
        || this.editor.history.units[id] !== historyOwner || this.currentUserId !== userId || this.regionalSettings.region.value !== region) {
        throw new ComputeError('COMPUTE_STALE_RESULT', '准备编辑期间工作簿、历史宿主、用户或区域已更改')
      }
    }
    const assertCurrent = (): void => { if (taskLifecycle) taskLifecycle.check(); else assertOwnerCurrent() }
    const assertPublicationCurrent = (): void => {
      assertCurrent()
      if (typeof options !== 'boolean') options.assertPublicationCurrent?.()
      if (!equivalentModelData(before, this.getWorkbookModel(id), ['modified', 'activeSheetId'])) {
        throw new ComputeError('COMPUTE_STALE_RESULT', '准备编辑期间工作簿内容已更改')
      }
    }
    return { get candidate() { return recalculated }, baseRevision, assertCurrent, cancelCalculation,
      get signal() { return taskLifecycle?.signal }, remainingTimeoutMs: () => taskLifecycle?.remainingTimeoutMs(), calculate: async () => {
      assertCurrent()
      if (preparationComplete) return
      taskLifecycle ??= workbookTaskLifecycle(typeof options === 'boolean' ? {} : options, assertOwnerCurrent)
      try {
      if (asynchronousPreparation) {
        await refreshWorkbookCellStylesAsync(after, before, typeof options === 'boolean' || options.preserveStyleInheritance !== true,
          region, { check: assertCurrent })
        validateNormalizedCandidate()
        if (equivalentModelData(before, after)) { normalizationNoop = true; preparationComplete = true; return }
        if (shouldRecalculate) this.refreshWorkbookDerivedState(recalculated, before)
      }
      const calculateFormulas = async (previous: WorkbookModel) => {
        if (!shouldRecalculate) return
        if (!preparedLifecycle) {
          const context = this.captureWorkbookFormulaContext(id), generation = this.formulaCoordinator.nextGeneration(id)
          preparedLifecycle = { context, generation, ended: false }
          this.publishObserverEvent('FormulaCalculationStarted', () => ({ unitId: id, modelRevision: context.modelRevision, generation,
            forceCalculation: explicitRecalculate }))
        }
        const { context, generation } = preparedLifecycle
        const prepared = await this.prepareWorkbookCandidate(recalculated, { previous, recalculate: true,
          expectedRevision: baseRevision, expectedHistoryGeneration: baseSavepoint.generation, assertCurrent,
          signal: taskLifecycle!.signal, timeoutMs: taskLifecycle!.remainingTimeoutMs(),
          onProgress: progress => {
            if (preparedLifecycle?.ended || !this.workbookFormulaContextCurrent(context)) return
            if (typeof options !== 'boolean') options.onFormulaProgress?.(progress)
            this.publishObserverEvent('FormulaCalculationProgress', () => ({ unitId: id, modelRevision: context.modelRevision,
              generation, progress: cloneModel(progress) }))
          } })
        prepared.assertCurrent(); recalculated = prepared.workbook
        invalidateStaleOwnedPivotReports(previous, recalculated)
        preparedCalculation = prepared.calculation; preparedCalculationCurrent = prepared.assertCurrent
      }
      await calculateFormulas(before)
      if (asynchronousPreparation) {
        let previous = before
        const reportCount = (recalculated.pivotTables?.length ?? 0) + (recalculated.charts?.filter(chart => chart.ownedPivot).length ?? 0)
        // Acyclic report chains need at most one pass per report. The extra
        // pass detects formula/report cycles without publishing stale caches.
        for (let pass = 0; pass <= reportCount; pass++) {
          assertCurrent()
          if (!pendingPivotReports(previous, recalculated).length) break
          if (pass === reportCount) throw new ComputeError('COMPUTE_INVALID_INPUT', '透视报告与公式数据源存在未收敛的循环依赖')
          const sourceBefore = copyWorkbookFormulaClock(recalculated, cloneModel(recalculated))
          await prepareCandidatePivotReports(recalculated, previous, this.computeClient, { documentId: id, modelRevision: baseRevision,
            userId, assertCurrent, signal: taskLifecycle!.signal, timeoutMs: taskLifecycle!.remainingTimeoutMs(),
            onProgress: typeof options === 'boolean' ? undefined : options.onPivotProgress })
          previous = sourceBefore
          await calculateFormulas(sourceBefore)
        }
      }
      assertCurrent()
      this.refreshWorkbookDerivedState(recalculated, before)
      recalculated.modified = true
      this.assertContentWriteAllowed(id, recalculated)
      preparationComplete = true
      } catch (error) {
        let failure = error
        try { taskLifecycle?.check() } catch (currentError) { failure = currentError }
        cancelCalculation(failure); throw failure
      }
    }, preparePublication: async () => {
      assertCurrent()
      if (!asynchronousPreparation || normalizationNoop) return
      if (!preparationComplete) throw new Error('工作簿依赖尚未完成准备。')
      initialSnapshot = copyWorkbookFormulaClock(recalculated, await cloneWorkbookModelAsync(recalculated, { check: assertCurrent }))
      if (typeof options === 'boolean' || options.prepareAsyncView !== false) await prepareWorkbookViewPublication(initialSnapshot,
        { unitId: id, modelRevision: baseRevision + 1, region }, { check: assertCurrent })
      assertCurrent()
    }, publish: (collect) => {
      assertPublicationCurrent()
      if (asynchronousPreparation && !preparationComplete) throw new Error('工作簿依赖尚未完成准备。')
      if (normalizationNoop) { if (explicitRecalculate) this.scheduleWorkbookFormulas(id, before, true); return false }
      if (asynchronousPreparation && !initialSnapshot) throw new Error('工作簿发布快照尚未完成准备。')
      preparedCalculationCurrent?.()
      if (typeof options !== 'boolean' && options.prepareView) {
        const viewPreparation: unknown = options.prepareView(cloneModel(recalculated))
        if (viewPreparation && (typeof viewPreparation === 'object' || typeof viewPreparation === 'function')
          && typeof Reflect.get(viewPreparation, 'then') === 'function') {
          void Promise.resolve(viewPreparation).catch(() => undefined)
          throw new TypeError('prepareView 必须同步完成；异步视图准备请使用提交校验接口。')
        }
      }
      assertPublicationCurrent()
      const latest = this.getWorkbookModel(id)!
      const retainActiveSheet = recalculated.activeSheetId === before.activeSheetId
      if (retainActiveSheet) recalculated.activeSheetId = latest.activeSheetId
      if (initialSnapshot && retainActiveSheet) initialSnapshot.activeSheetId = latest.activeSheetId
      let initial = true
      let publishedRevision = -1
      const redo = (snapshot: WorkbookModel = recalculated, first = initial): void => {
        if (first) {
          assertPublicationCurrent()
          const latest = this.getWorkbookModel(id)
          if (!latest) throw new Error(`Workbook not found: ${id}`)
          this.assertChartHostChanges(latest, snapshot)
          const publication = initialSnapshot ?? copyWorkbookFormulaClock(recalculated, cloneModel(snapshot))
          initialSnapshot = undefined
          this.replaceWorkbookModel(id, publication, !selectionSnapshot); initial = false
          publishedRevision = this.getWorkbookRevision(id)
        }
        else this.replaceWorkbookHistorySnapshot(id, snapshot, !selectionSnapshot, retainActiveSheet, nativeAxisHistory)
        if (selectionSnapshot) restoreSelection(selectionSnapshot.after)
      }
      const undo = (snapshot: WorkbookModel = before): void => {
        this.replaceWorkbookHistorySnapshot(id, snapshot, !selectionSnapshot, retainActiveSheet, nativeAxisHistory)
        if (selectionSnapshot) restoreSelection(selectionSnapshot.before)
      }
      const completed = (committed: HistorySavepoint): void => {
        publishWorkbookSparklineChanges(this, before, recalculated)
        if (typeof options !== 'boolean' && options.onHistoryCommitted) {
          try { options.onHistoryCommitted(committed) }
          catch (error) {
            const failure: ApiEventMap['EventListenerError'] = { eventName: 'CommandExecuted', error }
            this.eventListenerErrors.push(failure)
            this.publishObserverEvent('EventListenerError', () => ({ ...failure }))
            if (this.eventListenerErrors.length > 50) this.eventListenerErrors.splice(0, this.eventListenerErrors.length - 50)
          }
        }
        if (shouldRecalculate) {
          if (preparedCalculation && this.getWorkbookRevision(id) === publishedRevision) {
            const generation = preparedLifecycle?.generation ?? this.formulaCoordinator.nextGeneration(id)
            this.formulaTasks.set(id, { generation, modelRevision: publishedRevision, status: 'applied',
              forceCalculation: explicitRecalculate, requestId: preparedCalculation.requestId })
            const calculation = preparedCalculation
            this.cacheWorkbookFormulaGraph({ documentId: id, modelRevision: publishedRevision, history: committed,
              historyOwner: historyOwner!, userId, region, customFunctionGeneration: this.formulaFunctions.generation }, calculation.graph)
            this.publishObserverEvent('FormulaCalculationResultApplied', () => ({ unitId: id, baseRevision, modelRevision: publishedRevision,
              historyGeneration: committed!.generation, generation, requestId: calculation.requestId,
              recalculatedCells: cloneModel(calculation.recalculatedCells), diagnostics: cloneModel(calculation.diagnostics), metrics: { ...calculation.metrics },
              ...captureFormulaCalculationResult(calculation.workbook, calculation.recalculatedCells, before) }))
            this.publishWorkbookFormulaDependencyTrees(id, publishedRevision, generation)
            finishPreparedCalculation('applied')
          } else if (!preparationComplete) this.scheduleWorkbookFormulas(id, this.getWorkbookRevision(id) === publishedRevision ? before : undefined, explicitRecalculate)
          else finishPreparedCalculation('applied')
        }
      }
      if (collect) {
        if (typeof options !== 'boolean' && options.amend) throw new Error('联合历史不能合并单个文档的历史记录。')
        const callbacks = createWorkbookSnapshotHistory(before, recalculated, (snapshot, direction) => {
          if (direction === 'undo') undo(snapshot); else redo(snapshot, direction === 'initial')
        })
        collect({ unitId: id, callbacks, prepare: direction => {
          if (direction === 'initial') { assertPublicationCurrent(); preparedCalculationCurrent?.() }
          const snapshot = workbookSnapshotHistoryModel(callbacks, direction)
          this.assertContentWriteAllowed(id, snapshot)
          const next = direction === 'initial' ? copyWorkbookFormulaClock(snapshot, cloneModel(initialSnapshot ?? snapshot))
            : this.prepareWorkbookHistorySnapshot(id, snapshot, retainActiveSheet, nativeAxisHistory)
          const selection = direction === 'undo' ? selectionSnapshot?.before : selectionSnapshot?.after
          const publication = this.prepareWorkbookModelPublication(id, next, !selectionSnapshot, selectionSnapshot?.sheetId, selection)
          return { check: () => {
            if (direction === 'initial') { assertPublicationCurrent(); preparedCalculationCurrent?.() }
            else this.prepareWorkbookHistorySnapshot(id, snapshot, retainActiveSheet, nativeAxisHistory)
            this.assertContentWriteAllowed(id, snapshot)
            publication.check?.()
          }, commit: () => {
            publication.commit()
            publishedRevision = this.getWorkbookRevision(id)
          }, rollback: publication.rollback }
        } }, completed)
        return true
      }
      const amendment = typeof options === 'boolean' ? undefined : options.amend
      let committed: HistorySavepoint | undefined
      if (amendment) {
        const callbacks = prepareWorkbookSnapshotHistoryAmend(this.editor.history.units[id]!.undo.at(-1)!, recalculated, redo)
        committed = this.editor.history.amendWithReceipt(id, amendment, label, callbacks.redo, callbacks)
      } else {
        const callbacks = createWorkbookSnapshotHistory(before, recalculated, (snapshot, direction) => {
          if (direction === 'undo') undo(snapshot); else redo(snapshot, direction === 'initial')
        })
        committed = this.editor.history.execute(id, label, callbacks.redo, callbacks.undo)
      }
      if (!committed) return false
      completed(committed)
      return true
    } }
  }

  commitDocument(id: string, label: string, update: (draft: DocumentModel) => void): boolean {
    return this.commitDocumentTransaction(id, label, update, false)
  }

  commitDocumentPermissionRules(id: string, rules: DocumentModel['permissionRules']): boolean {
    if (this.currentUserId !== this.permissionAdminUserId) throw new Error('Only the document permission administrator can update permission rules')
    return this.commitDocumentTransaction(id, 'Set document permission rules', (model) => {
      const next = rules ?? []
      validateDocumentPermissionRules(next)
      model.permissionRules = next.map(rule => ({ ...rule, userIds: [...rule.userIds],
        ...(rule.exceptUserIds === undefined ? {} : { exceptUserIds: [...rule.exceptUserIds] }) }))
    }, true)
  }

  private commitDocumentTransaction(id: string, label: string, update: (draft: DocumentModel) => void, permissionAdminCommand: boolean,
    amendment?: HistorySavepoint, restoreHistorySelection?: (direction: 'undo' | 'redo') => void, draftBase?: DocumentModel): boolean {
    this.assertAlive()
    this.assertContentWriteAllowed(id)
    this.assertContentUnitIdentity('document', id)
    const current = this.getDocumentModel(id)
    if (!current) throw new Error(`Document not found: ${id}`)
    const revision = this.getDocumentRevision(id)
    const userId = this.currentUserId, savepoint = this.editor.history.captureSavepoint(id), historyUnit = this.editor.history.units[id]
    if (amendment && !this.editor.history.canAmend(id, amendment)) throw new Error('原编辑已不在撤销栈顶，不能合并修改。')
    const before = cloneModel(current)
    const after = cloneModel(draftBase ?? current)
    const revisionActor = prepareDocumentRevisionActor(this, id, userId, after)
    update(after)
    Object.assign(after, documentShapeFieldsFromInput(after))
    reconcileDocumentShapesAfterTextEdit(before, after)
    reconcileDocumentChartsAfterTextEdit(before, after)
    reconcileDocumentWatermarkPlacementSources(after)
    assertDocumentShapePlaceholders(after)
    prepareDocumentCustomXmlCandidate(before, after, { documentId: id, userId })
    reconcileDocumentRevisionsAfterEdit(draftBase ?? before, after, revisionActor)
    const reviewProtection = prepareDocumentReviewProtectionCommit(before, after, draftBase ?? before)
    const protectionChanged = !equivalentModelData(nativeDocumentReviewProtection(before), nativeDocumentReviewProtection(after))
    if (!permissionAdminCommand) {
      if (JSON.stringify(before.permissionRules ?? []) !== JSON.stringify(after.permissionRules ?? [])) throw new Error('请通过文档权限命令修改权限规则。')
      assertDocumentPermission(current.permissionRules ?? [], { documentId: id, userId }, reviewProtection.permission ?? 'edit',
        [...documentNoteMutationPermissionTargets(before, after), ...documentShapeMutationPermissionTargets(before, after)])
    }
    after.id = id
    this.assertContentWriteAllowed(id, after)
    if (equivalentModelData(before, after, ['modified'])) return false
    after.modified = true
    const latest = this.getDocumentModel(id)
    const latestSavepoint = this.editor.history.captureSavepoint(id)
    if (!latest || this.getDocumentRevision(id) !== revision || this.currentUserId !== userId || this.editor.history.units[id] !== historyUnit
      || latestSavepoint.generation !== savepoint.generation || latestSavepoint.revision !== savepoint.revision
      || !equivalentModelData(before, latest, ['modified'])) throw new Error('准备编辑期间文档内容、用户或历史已更改，请重新执行。')
    const publish = (model: DocumentModel) => this.replaceDocumentHistorySnapshot(id, model, permissionAdminCommand, reviewProtection)
    if (protectionChanged) {
      this.editor.history.publishBoundary(id, () => publish(after))
    } else if (amendment) {
      const entry = this.editor.history.units[id]!.undo.at(-1)!
      const callbacks = prepareDocumentSnapshotHistoryAmend(entry, after, publish)
      if (!this.editor.history.amendWithReceipt(id, amendment, entry.label, callbacks.redo)) throw new Error('原编辑历史已变化，不能合并修改。')
    } else {
      const callbacks = createDocumentSnapshotHistory(before, after, publish, restoreHistorySelection)
      this.editor.history.execute(id, label, callbacks.redo, callbacks.undo)
    }
    return true
  }

  private publishDocumentFieldCaches(id: string, request: DocumentStoryFieldRefreshRequest, plan?: DocumentStoryFieldRefreshPlan): { changed: boolean; state: DocumentFieldCacheState } {
    const current = this.getDocumentModel(id)
    if (!current) throw new Error(`Document not found: ${id}`)
    const revision = this.getDocumentRevision(id), savepoint = this.editor.history.captureSavepoint(id)
    const stack = this.editor.history.units[id]!
    const entries = [...stack.undo, ...stack.redo]
    const context = { documentId: id, userId: this.currentUserId, permissionAdminUserId: this.permissionAdminUserId }
    const refresh = (snapshot: DocumentModel): DocumentModel => {
      const refreshed = prepareDocumentStoryFieldRefresh(snapshot, { locale: request.locale, timestamp: request.timestamp, onOpen: true }, context)
      if (refreshed) applyDocumentFieldRefreshPlan(snapshot, refreshed)
      return snapshot
    }
    const rebase = prepareDocumentHistoryCacheRebase(entries, refresh)
    const next = cloneModel(current)
    if (plan) applyDocumentFieldRefreshPlan(next, plan)
    next.modified = current.modified
    const changed = !equivalentModelData(current, next, ['modified'])
    const latestSavepoint = this.editor.history.captureSavepoint(id)
    if (this.getDocumentModel(id) !== current || this.getDocumentRevision(id) !== revision
      || latestSavepoint.revision !== savepoint.revision || latestSavepoint.generation !== savepoint.generation
      || this.editor.history.units[id] !== stack || stack.undo.length + stack.redo.length !== entries.length
      || [...stack.undo, ...stack.redo].some((entry, index) => entry !== entries[index])) {
      throw new Error('准备字段缓存期间文档或历史已更改，请重新打开。')
    }
    const state: DocumentFieldCacheState = { unitId: id, model: changed ? next : current,
      modelRevision: revision + (changed ? 1 : 0), historyGeneration: savepoint.generation }
    this.editor.history.publishDerived(id, () => {
      rebase()
      if (changed) this.replaceDocumentModel(id, next)
    })
    return { changed, state }
  }

  private captureDocumentResultSelection(params: unknown, result: unknown): () => void {
    if (!result || typeof result !== 'object' || !('selectionCurrent' in result) || result.selectionCurrent !== true) return () => {}
    const unitId = commandUnitId(params)
    if (!unitId) return () => {}
    const source = this.getDocumentModel(unitId), revision = this.getDocumentRevision(unitId)
    if (!source) return () => {}
    const generation = this.documentInput.get(unitId)?.generation, history = this.editor.history.units[unitId]
    const userId = this.currentUserId, activeId = this._activeDocumentId, activeKind = this.editor.state.activeKind
    return () => {
      if (this.disposed || this.getDocumentModel(unitId) !== source || this.getDocumentRevision(unitId) !== revision
        || this.documentInput.get(unitId)?.generation !== generation || this.editor.history.units[unitId] !== history
        || this.currentUserId !== userId || this._activeDocumentId !== activeId || this.editor.state.activeKind !== activeKind) {
        result.selectionCurrent = false
      }
    }
  }

  /** Independent causes remain active until their exact lease is disposed. */
  acquireCommandLock(commandIds: readonly string[], reason: OfficeCommandDisableReason, options?: OfficeCommandLockOptions): Disposable {
    this.assertAlive()
    return this.commandAvailability.acquire(commandIds, reason, options)
  }
  getCommandDisabledReasons(commandId: string, unitId?: string): readonly OfficeCommandDisableReason[] {
    void this.commandAvailabilityRevision.value
    const history = contentHistoryCommandAction(commandId)
    const kind = history?.kind ?? this.editor.state.activeKind
    const target = unitId ?? (commandId === OPEN_FEATURE_SEARCH || commandId === TOGGLE_SHORTCUT_PANEL ? this.focusedWorkbenchUnitId
      : kind === OfficeKinds.Workbook ? this.activeWorkbookId : this.activeDocumentId)
    const local = this.commandAvailability.reasons(commandId, target)
    const canonical = history && CONTENT_HISTORY_COMMANDS[history.direction]
    const shared = canonical && canonical !== commandId ? this.commandAvailability.reasons(canonical, target) : []
    if (this.authority === this && !shared.length) return local
    const inherited = this.authority === this ? [] : this.authority.getCommandDisabledReasons(commandId, target)
    const reasons = new Map<string, OfficeCommandDisableReason>()
    for (const reason of [...inherited, ...local, ...shared]) reasons.set(JSON.stringify([reason.id, reason.message]), reason)
    return Object.freeze([...reasons.values()])
  }
  private assertCommandEnabled(id: string, unitId?: string): void {
    const reasons = this.getCommandDisabledReasons(id, unitId)
    if (reasons.length) throw new OfficeCommandDisabledError(id, reasons)
  }
  executeCommandSync<P, R>(id: string, params: P): R {
    this.assertAlive()
    if (!contentHistoryCommandAction(id)) this.assertCommandEnabled(id, commandUnitId(params))
    const handler = this.commands.get(id)
    if (!handler) throw new Error(`Unknown command: ${id}`)
    if (this.asynchronousCommands.has(id)) throw new Error(`命令 ${id} 必须通过 executeCommand 异步执行。`)
    if ([DOCUMENT_TOC_INSERT_COMMAND, DOCUMENT_TOC_UPDATE_COMMAND, DOCUMENT_TOC_DELETE_COMMAND].includes(id)
      && (!params || typeof params !== 'object' || !('command' in params))) {
      throw new Error('公开目录命令通过 executeCommand 异步执行；插入和更新会等待完整排版。')
    }
    // Fixed Univer facade exposes history through its own BeforeUndo/Redo and
    // Undo/Redo events, excluding these commands from generic command events.
    if (contentHistoryCommandAction(id)) return (handler as OfficeCommandHandler<P, R>)(params)
    const commandTarget = this.captureWorkbenchUiCommandTarget(id, params) ?? capturePdfCommandTarget(this, id, params)
      ?? captureOfficeHistoryCommandTarget(this, id, params)
      ?? this.captureDocumentTransientCommandTarget(id, params) ?? this.captureChartPasteCommandTarget(id, params)
      ?? this.captureWorkbookCommandTarget(id, params)
    const event: ApiEventMap['BeforeCommandExecute'] = {
      id,
      params,
      unitId: commandTarget?.unitId ?? commandUnitId(params),
      kind: this.commandKind(id, params),
    }
    this.events.emit('BeforeCommandExecute', event)
    if (event.cancel) return false as R
    commandTarget?.assertCurrent()
    this.assertCommandEnabled(id, commandTarget?.unitId ?? commandUnitId(params))
    const result = (handler as OfficeCommandHandler<P, R>)(params)
    const recheckSelection = this.captureDocumentResultSelection(params, result)
    this.publishObserverEvent('CommandExecuted', () => ({ ...event, ...(params === undefined ? {} : { params: commandObserverPayload(id, params) }) }))
    recheckSelection()
    return result
  }

  executeCommand<P = Record<string, unknown>, R = boolean>(id: string, params?: P, execution?: { cancelled: boolean }): Promise<R> {
    let queuedPdf: ReturnType<typeof captureQueuedPdfRequest>
    try { queuedPdf = captureQueuedPdfRequest(this, id, params) }
    catch (error) { return Promise.reject(error) }
    return Promise.resolve().then(async () => {
      let exportTarget: ReturnType<typeof captureOfficeExportCommandTarget>
      let signatureTarget: ReturnType<typeof captureOfficeSignatureCommandTarget>
      try {
        if (execution) execution.cancelled = false
        this.assertAlive()
        if (!contentHistoryCommandAction(id)) this.assertCommandEnabled(id, commandUnitId(params))
        const handler = this.commands.get(id)
        if (!handler) throw new Error(`Unknown command: ${id}`)
        if (contentHistoryCommandAction(id)) return (handler as OfficeCommandHandler<P | undefined, R | Promise<R>>)(params)
        exportTarget = captureOfficeExportCommandTarget(this, id, params)
        signatureTarget = captureOfficeSignatureCommandTarget(this, id, params)
        queuedPdf?.assertCurrent()
        const commandTarget = queuedPdf ?? this.captureWorkbenchUiCommandTarget(id, params) ?? capturePdfCommandTarget(this, id, params)
          ?? captureOfficeHistoryCommandTarget(this, id, params)
          ?? this.captureDocumentTransientCommandTarget(id, params) ?? this.captureChartPasteCommandTarget(id, params)
          ?? this.captureWorkbookCommandTarget(id, params) ?? exportTarget ?? signatureTarget
        const event: ApiEventMap['BeforeCommandExecute'] = { id, params: isOfficeSignatureCommand(id) ? officeSignatureCommandData(params) : params, unitId: commandTarget?.unitId ?? commandUnitId(params), kind: this.commandKind(id, params) }
        this.events.emit('BeforeCommandExecute', event)
        if (event.cancel) { if (execution) execution.cancelled = true; return false as R }
        commandTarget?.assertCurrent()
        this.assertCommandEnabled(id, commandTarget?.unitId ?? commandUnitId(params))
        const result = await (handler as OfficeCommandHandler<P | undefined, R | Promise<R>>)(params)
        queuedPdf?.afterDelivery?.()
        const recheckSelection = this.captureDocumentResultSelection(params, result)
        this.publishObserverEvent('CommandExecuted', () => ({ ...event, ...(params === undefined ? {} : { params: commandObserverPayload(id, params) }) }))
        recheckSelection()
        queuedPdf?.afterDelivery?.()
        return result
      } finally {
        exportTarget?.release(); signatureTarget?.release()
        if (isOfficeSignatureCommand(id)) releaseOfficeSignatureCommandInput(params)
      }
    })
  }

  executeDocumentEditorCommand(unitId: string, command: DocumentCommand, selection: DocumentSelection, sourceCommandId?: 'doc.command.insert-special-character'): DocumentEditorCommandResult {
    this.assertAlive()
    if (isDocumentShapeCommandId(command.id)) {
      assertDocumentShapeRequestData({ command, selection })
      const model = this.getDocumentModel(unitId)
      if (!model) throw new Error(`Document not found: ${unitId}`)
      command = resolveDocumentShapeEditorRequest(model, { unitId, command, selection }).command
    }
    if (isDocumentTableInsertion(command.id)) {
      const model = this.getDocumentModel(unitId)
      if (!model) throw new Error(`Document not found: ${unitId}`)
      command = resolveDocumentTableEditorRequest(model, { unitId, command, selection }).command
    }
    if (command.id === 'doc.command.set-document-permission-rules') {
      const changed = this.executeCommandSync<{ unitId: string; rules: DocumentModel['permissionRules'] }, boolean>(command.id, { unitId, rules: command.rules })
      return { changed, selection: cloneDocumentSelection(selection) }
    }
    if (!Object.hasOwn(DOCUMENT_EDITOR_COMMAND_LABELS, command.id)) throw new Error(`Unknown document editor command: ${command.id}`)
    const expectedRevision = this.getDocumentRevision(unitId), inputGeneration = this.documentInput.get(unitId)?.generation
    const expectedHistoryGeneration = this.editor.history.captureSavepoint(unitId).generation
    const effective = command.id === 'doc.command.insert-text' || command.id === 'doc.command.insert-latex-formula'
      ? { ...command, marks: mergeDocumentInputMarks(this.getDocumentInputMarks(unitId, selection, undefined, command.host), command.marks ?? {}) } : command
    const result = this.executeCommandSync<DocumentEditorCommandRequest & { value?: string }, DocumentEditorCommandResult | false>(sourceCommandId ?? command.id,
      { unitId, command: effective, selection, expectedRevision, expectedHistoryGeneration, inputGeneration,
        ...(sourceCommandId && effective.id === 'doc.command.insert-text' ? { value: effective.text } : {}) })
    return result || { changed: false, selection: cloneDocumentSelection(selection), accepted: false }
  }

  executeDocumentClipboardCommand(unitId: string, command: DocumentClipboardCommand, selection: DocumentSelection):
    DocumentEditorCommandResult & { pasteReceipt?: string } {
    if (!isDocumentClipboardCommand(command)) throw new Error('剪贴板命令无效。')
    this.recentDocumentPastes.delete(unitId)
    const before = this.editor.history.captureSavepoint(unitId)
    const source = cloneDocumentSelection(selection), host = command.host ? { ...command.host } : undefined
    const activeDocumentId = this._activeDocumentId, activeKind = this.editor.state.activeKind, userId = this.currentUserId
    const marks = this.getDocumentInputMarks(unitId, source, undefined, host)
    const controlId = command.activeContentControlId
    const result = this.executeDocumentEditorCommand(unitId, command, selection)
    const snapshot = this.editor.history.captureSavepoint(unitId), entry = this.editor.history.units[unitId]?.undo.at(-1)
    const revision = result.modelRevision
    if (!result.changed || result.selectionCurrent === false || revision === undefined || this.getDocumentRevision(unitId) !== revision
      || userId !== this.currentUserId || activeDocumentId !== this._activeDocumentId || activeKind !== this.editor.state.activeKind
      || !entry || entry.before !== before.revision || snapshot.generation !== before.generation || !this.editor.history.canAmend(unitId, snapshot)) return result
    const token = crypto.randomUUID()
    const receipt = { token, snapshot, revision, userId, source, host, marks, controlId, activeDocumentId, activeKind,
      result: cloneDocumentSelection(result.selection), generation: this.documentInput.get(unitId)?.generation }
    if (!bindDocumentPasteHistorySelection(entry, direction => {
      const model = this.getDocumentModel(unitId)
      if (!model || this._activeDocumentId !== unitId || this.editor.state.activeKind !== OfficeKinds.Document || this.currentUserId !== userId) return
      const next = resolveDocumentEditorSelection(model, direction === 'undo' ? receipt.source : receipt.result, host)
      this.documentInput.select(unitId, documentInputLocation(next, undefined, host), this.getDocumentRevision(unitId))
      this.publishDocumentInputState(unitId)
    })) return result
    this.recentDocumentPastes.set(unitId, receipt)
    return { ...result, pasteReceipt: token }
  }

  changeDocumentPasteMode(unitId: string, receipt: string, command: DocumentClipboardCommand): DocumentEditorCommandResult {
    return this.executeCommandSync<DocumentPasteModeCommandRequest, DocumentEditorCommandResult>(CHANGE_DOCUMENT_PASTE_MODE, { unitId, receipt, command })
  }

  private commitDocumentPasteMode({ unitId, receipt, command }: DocumentPasteModeCommandRequest): DocumentEditorCommandResult {
    const state = this.recentDocumentPastes.get(unitId)
    const history = this.editor.history
    if (!state || state.token !== receipt || !isDocumentClipboardCommand(command) || state.userId !== this.currentUserId
      || state.activeDocumentId !== this._activeDocumentId || state.activeKind !== this.editor.state.activeKind
      || state.revision !== this.getDocumentRevision(unitId) || state.generation !== this.documentInput.get(unitId)?.generation
      || !history.canAmend(unitId, state.snapshot)) throw new Error('最近的粘贴内容或选区已更改。')
    const base = documentHistoryBefore(history.units[unitId]!.undo.at(-1)!)
    const host = state.host
    command = { ...command, host, activeContentControlId: state.controlId }
    if (command.id === 'doc.command.insert-text') command = { ...command, marks: mergeDocumentInputMarks(state.marks ?? {}, command.marks ?? {}) }
    const request = { unitId, command, selection: cloneDocumentSelection(state.source) }
    assertDocumentEditorCommandRequest(request, command.id)
    const effective = resolveDocumentTableEditorRequest(base, request)
    const permission = { documentId: unitId, userId: state.userId, permissionAdminUserId: this.permissionAdminUserId,
      oformRoles: this.getDocumentFormRoles(unitId) }
    let selection = state.result
    const changed = this.commitDocumentTransaction(unitId, DOCUMENT_EDITOR_COMMAND_LABELS[command.id], draft => {
      selection = applyDocumentEditorCommand(draft, effective, permission)
    }, false, state.snapshot, undefined, base)
    const modelRevision = state.revision + (changed ? 1 : 0)
    if (changed) state.result = cloneDocumentSelection(selection)
    const stillCurrent = () => this.recentDocumentPastes.get(unitId) === state && modelRevision === this.getDocumentRevision(unitId)
      && this._activeDocumentId === state.activeDocumentId && this.editor.state.activeKind === state.activeKind && this.currentUserId === state.userId
    let generation = state.generation
    const canUpdateSelection = stillCurrent() && this.documentInput.get(unitId)?.generation === generation
    if (changed && canUpdateSelection) {
      this.documentInput.select(unitId, documentInputLocation(selection, undefined, host), modelRevision)
      generation = this.documentInput.get(unitId)?.generation
      this.publishDocumentInputState(unitId)
    }
    const selectionCurrent = canUpdateSelection && stillCurrent() && this.documentInput.get(unitId)?.generation === generation
    if (selectionCurrent && changed) {
      state.snapshot = history.captureSavepoint(unitId)
      state.revision = modelRevision
      state.generation = generation
    }
    return { changed, selection: cloneDocumentSelection(changed ? selection : state.result), modelRevision, selectionCurrent, host }
  }

  executeDocumentNoteCommand(unitId: string, request: DocumentNoteMutationRequest): DocumentNoteCommandResult {
    this.assertAlive()
    const session = this.documentInput.get(unitId), expectedRevision = this.getDocumentRevision(unitId)
    const expectedHistoryGeneration = this.editor.history.captureSavepoint(unitId).generation
    const activeId = this._activeDocumentId, activeKind = this.editor.state.activeKind, userId = this.currentUserId
    const params: DocumentNoteCommandParams = { ...request, unitId, expectedRevision, expectedHistoryGeneration,
      inputGeneration: session?.generation, ...(session?.location.kind === 'body' ? { host: session.location.host } : {}), feedback: true }
    const result = this.executeCommandSync<DocumentNoteCommandParams, DocumentNoteCommandResult>(documentNoteCommandId(request), params)
    const latest = this.documentInput.get(unitId)
    // Generic CommandExecuted observers run after the handler; recheck before any controller restores focus.
    const selectionCurrent = result.selectionCurrent && !this.disposed && !!this.getDocumentModel(unitId)
      && this._activeDocumentId === activeId && this.editor.state.activeKind === activeKind && this.currentUserId === userId
      && this.getDocumentRevision(unitId) === result.modelRevision && this.editor.history.captureSavepoint(unitId).generation === expectedHistoryGeneration
      && latest?.generation === result.inputGeneration
      && (!result.selection || latest?.valid === true && sameDocumentInputLocation(latest.location,
        documentInputLocation(result.selection, undefined, result.host, latest.location.kind === 'body' && latest.location.stored === true)))
    return { ...result, selectionCurrent }
  }

  private commitDocumentSearchReplacement(request: DocumentSearchReplaceRequest, plan: DocumentContentSearchReplacement): DocumentSearchReplaceResult {
    this.assertAlive()
    const current = this.getDocumentModel(request.unitId)
    if (!current) throw new RangeError('替换所属文档已关闭。')
    const revision = this.getDocumentRevision(request.unitId), savepoint = this.editor.history.captureSavepoint(request.unitId)
    const history = this.editor.history.units[request.unitId], sourceInput = this.documentInput.get(request.unitId)
    const activeId = this._activeDocumentId, activeKind = this.editor.state.activeKind, userId = this.currentUserId
    let inputGeneration = sourceInput?.generation, initialPublication = true
    const selection = plan.selection ? cloneDocumentSelection(plan.selection) : undefined
    const host = plan.host ? { ...plan.host } : undefined
    const restoreSelection = (direction: 'undo' | 'redo') => {
      if (initialPublication) { initialPublication = false; return }
      const model = this.getDocumentModel(request.unitId), input = this.documentInput.get(request.unitId)
      if (!model || this.disposed || this.currentUserId !== userId || this._activeDocumentId !== request.unitId
        || this.editor.state.activeKind !== OfficeKinds.Document || this.editor.history.units[request.unitId] !== history
        || this.editor.history.captureSavepoint(request.unitId).generation !== savepoint.generation || input?.valid
        || !equivalentDocumentContent(model, direction === 'undo' ? current : plan.model)) return
      const location = direction === 'undo' ? sourceInput?.valid ? cloneDocumentInputSession(sourceInput).location : undefined
        : selection ? documentInputLocation(cloneDocumentSelection(selection), undefined, host) : undefined
      if (!location) return
      this.documentInput.select(request.unitId, location, this.getDocumentRevision(request.unitId))
      this.publishDocumentInputState(request.unitId)
    }
    const changed = plan.changed && this.commitDocumentTransaction(request.unitId, '查找替换', model => {
      const candidate = cloneModel(plan.model)
      for (const key of Object.keys(model)) if (!Object.hasOwn(candidate, key)) Reflect.deleteProperty(model, key)
      Object.assign(model, candidate)
      model.wordCount = textTargets(model).reduce((count, target) => count + runText(runsForTarget(model, target)).replace(/\s/gu, '').length, 0)
    }, false, undefined, restoreSelection)
    const modelRevision = revision + (changed ? 1 : 0)
    const currentContext = () => !this.disposed && this.currentUserId === userId && this._activeDocumentId === activeId
      && this.editor.state.activeKind === activeKind && this.getDocumentRevision(request.unitId) === modelRevision
      && this.editor.history.units[request.unitId] === history
      && this.editor.history.captureSavepoint(request.unitId).generation === savepoint.generation
      && this.documentInput.get(request.unitId)?.generation === inputGeneration
    if (changed && selection && activeKind === OfficeKinds.Document && activeId === request.unitId && currentContext()) {
      this.documentInput.select(request.unitId, documentInputLocation(selection, undefined, host), modelRevision)
      inputGeneration = this.documentInput.get(request.unitId)?.generation
      this.publishDocumentInputState(request.unitId)
    }
    return { success: plan.success, failure: plan.failure, changed, modelRevision, inputGeneration,
      selectionCurrent: !!selection && currentContext() && activeKind === OfficeKinds.Document && activeId === request.unitId,
      ...(selection ? { selection } : {}), ...(host ? { host } : {}) }
  }

  /** The ten note commands share one candidate, content-history entry and checked input publication. */
  commitDocumentNoteMutation(input: DocumentNoteCommandContext, request: DocumentNoteMutationRequest): DocumentNoteCommandResult {
    this.assertAlive()
    const current = this.getDocumentModel(input.unitId)
    if (!current) throw new DocumentNoteCommandRejectedError('注释所属文档已关闭。')
    const revision = this.getDocumentRevision(input.unitId), savepoint = this.editor.history.captureSavepoint(input.unitId)
    const session = this.documentInput.get(input.unitId), generation = session?.generation
    for (const [name, value, expected] of [
      ['expectedRevision', input.expectedRevision, revision], ['expectedHistoryGeneration', input.expectedHistoryGeneration, savepoint.generation],
      ['inputGeneration', input.inputGeneration, generation],
    ] as const) {
      if (Object.hasOwn(input, name) && (value !== undefined && (!Number.isSafeInteger(value) || value < 0) || value !== expected)) {
        throw new DocumentNoteCommandRejectedError('注释所属文档、历史或输入位置已更改，请重新执行。')
      }
    }
    if (Object.hasOwn(input, 'host') && session?.valid && (session.location.kind !== 'body' || !sameDocumentBlockHost(session.location.host, input.host))) {
      throw new DocumentNoteCommandRejectedError('注释命令的输入内容区已更改。')
    }
    const activeId = this._activeDocumentId, activeKind = this.editor.state.activeKind, userId = this.currentUserId
    let plan: ReturnType<typeof prepareDocumentNoteMutation>
    try { plan = prepareDocumentNoteMutation(current, request, { documentId: input.unitId, userId }) }
    catch (error) {
      if (error instanceof TypeError || error instanceof RangeError || error instanceof DocumentPermissionError) {
        throw new DocumentNoteCommandRejectedError(error.message, error)
      }
      throw error
    }
    const sourceLocation = session?.valid && session.modelRevision === revision ? session.location : undefined
    let usesPlanSelection = request.type === 'insert'
      ? !sourceLocation || sourceLocation.kind === 'body' && !sourceLocation.host && sameDocumentInputLocation(sourceLocation, documentInputLocation(request.selection))
      : request.type === 'delete' && (!sourceLocation || sourceLocation.kind === 'body' && sourceLocation.host?.kind === 'note'
        && sourceLocation.host.noteKind === request.kind && sourceLocation.host.noteId === request.noteId)
    if (request.type === 'move') {
      const source = documentNoteReferenceRecords(current).find(entry => entry.kind === request.kind && entry.note.id === request.noteId)
      const selected = sourceLocation?.kind === 'body' ? sourceLocation.selection : undefined
      const referenceSelected = !!source?.point && !!selected && !selected.tableSelection && sourceLocation?.kind === 'body'
        && sameDocumentBlockHost(source.host, sourceLocation.host) && sameTarget(selected.anchor, source.point) && sameTarget(selected.focus, source.point)
        && [source.offset, source.offset + source.run.text.length].includes(selected.anchor.offset)
        && [source.offset, source.offset + source.run.text.length].includes(selected.focus.offset)
      usesPlanSelection = !sourceLocation || sourceLocation.kind === 'body' && (
        sourceLocation.host?.kind === 'note' && sourceLocation.host.noteKind === request.kind && sourceLocation.host.noteId === request.noteId
        || referenceSelected)
    }
    const changed = plan.changed && this.commitDocument(input.unitId, request.type === 'insert' ? '插入注释' : request.type === 'delete' ? '删除注释'
      : request.type === 'move' ? '移动注释' : request.type === 'settings' ? '设置注释格式' : '修改注释', model => {
        for (const key of Object.keys(model)) if (!Object.hasOwn(plan.model, key)) Reflect.deleteProperty(model, key)
        Object.assign(model, plan.model)
        transferDocumentRevisionTextEdits(plan.model, model)
        model.wordCount = textTargets(model).reduce((count, target) => count + runText(runsForTarget(model, target)).replace(/\s/g, '').length, 0)
      })
    const modelRevision = revision + (changed ? 1 : 0)
    let selection: DocumentSelection | undefined, host: DocumentAuxiliaryBlockHost | undefined, expectedGeneration = generation
    const currentContext = () => !this.disposed && !!this.getDocumentModel(input.unitId) && this.currentUserId === userId
      && this.getDocumentRevision(input.unitId) === modelRevision && this._activeDocumentId === activeId && this.editor.state.activeKind === activeKind
      && this.editor.history.captureSavepoint(input.unitId).generation === savepoint.generation
      && this.documentInput.get(input.unitId)?.generation === expectedGeneration
    if (changed && currentContext() && activeKind === OfficeKinds.Document && activeId === input.unitId) {
      if (usesPlanSelection && plan.selection) {
        selection = cloneDocumentSelection(plan.selection); host = plan.host
        this.documentInput.select(input.unitId, documentInputLocation(selection, undefined, host), modelRevision)
        expectedGeneration = (generation ?? 0) + 1
        this.publishDocumentInputState(input.unitId)
      } else if (sourceLocation?.kind === 'body' && session) {
        try {
          const location = mapDocumentNoteLocation(current, this.getDocumentModel(input.unitId)!, sourceLocation.selection, sourceLocation.host)
          selection = location.selection; host = location.host
        }
        catch (error) { if (!(error instanceof RangeError)) throw error }
        if (selection && this.documentInput.completeUnchangedSelection(input.unitId, session, modelRevision,
          documentInputLocation(selection, undefined, host, sourceLocation.stored === true), true)) {
          expectedGeneration = (generation ?? 0) + 1
          this.publishDocumentInputState(input.unitId)
        } else { selection = undefined; host = undefined }
      }
    } else if (!changed && sourceLocation?.kind === 'body') {
      selection = cloneDocumentSelection(sourceLocation.selection); host = sourceLocation.host
    }
    return { changed, selectionCurrent: !!selection && currentContext(), modelRevision, inputGeneration: expectedGeneration,
      ...(selection ? { selection } : {}), ...(host ? { host: { ...host } } : {}), ...(plan.noteId ? { noteId: plan.noteId } : {}) }
  }

  registerCommand<P, R>(id: string, handler: OfficeCommandHandler<P, R | Promise<R>>, options: { asynchronous?: boolean } = {}): Disposable {
    this.assertAlive()
    if (!id || this.commands.has(id)) throw new Error(`Command already registered: ${id}`)
    this.commands.set(id, handler as OfficeCommandHandler<never, unknown>)
    if (options.asynchronous || commandPreparesWorkbook(id)) this.asynchronousCommands.add(id)
    let active = true
    return { dispose: () => { if (active) { active = false; this.commands.delete(id); this.asynchronousCommands.delete(id) } } }
  }

  registerPlugin(plugin: OfficePlugin, config?: Record<string, unknown>): Promise<Disposable> { return officePluginsFor(this).install(plugin, config) }
  unregisterPlugin(id: string): void { officePluginsFor(this).uninstall(id) }
  getInstalledPlugins(): string[] { return officePluginsFor(this).installed() }
  provideService<T>(key: OfficeServiceKey<T>, value: T): Disposable { return officePluginsFor(this).provideService(key, value) }
  getService<T>(key: OfficeServiceKey<T>): T { return officePluginsFor(this).getService(key) }
  createParserClient(): OfficeParserClient { this.assertAlive(); return createStudioParserClient(this) }
  createWriterClient(): OfficeWriterClient { this.assertAlive(); return createStudioWriterClient(this) }
  createSignatureClient(): OfficeSignatureClient { this.assertAlive(); return createStudioSignatureClient(this) }
  createAuxiliaryWorker(request: OfficeAuxiliaryWorkerRequest | OfficeAuxiliaryWorkerKind, unitId?: string): Worker {
    this.assertAlive()
    return createStudioAuxiliaryWorker(this, typeof request === 'string' ? defaultAuxiliaryWorkerRequest(request, unitId) : request)
  }
  createComputeClient(options?: ComputeClientOptions): OfficeComputeClient { this.assertAlive(); return createStudioComputeClient(this, options) }

  get focusedWorkbenchUnitId(): string {
    // A scoped Sheets/Docs runtime keeps its own active unit even if the main
    // studio is displaying a PDF.
    return (this.authority === this ? activePdfUnitId(this) : undefined)
      ?? (this.editor.state.activeKind === OfficeKinds.Workbook ? this.activeWorkbookId : this.activeDocumentId)
  }

  private captureWorkbenchUiCommandTarget(command: string, params: unknown) {
    if (command !== OPEN_FEATURE_SEARCH && command !== TOGGLE_SHORTCUT_PANEL) return
    const active = this.focusedWorkbenchUnitId, unitId = commandUnitId(params) ?? active, user = this.currentUserId
    const binding = this.workbenchUiOwners.resolve(unitId, params)
    const pdf = active === unitId && hasPdfUnitId(this, unitId) ? pdfUnitsFor(this).captureView(unitId) : undefined
    return { unitId, assertCurrent: () => {
      pdf?.assertCurrent()
      if (this.isDisposed || this.currentUserId !== user || active !== this.focusedWorkbenchUnitId
        || (commandUnitId(params) ?? active) !== unitId || binding !== this.workbenchUiOwners.resolve(unitId, params)) {
        throw new DOMException('Workbench UI command target changed.', 'AbortError')
      }
    } }
  }

  workbenchUiHost(unitId: string): WorkbenchUiHost {
    return {
      extensions: workbenchMenuRegistryFor(this),
      contextPosition: this.getDocumentModel(unitId) ? 'contextMenu.paragraph' : 'contextMenu.mainArea',
      ...(hasPdfUnitId(this, unitId) ? { menuUnitId: unitId } : {}),
      canExecute: id => !this.isDisposed && unitId === this.focusedWorkbenchUnitId && !this.getCommandDisabledReasons(id, unitId).length,
      bind: (run, context) => {
        const mount = this.workbenchUiOwners.bind(unitId, run, context)
        return { dispose: mount.dispose, execute: id => this.executeCommandSync<{ unitId: string }, boolean>(id, this.workbenchUiOwners.request(unitId, mount.binding)) }
      },
      execute: id => this.executeCommandSync<{ unitId: string }, boolean>(id, { unitId }),
    }
  }

  undo(kind: OfficeKind, id: string): boolean {
    return this.executeCommandSync(CONTENT_HISTORY_COMMANDS.undo, { kind, unitId: id })
  }

  redo(kind: OfficeKind, id: string): boolean {
    return this.executeCommandSync(CONTENT_HISTORY_COMMANDS.redo, { kind, unitId: id })
  }

  private replayContentHistory(kind: OfficeKind, id: string, direction: 'undo' | 'redo', command: string): boolean {
    this.assertAlive()
    this.assertCommandEnabled(command, id)
    const user = this.currentUserId
    if (kind === OfficeKinds.Workbook) this.activateWorkbook(id)
    else this.activateDocument(id)
    const history = this.editor.history, stack = history.units[id], entry = stack?.[direction].at(-1)
    const revision = kind === OfficeKinds.Workbook ? this.getWorkbookRevision(id) : this.getDocumentRevision(id)
    const hostCurrent = () => !this.disposed && this.currentUserId === user && this.editor.state.activeKind === kind && history.activeUnit === id
      && (kind === OfficeKinds.Workbook ? this._activeWorkbookId : this._activeDocumentId) === id
    if (!hostCurrent()) return false
    const savepoint = history.captureSavepoint(id)
    const event: ApiEventMap['BeforeUndo'] = { unitId: id, kind }
    this.events.emit(direction === 'undo' ? 'BeforeUndo' : 'BeforeRedo', event)
    if (event.cancel) throw new ContentHistoryCanceledError(direction)
    const model = kind === OfficeKinds.Workbook ? this.getWorkbookModel(id) : this.getDocumentModel(id)
    if (!stack || !entry || !model || !hostCurrent() || history.units[id] !== stack || stack.revision !== savepoint.revision
      || stack.generation !== savepoint.generation || stack[direction].at(-1) !== entry
      || (kind === OfficeKinds.Workbook ? this.getWorkbookRevision(id) : this.getDocumentRevision(id)) !== revision) return false
    this.assertCommandEnabled(command, id)
    const generation = this.documentInput.get(id)?.generation
    const label = direction === 'undo' ? this.editor.undo() : this.editor.redo()
    if (!label) return false
    if (kind === OfficeKinds.Workbook) {
      const next = this.getWorkbookModel(id)
      if (next) publishWorkbookSparklineChanges(this, model as WorkbookModel, next)
    }
    if (kind === OfficeKinds.Document && this.getDocumentModel(id) && this.getDocumentRevision(id) === revision + 1
      && this.documentInput.get(id)?.generation === generation) {
      this.documentInput.clearMarks(id)
      this.publishDocumentInputState(id)
    }
    this.publishObserverEvent(direction === 'undo' ? 'Undo' : 'Redo', () => ({ unitId: id, kind, label }))
    return true
  }

  markSaved(kind: OfficeKind, id: string): void {
    this.assertAlive()
    this.assertContentUnitIdentity(kind, id)
    if (kind === OfficeKinds.Workbook) {
      const model = this.getWorkbookModel(id)
      if (!model) throw new Error(`Workbook not found: ${id}`)
      this.editor.history.markSaved(id)
      this.replaceWorkbookModel(id, { ...model, modified: false })
    } else {
      const model = this.getDocumentModel(id)
      if (!model) throw new Error(`Document not found: ${id}`)
      this.editor.history.markSaved(id)
      this.replaceDocumentModel(id, { ...model, modified: false })
    }
  }

  disposeUnit(id: string): boolean {
    this.assertAlive()
    this.commandAvailability.clear(id)
    if (disposePdfUnit(this, id)) {
      disposeStudioAuxiliaryWorkers(this, id)
      return true
    }
    disposeStudioAuxiliaryWorkers(this, id)
    disposeOfficeSignatureTasks(this, id); disposeStudioSignatureClients(this, id)
    if (this.workbooks.has(id)) {
      clearSheetTabUiHosts(this, id)
      clearSheetPivotChartUiHosts(this, id)
      clearSheetPivotTableUiHosts(this, id)
      disposeSheetFilterPanelEditors(this, id)
      disposeSheetFunctionEditors(this, id)
      clearSheetWatermarkEditors(this, id)
      clearSheetShapeEditors(this, id)
      this.releaseSheetPrintEditors(id)
      this.sheetClipboard.clearUnit(id)
      chartObjectClipboardStore(this.pinia).clearUnit(id)
      this.sheetFill.clear(id)
      this.nativeEditableRangeSessions.clear(id)
      this.sheetSelections.removeUnit(id)
      this.chartStatisticsService.forgetDocument(id)
      this.slicerMemberQueryService.forgetDocument(id)
      this.computeClient.forgetDocument(id)
      this.formulaCoordinator.forgetDocument(id); this.formulaCandidateService.forgetDocument(id); this.formulaTasks.remove(id)
      this.formulaGraphs.delete(id)
      this.workbookRevisions.delete(id)
      this.worksheetZoom.delete(id); this.worksheetZoomToFit.delete(id); this.worksheetZoomGuards.delete(id)
      this.borderFormatStates.delete(id)
      this.workbooks.delete(id)
      disposeSheetCellNoteEditor(this, id)
      disposeSheetCellThreadEditor(this, id)
      this.workbookOutputPermissions.remove(id)
      this.workbookProtectionPermissions.remove(id)
      this.effectiveProtectionPermissions.delete(id)
      this.protectionPermissionProviders.delete(id)
      this.editor.history.clear(id)
      forgetStudioComputeDocument(this, id)
      this.publishObserverEvent('WorkbookDisposed', () => ({ workbookId: id }))
      if (!this.isDisposed && id === this._activeWorkbookId) {
        const next = this.createWorkbook({}, false)
        this.activateWorkbook(next.id!)
      }
      return true
    }
    if (this.documents.has(id)) {
      clearDocumentShapeEditors(this, id)
      clearDocumentContentControlEditors(this, id)
      clearDocumentTableEditors(this, id)
      clearDocumentWorkbenchUiEditors(this, id)
      clearDocumentChartUiEditors(this, id)
      this.releaseDocumentWatermarkEditors(id)
      this.releaseDocumentPrintEditors(id)
      disposeDocumentImageEditors(this, id)
      disposeDocumentLatexTemplateEditors(this, id)
      disposeDocumentLatexPopupEditors(this, id)
      disposeDocumentHeaderFooterEditors(this, id)
      disposeDocumentHyperlinkEditors(this, id)
      cancelDocumentTocPagination(this, id); disposeDocumentTocLayouts(this, id)
      disposeDocumentTocDialogEditors(this, id)
      disposeDocumentSpelling(this, id)
      this.documentFieldCacheAdapters.delete(id)
      this.recentDocumentPastes.delete(id)
      this.documentInput.removeUnit(id)
      this.pendingDocumentInputPublications.delete(id)
      this.documentRevisions.delete(id)
      this.documents.delete(id)
      this.editor.history.clear(id)
      this.computeClient.forgetDocument(id)
      forgetStudioComputeDocument(this, id)
      this.publishObserverEvent('DocDisposed', () => ({ unitId: id, documentId: id }))
      if (!this.isDisposed && id === this._activeDocumentId) {
        const next = this.createDocument({}, false)
        this.activateDocument(next.id!)
      }
      return true
    }
    return false
  }

  private disposeWorkbenchContextEditors(): void {
    disposeWorkbenchMenuRegistry(this)
    disposeStudioAuxiliaryWorkers(this)
    this.commandAvailability.clear()
    disposeStudioParserClients(this); disposeStudioWriterClients(this); disposeStudioComputeClients(this); disposeStudioSignatureClients(this); disposeOfficeSignatureTasks(this)
    this.editor.parser.cancel()
    disposeSheetFilterPanelEditors(this); disposeSheetFunctionEditors(this)
    clearSheetShapeEditors(this); clearDocumentShapeEditors(this); clearDocumentContentControlEditors(this); clearDocumentTableEditors(this)
    clearDocumentWorkbenchUiEditors(this)
    clearDocumentChartUiEditors(this)
    clearSheetTabUiHosts(this)
    clearSheetPivotChartUiHosts(this)
    clearSheetPivotTableUiHosts(this)
    disposeDocumentImageEditors(this); disposeDocumentHeaderFooterEditors(this); disposeDocumentHyperlinkEditors(this)
    cancelDocumentTocPagination(this); disposeDocumentTocLayouts(this); disposeDocumentTocDialogEditors(this)
    disposeDocumentLatexTemplateEditors(this); disposeDocumentLatexPopupEditors(this)
    disposeDocumentSpelling(this)
    disposeSheetCellNoteEditor(this)
    disposeSheetCellThreadEditor(this)
    clearDocumentWatermarkEditors(this); clearDocumentPrintEditors(this); clearSheetPrintEditors(this)
    clearSheetWatermarkEditors(this); clearChartObjectUIHosts(this)
    this.workbenchUiOwners.clear()
    this.recentDocumentPastes.clear()
  }

  dispose(): void {
    if (this.disposed || this.disposing) return
    // Close the lifecycle gate before invoking plugin/user cleanup callbacks.
    // Retain model reads until editor tasks have cancelled their source owners.
    this.disposing = true
    const workbookIds = [...this.workbooks.keys()]
    const documentIds = [...this.documents.keys()]
    const release = (cleanup: () => void) => { try { cleanup() } catch (error) { this.reportObserverError('LifeCycleChanged', error) } }
    for (const cleanup of [disposePdfUnitsFor, disposeStudioParserClients, disposeStudioWriterClients, disposeStudioComputeClients, disposeStudioSignatureClients, disposeOfficeSignatureTasks, disposeOfficePlugins, disposeWorkbenchMenuRegistry, disposeSheetFilterPanelEditors, disposeSheetCellNoteEditor,
      disposeSheetCellThreadEditor, disposeSheetFunctionEditors, clearSheetTabUiHosts, clearSheetPivotChartUiHosts, clearSheetPivotTableUiHosts, clearSheetWatermarkEditors, clearSheetShapeEditors, clearDocumentShapeEditors,
      clearDocumentContentControlEditors, clearDocumentTableEditors, clearDocumentWorkbenchUiEditors, clearDocumentChartUiEditors,
      disposeDocumentImageEditors, disposeDocumentHeaderFooterEditors, disposeDocumentHyperlinkEditors,
      cancelDocumentTocPagination, disposeDocumentTocLayouts, disposeDocumentTocDialogEditors, disposeDocumentSpelling]) release(() => cleanup(this))
    this.releaseDocumentWatermarkEditors()
    this.releaseDocumentPrintEditors()
    this.releaseSheetPrintEditors()
    this.disposed = true
    this.contentWriteGuards.clear(); this.outputPermissionGuards.clear(); this.contentReadGuards.clear(); this.contentPublications.clear()
    for (const controller of this.workbookCreationTasks) controller.abort()
    this.workbookCreationTasks.clear()
    for (const controller of this.documentCreationTasks) controller.abort()
    this.documentCreationTasks.clear()
    release(() => disposeDocumentLatexTemplateEditors(this))
    release(() => disposeDocumentLatexPopupEditors(this))
    for (const stop of this.stopModelSync.splice(0)) release(stop)
    release(() => this.editor.parser.cancel())
    for (const service of [this.chartStatisticsService, this.chartThemes, this.workbenchTheme,
      this.slicerMemberQueryService, this.formulaCoordinator, this.formulaCandidateService, this.formulaFunctions]) release(() => service.dispose())
    this.formulaGraphs.clear()
    this.formulaTasks.clear(); this.formulaTasks.$dispose()
    if (this.ownsComputeClient) release(() => this.computeClient.dispose())
    else {
      for (const id of [...workbookIds, ...documentIds]) release(() => this.computeClient.forgetDocument(id))
    }
    release(() => disposeStudioAuxiliaryWorkers(this))
    for (const id of workbookIds) this.publishObserverEvent('WorkbookDisposed', () => ({ workbookId: id }))
    for (const id of documentIds) this.publishObserverEvent('DocDisposed', () => ({ unitId: id, documentId: id }))
    this.publishObserverEvent('LifeCycleChanged', () => ({ stage: 'disposed' }))
    this.events.clear()
    this.commands.clear()
    this.commandAvailability.clear()
    this.asynchronousCommands.clear()
    this.workbenchUiOwners.clear()
    this.nativeEditableRangeSessions.clear()
    this.workbooks.clear()
    this.worksheetZoom.clear(); this.worksheetZoomToFit.clear(); this.worksheetZoomGuards.clear()
    this.workbookOutputPermissions.clear()
    this.workbookOutputPermissions.$dispose()
    this.configuredWorkbookOutputPermissions.clear()
    this.workbookProtectionPermissions.clear()
    this.effectiveProtectionPermissions.clear()
    this.protectionPermissionProviders.clear()
    this.workbookProtectionPermissions.$dispose()
    this.configuredWorkbookProtectionPermissions.clear()
    this.instanceSheetWatermark.$dispose()
    this.borderFormatStates.clear()
    this.sheetSelections.clear()
    this.sheetSelections.$dispose()
    this.sheetClipboard.clear()
    this.sheetClipboard.$dispose()
    const chartClipboard = chartObjectClipboardStore(this.pinia)
    chartClipboard.clear()
    chartClipboard.$dispose()
    clearChartObjectUIHosts(this)
    this.sheetFill.clear()
    this.sheetFill.$dispose()
    this.documentInput.clear()
    this.pendingDocumentInputPublications.clear()
    this.documentInput.$dispose()
    this.documentCharacterPreferences.releaseStorage()
    this.documentCharacterPreferences.$dispose()
    this.documentRevisions.clear()
    this.documentFieldCacheAdapters.clear()
    this.documents.clear()
    this.recentDocumentPastes.clear()
    this.workbookRevisions.clear()
    this.pendingSheetSelection = undefined; this.publishedSheetSelection = undefined
    // Child contexts and lifecycle observers have finished before the model
    // stores and history authority release their retained content.
    release(() => disposePinia(this.pinia))
  }

  private replaceWorkbookModel(id: string, model: WorkbookModel, publishSelection = true): void {
    const current = this.getWorkbookModel(id)
    assertOfficeSignatureContentWrite(this, id, model)
    discardChangedUnsignedSignatureSource(current, model)
    if (current) preserveWorkbookFormulaClock(current, model)
    const activeSheetId = this.activeWorksheetIdForView(model)
    if (model.activeSheetId !== activeSheetId) model = copyWorkbookFormulaClock(model, { ...model, activeSheetId })
    retainPreviousPivotMatrices(current, model)
    this.nativeEditableRangeSessions.reconcile(id, model)
    this.workbooks.set(id, model)
    if (id === this._activeWorkbookId) {
      this.workbookSelectionPublicationDepth++
      try { this.editor.workbook.replace(model) }
      finally { this.workbookSelectionPublicationDepth-- }
      if (publishSelection && !this.workbookSelectionPublicationDepth) this.publishSheetSelection(id, model.activeSheetId)
    } else {
      // Match the active-workbook watcher: tab activation is view state, not a
      // content edit. Otherwise switching back from another workbook invents
      // a content revision despite creating no undo entry or cell change.
      if (!current || !equivalentModelData(current, model, ['modified', 'activeSheetId'])) this.advanceWorkbookRevision(id)
      this.reconcileWorkbookSelections(id, model)
    }
  }

  /** Accept worksheet activation as view state, with the same publication and
   * permission checks as existing workbook operations. */
  applySheetActivationOperation(id: string, sheetId: string, assertCurrent: () => void, activateUnit = false): boolean {
    this.assertAlive()
    const current = this.getWorkbookModel(id), target = current?.sheets.find(sheet => sheet.id === sheetId)
    if (!current || !target || target.visible === false) return false
    const user = this.currentUserId, navigation = this.workbenchNavigationGeneration
    const authority = this.authority
    const authorityOwnsView = authority.activeWorkbookId === id && authority.editor.state.activeKind === OfficeKinds.Workbook
    const scopedView = authority !== this && !this.workbookWindowSelection
      && this.activeWorkbookId === id && this.editor.state.activeKind === OfficeKinds.Workbook
    const activate = activateUnit && (this.activeWorkbookId !== id || this.editor.state.activeKind !== OfficeKinds.Workbook)
    this.assertCanViewWorksheet(id, sheetId)
    assertCurrent()
    const exitFill = this.sheetFill.captureViewExit(id, current.activeSheetId, user)
    if (this.applyWorkbookOperation(id, model => { model.activeSheetId = sheetId }, assertCurrent)) exitFill()
    // Ordinary embedded workbenches publish content through the authority, but
    // a tab operation has no content/history event to refresh their own store.
    // Workbook windows already project through workbookWindowSelection.
    const accepted = this.getWorkbookModel(id)
    if (scopedView && !this.isDisposed && this.currentUserId === user && this.workbenchNavigationGeneration === navigation
      && this.activeWorkbookId === id && this.editor.state.activeKind === OfficeKinds.Workbook && accepted?.activeSheetId === sheetId) {
      if (this.editor.workbook.model !== accepted) this.editor.workbook.replace(accepted)
      // The authority publishes the same shared event when it owns this view.
      // Still synchronize the scoped selection without notifying twice.
      this.publishSheetSelection(id, sheetId, !authorityOwnsView)
    }
    // The accepted view change can notify listeners. Preserve a newer global
    // navigation instead of activating the old requested unit afterwards.
    if (activate && this.currentUserId === user && this.workbenchNavigationGeneration === navigation
      && this.getWorkbookModel(id)?.activeSheetId === sheetId) this.activateWorkbook(id)
    return true
  }

  private applyWorkbookOperation(id: string, update: (draft: WorkbookModel) => void, assertCurrent?: () => void): boolean {
    this.assertAlive()
    this.assertContentUnitIdentity('workbook', id)
    const current = this.getWorkbookModel(id)
    if (!current) throw new Error(`Workbook not found: ${id}`)
    const next = cloneModel(current)
    update(next)
    assertWorkbookConditionalFormatBudget(next.sheets)
    assertNativeWorkbookChanges(current, next, false, this.nativeEditableRangeAccess(id))
    assertWorksheetProtectionChanges(current, next, this.currentUserId)
    assertWorkbookProtectionCapabilityChanges(this, current, next)
    assertRangeProtectionChanges(current, next, this.currentUserId)
    this.assertChartHostChanges(current, next)
    this.assertSheetCommentChanges(current, next)
    if (next.activeSheetId && next.activeSheetId !== current.activeSheetId) {
      this.assertCanViewWorksheet(id, next.activeSheetId)
      if (requireSheet(next, next.activeSheetId).visible === false) throw new Error('工作表已隐藏，请先取消隐藏再激活。')
    }
    next.id = id
    next.modified = current.modified
    assertCurrent?.()
    if (JSON.stringify(current) === JSON.stringify(next)) return false
    if (next.activeSheetId !== current.activeSheetId && equivalentModelData(current, next, ['activeSheetId'])
      && this.workbookWindowSelection?.(id, next.activeSheetId)) {
      this.publishSheetSelection(id, next.activeSheetId)
      return true
    }
    const windowSheetId = next.activeSheetId
    const windowNavigation = this.authority !== this && this.workbookWindowSelection && id === this.activeWorkbookId
    // A window projection must not publish its active tab into the owner's model.
    if (windowNavigation) next.activeSheetId = this.authority.getWorkbookModel(id)!.activeSheetId
    assertCurrent?.()
    this.replaceWorkbookModel(id, next)
    if (windowNavigation && windowSheetId !== current.activeSheetId && this.workbookWindowSelection?.(id, windowSheetId)) {
      this.publishSheetSelection(id, windowSheetId)
    }
    return true
  }

  private replaceWorkbookHistorySnapshot(id: string, snapshot: WorkbookModel, publishSelection = true, retainActiveSheet = true, nativeAxisSource?: WorkbookModel): void {
    const next = this.prepareWorkbookHistorySnapshot(id, snapshot, retainActiveSheet, nativeAxisSource)
    for (const sheet of next.sheets) this.sheetSelections.setTabStart(id, sheet.id)
    this.replaceWorkbookModel(id, next, publishSelection)
  }

  private prepareWorkbookHistorySnapshot(id: string, snapshot: WorkbookModel, retainActiveSheet = true, nativeAxisSource?: WorkbookModel): WorkbookModel {
    this.assertAlive()
    this.assertContentUnitIdentity('workbook', id)
    const current = this.getWorkbookModel(id)
    const next = cloneModel(snapshot)
    if (!current) throw new Error(`Workbook not found: ${id}`)
    const nativeAxisReplay = nativeAxisSource && [current, next].every(model => nativeAxisSource.sheets.every(sheet =>
      equivalentModelData(sheet.nativeProtection, model.sheets.find(item => item.id === sheet.id)?.nativeProtection)))
    if (!nativeAxisReplay) assertNativeWorkbookChanges(current, next, true, this.nativeEditableRangeAccess(id))
    else assertNativeWorkbookStructure(current, next, true)
    assertNativeProtectionHistoryAccess(this, current, next, !!nativeAxisReplay)
    this.assertChartHostChanges(current, next)
    this.assertSheetCommentChanges(current, next)
    if (retainActiveSheet && next.sheets.some(sheet => sheet.id === current.activeSheetId && sheet.visible !== false
      && canViewWorksheetProtection(sheet, this.currentUserId))) next.activeSheetId = current.activeSheetId
    return next
  }

  /** Prepared rollback keeps the original model and view state; it must not
   * re-run user permissions against an already partially published group. */
  private prepareWorkbookModelPublication(id: string, next: WorkbookModel, publishSelection: boolean,
    sheetId?: string, selection?: ApiSheetSelection): HistorySnapshotPublication {
    const current = this.getWorkbookModel(id)
    if (!current) throw new Error('联合提交的工作簿已关闭。')
    const revision = this.getWorkbookRevision(id), savepoint = this.editor.history.captureSavepoint(id), userId = this.currentUserId
    const selections = this.sheetSelections.units[id], tabStarts = this.sheetSelections.tabStarts[id]
    const pendingSelection = this.pendingSheetSelection, pendingContent = this.contentPublications.get(id)
    const normalized = sheetId && selection ? normalizeSheetSelection(selection.ranges.map(range => ({ startRow: range.startRow,
      endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn,
      ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) })), requireSheet(next, sheetId), selection) : undefined
    let started = false
    const check = () => {
      this.assertAlive()
      if (!this.editor.history.isApplying || this.getWorkbookModel(id) !== current || this.getWorkbookRevision(id) !== revision
        || this.currentUserId !== userId || this.editor.history.captureSavepoint(id).generation !== savepoint.generation) {
        throw new Error('联合提交的工作簿候选已失效。')
      }
      this.assertContentWriteAllowed(id, next)
    }
    return { check, commit: () => {
      // Cross-document assertions ran before the first write. Here only the
      // individual model identity is checked; peers may already be published.
      this.assertAlive()
      if (!this.editor.history.isApplying || this.getWorkbookModel(id) !== current || this.getWorkbookRevision(id) !== revision
        || this.currentUserId !== userId || this.editor.history.captureSavepoint(id).generation !== savepoint.generation) throw new Error('联合提交的工作簿候选已失效。')
      started = true
      this.replaceWorkbookModel(id, next, publishSelection)
      for (const sheet of next.sheets) this.sheetSelections.setTabStart(id, sheet.id)
      if (sheetId && normalized) this.sheetSelections.set(id, sheetId, this.selectionStateForSheet(next, sheetId, normalized))
      if (id === this._activeWorkbookId) this.publishSheetSelection(id, next.activeSheetId)
    }, rollback: () => {
      if (!started) return
      this.replaceWorkbookModel(id, current, false)
      // Failed publication restores the public revision. Retire every provisional
      // compute owner before reopening that revision; old request IDs stay stale.
      this.chartStatisticsService.forgetDocument(id)
      this.slicerMemberQueryService.forgetDocument(id)
      this.computeClient.forgetDocument(id)
      this.formulaCoordinator.forgetDocument(id)
      this.formulaCandidateService.forgetDocument(id)
      this.workbookRevisions.set(id, revision)
      this.formulaCoordinator.invalidate(id, revision)
      this.formulaCandidateService.setRevision(id, revision)
      this.numericIndexService.setDocumentRevision(id, revision)
      this.chartStatisticsService.setDocumentRevision(id, revision)
      for (const [key, previous] of [['units', selections], ['tabStarts', tabStarts]] as const) {
        const restored = { ...this.sheetSelections[key] }
        if (previous === undefined) delete restored[id]; else restored[id] = previous
        this.sheetSelections[key] = restored
      }
      this.pendingSheetSelection = pendingSelection
      if (pendingContent === undefined) this.contentPublications.delete(id); else this.contentPublications.set(id, pendingContent)
      started = false
    } }
  }

  /** Collaboration merges each workbook against its live content first; linked
   * history then publishes all resulting candidates under the same locks. */
  prepareSynchronizedWorkbookHistory(input: SyncRecord, expected: { modelRevision: number; historyGeneration: number }): HistorySnapshotPublication {
    this.assertAlive(); syncRecord(input)
    if (input.kind !== OfficeKinds.Workbook || typeof input.id !== 'string') throw new TypeError('关联工作簿历史的内容身份无效。')
    const id = input.id, before = this.getWorkbookModel(id)
    if (!before || this.getWorkbookRevision(id) !== expected.modelRevision
      || this.editor.history.captureSavepoint(id).generation !== expected.historyGeneration) throw new Error('关联协作历史的工作簿已失效。')
    const candidate = workbookFromInput(synchronizedModelInput(input, before.activeSheetId))
    if (!officeSignatureSourcesEqual(before.nativeSignature, candidate.nativeSignature) && officeSignatureContentEquivalent(before, candidate)) {
      const allowed = (publish: () => void) => withOfficeSignaturePublication(this, candidate, () => {
        this.assertNativeSignatureWriteAllowed(id, (candidate.nativeSignature?.partNames.length ?? 0)
          > (before.nativeSignature?.partNames.length ?? 0) ? 'add' : 'remove')
        publish()
      })
      allowed(() => this.assertContentWriteAllowed(id, candidate))
      candidate.modified = this.editor.history.isDirty(id)
      const publication = this.prepareWorkbookModelPublication(id, candidate, true)
      return { check: () => allowed(() => publication.check?.()), commit: () => allowed(publication.commit),
        rollback: () => withOfficeSignaturePublication(this, before, publication.rollback) }
    }
    this.assertContentWriteAllowed(id, candidate)
    assertWorkbookConditionalFormatBudget(candidate.sheets)
    for (const sheet of candidate.sheets) if (!canViewWorksheetProtection(sheet, this.currentUserId)
      || !canViewProtectedRanges(sheet, [{ startRow: 0, endRow: 1_048_575, startCol: 0, endCol: 16_383 }], this.currentUserId)) throw new Error('同步快照包含当前用户不可查看的工作表或范围。')
    assertNativeWorkbookChanges(before, candidate, true, this.nativeEditableRangeAccess(id))
    assertNativeProtectionHistoryAccess(this, before, candidate)
    assertWorkbookProtectionCapabilityChanges(this, before, candidate)
    assertWorksheetProtectionChanges(before, candidate, this.currentUserId)
    assertRangeProtectionChanges(before, candidate, this.currentUserId)
    this.assertChartHostChanges(before, candidate); this.assertSheetCommentChanges(before, candidate)
    candidate.modified = this.editor.history.isDirty(id)
    return this.prepareWorkbookModelPublication(id, candidate, true)
  }

  /** Comment edits and relocation use actual old/new anchors and merge geometry. */
  private assertSheetCommentChanges(before: WorkbookModel, after: WorkbookModel): void {
    const previous = new Map(before.sheets.map(sheet => [sheet.id, sheet]))
    let changed = false
    for (const sheet of after.sheets) {
      const old = previous.get(sheet.id)
      if (!old) { changed ||= !!sheet.cellThreads?.length; continue }
      const points = changedSheetCommentRanges(old, sheet)
      if (!points.length) continue
      const ranges = [...points]
      for (const merges of new Set([old.mergedRanges, sheet.mergedRanges])) for (const merge of merges) {
        if (points.some(point => point.startRow >= merge.startRow && point.startRow <= merge.endRow
          && point.startCol >= merge.startCol && point.startCol <= merge.endCol)) ranges.push(merge)
      }
      changed = true
      if (!canViewWorksheetProtection(old, this.currentUserId) || !canEditWorksheetProtection(old, this.currentUserId)
        || !canViewProtectedRanges(old, ranges, this.currentUserId) || !canEditProtectedRanges(old, ranges, this.currentUserId)) {
        throw new Error('当前用户不能编辑此范围的单元格批注或评论。')
      }
    }
    if (changed || !equivalentModelData(before.metadata?.nativeThreadPeople, after.metadata?.nativeThreadPeople)) {
      assertWorkbookCellThreadBudget(after.sheets, after.metadata?.nativeThreadPeople)
    }
  }

  /** Chart mutations and history share actual old/new host-sheet authorization. */
  private assertChartHostChanges(before: WorkbookModel, after: WorkbookModel): void {
    if (JSON.stringify(before.charts ?? []) === JSON.stringify(after.charts ?? [])) return
    const previous = new Map((before.charts ?? []).map(chart => [chart.id, chart])), next = new Map((after.charts ?? []).map(chart => [chart.id, chart]))
    if (previous.size !== (before.charts?.length ?? 0) || next.size !== (after.charts?.length ?? 0)) throw new Error('图表 ID 必须唯一。')
    const changed = new Set([...new Set([...previous.keys(), ...next.keys()])]
      .filter(id => JSON.stringify(previous.get(id)) !== JSON.stringify(next.get(id))))
    for (const sheetId of new Set([...(before.charts ?? []).map(chart => chart.sheetId), ...(after.charts ?? []).map(chart => chart.sheetId)])) {
      const previousOrder = (before.charts ?? []).filter(chart => chart.sheetId === sheetId && next.get(chart.id)?.sheetId === sheetId).map(chart => chart.id)
      const nextOrder = (after.charts ?? []).filter(chart => chart.sheetId === sheetId && previous.get(chart.id)?.sheetId === sheetId).map(chart => chart.id)
      if (JSON.stringify(previousOrder) !== JSON.stringify(nextOrder)) for (const id of previousOrder) changed.add(id)
    }
    for (const id of changed) for (const chart of [previous.get(id), next.get(id)]) {
      if (!chart) continue
      const hosts = [before.sheets.find(sheet => sheet.id === chart.sheetId), after.sheets.find(sheet => sheet.id === chart.sheetId)].filter((sheet): sheet is SpreadsheetSheet => !!sheet)
      if (!hosts.length) throw new Error('图表宿主工作表不存在：' + chart.sheetId)
      if (hosts.some(sheet => !canEditWorksheetProtection(sheet, this.currentUserId))) throw new Error('图表宿主工作表受保护，当前用户没有编辑权限。')
    }
  }

  private advanceWorkbookRevision(id: string): void {
    const revision = (this.workbookRevisions.get(id) ?? 0) + 1
    this.workbookRevisions.set(id, revision)
    this.formulaGraphs.delete(id)
    if (!this.formulaCachePublications.has(id)) this.formulaCoordinator.invalidate(id, revision)
    this.formulaCandidateService.setRevision(id, revision)
    this.sheetFill.clearSession(id)
    this.numericIndexService.setDocumentRevision(id, revision)
    this.chartStatisticsService.setDocumentRevision(id, revision)
    this.queueContentPublication(id, 'workbook')
  }

  private replaceDocumentModel(id: string, model: DocumentModel): void {
    const previous = this.getDocumentModel(id)
    assertOfficeSignatureContentWrite(this, id, model)
    discardChangedUnsignedSignatureSource(previous, model)
    if (previous && previous !== model) cancelDocumentImageTasksForSource(previous)
    this.documents.set(id, model)
    if (id === this._activeDocumentId) this.editor.document.replace(model)
    else if (previous && !equivalentDocumentContent(previous, model)) this.advanceDocumentRevision(id)
    if (this.documentInput.revalidateModel(id, model, previous)) this.publishDocumentInputState(id)
  }

  private replaceDocumentHistorySnapshot(id: string, snapshot: DocumentModel, permissionAdminCommand: boolean,
    reviewProtection?: DocumentReviewProtectionPublication): void {
    this.assertAlive()
    this.assertContentUnitIdentity('document', id)
    const current = this.getDocumentModel(id)
    if (!current) throw new Error(`Document not found: ${id}`)
    const next = cloneModel(snapshot)
    const context = { documentId: id, userId: this.currentUserId, permissionAdminUserId: this.permissionAdminUserId,
      readOnly: this.isReadOnly, oformRoles: this.getDocumentFormRoles(id) }
    preserveDocumentZoomRatio(next, current)
    if (permissionAdminCommand) {
      if (this.currentUserId !== this.permissionAdminUserId) throw new Error('只有文档权限管理员可以撤销或重做权限规则。')
    } else {
      if (JSON.stringify(current.permissionRules ?? []) !== JSON.stringify(next.permissionRules ?? [])) throw new Error('内容历史不能覆盖当前的文档权限规则。')
      assertDocumentPermission(current.permissionRules ?? [], context, reviewProtection?.permission ?? 'edit',
        [...documentNoteMutationPermissionTargets(current, next), ...documentShapeMutationPermissionTargets(current, next),
          ...permissionTargetsForChangedParagraphRevisions(current, next), ...permissionTargetsForChangedTableRowRevisions(current, next),
          ...permissionTargetsForChangedTableFormatRevisions(current, next),
          ...permissionTargetsForChangedNoteRevisions(current, next)])
    }
    assertDocumentReviewProtectionPublication(current, next, reviewProtection, context)
    this.replaceDocumentModel(id, next)
  }

  private advanceDocumentRevision(id: string): void {
    this.documentRevisions.set(id, (this.documentRevisions.get(id) ?? 0) + 1)
    if (this.documentInput.invalidate(id)) this.publishDocumentInputState(id)
    this.queueContentPublication(id, 'document')
  }

  private queueContentPublication(unitId: string, kind: 'workbook' | 'document'): void {
    this.contentPublications.set(unitId, kind)
    if (this.contentPublicationScheduled) return
    this.contentPublicationScheduled = true
    queueMicrotask(() => {
      this.contentPublicationScheduled = false
      const entries = [...this.contentPublications]; this.contentPublications.clear()
      if (this.disposed) return
      for (const [unitId, kind] of entries) {
        const model = kind === OfficeKinds.Workbook ? this.getWorkbookModel(unitId) : this.getDocumentModel(unitId)
        if (model) this.publishObserverEvent('ContentChanged', () => ({ unitId, kind,
          modelRevision: kind === OfficeKinds.Workbook ? this.getWorkbookRevision(unitId) : this.getDocumentRevision(unitId) }))
      }
    })
  }

  private publishDocumentInputState(unitId: string): void {
    if (this.editor.history.isApplying || this.documentInputCommandDepth) { this.pendingDocumentInputPublications.add(unitId); return }
    this.pendingDocumentInputPublications.delete(unitId)
    const session = this.documentInput.get(unitId), revision = this.getDocumentModel(unitId) ? this.getDocumentRevision(unitId) : undefined
    const snapshot: DocumentInputSession | undefined = session ? { ...session, marks: this.getDocumentInputMarks(unitId) } : undefined
    this.publishObserverEvent('DocumentInputStateChanged', () => ({ unitId, ...(snapshot ? { state: cloneDocumentInputSession(snapshot) } : {}) }),
      () => this.documentInput.get(unitId)?.generation === session?.generation
        && this.documentInput.get(unitId)?.valid === session?.valid
        && (!this.getDocumentModel(unitId) ? revision === undefined : this.getDocumentRevision(unitId) === revision))
  }

  private commitDocumentEditorCommand(commandId: string, request: DocumentEditorCommandRequest, amendment?: HistorySavepoint): DocumentEditorCommandResult {
    this.documentInputCommandDepth++
    let result: DocumentEditorCommandResult | undefined
    try {
      result = this.applyDocumentEditorTransaction(commandId, request, amendment)
      return result
    } finally {
      const recheck = result ? this.captureDocumentResultSelection(request, result) : undefined
      this.documentInputCommandDepth--
      if (!this.documentInputCommandDepth && !this.editor.history.isApplying) {
        const ids = [...this.pendingDocumentInputPublications]
        this.pendingDocumentInputPublications.clear()
        for (const id of ids) if (this.getDocumentModel(id)) this.publishDocumentInputState(id)
      }
      recheck?.()
    }
  }

  private applyDocumentEditorTransaction(commandId: string, request: DocumentEditorCommandRequest, amendment?: HistorySavepoint): DocumentEditorCommandResult {
    if (isDocumentShapeCommandId(commandId)) assertDocumentShapeRequestData(request)
    if (isDocumentTableMutation(commandId)) assertDocumentTableRequestData(request)
    assertDocumentEditorCommandRequest(request, commandId)
    if (request.command.id === 'doc.command.set-document-permission-rules') throw new Error('Permission rules use their administrator command')
    const current = this.getDocumentModel(request.unitId)
    if (!current) throw new Error(`Document not found: ${request.unitId}`)
    request = resolveDocumentTableEditorRequest(current, request)
    request = resolveDocumentShapeEditorRequest(current, request)
    if (request.command.id === 'doc.command.set-document-permission-rules') throw new Error('Permission rules use their administrator command')
    const editorCommandLabel = DOCUMENT_EDITOR_COMMAND_LABELS[request.command.id]
    const revision = this.getDocumentRevision(request.unitId), session = this.documentInput.get(request.unitId)
    const generation = session?.generation
    if (request.expectedRevision !== undefined && request.expectedRevision !== revision) throw new Error('文档内容已更改，请重新执行编辑。')
    if (request.expectedHistoryGeneration !== undefined
      && request.expectedHistoryGeneration !== this.editor.history.captureSavepoint(request.unitId).generation) {
      throw new Error('文档历史或打开代数已更改，请重新执行编辑。')
    }
    const sourceCurrent = !Object.hasOwn(request, 'inputGeneration') || request.inputGeneration === generation
    if (isDocumentTableMutation(commandId) && !sourceCurrent) throw new Error('表格命令的输入选区已改变，请重新执行。')
    if (isDocumentShapeCommandId(commandId) && !sourceCurrent) throw new Error('形状命令的输入选区已改变，请重新执行。')
    if (isDocumentBookmarkCommand(request.command) && !sourceCurrent) throw new Error('书签命令的输入选区已改变，请重新执行。')
    if (documentContentControlCommandIsTextInput(request.command) && !sourceCurrent) throw new Error('输入选区已更改，请重新执行编辑。')
    const fieldRefresh = request.command.id === 'doc.command.refresh-header-footer-fields' || request.command.id === 'doc.command.update-selected-fields' ? request.command : undefined
    const tocRefresh = request.command.id === 'doc.command.update-table-of-contents' || request.command.id === 'doc.command.delete-table-of-contents'
    if (fieldRefresh && !sourceCurrent) throw new Error('字段更新选区已更改，请重新执行。')
    if (tocRefresh && !sourceCurrent) throw new Error('目录更新选区已更改，请重新执行。')
    const activeId = this._activeDocumentId, activeKind = this.editor.state.activeKind
    const hostCurrent = () => this._activeDocumentId === activeId && this.editor.state.activeKind === activeKind
    const context = { documentId: request.unitId, userId: this.currentUserId, permissionAdminUserId: this.permissionAdminUserId,
      oformRoles: this.getDocumentFormRoles(request.unitId) }
    const pendingFormat = sourceCurrent && (request.command.id === 'doc.command.format-text' || request.command.id === 'doc.command.change-font-size')
      ? this.getDocumentInputMarks(request.unitId, request.selection, request.command.story, request.command.host) : {}
    const prepared = prepareCollapsedDocumentInputFormat(current, request, context, pendingFormat)
    const clearInput = prepareDocumentClearFormattingInput(current, request, context)
    if (clearInput && !sourceCurrent) throw new Error('输入选区已更改，请重新清除格式。')
    if (prepared) {
      if (!sourceCurrent) throw new Error('输入选区已更改，请重新设置格式。')
      if (this.getDocumentRevision(request.unitId) !== revision) throw new Error('文档内容已更改，请重新设置输入格式。')
      const inputChanged = this.documentInput.format(request.unitId, prepared.location, prepared.patch, revision)
      const expectedGeneration = inputChanged ? (generation ?? 0) + 1 : generation
      if (inputChanged) this.publishDocumentInputState(request.unitId)
      const latest = this.documentInput.get(request.unitId)
      const selectionCurrent = !!this.getDocumentModel(request.unitId) && this.getDocumentRevision(request.unitId) === revision
        && hostCurrent() && latest?.valid === true && latest.generation === expectedGeneration
        && sameDocumentInputLocation(latest.location, prepared.location)
      return { changed: false, selection: prepared.selection, inputChanged, selectionCurrent, modelRevision: revision,
        ...(prepared.location.kind === 'body' && prepared.location.host ? { host: { ...prepared.location.host } } : {}) }
    }
    const globalCommand = request.command.id === 'doc.command.set-section-header-footer' || request.command.id === 'doc.command.set-section-setup'
      || request.command.id === 'docs.command.page-setup' || request.command.id === 'doc.command.set-document-watermarks'
      || request.command.id === 'doc.command.set-font-asset' || request.command.id === 'doc.command.remove-font-asset'
      || request.command.id === SET_DOCUMENT_HEADING_COLLAPSED_COMMAND || isDocumentBookmarkCommand(request.command) || !!fieldRefresh || tocRefresh
    // Global commands still operate on the full model. Their view selection
    // retains its independent block host instead of being resolved as body text.
    const selectionHost = request.selectionHost !== undefined ? request.selectionHost ?? undefined
      : request.command.host ?? (globalCommand && sourceCurrent && session?.valid && session.modelRevision === revision
        && session.location.kind === 'body' ? session.location.host : undefined)
    const sourceStored = globalCommand && sourceCurrent && session?.valid === true && session.modelRevision === revision
      && session.location.kind === 'body' && session.location.stored === true && sameDocumentBlockHost(session.location.host, selectionHost)
    const selectionModel = sourceStored ? documentModelForStoredBlockHost : documentModelForBlockHost
    const sourceModel = selectionHost ? selectionModel(current, selectionHost) : current
    const sourceSelectionUsable = sourceModel.blocks.length > 0
    const sourceSelection = (request.command.id === 'doc.command.insert-paragraph' || request.command.id === 'doc.command.insert-public-rule'
      || request.command.id === 'doc.command.replace-public-range') && !sourceModel.blocks.length
      ? cloneDocumentSelection(request.selection)
      : request.command.id === DOCUMENT_PAGE_SETUP_COMMAND && !textTargets(sourceModel).length
      ? sourceSelectionUsable ? { anchor: clampPoint(sourceModel, request.selection.anchor), focus: clampPoint(sourceModel, request.selection.focus) }
        : cloneDocumentSelection(request.selection)
      : resolveDocumentEditorSelection(sourceModel, request.selection)
    const sessionStory = globalCommand && request.selectionHost === undefined && sourceCurrent && session?.valid
      && session.modelRevision === revision && session.location.kind === 'story' ? session.location.range : undefined
    const story = request.command.id === 'doc.command.set-section-header-footer' ? request.command.input?.range ?? sessionStory
      : request.command.id === 'doc.command.format-text' || request.command.id === 'doc.command.clear-formatting'
        || request.command.id === 'doc.command.change-font-size' ? request.command.story
      : sessionStory
    const preserveTocAuxiliaryInput = (request.command.id === SET_DOCUMENT_HEADING_COLLAPSED_COMMAND
      || (request.command.id === DOCUMENT_TOC_UPDATE_COMMAND || request.command.id === DOCUMENT_TOC_DELETE_COMMAND)
        && request.command.preserveInputSelection === true) && sourceCurrent && session?.valid === true
      && (session.location.kind === 'story' || !!session.location.host)
    const sourceLocation = preserveTocAuxiliaryInput ? cloneDocumentInputSession(session!).location : documentInputLocation(sourceSelection, story, selectionHost, sourceStored)
    // Explicit text/formula ranges can differ from the current caret. They
    // advance the input session unless a command observer already navigated.
    const replacesInput = request.command.id === 'doc.command.insert-text' || request.command.id === 'doc.command.insert-latex-formula'
    const preserveApiInput = request.command.preserveInputSelection === true
      && (request.command.id === 'doc.command.insert-paragraph' || request.command.id === 'doc.command.remove-paragraph'
        || request.command.id === 'doc.command.toggle-checklist-item' || request.command.id === 'doc.command.delete-public-range'
        || request.command.id === 'doc.command.insert-public-rule' || request.command.id === 'doc.command.replace-public-range')
    const tracksSelection = !preserveApiInput && sourceSelectionUsable && sourceCurrent
      && (replacesInput || !session?.valid || sameDocumentInputLocation(session.location, sourceLocation))
    let input: RunPatch | undefined
    let command = request.command
    if (command.id === 'doc.command.insert-text' || command.id === 'doc.command.insert-latex-formula') {
      input = mergeDocumentInputMarks(sourceCurrent ? this.getDocumentInputMarks(request.unitId, sourceSelection, undefined, selectionHost) : {}, command.marks ?? {})
      command = { ...command, marks: input }
    }
    if (command.id === DOCUMENT_TOC_INSERT_COMMAND) input = {}
    const mutationSelection = selectionHost && !command.host && command.id !== DOCUMENT_PAGE_SETUP_COMMAND
      ? sanitizeDocumentInputSelection(current, sourceSelection) : sourceSelection
    const effective: DocumentEditorCommandRequest = { ...request, selection: mutationSelection, command }
    let selection = sourceSelection, storyAdvance: DocumentInputLocation | undefined
    const selectedFieldHost = fieldRefresh?.id === 'doc.command.update-selected-fields'
      ? fieldRefresh.host ?? (!fieldRefresh.bodySelection ? selectionHost : undefined) : fieldRefresh?.host
    const fieldRequest: DocumentStoryFieldRefreshRequest | undefined = fieldRefresh ? { locale: fieldRefresh.locale, timestamp: fieldRefresh.timestamp,
      onOpen: fieldRefresh.onOpen, ...(selectedFieldHost ? { host: selectedFieldHost } : {}),
      ...(fieldRefresh.id === 'doc.command.update-selected-fields' ? { stories: fieldRefresh.stories ?? [],
        bodySelection: fieldRefresh.bodySelection ?? (!fieldRefresh.stories?.length ? sourceSelection : undefined) } : {}) } : undefined
    // An opening host can have a different local caret from the existing input
    // session. Map both through the same field replacements; cache publication
    // must not discard the authoritative session's typing preferences.
    const cacheSession = fieldRequest?.onOpen && session?.valid && session.modelRevision === revision ? session : undefined
    const fieldRefreshPlan = fieldRequest ? prepareDocumentStoryFieldRefresh(current, fieldRequest, context, sourceSelection,
      cacheSession?.location.kind === 'body' ? [{ selection: cacheSession.location.selection, host: cacheSession.location.host, stored: cacheSession.location.stored === true }] : undefined,
      selectionHost, sourceStored) : undefined
    const cacheInputLocation = cacheSession && (cacheSession.location.kind === 'body'
      ? documentInputLocation(fieldRefreshPlan?.mappedAdditionalBodySelections?.[0] ?? cacheSession.location.selection, undefined,
        fieldRefreshPlan?.mappedAdditionalBodySelectionHosts?.[0] ?? cacheSession.location.host, cacheSession.location.stored === true)
      : cacheSession.location)
    // Read-only/unsupported/no-selection refreshes succeed without entering a content mutation.
    if (fieldRefreshPlan) selection = fieldRefreshPlan.selection ?? sourceSelection
    const cachePublication = fieldRequest?.onOpen ? this.publishDocumentFieldCaches(request.unitId, fieldRequest, fieldRefreshPlan) : undefined
    let initialHeadingPublication = true
    const restoreHeadingSelection = request.command.id === SET_DOCUMENT_HEADING_COLLAPSED_COMMAND && session?.valid && tracksSelection
      ? (direction: 'undo' | 'redo') => {
        if (initialHeadingPublication) { initialHeadingPublication = false; return }
        const model = this.getDocumentModel(request.unitId)
        if (!model) return
        const original = cloneDocumentInputSession(session).location
        const location = direction === 'undo' || original.kind === 'story' || original.host
          ? original : documentInputLocation(cloneDocumentSelection(selection))
        this.documentInput.select(request.unitId, location, this.getDocumentRevision(request.unitId))
        this.publishDocumentInputState(request.unitId)
      } : undefined
    const changed = cachePublication ? cachePublication.changed
      : (!fieldRefresh || fieldRefreshPlan !== undefined) && this.commitDocumentTransaction(request.unitId, editorCommandLabel, model => {
      if (fieldRefreshPlan) {
        applyDocumentFieldRefreshPlan(model, fieldRefreshPlan)
        selection = fieldRefreshPlan.selection ?? sourceSelection
        return
      }
      const appliedSelection = applyDocumentEditorCommand(model, effective, context)
      const scoped = selectionHost && !command.host ? selectionModel(model, selectionHost) : undefined
      selection = scoped?.blocks.length ? sanitizeDocumentInputSelection(scoped, sourceSelection, true)
        : scoped ? cloneDocumentSelection(sourceSelection) : appliedSelection
      if (request.command.id === 'doc.command.set-section-header-footer' && request.command.input) {
        storyAdvance = prepareDocumentStoryInputAdvance(current, model, sourceSelection, request.command.sectionId,
          request.command.input, session, revision, context)
      }
    }, false, amendment, restoreHeadingSelection)
    let expectedGeneration = generation
    let fieldInputPreserved = true, inputChanged = false
    const modelRevision = revision + (changed ? 1 : 0)
    if (this.getDocumentModel(request.unitId) && this.getDocumentRevision(request.unitId) === modelRevision
      && this.documentInput.get(request.unitId)?.generation === generation && hostCurrent()) {
      if (preserveApiInput) {
        // API mutation targets are independent of the interactive input owner.
        // Keep a checked session on its own host and map only its real content
        // offsets; stale/no-session callers never create a new caret or marks.
        if (changed && session?.valid && session.modelRevision === revision) {
          const updated = this.getDocumentModel(request.unitId)!
          const location = mapDocumentApiInputLocation(current, updated, session.location, command)
          const preserved = location && this.documentInput.completeUnchangedSelection(request.unitId, session, modelRevision,
            location, location.kind === 'body', location.kind === 'story')
          if (preserved) expectedGeneration = (generation ?? 0) + 1
          else this.documentInput.invalidate(request.unitId)
          this.publishDocumentInputState(request.unitId)
        }
      } else if (clearInput && tracksSelection) {
        // Clearing a blank/whitespace caret changes paragraph content first.
        // Publish default typing marks only while its original owner survives.
        inputChanged = this.documentInput.format(request.unitId, clearInput.location, clearInput.patch, modelRevision)
        if (inputChanged) {
          expectedGeneration = (generation ?? 0) + 1
          this.publishDocumentInputState(request.unitId)
        }
      } else if (!sourceSelectionUsable) {
        fieldInputPreserved = false
        if (this.documentInput.invalidate(request.unitId)) this.publishDocumentInputState(request.unitId)
      } else if (changed && cacheInputLocation && cacheSession) {
        fieldInputPreserved = this.documentInput.completeUnchangedSelection(request.unitId, cacheSession, modelRevision,
          cacheInputLocation, cacheInputLocation.kind === 'body')
        if (!fieldInputPreserved) this.documentInput.clearMarks(request.unitId)
        expectedGeneration = (generation ?? 0) + 1
        this.publishDocumentInputState(request.unitId)
      } else if (changed && fieldRequest?.onOpen) {
        // Already invalid drafts stay invalid. A derived cache update neither
        // revives a stale location nor clears its retained typing preferences.
      } else if (changed && globalCommand && tracksSelection && session?.valid && !storyAdvance) {
        fieldInputPreserved = this.documentInput.completeUnchangedSelection(request.unitId, session, modelRevision,
          preserveTocAuxiliaryInput ? sourceLocation : sourceLocation.kind === 'body'
            ? documentInputLocation(selection, undefined, fieldRefreshPlan?.host ?? selectionHost, sourceLocation.stored === true) : sourceLocation, sourceLocation.kind === 'body')
        if (!fieldInputPreserved) this.documentInput.clearMarks(request.unitId)
        expectedGeneration = (generation ?? 0) + 1
        this.publishDocumentInputState(request.unitId)
      } else if (storyAdvance && generation !== undefined) {
        this.documentInput.allowAdvance(request.unitId, storyAdvance, modelRevision, generation)
      } else if (changed && input && tracksSelection) {
        const location = documentInputLocation(selection, undefined, selectionHost)
        if (this.documentInput.completeInput(request.unitId, location, input, revision + 1, generation)) {
          expectedGeneration = (generation ?? 0) + 1
          this.publishDocumentInputState(request.unitId)
        }
      } else if (changed && tracksSelection && sourceLocation.kind === 'body') {
        this.documentInput.select(request.unitId, documentInputLocation(selection, undefined, selectionHost, sourceLocation.stored === true), modelRevision)
        expectedGeneration = (generation ?? 0) + 1
        this.publishDocumentInputState(request.unitId)
      } else if (changed) {
        this.documentInput.clearMarks(request.unitId)
        expectedGeneration = generation === undefined ? undefined : generation + 1
        this.publishDocumentInputState(request.unitId)
      } else if (tracksSelection && sourceLocation.kind === 'body' && !sameDocumentInputLocation(sourceLocation, documentInputLocation(selection, undefined, selectionHost, sourceLocation.stored === true))) {
        this.documentInput.select(request.unitId, documentInputLocation(selection, undefined, selectionHost, sourceLocation.stored === true), revision)
        expectedGeneration = (generation ?? 0) + 1
        this.publishDocumentInputState(request.unitId)
      }
    }
    const selectionCurrent = tracksSelection && fieldInputPreserved && !!this.getDocumentModel(request.unitId) && hostCurrent()
      && this.getDocumentRevision(request.unitId) === modelRevision && this.documentInput.get(request.unitId)?.generation === expectedGeneration
    const resultHost = fieldRefreshPlan?.host ?? selectionHost
    return { changed, selection, selectionCurrent, modelRevision, ...(inputChanged ? { inputChanged: true } : {}), ...(resultHost ? { host: { ...resultHost } } : {}), ...(sourceStored ? { stored: true as const } : {}),
      ...(cachePublication ? { fieldCache: { ...cachePublication.state, inputGeneration: expectedGeneration } } : {}) }
  }

  private commitIndexedDocumentInput(unitId: string, startOffset: number, endOffset: number, text: string, expectedRevision?: number): boolean {
    if (typeof unitId !== 'string' || !unitId.trim() || typeof text !== 'string') throw new TypeError('文档输入参数无效。')
    const current = this.getDocumentModel(unitId)
    if (!current) throw new Error(`Document not found: ${unitId}`)
    if (expectedRevision !== undefined && (!Number.isSafeInteger(expectedRevision) || expectedRevision !== this.getDocumentRevision(unitId))) {
      throw new Error('文档内容已更改，请重新执行编辑。')
    }
    const selection = documentSelectionAtBodyRange(current, startOffset, endOffset)
    assertDocumentPermission(current.permissionRules ?? [], { documentId: unitId, userId: this.currentUserId }, 'edit',
      permissionTargetsForRange(current, startOffset, endOffset))
    if (selection) return this.commitDocumentEditorCommand('doc.command.insert-text', {
      unitId, selection, command: { id: 'doc.command.insert-text', text },
    }).changed
    if (!text) return false
    return this.commitDocument(unitId, '输入文本', model => {
      const paragraph = createParagraph('', model.defaultStyle?.text)
      if (model.defaultStyle) paragraph.style = { ...model.defaultStyle.paragraph }
      model.blocks.unshift(paragraph)
      const point = { blockId: paragraph.id, offset: 0 }
      applyDocumentEditorCommand(model, { unitId, selection: { anchor: point, focus: point }, command: { id: 'doc.command.insert-text', text } },
        { documentId: unitId, userId: this.currentUserId })
    })
  }

  private registerBuiltinCommands(): void {
    this.stopModelSync.push(registerSheetActivationCommands(this).dispose)
    this.stopModelSync.push(registerOfficeHistoryCommands(this).dispose)
    this.stopModelSync.push(registerOfficeExportCommands(this).dispose)
    this.stopModelSync.push(registerOfficeSignatureCommands(this).dispose)
    this.stopModelSync.push(registerOfficeChatCommands(this).dispose)
    this.stopModelSync.push(registerOfficeExternalAccessCommands(this).dispose)
    registerOfficeEmbedCommands(this)
    registerOfficeOleCommands(this)
    this.stopModelSync.push(() => disposeOfficeOleFor(this))
    for (const id of [OPEN_FEATURE_SEARCH, TOGGLE_SHORTCUT_PANEL] as const) {
      this.registerCommand<unknown, boolean>(id, params => {
        const activeId = this.focusedWorkbenchUnitId
        const requestedId = commandUnitId(params)
        if (requestedId !== undefined && requestedId !== activeId) return false
        return this.workbenchUiOwners.resolve(activeId, params)?.run(id) ?? false
      })
    }
    for (const id of CONTENT_HISTORY_COMMAND_IDS) {
      const action = contentHistoryCommandAction(id)
      if (!action) throw new Error(`Unknown history command: ${id}`)
      this.registerCommand<unknown, boolean>(id, params => {
        const target = resolveContentHistoryTarget(id, params, {
          kind: this.editor.state.activeKind, workbookId: this._activeWorkbookId, documentId: this._activeDocumentId,
        }, (kind, unitId) => Boolean(kind === OfficeKinds.Workbook ? this.getWorkbookModel(unitId) : this.getDocumentModel(unitId)))
        return this.replayContentHistory(target.kind, target.unitId, action.direction, id)
      })
    }
    const focusNote = <T>(unitId: string, resolve: (model: DocumentModel, userId: string) => T | undefined,
      same: (next: T, initial: T) => boolean, select: (focus: T, revision: number) => boolean) => {
      const model = this.getDocumentModel(unitId), session = this.documentInput.get(unitId)
      const userId = this.currentUserId, revision = this.getDocumentRevision(unitId)
      if (!model || !session || !this.documentInput.canSelectNote(unitId, revision, session.generation)) return false
      const current = () => this.getDocumentModel(unitId) === model && this.currentUserId === userId
        && this.getDocumentRevision(unitId) === revision && this.documentInput.get(unitId)?.generation === session.generation
      const initial = resolve(model, userId)
      if (!initial || !current()) return false
      if (this._activeDocumentId !== unitId || this.editor.state.activeKind !== OfficeKinds.Document) this.activateDocument(unitId)
      if (!current()) return false
      const resolved = resolve(model, userId)
      if (!resolved || !same(resolved, initial) || !current() || this._activeDocumentId !== unitId
        || this.editor.state.activeKind !== OfficeKinds.Document || !select(resolved, revision)) return false
      this.publishDocumentInputState(unitId)
      return true
    }
    this.registerCommand<{ unitId: string }, boolean>(CLEAR_DOCUMENT_NOTE_FOCUS_OPERATION, ({ unitId }) => {
      if (this._activeDocumentId !== unitId || this.editor.state.activeKind !== OfficeKinds.Document
        || !this.documentInput.clearNoteFocus(unitId)) return false
      this.publishDocumentInputState(unitId)
      return true
    })
    this.registerCommand<DocumentNoteObjectRequest, boolean>(SET_DOCUMENT_NOTE_OBJECT_FOCUS_OPERATION, ({ unitId, focus }) =>
      focusNote<DocumentNoteObjectFocus>(unitId,
        (model, userId) => resolveDocumentNoteObjectFocus(model, focus, { documentId: unitId, userId, oformRoles: this.getDocumentFormRoles(unitId) }),
        (next, initial) => next.imageId === initial.imageId && sameDocumentBlockHost(next.host, initial.host),
        (resolved, revision) => this.documentInput.selectNoteObject(unitId, resolved, revision)))
    this.registerCommand<DocumentNoteTableRequest, boolean>(SET_DOCUMENT_NOTE_TABLE_FOCUS_OPERATION, ({ unitId, focus }) =>
      focusNote<DocumentNoteTableFocus>(unitId,
        (model, userId) => resolveDocumentNoteTableFocus(model, focus, { documentId: unitId, userId, oformRoles: this.getDocumentFormRoles(unitId) }),
        sameDocumentNoteTableFocus, (resolved, revision) => this.documentInput.selectNoteTable(unitId, resolved, revision)))
    this.registerCommand<DocumentNoteImageRequest, boolean>(EDIT_DOCUMENT_NOTE_IMAGE_COMMAND, request => {
      if (this._activeDocumentId !== request.unitId || this.editor.state.activeKind !== OfficeKinds.Document) return false
      this.assertCommandEnabled(request.command.id, request.unitId)
      return editNoteImage(this, request, () => this.publishDocumentInputState(request.unitId))
    })
    this.registerCommand<DocumentInputSelectionRequest, boolean>(SET_DOCUMENT_INPUT_SELECTION_OPERATION, params => {
      const request = parseDocumentInputSelectionRequest(params), model = this.getDocumentModel(request.unitId)
      if (!model) throw new Error(`Document not found: ${request.unitId}`)
      const context = { documentId: request.unitId, userId: this.currentUserId, oformRoles: this.getDocumentFormRoles(request.unitId) }
      resolveDocumentInputLocation(model, request.selection, request.story, context, undefined, request.host, request.stored)
      if (this._activeDocumentId !== request.unitId || this.editor.state.activeKind !== OfficeKinds.Document) this.activateDocument(request.unitId)
      if (this._activeDocumentId !== request.unitId || this.editor.state.activeKind !== OfficeKinds.Document) return false
      const current = this.getDocumentModel(request.unitId)
      if (!current) return false
      const { location } = resolveDocumentInputLocation(current, request.selection, request.story, context, undefined, request.host, request.stored)
      const changed = this.documentInput.select(request.unitId, location, this.getDocumentRevision(request.unitId))
      this.publishDocumentInputState(request.unitId)
      return changed
    })
    this.registerCommand<{ unitId: string }, boolean>(CLEAR_DOCUMENT_INPUT_MARKS_OPERATION, request => {
      if (!request || typeof request.unitId !== 'string' || !request.unitId.trim()) throw new TypeError('文档标识无效。')
      if (!this.getDocumentModel(request.unitId)) throw new Error(`Document not found: ${request.unitId}`)
      const changed = this.documentInput.clearMarks(request.unitId)
      this.publishDocumentInputState(request.unitId)
      return changed
    })
    this.registerCommand<DocumentInputSelectionRequest, boolean>(ADVANCE_DOCUMENT_INPUT_MARKS_OPERATION, params => {
      const request = parseDocumentInputSelectionRequest(params), model = this.getDocumentModel(request.unitId)
      if (!model) throw new Error(`Document not found: ${request.unitId}`)
      if (this._activeDocumentId !== request.unitId || this.editor.state.activeKind !== OfficeKinds.Document) return false
      const { location } = resolveDocumentInputLocation(model, request.selection, request.story,
        { documentId: request.unitId, userId: this.currentUserId }, 'edit', request.host, request.stored)
      const revision = this.getDocumentRevision(request.unitId), generation = this.documentInput.get(request.unitId)?.generation
      const changed = this.documentInput.advance(request.unitId, location, revision)
      if (changed) this.publishDocumentInputState(request.unitId)
      const state = this.documentInput.get(request.unitId)
      return changed && this._activeDocumentId === request.unitId && this.editor.state.activeKind === OfficeKinds.Document
        && this.getDocumentRevision(request.unitId) === revision && state?.valid === true
        && state.generation === (generation ?? 0) + 1 && sameDocumentInputLocation(state.location, location)
    })
    this.registerCommand<unknown, boolean>(SET_SHEET_SELECTIONS_OPERATION, params => {
      const request = parseSheetSelectionOperation(params)
      return this.applySelections(request.unitId, request.sheetId, request.ranges, request.options)
    })
    this.registerCommand<unknown, boolean>(SELECT_SHEET_RANGE_COMMAND, params => {
      const request = parseSheetSelectionOperation(params, true)
      return this.executeCommandSync(SET_SHEET_SELECTIONS_OPERATION, request)
    })
    this.registerCommand<unknown, boolean>(MOVE_SHEET_SELECTION_ENTER_TAB_COMMAND, params => {
      const request = parseSheetSelectionShortcut(params, { unitId: this._activeWorkbookId, sheetId: this.editor.workbook.model.activeSheetId }, unitId => {
        const workbook = this.getWorkbookModel(unitId)
        if (!workbook) throw new Error(`Workbook not found: ${unitId}`)
        return workbook.activeSheetId
      })
      const workbook = this.getWorkbookModel(request.unitId)
      if (!workbook) throw new Error(`Workbook not found: ${request.unitId}`)
      this.assertCanViewWorksheet(request.unitId, request.sheetId)
      const sheet = requireSheet(workbook, request.sheetId), current = this.getSelectionState(request.unitId, request.sheetId)
      if (!current) return false
      const state = normalizeSheetSelection(current.ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow,
        startCol: range.startColumn, endCol: range.endColumn, ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) })), sheet, current)
      const filtered = (workbook.tables ?? []).filter(table => table.sheetId === sheet.id).flatMap(table => table.autoFilter?.filteredRows ?? [])
      const plan = planSheetSelectionShortcut(state, request.direction, request.key,
        { ...sheet, rowCount: sheet.rowCount ?? 1_048_576, columnCount: sheet.columnCount ?? 16_384, filteredRows: sheet.autoFilter?.filteredRows },
        this.sheetSelections.getTabStart(request.unitId, request.sheetId), filtered)
      if (!plan) return false
      const expected = this.apiSheetSelection(request.unitId, request.sheetId, plan.selection)
      const changed = this.executeCommandSync<unknown, boolean>(SET_SHEET_SELECTIONS_OPERATION,
        { unitId: request.unitId, sheetId: request.sheetId, ranges: expected.ranges, options: expected })
      // A listener may select another cell while the operation publishes. Keep its newer selection authoritative.
      if (JSON.stringify(this.getSelectionState(request.unitId, request.sheetId)) === JSON.stringify(expected)) {
        this.sheetSelections.setTabStart(request.unitId, request.sheetId, plan.tabStart)
      }
      return changed
    })
    registerSheetRangeEditorCommands(this)
    registerDocumentMailMergeCommands(this, this.computeClient)
    registerDocumentRevisionCommands(this, this.computeClient)
    registerDocumentSpellingCommands(this, this.documentSpellingOptions)
    registerSheetCellNoteCommands(this)
    registerSheetCellThreadCommands(this)
    this.stopModelSync.push(registerSheetNativeProtectionCommands(this, this.computeClient).dispose)
    this.stopModelSync.push(registerWorkbookNativeProtectionCommands(this, this.computeClient).dispose)
    this.stopModelSync.push(registerWorkbookRevisionCommands(this).dispose)
    this.stopModelSync.push(registerNativeEditableRangeCommands(this, this.computeClient, this.nativeEditableRangeSessions).dispose)
    this.stopModelSync.push(registerSheetTextToColumnsCommands(this, this.computeClient).dispose)
    this.stopModelSync.push(registerSheetTextImportCommands(this, this.computeClient).dispose)
    this.stopModelSync.push(registerSheetXmlImportCommands(this, () => this.createParserClient()).dispose)
    this.stopModelSync.push(registerSheetRemoveDuplicatesCommands(this, this.computeClient).dispose)
    this.stopModelSync.push(registerSheetGoalSeekCommands(this, this.computeClient).dispose)
    this.stopModelSync.push(registerSheetSolverCommands(this, this.computeClient).dispose)
    registerSheetFilterPanelCommands(this)
    this.stopModelSync.push(registerSheetFunctionCommands(this).dispose)
    this.stopModelSync.push(registerSheetCellInputCommands(this).dispose)
    this.stopModelSync.push(registerSheetCellInlineFormatCommands(this).dispose)
    this.stopModelSync.push(registerSheetDefaultStyleCommands(this).dispose)
    this.stopModelSync.push(registerSheetStyleCatalogCommands(this).dispose)
    this.stopModelSync.push(registerSheetCustomMetadataCommands(this).dispose)
    this.stopModelSync.push(registerSheetRangeThemeCommands(this).dispose)
    this.stopModelSync.push(registerSheetImageCommands(this).dispose)
    this.stopModelSync.push(registerSheetDrawingCommands(this).dispose)
    this.stopModelSync.push(registerSheetShapeCommands(this).dispose)
    this.stopModelSync.push(registerDocumentShapeUiCommands(this).dispose)
    this.stopModelSync.push(registerSheetClipboardCommands(this, this.computeClient).dispose)
    this.stopModelSync.push(registerSheetFillCommands(this, this.computeClient).dispose)
    this.stopModelSync.push(registerSheetViewOperations(this).dispose)
    this.stopModelSync.push(registerChartSheetCommands(this).dispose)
    this.stopModelSync.push(registerSheetLifecycleCommands(this).dispose, registerSheetGridlineCommands(this).dispose, registerSheetFreezeCommands(this).dispose)
    this.stopModelSync.push(registerSheetTabUiCommands(this).dispose)
    this.stopModelSync.push(registerSheetPivotChartUiCommands(this).dispose)
    this.stopModelSync.push(registerSheetPivotTableUiCommands(this).dispose)
    this.stopModelSync.push(registerSheetAxisDimensionCommands(this).dispose)
    this.stopModelSync.push(registerSheetAxisVisibilityCommands(this).dispose)
    this.stopModelSync.push(registerSheetAxisStructureCommands(this).dispose)
    this.stopModelSync.push(registerSheetCellShiftCommands(this).dispose)
    this.stopModelSync.push(registerSheetConditionalFormattingCommands(this).dispose)
    this.stopModelSync.push(registerSheetTableCommands(this).dispose)
    this.stopModelSync.push(registerSheetTableFilterCommands(this).dispose)
    this.stopModelSync.push(registerSheetTableColumnCommands(this).dispose)
    this.stopModelSync.push(registerSheetTableRowCommands(this).dispose)
    this.stopModelSync.push(registerSheetTableConfigCommands(this).dispose)
    this.stopModelSync.push(registerSheetTableThemeCommands(this).dispose)
    this.stopModelSync.push(registerSheetTableConvertCommands(this).dispose)
    this.stopModelSync.push(registerSheetTableDesignCommands(this).dispose)
    this.stopModelSync.push(registerSheetWatermarkCommands(this).dispose)
    this.stopModelSync.push(registerSheetPrintCommands(this).dispose)
    this.stopModelSync.push(registerWorkbookExternalLinkCommands(this, () => this.createParserClient()).dispose)
    if (this.authority === this) this.stopModelSync.push(registerWorkbookExternalLinkRefresh(this,
      unitId => workbookExternalLinkTaskRunning(this, unitId), this.workbookExternalLinkRefreshIntervalMs).dispose)
    this.stopModelSync.push(registerSheetLegacyQueryCommands(this).dispose)
    this.stopModelSync.push(this.registerCommand(WORKBOOK_PROTECTION_PERMISSION_COMMAND, (raw: unknown) => {
      const input = workbookProtectionPermissionCommandInput(raw)
      if (this.currentUserId !== this.permissionAdminUserId) throw new Error('只有权限管理员可以修改工作簿保护权限。')
      if (!this.getWorkbookModel(input.unitId)) throw new Error(`Workbook not found: ${input.unitId}`)
      this.getWorkbookProtectionPermissions(input.unitId)
      if (input.expectedGeneration !== undefined && input.expectedGeneration !== this.getWorkbookProtectionPermissionGeneration(input.unitId)) throw new Error('工作簿保护权限已改变，请重新设置。')
      return this.workbookProtectionPermissions.set(input.unitId, input.permissions)
    }).dispose)
    this.stopModelSync.push(this.registerCommand(WORKBOOK_OUTPUT_PERMISSION_COMMAND, (raw: unknown) => {
      const input = workbookOutputPermissionCommandInput(raw)
      if (this.currentUserId !== this.permissionAdminUserId) throw new Error('只有权限管理员可以修改工作簿输出权限。')
      if (!this.getWorkbookModel(input.unitId)) throw new Error(`Workbook not found: ${input.unitId}`)
      if (input.expectedGeneration !== undefined && input.expectedGeneration !== this.workbookOutputPermissions.generation(input.unitId)) throw new Error('工作簿输出权限已改变，请重新设置。')
      const changed = this.workbookOutputPermissions.set(input.unitId, input.permissions)
      const generation = this.workbookOutputPermissions.generation(input.unitId)
      if (changed) this.publishObserverEvent('WorkbookOutputPermissionsChanged', () => ({ workbookId: input.unitId,
        permissions: this.workbookOutputPermissions.snapshot(input.unitId), generation }),
        () => this.getWorkbookModel(input.unitId) !== undefined && this.workbookOutputPermissions.generation(input.unitId) === generation)
      return changed
    }).dispose)
    for (const id of Object.values(SHEET_INSTANCE_WATERMARK_COMMANDS)) this.stopModelSync.push(this.registerCommand(id, (raw: unknown) => {
      this.setInstanceSheetWatermark(sheetInstanceWatermarkCommandInput(id, raw))
      return true
    }).dispose)
    this.stopModelSync.push(registerSheetValidationInputCommands(this).dispose)
    this.stopModelSync.push(registerSheetDataValidationCommands(this, this.computeClient).dispose)
    this.stopModelSync.push(registerSheetValidationDropdownOperations(this).dispose)
    this.stopModelSync.push(registerSheetFormatPainterCommands(this, this.computeClient).dispose)
    for (const id of SHEET_BORDER_FORMAT_COMMAND_IDS) {
      this.registerCommand<SheetBorderFormatCommandInput | string | number | undefined, boolean>(id, params => {
        const input = sheetBorderFormatCommandInput(params)
        const unitId = input.unitId ?? this.activeWorkbookId
        const workbook = this.getWorkbookModel(unitId)
        if (!workbook) throw new Error(`Workbook not found: ${unitId}`)
        const selected = this.getSelection()
        const sheetId = input.sheetId ?? input.subUnitId ?? (selected?.unitId === unitId ? selected.sheetId : undefined) ?? workbook.activeSheetId
        const ranges = sheetBorderFormatInputRanges(input) ?? this.commandSelectionRanges(unitId, sheetId)
        if (!ranges.length) return false
        this.assertCanEditWorksheet(unitId, sheetId)
        for (const range of ranges) this.assertCanEditRange(unitId, sheetId, range)
        const previousState = this.getSheetBorderFormatState(unitId, sheetId)
        const action = borderFormatActionForCommand(id, input, previousState)
        if (!action) return false
        if (action.apply) this.commitWorkbook(unitId, action.state.type === 'none' ? '清除边框' : '设置边框', model => {
          applySheetBorderFormatCommand(requireSheet(model, sheetId), ranges, action, this.currentUserId, model)
        }, { recalculate: false })
        let states = this.borderFormatStates.get(unitId)
        if (!states) { states = new Map(); this.borderFormatStates.set(unitId, states) }
        states.set(sheetId, { ...action.state })
        if (action.state.type !== previousState.type || action.state.style !== previousState.style || action.state.color !== previousState.color || action.state.active !== previousState.active) {
          this.events.emit('SheetBorderFormatStateChanged', { workbookId: unitId, sheetId, state: { ...action.state } })
        }
        // The fixed border command reports accepted redundant mutations; history remains unchanged.
        return action.apply
      })
      this.registerCommand<SheetBorderFormatCommandInput | string | number | undefined, boolean>(`${id}-async`, async params => {
        const result = await executeSheetBorderFormatAsync(this, this.computeClient, id, params)
        if (!result || !result.publicationCurrent()) return false
        let states = this.borderFormatStates.get(result.unitId)
        if (!states) { states = new Map(); this.borderFormatStates.set(result.unitId, states) }
        states.set(result.sheetId, { ...result.state })
        if (result.state.type !== result.previous.type || result.state.style !== result.previous.style
          || result.state.color !== result.previous.color || result.state.active !== result.previous.active) {
          this.events.emit('SheetBorderFormatStateChanged', { workbookId: result.unitId, sheetId: result.sheetId, state: { ...result.state } })
        }
        return result.accepted
      }, { asynchronous: true })
    }
    for (const id of SHEET_LAYOUT_FORMAT_COMMAND_IDS) {
      this.registerCommand<SheetLayoutFormatCommandInput | undefined, boolean>(id, input => {
        const action = layoutFormatActionForCommand(id, input)
        if (!action) return false
        const unitId = input?.unitId ?? this.activeWorkbookId
        const workbook = this.getWorkbookModel(unitId)
        if (!workbook) throw new Error(`Workbook not found: ${unitId}`)
        const selected = this.getSelection()
        const sheetId = input?.sheetId ?? input?.subUnitId ?? (selected?.unitId === unitId ? selected.sheetId : undefined) ?? workbook.activeSheetId
        const explicitRanges = sheetLayoutFormatInputRanges(input)
        const ranges = explicitRanges ?? this.commandSelectionRanges(unitId, sheetId)
        const selectedPrimary = !explicitRanges && selected?.unitId === unitId && selected.sheetId === sheetId ? this.getSelectionState()?.primary : undefined
        const primary = input?.primary !== undefined ? input.primary : selectedPrimary ? { row: selectedPrimary.row, col: selectedPrimary.column } : undefined
        if (!ranges.length) return false
        assertSheetLayoutFormatRanges(ranges)
        this.assertCanEditWorksheet(unitId, sheetId)
        for (const range of ranges) this.assertCanEditRange(unitId, sheetId, range)
        const label = action.kind === 'protection' ? '设置单元格保护' : action.kind === 'horizontal' ? '设置水平对齐' : action.kind === 'vertical' ? '设置垂直对齐'
          : action.kind === 'rotation' ? '设置文字方向' : action.kind === 'shrink' ? '设置缩小字体填充' : '设置文本换行'
        return this.commitWorkbook(unitId, label, model => {
          const sheet = requireSheet(model, sheetId)
          const filteredRows = [...(sheet.autoFilter?.filteredRows ?? []), ...(model.tables ?? []).filter(table => table.sheetId === sheetId).flatMap(table => table.autoFilter?.filteredRows ?? [])]
          applySheetLayoutFormatCommand(sheet, ranges, action, this.currentUserId, filteredRows, model, primary)
        }, { recalculate: false })
      })
      this.registerCommand<SheetLayoutFormatCommandInput | undefined, boolean>(`${id}-async`, params => executeSheetFormatAsync(this, this.computeClient, id, params), { asynchronous: true })
    }
    for (const id of [...Object.values(SHEET_NUMBER_FORMAT_COMMANDS), ...Object.values(SHEET_NUMBER_FORMAT_ALIASES)]) {
      this.registerCommand<SheetNumberFormatCommandInput | undefined, boolean>(id, input => {
        const action = numberFormatActionForCommand(id, input, this.regionalSettings.region.value)
        if (!action) return false
        const unitId = input?.unitId ?? this.activeWorkbookId
        const workbook = this.getWorkbookModel(unitId)
        if (!workbook) throw new Error(`Workbook not found: ${unitId}`)
        const selected = this.getSelection()
        const sheetId = input?.sheetId ?? input?.subUnitId ?? (selected?.unitId === unitId ? selected.sheetId : undefined) ?? workbook.activeSheetId
        const ranges = input?.ranges ?? this.commandSelectionRanges(unitId, sheetId)
        const label = action.kind === 'decimals' ? action.delta === 1 ? '增加小数位' : '减少小数位' : '设置数字格式'
        return this.commitWorkbook(unitId, label, model => {
          applySheetNumberFormatCommand(requireSheet(model, sheetId), ranges, action, this.regionalSettings.region.value, model.date1904, this.currentUserId, model)
        })
      })
      this.registerCommand<SheetNumberFormatCommandInput | undefined, boolean>(`${id}-async`, params => executeSheetFormatAsync(this, this.computeClient, id, params), { asynchronous: true })
    }
    this.registerCommand<SheetNumberFormatCommandInput | undefined, boolean>(SHEET_TEXT_TO_NUMBER_COMMAND, input => {
      const unitId = input?.unitId ?? this.activeWorkbookId
      const workbook = this.getWorkbookModel(unitId)
      if (!workbook) throw new Error(`Workbook not found: ${unitId}`)
      const selected = this.getSelection()
      const sheetId = input?.sheetId ?? input?.subUnitId ?? (selected?.unitId === unitId ? selected.sheetId : undefined) ?? workbook.activeSheetId
      const ranges = input?.ranges ?? this.commandSelectionRanges(unitId, sheetId)
      if (!ranges.length) return false
      this.assertCanEditWorksheet(unitId, sheetId)
      for (const range of ranges) this.assertCanEditRange(unitId, sheetId, range)
      return this.commitWorkbook(unitId, '文本转数字', model => {
        applySheetTextToNumberCommand(requireSheet(model, sheetId), ranges, this.regionalSettings.region.value,
          model.date1904, this.currentUserId, model)
      }, { preserveStyleInheritance: true })
    })
    this.registerCommand<SheetNumberFormatCommandInput | undefined, boolean>(`${SHEET_TEXT_TO_NUMBER_COMMAND}-async`,
      params => executeSheetFormatAsync(this, this.computeClient, SHEET_TEXT_TO_NUMBER_COMMAND, params), { asynchronous: true })
    registerSheetOutlineCommands(this)
    for (const id of SHEET_FONT_SCRIPT_INLINE_COMMAND_IDS) {
      this.registerCommand<unknown, SheetCellInlineFontFormatResult | false>(id, input => {
        if (!input || typeof input !== 'object' || !('session' in input) || !input.session || !('editTrace' in input) || !input.editTrace) return false
        return this.executeCommandSync(FORMAT_SHEET_CELL_INPUT_OPERATION, { ...input, commandId: id })
      })
    }
    for (const id of SHEET_FONT_FORMAT_COMMAND_IDS) {
      if (SHEET_FONT_SCRIPT_INLINE_COMMAND_IDS.includes(id)) continue
      this.registerCommand<SheetFontFormatCommandParams, boolean>(id, params => {
        const input = sheetFontFormatCommandInput(params)
        const action = fontFormatActionForCommand(id, input)
        if (!action) return false
        const unitId = input?.unitId ?? this.activeWorkbookId
        const workbook = this.getWorkbookModel(unitId)
        if (!workbook) throw new Error(`Workbook not found: ${unitId}`)
        const selected = this.getSelection()
        const sheetId = input?.sheetId ?? input?.subUnitId ?? (selected?.unitId === unitId ? selected.sheetId : undefined) ?? workbook.activeSheetId
        const explicitRanges = sheetFontFormatInputRanges(input)
        const ranges = explicitRanges ?? this.commandSelectionRanges(unitId, sheetId)
        const selectedPrimary = !explicitRanges && selected?.unitId === unitId && selected.sheetId === sheetId ? this.getSelectionState()?.primary : undefined
        const primary = input.primary === undefined ? (selectedPrimary ? { row: selectedPrimary.row, col: selectedPrimary.column } : undefined) : input.primary
        if (!ranges.length) return false
        assertSheetFontFormatRanges(ranges)
        this.assertCanEditWorksheet(unitId, sheetId)
        for (const range of ranges) this.assertCanEditRange(unitId, sheetId, range)
        const label = sheetFormatTaskLabel({ operation: 'font', sheetId, ranges, action })
        return this.commitWorkbook(unitId, label, model => {
          const sheet = requireSheet(model, sheetId)
          const filteredRows = [...(sheet.autoFilter?.filteredRows ?? []), ...(model.tables ?? []).filter(table => table.sheetId === sheetId).flatMap(table => table.autoFilter?.filteredRows ?? [])]
          applySheetFontFormatCommand(sheet, ranges, action, this.currentUserId, filteredRows, primary, model)
        }, { recalculate: false })
      })
      this.registerCommand<SheetFontFormatCommandParams, boolean>(`${id}-async`, params => executeSheetFormatAsync(this, this.computeClient, id, params), { asynchronous: true })
    }
    this.registerCommand<{ unitId: string; sheetId: string; row: number; col: number; draft: SheetHyperlinkDraft }, boolean>(SET_SHEET_HYPERLINK_COMMAND, ({ unitId, sheetId, row, col, draft }) => this.commitWorkbook(unitId, '设置单元格超链接', (model) => {
      this.assertCanEditWorksheet(unitId, sheetId)
      this.assertCanEditRange(unitId, sheetId, { startRow: row, endRow: row, startCol: col, endCol: col })
      setSheetCellHyperlink(model, requireSheet(model, sheetId), row, col, draft, id => this.getWorkbookModel(id))
      const validation = validateSheetDataValidationChanges(model, sheetId, [{ row, column: col }], sheetValidationSourceReader(this.currentUserId), this.regionalSettings.region.value)
      if (validation.blocked) throw new Error(validation.issues[0]?.message ?? '超链接显示文字未通过数据验证。')
    }))
    this.registerCommand<RemoveSheetHyperlinkInput, boolean>(REMOVE_SHEET_HYPERLINK_COMMAND, input => this.commitWorkbook(input.unitId, '移除单元格超链接', (model) => {
      const { unitId, sheetId } = input, targets = 'targets' in input ? input.targets : [input]
      this.assertCanEditWorksheet(unitId, sheetId)
      const sheet = requireSheet(model, sheetId)
      for (const { row, col, span } of targets) {
        this.assertCanEditRange(unitId, sheetId, { startRow: row, endRow: row, startCol: col, endCol: col })
        removeSheetCellHyperlink(sheet, row, col, span)
      }
    }))
    this.registerCommand<{ unitId: string; mode: 'automatic' | 'manual' }, boolean>('sheet.command.set-calculation-mode', ({ unitId, mode }) => {
      if (mode !== 'automatic' && mode !== 'manual') throw new TypeError('Calculation mode must be automatic or manual')
      return this.commitWorkbook(unitId, 'Set calculation mode', (model) => { model.calculationMode = mode })
    })
    this.registerCommand<{ unitId: string; settings: IWorkbookCalculationSettings }, boolean>('sheet.command.set-workbook-calculation-settings', input => {
      if (!input || !this.getWorkbookModel(input.unitId)) return false
      const assertCurrent = workbookCommandGuard(input)
      assertCurrent?.()
      const model = this.getWorkbookModel(input.unitId)!
      try { for (const sheet of model.sheets) this.assertCanEditWorksheet(input.unitId, sheet.id) } catch { return false }
      const settings = normalizeWorkbookCalculationSettings(input.settings)
      if (equivalentModelData(normalizeWorkbookCalculationSettings(model.calculationSettings), settings)) return true
      return this.commitWorkbook(input.unitId, '设置工作簿迭代计算', candidate => { candidate.calculationSettings = settings }, { assertCurrent })
    })
    this.registerCommand<{ unitId: string }, boolean>('sheet.command.recalculate-workbook', ({ unitId }) => {
      this.executeFormulaCalculation(unitId); return true
    })
    this.registerCommand<{ unitId?: string } | undefined, void>('formula.command.calculate', input => this.executeFormulaCalculation(input?.unitId))
    this.registerCommand<{ unitId?: string } | undefined, void>('formula.command.stop-calculation', input => this.stopFormulaCalculation(input?.unitId))
    this.registerCommand<ConfigureSheetFilterInput, boolean>(CONFIGURE_SHEET_FILTER_COMMAND, (input) => {
      const context = sheetFilterCommandContext(this, input, input.range)
      return this.commitWorkbook(input.unitId, '配置工作表筛选', (model) => configureFilterFromPanel(model, input),
        context)
    })
    this.registerCommand<ConfigurePivotFromPanelInput & PivotChartCommandContext & { hostSheetId?: string }, boolean>(CONFIGURE_PIVOT_COMMAND, raw => {
      const input = clonePivotCommandInput(raw), workbook = this.getWorkbookModel(input.unitId)
      if (!workbook) throw new Error('透视报告工作簿已关闭。')
      const prepared = createDetachedPivotReport(workbook, input.source, input.anchor, input.pivotTableId)
      assertPivotReportEditPermission(workbook, prepared, this.currentUserId)
      return this.commitPivotChange(input.unitId, input.pivotTableId, input.anchor.subUnitId, CONFIGURE_PIVOT_COMMAND,
        input.mode === 'create' ? '插入数据透视表' : '配置数据透视表',
        draft => { configurePivotFromPanel(draft, input) }, input, input.hostSheetId ?? workbook.activeSheetId, prepared)
    })
    this.registerCommand<{ unitId: string; name: string }, boolean>('sheet.command.set-workbook-name', ({ unitId, name }) => this.commitWorkbook(unitId, 'Rename workbook', (model) => { model.name = name }))
    this.registerCommand<{ unitId: string; sheetId: string; range: { startRow: number; startColumn: number; endRow: number; endColumn: number }; values: Array<Array<unknown>> }, boolean>('sheet.command.set-range-values', ({ unitId, sheetId, range, values }) => this.commitWorkbook(unitId, 'Set range values', (model) => {
      this.assertCanEditWorksheet(unitId, sheetId)
      this.assertCanEditRange(unitId, sheetId, { startRow: range.startRow, startCol: range.startColumn, endRow: range.endRow, endCol: range.endColumn })
      const sheet = model.sheets.find((item) => item.id === sheetId)
      if (!sheet) throw new Error(`Worksheet not found: ${sheetId}`)
      const positions: Array<{ row: number; column: number }> = []
      // Undefined members are skipped by setValues. They cannot authorize an
      // anchor replacement while another member overwrites its calculated child.
      for (let row = range.startRow; row <= range.endRow; row++) for (let column = range.startColumn; column <= range.endColumn; column++) {
        if (values[row - range.startRow]?.[column - range.startColumn] !== undefined) positions.push({ row, column })
      }
      assertFormulaSpillContentEdit(sheet, positions.map(({ row, column }) => ({ startRow: row, endRow: row, startCol: column, endCol: column })))
      for (let row = range.startRow; row <= range.endRow; row++) for (let col = range.startColumn; col <= range.endColumn; col++) {
        const cell = values[row - range.startRow]?.[col - range.startColumn]
        if (cell === undefined) continue
        const key = `${row}:${col}`
        sheet.cells[key] = applyCellValue(sheet.cells[key], row, col, cell, model, sheet)
      }
      const validation = validateSheetDataValidationChanges(model, sheetId, positions, sheetValidationSourceReader(this.currentUserId), this.regionalSettings.region.value)
      if (validation.blocked) throw new Error(validation.issues[0]?.message ?? '输入值未通过数据验证，数据没有修改。')
    }))
    this.registerCommand<{ unitId: string; sheetId: string; range: CellRange | null }, boolean>('sheet.command.set-auto-filter', input => {
      const context = sheetFilterCommandContext(this, input, input.range)
      return this.commitWorkbook(input.unitId, 'Set auto-filter', model => {
        setAutoFilter(requireSheet(model, input.sheetId), input.range, model)
      }, context)
    })
    this.registerCommand<{ unitId: string; sheetId: string; range: CellRange; expectedRevision?: number }, boolean>('sheet.command.toggle-auto-filter', request => {
      const { unitId, sheetId, range } = request
      const removing = this.getWorkbookModel(unitId)?.sheets.find(sheet => sheet.id === sheetId)?.autoFilter !== undefined
      const context = sheetFilterCommandContext(this, request, removing ? null : range)
      return this.commitWorkbook(unitId, 'Toggle auto-filter', model => {
        const sheet = requireSheet(model, sheetId)
        setAutoFilter(sheet, sheet.autoFilter ? null : range, model)
      }, context)
    })
    this.registerCommand<{ unitId: string; sheetId: string; column: number; criteria: SheetFilterCriteria | null }, boolean>('sheet.command.set-filter-criteria', input => {
      const context = sheetFilterCommandContext(this, input)
      return this.commitWorkbook(input.unitId, 'Filter worksheet rows', model => {
        setFilterCriteria(requireSheet(model, input.sheetId), input.column, input.criteria, model)
      }, context)
    })
    this.registerCommand<{ unitId: string; sheetId: string; column?: number }, boolean>('sheet.command.clear-filter', input => {
      const context = sheetFilterCommandContext(this, input)
      return this.commitWorkbook(input.unitId, 'Clear worksheet filter', model => {
        clearFilter(requireSheet(model, input.sheetId), input.column, model)
      }, context)
    })
    this.registerCommand<{ unitId: string; sheetId: string }, boolean>('sheet.command.reapply-filter', input => {
      const context = sheetFilterCommandContext(this, input)
      return this.applyWorkbookOperation(input.unitId, model => {
        context.assertCurrent()
        refreshAutoFilter(requireSheet(model, input.sheetId), model)
        context.assertCurrent()
      })
    })
    this.registerCommand<{ unitId: string; sheetId: string; range: CellRange; criteria: SheetSortCriterion[]; options: SortRangeOptions; order?: number[]; expectedRevision?: number }, boolean>('sheet.command.sort-range', request => {
      const { unitId, sheetId, range, criteria, options, order, expectedRevision } = request
      const assertCurrent = workbookCommandGuard(request)
      assertCurrent?.()
      if (expectedRevision !== undefined && this.getWorkbookRevision(unitId) !== expectedRevision) throw new Error('Sort result is stale because the workbook changed during calculation')
      this.assertCanEditRange(unitId, sheetId, range)
      return this.commitWorkbook(unitId, 'Sort worksheet range', (model) => sortRange(requireSheet(model, sheetId), range, criteria, order, options, translateFormulaReferences, model),
        { expectedRevision, assertCurrent })
    })
    this.registerCommand<SheetSetProtectionParams, boolean>(SHEET_SET_PROTECTION_COMMAND, input => {
      const { unitId, sheetId, rule, oldRule } = input, context = sheetProtectionCommandContext(this, input)
      return this.commitWorkbook(unitId, 'Set protection', model => {
        if (oldRule) this.assertCanManageProtection(unitId, sheetId)
        if (!oldRule || ('ranges' in rule) !== ('ranges' in oldRule)) this.assertCanCreateProtection(unitId, sheetId)
        replaceSheetProtection(requireSheet(model, sheetId), input, this.currentUserId)
      }, context)
    })
    this.registerCommand<SheetProtectionCommandTarget & { rule: SheetRangeProtectionRule }, boolean>('sheet.command.set-range-protection', input => {
      const { unitId, sheetId, rule } = input, context = sheetProtectionCommandContext(this, input)
      return this.commitWorkbook(unitId, 'Set range protection', (model) => {
      const sheet = requireSheet(model, sheetId)
      const existing = sheet.rangeProtectionRules?.find(item => item.id === rule.id)
      if (existing) this.assertCanManageProtection(unitId, sheetId); else this.assertCanCreateProtection(unitId, sheetId)
      if (existing && existing.ownerUserId !== this.currentUserId) throw new Error('只有保护规则创建者可以修改该规则。')
      if (rule.ownerUserId !== this.currentUserId) throw new Error('保护规则创建者必须是当前用户。')
      setSheetRangeProtectionRule(sheet, rule)
      }, context)
    })
    this.registerCommand<SheetProtectionCommandTarget & { ruleId: string }, boolean>('sheet.command.remove-range-protection', input => {
      const { unitId, sheetId, ruleId } = input, context = sheetProtectionCommandContext(this, input)
      return this.commitWorkbook(unitId, 'Remove range protection', (model) => {
      this.assertCanManageProtection(unitId, sheetId)
      removeSheetRangeProtectionRule(requireSheet(model, sheetId), ruleId, this.currentUserId)
      }, context)
    })
    this.registerCommand<SheetProtectionCommandTarget & { rule: SheetWorksheetProtectionRule }, boolean>('sheet.command.add-worksheet-protection', input => {
      const { unitId, sheetId, rule } = input, context = sheetProtectionCommandContext(this, input)
      return this.commitWorkbook(unitId, 'Protect worksheet', (model) => {
      const sheet = requireSheet(model, sheetId)
      const existing = sheet.worksheetProtection
      if (existing) this.assertCanManageProtection(unitId, sheetId); else this.assertCanCreateProtection(unitId, sheetId)
      if (existing && existing.ownerUserId !== this.currentUserId) throw new Error('只有工作表保护创建者可以修改该保护。')
      if (rule.ownerUserId !== this.currentUserId) throw new Error('工作表保护创建者必须是当前用户。')
      if (rule.unitType !== 'worksheet') throw new TypeError('工作表保护范围必须是整个工作表。')
      setWorksheetProtectionRule(sheet, rule)
      }, context)
    })
    this.registerCommand<SheetProtectionCommandTarget, boolean>('sheet.command.delete-worksheet-protection', input => {
      const { unitId, sheetId } = input, context = sheetProtectionCommandContext(this, input)
      return this.commitWorkbook(unitId, 'Unprotect worksheet', (model) => {
      this.assertCanManageProtection(unitId, sheetId)
      const sheet = requireSheet(model, sheetId)
      const rule = sheet.worksheetProtection
      if (!rule) return
      if (rule.ownerUserId !== this.currentUserId) throw new Error('只有工作表保护创建者可以移除该保护。')
      delete sheet.worksheetProtection
      }, context)
    })
    registerSparklineCommands(this)
    registerSparklineAsyncCommands(this)
    registerPublicSparklineCommands(this)
    registerPivotChartCommands(this)
    registerPivotChartFieldCommands(this)
    registerPivotHierarchyCommands(this)
    registerPivotFilterCommands(this)
    registerPivotTableFacadeCommands(this)
    this.registerCommand<{ unitId: string; sheetId: string; chartId: string; chart: ChartConfig }, Promise<boolean>>('sheet.command.add-chart', ({ unitId, sheetId, chartId, chart }) => this.commitChartChange(unitId, 'Insert chart', chartId, (model) => {
      this.assertCanEditWorksheet(unitId, sheetId)
      if (!model.sheets.some((item) => item.id === sheetId)) throw new Error(`Worksheet not found: ${sheetId}`)
      if (model.charts?.some((item) => item.id === chartId)) throw new Error(`Chart already exists: ${chartId}`)
      const created = createChartDefinition(model, sheetId, chart, chartId)
      const primary = primaryChartForSheet(model, sheetId)
      if (primary) fitChartSheetChild(created, primary)
      model.charts ??= []
      model.charts.push(created)
    }, { initializeDefaults: true }), { asynchronous: true })
    this.registerCommand<{ unitId: string; chartId: string; patch: ChartUpdatePatch; expectedRevision?: number }, Promise<boolean>>('sheet.command.update-chart', ({ unitId, chartId, patch, expectedRevision }) => {
      if (expectedRevision !== undefined && expectedRevision !== this.getWorkbookRevision(unitId)) throw new Error('图表内容已更改，请重新选择。')
      const authoring: ChartAuthoringPlan = { patch: cloneOptionValue(patch) as ChartUpdatePatch }
      return this.commitChartChange(unitId, 'Update chart', chartId, model => {
        const chart = requireChart(model, chartId)
        this.assertCanEditWorksheet(unitId, chart.sheetId)
        if (isPrimaryChartObject(model, chart) && (['position', 'size', 'drawingGeometry'] as const).some(key =>
          Object.hasOwn(authoring.patch!, key) && JSON.stringify(authoring.patch![key]) !== JSON.stringify(chart[key]))) {
          throw new Error('图表工作表主图的页面位置和大小固定。')
        }
        authoring.previous = cloneModel(chart)
        Object.assign(chart, updateChartDefinition(model, chart, authoring.patch!))
        const primary = primaryChartForSheet(model, chart.sheetId)
        if (primary && primary.id !== chart.id) fitChartSheetChild(chart, primary)
      }, authoring)
    }, { asynchronous: true })
    const removeChartObject = (input: ChartObjectCommandInput): boolean => {
      const target = resolveChartObjectTarget(this, input)
      if (!target) return false
      const workbook = this.getWorkbookModel(target.unitId)!, chart = requireChart(workbook, target.chartId)
      if (isPrimaryChartObject(workbook, chart)) return false
      assertChartObjectAction(this, target, 'delete')
      return this.commitWorkbook(target.unitId, 'Remove chart', model => {
        this.assertCanEditWorksheet(target.unitId, target.sheetId)
        model.charts = model.charts?.filter(item => item.id !== target.chartId)
        pruneChartImageResources(model)
      }, { expectedRevision: target.expectedRevision })
    }
    this.registerCommand<{ unitId: string; chartId: string }, boolean>('sheet.command.remove-chart', input => {
      const workbook = this.getWorkbookModel(input.unitId)
      const chart = workbook && requireChart(workbook, input.chartId)
      if (!chart) throw new Error('图表所属工作簿已经关闭。')
      return removeChartObject({ ...input, sheetId: chart.sheetId })
    })
    this.registerCommand<ChartObjectCommandInput, boolean>(CHART_OBJECT_COMMANDS.edit, input => {
      const target = resolveChartObjectTarget(this, input)
      if (!target) return false
      const chart = assertChartObjectAction(this, target, 'edit')
      const route = input?.route === undefined ? undefined : normalizeChartEditPanelRoute(input.route)
      if (route) {
        const data = this.chartStatisticsService.getCached(chart, { documentId: target.unitId, modelRevision: target.expectedRevision,
          userId: this.currentUserId }, this.getWorkbookModel(target.unitId))?.statistics.preparedData
        planChartEditPanelRoute(chart, route, data)
      }
      const host = chartObjectUIHost(this, target)
      if (!host) throw new Error('图表属性面板宿主尚未绑定。')
      return host.openPanel(target, route)
    })
    this.registerCommand<ChartObjectCommandInput, Promise<boolean>>(CHART_OBJECT_COMMANDS.copy, async input => {
      const target = resolveChartObjectTarget(this, input)
      if (!target) return false
      assertChartObjectAction(this, target, 'copy')
      const clipboard = chartObjectClipboardStore(this.pinia), ticket = clipboard.beginCopy(target.unitId)
      const captured = captureChartObjectClipboard(this.getWorkbookModel(target.unitId)!, target)
      const host = chartObjectUIHost(this, target)
      const written = host ? await host.writeClipboard(chartObjectClipboardContent(captured)) : false
      this.assertAlive()
      assertChartObjectAction(this, target, 'copy')
      if (host && (!host.current(target) || chartObjectUIHost(this, target) !== host)) throw new Error('图表宿主已切换，复制结果已停止。')
      return clipboard.publish(ticket, captured, written)
    }, { asynchronous: true })
    this.registerCommand<ChartObjectCommandInput, Promise<boolean>>(CHART_OBJECT_COMMANDS.exportImage, async input => {
      const target = resolveChartObjectTarget(this, input)
      if (!target) return false
      assertChartObjectAction(this, target, 'exportImage')
      const host = chartObjectUIHost(this, target)
      if (!host) throw new Error('图表图片导出需要已绘制的活动 Canvas 宿主。')
      return host.exportImage(target)
    }, { asynchronous: true })
    this.registerCommand<ChartObjectCommandInput, boolean>(CHART_OBJECT_COMMANDS.delete, removeChartObject)
    this.registerCommand<ChartObjectPasteInput, Promise<boolean>>(PASTE_COPIED_CHART_COMMAND, async (input = {}) => {
      if (!input || typeof input !== 'object' || Array.isArray(input)) throw new TypeError('图表粘贴参数必须为对象。')
      input = cloneModel(input)
      const unitId = input.unitId ?? this.activeWorkbookId, workbook = this.getWorkbookModel(unitId)
      if (!workbook) throw new Error('粘贴目标工作簿已经关闭。')
      const sheetId = chartObjectSheetId(input) ?? workbook.activeSheetId
      const clipboardStore = chartObjectClipboardStore(this.pinia), clipboard = clipboardStore.clipboard, clipboardTicket = clipboardStore.request
      if (!clipboard) return false
      if (input.clipboardId !== undefined && input.clipboardId !== clipboard.id) throw new Error('图表剪贴板已更新，请重新粘贴。')
      const source = this.getWorkbookModel(clipboard.source.unitId)
      if (!source) throw new Error('复制来源工作簿已经关闭，请重新复制图表。')
      const userId = this.currentUserId, sourceRevision = this.getWorkbookRevision(source.id!), targetRevision = this.getWorkbookRevision(unitId)
      const sourceSavepoint = this.editor.history.captureSavepoint(source.id!), targetSavepoint = this.editor.history.captureSavepoint(unitId)
      let sourceImport: ChartSourceImportPlan | undefined
      const newChartId = input.newChartId ?? createChartObjectId()
      const host = input.hostSessionId ? chartObjectUISession(this, input.hostSessionId) : undefined
      const assertOwner = (): void => {
        this.assertAlive()
        assertChartObjectRevision(this.getWorkbookRevision(unitId), input.expectedRevision)
        const currentSource = this.getWorkbookModel(source.id!), currentTarget = this.getWorkbookModel(unitId)
        const sourceHistory = this.editor.history.captureSavepoint(source.id!), targetHistory = this.editor.history.captureSavepoint(unitId)
        if (!currentSource || !currentTarget || this.currentUserId !== userId || currentSource !== source || currentTarget !== workbook
          || this.getWorkbookRevision(source.id!) !== sourceRevision || this.getWorkbookRevision(unitId) !== targetRevision
          || sourceHistory.revision !== sourceSavepoint.revision || sourceHistory.generation !== sourceSavepoint.generation
          || targetHistory.revision !== targetSavepoint.revision || targetHistory.generation !== targetSavepoint.generation) {
          throw new ComputeError('COMPUTE_STALE_RESULT', '图表粘贴期间来源、目标、权限用户或内容历史已更改')
        }
        if (input.unitId === undefined && this.activeWorkbookId !== unitId
          || input.sheetId === undefined && input.subUnitId === undefined && currentTarget.activeSheetId !== sheetId) throw new Error('图表粘贴的默认目标已经切换。')
        if (input.hostSessionId && (!host || chartObjectUISession(this, input.hostSessionId) !== host || !host.currentSheet(unitId, sheetId))) throw new Error('图表粘贴宿主已经切换。')
        if (clipboardStore.clipboard?.id !== clipboard.id || clipboardStore.request !== clipboardTicket) throw new Error('图表剪贴板已更新，请重新粘贴。')
        this.assertCanEditWorksheet(unitId, sheetId)
        assertChartObjectClipboardSource(currentSource, clipboard)
        assertChartReadPermission(currentSource, clipboard.chart, userId, null)
      }
      const sourceGuard = await prepareChartReadPermissionGuard(source, clipboard.chart, userId, { assertCurrent: assertOwner })
      const assertCurrent = (): void => {
        sourceGuard.assertAllowed()
        if (sourceImport) assertChartSourceImportSource(source, sourceImport, userId, sourceGuard.nativeSourceTrace)
      }
      assertCurrent()
      if (source.id !== unitId) sourceImport = await planChartSourceImportAsync(source, workbook, clipboard, { userId, targetSheetId: sheetId,
        assertCurrent, nativeSourceTrace: sourceGuard.nativeSourceTrace })
      assertCurrent()
      return this.commitChartChange(unitId, 'Paste chart', newChartId, model => {
        const created = chartObjectPasteDefinition(model, clipboard, { ...input, unitId, sheetId, newChartId },
          { sourceWorkbook: source, sourceImport, userId, sourceNativeTrace: sourceGuard.nativeSourceTrace })
        assertChartReadPermission(model, created, this.currentUserId)
        model.charts ??= []
        model.charts.push(created)
      }, {}, assertCurrent, sourceImport ? { expectedRevision: targetRevision, expectedHistoryGeneration: targetSavepoint.generation } : false,
        sourceImport?.estimatedBytes ?? sourceGuard.estimatedBytes)
    }, { asynchronous: true })
    this.registerCommand<{ unitId: string; pivotTableId: string; source: PivotTableSourceInput; anchor: PivotTableAnchorInput } & PivotReportCommandContext, boolean>('sheet.command.add-pivot-table', raw => {
      const input = clonePivotCommandInput(raw), { unitId, pivotTableId, source, anchor } = input, workbook = this.getWorkbookModel(unitId)
      if (!workbook) throw new Error('透视报告工作簿已关闭。')
      if (workbook.pivotTables?.some(pivot => pivot.id === pivotTableId)) throw new Error(`Pivot table already exists: ${pivotTableId}`)
      const prepared = createDetachedPivotReport(workbook, source, anchor, pivotTableId)
      return this.commitPivotChange(unitId, pivotTableId, anchor.subUnitId, 'sheet.command.add-pivot-table', 'Add pivot table', model => {
        createPivotTable(model, source, anchor, pivotTableId)
      }, input, input.hostSheetId, prepared)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string } & PivotReportCommandContext, boolean>('sheet.command.refresh-pivot-table', raw => {
      const input = clonePivotCommandInput(raw)
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.refresh-pivot-table', 'Refresh pivot table', model => {
        refreshPivotTable(model, requirePivot(model, input.pivotTableId))
      }, input, input.hostSheetId)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string; fieldId: string | number; area: PivotFieldArea; index?: number; instanceId?: string; separateInstance?: boolean } & PivotReportCommandContext, boolean>('sheet.command.set-pivot-field', raw => {
      const input = clonePivotCommandInput(raw)
      if (input.separateInstance !== undefined && typeof input.separateInstance !== 'boolean') throw new TypeError('透视字段新建独立实例标记必须为布尔值。')
      if (input.instanceId !== undefined && (typeof input.instanceId !== 'string' || !input.instanceId.trim())) throw new TypeError('透视字段实例 ID 必须为非空字符串。')
      if (input.instanceId !== undefined && input.separateInstance === true) throw new TypeError('透视字段实例 ID 与新建独立实例不能同时指定。')
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.set-pivot-field', 'Set pivot field', model => {
        setPivotField(model, requirePivot(model, input.pivotTableId), input.fieldId, input.area, input.index, 'worksheet', input.instanceId ?? (input.separateInstance === true ? null : undefined))
      }, input, input.hostSheetId)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string; fieldIds: string[] } & PivotReportCommandContext, boolean>('sheet.command.remove-pivot-field', raw => {
      const input = clonePivotCommandInput(raw)
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.remove-pivot-field', 'Remove pivot field', model => {
        removePivotFields(model, requirePivot(model, input.pivotTableId), input.fieldIds)
      }, input, input.hostSheetId)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string; options: Partial<PivotTableOptions> } & PivotReportCommandContext, boolean>('sheet.command.set-pivot-options', raw => {
      const input = clonePivotCommandInput(raw)
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.set-pivot-options', 'Set pivot options', model => {
        setPivotOptions(model, requirePivot(model, input.pivotTableId), input.options)
      }, input, input.hostSheetId)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string; fieldId: string; direction: 'ascending' | 'descending' | null } & PivotReportCommandContext, boolean>('sheet.command.set-pivot-label-sort', raw => {
      const input = clonePivotCommandInput(raw)
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.set-pivot-label-sort', 'Sort pivot labels', model => {
        setPivotSort(model, requirePivot(model, input.pivotTableId), input.fieldId, input.direction)
      }, input, input.hostSheetId)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string; fieldId: string; selectedItems: string[] | null } & PivotReportCommandContext, boolean>('sheet.command.set-pivot-label-filter', raw => {
      const input = clonePivotCommandInput(raw)
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.set-pivot-label-filter', 'Filter pivot labels', model => {
        setPivotLabelFilter(model, requirePivot(model, input.pivotTableId), input.fieldId, input.selectedItems)
      }, input, input.hostSheetId)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string; fieldId: string; setting: { displayName?: string; format?: string; subtotalType?: PivotAggregation; showDataAs?: PivotShowDataAsInfo | null } } & PivotReportCommandContext, boolean>('sheet.command.set-pivot-field-setting', raw => {
      const input = clonePivotCommandInput(raw)
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.set-pivot-field-setting', 'Set pivot field setting', model => {
        setPivotFieldSetting(model, requirePivot(model, input.pivotTableId), input.fieldId, input.setting)
      }, input, input.hostSheetId)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string; fieldId: string; showDataAs: PivotShowDataAsInfo | null } & PivotReportCommandContext, boolean>('sheet.command.set-pivot-show-data-as', raw => {
      const input = clonePivotCommandInput(raw)
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.set-pivot-show-data-as', '设置透视值显示方式', model => {
        setPivotShowDataAs(model, requirePivot(model, input.pivotTableId), input.fieldId, input.showDataAs)
      }, input, input.hostSheetId)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string; fieldId: string; filter: PivotFieldFilter | null } & PivotReportCommandContext, boolean>('sheet.command.set-pivot-value-filter', raw => {
      const input = clonePivotCommandInput(raw)
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.set-pivot-value-filter', 'Filter pivot values', model => {
        setPivotValueFilter(model, requirePivot(model, input.pivotTableId), input.fieldId, input.filter)
      }, input, input.hostSheetId)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string; fieldId: string; settings: PivotNumberGroup | null } & PivotReportCommandContext, boolean>('sheet.command.set-pivot-number-group', raw => {
      const input = clonePivotCommandInput(raw)
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.set-pivot-number-group', 'Group pivot numbers', model => {
        setPivotNumberGroup(model, requirePivot(model, input.pivotTableId), input.fieldId, input.settings)
      }, input, input.hostSheetId)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string; mode: PivotDateGroupingMode } & PivotReportCommandContext, boolean>('sheet.command.set-pivot-date-grouping-mode', raw => {
      const input = clonePivotCommandInput(raw)
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.set-pivot-date-grouping-mode', 'Set pivot date grouping mode', model => {
        setPivotDateGroupingMode(model, requirePivot(model, input.pivotTableId), input.mode)
      }, input, input.hostSheetId)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string; fieldId: string; type: PivotDateGroupType | null } & PivotReportCommandContext, boolean>('sheet.command.set-pivot-date-group-type', raw => {
      const input = clonePivotCommandInput(raw)
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.set-pivot-date-group-type', 'Group pivot dates', model => {
        setPivotDateGroupType(model, requirePivot(model, input.pivotTableId), input.fieldId, input.type)
      }, input, input.hostSheetId)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string; fieldId: string; type: PivotDateGroupType } & PivotReportCommandContext, boolean>('sheet.command.set-pivot-excel-date-group', raw => {
      const input = clonePivotCommandInput(raw)
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.set-pivot-excel-date-group', 'Group pivot dates (Excel)', model => {
        setPivotExcelDateGroup(model, requirePivot(model, input.pivotTableId), input.fieldId, input.type)
      }, input, input.hostSheetId)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string; fieldId: string; groups: PivotManualGroup[] } & PivotReportCommandContext, boolean>('sheet.command.set-pivot-manual-groups', raw => {
      const input = clonePivotCommandInput(raw)
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.set-pivot-manual-groups', 'Group pivot members', model => {
        setPivotManualGroups(model, requirePivot(model, input.pivotTableId), input.fieldId, input.groups)
      }, input, input.hostSheetId)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string; position: import('../domain/model.ts').PivotValuePosition | -1 | 1 | 2;
      index?: number } & PivotReportCommandContext, boolean>('sheet.command.update-pivot-value-position', raw => {
      const input = clonePivotCommandInput(raw)
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.update-pivot-value-position', 'Update pivot value position', model => {
        setPivotValuesPosition(model, requirePivot(model, input.pivotTableId), normalizePivotValuePositionInput(input.position), input.index === undefined ? -1 : input.index)
      }, input, input.hostSheetId)
    })
    this.registerCommand<{ unitId: string; pivotTableId: string } & PivotReportCommandContext, boolean>('sheet.command.remove-pivot-table', raw => {
      const input = clonePivotCommandInput(raw)
      return this.commitPivotChange(input.unitId, input.pivotTableId, undefined, 'sheet.command.remove-pivot-table', 'Remove pivot table', model => {
        const pivot = requirePivot(model, input.pivotTableId), target = model.sheets.find(sheet => sheet.id === pivot.anchor.subUnitId)
        if (target) for (const key of pivot.generatedCellKeys ?? []) if (target.cells[key]?.metadata?.pivotTableId === pivot.id) delete target.cells[key]
        model.pivotTables = (model.pivotTables ?? []).filter(candidate => candidate.id !== input.pivotTableId)
      }, input, input.hostSheetId)
    })
    for (const [commandId, kind] of [[SLICER_PUBLIC_COMMANDS.insert, 'slicer'], [SLICER_PUBLIC_COMMANDS.insertTimeline, 'timeline']] as const) {
      this.registerCommand<{ unitId: string; hostSheetId: string; workbenchSheetId?: string; slicerId: string; info: ISheetSlicerInfo | ISheetTimelineInfo } & SlicerCommandContext, boolean>(commandId, ({ unitId, hostSheetId, workbenchSheetId, slicerId, info, expectedRevision, host, ...context }) => {
        const detached = cloneModel(info)
        return this.commitSlicerChange(unitId, slicerId, hostSheetId, commandId, kind === 'timeline' ? '插入时间线' : '插入切片器',
          model => { createSheetSlicerFromInfo(model, hostSheetId, slicerId, kind, detached) }, expectedRevision, host, true, context, workbenchSheetId)
      })
    }
    for (const [commandId, kind] of [[SLICER_PUBLIC_COMMANDS.update, 'slicer'], [SLICER_PUBLIC_COMMANDS.updateTimeline, 'timeline']] as const) {
      this.registerCommand<{ unitId: string; slicerId: string; info: ISheetSlicerInfo | ISheetTimelineInfo } & SlicerCommandContext, boolean>(commandId, ({ unitId, slicerId, info, expectedRevision, host, ...context }) => {
        const detached = cloneCommandPayload(info) as ISheetSlicerInfo | ISheetTimelineInfo
        return this.commitSlicerChange(unitId, slicerId, undefined, commandId, kind === 'timeline' ? '更新时间线信息' : '更新切片器信息', model => {
          const view = requireSlicer(model, slicerId)
          if (view.type !== kind) throw new SlicerConnectionError('invalid-target', '切片器和时间线使用各自的信息命令。')
          updateSheetSlicerFromInfo(model, view, detached)
        }, expectedRevision, host, true, context)
      })
    }
    this.registerCommand<{ unitId: string; slicerId: string; patch: TimelineSettingsInputPatch } & SlicerCommandContext, boolean>(SLICER_PUBLIC_COMMANDS.timelineSettings, ({ unitId, slicerId, patch, expectedRevision, host, ...context }) => {
      const detached = cloneCommandPayload(patch) as TimelineSettingsInputPatch
      return this.commitSlicerChange(unitId, slicerId, undefined, SLICER_PUBLIC_COMMANDS.timelineSettings, '更新时间线显示设置',
        model => { patchTimelineSettings(model, requireSlicer(model, slicerId), detached) }, expectedRevision, host, true, context)
    })
    this.registerCommand<{ unitId: string; slicerId: string; range: ITimelineRange | undefined } & SlicerCommandContext, boolean>(SLICER_PUBLIC_COMMANDS.dateRange, ({ unitId, slicerId, range, expectedRevision, host, ...context }) => {
      let normalized: ITimelineRange | undefined
      try { normalized = range === undefined ? undefined : normalizeTimelineDateRange(range) }
      catch (error) { if (error instanceof TypeError || error instanceof RangeError) return false; throw error }
      return this.commitSlicerChange(unitId, slicerId, undefined, SLICER_PUBLIC_COMMANDS.dateRange, '筛选时间线日期范围',
        model => { setTimelineDateRange(model, requireSlicer(model, slicerId), normalized) }, expectedRevision, host, true, context)
    })
    this.registerCommand<{ unitId: string; slicerId: string; condition: ITimelineDateCondition | undefined } & SlicerCommandContext, boolean>(SLICER_PUBLIC_COMMANDS.dateCondition, ({ unitId, slicerId, condition, expectedRevision, host, ...context }) => {
      let normalized: ITimelineDateCondition | undefined
      try { normalized = condition === undefined ? undefined : normalizeTimelineDateCondition(condition) }
      catch (error) { if (error instanceof TypeError || error instanceof RangeError) return false; throw error }
      return this.commitSlicerChange(unitId, slicerId, undefined, SLICER_PUBLIC_COMMANDS.dateCondition, '筛选时间线日期条件',
        model => { setTimelineDateCondition(model, requireSlicer(model, slicerId), normalized) }, expectedRevision, host, true, context)
    })
    this.registerCommand<{ unitId: string; slicerId: string; placement: SheetSlicerPlacement } & SlicerCommandContext, boolean>(SLICER_PUBLIC_COMMANDS.placement, ({ unitId, slicerId, placement, expectedRevision, host, ...context }) => {
      const detached = cloneModel(placement)
      return this.commitSlicerChange(unitId, slicerId, undefined, SLICER_PUBLIC_COMMANDS.placement, '更新切片器绘图位置', model => {
        const view = requireSlicer(model, slicerId)
        updateSlicerPresentation(view, sheetSlicerPlacementPatch(model, view, detached), model)
      }, expectedRevision, host, true, context)
    })
    this.registerCommand<{ unitId: string; slicer: SlicerCreateInput } & SlicerCommandContext, boolean>('sheet.command.add-slicer', ({ unitId, slicer, expectedRevision, host, ...context }) => this.commitSlicerChange(unitId, slicer.id, slicer.hostSheetId, 'sheet.command.add-slicer', 'Add slicer', (model) => {
      if (slicer.unitId !== unitId) throw new Error('Slicer workbook does not match the command workbook')
      createSlicer(model, slicer)
    }, expectedRevision, host, false, context))
    this.registerCommand<{ unitId: string; slicerId: string; connections: SheetSlicerConnections } & SlicerCommandContext, boolean>('sheet.command.set-slicer-connections', ({ unitId, slicerId, connections, expectedRevision, host, ...context }) => {
      const model = this.getWorkbookModel(unitId), slicer = model?.slicers?.find(control => control.id === slicerId)
      if (!model || !slicer) return false
      try {
        const plan = planSlicerConnections(model, slicer, connections)
        assertSlicerFilterPermission(model, slicer, this.currentUserId, [...plan.reports, ...plan.removedReports])
      } catch (error) { if (error instanceof SlicerConnectionError) return false; throw error }
      return this.commitSlicerChange(unitId, slicerId, undefined, 'sheet.command.set-slicer-connections', 'Update slicer report connections',
        draft => { setSlicerConnections(draft, requireSlicer(draft, slicerId), connections) }, expectedRevision, host, true, context)
    })
    this.registerCommand<{ unitId: string; slicerId: string; selectedItems: string[] | null } & SlicerCommandContext, boolean>('sheet.command.set-slicer-items', ({ unitId, slicerId, selectedItems, expectedRevision, host, ...context }) => this.commitSlicerChange(unitId, slicerId, undefined, 'sheet.command.set-slicer-items', 'Filter with slicer', (model) => {
      setSlicerItems(model, requireSlicer(model, slicerId), selectedItems)
    }, expectedRevision, host, false, context))
    this.registerCommand<{ unitId: string; slicerId: string; checkedItems: string[]; partialItems: string[] } & SlicerCommandContext, boolean>('sheet.command.set-slicer-item-states', ({ unitId, slicerId, checkedItems, partialItems, expectedRevision, host, ...context }) => this.commitSlicerChange(unitId, slicerId, undefined, 'sheet.command.set-slicer-item-states', 'Filter slicer members', (model) => {
      setSlicerItemStates(model, requireSlicer(model, slicerId), checkedItems, partialItems)
    }, expectedRevision, host, true, context))
    this.registerCommand<{ unitId: string; slicerId: string; selection: PivotRecordSelection | null } & SlicerCommandContext, boolean>('sheet.command.set-slicer-record-selection', ({ unitId, slicerId, selection, expectedRevision, host, ...context }) => this.commitSlicerChange(unitId, slicerId, undefined, 'sheet.command.set-slicer-record-selection', 'Filter typed slicer members', (model) => {
      setSlicerRecordSelection(model, requireSlicer(model, slicerId), selection)
    }, expectedRevision, host, true, context))
    this.registerCommand<{ unitId: string; slicerId: string; range: SlicerTimelineRange | null } & SlicerCommandContext, boolean>('sheet.command.set-timeline-range', ({ unitId, slicerId, range, expectedRevision, host, ...context }) => this.commitSlicerChange(unitId, slicerId, undefined, 'sheet.command.set-timeline-range', 'Filter with timeline', (model) => {
      setSlicerTimelineRange(model, requireSlicer(model, slicerId), range)
    }, expectedRevision, host, false, context))
    this.registerCommand<{ unitId: string; slicerId: string; patch: SlicerPresentationInputPatch } & SlicerCommandContext, boolean>('sheet.command.update-slicer-presentation', ({ unitId, slicerId, patch, expectedRevision, host, ...context }) => this.commitSlicerChange(unitId, slicerId, undefined, 'sheet.command.update-slicer-presentation', 'Update slicer presentation', (model) => {
      updateSlicerPresentation(requireSlicer(model, slicerId), patch, model)
    }, expectedRevision, host, true, context))
    this.registerCommand<{ unitId: string; slicerId: string; patch: Partial<SheetSlicerSettings> } & SlicerCommandContext, boolean>('sheet.command.update-slicer-settings', ({ unitId, slicerId, patch, expectedRevision, host, ...context }) => this.commitSlicerChange(unitId, slicerId, undefined, 'sheet.command.update-slicer-settings', 'Update slicer view settings', model => {
      patchSlicerSettings(model, requireSlicer(model, slicerId), patch)
    }, expectedRevision, host, true, context))
    this.registerCommand<{ unitId: string; slicerId: string; patch: Partial<import('../domain/model.ts').SheetSlicerCacheOptions> } & SlicerCommandContext, boolean>('sheet.command.patch-slicer-cache-options', ({ unitId, slicerId, patch, expectedRevision, host, ...context }) => this.commitSlicerChange(unitId, slicerId, undefined, 'sheet.command.patch-slicer-cache-options', 'Update shared slicer cache options', model => {
      patchSlicerCacheOptions(model, requireSlicer(model, slicerId), patch)
    }, expectedRevision, host, true, context))
    this.registerCommand<{ unitId: string; slicerId: string } & SlicerCommandContext, boolean>('sheet.command.clear-slicer-filter', ({ unitId, slicerId, expectedRevision, host, ...context }) => this.commitSlicerChange(unitId, slicerId, undefined, 'sheet.command.clear-slicer-filter', 'Clear slicer filter', (model) => {
      clearSlicerFilter(model, requireSlicer(model, slicerId))
    }, expectedRevision, host, false, context))
    this.registerCommand<{ unitId: string; slicerId: string } & SlicerCommandContext, boolean>('sheet.command.remove-slicer', ({ unitId, slicerId, expectedRevision, host, ...context }) => this.commitSlicerChange(unitId, slicerId, undefined, 'sheet.command.remove-slicer', 'Remove slicer', (model) => removeSlicer(model, slicerId), expectedRevision, host, false, context))
    this.registerCommand<{ unitId: string; name: string }, boolean>('doc.command.set-name', ({ unitId, name }) => this.commitDocument(unitId, 'Rename document', (model) => { model.name = name }))
    this.registerCommand<{ unitId: string; rules: DocumentModel['permissionRules'] }, boolean>('doc.command.set-document-permission-rules', ({ unitId, rules }) => this.commitDocumentPermissionRules(unitId, rules))
    this.registerCommand<{ unitId: string; index: number; text: string; expectedRevision?: number } | DocumentEditorCommandRequest, boolean | DocumentEditorCommandResult>('doc.command.insert-text', input => {
      if (!input || typeof input !== 'object') throw new TypeError('文档输入参数无效。')
      if ('command' in input) return this.commitDocumentEditorCommand('doc.command.insert-text', input)
      const { unitId, index, text, expectedRevision } = input
      return this.commitIndexedDocumentInput(unitId, index, index, text, expectedRevision)
    })
    this.registerCommand<{ value: string } | (DocumentEditorCommandRequest & { value: string }), boolean | DocumentEditorCommandResult>('doc.command.insert-special-character', input => {
      if (!input || typeof input !== 'object' || typeof input.value !== 'string') throw new TypeError('特殊字符插入参数无效。')
      if ('command' in input) {
        const request = { ...input, command: { ...input.command, text: input.value } }
        if (!input.value.length) {
          assertDocumentEditorCommandRequest(request, 'doc.command.insert-text')
          return { changed: false, selection: cloneDocumentSelection(request.selection) }
        }
        return this.commitDocumentEditorCommand('doc.command.insert-text', request)
      }
      if (!input.value.length || this.editor.state.activeKind !== OfficeKinds.Document) return false
      const unitId = this._activeDocumentId, session = this.documentInput.get(unitId)
      if (!session?.valid || session.modelRevision !== this.getDocumentRevision(unitId)) return false
      if (session.location.kind === 'story') {
        const model = this.getDocumentModel(unitId)!, range = session.location.range
        const section = resolveSectionHeaderFooter(model, range.sectionId)
        const patch = replaceStoryRange(section, range.story, range.start, range.end, input.value, model,
          this.getDocumentInputMarks(unitId, undefined, range))
        const caret = Math.min(range.start, range.end) + input.value.replace(/\r\n?/g, '\n').length
        const result = this.commitDocumentEditorCommand('doc.command.set-section-header-footer', {
          unitId, selection: sanitizeDocumentInputSelection(model, { anchor: { blockId: model.blocks[0]?.id ?? '', offset: 0 },
            focus: { blockId: model.blocks[0]?.id ?? '', offset: 0 } }),
          command: { id: 'doc.command.set-section-header-footer', sectionId: range.sectionId, patch,
            input: { range, caret,
              modelRevision: session.modelRevision, generation: session.generation } },
          expectedRevision: session.modelRevision,
          expectedHistoryGeneration: this.editor.history.captureSavepoint(unitId).generation,
          inputGeneration: session.generation,
        })
        if (result.changed) this.advanceDocumentInputMarks(unitId, result.selection, { ...range, start: caret, end: caret })
        return result.changed
      }
      return this.commitDocumentEditorCommand('doc.command.insert-text', {
        unitId, selection: session.location.selection,
        command: { id: 'doc.command.insert-text', text: input.value,
          ...(session.location.host ? { host: session.location.host } : {}) },
        expectedRevision: session.modelRevision,
        expectedHistoryGeneration: this.editor.history.captureSavepoint(unitId).generation,
        inputGeneration: session.generation,
      }).changed
    })
    this.registerCommand<(Omit<Extract<DocumentTableInsertionCommand, { id: 'doc.command.create-table' }>, 'id'> & { unitId?: string }) | DocumentEditorCommandRequest,
      boolean | DocumentEditorCommandResult>('doc.command.create-table', input => {
      assertDocumentTableRequestData(input)
      if (!input || typeof input !== 'object') throw new TypeError('表格插入参数无效。')
      if ('command' in input) return this.commitDocumentEditorCommand('doc.command.create-table', input)
      if (input.unitId === undefined && this.editor.state.activeKind !== OfficeKinds.Document) return false
      const unitId = input.unitId ?? this._activeDocumentId, session = this.documentInput.get(unitId), source = this.getDocumentModel(unitId)
      if (!source) throw new Error(`Document not found: ${unitId}`)
      const { unitId: _requestedId, ...options } = input
      let command: Extract<DocumentTableInsertionCommand, { id: 'doc.command.create-table' }> = { ...options, id: 'doc.command.create-table' }
      if (command.segmentId === undefined && !command.host && session?.valid && session.location.kind === 'body'
        && session.modelRevision === this.getDocumentRevision(unitId) && session.location.host) command = { ...command, host: session.location.host }
      const host = documentTableInsertionHost(source, command)
      const scoped = host ? documentModelForBlockHost(source, host) : source
      const inSession = session?.valid && session.location.kind === 'body' && session.modelRevision === this.getDocumentRevision(unitId)
        && (session.location.host ? documentBlockHostId(session.location.host) : '') === (host ? documentBlockHostId(host) : '')
      const point = textTargets(scoped)[0]
      if (!inSession && command.segmentId === undefined && !command.host) return false
      if (!inSession && !point) throw new RangeError('表格目标内容区没有有效插入点。')
      const selection = inSession && session.location.kind === 'body' ? session.location.selection
        : { anchor: { ...point!, offset: 0 }, focus: { ...point!, offset: 0 } }
      if (host) command = { ...command, host }
      return this.commitDocumentEditorCommand('doc.command.create-table', {
        unitId, selection, command,
        expectedRevision: this.getDocumentRevision(unitId),
        expectedHistoryGeneration: this.editor.history.captureSavepoint(unitId).generation,
        inputGeneration: session?.generation,
      }).changed
    })
    for (const commandId of Object.keys(DOCUMENT_EDITOR_COMMAND_LABELS)) {
      if (commandId === 'doc.command.insert-text' || commandId === 'doc.command.create-table'
        || commandId === DOCUMENT_PAGE_SETUP_COMMAND || commandId === DOCUMENT_WATERMARK_COMMAND || commandId === DOCUMENT_PRINT_COMMAND || commandId === DOCUMENT_TOC_INSERT_COMMAND
        || commandId === DOCUMENT_TOC_UPDATE_COMMAND || commandId === DOCUMENT_TOC_DELETE_COMMAND || commandId === SET_DOCUMENT_HEADING_COLLAPSED_COMMAND) continue
      this.registerCommand<DocumentEditorCommandRequest | DocumentNoteTableCommandRequest, DocumentEditorCommandResult | boolean>(commandId, request => {
        if (request && typeof request === 'object' && 'noteTable' in request) {
          if (this._activeDocumentId !== request.unitId || this.editor.state.activeKind !== OfficeKinds.Document
            || request.command?.id !== commandId || !isDocumentNoteTableCommand(request.command)) return false
          return editNoteTable(this, request, DOCUMENT_EDITOR_COMMAND_LABELS[request.command.id], () => this.publishDocumentInputState(request.unitId))
        }
        return this.commitDocumentEditorCommand(commandId, request)
      })
    }
    registerDocumentPageSetupCommand(this, request => this.commitDocumentEditorCommand(DOCUMENT_PAGE_SETUP_COMMAND, request))
    registerDocumentWatermarkCommand(this, request => this.commitDocumentEditorCommand(DOCUMENT_WATERMARK_COMMAND, request))
    registerDocumentPrintCommand(this)
    registerDocumentTocInsertCommand(this, request => this.commitDocumentEditorCommand(DOCUMENT_TOC_INSERT_COMMAND, request))
    registerDocumentTocActionCommands(this, (request, amendment) => this.commitDocumentEditorCommand(request.command.id, request, amendment))
    this.registerCommand<DocumentPasteModeCommandRequest, DocumentEditorCommandResult>(CHANGE_DOCUMENT_PASTE_MODE,
      request => this.commitDocumentPasteMode(request))
    registerDocumentTocDialogOperation(this)
    registerDocumentHeadingCollapseCommand(this, request => this.commitDocumentEditorCommand(SET_DOCUMENT_HEADING_COLLAPSED_COMMAND, request))
    registerDocumentParagraphStyleCommand(this)
    registerDocumentPermissionCommands(this)
    registerDocumentSectionApiCommand(this)
    registerDocumentZoomCommands(this, params => this.publishDocumentZoomRatio(params))
    registerDocumentHeaderFooterCommands(this)
    registerDocumentHyperlinkOperations(this)
    registerDocumentSearchCommands(this, (request, plan) => this.commitDocumentSearchReplacement(request, plan))
    this.registerCommand<{ unitId: string; startOffset: number; endOffset: number; text?: string; expectedRevision?: number }, boolean>('doc.command.replace-range', ({ unitId, startOffset, endOffset, text = '', expectedRevision }) => this.commitIndexedDocumentInput(unitId, startOffset, endOffset, text, expectedRevision))
    registerDocumentContentControlCommands(this)
    this.stopModelSync.push(registerDocumentContentControlRibbonCommands(this).dispose)
    this.stopModelSync.push(registerDocumentTableUiCommands(this).dispose)
    this.stopModelSync.push(registerDocumentWorkbenchUiCommands(this).dispose)
    this.stopModelSync.push(registerDocumentChartUiCommands(this).dispose)
    registerDocumentCustomXmlCommands(this)
    registerDocumentLatexCommands(this)
    registerDocumentImageCommands(this)
    registerDocumentNoteCommands(this)
  }

  async commitPivotChange(
    unitId: string,
    pivotTableId: string,
    subUnitId: string | undefined,
    commandId: string,
    label: string,
    update: (model: WorkbookModel) => void,
    context?: PivotChartCommandContext,
    contextHostSheetId?: string,
    creationReport?: PivotTableModel,
    creationWorkbook?: WorkbookModel,
  ): Promise<boolean> {
    const current = this.getWorkbookModel(unitId)
    if (!current) throw new Error(`Workbook not found: ${unitId}`)
    const currentPivot = current.pivotTables?.find((pivot) => pivot.id === pivotTableId)
    const revision = this.getWorkbookRevision(unitId), savepoint = this.editor.history.captureSavepoint(unitId),
      userId = this.currentUserId, navigation = this.workbenchNavigationGeneration
    const guard = workbookCommandGuard(context)
    if (context) {
      if (context.expectedRevision !== undefined && (!Number.isSafeInteger(context.expectedRevision) || context.expectedRevision < 0)
        || context.expectedHistoryGeneration !== undefined && (!Number.isSafeInteger(context.expectedHistoryGeneration) || context.expectedHistoryGeneration <= 0)
        || context.expectedNavigationGeneration !== undefined && (!Number.isSafeInteger(context.expectedNavigationGeneration) || context.expectedNavigationGeneration < 0)
        || context.expectedUserId !== undefined && (typeof context.expectedUserId !== 'string' || !context.expectedUserId.trim())
        || context.host !== undefined && context.host !== 'workbench') throw new TypeError('透视报告交互上下文无效。')
      if (contextHostSheetId !== undefined && (typeof contextHostSheetId !== 'string' || !current.sheets.some(sheet => sheet.id === contextHostSheetId))) throw new TypeError('透视报告工作台宿主无效。')
      const permissionReport = currentPivot ?? creationReport
      if (!permissionReport) throw new Error('透视报告不存在。')
      assertPivotReportEditPermission(creationWorkbook ?? current, permissionReport, userId)
    }
    const assertCurrent = () => {
      this.assertAlive()
      guard?.()
      if (context?.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '透视报告准备已取消')
      if (this.getWorkbookModel(unitId) !== current || this.getWorkbookRevision(unitId) !== revision
        || this.editor.history.captureSavepoint(unitId).generation !== savepoint.generation || this.currentUserId !== userId
        || context?.expectedRevision !== undefined && context.expectedRevision !== revision
        || context?.expectedHistoryGeneration !== undefined && context.expectedHistoryGeneration !== savepoint.generation
        || context?.expectedUserId !== undefined && context.expectedUserId !== userId) {
        throw new Error('透视报告目标内容、用户或历史已更改。')
      }
      if (context?.expectedNavigationGeneration !== undefined && this.workbenchNavigationGeneration !== context.expectedNavigationGeneration
        || context?.host === 'workbench' && this.workbenchNavigationGeneration !== navigation) throw new ComputeError('COMPUTE_STALE_RESULT', '透视报告工作台宿主已切换')
      if (context?.host === 'workbench' && (this._activeWorkbookId !== unitId || this.editor.state.activeKind !== OfficeKinds.Workbook
        || current.activeSheetId !== (contextHostSheetId ?? currentPivot?.anchor.subUnitId ?? creationReport?.anchor.subUnitId))) throw new Error('透视报告工作台宿主已更改。')
    }
    assertCurrent()
    const event: ApiEventMap['BeforePivotTableChange'] = {
      unitId,
      subUnitId: subUnitId ?? currentPivot?.anchor.subUnitId ?? '',
      pivotTableId,
      commandId,
    }
    this.events.emit('BeforePivotTableChange', event)
    if (event.cancel) throw new Error(`Pivot table change was canceled: ${commandId}`)
    assertCurrent()
    let pivots: ApiEventMap['PivotTableRendered'][] = [], controls: ApiEventMap['SlicerChanged'][] = [], charts: ApiEventMap['PivotChartChanged'][] = []
    const changed = await this.commitWorkbookAsync(unitId, label, draft => {
      assertCurrent()
      update(draft)
      synchronizeSlicerSelections(draft, current)
    }, {
      expectedRevision: revision, expectedHistoryGeneration: savepoint.generation,
      assertCurrent, signal: context?.signal, timeoutMs: context?.timeoutMs,
      prepareView: candidate => {
        assertCurrent()
        if (context) {
          const report = candidate.pivotTables?.find(pivot => pivot.id === pivotTableId)
          if (report) assertPivotReportEditPermission(candidate, report, userId)
        }
        for (const view of candidate.slicers ?? []) {
          const previous = current.slicers?.find(control => control.id === view.id)
          if (!previous || equivalentModelData(previous, view)) continue
          assertSlicerFilterPermission(candidate, view, userId)
        }
        controls = (candidate.slicers ?? []).filter(view => !equivalentModelData(current.slicers?.find(previous => previous.id === view.id), view))
          .map(view => ({ unitId, hostSheetId: view.hostSheetId, slicerId: view.id, revision: view.revision }))
        pivots = (candidate.pivotTables ?? []).filter(pivot => !equivalentModelData(current.pivotTables?.find(previous => previous.id === pivot.id), pivot))
          .map(pivot => ({ unitId, subUnitId: pivot.anchor.subUnitId, pivotTableId: pivot.id, revision: pivot.revision,
            ...(pivot.outputRange ? { outputRange: { ...pivot.outputRange } } : {}) }))
        charts = (candidate.charts ?? []).filter(chart => chart.pivotTableId && !chart.ownedPivot
          && !equivalentModelData(current.charts?.find(previous => previous.id === chart.id), chart))
          .flatMap(chart => {
            const report = candidate.pivotTables?.find(pivot => pivot.id === chart.pivotTableId)
            return report ? [{ unitId, subUnitId: chart.sheetId, pivotChartId: chart.id, revision: chart.revision, reportRevision: report.revision }] : []
          })
      },
    })
    if (!changed) return false
    for (const payload of controls) this.publishObserverEvent('SlicerChanged', () => ({ ...payload }))
    for (const payload of pivots) {
      this.publishObserverEvent('PivotTableChanged', () => ({ unitId, subUnitId: payload.subUnitId, pivotTableId: payload.pivotTableId, revision: payload.revision }))
      this.publishObserverEvent('PivotTableRendered', () => cloneModel(payload))
    }
    for (const payload of charts) this.publishObserverEvent('PivotChartChanged', () => ({ ...payload }))
    return true
  }

  private commitSlicerChange(
    unitId: string,
    slicerId: string,
    hostSheetId: string | undefined,
    commandId: string,
    label: string,
    update: (model: WorkbookModel) => void,
    expectedRevision?: number,
    host?: 'workbench',
    ordinaryRefusals = false,
    runtime: SlicerCommandContext = {},
    workbenchSheetId?: string,
  ): boolean | Promise<boolean> {
    const context = slicerCommandContext({ expectedRevision, host,
      expectedHistoryGeneration: runtime.expectedHistoryGeneration,
      expectedNavigationGeneration: runtime.expectedNavigationGeneration,
      expectedUserId: runtime.expectedUserId, signal: runtime.signal, timeoutMs: runtime.timeoutMs })
    const current = this.getWorkbookModel(unitId)
    if (!current) { if (ordinaryRefusals) return false; throw new Error(`Workbook not found: ${unitId}`) }
    const currentSlicer = current.slicers?.find((slicer) => slicer.id === slicerId)
    if (!currentSlicer && !hostSheetId && ordinaryRefusals) return false
    const changesFilter = ['sheet.command.add-slicer', SLICER_PUBLIC_COMMANDS.insert, SLICER_PUBLIC_COMMANDS.insertTimeline,
      SLICER_PUBLIC_COMMANDS.dateRange, SLICER_PUBLIC_COMMANDS.dateCondition,
      'sheet.command.set-slicer-items', 'sheet.command.set-slicer-item-states', 'sheet.command.set-slicer-record-selection',
      'sheet.command.set-timeline-range', 'sheet.command.clear-slicer-filter',
      'sheet.command.set-slicer-connections'].includes(commandId)
    if (changesFilter && currentSlicer) {
      try { assertSlicerFilterPermission(current, currentSlicer, this.currentUserId) }
      catch (error) { if (ordinaryRefusals && error instanceof SlicerConnectionError) return false; throw error }
    }
    const revision = this.getWorkbookRevision(unitId), savepoint = this.editor.history.captureSavepoint(unitId),
      historyOwner = this.editor.history.units[unitId], navigation = this.workbenchNavigationGeneration, userId = this.currentUserId
    const sourceSignature = JSON.stringify(current)
    const assertCurrent = () => {
      this.assertAlive()
      if (context.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '切片器准备已取消')
      if (host === 'workbench' && (this.workbenchNavigationGeneration !== navigation || this._activeWorkbookId !== unitId || this.editor.state.activeKind !== OfficeKinds.Workbook
        || current.activeSheetId !== (workbenchSheetId ?? hostSheetId ?? currentSlicer?.hostSheetId))) throw new Error('切片器工作台宿主已更改。')
      if (this.getWorkbookModel(unitId) !== current || this.getWorkbookRevision(unitId) !== revision
        || JSON.stringify(current) !== sourceSignature
        || this.editor.history.units[unitId] !== historyOwner
        || this.editor.history.captureSavepoint(unitId).generation !== savepoint.generation
        || this.editor.history.captureSavepoint(unitId).revision !== savepoint.revision || this.currentUserId !== userId
        || expectedRevision !== undefined && expectedRevision !== revision
        || context.expectedHistoryGeneration !== undefined && context.expectedHistoryGeneration !== savepoint.generation
        || context.expectedNavigationGeneration !== undefined && context.expectedNavigationGeneration !== this.workbenchNavigationGeneration
        || context.expectedUserId !== undefined && context.expectedUserId !== userId) throw new Error('切片器目标内容、用户、历史或宿主已更改。')
    }
    assertCurrent()
    const event: ApiEventMap['BeforeSlicerChange'] = {
      unitId,
      hostSheetId: hostSheetId ?? currentSlicer?.hostSheetId ?? '',
      slicerId,
      commandId,
    }
    this.events.emit('BeforeSlicerChange', event)
    if (event.cancel) throw new Error(`Slicer change was canceled: ${commandId}`)
    assertCurrent()
    let added: ApiEventMap['SlicerAdded'][] = [], removed: ApiEventMap['SlicerRemoved'][] = [],
      updated: ApiEventMap['SlicerChanged'][] = [], pivots: ApiEventMap['PivotTableRendered'][] = [], charts: ApiEventMap['PivotChartChanged'][] = []
    let changed: boolean | Promise<boolean>
    try { changed = this.commitWorkbookAsync(unitId, label, draft => { assertCurrent(); update(draft) }, {
      expectedRevision: revision, expectedHistoryGeneration: savepoint.generation,
      signal: context.signal, timeoutMs: context.timeoutMs,
      assertCurrent,
      prepareView: candidate => {
        assertCurrent()
        const beforeControls = new Map((current.slicers ?? []).map(control => [control.id, control])),
          afterControls = new Map((candidate.slicers ?? []).map(control => [control.id, control]))
        for (const id of new Set([...beforeControls.keys(), ...afterControls.keys()])) {
          if (equivalentModelData(beforeControls.get(id), afterControls.get(id))) continue
          for (const [model, control] of [[current, beforeControls.get(id)], [candidate, afterControls.get(id)]] as const) {
            if (!control) continue
            assertSlicerViewPermission(model, control, userId, true)
          }
        }
        const control = candidate.slicers?.find(slicer => slicer.id === slicerId)
        if (changesFilter && control) assertSlicerFilterPermission(candidate, control, userId)
        added = (candidate.slicers ?? []).filter(view => !beforeControls.has(view.id)).map(view => ({ unitId, hostSheetId: view.hostSheetId, slicerId: view.id, type: view.type }))
        removed = (current.slicers ?? []).filter(view => !afterControls.has(view.id)).map(view => ({ unitId, hostSheetId: view.hostSheetId, slicerId: view.id }))
        updated = (candidate.slicers ?? []).filter(view => beforeControls.has(view.id) && !equivalentModelData(beforeControls.get(view.id), view))
          .map(view => ({ unitId, hostSheetId: view.hostSheetId, slicerId: view.id, revision: view.revision }))
        pivots = (candidate.pivotTables ?? []).filter(pivot => !equivalentModelData(current.pivotTables?.find(before => before.id === pivot.id), pivot))
          .map(pivot => ({ unitId, subUnitId: pivot.anchor.subUnitId, pivotTableId: pivot.id, revision: pivot.revision,
            ...(pivot.outputRange ? { outputRange: { ...pivot.outputRange } } : {}) }))
        charts = (candidate.charts ?? []).filter(chart => (chart.ownedPivot || chart.pivotTableId)
          && !equivalentModelData(current.charts?.find(before => before.id === chart.id), chart))
          .map(chart => ({ unitId, subUnitId: chart.sheetId, pivotChartId: chart.id, revision: chart.revision,
            reportRevision: chart.ownedPivot?.revision ?? candidate.pivotTables?.find(pivot => pivot.id === chart.pivotTableId)?.revision ?? 0 }))
      },
    }) } catch (error) { if (ordinaryRefusals && error instanceof SlicerConnectionError) return false; throw error }
    const publishEvents = (changed: boolean): boolean => {
    if (!changed) return ordinaryRefusals
    for (const payload of added) this.publishObserverEvent('SlicerAdded', () => ({ ...payload }))
    for (const payload of removed) this.publishObserverEvent('SlicerRemoved', () => ({ ...payload }))
    for (const payload of updated) this.publishObserverEvent('SlicerChanged', () => ({ ...payload }))
    for (const payload of pivots) {
      this.publishObserverEvent('PivotTableChanged', () => ({ unitId: payload.unitId, subUnitId: payload.subUnitId, pivotTableId: payload.pivotTableId, revision: payload.revision }))
      this.publishObserverEvent('PivotTableRendered', () => cloneModel(payload))
    }
    for (const payload of charts) this.publishObserverEvent('PivotChartChanged', () => ({ ...payload }))
    return true
    }
    return typeof changed === 'boolean' ? publishEvents(changed) : changed.then(publishEvents, error => {
      if (ordinaryRefusals && error instanceof SlicerConnectionError) return false
      throw error
    })
  }

  private commandKind(commandId: string, params: unknown): OfficeKind | undefined {
    if (isSheetTabUiCommand(commandId) || commandId === SHEET_PERMISSION_OPEN_PANEL) return 'workbook'
    if (isSheetPivotChartUiCommand(commandId)) return 'workbook'
    if (isSheetPivotTableUiCommand(commandId)) return 'workbook'
    if (isDocumentTableUiCommand(commandId) || isDocumentWorkbenchUiCommand(commandId) || isDocumentChartUiCommand(commandId)) return 'document'
    if (commandId === OFFICE_HISTORY_COMMANDS.docs) return 'document'
    if (commandId === OFFICE_HISTORY_COMMANDS.sheets) return 'workbook'
    if (Object.values(SHEET_INSTANCE_WATERMARK_COMMANDS).some(id => id === commandId)) return undefined
    const unitId = commandUnitId(params)
    if (unitId && this.documents.has(unitId)) return 'document'
    if (unitId && this.workbooks.has(unitId)) return 'workbook'
    if (commandId.startsWith('doc.') || commandId.startsWith('docs.') || commandId.startsWith('docs-latex.')) return 'document'
    if (commandId.startsWith('sheet.') || commandId.startsWith('workbook.')) return 'workbook'
    return undefined
  }

  /** A Before listener may reopen the same ID with revision zero. Capture the
   * model owner and history generation before dispatching view/page operations. */
  private captureDocumentTransientCommandTarget(commandId: string, params: unknown): { unitId: string; assertCurrent(): void } | undefined {
    const noteTarget = captureNoteObjectRequest(this, commandId, params)
    if (noteTarget) return noteTarget
    const tableUiTarget = captureDocumentTableUiCommandTarget(this, commandId, params)
    if (tableUiTarget) return tableUiTarget
    const workbenchUiTarget = captureDocumentWorkbenchUiCommandTarget(this, commandId, params)
    if (workbenchUiTarget) return workbenchUiTarget
    const chartUiTarget = captureDocumentChartUiCommandTarget(this, commandId, params)
    if (chartUiTarget) return chartUiTarget
    const contentControlRibbonTarget = captureDocumentContentControlRibbonCommandTarget(this, commandId, params)
    if (contentControlRibbonTarget) return contentControlRibbonTarget
    if (commandId === INVOKE_WORKBENCH_MENU) return workbenchMenuRegistryFor(this).captureInvocation(params)
    if (DOCUMENT_HYPERLINK_OPERATIONS.some(id => id === commandId)) {
      const operation = DOCUMENT_HYPERLINK_OPERATIONS.find(id => id === commandId)!
      if (params !== undefined) assertDocumentBodySerializable(params)
      const unitId = resolveDocumentHyperlinkOperationUnitId(this, operation, params)
      if (!unitId) return undefined
      const source = this.getDocumentModel(unitId), revision = this.getDocumentRevision(unitId), history = this.editor.history.units[unitId],
        generation = source ? this.editor.history.captureSavepoint(unitId).generation : undefined,
        inputGeneration = this.documentInput.get(unitId)?.generation, signature = workbookCommandParamsSignature(params),
        editor = getDocumentHyperlinkEditorOwner(this, unitId), userId = this.currentUserId,
        activeId = this._activeDocumentId, activeKind = this.editor.state.activeKind
      return { unitId, assertCurrent: () => {
        if (params !== undefined) assertDocumentBodySerializable(params)
        if (this.disposed || resolveDocumentHyperlinkOperationUnitId(this, operation, params) !== unitId
          || this.getDocumentModel(unitId) !== source || this.getDocumentRevision(unitId) !== revision
          || this.editor.history.units[unitId] !== history || source && this.editor.history.captureSavepoint(unitId).generation !== generation
          || this.documentInput.get(unitId)?.generation !== inputGeneration || getDocumentHyperlinkEditorOwner(this, unitId) !== editor
          || this.currentUserId !== userId || this._activeDocumentId !== activeId || this.editor.state.activeKind !== activeKind
          || workbookCommandParamsSignature(params) !== signature) {
          throw new RangeError('链接操作的文档、参数、历史、输入位置或界面宿主已改变。')
        }
      } }
    }
    if (commandId === DOCUMENT_SEARCH_REPLACE_COMMAND && params !== undefined) {
      assertDocumentSearchReplaceRequest(params)
      const unitId = params.unitId, source = this.getDocumentModel(unitId), revision = this.getDocumentRevision(unitId)
      const history = this.editor.history.units[unitId], generation = this.editor.history.captureSavepoint(unitId).generation
      const inputGeneration = this.documentInput.get(unitId)?.generation, signature = workbookCommandParamsSignature(params)
      const activeId = this._activeDocumentId, activeKind = this.editor.state.activeKind, userId = this.currentUserId
      return { unitId, assertCurrent: () => {
        assertDocumentSearchReplaceRequest(params)
        if (this.disposed || params.unitId !== unitId || this.getDocumentModel(unitId) !== source
          || this.getDocumentRevision(unitId) !== revision || this.editor.history.units[unitId] !== history
          || this.editor.history.captureSavepoint(unitId).generation !== generation
          || this.documentInput.get(unitId)?.generation !== inputGeneration || this.currentUserId !== userId
          || this._activeDocumentId !== activeId || this.editor.state.activeKind !== activeKind
          || workbookCommandParamsSignature(params) !== signature) {
          throw new RangeError('替换执行前的文档、参数、历史或输入位置已改变，请重新查找。')
        }
      } }
    }
    if (Object.values(DOCUMENT_SHAPE_UI_COMMANDS).some(id => id === commandId)) {
      const target = resolveDocumentShapeUiTarget(this, params), signature = workbookCommandParamsSignature(params),
        editor = getDocumentShapeEditorOwner(this, target.target.unitId)
      return { unitId: target.target.unitId, assertCurrent: () => {
        assertDocumentShapeRequestData(params)
        if (!target.current() || workbookCommandParamsSignature(params) !== signature
          || getDocumentShapeEditorOwner(this, target.target.unitId) !== editor) {
          throw new Error('形状界面命令的文档、参数、输入位置或界面宿主已改变。')
        }
      } }
    }
    if (commandId === DOCUMENT_PARAGRAPH_STYLE_COMMAND) return captureDocumentParagraphStyleCommandTarget(this, params)
    if (commandId === SET_DOCUMENT_PERMISSION_COMMAND || commandId === SET_DOCUMENT_PERMISSIONS_COMMAND) return captureDocumentPermissionCommandTarget(this, commandId, params)
    if (commandId === DOCUMENT_SECTION_API_COMMAND) return captureDocumentSectionApiTarget(this, params)
    if (isDocumentShapeCommandId(commandId)) return this.captureDocumentShapeCommandTarget(commandId, params)
    if (isDocumentTableMutation(commandId)) return this.captureDocumentTableCommandTarget(commandId, params)
    if ((Object.hasOwn(DOCUMENT_EDITOR_COMMAND_LABELS, commandId) || commandId === 'doc.command.insert-special-character')
      && params && typeof params === 'object' && 'command' in params) {
      const unitId = commandUnitId(params) ?? this._activeDocumentId, source = this.getDocumentModel(unitId)
      const revision = this.getDocumentRevision(unitId), history = this.editor.history.units[unitId]
      const generation = source ? this.editor.history.captureSavepoint(unitId).generation : undefined
      const userId = this.currentUserId, activeId = this._activeDocumentId, activeKind = this.editor.state.activeKind
      const signature = workbookCommandParamsSignature(params)
      return { unitId, assertCurrent: () => {
        if (this.disposed || commandUnitId(params) !== unitId || this.getDocumentModel(unitId) !== source
          || this.getDocumentRevision(unitId) !== revision || this.editor.history.units[unitId] !== history
          || source && this.editor.history.captureSavepoint(unitId).generation !== generation
          || this.currentUserId !== userId || this._activeDocumentId !== activeId || this.editor.state.activeKind !== activeKind
          || workbookCommandParamsSignature(params) !== signature) {
          throw new RangeError('编辑命令的文档、参数、用户或历史已改变，请重新执行。')
        }
      } }
    }
    const watermark = commandId === DOCUMENT_WATERMARK_COMMAND
    const print = commandId === DOCUMENT_PRINT_COMMAND
    const bookmark = isDocumentBookmarkCommand({ id: commandId })
    if (watermark) assertDocumentWatermarkCommandParams(params)
    if (print) assertDocumentPrintCommandParams(params)
    if (bookmark) {
      assertDocumentBodySerializable(params)
      assertDocumentEditorCommandRequest(params as DocumentEditorCommandRequest, commandId)
    }
    const guardedParams = watermark || print || bookmark ? workbookCommandParamsSignature(params) : undefined
    const zoom = commandId === DOCUMENT_ZOOM_COMMANDS.SetRatio || commandId === DOCUMENT_ZOOM_COMMANDS.SetRatioCommand
    const headerFooter = isDocumentHeaderFooterCommand(commandId)
    const tocCommand = commandId === DOCUMENT_TOC_INSERT_COMMAND || commandId === DOCUMENT_TOC_UPDATE_COMMAND
      || commandId === DOCUMENT_TOC_DELETE_COMMAND || commandId === DOCUMENT_TOC_DIALOG_OPERATION || commandId === SET_DOCUMENT_HEADING_COLLAPSED_COMMAND
    if (!zoom && !headerFooter && !tocCommand && !watermark && !print && !bookmark && commandId !== DOCUMENT_PAGE_SETUP_COMMAND) return undefined
    const headerFooterTarget = headerFooter ? captureDocumentHeaderFooterEditorTarget(this,
      resolveDocumentHeaderFooterRequest(commandId, params)) : undefined
    const resolveUnitId = () => zoom ? resolveDocumentZoomCommand(commandId, params, this._activeDocumentId).unitId
      : headerFooter ? resolveDocumentHeaderFooterRequest(commandId, params).unitId ?? this._activeDocumentId
      : commandUnitId(params) ?? this._activeDocumentId
    const unitId = resolveUnitId(), source = this.getDocumentModel(unitId)
    const generation = source ? this.editor.history.captureSavepoint(unitId).generation : undefined
    const history = this.editor.history.units[unitId]
    const revision = (tocCommand || watermark || print || bookmark || headerFooter) && source ? this.getDocumentRevision(unitId) : undefined
    const inputGeneration = (tocCommand || watermark || print || bookmark || headerFooter) && source ? this.getDocumentInputState(unitId)?.generation : undefined
    const userId = this.currentUserId, activeId = this._activeDocumentId, activeKind = this.editor.state.activeKind
    const printOwner = print ? getDocumentPrintEditorOwner(this, unitId) : undefined
    if (print && source) this.assertCanPrintDocument(unitId)
    return { unitId, assertCurrent: () => {
      if (watermark) assertDocumentWatermarkCommandParams(params)
      if (print) assertDocumentPrintCommandParams(params)
      if (bookmark) {
        assertDocumentBodySerializable(params)
        assertDocumentEditorCommandRequest(params as DocumentEditorCommandRequest, commandId)
      }
      if (resolveUnitId() !== unitId || this.getDocumentModel(unitId) !== source || this.editor.history.units[unitId] !== history
        || source && this.editor.history.captureSavepoint(unitId).generation !== generation
        || tocCommand && (this.currentUserId !== userId || this._activeDocumentId !== activeId || this.editor.state.activeKind !== activeKind
          || source && (this.getDocumentRevision(unitId) !== revision || this.getDocumentInputState(unitId)?.generation !== inputGeneration))
        || (watermark || print || bookmark) && (this.currentUserId !== userId || workbookCommandParamsSignature(params) !== guardedParams
          || source && (this.getDocumentRevision(unitId) !== revision || this.getDocumentInputState(unitId)?.generation !== inputGeneration))
        || bookmark && (this._activeDocumentId !== activeId || this.editor.state.activeKind !== activeKind)
        || print && (this._activeDocumentId !== activeId || this.editor.state.activeKind !== activeKind)
        || print && getDocumentPrintEditorOwner(this, unitId) !== printOwner
        || headerFooter && (this.currentUserId !== userId || this._activeDocumentId !== activeId || this.editor.state.activeKind !== activeKind
          || source && (this.getDocumentRevision(unitId) !== revision || this.getDocumentInputState(unitId)?.generation !== inputGeneration))
        || headerFooterTarget && !documentHeaderFooterEditorTargetCurrent(this, headerFooterTarget)) {
        throw new Error('命令执行前文档或打开代数已更改，请重新执行。')
      }
      if (print && source) this.assertCanPrintDocument(unitId)
    } }
  }

  private captureDocumentTableCommandTarget(commandId: string, params: unknown): { unitId: string; assertCurrent(): void } {
    assertDocumentTableRequestData(params)
    if (!params || typeof params !== 'object' || Array.isArray(params)) throw new TypeError('文档表格请求无效。')
    const input = params as { unitId?: string; command?: DocumentCommand; selection?: DocumentSelection; selectionHost?: import('../features/document/model/document-block-host.ts').DocumentAuxiliaryBlockHost | null }
    const unitId = input.unitId ?? this._activeDocumentId
    if (typeof unitId !== 'string' || !unitId) throw new TypeError('文档表格目标无效。')
    const source = this.getDocumentModel(unitId)
    if (!source) throw new Error(`Document not found: ${unitId}`)
    if (input.command && input.command.id !== commandId) throw new TypeError('文档表格命令与请求不一致。')
    const command = input.command ?? { ...params, id: commandId } as DocumentCommand
    const commandHost = (value: DocumentCommand) => isDocumentTableInsertion(commandId)
      ? documentTableInsertionHost(source, value as DocumentTableInsertionCommand, input.selectionHost) : value.host
    const host = commandHost(command)
    const signature = workbookCommandParamsSignature(params), revision = this.getDocumentRevision(unitId), history = this.editor.history.captureSavepoint(unitId).generation,
      generation = this.documentInput.get(unitId)?.generation, userId = this.currentUserId, activeId = this._activeDocumentId, activeKind = this.editor.state.activeKind,
      hostIdentity = host ? documentBlockHostId(host) : ''
    return { unitId, assertCurrent: () => {
      assertDocumentTableRequestData(params)
      const currentHost = commandHost((input.command ?? { ...params, id: commandId }) as DocumentCommand)
      if (this.getDocumentModel(unitId) !== source || this.getDocumentRevision(unitId) !== revision
        || this.editor.history.captureSavepoint(unitId).generation !== history || this.documentInput.get(unitId)?.generation !== generation
        || this.currentUserId !== userId || this._activeDocumentId !== activeId || this.editor.state.activeKind !== activeKind
        || workbookCommandParamsSignature(params) !== signature || (currentHost ? documentBlockHostId(currentHost) : '') !== hostIdentity) {
        throw new Error('表格命令的文档、内容区、参数、权限或输入上下文已改变。')
      }
    } }
  }

  private captureDocumentShapeCommandTarget(commandId: string, params: unknown): { unitId: string; assertCurrent(): void } {
    assertDocumentShapeRequestData(params)
    if (!params || typeof params !== 'object' || Array.isArray(params)) throw new TypeError('文档形状请求无效。')
    const input = params as DocumentEditorCommandRequest
    const unitId = input.unitId ?? this._activeDocumentId, source = this.getDocumentModel(unitId)
    if (!source) throw new Error(`Document not found: ${unitId}`)
    if (!input.command || input.command.id !== commandId) throw new TypeError('形状命令需要完整编辑请求。')
    const routed = resolveDocumentShapeEditorRequest(source, input), signature = workbookCommandParamsSignature(params),
      host = routed.command.host ? documentBlockHostId(routed.command.host) : '', revision = this.getDocumentRevision(unitId),
      generation = this.editor.history.captureSavepoint(unitId).generation, history = this.editor.history.units[unitId],
      inputGeneration = this.documentInput.get(unitId)?.generation, userId = this.currentUserId,
      activeId = this._activeDocumentId, activeKind = this.editor.state.activeKind
    return { unitId, assertCurrent: () => {
      assertDocumentShapeRequestData(params)
      const current = resolveDocumentShapeEditorRequest(source, input)
      if (this.getDocumentModel(unitId) !== source || this.getDocumentRevision(unitId) !== revision
        || this.editor.history.units[unitId] !== history || this.editor.history.captureSavepoint(unitId).generation !== generation
        || this.documentInput.get(unitId)?.generation !== inputGeneration || this.currentUserId !== userId
        || this._activeDocumentId !== activeId || this.editor.state.activeKind !== activeKind
        || workbookCommandParamsSignature(params) !== signature || (current.command.host ? documentBlockHostId(current.command.host) : '') !== host) {
        throw new Error('形状命令的文档、参数、选区、权限或输入内容区已改变。')
      }
    } }
  }

  private captureWorkbookCommandTarget(commandId: string, params: unknown): { unitId?: string; assertCurrent(): void } | undefined {
    if (commandId === SHEET_SPARKLINE_OPEN_PANEL || commandId === SHEET_SPARKLINE_OPEN_SELECTOR) {
      return captureSheetSparklineUiCommandTarget(this, commandId, params)
    }
    if (commandId === SHEET_SLICER_INSERT_DIALOG) return captureSheetSlicerUiCommandTarget(this, params)
    const hyperlinkUiTarget = captureSheetHyperlinkUiCommandTarget(this, commandId, params)
    if (hyperlinkUiTarget) return hyperlinkUiTarget
    const pivotTableUiTarget = captureSheetPivotTableUiCommandTarget(this, commandId, params)
    if (pivotTableUiTarget) return pivotTableUiTarget
    const pivotChartUiTarget = captureSheetPivotChartUiCommandTarget(this, commandId, params)
    if (pivotChartUiTarget) return pivotChartUiTarget
    const tabUiTarget = captureSheetTabUiCommandTarget(this, commandId, params)
    if (tabUiTarget) return tabUiTarget
    const activationTarget = captureSheetActivationTarget(this, commandId, params)
    if (activationTarget) return activationTarget
    const zoomTarget = captureSheetZoomTarget(this, commandId, params)
    if (zoomTarget) return zoomTarget
    const lifecycleTarget = captureSheetLifecycleCommandTarget(this, commandId, params)
    if (lifecycleTarget) return lifecycleTarget
    if (commandId === WORKBOOK_WINDOW_COMMANDS.set) {
      const input = workbookWindowsCommandInput(params), unitId = input.unitId, model = this.getWorkbookModel(unitId)
      if (!model) throw new Error(`Workbook not found: ${unitId}`)
      const userId = this.currentUserId, revision = this.getWorkbookRevision(unitId)
      const generation = this.editor.history.captureSavepoint(unitId).generation
      const signature = workbookCommandParamsSignature(input)
      return { unitId, assertCurrent: () => {
        this.assertAlive()
        if (this.currentUserId !== userId || this.getWorkbookModel(unitId) !== model || this.getWorkbookRevision(unitId) !== revision
          || this.editor.history.captureSavepoint(unitId).generation !== generation
          || workbookCommandParamsSignature(workbookWindowsCommandInput(params)) !== signature) {
          throw new Error('窗口命令执行前工作簿、历史、用户或参数已改变。')
        }
      } }
    }
    if (commandPreparesWorkbook(commandId)) {
      const initial = pivotCommandParts(params), signature = workbookCommandParamsSignature(initial.dto),
        unitId = commandUnitId(params) ?? this._activeWorkbookId, source = this.getWorkbookModel(unitId),
        revision = this.getWorkbookRevision(unitId), history = this.editor.history.units[unitId],
        generation = source ? this.editor.history.captureSavepoint(unitId).generation : undefined,
        navigation = this.workbenchNavigationGeneration, userId = this.currentUserId
      const guard = workbookCommandGuard(params)
      const host = initial.dto && typeof initial.dto === 'object' && 'host' in initial.dto ? initial.dto.host : undefined
      return { unitId, assertCurrent: () => {
        this.assertAlive()
        guard?.()
        const current = pivotCommandParts(params)
        if (current.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '透视命令已取消')
        if (current.signal !== initial.signal || workbookCommandParamsSignature(current.dto) !== signature
          || this.getWorkbookModel(unitId) !== source || this.getWorkbookRevision(unitId) !== revision
          || this.editor.history.units[unitId] !== history
          || source && this.editor.history.captureSavepoint(unitId).generation !== generation || this.currentUserId !== userId
          || host === 'workbench' && this.workbenchNavigationGeneration !== navigation)
          throw new ComputeError('COMPUTE_STALE_RESULT', '透视命令参数、内容、用户、历史或宿主已改变')
      } }
    }
    if (commandId === WORKBOOK_PROTECTION_PERMISSION_COMMAND) {
      const input = workbookProtectionPermissionCommandInput(params), model = this.getWorkbookModel(input.unitId), user = this.currentUserId
      if (!model) throw new Error(`Workbook not found: ${input.unitId}`)
      const generation = this.getWorkbookProtectionPermissionGeneration(input.unitId), signature = workbookCommandParamsSignature(params)
      return { unitId: input.unitId, assertCurrent: () => {
        this.assertAlive(); workbookProtectionPermissionCommandInput(params)
        if (this.currentUserId !== user || this.getWorkbookModel(input.unitId) !== model
          || this.getWorkbookProtectionPermissionGeneration(input.unitId) !== generation || workbookCommandParamsSignature(params) !== signature)
          throw new Error('命令执行前工作簿保护权限、用户或参数已改变。')
      } }
    }
    if (Object.values(SHEET_SHAPE_COMMANDS).some(id => id === commandId) || commandId === SHEET_DRAWING_PROPERTIES_COMMAND) {
      const read = () => {
        const { signal, ...dto } = sheetShapeCommandInput(params)
        const unitId = dto.unitId ?? this._activeWorkbookId, owner = this.getWorkbookModel(unitId)
        const sheetId = dto.sheetId ?? dto.subUnitId ?? owner?.activeSheetId
        return { dto, signal, unitId, owner, sheetId }
      }
      const target = read(), signature = workbookCommandParamsSignature(target.dto), revision = this.getWorkbookRevision(target.unitId),
        history = this.editor.history.units[target.unitId], generation = target.owner ? this.editor.history.captureSavepoint(target.unitId).generation : undefined,
        userId = this.currentUserId, activeId = this._activeWorkbookId, activeKind = this.editor.state.activeKind,
        cellSelection = target.sheetId ? workbookCommandParamsSignature(this.getSelectionState(target.unitId, target.sheetId)) : undefined
      // Drawing selection is a separate operation from cell selection. Both can
      // supply implicit command targets and are frozen before extension hooks.
      const drawingSelection = target.sheetId ? workbookCommandParamsSignature(getSheetDrawingSelection(this, target.unitId, target.sheetId)) : undefined,
        drawingGeneration = getSheetDrawingSelectionGeneration(this, target.unitId), editorOwner = getSheetShapeEditorOwner(this, target.unitId)
      return { unitId: target.unitId, assertCurrent: () => {
        const current = read()
        if (current.signal?.aborted || current.signal !== target.signal || current.unitId !== target.unitId || current.sheetId !== target.sheetId
          || current.owner !== target.owner || this.getWorkbookRevision(target.unitId) !== revision || this.editor.history.units[target.unitId] !== history
          || target.owner && this.editor.history.captureSavepoint(target.unitId).generation !== generation
          || this.currentUserId !== userId || this._activeWorkbookId !== activeId || this.editor.state.activeKind !== activeKind
          || workbookCommandParamsSignature(current.dto) !== signature
          || getSheetDrawingSelectionGeneration(this, target.unitId) !== drawingGeneration
          || getSheetShapeEditorOwner(this, target.unitId) !== editorOwner
          || target.sheetId && (workbookCommandParamsSignature(this.getSelectionState(target.unitId, target.sheetId)) !== cellSelection
            || workbookCommandParamsSignature(getSheetDrawingSelection(this, target.unitId, target.sheetId)) !== drawingSelection)) {
          throw new Error('形状命令的文档、参数、选区、权限或输入宿主已改变。')
        }
      } }
    }
    if (commandId === WORKBOOK_OUTPUT_PERMISSION_COMMAND) {
      const input = workbookOutputPermissionCommandInput(params), model = this.getWorkbookModel(input.unitId)
      if (!model) throw new Error(`Workbook not found: ${input.unitId}`)
      if (this.currentUserId !== this.permissionAdminUserId) throw new Error('只有权限管理员可以修改工作簿输出权限。')
      this.getWorkbookOutputPermissions(input.unitId)
      const generation = this.workbookOutputPermissions.generation(input.unitId), signature = workbookCommandParamsSignature(params)
      return { unitId: input.unitId, assertCurrent: () => {
        this.assertAlive(); workbookOutputPermissionCommandInput(params)
        if (this.getWorkbookModel(input.unitId) !== model || this.workbookOutputPermissions.generation(input.unitId) !== generation
          || workbookCommandParamsSignature(params) !== signature) throw new Error('命令执行前工作簿输出权限或参数已改变。')
      } }
    }
    if (Object.values(SHEET_INSTANCE_WATERMARK_COMMANDS).some(id => id === commandId)) {
      sheetInstanceWatermarkCommandInput(commandId, params)
      const signature = workbookCommandParamsSignature(params), generation = this.instanceSheetWatermark.generation
      return { assertCurrent: () => {
        this.assertAlive()
        sheetInstanceWatermarkCommandInput(commandId, params)
        if (generation !== this.instanceSheetWatermark.generation || workbookCommandParamsSignature(params) !== signature) throw new Error('命令执行前实例水印或参数已改变，请重新执行。')
      } }
    }
    const watermarkCommand = Object.values(SHEET_WATERMARK_COMMANDS).some(id => id === commandId)
    if (watermarkCommand) sheetWatermarkCommandInput(params, commandId === SHEET_WATERMARK_COMMANDS.set)
    const printCommand = Object.values(SHEET_PRINT_COMMANDS).some(id => id === commandId)
    const printInput = printCommand ? sheetPrintCommandInput(params) : undefined
    if (commandId === SHEET_PRINT_COMMANDS.cancel || commandId === SHEET_PRINT_COMMANDS.closeGrid) {
      const signature = workbookCommandParamsSignature(params)
      return { unitId: printInput!.unitId, assertCurrent: () => {
        sheetPrintCommandInput(params)
        if (workbookCommandParamsSignature(params) !== signature) throw new Error('命令执行前打印取消参数已改变。')
      } }
    }
    const guard = workbookCommandGuard(params)
    const inputCommand = commandId === COMMIT_SHEET_CELL_INPUT_COMMAND
    const protectionCommand = [SHEET_SET_PROTECTION_COMMAND, 'sheet.command.set-range-protection', 'sheet.command.remove-range-protection',
      'sheet.command.add-worksheet-protection', 'sheet.command.delete-worksheet-protection', 'sheet.command.protect-native-sheet', 'sheet.command.unprotect-native-sheet',
      'sheet.command.protect-native-workbook', 'sheet.command.unprotect-native-workbook'].includes(commandId)
    const convertOptions = commandId === SHEET_TABLE_CONVERT_COMMAND ? sheetTableConvertOptions(params) : undefined
    const styleCatalogCommand = Object.values(SHEET_STYLE_CATALOG_COMMANDS).some(id => id === commandId)
    const textImportCommand = Object.values(SHEET_TEXT_IMPORT_COMMANDS).some(id => id === commandId)
    const textImportInput = textImportCommand ? sheetTextImportCommandInput(params) : undefined
    const xmlImportCommand = Object.values(SHEET_XML_IMPORT_COMMANDS).some(id => id === commandId)
    const xmlImportInput = xmlImportCommand ? sheetXmlImportCommandInput(params) : undefined
    const textToColumnsCommand = commandId === SHEET_TEXT_TO_COLUMNS_COMMAND || commandId === SHEET_TEXT_TO_COLUMNS_ASYNC_COMMAND || commandId === OPEN_SHEET_TEXT_TO_COLUMNS_OPERATION
    if (textToColumnsCommand) sheetTextToColumnsCommandInput(params)
    const goalSeekCommand = commandId === SHEET_GOAL_SEEK_COMMAND || commandId === OPEN_SHEET_GOAL_SEEK_OPERATION
    const solverCommand = commandId === SHEET_SOLVER_COMMAND || commandId === SHEET_SOLVER_SETTINGS_COMMAND || commandId === SHEET_SOLVER_RESET_COMMAND || commandId === OPEN_SHEET_SOLVER_OPERATION
    if (commandId === SHEET_SOLVER_COMMAND || commandId === SHEET_SOLVER_SETTINGS_COMMAND) sheetSolverCommandInput(params)
    if (commandId === SHEET_GOAL_SEEK_COMMAND) sheetGoalSeekCommandInput(params)
    const removeDuplicatesCommand = commandId === SHEET_REMOVE_DUPLICATES_COMMAND || commandId === OPEN_SHEET_REMOVE_DUPLICATES_OPERATION
    if (removeDuplicatesCommand) sheetRemoveDuplicatesCommandInput(params)
    if (styleCatalogCommand) sheetStyleCatalogCommandInput(commandId, params)
    if (Object.values(SHEET_CUSTOM_METADATA_COMMANDS).some(id => id === commandId)) sheetCustomMetadataCommandInput(commandId, params)
    const tableCommand = xmlImportCommand || textImportCommand || solverCommand || goalSeekCommand || styleCatalogCommand || textToColumnsCommand || removeDuplicatesCommand || Object.values(SHEET_CUSTOM_METADATA_COMMANDS).some(id => id === commandId)
      || Object.values(SHEET_TABLE_FILTER_COMMANDS).some(id => id === commandId)
      || Object.values(SHEET_TABLE_COLUMN_COMMANDS).some(id => id === commandId)
      || Object.values(SHEET_TABLE_SELECTION_COLUMN_COMMANDS).some(id => id === commandId)
      || Object.values(SHEET_TABLE_ROW_COMMANDS).some(id => id === commandId) || commandId === SHEET_TABLE_CONFIG_COMMAND || commandId === DELETE_SHEET_TABLE_COMMAND
      || Object.values(SHEET_TABLE_THEME_COMMANDS).some(id => id === commandId)
      || commandId === SHEET_TABLE_CONVERT_COMMAND
      || commandId === SHEET_TABLE_COMMANDS.add
      || commandId === SHEET_TABLE_DESIGN_COMMAND
      || Object.values(SHEET_WATERMARK_COMMANDS).some(id => id === commandId)
      || printCommand
      || commandId === SHEET_FILTER_PANEL_COMMANDS.openTable || commandId === SHEET_FILTER_PANEL_COMMANDS.closeTable
      || protectionCommand
    if (!guard && commandId !== 'sheet.command.sort-range' && commandId !== 'sheet.command.toggle-auto-filter'
      && commandId !== CONFIGURE_SHEET_FILTER_COMMAND && !tableCommand && !inputCommand) return undefined
    const tableSort = commandId === SHEET_TABLE_FILTER_COMMANDS.sort
    const sortParts = tableSort ? sheetTableSortCommandParts(params) : undefined
    const commandData = () => tableSort ? sheetTableSortCommandParts(params).dto : params
    const paramsSignature = () => xmlImportCommand ? sheetXmlImportParamsSignature(params) : textImportCommand ? sheetTextImportParamsSignature(params) : workbookCommandParamsSignature(commandData())
    const frozenParams = tableCommand || inputCommand ? paramsSignature() : undefined
    const unitId = commandUnitId(params) ?? this._activeWorkbookId
    const source = this.getWorkbookModel(unitId), revision = this.getWorkbookRevision(unitId), userId = this.currentUserId
    const outputPermissionGeneration = printCommand && source ? this.getWorkbookOutputPermissionGeneration(unitId) : undefined
    const protectionPermissionGeneration = protectionCommand && source ? this.getWorkbookProtectionPermissionGeneration(unitId) : undefined
    const tableSelectionCommand = Object.values(SHEET_TABLE_SELECTION_COLUMN_COMMANDS).some(id => id === commandId)
      || commandId === SHEET_TABLE_ROW_COMMANDS.insertSelection || commandId === SHEET_TABLE_ROW_COMMANDS.removeSelection
      || commandId === SHEET_TABLE_CONVERT_COMMAND
      || commandId === SHEET_TABLE_DESIGN_COMMAND
    const tableSelectionInput = (tableSelectionCommand || inputCommand) && params && typeof params === 'object' && !Array.isArray(params) ? params as Record<string, unknown> : undefined
    const tableSelectionSheet = tableSelectionCommand ? source?.tables?.find(table => table.id === tableSelectionInput?.tableId)?.sheetId
      ?? (typeof tableSelectionInput?.sheetId === 'string' ? tableSelectionInput.sheetId : typeof tableSelectionInput?.subUnitId === 'string' ? tableSelectionInput.subUnitId : source?.activeSheetId) : undefined
    const inputSelectionSheet = inputCommand && tableSelectionInput?.navigation !== undefined
      ? typeof tableSelectionInput.sheetId === 'string' ? tableSelectionInput.sheetId : typeof tableSelectionInput.subUnitId === 'string' ? tableSelectionInput.subUnitId : source?.activeSheetId : undefined
    const selectionSheet = inputSelectionSheet ?? tableSelectionSheet
    const selectionSignature = selectionSheet === undefined ? undefined : workbookCommandParamsSignature(this.getSelectionState(unitId, selectionSheet))
    const generation = source ? this.editor.history.captureSavepoint(unitId).generation : undefined
    const history = this.editor.history.units[unitId]
    const assertCurrent = (): void => {
      if (textImportCommand && sheetTextImportCommandInput(params).text !== textImportInput?.text) throw new Error('文本导入来源在执行前已更改。')
      if (xmlImportCommand && sheetXmlImportCommandInput(params).text !== xmlImportInput?.text) throw new Error('XML 导入来源在执行前已更改。')
      if (watermarkCommand) sheetWatermarkCommandInput(params, commandId === SHEET_WATERMARK_COMMANDS.set)
      if (printCommand) sheetPrintCommandInput(params)
      guard?.()
      if ((commandUnitId(params) ?? this._activeWorkbookId) !== unitId || this.currentUserId !== userId
        || (tableCommand || inputCommand) && paramsSignature() !== frozenParams
        || sortParts && sheetTableSortCommandParts(params).runtime.some((value, index) => value !== sortParts.runtime[index])
        || printCommand && source && this.getWorkbookOutputPermissionGeneration(unitId) !== outputPermissionGeneration
        || protectionCommand && source && this.getWorkbookProtectionPermissionGeneration(unitId) !== protectionPermissionGeneration
        || commandId === SHEET_TABLE_CONVERT_COMMAND && sheetTableConvertOptions(params) !== convertOptions
        || selectionSheet !== undefined && workbookCommandParamsSignature(this.getSelectionState(unitId, selectionSheet)) !== selectionSignature
        || this.getWorkbookModel(unitId) !== source || this.getWorkbookRevision(unitId) !== revision || this.editor.history.units[unitId] !== history
        || source && this.editor.history.captureSavepoint(unitId).generation !== generation) {
        throw new Error('命令执行前工作簿、用户或打开代数已更改，请重新执行。')
      }
    }
    assertCurrent()
    return { unitId, assertCurrent }
  }

  /** Capture both units and the clipboard before extension hooks run. A hook
   * cannot redirect an implicit paste or replace a unit with the same ID. */
  private captureChartPasteCommandTarget(commandId: string, params: unknown): { unitId: string; assertCurrent(): void } | undefined {
    if (commandId !== PASTE_COPIED_CHART_COMMAND) return undefined
    if (params !== undefined && (!params || typeof params !== 'object' || Array.isArray(params))) throw new TypeError('图表粘贴参数必须为对象。')
    const input = (params ?? {}) as ChartObjectPasteInput
    const resolveTarget = () => {
      const unitId = input.unitId ?? this.activeWorkbookId
      return { unitId, sheetId: chartObjectSheetId(input) ?? this.getWorkbookModel(unitId)?.activeSheetId }
    }
    const target = resolveTarget(), targetOwner = this.getWorkbookModel(target.unitId), userId = this.currentUserId
    const store = chartObjectClipboardStore(this.pinia), clipboardId = store.clipboard?.id, ticket = store.request
    const sourceUnitId = store.clipboard?.source.unitId, sourceOwner = sourceUnitId ? this.getWorkbookModel(sourceUnitId) : undefined
    const targetHistory = this.editor.history.units[target.unitId], sourceHistory = sourceUnitId ? this.editor.history.units[sourceUnitId] : undefined
    const targetGeneration = targetOwner ? this.editor.history.captureSavepoint(target.unitId).generation : undefined
    const sourceGeneration = sourceOwner && sourceUnitId ? this.editor.history.captureSavepoint(sourceUnitId).generation : undefined
    return { unitId: target.unitId, assertCurrent: () => {
      const resolved = resolveTarget()
      if (resolved.unitId !== target.unitId || resolved.sheetId !== target.sheetId || this.currentUserId !== userId
        || this.getWorkbookModel(target.unitId) !== targetOwner || this.editor.history.units[target.unitId] !== targetHistory
        || targetOwner && this.editor.history.captureSavepoint(target.unitId).generation !== targetGeneration
        || sourceUnitId && (this.getWorkbookModel(sourceUnitId) !== sourceOwner || this.editor.history.units[sourceUnitId] !== sourceHistory
          || sourceOwner && this.editor.history.captureSavepoint(sourceUnitId).generation !== sourceGeneration)
        || store.clipboard?.id !== clipboardId || store.request !== ticket) {
        throw new Error('命令执行前图表粘贴的来源、目标或剪贴板已更改，请重新执行。')
      }
    } }
  }

  private assertContentUnitIdentity(kind: OfficeKind, id: string): void {
    if (hasPdfUnitId(this, id)) throw new TypeError('The Office unit ID is already used by a PDF.')
    const opposite = kind === OfficeKinds.Workbook ? this.documents.has(id) || this.editor.document.model.id === id
      : this.workbooks.has(id) || this.editor.workbook.model.id === id
    if (opposite) throw new TypeError('工作簿与文档必须使用不同标识，不能共用内容历史。')
  }

  private assertAlive(): void {
    if (this.isDisposed) throw new Error('OfficeStudio has been disposed')
  }

  private releaseDocumentWatermarkEditors(unitId?: string): void {
    try { clearDocumentWatermarkEditors(this, unitId) }
    catch (error) {
      const failure = { eventName: 'DocDisposed' as const, error }
      this.eventListenerErrors.push(failure)
      this.publishObserverEvent('EventListenerError', () => failure)
    }
  }

  private releaseDocumentPrintEditors(unitId?: string): void {
    try { clearDocumentPrintEditors(this, unitId) }
    catch (error) {
      const failure = { eventName: 'DocDisposed' as const, error }
      this.eventListenerErrors.push(failure)
      this.publishObserverEvent('EventListenerError', () => failure)
    }
  }

  private releaseSheetPrintEditors(unitId?: string): void {
    try { clearSheetPrintEditors(this, unitId) }
    catch (error) {
      const failure = { eventName: 'WorkbookDisposed' as const, error }
      this.eventListenerErrors.push(failure)
      this.publishObserverEvent('EventListenerError', () => failure)
    }
  }
}

function sheetTableSortCommandParts(params: unknown): { dto: unknown; runtime: unknown[] } {
  if (!params || typeof params !== 'object' || Array.isArray(params)) return { dto: params, runtime: [] }
  const { signal, assertCurrent, onProgress, ...dto } = params as Record<string, unknown>
  return { dto, runtime: [signal, assertCurrent, onProgress] }
}

function commandObserverPayload(id: string, params: unknown): unknown {
  return cloneCommandPayload(id === SHEET_TABLE_FILTER_COMMANDS.sort ? sheetTableSortCommandParts(params).dto
    : isOfficeSignatureCommand(id) ? officeSignatureCommandData(params)
    : id === OFFICE_EXPORT_COMMANDS.model || id === OFFICE_EXPORT_COMMANDS.pdf ? officeExportCommandData(params)
    : commandPreparesWorkbook(id) ? pivotCommandParts(params).dto : params)
}

function commandUnitId(params: unknown): string | undefined {
  if (!params || typeof params !== 'object') return undefined
  if ('unitId' in params && typeof params.unitId === 'string') return params.unitId
  if (Array.isArray(params)) {
    const ids = new Set(params.map(commandUnitId).filter((id): id is string => id !== undefined))
    return ids.size === 1 ? ids.values().next().value : undefined
  }
  // Public drawing batches carry their host on the referenced children.
  if ('children' in params && Array.isArray(params.children)) return commandUnitId(params.children)
  if ('drawings' in params && Array.isArray(params.drawings)) return commandUnitId(params.drawings)
  return 'documentId' in params && typeof params.documentId === 'string' ? params.documentId : undefined
}

function requirePivot(model: WorkbookModel, pivotTableId: string) {
  const pivot = model.pivotTables?.find((candidate) => candidate.id === pivotTableId)
  if (!pivot) throw new Error(`Pivot table not found: ${pivotTableId}`)
  return pivot
}

function requireSheet(model: WorkbookModel, sheetId: string) {
  const sheet = model.sheets.find((candidate) => candidate.id === sheetId)
  if (!sheet) throw new Error(`Worksheet not found: ${sheetId}`)
  return sheet
}

function rangeEditFromParams(params: unknown): { sheetId: string; range: CellRange } | undefined {
  if (!params || typeof params !== 'object') return undefined
  const input = params as Record<string, unknown>
  if (typeof input.sheetId !== 'string' || !input.range || typeof input.range !== 'object') return undefined
  const source = input.range as Record<string, unknown>
  const startCol = source.startCol ?? source.startColumn
  const endCol = source.endCol ?? source.endColumn
  const values = [source.startRow, startCol, source.endRow, endCol]
  if (!values.every(value => typeof value === 'number' && Number.isInteger(value))) return undefined
  return {
    sheetId: input.sheetId,
    range: { startRow: source.startRow as number, startCol: startCol as number, endRow: source.endRow as number, endCol: endCol as number },
  }
}

function requireSlicer(model: WorkbookModel, slicerId: string) {
  const slicer = model.slicers?.find((candidate) => candidate.id === slicerId)
  if (!slicer) throw new Error(`Slicer not found: ${slicerId}`)
  return slicer
}

function requireChart(model: WorkbookModel, chartId: string): ChartModel {
  const chart = model.charts?.find((candidate) => candidate.id === chartId)
  if (!chart) throw new Error(`Chart not found: ${chartId}`)
  return chart
}

