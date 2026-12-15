import './style.css'
export { OfficeFontListKey, type OfficeFontList } from './platform/ribbon/ribbon-fonts'
export type { OfficeFontCatalogEntry, OfficeFontCatalogInput } from './platform/ribbon/workbench-font-catalog'
export { FShortcut, type OfficeShortcut, type OfficeShortcutDisplay } from './platform/ribbon/workbench-shortcuts'
export type { OfficeUIPartOptions, OfficeUIContent, OfficeOverlayOptions, OfficeMessageOptions } from './platform/ribbon/workbench-ui-extensions'
export type { OfficePlugin, OfficePluginContext, OfficeServiceKey } from './api/office-plugins'
export { OFFICE_DATA_SOURCE_SERVICES } from './api/office-data-source-services.ts'
export { OFFICE_PLATFORM_SERVICES, type OfficeParserFactory, type OfficeWriterFactory, type OfficeComputeWorkerFactory, type OfficeSignatureFactory } from './api/office-platform-services.ts'
export { OfficeCommandDisabledError, type OfficeCommandDisableReason, type OfficeCommandLockOptions } from './platform/commands/command-availability.ts'
export type { OfficeAuxiliaryWorkerFactory, OfficeAuxiliaryWorkerRequest, OfficeAuxiliaryWorkerKind } from './api/office-platform-services.ts'
export { OFFICE_SIGNATURE_COMMANDS } from './api/office-signature-commands.ts'
export type { OfficeSignatureCommandInput, OfficeSignatureCommandOptions, OfficeSignatureCommandOutcome } from './api/office-signature-commands.ts'
export type { OfficeSignatureArchiveRequest, OfficeSignatureCreation, OfficeSignatureVerification, OfficeSignatureRevocation, OfficeSignatureTimestampTrust,
  OfficeSignatureValidationReferences, OfficeSignatureValidationTimestamp, OfficeSignatureValidationTimestampKind,
  OfficeSignatureCertificate, OfficeCertificateExtensions, OfficeCertificateCrlDistributionPoint, OfficeSignatureProgress,
  OfficeSignatureClient, OfficeSignatureExternalReference, OfficeSignatureRuntimeOptions, OfficeSignatureOutcome } from './features/signatures/office-signature-types.ts'
export { OfficeSignatureError } from './features/signatures/office-signature-types.ts'
export type { OfficeSignedPackageSource, OfficeNativeSignatureInfo } from './features/signatures/office-signature-source.ts'
export { OfficeComputeClient, type ComputeClientOptions, type ComputeWorkerPort, type ComputeJob, type SubmitComputeOptions } from './compute/client.ts'
export type { NativeSheetRangeIdentityProvider, NativeSheetRangeIdentityRequest } from './features/sheet-protection/sheet-native-editable-range-access.ts'
export type { DocumentTextFormFormat, DocumentContentControlForm, DocumentContentControlTextForm, DocumentTextFormComb } from './domain/model'
export type { DocumentFormIssue, DocumentFormValue, DocumentFormValidationResult, DocumentFormCompletionResult } from './features/document/services/document-form-validation'
export type { NativeSheetEditableRange } from './domain/sheet-native-editable-ranges'
export type { NativeSheetProtection, NativeSheetProtectionFlag } from './domain/sheet-native-protection'
export type { NativeWorkbookProtection, NativeWorkbookProtectionTarget, OfficeProtectionCredential } from './domain/workbook-native-protection'
export { WORKBENCH_CONTROL_THEME, workbenchAntTheme } from './platform/workbench-theme'
export { WorkbenchThemeService } from './platform/workbench-theme-service'
export { WorkbenchThemeKey, workbenchThemeColorTokens, useWorkbenchThemeColorTokens } from './platform/workbench-theme-colors'
export { defaultWorkbenchTheme, normalizeWorkbenchTheme, workbenchThemeAccent, workbenchThemeForAccent } from './platform/workbench-theme-model'
export type { WorkbenchTheme, WorkbenchThemePalette, WorkbenchThemePaletteName } from './platform/workbench-theme-model'

export { ChartThemeRegistry, type IEchartTheme, type IEchartThemeContent, type IEchartThemeAxisConfig } from './features/charts/chart-theme-registry'
export { OfficeConversionError, OfficeConversionService, officeConversionFor } from './api/office-conversion'
export * from './api/office-conversion-types'
export { OFFICE_EXPORT_COMMANDS, assertOfficeExportPermission } from './api/office-export-commands'
export type { OfficeExportCommandInput } from './api/office-export-commands'
export * from './features/history/unit-comparison-types'
export { FUnitComparison } from './api/facade'
export { sheetLayerPanel, type SheetLayerFilter, type SheetLayerSection } from './features/sheet-drawings/sheet-layer-panel.ts'
export type { SheetDrawingObjectEntry } from './features/sheet-drawings/sheet-drawing-properties.ts'
export { SHEET_CROSSHAIR_OPERATIONS, sheetCrosshairPalette, type SheetCrosshairOperation, type SheetCrosshairState,
  type SheetCrosshairSwatch } from './features/sheet-crosshair/crosshair-highlight.ts'
export { sheetThreadPanelRows, type SheetThreadRow, type SheetThreadScope, type SheetThreadStatus } from './features/sheet-workbench/sheet-thread-panel.ts'
export { sheetHyperlinkTargetIncludesSelection, SHEET_HYPERLINK_OPERATIONS, SET_SHEET_HYPERLINK_COMMAND, REMOVE_SHEET_HYPERLINK_COMMAND,
  type SheetHyperlinkRequest, type SheetHyperlinkHit, type SheetHyperlinkAccess, type SheetHyperlinkDraft,
  type SheetHyperlinkAddress, type RemoveSheetHyperlinkInput } from './features/sheet-workbench/sheet-hyperlink.ts'
export { SHEET_SPARKLINE_OPEN_PANEL, SHEET_SPARKLINE_OPEN_SELECTOR, bindSheetSparklineUiHost,
  type SheetSparklineUiHost, type SheetSparklineUiInput, type SheetSparklineUiCommand, type SheetSparklinePrimary } from './api/sheet-sparkline-ui-commands.ts'
export { SHEET_SLICER_INSERT_DIALOG, bindSheetSlicerUiHost, type SheetSlicerUiHost, type SheetSlicerUiInput,
  type SheetSlicerInsertTarget, type SheetSlicerResolvedTarget, type SheetSlicerInsertSelection } from './api/sheet-slicer-ui-commands.ts'
export { bindSheetHyperlinkUiHost, type SheetHyperlinkUiHost, type SheetHyperlinkUiInput,
  type SheetHyperlinkUiCommand } from './api/sheet-hyperlink-ui-commands.ts'
export type { PdfRecordingParameter } from './features/pdf/pdf-recording-parameters.ts'
export type { PdfRecordingMapping, PdfRecordingSource, PdfRecordingObject, PdfRecordingCandidate } from './features/pdf/pdf-cross-recording.ts'
export { editPdfRecording, PDF_SEQUENCE_COMMANDS, type PdfExtensionCapabilities, type PdfSequenceCommand, type PdfSequenceRequest, type PdfSequenceStep, type PdfSequenceResult } from './features/pdf/pdf-command-sequence.ts'
export { FPdf, FPdfPage, PDF_COMMANDS, type PdfSubmitFormOptions, type PdfElementLayer, type PdfElementSlot, type FPdfPageElement } from './api/pdf-facade.ts'
export type { PdfContentLayoutOptions, PdfContentAutoFitOptions, PdfContentAutoFitLayout, PdfImageInsertOptions,
  PdfImageStampOptions, PdfImageStampCommandParams, PdfImageInsertCommandParams } from './api/pdf-facade.ts'
export { PDF_IMAGE_MAX_PAGE_RATIO, type PdfImageCropPoints, type PdfImagePlacement } from './features/pdf/pdf-image-insertion.ts'
export type { PdfObjectClipboardData } from './features/pdf/pdf-object-clipboard.ts'
export type { PdfNativeSignatureReport } from './features/pdf/pdf-native-client.ts'
export { DEFAULT_PDF_PAGE_NUMBER_SETTINGS, isPdfPageNumberObject, type PdfPageNumberChange, type PdfPageNumberSettings } from './features/pdf/pdf-page-numbering.ts'
export type { PdfServerOptions, PdfServerOpenOptions, PdfConfirmedExportOptions } from './api/pdf-server-facade.ts'
export { OfficeServerPdfTransport, type ConfirmedOfficePdf, type OfficePdfRevisionOptions } from './features/collaboration/pdf-server-document.ts'
export { FPdfAnnotation, type PdfAnnotationStyle, type PdfAnnotationInk, type PdfAnnotationMarkup,
  type PdfAnnotationStroke, type PdfAnnotationInsertOptions } from './api/pdf-annotation.ts'
export { FPdfDivider, type PdfDividerInsertOptions, type PdfDividerStroke, type PdfDividerTransform } from './api/pdf-divider.ts'
export { FPdfShape, type PdfShapeKind, type PdfElementTransform, type PdfElementTransformInput, FPdfTextBox, PdfTextAnchor, type PdfTextBoxInsertOptions, type PdfTextBoxRun, FPdfParagraph, FPdfList, FPdfTable, FPdfTableCell, type PdfPageElementPlacement,
  type PdfParagraphInsertOptions, type PdfListInsertOptions, type PdfTableInsertOptions } from './api/pdf-structured-content.ts'
export { FPdfWordArt, type PdfWordArtInsertOptions } from './api/pdf-word-art.ts'
export { FPdfChart } from './api/pdf-chart.ts'
export { PDF_IMAGE_CROP_RATIOS, fitPdfImageCropRatio, movePdfImageCrop, isValidPdfImageCrop, type PdfImageCropHandle, type PdfImageCropCommandParams } from './features/pdf/pdf-image-crop.ts'
export { PdfImageSourceTypes, type PdfImageSourceType, type PdfImageSourceOptions, type PdfImageResolver, type PdfImageResolveRequest } from './features/pdf/pdf-image-source.ts'
export { FPdfImage, FPdfImageBuilder, type PdfImageBuilderInfo, type PdfImageContentObject } from './api/pdf-image.ts'
export type { PdfChartData, PdfChartSeries, PdfChartKind } from './features/pdf/pdf-chart.ts'
export { PDF_WORD_ART_PRESETS, type PdfWordArtPreset, type PdfWordArtStyle, type PdfWordArtGradient,
  type PdfWordArtOutline, type PdfWordArtShadow, type PdfWordArtGlow } from './features/pdf/pdf-word-art.ts'
export { MAX_PDF_TEXT_RECORD_BYTES, PDF_LIST_PRESETS, PDF_TABLE_THEMES, newPdfTableCellStyle } from './features/pdf/pdf-structured-content.ts'
export { DEFAULT_PDF_TABLE_STYLE_ID, DEFAULT_PDF_TABLE_STYLE_OPTIONS, DEFAULT_PDF_TABLE_THEME_PALETTE, DEFAULT_PDF_TABLE_THEME_PRESETS,
  PDF_TABLE_THEME_GROUPS, PDF_TABLE_THEME_REGIONS, resolvePdfTableThemePalette, buildDefaultPdfTableThemes, mergePdfTableCellStyle, resolvePdfTableCellStyle } from './features/pdf/pdf-table-theme.ts'
export type { PdfTableThemePreset, PdfTableThemePresetGroup, PdfTableThemeSnapshot, PdfTableThemeColorRamp, PdfTableThemePalette,
  PdfTableThemeRegion } from './features/pdf/pdf-table-theme.ts'
export { deletePdfListItemBoundary, deletePdfTextRecordBoundary, enterPdfListItem, setPdfListItemParagraph,
  enterPdfTextRecord,
  pdfTextRecordRuns, pdfTextRecordStyleAt, replacePdfTextRecordRange, replacePdfTextRecordRanges,
  updatePdfTextRecord, setPdfTextRecordStyle, setPdfTextRecordRangeStyle } from './features/pdf/pdf-structured-records.ts'
export type { PdfTextDeleteDirection, PdfTextRecordBoundaryResult, PdfTextRecordSelection } from './features/pdf/pdf-structured-records.ts'
export type { PdfStructuredContent, PdfParagraphContent, PdfParagraphBlock, PdfParagraphBlockInput, PdfParagraphStyle, PdfParagraphLineHeightMode,
  PdfBlockTextStyle, PdfTextBaseline, PdfTextListStyle, PdfTextRun, PdfBlockAlignment, PdfTableCellStroke, PdfStructuredKind, PdfTextFill, PdfListContent, PdfListItem, PdfListItemInput, PdfListKind, PdfListPreset,
  PdfTableContent, PdfTableCell, PdfTableCellStyle, PdfTableCellTextStyle, PdfTableRange, PdfTableTheme, PdfTableThemeId, PdfTableThemeOptions } from './features/pdf/pdf-structured-content.ts'
export type { PdfContentObjectInsertion, PdfDividerStrokeStyle, PdfTextAutoFit } from './features/pdf/pdf-content-object-model.ts'
export { DEFAULT_PDF_TEXT_INSERTION_STYLE, withPdfTextInsertionDefaults } from './features/pdf/pdf-content-text-defaults.ts'
export { PDF_FONT_SIZE_PRESETS, pdfFontFamilyOptions, pdfSignatureFontFamilyOptions, stepPdfFontSize } from './features/pdf/pdf-font-controls.ts'
export { PDF_CSS_PIXELS_PER_POINT, pdfPointsToCssPx, pdfCssPxToPoints } from './features/pdf/pdf-unit-controls.ts'
export { pdfDefaultElementInsertionFrame, pdfDefaultElementInsertionPlacement,
  type PdfElementInsertionPreset } from './features/pdf/pdf-content-placement.ts'
export { PDF_MENU_KEYS } from './features/pdf/pdf-menu-keys.ts'
export { PDF_WORKBENCH_ACTIONS, type PdfWorkbenchAction, type PdfWorkbenchActionParams, type PdfObjectNudgeDirection, type PdfImageTransform, type PdfPageLayout, type PdfZoom } from './features/pdf/pdf-workbench-actions.ts'
export type { PdfDestination } from './features/pdf/pdf-destination.ts'
export { default as PdfWorkbench } from './components/pdf/PdfWorkbench.vue'
export type { PdfCapability, PdfCreateOptions, PdfOpenOptions, PdfExportOptions, PdfSplitOptions, PdfLinkQuad, PdfLinkAction, PdfLinkTarget, PdfNamedNavigation, PdfPageLink, PdfPermissionProvider, PdfRectangle, PdfRenderOptions, PdfSearchOptions, PdfSnapshot, PdfUnitOptions } from './api/pdf-facade.ts'
export type { PdfAnnotationFrame, PdfAnnotationPaint } from './features/pdf/pdf-annotation-model.ts'
export type { PdfAnnotationMention, PdfMentionNotice } from './features/pdf/pdf-annotation-mentions.ts'
export type { PdfAnnotation, PdfAnnotationBounds, PdfAnnotationColor, PdfAnnotationInput, PdfAnnotationKind, PdfAnnotationQuad, PdfPoint } from './api/pdf-facade.ts'
export { PDF_BUILTIN_STAMPS, PDF_CUSTOM_IMAGE_STAMP, PDF_CUSTOM_TEXT_STAMP, validPdfStampText, type PdfBuiltinStamp } from './features/pdf/pdf-stamps.ts'
export type { PdfVisualSignatureMethod } from './features/pdf/pdf-content-object-model.ts'
export type { PdfAppendOptions, PdfAppendOutcome, PdfCopyPageCommandParams, PdfCopyPageOutcome, PdfMetadataPatch, PdfPageFrameChange, PdfReplaceOptions, PdfSanitizeOptions } from './api/pdf-facade.ts'
export type { PdfOutlineChange } from './api/pdf-facade.ts'
export type { PdfArchiveTags, PdfDownloadSettings } from './features/pdf/pdf-download-model.ts'
export type { PdfDownloadFormat, PdfDownloadOptions } from './api/pdf-facade.ts'
export type { PdfFilePermissions, PdfFilePermissionSettings, PdfProtectionOptions, PdfProtectionOutputOptions, PdfRedactionSelection } from './api/pdf-facade.ts'
export type { PdfEditableOcrOptions, PdfOcrOptions, PdfOcrSelection, PdfOcrService, PdfOcrServiceFactory, PdfOcrSpan } from './features/pdf/pdf-ocr-model.ts'
export type { PdfFormFieldPermissionProvider, PdfFormDesignChange, PdfFormDesignField, PdfFormDesignWidget, PdfFormField, PdfFormKind, PdfFormValue } from './api/pdf-facade.ts'
export type { PdfFormAction, PdfFormSubmissionDiagnosticCode, PdfFormSubmissionField, PdfFormSubmissionFormat, PdfFormSubmissionOptions,
  PdfFormSubmissionRequest, PdfFormSubmissionResult, PdfFormSubmissionService } from './features/pdf/pdf-form-submission.ts'
export { createBrowserPdfFormSubmissionService } from './features/pdf/pdf-browser-form-submission.ts'
export type { PdfContentObject, PdfContentObjectInput, PdfContentObjectKind, PdfContentAlignment, PdfContentDirection } from './api/pdf-facade.ts'
export type { PdfAnnotationTransformPreview, PdfContentObjectTransformPreview, PdfLinkTransformPreview } from './api/pdf-facade.ts'
export type { PdfContentImage, PdfContentImageAsset, PdfContentImageFormat } from './api/pdf-facade.ts'
export { PDF_CONTENT_IMAGE_FORMATS } from './features/pdf/pdf-content-object-model.ts'
export { PDF_IMAGE_FILE_ACCEPT, PDF_IMAGE_MIME_TYPES } from './features/pdf/pdf-image-bytes.ts'
export type { WasmImagePreparationMetrics } from './platform/wasm/task-protocol.ts'
export type { NativePdfTaskOptions, PdfDocumentInformation, PdfOutlineEntry, PdfRenderedPage, PdfSearchMatch,
  PdfSearchOutcome, PdfSearchRectangle, PdfTextGlyph, PdfTextSpan, PdfContentRecordLayout, PdfContentTextRunLayout, PdfContentMarkerLayout,
  PdfContentTextGlyphLayout, PdfContentTextCaretLayout, NativePdfContentAutoFitLayout } from './features/pdf/pdf-native-client.ts'
export type { PdfPrintOptions } from './features/pdf/pdf-print.ts'
export type { PdfPage, PdfPageChange } from './features/pdf/pdf-page-plan.ts'
export { FMenu, FSubmenu, type IFacadeMenuItem, type IFacadeSubmenuItem } from './api/menu-facade'
export { BuiltInUIPart, type WorkbenchUiPart, type WorkbenchMenuConfig, type WorkbenchMenuOverride } from './platform/ribbon/workbench-menu-registry'
export type { SheetCustomMetadata, SheetCustomMetadataValue } from './features/sheet-workbench/sheet-custom-metadata'
export type { DocumentParagraphFindOptions, DocumentParagraphFindQuery, DocumentParagraphTextRange, DocumentPublicParagraphInfo } from './api/document-paragraph-actions'
export type { DocumentPublicDeleteRange } from './api/document-public-delete'
export { FDocumentPermission, FDocumentObjectPermission, bindDocumentPermissionMembers } from './api/document-permission'
export type { DocumentUnitPermissionAction, DocumentPermissionCollaborator, DocumentObjectPermissionPolicy, DocumentObjectPermissionChange, DocumentObjectPermissionBatchResult } from './api/document-permission'
export { getDocumentEntityPermissionObjectId, getDocumentParagraphPermissionObjectId, getDocumentSectionPermissionObjectId } from './api/document-permission-objects'
export { FDocumentSection, DocsSectionUnsupportedDocumentFlavorError } from './api/document-section-facade'
export type { DocumentSectionColumn, DocumentSectionColumnOptions, FDocumentSectionPageSetup, DocumentInsertSectionBreakOptions } from './api/document-section-facade'
export type { DocumentHeaderFooterOptions } from './api/document-document-properties'
export { prepareOfficeUnitComparison } from './features/history/unit-comparison'
export { OfficeStudio, type OfficeStudioOptions, type ResolveDocumentFormRoles, type OfficeCommandHandler, type WorkbookCommitOptions, type LinkedWorkbookCandidate,
  type PreparedWorkbookCandidate, type WorkbookCandidatePreparationOptions } from './api/office-studio'
export { FFormula, FormulaExecutedStateType, type FormulaCalculationProcessingInfo } from './api/formula-facade.ts'
export { CalculationMode, FormulaDependencyTreeType, sequenceNodeType } from './api/formula-public-contract.ts'
export { normalizeWorkbookCalculationSettings, DEFAULT_WORKBOOK_CALCULATION_SETTINGS, MAX_ITERATION_COUNT,
  type IWorkbookCalculationSettings } from './domain/workbook-calculation.ts'
export type { FormulaPublicScalar, IFormulaStringMap, IFormulaExecuteResultMap, IFormulaExecuteResultItem, FormulaUnitRange,
  IFormulaDependencyTreeJsonBase, IFormulaDependencyTreeJson, IFormulaDependencyTreeFullJson, IFormulaDependentsAndInRangeResults,
  IExprTreeNode, ISequenceNode, SequenceNodeType } from './api/formula-public-contract.ts'
export type { IRegisterFunction, IRegisterAsyncFunction, FormulaCustomFunctionDescription, FormulaCustomFunctionInfo,
  FormulaCustomFunctionRegistrationOptions, FormulaFunctionPrimitive, FormulaFunctionResultValueType, FormulaFunctionValueType,
  FormulaCustomLambdaValue, FormulaCustomValueObject, FormulaCustomAsyncObject } from './features/formula/formula-custom-functions.ts'
export type { FormulaRecalculationPort, WaitForWorkbookFormulaOptions } from './features/formula/workbook-formula-coordinator.ts'
export { OfficeServerPlugin, type OfficeServerPluginOptions, type OfficeServerConnectOptions } from './features/collaboration/office-server-plugin'
export type { OfficeEmbeddedView } from './features/collaboration/office-server-plugin'
export { FEmbed, type OfficeCreateEmbedParams, type OfficeEmbedTarget, type OfficeLoadEmbedOptions, type FUnitFacade } from './api/office-embeds'
export { FEmbedHostSurface, UniverInstanceType, EmbedError, EmbedErrorCode, type FUnitRef, type OfficeResourceRef,
  type OfficeEmbedSource, type OfficeEmbedSourceMeta, type OfficeEmbedDescriptor, type OfficeEmbedDescriptorSnapshot,
  type OfficeEmbedPlacement, type OfficeEmbedPlacementInput, type EmbedHostContext, type EmbedSheetDisplayTarget } from './domain/office-embed'
export { officeEmbedRuntimeFor, type OfficeLoadUnitOptions, type OfficeEmbedResourceRefEnsureUnitInput,
  type OfficeEmbedResourceRefUnitProvider, type OfficeEmbedResourceRefProviderMatch,
  type OfficeEmbedResourceRefUnitProviderRegistration, type OfficeReferencedUnitLoadResult } from './features/embedding/office-embed-runtime'
export { OFFICE_EMBED_COMMANDS } from './features/embedding/office-embed-commands'
export type { OfficeStudioContextOptions } from './api/office-studio-context'
export { openLocalOfficeEmbedding } from './features/embedding/office-embed-view'
export { captureOfficeEmbedSnapshot } from './features/embedding/office-embed-runtime'
export type { OfficeEmbeddedAnchor, OfficeEmbeddedSheetTarget, OfficeServerEmbedding } from './features/collaboration/office-server-embedding'
export { OfficeServerClient, type OfficeServerClientOptions } from './features/collaboration/office-server-client'
export { OfficeChatSession, type OfficeChatState } from './features/collaboration/office-chat-session.ts'
export { OFFICE_CHAT_COMMANDS } from './api/office-chat-commands.ts'
export { OFFICE_EXTERNAL_ACCESS_COMMANDS, type OfficeExternalAccessCommandInput } from './api/office-external-access-commands'
export { createExternalAccessRequest, OFFICE_EXTERNAL_ACTIONS, type OfficeExternalAccess, type OfficeExternalAction,
  type OfficeExternalAccessCreate, type OfficeExternalAccessUpdate, type OfficeDirectoryQuery, type OfficeDirectoryMember,
  type OfficeDirectoryPage, type OfficeServerIdentity } from './features/collaboration/office-external-access'
export { OfficeMembersSession, type OfficeMembersState } from './features/collaboration/office-members-session'
export type { OfficeChatMessage, OfficeChatPage, OfficeChatWrite } from './features/collaboration/office-chat-protocol.ts'
export type { SyncLinkedParticipant, SyncLinkedRequest, SyncLinkedChangeset } from './features/collaboration/sync-linked-protocol'
export { OfficeHistorySession, type OfficeHistoryRequest, type OfficeHistoryPreview, type OfficeHistoryProgress,
  type OfficeHistorySessionOptions } from './features/history/office-history-session'
export { prepareOfficeHistoryQuery, type OfficeHistoryQuery, type OfficeHistoryQueryItem } from './features/history/office-history-query'
export type { OfficeHistoryChange, OfficeHistoryDifference, OfficeHistoryLocation } from './features/history/office-history-diff'
export type { OfficeHistoryCommandInput } from './api/office-history-commands.ts'
export { CHANGE_DOCUMENT_PASTE_MODE, type DocumentClipboardCommand } from './api/document-paste-command'
export { IndexedDbSyncJournal, type SyncJournal, type SyncJournalRecord, type SyncPendingChange, type SyncRecovery } from './features/collaboration/sync-journal'
export { SyncUnitSession, type SyncConnectionState, type SyncConnectionStatus } from './features/collaboration/sync-unit-session'
export { OfficeServerError, OFFICE_SERVER_PROTOCOL, OFFICE_SERVER_ACTIONS } from './features/collaboration/office-server-protocol'
export type { SyncValue, SyncRecord, SyncMutation, SyncPath, SyncRequest, SyncSnapshot, SyncChangeset, SyncVersion,
  OfficeServerPolicy, OfficeServerGrant, OfficeServerAction, OfficeServerComment, OfficeServerCommentWrite, OfficeServerCommentAnchor,
  OfficeServerJob, OfficeJobKind, OfficeJobStatus } from './features/collaboration/office-server-protocol'
export { default as OfficeServerPanel } from './features/collaboration/views/OfficeServerPanel.vue'
export { useOfficePresence, useOfficeServerViewBlocked } from './features/collaboration/office-server-store'
export type { OfficePresenceMember, OfficePresencePosition, OfficePresenceValue } from './features/collaboration/office-presence-value'
export type { DocumentOutputPermissions } from './api/office-studio'
export type { DocumentPrintEditor, DocumentPrintEditorHandle } from './api/document-print-editors'
export { documentListSelectionRanges, selectDocumentListMarker, type DocumentListMarkerSelection } from './features/document/commands/document-commands.ts'
export { DOCUMENT_LIST_SELECT_COMMAND, type DocumentListRangeRequest, type DocumentListStartCommand, type DocumentListMarkerCommand, type DocumentListMarkerMode, type DocumentListGlyphType } from './features/document/commands/document-list-marker.ts'
export { DOCUMENT_PRINT_COMMAND, normalizeDocumentPrintSettings } from './features/document/printing/document-print-task'
export type { DocumentPrintSettings, DocumentPrintOptions } from './features/document/printing/document-print-task'
export { createOfficeStudioAsync } from './api/office-studio-async'
export { prepareDocumentSnapshotInput, openDocumentSnapshotFile, documentSnapshotNeedsNativePreparation, DocumentSnapshotPreparationRequiredError,
  type DocumentSnapshotPreparationOptions, type PreparedDocumentSnapshot } from './features/document/services/document-snapshot-preparation'
export { DOCUMENT_ZOOM_COMMANDS, type DocumentZoomOperationParams, type DocumentZoomCommandParams } from './api/document-zoom-commands'
export { DOCUMENT_ZOOM_SHORTCUTS, DOCUMENT_DEFAULT_ZOOM_RATIO } from './features/document/services/document-zoom'
export { DOCUMENT_PAGE_SETUP_COMMAND, type DocumentPageSetupCommandParams } from './api/document-page-setup-commands'
export { DOCUMENT_TOC_INSERT_COMMAND, type DocumentTocInsertCommandParams } from './api/document-toc-commands'
export { DOCUMENT_TOC_UPDATE_COMMAND, DOCUMENT_TOC_DELETE_COMMAND, type DocumentTocUpdateCommandParams, type DocumentTocDeleteCommandParams } from './api/document-toc-action-commands'
export { DOCUMENT_TOC_DIALOG_OPERATION, type DocumentTocDialogEditor, type DocumentTocDialogEditorHandle } from './api/document-toc-dialog-editors'
export { SET_DOCUMENT_HEADING_COLLAPSED_COMMAND, type DocumentHeadingCollapsedCommandParams } from './api/document-heading-commands'
export type { DocumentTocInsertionRequest } from './features/document/toc/document-toc-command'
export type { DocumentTocSources } from './features/document/toc/document-toc-sources'
export { normalizeDocumentTocStyleSource, documentTocStyleSource, documentNativeTocHyperlinkFont,
  type DocumentTocFont, type DocumentTocStyleSource } from './features/document/toc/document-toc-native-font'
export { bindDocumentTocLayout, type DocumentTocLayoutProvider, type DocumentTocLayoutSnapshot, type DocumentTocLayoutHandle } from './api/document-toc-layout'
export { waitForDocumentTocPagination, type DocumentTocPaginationResult } from './api/document-toc-pagination'
export type { DocumentTocLayoutPublication } from './features/document/toc/document-toc-pagination'
export { SHEET_TABLE_COMMANDS, type OpenSheetTableSelectorInput, type AddSheetTableCommandInput,
  type SheetTableSelectorRequest } from './features/sheet-tables/sheet-table-create.ts'
export { CHART_OBJECT_COMMANDS, CHART_OBJECT_MENU, PASTE_COPIED_CHART_COMMAND,
  type ChartObjectTarget, type ChartObjectPasteInput } from './features/charts/chart-object-commands.ts'
export { captureChartObjectClipboard, chartObjectPasteDefinition, assertChartObjectClipboardSource,
  type ChartObjectClipboard, type ChartObjectPasteContext } from './features/charts/chart-object-clipboard.ts'
export { planChartSourceImport, planChartSourceImportAsync, applyChartSourceImport, assertChartSourceImportSource,
  CHART_SOURCE_IMPORT_MAX_BYTES, CHART_SOURCE_IMPORT_MAX_CELLS,
  type ChartSourceImportPlan, type ChartSourceImportOptions } from './features/charts/chart-source-import.ts'
export type { WorkbookInput } from './api/model-utils.ts'
export { FOverGridImage, FOverGridImageBuilder, type PreparedSheetImage, type SheetImageAsyncOptions } from './api/sheet-images.ts'
export { FLIP_SHEET_DRAWINGS, RESET_SHEET_IMAGE_SIZE, SET_SHEET_DRAWING_PLACEMENT, type SheetDrawingPlacementInput, type FlipSheetDrawingInput, type SheetImageDrawingTarget } from './api/sheet-image-commands.ts'
export { SHEET_IMAGE_PREVIEW_OPACITY, type SheetImageOpacityPreview } from './features/sheet-images/sheet-image-opacity-preview.ts'
export type { SheetImagePlacementUpdate } from './features/sheet-images/sheet-image-anchor-selection.ts'
export { SHEET_IMAGE_COMMANDS, type SheetImageCommandInput, type SheetImageCommandId } from './features/sheet-images/sheet-image-commands.ts'
export { SHEET_DRAWING_PLUGIN, SheetImageSourceTypes, workbookWithPublicSheetImages, sheetCellImageToPublicBody,
  type SheetImageSourceType, type UniverSheetImageDrawing, type UniverSheetImageBody, type UniverWorksheetBackgroundImage,
  type UniverSheetCellData, type UniverWorksheetData, type UniverWorkbookData } from './features/sheet-images/sheet-image-public.ts'
export { prepareWorkbookSheetImageInput, type SheetImageInputPreparationOptions } from './features/sheet-images/sheet-image-input-preparation.ts'
export { prepareSheetImageFiles, prepareSheetImageUrl, prepareSheetImageResources } from './features/sheet-images/sheet-image-io.ts'
export { prepareSheetClipboardHtmlImages, type SheetClipboardImagePreparationOptions } from './features/sheet-images/sheet-image-html-preparation.ts'
export { SHEET_IMAGE_OBJECT_COMMANDS, sheetImageObjectClipboardFromHtml, type SheetImageObjectClipboard } from './features/sheet-images/sheet-image-object-clipboard.ts'
export { SHEET_DRAWING_ALIGN_TYPES } from './domain/sheet-drawings.ts'
export type { SheetDrawingAlignType, SheetDrawingMoveDirection, SheetDrawingLeafKind, SheetDrawingKind, SheetDrawingLeafRef, SheetDrawingGroupRef, SheetDrawingRef,
  SheetDrawingMatrix, SheetDrawingAffineGeometry, SheetDrawingGroup, SheetDrawingState, SheetDrawingShapeDTO } from './domain/sheet-drawings.ts'
export type { SheetShapeData, SheetShapePlacement, SheetShapePresetGeometry, SheetShapeGeometryPath, SheetShapeGuide, SheetShapeAdjustHandle,
  SheetShapeMarker, SheetShapeFill, SheetShapeGradientStop, SheetShapeStroke, SheetShapeArrow, SheetShapeEffects, SheetShapeShadow,
  SheetShapeText, SheetShapeTextRun, SheetShapeEndpoint, SheetShapeConnector, SheetShapeFormulaBinding,
  SheetSmartArtData, SheetSmartArtNode, SheetSmartArtInstruction, SheetSmartArtPresentationShape } from './domain/sheet-shapes.ts'
export { FShape, FSheetShape, FConnectorShape, FShapeText, FShapeRichTextValue } from './api/sheet-shapes.ts'
export type { SheetShapePublicCreateInput, SheetShapePublicUpdateInput, SheetShapeTransform, SheetShapeSvgOptions } from './api/sheet-shapes.ts'
export type { DocumentDrawingShapeDTO, DocumentDrawingState, DocumentDrawingGroup, DocumentDrawingRef, DocumentDrawingLeafRef,
  DocumentDrawingHost, DocumentDrawingPosition, DocumentDrawingDistances, DocumentDrawingWrappingStyle, DocumentDrawingWrapSide,
  DocumentShapeAnchor, DocumentShapePlacement, DocumentShapeAtom, DocumentShapeParagraphAnchorInput, DocumentShapeCreateInput } from './domain/document-shapes.ts'
export { DRAWING_AFFINE_IDENTITY, normalizeDrawingAffineMatrix, normalizeDrawingAffineGeometry, multiplyDrawingAffine,
  invertDrawingAffine, drawingAffinePoint, drawingAffineBounds, drawingAffineFrame, drawingAffineWithFrame, drawingAffineFromFrame } from './domain/drawing-affine.ts'
export type { DrawingAffineMatrix, DrawingAffineGeometry, DrawingAffineBounds } from './domain/drawing-affine.ts'
export { chartDrawingWorldPoint, chartDrawingViewportPoint, chartDrawingViewportBounds, chartDrawingLocalPoint, chartDrawingLocalDelta,
  chartDrawingOutlineCommands, chartDrawingKeyboardTranslation } from './features/charts/chart-drawing-affine.ts'
export type { ChartDrawingProjection, ChartDrawingViewport } from './features/charts/chart-drawing-affine.ts'
export { SHEET_DRAWING_GROUP_COMMAND_IDS, DRAWING_GROUP_MENU, DRAWING_ARRANGE_MENU, DRAWING_ALIGN_MENU, drawingPaintOrder, drawingHitOrder,
  planDrawingAlign, planDrawingMove, sheetDrawingMoveDirectionForKey, planDrawingGroup, planDrawingUngroup, planDrawingArrange, planDrawingGroupTransform, planDrawingSelectionTransform, applyDrawingTransaction } from './features/drawing-groups/index.ts'
export type { SheetDrawingAlignRequest, SheetDrawingMoveRequest } from './features/drawing-groups/index.ts'
export type { SheetDrawingArrangeType, SheetDrawingScene, SheetDrawingObject, SheetDrawingTransaction, SheetDrawingPlanResult } from './features/drawing-groups/index.ts'
export type { SheetDrawingCommandId, SheetDrawingCommandInput, SheetDrawingCommandParams, SheetDrawingPublicRef, SheetDrawingPublicGroupUpdate } from './api/sheet-drawing-commands.ts'
export type { SlicerCommandContext } from './api/slicer-command-context.ts'
export { SheetDrawingAnchorTypes } from './domain/sheet-images.ts'
export type { SheetImageResource, SheetCellImage, SheetFloatingImage, SheetBackgroundImage, SheetDrawingAnchorType,
  SheetImageAnchor, SheetImageCellMarker, SheetImageBounds, SheetImagePlacement, SheetImagePlacementInput, SheetImageSourceRect } from './domain/sheet-images.ts'
export type { SheetFloatingImagePatch } from './features/sheet-images/sheet-image-placement.ts'
export { SHEET_IMAGE_CROP_TYPES, SHEET_IMAGE_CROP_PRESETS, type SheetImageCropType } from './features/sheet-images/sheet-image-crop.ts'
export { SHEET_IMAGE_CROP_OPERATIONS, type SheetImageCropOperation, type SheetImageCropResult } from './features/sheet-images/sheet-image-crop-session.ts'
export { SHEET_IMAGE_ALIGN_TYPES, SHEET_IMAGE_ALIGN_OPERATIONS, SHEET_IMAGE_ALIGN_PRESETS,
  sheetImageSelectionBounds, transformSheetImageSelection, alignSheetImageSelection,
  type SheetImageAlignType } from './features/sheet-images/sheet-image-selection.ts'
export type { SaveCellImagesOptions, SheetImageSaveConfig } from './features/sheet-images/sheet-image-save.ts'
export { SHEET_DEFAULT_STYLE_COMMANDS, type SheetDefaultStyleCommandInput } from './api/sheet-default-style-commands.ts'
export { composeSheetCellStyles, resolveSheetCellStyle, resolveSheetStyleSource, sheetInheritedCellStyle,
  normalizeSheetStyleInput, sheetCellDirectStyle, type SheetStyleInput, type SheetStyleContext } from './features/sheet-workbench/sheet-style-inheritance.ts'
export type { SheetCellStylePatch, SheetCellStyleProperty, SheetStyleSource } from './domain/model.ts'
export { sheetStyleToPublicData, sheetStyleDataWithPublicFields,
  type SheetPublicStyleData, type SheetApiStyleData } from './features/sheet-workbench/sheet-public-style.ts'
export { normalizeSheetPublicAxisData, applySheetPublicAxisInput,
  type SheetPublicAxisData } from './features/sheet-workbench/sheet-public-axis.ts'
export { SHEET_RANGE_THEME_COMMANDS, type SheetRangeThemeCommandInput } from './api/sheet-range-theme-commands.ts'
export { OPEN_SHEET_RANGE_THEME_OPERATION, planSheetRangeThemeCommand, sheetRangeThemeCommandInput, type SheetRangeThemeCommandPlan } from './features/sheet-workbench/sheet-range-theme-command.ts'
export { RangeThemeStyle, normalizeSheetRangeThemeStyle, sheetRangeThemeToJson, type SheetRangeThemeStyleJson } from './features/sheet-workbench/sheet-range-theme-style.ts'
export { SHEET_BUILTIN_RANGE_THEME_NAMES } from './features/sheet-workbench/sheet-range-theme-presets.ts'
export { resolveSheetRangeThemeStyle, sheetRangeThemeHiddenRowSpans, type SheetRangeThemeRegionSnapshot } from './features/sheet-workbench/sheet-range-theme-resolver.ts'
export { planSheetRangeThemeCellShift, planSheetRangeThemeAxisEdit, planSheetRangeThemeCut, sheetRangeThemeChangedRanges,
  assertSheetRangeThemeStyleRange, type SheetRangeThemeCellShift } from './features/sheet-workbench/sheet-range-theme-structure.ts'
export { SHEET_RANGE_THEME_SECTIONS, type SheetRangeThemeSection, type SheetRangeThemeStyle, type SheetRangeThemeRule } from './domain/model.ts'
export { captureSheetStyleRegion, sheetStyleRegionCellStyle, type SheetStyleRegionSnapshot } from './features/sheet-workbench/sheet-style-region.ts'
export { COPY_WORKSHEET_COMMAND, planWorksheetCopy, createWorksheetCopyName, remapWorksheetCopyFormula,
  type CopyWorksheetCommandInput, type WorksheetCopyPlan } from './features/sheet-workbench/sheet-worksheet-copy.ts'
export { WORKSHEET_LIFECYCLE_COMMANDS, planWorksheetLifecycle, worksheetHiddenState,
  type WorksheetHiddenState, type WorksheetLifecycleCommandId, type WorksheetLifecycleCommandInput,
  type WorksheetLifecyclePlan } from './features/sheet-workbench/sheet-worksheet-lifecycle.ts'
export { SHEET_PERMISSION_OPEN_PANEL, SHEET_TAB_UI_COMMANDS, bindSheetTabUiHost, isSheetTabUiCommand } from './api/sheet-tab-ui-commands.ts'
export type { SheetPermissionPanelInput, SheetPermissionPanelRequest, SheetPermissionRuleRef, SheetTabUiCommandId, SheetTabUiInput, SheetTabUiRequest, SheetTabUiHostOptions } from './api/sheet-tab-ui-commands.ts'
export { SHEET_PIVOT_CHART_UI_COMMANDS, bindSheetPivotChartUiHost, isSheetPivotChartUiCommand,
  sheetPivotChartUiInput } from './api/sheet-pivot-chart-ui-commands.ts'
export type { SheetPivotChartUiCommandId, SheetPivotChartUiInput, SheetPivotChartUiRequest,
  SheetPivotChartUiHostOptions, SheetPivotChartUiResult } from './api/sheet-pivot-chart-ui-commands.ts'
export { SHEET_PIVOT_TABLE_UI_COMMANDS, bindSheetPivotTableUiHost, isSheetPivotTableUiCommand,
  sheetPivotTableUiInput } from './api/sheet-pivot-table-ui-commands.ts'
export type { SheetPivotTableUiCommandId, SheetPivotTableUiInput, SheetPivotTableUiRequest, SheetPivotTableFilterUiRequest,
  SheetPivotTableUiHostOptions } from './api/sheet-pivot-table-ui-commands.ts'
export type { DocumentScrollbarConfig, DocumentScrollbarAxis, DocumentScrollbarMetrics, DocumentScrollbarTrack,
  DocumentScrollbarGeometry, DocumentScrollbarTheme, DocumentScrollbarHit } from './features/document/controllers/document-scrollbar'
export type { DocumentPageLayoutType } from './features/document/layout/document-layout-types'
export { projectDocumentPagePresentation, type DocumentPagePresentationConfig } from './features/document/layout/document-page-presentation'
export { documentPageFlowAxis, documentPageStartAt, documentVisiblePageIndices } from './features/document/layout/document-viewport'
export { DEFAULT_DOCUMENT_FIT_TO_WIDTH_OPTIONS, normalizeDocumentFitToWidthOptions, resolveDocumentFitPaddingX,
  calcDocumentFitToWidthScale, resolveDocumentFitBaseWidth, resolveDocumentViewScale, resolveDocumentFitContainer,
  documentFitHorizontalScrollbarEnabled, documentViewZoomScale, documentHorizontalSceneOrigin,
  documentHorizontalSceneExtent } from './features/document/layout/document-view-scale'
export type { DocumentFitMode, DocumentFitTarget, DocumentFitAlign, DocumentFitPaddingX, DocumentFitToWidthOptions,
  DocumentHorizontalView } from './features/document/layout/document-view-scale'
export { SET_DOCUMENT_CUSTOM_XML_PARTS_COMMAND, type DocumentCustomXmlPartsWriteOptions,
  type DocumentCustomXmlPartsCommandInput } from './api/document-custom-xml-commands'
export { DOCUMENT_NOTE_COMMANDS, DocumentNoteCommandRejectedError, type DocumentNoteCommandResult,
  type DocumentNoteCommandContext, type DocumentNoteCommandParams } from './api/document-note-commands'
export type { DocumentNoteMutationRequest, DocumentNoteInsertOptions, DocumentNoteKind, DocumentNotePatch } from './features/document/notes/document-note-types'
export { decodeDocumentBody, encodeDocumentBody } from './api/document-body-codec'
export { FDocumentLatex } from './api/document-latex'
export { FDocumentImage } from './api/document-images'
export type { DocumentDrawingChartDTO } from './domain/document-charts.ts'
export { DocumentChartBuilder, FDocumentChart } from './api/document-charts.ts'
export type { DocumentChartLinkReader } from './features/document/charts/document-chart-workbook-refresh.ts'
export type { DocumentChartInfo, DocumentChartInsertAnchor, DocumentChartLayoutSpec } from './api/document-charts.ts'
export { FDocumentShape, FDocumentConnectorShape } from './api/document-shapes'
export type { DocumentShapePublicCreateInput } from './api/document-shapes'
export { DOCUMENT_SHAPE_UI_COMMANDS } from './api/document-shape-editors'
export type { DocumentShapeUiRequest } from './api/document-shape-editors'
export { DOCUMENT_CONTENT_CONTROL_UI_COMMANDS, bindDocumentContentControlEditor, isDocumentContentControlUiCommand,
  documentContentControlUiRelatedCommand } from './api/document-content-control-ribbon-commands.ts'
export type { DocumentContentControlUiRequest, DocumentContentControlUiCommandId } from './api/document-content-control-ribbon-commands.ts'
export { DOCUMENT_TABLE_UI_COMMANDS, DOCUMENT_TABLE_VIEWPORT_COMMANDS, getDocumentTableHorizontalViewport, bindDocumentTableEditor, isDocumentTableUiCommand } from './api/document-table-ui-commands.ts'
export type { DocumentTableUiRequest, DocumentTableUiCommandId, DocumentTableUiInput,
  DocumentTableUiPropertiesKind, DocumentTableViewportCommandId, DocumentTableHorizontalViewport } from './api/document-table-ui-commands.ts'
export { DOCUMENT_INSERT_HEADER_FOOTER_FIELD, type DocumentHeaderFooterFieldInput } from './features/document/controllers/document-header-footer-field.ts'
export { getActiveDocumentListSelection, type DocumentListSelectionSnapshot, DOCUMENT_WORKBENCH_UI_COMMANDS, bindDocumentWorkbenchUiEditor, isDocumentWorkbenchUiCommand } from './api/document-workbench-ui-commands.ts'
export type { DocumentWorkbenchUiInput, DocumentWorkbenchUiRequest, DocumentWorkbenchUiEditor,
  DocumentWorkbenchUiCommandId } from './api/document-workbench-ui-commands.ts'
export { DOCUMENT_CHART_UI_COMMANDS, bindDocumentChartUiEditor, isDocumentChartUiCommand,
  documentChartUiInput } from './api/document-chart-ui-commands.ts'
export type { DocumentChartUiInput, DocumentChartUiRequest, DocumentChartUiEditor,
  DocumentChartUiCommandId, DocumentChartUiInsertRange, DocumentChartUiTarget } from './api/document-chart-ui-commands.ts'
export { SET_WORKSHEET_ACTIVATE_COMMAND, SHEET_ACTIVATION_COMMAND_IDS } from './api/sheet-activation-commands.ts'
export type { WorksheetActivateCommandInput } from './api/sheet-activation-commands.ts'
export type { DocumentImageInsertOptions, DocumentImageData, DocumentImageTextRange } from './api/document-images'
export { DOCUMENT_IMAGE_PUBLIC_COMMANDS } from './api/document-image-commands'
export type { DocumentImageCommandBase, DocumentImageOperationRequest, DocumentImagePublicInsertRequest, DocumentImageTransformItem,
  DocumentImagePublicTransformRequest, DocumentImagePublicWrappingRequest, DocumentImagePublicArrangeRequest, DocumentImagePublicRemoveRequest,
  DocumentImagePublicAlignRequest, DocumentImagePublicBatchTransformRequest } from './api/document-image-commands'
export { DOCUMENT_IMAGE_ALIGN_TYPES, documentImageBatchMembers, documentImageBatchBounds } from './features/document/images/document-image-batch'
export type { DocumentImageAlign, DocumentImageBatchTransform, DocumentImageBatchMember, DocumentImageBatchUpdate } from './features/document/images/document-image-batch'
export type { DocumentImageGeometryReadOptions, DocumentImageLayoutRead } from './api/document-image-layout'
export type { DocumentImageEditor, DocumentImageEditorHandle, DocumentImageEditorTarget } from './api/document-image-editors'
export { DOCUMENT_HEADER_FOOTER_COMMANDS, DOCUMENT_HEADER_FOOTER_LOCAL_COMMANDS } from './features/document/controllers/document-header-footer-editor'
export type { DocumentHeaderFooterEditArea, DocumentHeaderFooterRequestContext, DocumentOpenHeaderFooterRequest,
  DocumentCloseHeaderFooterRequest, DocumentHeaderFooterRibbonRequest, DocumentHeaderFooterRequest } from './features/document/controllers/document-header-footer-editor'
export type { DocumentHeaderFooterEditor, DocumentHeaderFooterEditorHandle, DocumentHeaderFooterEditorTarget } from './api/document-header-footer-editors'
export { bindWorkbookCommandGuard } from './api/workbook-command-guards'
export type { DocumentImagePosition, DocumentImageWrappingStyle, DocumentImagePatch, DocumentImageArrange, DocumentImageSourceRect } from './features/document/images/document-image-model'
export { DOCUMENT_LATEX_PUBLIC_COMMANDS } from './api/document-latex-commands'
export { DOCUMENT_LATEX_TEMPLATE_CATEGORIES, DOCUMENT_LATEX_CATEGORY_LABELS, DOCUMENT_LATEX_TEMPLATES,
  DOCUMENT_LATEX_TEMPLATE_OPERATION, DOCUMENT_LATEX_TEMPLATE_LOCAL_OPERATION, getDocumentLatexTemplate,
  getDocumentLatexTemplates, isDocumentLatexTemplateCategory, insertDocumentLatexTemplate } from './features/document/latex/latex-templates'
export type { DocumentLatexTemplateCategory, DocumentLatexTemplate, DocumentLatexTemplateInsertion } from './features/document/latex/latex-templates'
export type { DocumentLatexTemplateEditorHandle } from './api/document-latex-template-editors'
export { DOCUMENT_LATEX_POPUP_OPERATIONS } from './features/document/controllers/document-latex-popup'
export type { DocumentLatexPopupOperationRequest, DocumentLatexPopupTarget, DocumentLatexPopupTextRange } from './features/document/controllers/document-latex-popup'
export type { DocumentLatexPopupEditor, DocumentLatexPopupEditorHandle } from './api/document-latex-popup-editors'
export type { DocumentLatexTemplateOperationRequest, DocumentLatexPublicInsertRequest, DocumentLatexPublicUpdateRequest,
  DocumentLatexPublicRemoveRequest, DocumentLatexPublicReplaceRequest } from './api/document-latex-commands'
export type { DocumentLatexFormulaConfig, DocumentLatexCreateOptions, DocumentLatexInsertOptions, DocumentLatexUpdateOptions,
  DocumentLatexFindQuery, DocumentLatexRange, DocumentLatexInfo } from './api/document-latex'
export type { UniverDocumentBody, UniverDocumentBodyData, UniverDocumentBodyResources, DocumentBodyDecodeResult,
  DocumentBodyDecodeOptions, DocumentBodyEncodeOptions, DocumentBodyEncodeResult } from './api/document-body-codec'
export { documentToPublicSnapshot } from './api/document-output'
export { documentParagraphPagination, documentUsesTraditionalPagination, DOCUMENT_PARAGRAPH_PAGINATION_FIELDS,
  type DocumentParagraphPagination, type DocumentParagraphPaginationField } from './features/document/model/document-paragraph-pagination'
export type { UniverDocumentData, UniverDocumentNoteData, UniverDocumentNoteSource, OfficeDocumentSnapshotSource } from './api/document-snapshot-types'
export type { UniverDocumentTextStyle, UniverDocumentTextStyleRun, UniverDocumentTextRangeDescription,
  UniverDocumentColorStyle, UniverDocumentTextDecoration } from './api/document-text-style'
export type { UniverDocumentParagraphStyle, DocumentParagraphStyleCommandParams, UniverDocumentTabStop } from './api/document-paragraph-style'
export type { DocumentParagraphStylePatch } from './features/document/services/document-settings'
export type { DocumentNoteContentInput, PublicDocumentNoteInput, PublicDocumentNoteDecoration,
  PublicDocumentFootnoteSettings, PublicDocumentEndnoteSettings } from './api/document-note-body'
export { DocumentCustomXmlError, normalizeDocumentCustomXmlParts, canonicalDocumentCustomXmlPartName, isDocumentCustomXmlContentType,
  documentCustomXmlPartKey, documentCustomXmlRelationshipPart, documentCustomXmlRelationshipOwner,
  resolveDocumentCustomXmlTarget, documentCustomXmlUtf8Bytes, documentCustomXmlEncodedBytes, documentCustomXmlResourceByteLength,
  DOCUMENT_CUSTOM_XML_MAX_PART_BYTES, DOCUMENT_CUSTOM_XML_MAX_TOTAL_BYTES, DOCUMENT_CUSTOM_XML_MAX_PARTS,
  DOCUMENT_CUSTOM_XML_MAX_RELATED_PARTS, DOCUMENT_CUSTOM_XML_MAX_ELEMENTS, DOCUMENT_CUSTOM_XML_MAX_DEPTH,
  DOCUMENT_CUSTOM_XML_MAX_XPATH_LENGTH } from './domain/document-custom-xml'
export { CONTENT_HISTORY_COMMANDS, CONTENT_HISTORY_COMMAND_IDS, ContentHistoryCanceledError, contentHistoryCommandAction, resolveContentHistoryTarget,
  type ContentHistoryCommandInput, type ContentHistoryDirection, type ContentHistoryTarget } from './api/content-history-commands.ts'
export type { OfficePdfOptions, OfficePdfDrawingSelection } from './features/import-export/pdf/pdf-options'
export {
  FBlob,
  FChart,
  FSheetPivotChart,
  ChartConfigBuilder,
  PivotChartConfigBuilder,
  FDocument,
  FDocumentContentControl,
  FDocumentParagraph,
  FDocumentTextRange,
  FSheetSlicer,
  FSheetTimeline,
  FPivotTable,
  FRange,
  FSelection,
  FOffice,
  FWorkbook,
  FWorksheet,
  PositionTypeEnum,
  type CreateUnitOptions,
  type ChartInfo,
  type ChartPatch,
  type ChartComputationReadOptions,
  type DataValidationError,
  type DataValidationRule,
  type DataValidationRuleInput,
  type DocumentBodySegment,
  type DocumentBodySnapshot,
  type DocumentContentControlCreateInfo,
  type DocumentContentControlInfo,
  type DocumentContentControlPatch,
  type DocumentNoteInfo,
  type DocumentParagraphIdentity,
  type DocumentParagraphInfo,
  type DocumentParagraphQuery,
  type DocumentTextRange,
  type DocumentTextStyle,
  type DocumentTextStylePatch,
  type DocumentTextStyleRun,
  type FRangeCoordinates,
  type FSelectionCell,
  type PivotTableSourceInfo,
  type PivotTableAnchorInfo,
  type SlicerInfo,
} from './api/facade'
export { FSheetSlicerBuilder, FSheetTimelineBuilder } from './api/slicer-builders.ts'
export type { FLinkedSheetSlicerBuilder, FBoundSheetSlicerBuilder, FLinkedSheetTimelineBuilder, FBoundSheetTimelineBuilder } from './api/slicer-builders.ts'
export { FEventName, EventHub, type ApiEventMap, type ApiRange, type ApiSheetSelection, type EventDeliveryError, type Disposable } from './api/events'
export { SET_SHEET_SELECTIONS_OPERATION, SELECT_SHEET_RANGE_COMMAND, MOVE_SHEET_SELECTION_ENTER_TAB_COMMAND,
  type SheetSelectionOperationRequest, type SheetSelectionShortcutRequest } from './api/sheet-selection-commands.ts'
export { normalizeSheetSelection, reconcileSheetSelection, resolveVisibleSheetSelection, type SheetSelectionState, type SheetSelectionRange,
  type SheetSelectionCell, type SheetSelectionOptions, type SheetSelectionSheet } from './features/sheet-workbench/sheet-selection.ts'
export { nextSheetSelectionCell, planSheetSelectionShortcut, SheetSelectionDirections, type SheetSelectionDirection,
  type SheetSelectionNavigationResult, type SheetSelectionNavigationSheet, type SheetSelectionShortcutKey,
  type SheetSelectionShortcutPlan } from './features/sheet-workbench/sheet-selection-navigation.ts'
export { COMMIT_SHEET_CELL_INPUT_COMMAND, planSheetCellInput, sheetCellInputCommandInput, sheetCellInputConflictMessage,
  type SheetCellInputCommandInput, type SheetCellInputCommandResult, type SheetCellInputOptions,
  type SheetCellInputPlan, type SheetCellInputDefaults } from './features/sheet-workbench/sheet-cell-input-command.ts'
export { planSheetCellInputTransaction, resolveSheetCellInputNavigationSelection, type SheetCellInputTransactionPlan } from './features/sheet-workbench/sheet-cell-input-transaction.ts'
export { applySheetTableWriteExpansion, planSheetTableTabNavigation, type SheetTableWriteExpansionInput,
  type SheetTableWriteExpansionResult, type SheetTableTabSelection, type SheetTableTabNavigationPlan } from './features/sheet-tables/sheet-table-auto-expand.ts'
export { createSheetCellEditSession, getSheetCellEditConflict, resolveSheetDate1904,
  type SheetCellEditSession, type SheetCellEditContext, type SheetCellEditConflict } from './features/sheet-workbench/sheet-cell-edit-session.ts'
export { sheetCellContentKey, sheetCellInputText, createSheetCellEditorStart } from './features/sheet-workbench/sheet-cell-edit.ts'
export { editSheetCellRichText } from './features/sheet-workbench/sheet-cell-rich-text-edit.ts'
export { sheetCellRichTextFontValue, sheetCellRichTextRunView, sheetCellFontValues, setSheetCellRichTextFont, clearSheetCellRichTextFonts,
  type SheetRichTextFontField, type SheetRichTextFontValue } from './features/sheet-workbench/sheet-cell-rich-text-style.ts'
export { layoutSheetCellRichText, type SheetCellRichTextLayout, type SheetCellRichTextLayoutOptions,
  type SheetRichTextFragment, type SheetRichTextLine, type SheetRichTextColumn } from './features/sheet-workbench/sheet-cell-rich-text-layout.ts'
export { formatSheetCellRichTextRange, replaySheetCellInlineFormats, readSheetCellInlineFormats, SheetCellInlineFormatDraft,
  type SheetCellInlineFormatEdit, type SheetCellInlineFormatReplay } from './features/sheet-workbench/sheet-cell-inline-format.ts'
export { FORMAT_SHEET_CELL_INPUT_OPERATION, FORMAT_SHEET_CELL_RICH_TEXT_COMMAND, planSheetCellInlineFontFormat, planSheetCellInlineStyle,
  type SheetCellInlineStylePatch, type SheetCellInlineStyleCommandInput, type SheetCellInlineFontFormatInput,
  type SheetCellInlineFontFormatResult } from './features/sheet-workbench/sheet-cell-inline-format-command.ts'
export { SHEET_AUTO_FILL_COMMAND, SHEET_REFILL_COMMAND, SHEET_COPY_DOWN_COMMAND, SHEET_COPY_RIGHT_COMMAND,
  SHEET_AUTO_CLEAR_COMMAND, SHEET_FILL_COMMAND_IDS, SHEET_FILL_SYNC_CELL_BUDGET, createSheetAutoFillPlan,
  type SheetAutoFillResult, type SheetAutoFillPlan } from './features/sheet-workbench/sheet-auto-fill.ts'
export { parseSheetFillCommandInput, sheetFillApplyType, type SheetFillCommandInput } from './features/sheet-workbench/sheet-fill-command.ts'
export { resolveSheetFillTarget, sheetFillPointerTarget, sheetCopyFillRanges, type SheetFillTarget } from './features/sheet-workbench/sheet-fill-target.ts'
export type { SheetFillApplyType } from './features/sheet-workbench/sheet-fill.ts'
export type { SheetFillOptionsView } from './features/sheet-workbench/sheet-fill-store.ts'
export { SHEET_CLEAR_COMMANDS, SHEET_CLEAR_COMMAND_ALIASES, type SheetClearOptions, type SheetClearMode,
  type SheetClearCommandInput } from './features/sheet-workbench/sheet-clear-command.ts'
export { SHEET_MERGE_COMMANDS, SHEET_MERGE_COMMAND_ALIASES, type SheetMergeOptions, type SheetMergeMode,
  type SheetMergeCommandInput, type SheetMergeResult, type SheetMergeConfirmationRequest } from './features/sheet-workbench/sheet-merge-command.ts'
export { SHEET_FORMAT_PAINTER_COMMANDS, SHEET_FORMAT_PAINTER_ALIASES, SHEET_FORMAT_PAINTER_COMMAND_IDS,
  type SheetFormatPainterMode, type SheetFormatPainterState, type SheetFormatPainterCommandInput,
  type SheetFormatPainterConfirmationRequest } from './features/sheet-workbench/sheet-format-painter-session.ts'
export type { SheetFormatPainterSource, SheetFormatPainterCanvasState, SheetFormatPainterOptions,
  SheetFormatPainterPlan, SheetFormatPainterResult } from './features/sheet-workbench/sheet-format-painter.ts'
export type { SheetConditionalFormatPainterSource } from './features/sheet-workbench/sheet-format-painter-conditional.ts'
export { SheetBorderTypes, SheetBorderStyleTypes, type SheetBorderType, type SheetBorderStyleType,
  type SheetBorderPreset, type SheetBorderStyle, type SheetBorderLineStyle, type SheetBorderOptions } from './features/sheet-workbench/sheet-cell-border.ts'
export type { SheetBorderFormatState, SheetBorderFormatCommandInput } from './features/sheet-workbench/sheet-border-format-command.ts'
export { SHEET_AXIS_DIMENSION_COMMANDS, SHEET_AXIS_DIMENSION_COMMAND_IDS, type SheetAxisDimensionCommandInput, type SheetAxisDimensionAction,
  type SheetAxisDimensionOptions } from './features/sheet-workbench/sheet-axis-dimensions.ts'
export type { SheetAxisSpan, SheetAxisDimensions } from './domain/sheet-axis.ts'
export { sheetRowHeight, sheetColumnWidth, sheetRowIsAutoHeight, SparseAxisIndex } from './domain/sheet-axis.ts'
export { transformSheetAxisDimensions, transformSheetAxisSpans, type SheetAxisStructureEdit, type SheetAxisDimensionChanges } from './domain/sheet-axis-transform.ts'
export { SHEET_AXIS_STRUCTURE_COMMAND_IDS, type SheetAxisStructureCommandInput, type SheetAxisStructureAction,
  type SheetAxisStructurePlan } from './features/sheet-workbench/sheet-axis-structure-command.ts'
export { SHEET_CELL_SHIFT_COMMANDS, SHEET_CELL_SHIFT_CONFIRM_COMMANDS, SHEET_CELL_SHIFT_COMMAND_IDS, SheetCellShiftDimensions,
  planWorkbookCellShiftCommand, sheetCellShiftCommandInput, sheetCellShiftCommandRange, sheetCellShiftDirectionForCommand, sheetCellShiftEdit,
  type SheetCellShiftCommandInput, type SheetCellShiftConfirmationRequest, type SheetCellShiftDimension, type SheetCellShiftDirection,
  type SheetCellShiftPlan } from './features/sheet-workbench/sheet-cell-shift-command.ts'
export { assertSheetCellShiftEdit, sheetCellShiftAffectedRange, sheetCellShiftContainsBand, mapSheetCellShiftPosition,
  inverseSheetCellShiftPosition, transformSheetCellShiftRange, type SheetCellShiftEdit } from './domain/sheet-cell-shift.ts'
export { SHEET_AXIS_VISIBILITY_COMMANDS, SHEET_AXIS_VISIBILITY_COMMAND_IDS, SheetAxisVisibilityError, planSheetAxisVisibilityCommand,
  type SheetAxisVisibilityCommandInput, type SheetAxisVisibilityAction, type SheetAxisVisibilityPlan } from './features/sheet-workbench/sheet-axis-visibility.ts'
export { type SheetAxis, type SheetAxisEdit, type SheetAxisInterval, sheetAxisMaximum, mapSheetAxisIndex,
  transformSheetAxisInterval, transformSheetAxisRange, transformSheetAxisReferenceInterval } from './domain/sheet-axis-structure.ts'
export { mapFormulaReferenceAreas, translateFormulaReferenceAreas, transformFormulaReferenceAreasForAxisEdit, transformFormulaReferenceAreasForCellShift,
  readFormulaSheetQualifier, mapFormulaSheetQualifiers, type FormulaReferenceArea, type FormulaSheetQualifier } from './features/formula/formula-reference-areas.ts'
export { mapFormulaIdentifiers, visitFormulaIdentifiers, type FormulaIdentifier, type FormulaIdentifierReplacement } from './features/formula/formula-identifiers.ts'
export { readFormulaDefinedNames, indexFormulaDefinedNames, resolveFormulaDefinedName,
  type FormulaDefinedName, type FormulaDefinedNameKey } from './features/formula/formula-defined-names.ts'
export { evaluateFormula, evaluateFormulaReference, type FormulaEvaluationOptions, type FormulaResolvedReference,
  type FormulaErrorValue, type FormulaValue } from './features/formula/index.ts'
export { SET_SHEET_CONDITIONAL_FORMATS_COMMAND, type SetSheetConditionalFormatsInput,
  type SheetConditionalFormatSubmitResult } from './features/conditional-formatting/conditional-format-command.ts'
export { registerSheetValidationInputCommands } from './api/sheet-validation-input-commands.ts'
export { SHEET_TEXT_TO_COLUMNS_COMMAND, SHEET_TEXT_TO_COLUMNS_ASYNC_COMMAND, SheetTextToColumnsOverwriteError, registerSheetTextToColumnsCommands,
  bindSheetTextToColumnsRuntime, sheetTextToColumnsCommandInput } from './api/sheet-text-to-columns-commands.ts'
export type { SheetTextToColumnsCommandInput } from './api/sheet-text-to-columns-commands.ts'
export { SheetSplitDelimiterType } from './features/sheet-workbench/sheet-text-to-columns.ts'
export type { SheetTextToColumnsOptions } from './features/sheet-workbench/sheet-text-to-columns.ts'
export type { SheetTextToColumnsAsyncOptions } from './features/sheet-workbench/sheet-text-to-columns-async.ts'
export { OPEN_SHEET_TEXT_TO_COLUMNS_OPERATION, registerSheetTextToColumnsEditor } from './api/sheet-text-to-columns-editors.ts'
export type { SheetTextToColumnsEditor } from './api/sheet-text-to-columns-editors.ts'
export { SHEET_REMOVE_DUPLICATES_COMMAND, registerSheetRemoveDuplicatesCommands, bindSheetRemoveDuplicatesRuntime,
  sheetRemoveDuplicatesCommandInput } from './api/sheet-remove-duplicates-commands.ts'
export type { SheetRemoveDuplicatesCommandInput } from './api/sheet-remove-duplicates-commands.ts'
export { OPEN_SHEET_REMOVE_DUPLICATES_OPERATION, registerSheetRemoveDuplicatesEditor } from './api/sheet-remove-duplicates-editors.ts'
export type { SheetRemoveDuplicatesEditor } from './api/sheet-remove-duplicates-editors.ts'
export type { SheetRemoveDuplicatesOptions, SheetRemoveDuplicatesRuntime, SheetRemoveDuplicatesResult } from './features/sheet-workbench/sheet-remove-duplicates.ts'
export { resolveSheetValidationDropdownUi } from './features/sheet-validation/validation-dropdown-ui.ts'
export type { SheetValidationDropdownUiOptions, SheetValidationDropdownUiState } from './features/sheet-validation/validation-dropdown-ui.ts'
export { registerSheetDataValidationCommands } from './api/sheet-data-validation-commands.ts'
export { registerSheetValidationDropdownOperations, attachSheetValidationDropdownController, activeSheetValidationDropdown,
  type SheetValidationDropdownController } from './api/sheet-validation-dropdown-operations.ts'
export { COMMIT_SHEET_DATE_INPUT_COMMAND, sheetDateInputState, sheetDateInputMode, sheetDateInputFormat,
  resolveSheetDateInputChange, planSheetDateInput, sheetDateInputCommandInput,
  type SheetDateInputCommandInput, type SheetDateInputChange, type SheetDateInputState, type SheetDateInputMode } from './features/sheet-validation/validation-date-input.ts'
export { COMMIT_SHEET_VALIDATION_LIST_INPUT_COMMAND, planSheetValidationListInput, sheetValidationListInput,
  type SheetValidationListInput } from './features/sheet-validation/validation-list-input.ts'
export { COMMIT_SHEET_CHECKBOX_INPUT_COMMAND, planSheetCheckboxInput, sheetCheckboxInput,
  type SheetCheckboxInput } from './features/sheet-validation/validation-checkbox-input.ts'
export { resolveSheetValidationWidgetTarget, sheetValidationWidgetTargetInput,
  type SheetValidationWidgetTargetInput, type SheetValidationWidgetTarget } from './features/sheet-validation/validation-widget-input.ts'
export { SHEET_DATA_VALIDATION_COMMANDS, SHEET_DATA_VALIDATION_ASYNC_COMMANDS, planSheetDataValidationCommand, sheetDataValidationCommandInput,
  type SheetDataValidationCommandTarget, type SheetDataValidationCommandInput, type SheetDataValidationRulesPlan,
  type SheetSetDataValidationInput, type SheetRemoveDataValidationInput, type SheetClearDataValidationInput,
  type SheetClearDataValidationTypesInput, type SheetDataValidationSubmitResult } from './features/sheet-validation/validation-rule-command.ts'
export type { SheetDataValidationAsyncOptions, SheetCheckboxRuleCellProgress } from './features/sheet-validation/validation-checkbox-rule-cells-async.ts'
export { inspectSheetValidationSelection, matchingSheetValidationRules, sheetValidationSelectionDraft,
  type SheetValidationSelection } from './features/sheet-validation/validation-selection.ts'
export { SHEET_VALIDATION_DROPDOWN_OPERATIONS, type SheetValidationDropdownLocation, type SheetValidationDropdownRequest,
  type SheetValidationDropdownShowInput, type SheetValidationDropdownHideInput } from './features/sheet-validation/validation-dropdown.ts'
export type { SheetFontFormatAction, SheetFontFormatCommandInput, SheetFontFormatCommandParams,
  SheetFontPrimaryPosition, SheetFontRangeInput, SheetFontMark } from './features/sheet-workbench/sheet-font-format-command.ts'
export { type ApiCellData, type ApiCellValue } from './api/model-utils'
export type { DocumentEditorCommandRequest, DocumentEditorCommandResult } from './api/document-editor-commands.ts'
export type { DocumentFieldCacheAdapter, DocumentFieldCacheState, DocumentFieldCacheRefreshRequest,
  DocumentFieldCacheRefreshResult } from './features/document/services/document-field-open-refresh.ts'
export type { DocumentCommand } from './features/document/commands/document-commands.ts'
export type { DocumentFontSizeDirection } from './features/document/model/document-font-size.ts'
export type { DocumentParagraphSpacingPosition } from './features/document/model/document-paragraph-spacing.ts'
export { documentCompatibilityMode, documentNoTabHangIndent, normalizeDocumentCompatibility, type DocumentCompatibility } from './features/document/model/document-compatibility'
export type { DocumentStructureCommand, DocumentColumnGroupCreateOptions } from './features/document/commands/document-structure-commands.ts'
export { registerDocumentCodeFontFamilies, type DocumentCodeFontFamilyOption } from './features/document/code-blocks/document-code-fonts.ts'
export { DOCUMENT_STRUCTURED_CODE_LANGUAGES, type DocumentStructuredCodeLanguage } from './features/document/code-blocks/document-code-languages.ts'
export { FDocumentStructuredBlock, FDocumentQuote, FDocumentCallout, FDocumentCode,
  type DocumentStructuredKind, type DocumentStructuredFindQuery, type DocumentStructuredRange, type DocumentStructuredInsertOptions,
  type DocumentQuoteInsertOptions, type DocumentCalloutInsertOptions, type DocumentCodeInsertOptions,
  type DocumentQuoteStyle, type DocumentCalloutStyle, type DocumentCalloutBorderStyle, type DocumentCalloutBorderPatch } from './api/document-structured-blocks.ts'
export { normalizeDocumentColumnGroupBody, rebaseDocumentColumnOffset, type DocumentColumnBodyNormalization } from './features/document/model/document-column-normalization.ts'
export type { DocumentMoveBlockCommand } from './features/document/model/document-block-move.ts'
export { FDocumentColumnGroup, FDocumentColumn, DocsColumnPositions,
  type DocumentColumnFindQuery, type DocumentColumnInsertOptions, type DocumentColumnMenuInsertOptions, type DocumentColumnOffsetRange,
  type DocumentColumnGroupOffsetRange, type DocumentColumnContentRange } from './api/document-columns.ts'
export type { DocumentPoint, DocumentSelection, DocumentTableViewSelection, DocumentTable, DocumentTableRow, DocumentCell, DocumentTableContinuationContent,
  DocumentTableStyle, DocumentTablePositioning, DocumentTableCellStyle, DocumentTableBorder, DocumentTableBorders, DocumentTableCellMargin,
  DocumentTableColumnTypeConfig, RunPatch, DocumentRunClearField } from './features/document/model/document-model.ts'
export { FDocumentTable, FDocumentTableCell, DocsTableSelectionKinds, DocsTableRowInsertPositions, DocsTableColumnInsertPositions,
  DocsTableSortDirections, DocsTableColumnTypes, DocsTableRowHeightRules, DocsTableBorderPresets,
  type DocumentTableFindQuery, type DocumentTableInfo, type DocumentTableDescription, type DocumentTableMetadata,
  type DocumentTableCellContentRange, type DocumentTableCellOffsetRange, type DocumentTableOffsetRange } from './api/document-tables.ts'
export type { DocumentTableInsertOptions, DocumentTableBorderOptions, DocumentTableStylePatch, DocumentTableCommand,
  DocumentTableCommandTarget } from './features/document/commands/table-command-types.ts'
export type { DocumentTableRowPropertiesPatch } from './features/document/model/document-table-style.ts'
export type { DocumentTableCellRange, DocumentTableGridCell } from './features/document/model/document-table-grid.ts'
export { documentTableCellContentContainers, documentTableCellBlocks, documentTableContinuationEntries,
  assertDocumentTableContinuationRows } from './features/document/model/document-table-continuations.ts'
export type { DocumentStoryRange } from './features/document/model/document-story.ts'
export { DOCUMENT_NOTE_TABLE_COMMAND_IDS, isDocumentNoteTableCommand, type DocumentNoteTableCommand } from './features/document/commands/table-command-types.ts'
export { CLEAR_DOCUMENT_NOTE_FOCUS_OPERATION, EDIT_DOCUMENT_NOTE_IMAGE_COMMAND, type DocumentNoteTableCommandRequest, type DocumentNoteImageRequest, type DocumentNoteTableRequest, type DocumentNoteObjectRequest } from './api/document-note-object.ts'
export type { DocumentImageObjectCommand } from './features/document/commands/document-image-commands.ts'
export { SET_DOCUMENT_NOTE_TABLE_FOCUS_OPERATION, type DocumentNoteTableFocus, type DocumentNoteTableEditResult, SET_DOCUMENT_NOTE_OBJECT_FOCUS_OPERATION, type DocumentNoteObjectFocus, SET_DOCUMENT_INPUT_SELECTION_OPERATION, CLEAR_DOCUMENT_INPUT_MARKS_OPERATION, ADVANCE_DOCUMENT_INPUT_MARKS_OPERATION,
  type DocumentInputLocation, type DocumentInputSession, type DocumentStoryInputCommit } from './features/document/model/document-input-session.ts'
export type { DocumentInputSelectionRequest } from './api/document-input-commands.ts'
export { useDocumentInputStore } from './features/document/stores/document-input-store.ts'
export { useDocumentCharacterPreferencesStore, normalizeDocumentCharacterPreferences, DOCUMENT_CHARACTER_PREFERENCES_KEY,
  type DocumentCharacterPreferencesStore, type DocumentCharacterPreferencesSnapshot, type DocumentCharacterPreferenceStorage } from './features/document/stores/document-character-preferences-store'
export { prepareDocumentStoryClearFormatting, applyDocumentStoryClearFormatting,
  type DocumentStoryClearFormattingPlan } from './features/document/services/document-clear-formatting.ts'
export { splitSheetA1Reference, parseSheetA1Range, type SheetA1Reference, type SheetA1Range } from './features/sheet-workbench/sheet-a1-reference.ts'

export { default as DocumentWorkbench } from './components/DocumentWorkbench.vue'
export { default as DocumentTableOfContentsDialog } from './components/document/DocumentTableOfContentsDialog.vue'
export { default as ExcelWorkbench } from './components/ExcelWorkbench.vue'
export type { ExcelCell, ExcelSheet, ExcelWorkbook } from './components/ExcelWorkbench.vue'

export * from './domain/model'
export { registerSheetTableFilterCommands } from './api/sheet-table-filter-commands.ts'
export { SHEET_TABLE_FILTER_COMMANDS } from './features/sheet-tables/sheet-table-filter.ts'
export { TableColumnFilterTypeEnum, TableConditionTypeEnum, TableNumberCompareTypeEnum, TableStringCompareTypeEnum,
  TableDateCompareTypeEnum, normalizeSheetTablePublicColumn, sheetTableColumnToPublic, sheetTableInfo,
  isSheetTablePublicName, type SheetTablePublicColumn, type SheetTablePublicCondition, type SheetTablePublicFilter,
  type SheetTablePublicOptions, type SheetTableInfo, type SheetTableInfoWithUnitId } from './features/sheet-tables/sheet-table-public-api.ts'
export { normalizeSheetTableCreateOptions, applySheetTableCreationOptions, assertSheetTableCreateBudget, SHEET_TABLE_CREATE_MATERIALIZATION_BYTES, type SheetTableCreateOptions } from './features/sheet-tables/sheet-table-creation-options.ts'
export { workbookTableThemeExportContext, type WorkbookTableThemeExportContext } from './features/sheet-tables/sheet-table-export-context.ts'
export { registerSheetTableColumnCommands } from './api/sheet-table-column-commands.ts'
export { SHEET_TABLE_SELECTION_COLUMN_COMMANDS } from './features/sheet-tables/sheet-table-context-selection.ts'
export { SHEET_TABLE_COLUMN_COMMANDS, SheetTableColumnMergeConfirmationError } from './features/sheet-tables/sheet-table-columns.ts'
export type { SheetTableColumnCommandInput, SheetTableColumnPublication } from './features/sheet-tables/sheet-table-columns.ts'
export { registerSheetTableRowCommands } from './api/sheet-table-row-commands.ts'
export { registerSheetTableConfigCommands } from './api/sheet-table-config-commands.ts'
export { registerSheetTableThemeCommands } from './api/sheet-table-theme-commands.ts'
export { registerSheetTableConvertCommands } from './api/sheet-table-convert-commands.ts'
export { registerSheetTableDesignCommands } from './api/sheet-table-design-commands.ts'
export { SHEET_TABLE_DESIGN_COMMAND, SheetTableDesignError, sheetTableDesignInput, planSheetTableDesignCommand, sheetTableDesignPrimary,
  type SheetTableDesignInput, type SheetTableDesignPlan, type SheetTableDesignColumnInput, type SheetTableDesignChanges } from './features/sheet-tables/sheet-table-design.ts'
export { SHEET_TABLE_TOTALS_FUNCTIONS, fillSheetTableTotalsRow, sheetTableTotalsFormula, captureSheetTableTotalsRowSource,
  restoreSheetTableTotalsRowSource, updateHiddenSheetTableTotalsCell, type SheetTableTotalsFunction } from './features/sheet-tables/sheet-table-totals.ts'
export { normalizeSheetTableMeta } from './features/sheet-tables/sheet-table-meta.ts'
export { normalizeSheetTableTotalsRowSource, reconcileSheetTableTotalsRowSources, sheetTableTotalsSourceCells,
  captureSheetTableTotalsStyleDependencies, hydrateSheetTableTotalsStyleDependencies } from './features/sheet-tables/sheet-table-totals-source.ts'
export type { SheetTableTotalsRowSource, SheetTableTotalsCellSource } from './domain/model.ts'
export { SHEET_TABLE_CONVERT_COMMAND, SHEET_TABLE_CONVERT_DEFAULT_MATERIALIZATION_BYTES, SheetTableConvertError,
  sheetTableConvertInput, bindSheetTableConvertOptions, sheetTableConvertOptions, assertSheetTableConvertibleStyle,
  prepareSheetTableConvertStyles, type SheetTableConvertInput, type SheetTableConvertOptions, type SheetTableConvertProgress,
  type SheetTableConvertMetrics, type SheetTableConvertStylePlan } from './features/sheet-tables/sheet-table-convert.ts'
export { SHEET_TABLE_THEME_COMMANDS, SHEET_TABLE_CUSTOM_THEME_LIMIT, SHEET_TABLE_CUSTOM_THEME_PREFIX,
  SHEET_TABLE_THEME_COLOR_SECTIONS, sheetTableThemeInput, prepareSheetTableThemeChange, createSheetTableCustomTheme,
  setSheetTableThemeColor, sheetTableCustomThemeNames, type AddSheetTableThemeInput, type RemoveSheetTableThemeInput,
  type SheetTableThemeInput, type SheetTableThemePlan, type SheetTableThemeColorSection } from './features/sheet-tables/sheet-table-theme.ts'
export { convertFormulaTableReferencesToRanges, type FormulaTableToRangeContext } from './features/formula/formula-table-to-range.ts'
export { convertWorkbookTableReferencesToRanges } from './features/sheet-workbench/sheet-table-convert-resources.ts'
export { SHEET_TABLE_CONFIG_COMMAND, DELETE_SHEET_TABLE_COMMAND, OPEN_SHEET_TABLE_SETTINGS_OPERATION, sheetTableConfigInput, prepareSheetTableConfigMetadata } from './features/sheet-tables/sheet-table-config.ts'
export type { SheetTableConfigInput, SheetTablePublicColumnInput, SheetTableConfigPublication, SheetTableConfigRange } from './features/sheet-tables/sheet-table-config.ts'
export { SHEET_TABLE_BUILTIN_THEMES, SHEET_TABLE_BUILTIN_THEME_NAMES, resolveSheetTableStyle, sheetTableColumnOptionStyle } from './features/sheet-tables/sheet-table-style.ts'
export type { SheetTableStyleContext, SheetTableStyleSheet } from './features/sheet-tables/sheet-table-style.ts'
export { SHEET_TABLE_ROW_COMMANDS, SheetTableRowMergeConfirmationError } from './features/sheet-tables/sheet-table-rows.ts'
export type { SheetTableRowCommandInput, SheetTableAppendRowsInput } from './features/sheet-tables/sheet-table-rows.ts'
export { SHEET_TABLE_CALCULATED_COLUMN_COMMAND, normalizeSheetTableCalculatedFormula } from './features/sheet-tables/sheet-table-calculated-columns.ts'
export type { SheetTableCalculatedColumnInput } from './features/sheet-tables/sheet-table-calculated-columns.ts'
export { FSheetTable } from './api/facade'
export { cloneModel } from './domain/serialization'
export {
  getPivotSourceFields,
  getPivotShowDataAs,
  getPivotShowDataAsBaseItems,
  calculatePivotReport,
  PivotOutputConflictError,
  getPivotTableAtCell,
  pivotDrillDown,
  pivotFieldIds,
  pivotOutputValues,
  createPivotTable,
  refreshPivotTable,
  setPivotField,
  setPivotFieldSetting,
  setPivotShowDataAs,
  setPivotLabelFilter,
  setPivotOptions,
  setPivotSort,
  setPivotValueFilter,
  setPivotNumberGroup,
  setPivotDateGroupingMode,
  setPivotDateGroupType,
  setPivotExcelDateGroup,
  setPivotManualGroups,
} from './features/pivot/services/pivot-engine'
export { applyPivotChartEdit, createPivotChartReport, getPivotChartReport, getPivotChartConfiguredField, getPivotChartFieldItems, getPivotChartShowDataAsBaseItems, PivotChartEditError,
  type PivotChartFieldsConfig, type PivotChartFieldSetting, type PivotChartReportEdit } from './features/pivot/services/pivot-chart-engine.ts'
export { PIVOT_CHART_COMMANDS, type PivotChartCommandContext, type PivotChartConfigureInput, type PivotChartInfo,
  type PivotChartInsertInfo, type PivotChartInsertOptions, type LinkedPivotChartInfo, type PivotChartSourceSpec, type PivotChartTableReference } from './features/pivot/services/pivot-chart-api-types.ts'
export { PIVOT_SHOW_DATA_AS_RULES, getPivotShowDataAsRule, getPivotShowDataAsBaseFieldIds, type PivotShowDataAsRule } from './features/pivot/services/pivot-show-data-as.ts'
export { FGenericPivotTable, DefaultDataFieldManager, PivotSubtotalTypes, PivotFilterTypes, type GenericPivotSourceData, type GenericPivotDataManager,
  type GenericPivotCubeOptions, type GenericPivotDimensionInfo, type GenericPivotFilterOptions, type PivotSubtotalInput } from './features/pivot/services/generic-pivot-table.ts'
export { PivotNumericFilterOperators, type PivotNumericFilterOperator } from './features/pivot/services/pivot-filter-predicate.ts'
export { PivotTableFieldAreas, PivotTableLayouts, type PivotTableFieldAreaInput, type PivotTableLayoutInput, type PivotTableConfig, type PivotTableFieldsConfig,
  type PivotTableMatrix, type PivotTableMatrixCell, type PivotTableValueFilterRule } from './features/pivot/services/pivot-table-configuration.ts'
export { PIVOT_TABLE_COMMANDS } from './features/pivot/services/pivot-report-api-types.ts'
export { assertPivotReportReadPermission, assertPivotReportEditPermission } from './features/pivot/services/pivot-report-permissions.ts'
export { synchronizeLinkedPivotChartReports } from './features/pivot/services/pivot-chart-report-lifecycle.ts'
export { getPivotAxisState, getPivotCollapse, getPivotCollapseItems, setPivotCollapse, setPivotCollapseInfo, setPivotCategoryLevel, stepPivotCategoryLevel } from './features/pivot/services/pivot-engine.ts'
export { getPivotChartAxisState, getPivotChartCollapseItems } from './features/pivot/services/pivot-chart-engine.ts'
export { PIVOT_HIERARCHY_COMMANDS, type PivotChartHierarchyTarget, type PivotReportHierarchyTarget } from './features/pivot/services/pivot-hierarchy-api-types.ts'
export type { PivotAxisArea, PivotAxisFieldState, PivotAxisState } from './features/pivot/services/pivot-axis-state.ts'
export { normalizePivotChartControls, pivotChartControls } from './features/pivot/services/pivot-chart-controls.ts'
export { PIVOT_CHART_FIELD_COMMANDS } from './features/pivot/services/pivot-chart-field-command-types.ts'
export type { PivotChartFieldCommandTarget, PivotChartFieldCommandParams, PivotChartFieldCommandInput } from './features/pivot/services/pivot-chart-field-command-types.ts'
export type { PivotReportCommandContext, PivotReportCommandTarget } from './features/pivot/services/pivot-report-api-types.ts'
export { getPivotValuesPosition, setPivotValuesPosition, getPivotSourceAvailableRows } from './features/pivot/services/pivot-engine.ts'
export { getPivotValuesLayout, normalizePivotValuesPosition, normalizePivotValuePositionInput, PIVOT_VALUE_POSITIONS } from './features/pivot/services/pivot-values-position.ts'
export type { PivotValuesPositionState } from './features/pivot/services/pivot-values-position.ts'
export { normalizePivotDateFilterInput, normalizePivotLabelConditionInput } from './features/pivot/services/pivot-filter-api.ts'
export { PIVOT_REPORT_FILTER_COMMANDS } from './api/pivot-filter-commands.ts'
export type { PivotReportManualFilterInput, PivotReportDateFilterInput, PivotReportLabelConditionInput } from './api/pivot-filter-commands.ts'
export type { PivotDateFilterInput, PivotDateFilterApiInfo, PivotDateFilterCode, PivotLabelConditionInput,
  PivotLabelConditionApiInfo, PivotLabelConditionCode } from './features/pivot/services/pivot-filter-api.ts'
export { getPivotDateFilter, getPivotLabelConditionFilter, getPivotManualFilterItemState, getPivotFieldFilterCapabilities,
  getPivotGroupedFieldItems, getPivotSourceRecordSelection, setPivotDateFilter, setPivotLabelConditionFilter, setPivotSourceMemberFilter } from './features/pivot/services/pivot-engine.ts'
export type { PivotChartControls } from './domain/model.ts'
export type { PivotChartAxisMetadata } from './features/charts/chart-pivot-axis.ts'
export {
  clearSlicerFilter,
  createSlicer,
  getSlicer,
  getSlicerItems,
  readSlicerItemState,
  readSlicerRecordSelection,
  readSlicerSelection,
  removeSlicer,
  setSlicerItems,
  setSlicerItemStates,
  setSlicerRecordSelection,
  setSlicerTimelineRange,
  setSlicerConnections,
} from './features/slicer/slicer-engine'
export { getSlicerConnections, getSlicerConnectionCandidates, getSlicerCache, getSlicerSourceValues, getSlicerSourceRecords,
  getSlicerSourceRecordValues, getSlicerSourceCellRange, getSlicerTableNativeFilter, planSlicerConnections, SlicerConnectionError } from './features/slicer/slicer-connections.ts'
export { normalizeSlicerCacheOptions, normalizeSlicerCacheOptionsPatch, readSlicerCacheOptions, patchSlicerCacheOptions,
  effectiveSlicerCacheOptions, applySlicerCacheItemOptions, createSlicerMemberComparator } from './features/slicer/slicer-cache-options.ts'
export { normalizeSlicerSettingsPatch, readSlicerSettings } from './features/slicer/slicer-settings.ts'
export type { SheetSlicerSettings } from './features/slicer/slicer-settings.ts'
export { SLICER_PUBLIC_COMMANDS, normalizeSheetSlicerAnchor, normalizeSheetSlicerPlacement, normalizeSheetSlicerSource,
  normalizeSheetSlicerInfo, normalizeSheetTimelineInfo, resolveSheetSlicerSource, readSheetSlicerInfo, readSheetTimelineInfo,
  readSheetSlicerSource, readSheetSlicerDrawing, sheetSlicerCacheDefinition, sheetTimelineCacheDefinition } from './features/slicer/slicer-public-info.ts'
export type { ISheetSlicerInfo, ISheetTimelineInfo, ISheetSlicerDrawing, SheetSlicerAnchorSpec, SheetSlicerSourceSpec,
  SheetTimelineSourceSpec, SheetSlicerPlacement, SlicerCacheDefinition, ITimelineCacheDefinition, TimelinePresentationPatch } from './features/slicer/slicer-public-info.ts'
export { normalizeTimelineSettingsPatch, readTimelineSettings } from './features/slicer/timeline-settings.ts'
export type { SheetTimelineSettings, TimelineSettingsInputPatch } from './features/slicer/timeline-settings.ts'
export { TimelinePublicLevel, TimelineDateFilterOperator } from './domain/timeline-filters.ts'
export type { ITimelineRange, ITimelineDateCondition, TimelineDateFilterState } from './domain/timeline-filters.ts'
export { normalizeTimelineLevel, toTimelinePublicLevel, normalizeTimelineDateRange, effectiveTimelineDateRange,
  compileTimelineSerialRange, compileTimelineRange, normalizeTimelineDateCondition, compileTimelineSerialCondition,
  compileTimelineCondition, timelineConditionIntersectsPeriod, timelineDateConditionToPivot, timelineDateConditionFromPivot } from './features/slicer/timeline-date-filter.ts'
export { timelinePeriodRange, timelineFilterStateFromLegacy } from './features/slicer/timeline-periods.ts'
export { readTimelineFilterState, readTimelineDateRange, readTimelineDateCondition, setTimelineDateRange,
  setTimelineDateCondition, updateTimelineCacheState, applyTimelineReportFilter } from './features/slicer/timeline-filter.ts'
export { slicerMemberViewport } from './features/slicer/slicer-member-viewport.ts'
export { SlicerCanvasDataCache } from './features/slicer/slicer-canvas-data.ts'
export type { SlicerCanvasDataOwner, SlicerCanvasDataLoader, SlicerCanvasMemberWindow, SlicerCanvasDataState,
  SlicerCanvasDataOptions } from './features/slicer/slicer-canvas-data.ts'
export { timelineCanvasSelectionRange, timelineCanvasHandleRange } from './features/slicer/slicer-canvas-gesture.ts'
export { RecordValueType, FilterSelectionMode, getRecordValueKey, normalizeRecordValue, normalizeRecordSelection, compileRecordSelection } from './domain/record-value.ts'
export type { RecordValue, RecordSelection, PivotRecordValue } from './domain/record-value.ts'
export { SlicerMemberQueryService, SlicerMemberQueryError, normalizeSlicerMemberWindowRequest } from './features/slicer/slicer-member-query.ts'
export type { ISheetSlicerItemsRequest, ISlicerSourceMemberWindow, ISlicerDisplayMemberWindow, ISlicerSourceMetadata, SlicerDisplayMember,
  SlicerMemberQueryOptions, SlicerMemberQueryMetrics } from './features/slicer/slicer-member-query.ts'
export {
  clearFilter,
  expandVisibleSortOrder,
  getFilteredRows,
  getNumericSortColumns,
  getSortableRowOffsets,
  getSortedRowOrder,
  normalizeAutoFilterRange,
  refreshAutoFilter,
  setAutoFilter,
  setFilterCriteria,
  sortRange,
} from './features/sheet-sort-filter/sort-filter-engine'
export type {
  FormulaReferenceTranslator,
  NumericSortColumnData,
  SortRangeOptions,
} from './features/sheet-sort-filter/sort-filter-engine'
export { useEditorStore, type EditorSavepoint } from './stores/editorStore'
export { useWorkbookStore } from './stores/workbookStore'
export { useDocumentStore } from './stores/documentStore'
export { useHistoryStore, type HistoryEntry, type HistorySavepoint, type LinkedHistoryChange, type UnitHistory } from './stores/historyStore'
export { useParserStore } from './stores/parserStore'
export { default as WorkbenchRibbon } from './platform/ribbon/WorkbenchRibbon.vue'
export { createOfficeI18n, OfficeDirectionKey, OfficeLocaleKey, OfficeRegionKey, OfficeTranslatorKey, supportedOfficeLocales, createOfficeMessages, createOfficeTranslator, createRibbonTranslator, localizeRibbon } from './i18n/office-i18n.ts'
export type { OfficeLocale, OfficeTranslator } from './i18n/office-i18n.ts'
export type { OfficeDirection } from './i18n/regional-settings.ts'
export { getAntdvLocale } from './i18n/antdv-locales.ts'
export type { RibbonTab, RibbonGroup, RibbonItem, RibbonVariant } from './platform/ribbon/ribbon-schema'
export { RIBBON_VARIANTS, isRibbonVariant } from './platform/ribbon/ribbon-schema'
export { WORKBENCH_CHROME, WORKBENCH_ACCENTS, WORKBENCH_ZOOMS, WorkbenchDisplayKey } from './platform/workbench-display'
export type { WorkbenchChrome, WorkbenchAccent, WorkbenchZoom } from './platform/workbench-display'

export {
  applyExcelCellView,
  applyExcelWorkbookView,
  cellKey,
  parseCellKey,
  toExcelWorkbookView,
  toExcelCellView,
  type ExcelCellViewMappingOptions,
  type ExcelCellView,
  type ExcelSheetView,
  type ExcelWorkbookView,
} from './services/excelViewAdapter'
export {
  downloadOfficeBytes,
  exportOfficeModel,
  createOfficeWriterClient,
  type OfficeWriterClient,
  officeDownloadName,
  OfficeExportError,
  resetOfficeWriter,
  type ExportOptions,
} from './services/exportService'
export { ParserError } from './parser/errors'
export { parseOfficeFile, resetParser, createOfficeParserClient, type OfficeParserClient, type ImportOptions } from './services/wasmAdapter.ts'
export { type ExportOutcome, type ExportProgress, type ExportWarning } from './parser/export-contracts'
export { OPEN_SHEET_LEGACY_QUERY_OPERATION, SHEET_LEGACY_QUERY_COMMANDS, withLegacyQuerySignal } from './api/sheet-legacy-query-commands.ts'
export type { SheetLegacyQueryProvider, SheetLegacyQueryRequest, SheetLegacyQueryRefreshInput, SheetLegacyQueryScope } from './api/sheet-legacy-query-commands.ts'
export type { SheetLegacyQueryTarget } from './features/sheet-workbench/sheet-legacy-queries.ts'
export type { SheetLegacyQueryTable, SheetLegacySortHint, SheetWorksheetSortState, SheetSortOrientation, SheetSortPredicate } from './domain/model.ts'
export { WORKBOOK_EXTERNAL_LINK_COMMANDS, bindExternalWorkbookLinkRuntime } from './api/sheet-external-link-commands.ts'
export { shareSheetFormulaReferenceSource } from './api/sheet-formula-reference-source-grants.ts'
export type { ExternalWorkbookLinkCommandInput, ExternalWorkbookLinkRuntime, WorkbookExternalLinkSourceRequest, WorkbookExternalLinkSourceResolver } from './api/sheet-external-link-commands.ts'
export { WORKBOOK_EXTERNAL_LINK_REFRESH_INTERVAL } from './features/sheet-workbench/sheet-external-link-refresh.ts'
export type { ExternalLinkRefreshState } from './features/sheet-workbench/sheet-external-link-refresh.ts'
export type { ExternalWorkbookLinkChange, ExternalWorkbookLinkSource, WorkbookExternalLinkSummary } from './features/sheet-workbench/sheet-external-link-service.ts'
export { normalizeWorkbookExternalLinks } from './domain/sheet-external-links.ts'
export type { WorkbookExternalLinksInput, WorkbookExternalNameInput, WorkbookExternalName, WorkbookExternalTable, WorkbookExternalLinks, WorkbookExternalLink, WorkbookLinkUpdateMode } from './domain/sheet-external-links.ts'
export type { ImportedOfficeModel, ParseEnvelope, ParseProgress, NativeCellFormulaDto, NativeCellStyleDto } from './parser/contracts.ts'
export { WASM_PROTOCOL_VERSION, createWasmTaskControl, WasmProtocolError } from './platform/wasm/task-protocol.ts'
export type { WasmTaskKind, WasmTaskControl, WasmTaskBudget, WasmTaskMetrics, BoundaryCopyStats, WorkerTransportStats } from './platform/wasm/task-protocol.ts'
export * from './compute/index.ts'
export { ChartStatisticsService, chartStatisticsSignature, type ChartStatisticsServiceOptions, type ChartStatisticsRequestContext,
  type ChartStatisticsRequest, type ChartStatisticsSnapshot, type ChartStatisticsInvalidation } from './features/charts/services/chart-statistics-service.ts'
export { prepareChartStatisticsTask, decodeChartStatistics, type ChartStatisticsPlan } from './features/charts/chart-statistics-compute.ts'
export { prepareChartComputeInputs } from './features/charts/chart-input-preparation.ts'
export { readChartRecordsAsync } from './features/charts/chart-source-compute.ts'
export type { ChartComputePreparationContext } from './features/charts/chart-compute-lifecycle.ts'
export type { ChartComputedStatistics } from './features/charts/chart-derived.ts'
export type { ChartConfig, ChartData, ChartSeriesData } from './features/charts/chart-engine.ts'
export { CHART_EDIT_PANEL_TABS, CHART_EDIT_PANEL_SECTIONS, CHART_EDIT_PANEL_AXES, CHART_EDIT_PANEL_TITLES,
  normalizeChartEditPanelRoute, resolveChartEditPanelRoute, chartEditPanelSeriesId,
  type ChartEditPanelRoute, type ChartEditPanelTab, type ChartEditPanelSection, type ChartEditPanelAxis,
  type ChartEditPanelTitle, type ChartElementPanelTarget } from './features/charts/chart-edit-panel-route.ts'
export { ChartLegendPositions, ChartLegendSelectModes, type ChartLegendSpec } from './features/charts/chart-legend.ts'
export { ChartAreaLineStyles, ChartInvalidValueTypes, CHART_AREA_LINE_STYLE_DEFAULT, CHART_INVALID_VALUE_STRATEGY_DEFAULT,
  supportsChartAreaLineStyle, supportsChartLineAndAreaSection, resolveChartAreaLineStyle } from './features/charts/chart-line-and-area.ts'
export type { ChartAreaLineStyle, ChartInvalidValueStrategy, ChartLineAndAreaOptions } from './domain/model'
export { ChartTitlePositions, ChartTextAlignments, type ChartTitleSpec, type ChartSubtitleSpec, type ChartTitleObjectSpec, type ChartTitleKind } from './features/charts/chart-titles.ts'
export type { ChartTitlePosition, ChartTextAlignment, ChartTitleStyleOptions, ChartSubtitleStyleOptions, ChartTitleManualLayout } from './domain/model'
export type { ChartPlotAreaOptions } from './domain/model'
export { describeChartConfiguration, chartDescriptionFieldIndexes,
  type ChartDescription, type ChartDescriptionType, type ChartDescriptionContext, type ChartDescriptionConfig,
  type ChartSeriesDescription, type ChartAxisBindingDescription, type ChartDescriptionAxis } from './features/charts/chart-description.ts'
export type { ChartPathGradient, ChartGradient } from './domain/model'
export { CHART_LINEAR_GRADIENT_TYPE, CHART_PATH_GRADIENT_TYPE, CHART_GRADIENT_MAX_STOPS, chartLinearGradient, chartPathGradient, isChartLinearGradient, isChartPathGradient, isChartGradient,
  validateChartColor, chartColorRepresentative, type ChartLinearGradientInput } from './features/charts/chart-color.ts'
export { supportsChartExplicitGradient } from './features/charts/chart-gradient.ts'
export { ChartGaugeModes, ChartGaugePointerShapes, CHART_GAUGE_PRESETS, chartGaugePresetOptions,
  type ChartGaugePreset } from './features/charts/chart-gauge.ts'
export { ChartRadarShapes } from './features/charts/chart-radar.ts'
export { ChartVisualMapTypes, type ChartHeatmapVisualMapType, type ChartHeatmapLabelOptions } from './features/charts/chart-heatmap-api.ts'
export { ChartWaterfallStyleTargets, initializeChartWaterfallOptions } from './features/charts/chart-waterfall.ts'
export { chartParetoValuePercentages } from './features/charts/chart-pareto.ts'
export { CHART_POINT_SHAPE_CHOICES, CHART_POINT_SHAPES, isChartPointShape, chartMarkerShape, chartMarkerPoints,
  chartMarkerRequiresSharedGeometry, chartNativeMarkerSymbol, type ChartMarkerShape, type ChartMarkerVector } from './features/charts/chart-markers.ts'
export { CHART_LABEL_CONTENT_CHOICES, CHART_LABEL_POSITION_CHOICES, chartLabelContentMask, chartLabelContentValues,
  chartLabelContentFromValues, chartPointLabelAnchor, type ChartLabelContent, type ChartPointLabelAnchor,
  type ChartPointLabelLocation } from './features/charts/chart-labels.ts'
export { layoutChartWaterfall } from './features/charts/chart-waterfall-layout.ts'
export { CHART_WATERFALL_POINT_CHOICE_LIMIT, chartWaterfallLayoutControls, chartWaterfallPointRole, chartWaterfallPointRoleControls,
  chartWaterfallStylePointIsActive, chartWaterfallStylePoints, chartWaterfallStyleGroup, chartWaterfallStyleControls,
  chartWaterfallPointControls, chartWaterfallConnectorControls } from './features/charts/chart-waterfall-settings-controls.ts'
export { ChartAxisTargets, ChartAxisTitleAlignments, ChartAxisPointerTargets, ChartSeriesClearTargets, ChartAllSeriesStyleTargets,
  chartAxisPointerValues, clearChartAxisPointer,
  type ChartAxisTarget, type ChartAxisPointerTarget, type ChartSeriesClearTarget, type ChartAllSeriesStyleTarget } from './features/charts/chart-cartesian-api.ts'
export { chartDateSerial, prepareChartDateData, supportsChartDateAxis } from './features/charts/chart-date-axis.ts'
export { createSparklineGroupPatches, createSparklineSpec, createSparklinePlacementPatches, normalizeSparklineSpec, createSparklineGroupId,
  translateSparklineForMove, resolveSparklineSettings, mergeSparklineSettings, sparklineSettingsInput, readSparklineGroups,
  planSparklineMutation, assertSparklineGroupConsistency, SPARKLINE_POINT_ORDER, SPARKLINE_THEMES } from './features/sparkline/sparkline-model.ts'
export type { SparklineGroupRequest, SparklineSettingsInput, ResolvedSparklineSettings, SparklinePointName, SparklineTheme,
  SparklineExtremumMode, SparklinePlacementRequest, SparklineGroupInfo, SparklineMutationRequest, SparklineMutationPlan,
  SparklineMutationOptions } from './features/sparkline/sparkline-model.ts'
export { SET_SPARKLINES_COMMAND, SET_SPARKLINES_ASYNC_COMMAND, normalizeSparklinePatches, assertSparklineReadPermission, assertSparklineMutationPermission,
  applySparklinePatches } from './features/sparkline/sparkline-command.ts'
export type { SparklineMutationContext, SparklineCommandParams } from './features/sparkline/sparkline-command.ts'
export type { SparklineAsyncMutationContext, SparklineAsyncCommandParams } from './api/sparkline-async-commands.ts'
export { FSparkline, FSparklineGroup } from './api/sparklines.ts'
export { SparklineTypeEnum, SparklineThemeTypeEnum, SpacialShowAsEnum, SparklineExtremumTypeEnum,
  sparklineTypeFromPublic, sparklineConfigFromPublic, sparklineConfigToPublic } from './features/sparkline/sparkline-api-types.ts'
export type { ISparklinePointConfig, ISparklineAxisConfig, ISparklineExtremumConfig, ISparklinePoints,
  ISparklineGroupConfig, ISparklineSourceRange, ISparklineGroup, ISparklineSerializedGroup } from './features/sparkline/sparkline-api-types.ts'
export { SparklineRangeMatrix } from './features/sparkline/sparkline-range-matrix.ts'
export type { SparklineMatrixRange, SparklineMatrixData } from './features/sparkline/sparkline-range-matrix.ts'
export { SPARKLINE_PUBLIC_COMMANDS } from './api/sparkline-public-commands.ts'
export type { AddSheetSparklineCommandInput, RemoveSheetSparklineCommandInput, SetSheetSparklineCommandInput } from './api/sparkline-public-commands.ts'
export { SHEET_SPARKLINE_PLUGIN, serializeWorkbookSparklineResource, deserializeWorkbookSparklineResource,
  importWorkbookSparklineResources } from './features/sparkline/sparkline-resources.ts'
export type { SparklineResource, SparklineResourceGroup } from './features/sparkline/sparkline-resources.ts'
export { createSparklineSourceChangeDetector } from './features/sparkline/sparkline-source-changes.ts'
export { createSparklineCommands, parseSparklineRange, readSparklineValues, readSparklineSamples, sparklineCommandsForCell } from './features/sparkline/sparkline-render.ts'
export type { SparklineRenderContext, SparklineExtrema, SparklineSample } from './features/sparkline/sparkline-render.ts'
export { SparklineSamplesService, sparklineSourceWorkload, shouldPrepareSparklineSamples } from './features/sparkline/sparkline-samples-service.ts'
export type { SparklineWorkbookContext, SparklineExternalWorkbook, SparklinePreparedSamples, SparklinePreparedBatch,
  SparklineSamplesPreparationOptions } from './features/sparkline/sparkline-compute-types.ts'
export { parseSparklineReference, parseSparklineRangeList, sparklineCellAddress, sparklineRangeString,
  sparklineSheetQualifier, shiftSparklineReference } from './features/sparkline/sparkline-reference.ts'
export type { SparklineAddress, SparklineReference } from './features/sparkline/sparkline-reference.ts'
export { normalizeSparklineSourceReference, parseSparklineSource, normalizeSparklineSourceText, resolveSparklineSource,
  sparklineSourceToPublicRange, shiftSparklineSource } from './features/sparkline/sparkline-source.ts'
export type { SparklineSourceSheet, SparklineSourceWorkbook, SparklineSource, SparklineSourceInput,
  SparklineSourceResolution, SparklinePublicSourceRange } from './features/sparkline/sparkline-source.ts'
export { default as SparklinePanel } from './components/spreadsheet/SparklinePanel.vue'

export { DimensionOutlineAxis, DimensionOutlineErrorReason, SheetOutlineError, MAX_SHEET_OUTLINE_DEPTH,
  SHEET_OUTLINE_PLUGIN, sheetOutlineErrorMessage } from './features/sheet-outline/sheet-outline-types.ts'
export type { IDimensionOutline, SheetOutlineExtent, SheetOutlineScope, SheetOutlineHiddenRange, SheetOutlineTreeNode,
  SheetDimensionOutlineResource, SheetsOutlineResource } from './features/sheet-outline/sheet-outline-types.ts'
export { CHANGE_SHEET_OUTLINE_COMMAND, createSheetOutlineState, addSheetOutlineGroup, removeSheetOutlineGroup,
  setSheetOutlineCollapsed, setSheetOutlineSummaryPosition, setSheetOutlineLevel, getSheetOutlineUpdate,
  getSheetOutlineHiddenSpans, validateSheetOutlineState, buildSheetOutlineTree } from './features/sheet-outline/sheet-outline.ts'
export type { OutlineAxisState, SheetOutlineOperation, OutlineRange, SheetOutlineAction, ChangeSheetOutlineInput,
  OutlineWorksheet } from './features/sheet-outline/sheet-outline.ts'
export { getSheetDimensionOutlines, serializeSheetOutlineResource, deserializeSheetOutlineResource,
  serializeWorkbookOutlineResource, deserializeWorkbookOutlineResource } from './features/sheet-outline/sheet-outline-resources.ts'
export { transformSheetOutlineForAxisEdit } from './features/sheet-outline/sheet-outline-structure.ts'
export { getSheetOutlineViewModels, getSheetOutlineLevelControls } from './features/sheet-outline/sheet-outline-view.ts'
export type { SheetOutlineViewModel } from './features/sheet-outline/sheet-outline-view.ts'
export { SHEET_OUTLINE_CORE_COMMAND_IDS, SHEET_OUTLINE_UI_COMMAND_IDS, SHEET_OUTLINE_LOCAL_COMMAND_IDS,
  SHEET_OUTLINE_COMMAND_IDS, resolveSheetOutlineCommand, getSheetOutlinePromptChoices } from './features/sheet-outline/sheet-outline-command.ts'
export type { SheetOutlineCommandInput, SheetOutlineCommandContext, SheetOutlinePromptChoice,
  SheetOutlineCommandResolution } from './features/sheet-outline/sheet-outline-command.ts'

export { SHEET_FILTER_PANEL_COMMANDS, registerSheetFilterPanelEditor, disposeSheetFilterPanelEditors,
  type SheetFilterPanelRequest, type SheetFilterPanelTarget, type SheetFilterPanelEditor } from './api/sheet-filter-panel-commands.ts'
export { FDefinedName, FDefinedNameBuilder } from './api/sheet-defined-name-facade.ts'
export { SHEET_DEFINED_NAME_COMMANDS, SHEET_NAME_WORKBOOK_SCOPE, type SheetDefinedName, type SheetNameAction } from './features/sheet-workbench/sheet-defined-names.ts'
export { SHEET_INSERT_FUNCTION_OPERATION, SHEET_MORE_FUNCTIONS_OPERATION, INSERT_SHEET_FUNCTION_COMMAND, registerSheetFunctionEditor, disposeSheetFunctionEditors,
  type SheetFunctionTargetInput, type SheetFunctionOperationInput, type SheetFunctionInsertCommandInput, type SheetFunctionCommandInsertion,
  type SheetFunctionEditTarget, type SheetFunctionEditor } from './api/sheet-function-commands.ts'
export { planSheetFunctionInsertion, expandSheetFunctionInsertions, sheetFunctionNumberCell, sheetFunctionRangeReference,
  MAX_FUNCTION_INSERTION_CELLS, type SheetFunctionSelection, type SheetFunctionInsertion, type SheetFunctionWrite,
  type SheetFunctionInsertionPlan } from './features/formula/sheet-function-insertion.ts'
export { SHEET_WATERMARK_TYPES } from './domain/sheet-watermark.ts'
export type { SheetWatermarkType, SheetWatermarkModel, SheetWatermarkGeneralConfig, SheetWatermarkTextConfig,
  SheetWatermarkImageConfig, SheetWatermarkUserInfoConfig, SheetWatermarkUser,
  SheetWatermarkTextConfig as ITextWatermarkConfig, SheetWatermarkImageConfig as IImageWatermarkConfig,
  SheetWatermarkUserInfoConfig as IUserInfoWatermarkConfig } from './domain/sheet-watermark.ts'
export { SHEET_WATERMARK_COMMANDS } from './features/sheet-watermark/sheet-watermark-commands.ts'
export { SHEET_INSTANCE_WATERMARK_COMMANDS } from './features/sheet-watermark/sheet-watermark-instance.ts'
export { WORKBOOK_OUTPUT_PERMISSION_COMMAND } from './features/sheet-protection/workbook-output-permissions.ts'
export type { WorkbookOutputPermissions, WorkbookOutputTarget } from './features/sheet-protection/workbook-output-permissions.ts'
export { SHEET_SET_PROTECTION_COMMAND, type SheetSetProtectionParams, type SheetProtectionRule } from './features/sheet-protection/sheet-protection-replacement.ts'
export { WORKBOOK_PROTECTION_PERMISSION_COMMAND } from './features/sheet-protection/workbook-protection-permissions'
export type { WorkbookProtectionPermissions } from './features/sheet-protection/workbook-protection-permissions'
export type { SheetPrintSettings, SheetPrintFitPages, SheetPrintLayoutConfig, SheetPrintRenderConfig, SheetPrintSheetSettings, SheetPrintSelection } from './domain/sheet-print.ts'
export type { PublicSheetPrintLayoutConfig, PublicSheetPrintLayoutInput as ISheetPrintLayoutConfig,
  PublicSheetPrintRenderConfig as ISheetPrintRenderConfig, PublicSheetPrintRange } from './api/sheet-print-public.ts'
export type { DocumentWatermarkModel, DocumentWatermarkRule, DocumentWatermarkScope } from './domain/document-watermark.ts'
export type { SheetWatermarkInstanceOptions, SheetWatermarkInstanceOptions as IUniverWatermarkConfig } from './features/sheet-watermark/sheet-watermark-instance.ts'
export { normalizeSheetWatermark, createSheetWatermark } from './features/sheet-watermark/sheet-watermark-model.ts'
export { captureFormulaCalculationResult } from './api/formula-results.ts'
export type { FormulaCalculationCellData, FormulaResultMatrix, FormulaSourceDataItem, IRuntimeUnitDataPrimitiveType,
  IRuntimeOtherUnitDataType, ISetFormulaCalculationResultMutation } from './api/formula-results.ts'

export { SHEET_GOAL_SEEK_COMMAND, registerSheetGoalSeekCommands, sheetGoalSeekCommandInput, bindSheetGoalSeekRuntime } from './api/sheet-goal-seek-commands.ts'
export type { SheetGoalSeekCommandInput } from './api/sheet-goal-seek-commands.ts'
export { OPEN_SHEET_GOAL_SEEK_OPERATION, registerSheetGoalSeekEditor } from './api/sheet-goal-seek-editors.ts'
export type { SheetGoalSeekRuntime, SheetGoalSeekResult } from './features/sheet-workbench/sheet-goal-seek-service.ts'
export type { GoalSeekAction, GoalSeekOptions, GoalSeekState, GoalSeekProgress, GoalSeekOutput } from './compute/goal-seek-protocol.ts'
export { SHEET_SOLVER_COMMAND, SHEET_SOLVER_SETTINGS_COMMAND, SHEET_SOLVER_RESET_COMMAND, registerSheetSolverCommands, sheetSolverCommandInput, bindSheetSolverRuntime } from './api/sheet-solver-commands.ts'
export type { SheetSolverCommandInput } from './api/sheet-solver-commands.ts'
export { OPEN_SHEET_SOLVER_OPERATION, registerSheetSolverEditor } from './api/sheet-solver-editors.ts'
export type { SheetSolverRuntime, SheetSolverResult } from './features/sheet-workbench/sheet-solver-service.ts'
export type { SolverAction, SolverOptions, SolverConstraint, SolverState, SolverProgress, SolverOutput } from './compute/solver-protocol.ts'

export { SHEET_TEXT_IMPORT_COMMANDS, SheetTextImportOverwriteError, bindSheetTextImportRuntime, registerSheetTextImportCommands } from './api/sheet-text-import-commands.ts'
export type { SheetTextImportInput } from './api/sheet-text-import-commands.ts'
export { registerSheetTextImportEditor } from './api/sheet-text-import-editors.ts'
export type { SheetTextImportEditor } from './api/sheet-text-import-editors.ts'
export { readSheetTextImportSource } from './features/sheet-workbench/sheet-text-import.ts'
export type { SheetTextImportReadOptions, SheetTextImportPreview, SheetTextImportResult } from './features/sheet-workbench/sheet-text-import.ts'
export { SHEET_XML_IMPORT_COMMANDS, bindSheetXmlImportRuntime, registerSheetXmlImportCommands } from './api/sheet-xml-import-commands.ts'
export type { SheetXmlImportInput, SheetXmlImportRuntime } from './api/sheet-xml-import-commands.ts'
export { registerSheetXmlImportEditor } from './api/sheet-xml-import-editors.ts'
export type { SheetXmlImportEditor } from './api/sheet-xml-import-editors.ts'
export type { SheetXmlDateOrder, SheetXmlImportResult } from './features/sheet-workbench/sheet-xml-import.ts'

export { SHEET_NATIVE_PROTECTION_COMMANDS, withSheetProtectionPassword } from './api/sheet-native-protection-commands'
export type { SheetNoteSize, SheetNoteUiOptions } from './features/sheet-workbench/sheet-note-options.ts'
export { SHEET_CELL_NOTE_COMMANDS, type SheetCellNoteChange, type SheetCellNoteTarget } from './api/sheet-cell-note-commands'
export type { SheetCellNote } from './domain/sheet-cell-notes'
export { SHEET_CELL_THREAD_COMMANDS, type SheetCellThreadTarget } from './api/sheet-cell-thread-commands'
export { SHEET_CELL_THREAD_TEXT_LIMIT, type SheetCellThread, type SheetCellThreadMessage, type SheetCellThreadMention, type SheetCellThreadPerson } from './domain/sheet-cell-threads'
export type { SheetCellThreadChange } from './features/sheet-workbench/sheet-cell-thread-edit'
export { NATIVE_EDITABLE_RANGE_COMMANDS } from './api/native-editable-range-commands'
export type { NativeEditableRangeCommandInput, NativeEditableRangeUnlockInput } from './api/native-editable-range-commands'
export type { NativeEditableRangeChange } from './features/sheet-protection/native-editable-range-update'
export { WORKBOOK_NATIVE_PROTECTION_COMMANDS, WORKBOOK_WINDOW_COMMANDS } from './api/workbook-native-protection-commands'
export { WORKBOOK_REVISION_COMMANDS, type WorkbookRevisionInput } from './api/workbook-revision-commands'
export type { RevisionStyleChange } from './features/sheet-protection/workbook-revision-style.ts'
export type { WorkbookRevisionAction, WorkbookRevisionRow } from './features/sheet-protection/workbook-revision-review'
export type { WorkbookNativeProtectionInput, WorkbookWindowsInput } from './api/workbook-native-protection-commands'
export type { NativeWorkbookWindow, NativeWorkbookViews } from './domain/workbook-views'
export type { SheetNativeProtectionInput } from './api/sheet-native-protection-commands'
export { DOCUMENT_REVIEW_COMMANDS } from './api/document-revision-commands'
export { DOCUMENT_COMPARISON_COMMANDS, bindDocumentComparisonStorageProvider, hasDocumentComparisonStorageProvider,
  withDocumentComparisonFile, withDocumentComparisonSource } from './api/document-comparison-commands'
export type { DocumentComparisonInput, DocumentComparisonFileOptions, DocumentComparisonGranularity, DocumentComparisonMode,
  DocumentComparisonOptions, DocumentComparisonResult, DocumentComparisonSource, DocumentComparisonStorageProvider,
  DocumentComparisonStorageRequest } from './api/document-comparison-commands'
export { DOCUMENT_REVIEW_PROTECTION_COMMANDS } from './api/document-review-protection-commands'
export type { DocumentReviewProtectionCommandContext } from './api/document-review-protection-commands'
export type { DocumentReviewProtectionRuntime } from './features/document/services/document-review-password'
export { DOCUMENT_AUTO_CORRECT_COMMANDS } from './api/document-auto-correct-commands'
export { DOCUMENT_SPELLING_COMMANDS, type DocumentSpellingCommandRequest, type DocumentSpellingAddToDictionaryRequest,
  type DocumentSpellingRemoveFromDictionaryRequest, type DocumentSpellingImportDictionaryRequest } from './api/document-spelling-commands'
export type { DocumentProofingLanguage } from './features/document/spelling/document-proofing-language'
export { BUNDLED_DOCUMENT_SPELLING_LANGUAGES, type DocumentSpellingDictionarySource, type DocumentSpellingWorkerOptions } from './features/document/spelling/document-spelling-dictionaries'
export type { DocumentSpellingIssue, DocumentSpellingMatch, DocumentSpellingOptions, DocumentSpellingScope } from './features/document/spelling/document-spelling-model'
export { DOCUMENT_SPELLING_ALL_LANGUAGES, type DocumentSpellingPersonalDictionaryOptions, type DocumentSpellingPersonalDictionaryView,
  type DocumentSpellingPersonalEntry } from './features/document/spelling/document-spelling-personal-dictionary'
export type { DocumentSpellingState } from './features/document/spelling/document-spelling-session'
export type { DocumentAutoCorrectSettings } from './features/document/model/document-auto-correct'
export type { DocumentMailMergeConnection } from './features/document/model/document-mail-merge-connection'
export type { DocumentReviewExecutionContext, DocumentReviewPanelAction } from './api/document-revision-commands'
export type { DocumentReviewState, DocumentRevisionDecision, DocumentRevisionDecisionResult, DocumentRevisionInfo, DocumentRevisionPreviewMode, DocumentRevisionScope } from './features/document/services/document-review'
export type { DocumentMailMergeData, DocumentMailMergeValue } from './features/document/services/document-mail-merge-data'
export type { DocumentMailMergeRecordOptions, DocumentMailMergeOutput, DocumentMailMergeGenerateOptions } from './features/document/services/document-mail-merge'
export type { DocumentMailMergeImportOptions } from './features/document/services/document-mail-merge-import'

export type { PdfPaintedBounds } from './features/pdf/pdf-native-client.ts'

export type { PdfSignerCertificate, PdfRevocationProvider, PdfTimestampProvider } from './features/pdf/pdf-signature-verification.ts'
export { resolveDocumentNoteNavigationRequest, type DocumentNoteNavigationRequest, type DocumentNoteNavigationPosition } from './features/document/controllers/document-note-navigation.ts'

export { documentImageInstanceKey } from './features/document/layout/document-image-layout.ts'
export { snapshotDocumentPrintInstances } from './features/document/printing/document-print-drawings.ts'

export type { PdfSigner } from './features/pdf/pdf-certificate-signing.ts'
export type { PdfSignOptions } from './api/pdf-facade.ts'
export type { SheetPictureLinkSelection } from './features/sheet-workbench/sheet-hyperlink.ts'
