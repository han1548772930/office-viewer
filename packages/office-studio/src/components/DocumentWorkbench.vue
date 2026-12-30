<script setup lang="ts">
import { DOCUMENT_NOTE_KINDS, DocBlockType, DocControlType, DocDrawingKind, DocHostKind, DocInputKind, DocNoteKind } from '../domain/document-kinds'
import { documentUsesModernFlavor } from '../features/document/model/document-paragraph-pagination'
import DocumentListMarkerMenu from './document/DocumentListMarkerMenu.vue'
import { documentListMarkerCommand, type DocumentListMarkerMode, type DocumentListRangeRequest } from '../features/document/commands/document-list-marker' 
import DocumentReviewPanel from './document/DocumentReviewPanel.vue'
import { documentReviewActionRequiresWrite } from '../api/document-revision-commands.ts'
import { documentRevisionState } from '../features/document/model/document-revisions.ts'
import { isDocumentReviewOnly, nativeDocumentProtectionAllows } from '../features/document/model/document-review-protection'
import DocumentMailMergePanel from './document/DocumentMailMergePanel.vue'
import { useDocumentMailMerge } from './document/use-document-mail-merge'
import DocumentSpellingPanel from './document/DocumentSpellingPanel.vue'
import { useDocumentSpelling } from './document/use-document-spelling'
import { DOCUMENT_SPELLING_COMMANDS } from '../api/document-spelling-commands'

import { cloneModel } from '../domain/serialization'
import { documentDefaultStyle } from '../features/document/model/document-default-style'
import { FileText, FileUp, Printer, Save, X } from 'lucide-vue-next'
import { Alert, Button, ConfigProvider, Dropdown, Form, FormItem, Input, Menu, Modal, Splitter, SplitterPanel, Tooltip, Upload, theme } from 'antdv-next';
import '../platform/ribbon/office-menu-popup.css'
import { officeEmbedClientPoint } from '../features/embedding/office-embed-client-point'
import type { MenuItemType } from 'antdv-next'
import { createPinia } from 'pinia'
import { computed, getCurrentInstance, inject, nextTick, onActivated, onDeactivated, onMounted, onUnmounted, provide, ref, shallowRef, toRef, useId, watch } from 'vue'
import type { CSSProperties } from 'vue'
import { OfficeFontListKey } from '../platform/ribbon/ribbon-fonts'
import WorkbenchUIPart from '../platform/ribbon/WorkbenchUIPart.vue'
import WorkbenchExtensionHost from '../platform/ribbon/WorkbenchExtensionHost.vue'
import { workbenchMenuRegistryFor, WorkbenchMenuRegistryKey, INVOKE_WORKBENCH_MENU } from '../platform/ribbon/workbench-menu-registry'
import { createRibbonMenuModel, ribbonMenuInvocation } from '../platform/ribbon/ribbon-command-menu'
import { CONTENT_HISTORY_COMMANDS, type ContentHistoryDirection } from '../api/content-history-commands'
import { OFFICE_HISTORY_COMMANDS, canOpenOfficeHistory } from '../features/history/office-history-ui.ts'
import { DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS, DOCUMENT_CONTENT_CONTROL_UI_COMMANDS, documentContentControlRibbonMutationCommand,
  documentContentControlUiRelatedCommand, isDocumentContentControlRibbonCommand, isDocumentContentControlUiCommand,
  type DocumentContentControlRibbonCommandId, type DocumentContentControlUiCommandId, type DocumentContentControlUiRequest } from '../api/document-content-control-ribbon-commands.ts'
import { DOCUMENT_TABLE_UI_COMMANDS, DOCUMENT_TABLE_VIEWPORT_COMMANDS, documentTableUiInput, isDocumentTableUiCommand, resolveDocumentTableUiProperties, type DocumentTableUiCommandId,
  type DocumentTableUiRequest } from '../api/document-table-ui-commands.ts'
import { DOCUMENT_WORKBENCH_UI_COMMANDS, documentWorkbenchUiInput, isDocumentWorkbenchUiCommand,
  type DocumentListSelectionSnapshot, type DocumentWorkbenchUiCommandId, type DocumentWorkbenchUiRequest } from '../api/document-workbench-ui-commands.ts'
import { DOCUMENT_CHART_UI_COMMANDS, documentChartUiInput, documentChartUiCommandAliases, documentChartUiCommandKind,
  documentChartUiRangeAtSelection, isDocumentChartUiCommand, resolveDocumentChartUiTarget, type DocumentChartUiCommandId, type DocumentChartUiRequest } from '../api/document-chart-ui-commands.ts'
import { documentChartTypeFromPublicValue } from '../api/document-chart-public-config.ts'
import { documentChartResourceIds } from '../features/document/charts/document-chart-resources.ts'
import { documentChartMenuState } from './document/document-chart-menu.ts'
import { bindWorkbookCommandGuard, workbookCommandGuard, workbookCommandParamsSignature } from '../api/workbook-command-guards.ts'
import { prepareCollapsedDocumentInputFormat, prepareDocumentClearFormattingInput } from '../api/document-input-commands'
import type { DocumentBlock, DocumentContentControlType, DocumentModel, DocumentPageSetup, DocumentParagraphStyle, DocumentPermissionRule } from '../domain/model'
import type { SheetWatermarkModel, SheetWatermarkUser } from '../domain/sheet-watermark'
import type { FDocument } from '../api/facade'
import type { OfficeStudio } from '../api/office-studio'
import type { ChartThemeRegistry } from '../features/charts/chart-theme-registry'
import { documentEmbeddedCarrier } from '../features/document/services/document-embedded-carriers'
import OfficeAnchoredEmbedding from '../features/collaboration/views/OfficeAnchoredEmbedding.vue'
import type { DocumentTocLayoutHandle, DocumentTocLayoutSnapshot } from '../api/document-toc-layout'
import type { DocumentTocDialogEditorHandle } from '../api/document-toc-dialog-editors'
import { documentHeadingVisibility, normalizeDocumentHeadingSelection, SET_DOCUMENT_HEADING_COLLAPSED_COMMAND } from '../features/document/headings/heading-collapse'
import type { DocumentTocLayoutPublication } from '../features/document/toc/document-toc-pagination'
import type { ApiEventMap } from '../api/events'
import { applyDocumentEditorCommand, type DocumentEditorCommandResult } from '../api/document-editor-commands'
import { isDocumentClipboardCommand, type DocumentClipboardCommand } from '../api/document-paste-command'
import { documentHyperlinkTargetLocation, documentPublicBodyIndex, resolveDocumentHyperlinkOperation } from '../api/document-public-body'
import { createBlankDocument } from '../domain/model'
import DocumentCanvasViewport from './document/DocumentCanvasViewport.vue'
import type { DocumentFitToWidthOptions } from '../features/document/layout/document-view-scale'
import type { OfficePresenceMember } from '../features/collaboration/office-presence-value'
import DocumentContentControlPanel from './document/DocumentContentControlPanel.vue'
import DocumentSignatureFormDialog from './document/DocumentSignatureFormDialog.vue'
import DocumentFindReplacePanel from './document/DocumentFindReplacePanel.vue'
import DocumentBookmarkDialog, { type DocumentBookmarkDialogAction } from './document/DocumentBookmarkDialog.vue'
import DocumentOutline from './document/DocumentOutline.vue'
import DocumentFooter from './document/DocumentFooter.vue'
import { useDocumentFooterStatistics } from './document/use-document-footer-statistics'
import { documentPhysicalStatistics } from '../features/document/services/document-statistics'
import DocumentPageSettings from './document/DocumentPageSettings.vue'
import DocumentHeaderFooterPanel from './document/DocumentHeaderFooterPanel.vue'
import DocumentCodeBlockPanel from './document/DocumentCodeBlockPanel.vue'
import DocumentStructuredBlockPanel from './document/DocumentStructuredBlockPanel.vue'
import { documentStandaloneStructureTargetCurrent, type DocumentStructurePanelValue } from './document/document-structure-panel-state'
import { documentStructureContextItems, documentStructuredParagraphMenuItems, documentStructuredMountedMenuItems, documentStructureCommandFromMenu,
  type DocumentStructuredParagraphMenuContext } from './document/document-structure-ribbon'
import { isDocumentTextBlock } from '../features/document/model/document-structural-blocks'
import { captureDocumentStructuredCanvasTarget, documentStructuredCanvasTargetCurrent, type DocumentStructuredCanvasTarget,
  type DocumentStructuredCanvasCommandRequest, type DocumentStructuredCanvasOperationRequest } from '../features/document/controllers/document-structured-canvas'
import DocumentLatexPanel from './document/DocumentLatexPanel.vue'
import DocumentImagePanel from './document/DocumentImagePanel.vue'
import { useDocumentImageEditor } from './document/use-document-image-editor'
import { useDocumentShapes } from './document/use-document-shapes'
import { defaultFreehandStyles, freehandRibbonCommands, freehandStyleFromInput, freehandToolFromInput } from '../platform/ribbon/freehand-ribbon'
import type { FreehandTool } from '../features/drawing-groups/freehand-stroke'
import DocumentShapePanels from './document/DocumentShapePanels.vue'
import { DOCUMENT_SHAPE_UI_COMMANDS } from '../api/document-shape-editors'
import { isDocumentShapeCommand } from '../features/document/commands/document-shape-commands'
import { documentShapeCanvasTargetCurrent, documentShapeCanvasCommandMatchesTarget, type DocumentShapeCanvasTarget, type DocumentShapeCanvasCommandRequest, type DocumentShapeCanvasOperationRequest } from '../features/document/controllers/document-shape-canvas'
import { documentShapePlaceholderIndex } from '../features/document/shapes/document-shape-anchors'
import type { DocumentDrawingShapeDTO } from '../domain/document-shapes'
import type {DocumentDrawingRef} from '../domain/document-shapes'
import { type DocumentDrawingCanvasRequest, type DocumentCanvasDrawing } from '../features/document/controllers/document-drawing-canvas';
import type {DocumentDrawingUiTarget} from '../features/document/controllers/document-drawing-interaction'
import {isDocumentChartCommand} from '../features/document/commands/document-chart-commands'
import {isDocumentDrawingCommand} from '../features/document/commands/document-drawing-commands'
import {useDocumentChartEditor} from './document/use-document-chart-editor'
import DocumentChartPanel from './document/DocumentChartPanel.vue'
import { documentShapeClipboardData, documentShapeClipboardPermissions } from '../features/document/services/document-clipboard'
import { documentDrawingClipboardData, documentDrawingClipboardPermissions } from '../features/document/services/document-drawing-clipboard'
import { applyDocumentNoteImageCommand, assertDocumentImageEditable, isDocumentImageCommand, type DocumentImageObjectCommand } from '../features/document/commands/document-image-commands'
import { documentImageFromResource, prepareDocumentImageSource } from '../api/document-images'
import { trackDocumentImageTask } from '../api/document-image-editors'
import type { DocumentImage } from '../features/document/model/document-model'
import { documentImageCanvasTargetCurrent, documentImageCanvasCommandMatchesTarget, type DocumentImageCanvasTarget, type DocumentImageCanvasCommandRequest, type DocumentImageCanvasOperationRequest } from '../features/document/controllers/document-image-canvas'
import DocumentNotesPanel from './document/DocumentNotesPanel.vue'
import DocumentNoteSettingsDialog from './document/DocumentNoteSettingsDialog.vue'
import DocumentPermissionPanel from './document/DocumentPermissionPanel.vue'
import DocumentParagraphSettingsPanel from './document/DocumentParagraphSettingsPanel.vue'
import DocumentSectionSettingsPanel from './document/DocumentSectionSettingsPanel.vue'
import DocumentCommentsPanel from './document/DocumentCommentsPanel.vue'
import DocumentTableOfContentsDialog from './document/DocumentTableOfContentsDialog.vue'
import DocumentTableInsertDialog from './document/DocumentTableInsertDialog.vue'
import DocumentTablePropertiesDialog, { type DocumentTablePropertiesKind } from './document/DocumentTablePropertiesDialog.vue'
import { createDocumentTableRibbon, documentTableExtraContextItems, type DocumentTableRibbonContext } from './document/document-table-ribbon'
import { applyDocumentNoteTableEdit, documentNoteTableCommandState, documentTableCommandState } from '../features/document/commands/table-commands'
import { DOCUMENT_TABLE_COMMAND_IDS, isDocumentNoteTableCommand, type DocumentNoteTableCommand, isDocumentTableCommand, type DocumentTableCommand, type DocumentTableInsertOptions } from '../features/document/commands/table-command-types'
import type { DocumentTableCellRange } from '../features/document/model/document-table-grid'
import { documentBlockAncestry, findDocumentBlock, tableForBlock } from '../features/document/model/document-model'
import WorkbenchRibbon from '../platform/ribbon/WorkbenchRibbon.vue'
import type { RibbonGroup, RibbonItem, RibbonVariant } from '../platform/ribbon/ribbon-schema'
import { useWorkbenchDisplay, workbenchVisibility } from '../platform/workbench-display'
import { WORKBENCH_CONTROL_THEME } from '../platform/workbench-theme'
import { WorkbenchThemeKey } from '../platform/workbench-theme-colors'
import { activeOutlineIdForBlock, activeOutlineIdInViewport, buildDocumentOutline, documentOutlineBoundVisible, documentOutlineEnabled, documentOutlineParagraphBounds, documentOutlinePlacement, type DocumentOutlineItem } from '../features/document/services/document-outline'
import { documentContextItems } from './document/document-context-menu-state'
import { createDocumentRibbon, documentCommandFromRibbon, documentRibbonSelectionHasCode, documentTableContextMenuItems, documentTocContextMenuItems, type DocumentTocContextActionStates } from './document/document-ribbon'
import { clampDocumentZoom, documentStoryToolbarState, documentToolbarState, type DocumentToolbarState } from './document/document-toolbar-state'
import { documentParagraphSettingsStyle, type DocumentParagraphLineMetrics } from './document/document-paragraph-settings-state'
import { documentParagraphPagination } from '../features/document/model/document-paragraph-pagination'
import { documentOrientedPage, documentPaperSize, type DocumentPageMode, type DocumentPaperSize } from './document/document-page-settings'
import { blockAtPoint, canChangeDocumentParagraphIndent, canFormatDocumentParagraphs, canContinueDocumentNumbering, canRestartDocumentNumbering, documentCommandSupportsListSelection, documentCommandSupportsBlockHost, documentFlowBreakTarget, selectDocumentListMarker, documentListSelectionRanges, documentListNestingMenuState, documentNamedParagraphStyleState, documentPageSetupCommandState, executeDocumentCommand, type DocumentCommand } from '../features/document/commands/document-commands'
import { isDocumentFontCommand } from '../features/document/commands/document-font-commands'
import { documentFontAssets, type DocumentFontAsset } from '../features/document/fonts/document-font-assets'
import DocumentFontsPanel from './document/DocumentFontsPanel.vue'
import { emptyLayout, lineForPoint, type DocumentLayout } from '../features/document/layout/document-layout'
import { findDocumentStoryPage } from '../features/document/layout/document-story-navigation'
import { createDocumentNumericPageField } from '../features/document/model/document-page-field-result'
import type { DocumentScrollOffset, DocumentViewportLocation } from '../features/document/layout/document-viewport'
import type { DocumentPageLayoutType } from '../features/document/layout/document-layout-types'
import type { DocumentScrollbarConfig } from '../features/document/controllers/document-scrollbar'
import { blocksFromHtml, cloneDocument, collapsedSelection, documentHtml, documentRunFormatPatch, marksAtPoint, normalizeDocument, orderedSelection, runText, runsForTarget, safeUrl, sameTarget, selectedPlainText, selectionCollapsed, textTargets, type DocumentPoint, type DocumentSelection, type RunPatch } from '../features/document/model/document-model';
import { DOCUMENT_DEFAULT_TEXT_COLOR, rememberDocumentColors, type DocumentColorMemory } from '../features/document/services/document-colors'
import { useDocumentPrintEditor } from './document/use-document-print-editor'
import { officeEmbedHasInnerBoundary } from '../features/embedding/office-embed-client-point'
import DocumentPrintDialog from './document/DocumentPrintDialog.vue'
import { DOCUMENT_PASTE_OPTIONS, documentListClipboardData, documentClipboardPermissions, documentPasteCommand, documentPasteSpecialCommand, documentSelectionClipboardData, documentTablePasteCommand, readDocumentClipboard, writeDocumentClipboard, writeDocumentClipboardPending, type DocumentClipboardData, type DocumentPasteMode } from '../features/document/services/document-clipboard'
import { captureDocumentClipboardEmbeds, documentClipboardOleNeedsPreparation, officeOleClipboardIo, prepareDocumentClipboardOle } from '../features/attachments/office-ole-clipboard-transport'
import { prepareDocumentClipboardMedia } from '../features/document/services/document-clipboard-media'
import { documentSectionIds, resolveSectionHeaderFooter, sectionIdForBlock, sectionStoryLinkedToPrevious, type SectionHeaderFooterPatch } from '../features/document/services/section-header-footer'
import { editStoryBuffer, replaceStoryRange, storyBuffer, storyDateField, type StoryLocation } from '../features/document/services/story-editor'
import { canRefreshDocumentStoryFields, canRefreshSelectedDocumentBodyFields, documentBodySelectionHasField, documentStoryRangeHasField } from '../features/document/services/document-story-fields'
import { releaseDocumentFieldOpenRefresh, reserveDocumentFieldOpenRefresh, type DocumentFieldCacheAdapter } from '../features/document/services/document-field-open-refresh'
import { headerFooterActionDisabled, headerFooterRequestScopeMatches, parseHeaderFooterAction } from './document/document-header-footer-capabilities'
import { documentPageOrientation, documentSectionSetup } from '../features/document/services/document-settings.ts'
import { documentEffectiveZoomRatio, nextDocumentWheelZoom } from '../features/document/services/document-zoom'
import { useDocumentCharacterPreferencesStore } from '../features/document/stores/document-character-preferences-store'
import { useDocumentSignatureLibraryStore } from '../features/document/stores/document-signature-library-store'
import { useDocumentSearchStore, type DocumentSearchPreferences } from '../features/document/stores/document-search-store'
import { selectedDocumentContentControlForSelection } from '../features/document/services/content-controls'
import { contentControlCheckboxStyle } from '../features/document/services/content-control-presentation'
import { documentGlossaryEntries } from '../features/document/model/document-glossary'
import type { DocumentContentControlCommandRequest, DocumentContentControlPopupMode, DocumentContentControlRepeatingItemCommand, DocumentContentControlSelectionRequest } from '../features/document/commands/content-control-command-types'
import { contentControlPictureCommandState, contentControlSignatureCommandState, contentControlRepeatingItemCommandState, contentControlValueCommandState, type ContentControlCommandOptions } from '../features/document/commands/content-control-command-state'
import { isDocumentNativeSignatureField } from '../features/document/services/document-native-signature-field'
import { documentContentControlInHost, captureDocumentContentControlFocusToken, documentContentControlFocusCurrent, documentContentControlInteractionCurrent, documentContentControlParentSelection, documentContentControlSelectionAfterRepeatingItemEdit, documentContentControlSelectionAfterValueEdit, documentContentControlSelectionForId, type DocumentContentControlFocusToken } from '../features/document/controllers/content-control-interaction'
import { documentContentControlTextInsertionState, documentContentControlInputForSelection, documentContentControlSelectionAfterInsertion } from '../features/document/controllers/content-control-insertion'
import { documentContentControlCommandIsTextInput, documentContentControlCommandUsesWholeCellInput, resolveDocumentContentControlTextInputId } from '../features/document/services/content-control-editing'
import { codeBlockData, type DocumentCodeBlockData } from '../features/document/code-blocks/code-blocks.ts'
import { documentStructuredBlockAtSelection, documentWrapSelectionState, isDocumentStructureCommand, type DocumentStructureCommand } from '../features/document/commands/document-structure-commands'
import { documentLatexSourceForSelection, getLatexFormulas, selectedLatexFormula, type LatexFormula, type LatexFormulaMode } from '../features/document/latex/latex-formula.ts'
import { documentLatexSelectionState } from '../features/document/commands/document-latex-commands'
import { documentLatexCanvasRequestCurrent, type DocumentLatexCanvasEditRequest } from '../features/document/controllers/document-latex-canvas'
import { documentLatexContextItems, documentLatexMountedMenuItem, documentLatexCommandFromMenu } from './document/document-latex-menu'
import { DOCUMENT_LATEX_POPUP_OPERATIONS, assertDocumentLatexPopupRequest, type DocumentLatexPopupTarget } from '../features/document/controllers/document-latex-popup'
import type { DocumentLatexPopupEditorHandle } from '../api/document-latex-popup-editors'
import type { DocumentHeaderFooterEditorHandle } from '../api/document-header-footer-editors'
import { DOCUMENT_HEADER_FOOTER_COMMANDS, documentHeaderFooterStoryViewState, isDocumentHeaderFooterCommand,
  resolveDocumentHeaderFooterRequest, type DocumentHeaderFooterEditorTarget, type DocumentHeaderFooterRequest } from '../features/document/controllers/document-header-footer-editor'
import { DOCUMENT_LATEX_RIBBON_TAB } from './document/document-latex-ribbon'
import { DOCUMENT_LATEX_TEMPLATE_LOCAL_OPERATION, DOCUMENT_LATEX_TEMPLATE_OPERATION, getDocumentLatexTemplate } from '../features/document/latex/latex-templates'
import { documentSupportsNotes } from '../features/document/notes/document-note-editing'
import { prepareDocumentNoteMutation } from '../features/document/notes/document-note-mutations'
import type { DocumentNoteKind, DocumentNoteMutationRequest } from '../features/document/notes/document-note-types'
import { DOCUMENT_NOTE_COMMANDS, mapDocumentNoteSelection } from '../api/document-note-commands'
import { documentNoteEditState, documentNoteInsertState, documentNoteSettingsState } from '../features/document/commands/document-note-command-state'
import { headerFooterFieldLegacyRange, resolveHeaderFooterFieldPlan, type DocumentHeaderFooterFieldInput } from '../features/document/controllers/document-header-footer-field'
import { documentNotePermissionTargets } from '../features/document/permissions/document-note-permissions'
import { documentNoteTablePosition, resolveDocumentNoteTableFocus, documentNoteObjectPosition, resolveDocumentNoteObjectFocus, adjacentDocumentNote, DocumentNoteNavigationMemory, documentNoteNavigationPosition, resolveDocumentNoteNavigationRequest, type DocumentNoteNavigationPosition } from '../features/document/controllers/document-note-navigation'
import { documentNoteReturnContextItem } from './document/document-note-ribbon'
import { documentNoteTablePropertiesMatch, documentNoteTableContextCurrent, documentNoteClearCurrent, documentNoteCanvasRequestCurrent, type DocumentNoteCanvasNavigationRequest } from '../features/document/controllers/document-note-canvas'
import { documentNoteReferenceLocation } from '../features/document/notes/document-note-references'
import { documentCommentAnchorsForSelection, documentCommentAtSelection, documentCommentTableSelection } from '../features/document/comments/thread-comments.ts'
import { applyDocumentCommentEdit, type DocumentCommentEdit } from '../features/document/comments/document-comment-edit'
import { canManageDocumentPermissions, permissionTargetsForBlock, permissionTargetsForSelection, resolveDocumentPermission } from '../features/document/permissions/document-permissions.ts'
import { documentPermissionTargetOptions } from '../features/document/permissions/permission-rules.ts'
import { pointForMatch } from '../features/document/services/document-search.ts'
import { findDocumentContentMatchesAsync, prepareDocumentContentSearchReplacement, type DocumentContentSearchMatch } from '../features/document/services/document-content-search';
import { DocumentTextSearchComputeService } from '../features/document/compute/document-text-search-service'
import type { DocumentSearchReplaceResult } from '../api/document-search-commands'
import type { DocumentHyperlinkOperationRequest } from '../api/document-hyperlink-operations'
import type { DocumentCanvasHyperlinkInfo, DocumentHyperlinkPopupAction } from '../features/document/controllers/document-hyperlink-popup'
import { adjacentDocumentSearchMatch, documentSearchMatchIndex } from '../features/document/controllers/document-search-navigation'
import { collectDocumentTocHeadings, DEFAULT_DOCUMENT_TOC_OPTIONS, documentTocIdForSelection, documentTocOptionsAtBlock, documentTocPageNumbers, documentTocPageLocations, supportsDocumentTableOfContents, type DocumentTocOptions, type DocumentTocUpdateMode } from '../features/document/toc/document-toc.ts'
import { documentTocActionState, documentTocInsertionState, type DocumentTocActionState } from '../features/document/toc/document-toc-command'
import { createRibbonTranslator, provideWorkbenchRegionalSettings } from '../i18n/office-i18n'
import { captureDocumentFormat, documentPainterTarget, type DocumentPainterFormat } from '../features/document/services/document-format-painter'
import { documentClearFormattingState, prepareDocumentStoryClearFormatting } from '../features/document/services/document-clear-formatting'
import { documentStoryTextFormattingState, documentStoryFontSizeFormattingState, prepareDocumentStoryTextFormatting } from '../features/document/services/document-story-formatting'
import { documentTextFormattingState, documentFontSizeFormattingState } from '../features/document/services/document-text-formatting'
import { documentHyperlinkSelectionState, type DocumentHyperlink, type DocumentHyperlinkCommand } from '../features/document/services/document-hyperlinks'
import { documentBookmarkLocation, documentBookmarkMutationCapability, documentBookmarkSelectionCapability, isDocumentBookmarkCommand,
  visibleDocumentBookmarks, type DocumentBookmarkCommand } from '../features/document/services/document-bookmarks'
import { DOCUMENT_STORY_KEYS, clampDocumentTextRange, type DocumentStoryKey, type DocumentStoryRange } from '../features/document/model/document-story'
import type { DocumentNoteTableFocus, DocumentNoteObjectFocus, DocumentInputSession, DocumentStoryInputCommit } from '../features/document/model/document-input-session'
import { sameDocumentNoteTableFocus, sameDocumentNoteObjectFocus, sameDocumentInputLocation, sanitizeDocumentInputSelection } from '../features/document/model/document-input-session'
import { cloneDocumentSelection, documentTableSelectedTextTargets, sameDocumentTableViewSelection } from '../features/document/model/document-table-selection'
import { documentBlockHostForId, documentBlockHostId, sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import { applyDocumentBlockHostModel, documentBlockHostSelectionFromLegacyRange, documentModelForBlockHost, documentModelForInspectionBlockHost, documentModelForStoredBlockHost, resolveDocumentBlockHost } from '../features/document/services/document-block-host'
import { documentLayoutForBlockHost } from '../features/document/layout/document-auxiliary-layout'
import DocumentWatermarkDialog from './document/DocumentWatermarkDialog.vue'
import { useDocumentWatermarkEditor } from './document/use-document-watermark-editor'
import { DOCUMENT_WATERMARK_COMMAND, DOCUMENT_WATERMARK_EDITOR_OPERATION, documentWatermarkRuleTargets } from '../features/document/watermark/document-watermark'

defineOptions({ inheritAttrs: false })

// Splitter creates its root and panel DOM in a ResizeObserver slot without this component's scope attribute.
const documentSplitterStyles: { root: CSSProperties; panel: CSSProperties } = {
  root: { flex: '1 1 0', height: 'auto', minWidth: 0, minHeight: 0, overflow: 'hidden', alignItems: 'stretch' },
  panel: { position: 'relative', display: 'flex', height: 'auto', minWidth: 0, minHeight: 0, overflow: 'hidden' },
}

const props = withDefaults(defineProps<{ studio?: OfficeStudio; chartLinkReader?: import('../features/document/charts/document-chart-workbook-refresh').DocumentChartLinkReader; chartThemes?: ChartThemeRegistry; remotePresence?: readonly OfficePresenceMember[]; modelValue?: DocumentModel | string; fileName?: string; canUndo?: boolean; canRedo?: boolean; documentApi?: FDocument; fieldCacheAdapter?: DocumentFieldCacheAdapter; watermark?: SheetWatermarkModel | null; watermarkUser?: SheetWatermarkUser; showHeader?: boolean; showOutline?: boolean; scrollbarConfig?: DocumentScrollbarConfig; pageLayoutType?: DocumentPageLayoutType; pageMarginLeft?: number; pageMarginTop?: number; fitToWidth?: DocumentFitToWidthOptions; container?: HTMLElement | string; permissionUserId?: string; permissionAdminUserId?: string; permissionDefaultAllow?: boolean; ribbonVariant?: RibbonVariant }>(), { canUndo: undefined, canRedo: undefined, showHeader: false, showOutline: undefined, permissionUserId: 'local-user', permissionDefaultAllow: true, ribbonVariant: 'classic' })
// Disposal can precede a prop update. Recheck the non-reactive release flag on every read.
const liveDocumentApi = toRef(() => {
  const api = props.documentApi
  return api && !api.isDisposed ? api : undefined
})
const chartThemes = computed(() => props.chartThemes ?? props.studio?.chartThemes ?? liveDocumentApi.value?.getChartThemeRegistry())
const documentComputeClientFactory = computed(() => {
  const api = liveDocumentApi.value, owner = props.studio
  return api ? (options?: import('../compute/client.ts').ComputeClientOptions) => api.createComputeClient(options)
    : owner ? (options?: import('../compute/client.ts').ComputeClientOptions) => owner.createComputeClient(options) : undefined
})
const documentChartParserFactory = computed(() => {
  const api = liveDocumentApi.value, owner = props.studio
  return api ? () => api.createParserClient() : owner ? () => owner.createParserClient() : undefined
})
const documentChartWriterFactory = computed(() => {
  const api = liveDocumentApi.value, owner = props.studio
  return api ? () => api.createWriterClient() : owner ? () => owner.createWriterClient() : undefined
})
const inheritedWorkbenchTheme = inject(WorkbenchThemeKey, undefined)
const workbenchThemeService = computed(() => props.studio?.workbenchTheme ?? liveDocumentApi.value?.workbenchTheme)
provide(WorkbenchThemeKey, computed(() => workbenchThemeService.value?.currentTheme.value ?? inheritedWorkbenchTheme?.value))
const componentTheme = computed(() => workbenchThemeService.value?.config.value ?? WORKBENCH_CONTROL_THEME)
const menuExtensions = computed(() => props.studio && !props.studio.isDisposed ? workbenchMenuRegistryFor(props.studio) : liveDocumentApi.value?.workbenchUiHost().extensions)
provide(WorkbenchMenuRegistryKey, menuExtensions)
const instanceWatermark = shallowRef<SheetWatermarkModel | null | undefined>()
watch([() => liveDocumentApi.value, () => liveDocumentApi.value?.instanceWatermarkGeneration], () => {
  instanceWatermark.value = liveDocumentApi.value?.getInstanceWatermark()
}, { immediate: true })
const effectiveWatermark = computed(() => instanceWatermark.value === undefined ? props.watermark : instanceWatermark.value)
const watermarkUser = computed(() => {
  const userId = liveDocumentApi.value?.getCurrentUserId() ?? props.permissionUserId
  return { name: userId, uid: userId, ...props.watermarkUser }
})
const { locale: officeLocale, region: officeRegion, direction: officeDirection, componentLocale } = provideWorkbenchRegionalSettings(() => liveDocumentApi.value?.regionalSettings ?? props.studio?.regionalSettings)
const documentTranslator = computed(() => createRibbonTranslator(officeLocale.value, 'doc'))
function t(key: string, fallback = key): string { return documentTranslator.value(key, fallback) }
const emit = defineEmits<{
  'update:modelValue': [value: DocumentModel]
  'update:fileName': [value: string]
  'document-change': [value: DocumentModel]
  'document-cache-change': [value: DocumentModel]
  'document-view-change': [value: DocumentModel]
  'list-selection-change': [value: DocumentListSelectionSnapshot | undefined]
  'import-file': [file: File]
  save: [payload: { fileName: string; html: string; model: DocumentModel }]
  undo: [unitId?: string]
  redo: [unitId?: string]
  notify: [message: string]
}>()
const model = shallowRef<DocumentModel>(normalizeDocument(createBlankDocument()))
// Published edits replace the model revision; pointer-only selections reuse its
// heading projection instead of walking every block again.
const headingVisibility = computed(() => documentHeadingVisibility(model.value))
const activeListSelection = shallowRef<DocumentListSelectionSnapshot>()
const firstTarget = textTargets(model.value)[0]!
const selection = shallowRef<DocumentSelection>(collapsedSelection({ ...firstTarget, offset: 0 }))
// Keep only an inert coordinate for the non-nullable local selection contract.
// A new selection from Canvas or the API releases the guard by identity.
const clearedTableInput = shallowRef<DocumentSelection>()
const noteTableFocus = shallowRef<DocumentNoteTableFocus>()
function onUnresolvedNoteTable(source: DocumentModel, focus: DocumentNoteTableFocus, acknowledge: () => void) {
  if (!inputStateActive.value || documentInputComposing.value || source !== model.value
    || !sameDocumentNoteTableFocus(focus, noteTableFocus.value) || !sameDocumentBlockHost(focus.host, editingHost.value)) return
  const api = liveDocumentApi.value
  if (api) {
    const before = captureInputSession(source)
    if (!before?.noteTable || !sameDocumentNoteTableFocus(before.noteTable, focus) || !api.clearNoteFocus()) return
    if (api !== liveDocumentApi.value || api.isDisposed || api.getModelRevision() !== before.modelRevision
      || !documentNoteClearCurrent(before, api.getInputState())) return
  }
  if (source !== model.value || !inputStateActive.value || !sameDocumentNoteTableFocus(focus, noteTableFocus.value)) return
  releaseNoteObjectView(true)
  acknowledge()
}
const tableInputCleared = computed(() => !!noteTableFocus.value || !!clearedTableInput.value && clearedTableInput.value === selection.value)
const layout = shallowRef<DocumentLayout>(emptyLayout())
const tocLayoutPublication = shallowRef<DocumentTocLayoutPublication>()
const tocLayoutSnapshot = shallowRef<DocumentTocLayoutSnapshot>()
const tocLayoutListeners = new Set<() => void>()
let tocLayoutHandle: DocumentTocLayoutHandle | undefined
let tocDialogEditorHandle: DocumentTocDialogEditorHandle | undefined
let tocLayoutApi: FDocument | undefined
const layoutSource = shallowRef<DocumentModel>()
const editingHost = shallowRef<DocumentAuxiliaryBlockHost>()
// selection remains the last real text position while the canvas owns object focus.
const noteObjectFocus = shallowRef<DocumentNoteObjectFocus>()
const returnBodySelection = shallowRef<DocumentSelection>()
interface DocumentBlockHostInspectionState {
  host: DocumentAuxiliaryBlockHost; documentId: string | undefined; scroll?: DocumentScrollOffset; zoom: number; stored?: true
}
const blockHostInspection = shallowRef<DocumentBlockHostInspectionState>()
const inspectionLayout = shallowRef<DocumentLayout>(emptyLayout())
const inspectionLayoutSource = shallowRef<DocumentModel>()
const inspectionCaption = computed(() => {
  const host = blockHostInspection.value?.host
  if (!host) return ''
  if (host.kind === DocHostKind.Story) return host.story.toLowerCase().includes('header') ? '页眉内容' : '页脚内容'
  const kind = host.noteKind === DocNoteKind.Footnote ? '脚注' : '尾注'
  return host.kind === DocHostKind.Note ? `${kind}内容` : `${kind}${({ separator: '分隔符', continuationSeparator: '续页分隔符', continuationNotice: '续页提示' })[host.decoration]}`
})
const editingModel = computed(() => editingHost.value ? (blockHostInspection.value ? documentModelForInspectionBlockHost : documentModelForBlockHost)(model.value, editingHost.value) : model.value)
const editingLayout = computed(() => documentLayoutForBlockHost(blockHostInspection.value ? inspectionLayout.value : layout.value, editingHost.value))
const editingLayoutSource = computed(() => blockHostInspection.value ? inspectionLayoutSource.value : layoutSource.value)
const canvasRef = ref<InstanceType<typeof DocumentCanvasViewport> | null>(null)
const activeTab = ref('home')
const { token: inheritedDocumentThemeToken } = theme.useToken()
const themeToken = computed(() => workbenchThemeService.value
  ? theme.getDesignToken(componentTheme.value) : inheritedDocumentThemeToken.value)
const workbenchStyle = computed(() => ({
  '--document-text': themeToken.value.colorText,
  '--document-secondary-text': themeToken.value.colorTextSecondary,
  '--document-background': themeToken.value.colorBgLayout,
  '--document-surface': themeToken.value.colorBgContainer,
  '--document-border': themeToken.value.colorBorder,
  '--document-secondary-border': themeToken.value.colorBorderSecondary,
  '--document-primary': themeToken.value.colorPrimary,
  '--document-error': themeToken.value.colorError,
  '--document-info-text': themeToken.value.colorInfoText,
  '--document-info-background': themeToken.value.colorInfoBg,
  '--document-info-border': themeToken.value.colorInfoBorder,
  '--document-shadow': themeToken.value.boxShadowSecondary,
  '--document-font-family': themeToken.value.fontFamily,
  '--document-font-size': `${themeToken.value.fontSize}px`,
  '--document-line-height': themeToken.value.lineHeight,
}))
const colorMemory = shallowRef<DocumentColorMemory>({})
const fontSizeNotation = ref<'named' | 'numeric'>('named')
// getActivePinia() may refer to a different, already disposed Studio after a
// document is reopened. Only inherit stores owned by this Studio or Vue app.
const inheritedCharacterPinia = props.studio?.pinia ?? getCurrentInstance()?.appContext.config.globalProperties.$pinia
const documentPreferencePinia = inheritedCharacterPinia ?? createPinia()
const standaloneCharacterPreferences = useDocumentCharacterPreferencesStore(documentPreferencePinia)
const signatureLibrary = useDocumentSignatureLibraryStore(documentPreferencePinia)
const characterPreferences = computed(() => liveDocumentApi.value?.getCharacterPreferences() ?? standaloneCharacterPreferences)
const documentTitle = ref(props.fileName || '无标题文档')
const displayPreference = useWorkbenchDisplay()
const chrome = computed(() => {
  const chrome = workbenchVisibility(displayPreference?.value.chrome ?? 'full'), extensions = menuExtensions.value
  return { ...chrome, header: chrome.header && extensions?.isUIVisible('header') !== false && extensions?.isUIVisible('header-menu') !== false,
    toolbar: chrome.toolbar && extensions?.isUIVisible('toolbar') !== false, footer: chrome.footer && extensions?.isUIVisible('footer') !== false,
    leftSidebar: chrome.leftSidebar && extensions?.isUIVisible('left-sidebar') !== false }
})
const zoom = ref<number>(100)
watch(() => displayPreference?.value.zoom, value => { if (value !== undefined) setZoom(value) })
const paperSize = ref<DocumentPaperSize>('A4')
const orientation = ref<'portrait' | 'landscape'>('portrait')
const outlineOverride = ref<boolean>()
const showOutline = computed({ get: () => documentOutlineEnabled(model.value, outlineOverride.value ?? props.showOutline), set: (value: boolean) => { outlineOverride.value = value } })
const isFocusMode = ref(false)
const isFullscreen = ref(false)
let fullscreenRequest = 0
const workbenchRef = ref<HTMLElement | null>(null)
const fullscreenDocument = shallowRef<Document>()
const workbenchWidth = ref(1440)
const visibleBlockId = ref<string>()
// A virtual document title has no paragraph address. null pins it until the
// next manual scroll or selection; undefined follows the visible paragraph.
const outlineNavigationTarget = ref<string | null>()
const outlineOwnerVersion = ref(0)
const outlineMode = computed(() => documentOutlinePlacement({ availableWidth: workbenchWidth.value, pageWidth: model.value.page.width, zoom: zoom.value }))
const outlineParagraphBounds = computed(() => layoutSource.value === model.value
  ? documentOutlineParagraphBounds(model.value, layout.value.lines, layout.value.pageLayoutType === 'horizontal') : [])
const searchStore = useDocumentSearchStore(documentPreferencePinia)
const searchPreferences = computed(() => searchStore.read(model.value.id ?? 'standalone'))
function searchPreference<K extends keyof DocumentSearchPreferences>(key: K) {
  return computed({ get: () => searchPreferences.value[key], set: (value: DocumentSearchPreferences[K]) => searchStore.update(model.value.id ?? 'standalone', { [key]: value }) })
}
const showFind = searchPreference('open'), searchText = searchPreference('query'), replaceText = searchPreference('replacement')
const searchCaseSensitive = searchPreference('caseSensitive'), searchWholeWord = searchPreference('wholeWord'), searchInSelection = searchPreference('inSelection'), searchScope = searchPreference('scope')
const searchPanelRef = ref<InstanceType<typeof DocumentFindReplacePanel>>()
const searchInputComposing = ref(false), replaceRevealed = ref(false)
watch([() => model.value.id, liveDocumentApi], () => { replaceRevealed.value = false }, { flush: 'sync' })
const searchFeedback = shallowRef<Pick<DocumentSearchReplaceResult, 'success' | 'failure'>>()
const searchActionError = ref('')
const searchBusy = ref(false), searchProgress = ref<number>(), searchStatus = ref('')
const documentSearchCompute = new DocumentTextSearchComputeService(() => liveDocumentApi.value?.createAuxiliaryWorker('documentSearch')
  ?? props.studio?.createAuxiliaryWorker('documentSearch', model.value.id)
  ?? new Worker(new URL('../features/document/compute/document-text-search.worker.ts', import.meta.url), { type: 'module', name: 'office-document-search' }))
// Facade input publications may be synchronous; selecting a search hit must scroll, not focus the editor.
let searchPanelDispatch = false
function fromSearchPanel(action: () => void) {
  const previous = searchPanelDispatch
  try { searchPanelDispatch = true; action() } finally { searchPanelDispatch = previous }
}
let searchEpoch = 0, searchAbort: AbortController | undefined, searchSchedule: ReturnType<typeof setTimeout> | undefined
const searchScopeSelection = shallowRef<DocumentSelection>()
const searchSelectionHost = shallowRef<DocumentAuxiliaryBlockHost>()
watch(searchInSelection, (enabled) => {
  searchScopeSelection.value = enabled && !selectionCollapsed(selection.value)
    ? cloneDocumentSelection(selection.value)
    : undefined
  searchSelectionHost.value = enabled && editingHost.value ? { ...editingHost.value } : undefined
  if (enabled) searchScope.value = 'current'
}, { flush: 'sync' })
watch(searchScope, value => { if (value !== 'current') searchInSelection.value = false })
watch([searchText, searchCaseSensitive, searchWholeWord, searchScope, searchInSelection], () => { searchFeedback.value = undefined; searchActionError.value = '' })
watch([liveDocumentApi, () => model.value.id], () => {
  searchScopeSelection.value = undefined
  searchSelectionHost.value = undefined
}, { flush: 'sync' })
const searchHost = computed(() => searchInSelection.value ? searchSelectionHost.value : editingHost.value)
const searchResult = shallowRef<{ matches: DocumentContentSearchMatch[]; error: string }>({ matches: [], error: '' })
const searchMatches = computed(() => searchResult.value.matches)
const searchDisabled = computed(() => !!noteTableFocus.value || !!noteObjectFocus.value || !canViewDocument.value || !inputStateActive.value || documentInputComposing.value || imageOverlayActive.value || legacyStoryActive.value)
const canReplaceCurrentSearch = computed(() => !searchDisabled.value && !searchBusy.value && !searchInputComposing.value && !!searchMatches.value[currentSearchMatchIndex()]?.replaceable)
const canReplaceAllSearch = computed(() => !searchDisabled.value && !searchBusy.value && !searchInputComposing.value && searchMatches.value.some(match => match.replaceable))
const activePageIndex = ref(0)
const standalonePendingMarks = shallowRef<RunPatch>({})
let modelReceived = false
const inputStateActive = ref(true)
const freehandCommands = freehandRibbonCommands('doc'), freehandTool = ref<FreehandTool>('select')
const freehandStyles = shallowRef(defaultFreehandStyles())
let inputStateEpoch = 0
const inputStateVersion = ref(0)
const storyActionVersion = ref(0)
let applyingInputState = false
let applyingOpenFieldCache = false
let applyingPageSetup = false
let applyingHeaderFooterOperation = false
const pendingMarks = computed<RunPatch>(() => {
  void inputStateVersion.value
  return liveDocumentApi.value
    ? liveDocumentApi.value.id === model.value.id ? liveDocumentApi.value.getInputMarks(selection.value, currentStoryRange.value, editingHost.value) : {}
    : standalonePendingMarks.value
})
const modalOpen = ref(false)
const modalKind = ref<'image' | 'link'>('image')
const modalValue = ref('')
const modalLabel = ref('')
const insertModalFormId = useId()
const insertModalFormModel = computed(() => ({ label: modalLabel.value, value: modalValue.value }))
const modalError = ref('')
const hyperlinkDialog = shallowRef<{ target: StructureDialogTarget; link?: DocumentHyperlink }>()
let pendingHyperlinkFocus: StructureDialogTarget | undefined
const bookmarkPanelOpen = ref(false), bookmarkIncludeHidden = ref(false), bookmarkPanelComposing = ref(false), bookmarkPanelError = ref('')
const bookmarkPanelTarget = shallowRef<StructureDialogTarget>()
let bookmarkClosingTarget: StructureDialogTarget | undefined
const hyperlinkInfoTarget = shallowRef<{ target: StructureDialogTarget; link: DocumentHyperlink; host?: DocumentAuxiliaryBlockHost;
  params: Record<string, unknown>; fromHover: boolean }>()
const hyperlinkInfoError = ref(''), hyperlinkInfoCopying = ref(false)
let hyperlinkInfoHideTimer: ReturnType<typeof setTimeout> | undefined
const canvasHyperlinkInfo = computed<DocumentCanvasHyperlinkInfo | undefined>(() => {
  const info = hyperlinkInfoTarget.value
  if (!info || !structureTargetCurrent(info.target)) return undefined
  const scoped = info.host ? documentModelForBlockHost(model.value, info.host) : model.value
  const state = documentHyperlinkSelectionState(scoped, info.link.selection, permissionContext.value)
  return { link: info.link, host: info.host, disabled: !structureTargetCurrent(info.target), editable: state.available,
    reason: state.reason, error: hyperlinkInfoError.value, copying: hyperlinkInfoCopying.value }
})
const bookmarkItems = computed(() => bookmarkPanelOpen.value ? visibleDocumentBookmarks(model.value, permissionContext.value, bookmarkIncludeHidden.value) : [])
const bookmarkEditableIds = computed(() => bookmarkItems.value.filter(bookmark => documentBookmarkMutationCapability(model.value, bookmark.id, permissionContext.value).available).map(bookmark => bookmark.id))
const bookmarkSelectionState = computed(() => documentBookmarkSelectionCapability(model.value,
  { range: paragraphContext.value.selection, rangeHost: paragraphContext.value.host }, permissionContext.value))
const bookmarkPanelCurrent = computed(() => !!bookmarkPanelTarget.value && structureTargetCurrent(bookmarkPanelTarget.value))
const pictureImageBusy = ref(false)
const insertModalComposing = ref(false)
const imageOverlayActive = ref(false)
const tableInsertOpen = ref(false)
const tableFloatingToolbarOpen = ref(false)
const tableColors = shallowRef<{ background?: string; border?: string }>({})
interface NoteTableDialogTarget { focus: DocumentNoteTableFocus; current(): boolean }
let noteTableClosingTarget: NoteTableDialogTarget | undefined
const tableProperties = shallowRef<{ noteTarget?: NoteTableDialogTarget; open: boolean; tableId: string; range: DocumentTableCellRange; kind: DocumentTablePropertiesKind;
  host?: DocumentAuxiliaryBlockHost; type?: 'text' | 'number' | 'date' | 'checkbox' | 'dropdown'; target?: StructureDialogTarget }>()
let tablePropertiesClosingTarget: StructureDialogTarget | undefined
const notice = ref('')
interface DocumentContextTarget {
  listMarker?: { point: DocumentPoint; mode: DocumentListMarkerMode }
  structuredTarget?: DocumentStructuredCanvasTarget
  tableId?: string
  spellingPoint?: DocumentPoint
  noteMarker?: Extract<DocumentNoteMutationRequest, { type: 'edit-body-marker' }>
  fieldRequest: { source: DocumentModel; story?: DocumentStoryRange; host?: DocumentAuxiliaryBlockHost; bodySelection?: DocumentSelection; requestScope: number }
}
const documentContextMenu = shallowRef<DocumentContextTarget & { left: number; top: number; menuHeight: number }>()
const documentContextPopup = ref<HTMLElement>()
const noteTableContext = shallowRef<{ left: number; top: number; current: () => boolean }>()
const featureSearchTarget = shallowRef<DocumentContextTarget>()
const contentControlPanelOpen = ref(false)
const contentControlPropertiesTarget = shallowRef<{ controlId: string; target: StructureDialogTarget }>()
const contentControlGlossary = computed(() => contentControlPanelOpen.value ? documentGlossaryEntries(model.value) : [])
let contentControlPropertiesClosingTarget: StructureDialogTarget | undefined
const activeContentControlId = ref<string>()
const activeContentControlPopupMode = ref<DocumentContentControlPopupMode>('value')
type DocumentPictureReplacementRequest = DocumentContentControlSelectionRequest & { api: FDocument; userId: string }
const pictureReplacementRequest = shallowRef<DocumentPictureReplacementRequest>()
let pendingPictureFocus: DocumentContentControlFocusToken | undefined
const selectedContentControl = computed(() => selectedDocumentContentControlForSelection(editingModel.value, selection.value, activeContentControlId.value, model.value))
const selectedContentControlId = computed(() => selectedContentControl.value?.id)
const pageSettingsOpen = ref(false)
const pageSettingsError = ref('')
const pageSettingsTarget = shallowRef<{ unitId: string | undefined; api?: FDocument; adapter?: DocumentFieldCacheAdapter; historyGeneration?: number }>()
let pageSettingsClosingFocus: (() => void) | undefined
const headerFooterPanelOpen = ref(false)
const headerFooterRibbonVisible = ref(false)
const headerFooterEditorOwner = shallowRef<DocumentHeaderFooterEditorHandle>()
const storyLocation = ref<StoryLocation>()
const legacyStoryActive = computed(() => !!storyLocation.value && !editingHost.value)
const storySelection = shallowRef({ start: 0, end: 0 })
const storyComposing = ref(false)
let storyOptionsPendingEpoch: number | undefined
const previousStoryTab = ref('home')
const storyPage = computed(() => {
  const page = storyLocation.value && layout.value.pageHeaderFooters[storyLocation.value.page]
  return page && !page.isParityBlank ? page : undefined
})
const headerFooterSectionId = computed(() => editingHost.value?.kind === DocHostKind.Story ? editingHost.value.sectionId
  : storyPage.value?.sectionId ?? sectionIdForBlock(model.value, returnBodySelection.value?.focus.blockId ?? selection.value.focus.blockId))
const storyKey = computed(() => editingHost.value?.kind === DocHostKind.Story ? editingHost.value.story
  : storyLocation.value?.area === 'footer' ? storyPage.value?.footerStory : storyPage.value?.headerStory)
const storySection = computed(() => resolveSectionHeaderFooter(model.value, headerFooterSectionId.value))
const storyLinkedToPrevious = computed(() => !!storyKey.value && sectionStoryLinkedToPrevious(storySection.value, storyKey.value))
const storyValue = computed(() => storyKey.value && storyBuffer(storySection.value, storyKey.value).value)
const paragraphSettingsPanelOpen = ref(false)
const sectionSettingsPanelOpen = ref(false)
const paragraphContext = computed(() => {
  const range = currentStoryRange.value
  if (!range) return { model: editingModel.value, selection: selection.value, host: editingHost.value }
  const host = { kind: 'story' as const, sectionId: range.sectionId, story: range.story }
  return { model: documentModelForBlockHost(model.value, host),
    selection: documentBlockHostSelectionFromLegacyRange(model.value, range.sectionId, range.story, range.start, range.end), host }
})
const hyperlinkState = computed(() => {
  const state = documentHyperlinkSelectionState(paragraphContext.value.model, paragraphContext.value.selection, permissionContext.value)
  if (!inputStateActive.value || documentInputComposing.value) return { ...state, available: false, reason: t('document.hyperlink.finish-input', '请先完成当前输入。') }
  if (paragraphContext.value.host?.kind === DocHostKind.Story && (!canEditStory.value || storyLinkedToPrevious.value)) {
    return { ...state, available: false, reason: t('document.hyperlink.story-unavailable', '当前页眉或页脚不能编辑链接。') }
  }
  return state
})
const activeParagraphPoint = computed(() => paragraphContext.value.selection.tableSelection
  ? documentTableSelectedTextTargets(paragraphContext.value.model, paragraphContext.value.selection.tableSelection)[0]
  : orderedSelection(paragraphContext.value.model, paragraphContext.value.selection).start)
const activeParagraphBlock = computed(() => {
  const point = activeParagraphPoint.value
  return point && blockAtPoint(paragraphContext.value.model, point)
})
const paragraphSettingsStyle = computed(() => documentParagraphSettingsStyle({ ...activeParagraphBlock.value?.style,
  ...documentParagraphPagination(activeParagraphBlock.value?.style ?? {}, paragraphContext.value.model) }))
const paragraphSettingsFontSize = computed(() => activeParagraphBlock.value?.runs[0]?.fontSize ?? 11)
const paragraphSettingsSelectionKey = computed(() => `${model.value.id}:${paragraphContext.value.host ? documentBlockHostId(paragraphContext.value.host) : 'body'}:${JSON.stringify(paragraphContext.value.selection)}`)
// A size dialog belongs to the document, host and caret at which it was opened.
watch(tableInsertOpen, (open, _, cleanup) => {
  if (open) cleanup(watch([liveDocumentApi, paragraphSettingsSelectionKey], () => { tableInsertOpen.value = false }, { flush: 'sync' }))
}, { flush: 'sync' })
const paragraphSettingsLineMetrics = computed<DocumentParagraphLineMetrics | undefined>(() => {
  const point = activeParagraphPoint.value
  const line = point && editingLayout.value.lines.find(candidate => sameTarget(candidate.target, point))
  return line?.glyphLineHeight === undefined ? undefined : { glyphLineHeight: line.glyphLineHeight, renderedLineHeight: line.height }
})
const activeSectionSetup = computed(() => documentSectionSetup(model.value, headerFooterSectionId.value))
const sectionOptions = computed(() => documentSectionIds(model.value).map((value, index) => ({ value, label: `#${index + 1}` })))
const pageMode = computed<DocumentPageMode>(() => documentOutlineEnabled(model.value) ? 'modern' : 'traditional')
const codeBlockPanelOpen = ref(false)
interface StructureDialogTarget {
  unitId: string
  source: DocumentModel
  api?: FDocument
  userId?: string
  revision?: number
  historyGeneration?: number
  inputGeneration?: number
  passiveHover?: true
  standaloneSnapshot?: string
  standaloneEpoch?: number
  standaloneParentSource?: DocumentModel | string
  selection: DocumentSelection
  host?: DocumentAuxiliaryBlockHost
}
const codeDialogTarget = shallowRef<StructureDialogTarget>()
const codeDialogData = shallowRef<DocumentCodeBlockData>()
const codeDialogBlockId = ref<string>()
const codeDialogFocus = ref<'font' | 'language' | 'settings'>()
const codeDialogComposing = ref(false)
const structureDialog = shallowRef<{ open: boolean; kind: 'quote' | 'callout' | 'columns'; block?: DocumentBlock; target: StructureDialogTarget }>()
const latexPanelOpen = ref(false)
const latexPanelRef = ref<InstanceType<typeof DocumentLatexPanel>>()
const latexPopupOwner = shallowRef<DocumentLatexPopupEditorHandle>()
const latexEditorKey = ref(0)
const latexDialogSource = ref('')
let latexOpeningGeneration = 0
const latexComposing = ref(false)
const previousTabBeforeLatex = ref('home')
const latexDialogTarget = shallowRef<StructureDialogTarget>()
const latexDialogData = shallowRef<LatexFormula>()
const latexDialogRangeId = ref<string>()
const latexError = ref('')
const latexTargetCurrent = computed(() => !!latexDialogTarget.value && structureTargetCurrent(latexDialogTarget.value))
const latexReadOnly = computed(() => !latexTargetCurrent.value || !!liveDocumentApi.value && !latexPopupOwner.value?.isCurrent()
  || !documentLatexSelectionState(editingModel.value, selection.value, permissionContext.value).available)
let latexClosingTarget: StructureDialogTarget | undefined
const notesPanelOpen = ref(false)
const fontsPanelOpen = ref(false)
let fontsPanelOwner: { api?: FDocument; unitId: string; userId: string; workbench: HTMLElement | null } | undefined
const fontAssetsDisabled = computed(() => !inputStateActive.value || documentInputComposing.value
  || !documentPageSetupCommandState(model.value, permissionContext.value).allowed)
const notesError = ref('')
const noteSettings = shallowRef<{ open: boolean; kind: DocumentNoteKind; source: DocumentModel; selection: DocumentSelection; sectionId: string }>()
const noteNavigationMemory = new DocumentNoteNavigationMemory()
let noteUiVersion = 0
let notesClosingFocus: (() => void) | undefined, noteSettingsClosingFocus: (() => void) | undefined
watch([notesPanelOpen, noteSettings], () => { noteUiVersion++ }, { flush: 'sync' })
const permissionPanelOpen = ref(false)
const commentsPanelOpen = ref(false)
const commentFocusRequest = ref(0)
const documentDockWidth = ref(320), settingsDockWidth = ref(300)
const documentDockOpen = computed(() => paragraphSettingsPanelOpen.value || sectionSettingsPanelOpen.value || commentsPanelOpen.value)
const activeCommentId = ref('')
const commentDraftSelection = shallowRef<DocumentSelection>()
const commentDraftHost = shallowRef<DocumentAuxiliaryBlockHost>()
const commentDraftReference = ref('')
function clearCommentDraft() {
  commentDraftSelection.value = undefined
  commentDraftHost.value = undefined
  commentDraftReference.value = ''
}
watch([liveDocumentApi, () => model.value.id], () => {
  commentsPanelOpen.value = false
  activeCommentId.value = ''
  clearCommentDraft()
}, { flush: 'sync' })
watch(commentsPanelOpen, open => { if (!open) clearCommentDraft() }, { flush: 'sync' })
const permissionContext = computed(() => ({
  documentId: model.value.id ?? '',
  userId: liveDocumentApi.value?.getCurrentUserId() ?? props.permissionUserId,
  oformRoles: liveDocumentApi.value?.getDocumentFormRoles(),
  permissionAdminUserId: props.permissionAdminUserId ?? liveDocumentApi.value?.getPermissionAdminUserId(),
  defaultAllow: props.permissionDefaultAllow,
  readOnly: props.studio?.isReadOnly === true,
}))
const permissionTargets = computed(() => documentPermissionTargetOptions(model.value, createRibbonTranslator(officeLocale.value, 'doc')))
const outlineItems = computed(() => buildDocumentOutline(model.value, { permission: permissionContext.value }))
const activeOutlineId = computed(() => activeOutlineIdForBlock(outlineItems.value, model.value,
  visibleBlockId.value ?? selection.value.focus.cellBlockId ?? selection.value.focus.blockId, outlineNavigationTarget.value === null))
const canViewDocument = computed(() => resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'view').allowed)
watch([canViewDocument, () => permissionContext.value.userId], ([allowed, user], [, previousUser]) => {
  if (!allowed || user !== previousUser) {
    showFind.value = false; searchFeedback.value = undefined; searchActionError.value = ''
    searchInSelection.value = false
    if (user !== previousUser) searchStore.release(model.value.id ?? 'standalone')
    commentsPanelOpen.value = false
    activeCommentId.value = ''
    clearCommentDraft()
  }
}, { flush: 'sync' })
const canManagePermissionRules = computed(() => canManageDocumentPermissions(permissionContext.value))
const visibleComments = computed<NonNullable<DocumentModel['comments']>>(() => {
  const source = model.value, rules = source.permissionRules ?? [], actor = permissionContext.value
  if (!canViewDocument.value) return {}
  const threads = source.comments ?? {}
  if (!rules.some(rule => rule.action === 'view' && rule.scope !== 'document')) return threads
  return Object.fromEntries(Object.entries(threads).filter(([, thread]) =>
    resolveDocumentPermission(rules, actor, 'view', thread.anchor.flatMap(a => permissionTargetsForBlock(source, a.blockId))).allowed))
})
const canComment = computed(() => !permissionContext.value.readOnly && nativeDocumentProtectionAllows(model.value, 'comment')
  && canViewDocument.value && resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'comment').allowed)
const documentInputComposing = computed(() => storyComposing.value || canvasRef.value?.isBodyComposing() === true)
const spelling = useDocumentSpelling({
  documentApi: () => liveDocumentApi.value?.id === model.value.id ? liveDocumentApi.value : undefined,
  model: () => model.value, host: () => editingHost.value,
  active: () => inputStateActive.value && !legacyStoryActive.value,
  editable: () => !permissionContext.value.readOnly && !documentInputComposing.value,
  locate: (next, host) => { activateSearchSelection(next, host) },
})
const { open: spellingOpen, matches: spellingMatches, panelProps: spellingPanelProps, panelEvents: spellingPanelEvents } = spelling
const mailMergePanelComposing = ref(false)
const mailMergePanel = ref<InstanceType<typeof DocumentMailMergePanel> | null>(null)
const mailMerge = useDocumentMailMerge({ studio: () => props.studio, api: () => liveDocumentApi.value,
  permission: () => permissionContext.value,
  model: () => model.value, selection: () => selection.value, host: () => editingHost.value,
  root: () => workbenchRef.value, panelRoot: () => mailMergePanel.value?.getFocusRoot(), inputEpoch: () => inputStateEpoch,
  composing: () => documentInputComposing.value, panelComposing: () => mailMergePanelComposing.value, focus: () => canvasRef.value?.focus(),
  select: (next, host) => { activateSearchSelection(next, host) } })
const { panelOpen: mailMergeOpen, selection: mailMergeSelection, host: mailMergeHost, previewModel: mailMergePreview,
  previewSelection: mailMergePreviewSelection, disabled: mailMergeDisabled, readOnly: mailMergeReadOnly,
  busy: mailMergeBusy, progress: mailMergeProgress, error: mailMergeError, downloads: mailMergeDownloads } = mailMerge

const documentReviewOpen = ref(false)
const documentReviewPanelComposing = ref(false)
let reviewUiVersion = 0, restoreReviewFocus: (() => void) | undefined
const documentReviewPanel = ref<InstanceType<typeof DocumentReviewPanel> | null>(null)
const documentReviewDisabled = computed(() => !liveDocumentApi.value || !canViewDocument.value || !inputStateActive.value
  || documentInputComposing.value || documentReviewPanelComposing.value || documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.review))
const documentReviewReadOnly = computed(() => permissionContext.value.readOnly
  || !resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'edit').allowed)
const reviewWritesDisabled = computed(() => documentReviewReadOnly.value || !nativeDocumentProtectionAllows(model.value, 'changeTracking'))
const documentReviewOnly = computed(() => isDocumentReviewOnly(model.value))
const documentReviewTracking = computed(() => documentReviewOnly.value
  || (liveDocumentApi.value?.getRevisionTrackingOverride() ?? documentRevisionState(model.value).tracking))
const documentReviewRevision = computed(() => {
  void model.value; void inputStateVersion.value
  return liveDocumentApi.value?.getModelRevision()
})
watch([() => model.value.id, () => props.studio, liveDocumentApi, inputStateActive, canViewDocument, () => permissionContext.value.userId], () => {
  reviewUiVersion++; restoreReviewFocus = undefined; documentReviewPanelComposing.value = false; documentReviewOpen.value = false
}, { flush: 'sync' })
function captureReviewPanelFocus(): (() => void) | undefined {
  const api = liveDocumentApi.value, source = model.value, studio = props.studio, root = workbenchRef.value, canvas = canvasRef.value
  if (!api || api.isDisposed || !root || !canvas) return
  const revision = api.getModelRevision(), history = api.getHistoryGeneration(), session = api.getInputState()
  const epoch = inputStateEpoch, userId = permissionContext.value.userId, selected = cloneDocumentSelection(selection.value)
  const host = editingHost.value && cloneModel(editingHost.value), focused = root.ownerDocument.activeElement
  return () => {
    try {
      const latest = api.getInputState(), currentFocus = root.ownerDocument.activeElement
      if (documentReviewOpen.value || documentReviewDisabled.value || api.isDisposed || api !== liveDocumentApi.value
        || source !== model.value || studio !== props.studio || root !== workbenchRef.value || canvas !== canvasRef.value
        || epoch !== inputStateEpoch || userId !== permissionContext.value.userId || userId !== api.getCurrentUserId()
        || revision !== api.getModelRevision() || history !== api.getHistoryGeneration()
        || !sameDocumentBlockHost(host, editingHost.value) || JSON.stringify(selected) !== JSON.stringify(selection.value)
        || (!session ? !!latest : !latest || session.valid !== latest.valid || session.generation !== latest.generation
          || session.modelRevision !== latest.modelRevision || !sameDocumentInputLocation(session.location, latest.location))
        || currentFocus && currentFocus !== root.ownerDocument.body && currentFocus !== focused
          && currentFocus !== root.querySelector('[aria-label="文档文字输入"]')) return
      canvas.focus()
    } catch { /* Closing a revision drawer cannot focus a newer owner or input. */ }
  }
}
function closeReviewPanel(): boolean {
  if (!documentReviewOpen.value) return true
  if (documentReviewDisabled.value) return false
  reviewUiVersion++
  restoreReviewFocus = captureReviewPanelFocus()
  documentReviewOpen.value = false
  return true
}
function reviewPanelClosed() {
  const focus = restoreReviewFocus
  if (!focus || documentReviewOpen.value) return
  restoreReviewFocus = undefined
  scheduleInputFocus(focus)
}
function reviewRibbonOperation(request: DocumentWorkbenchUiRequest): boolean {
  const api = liveDocumentApi.value
  if (!api || documentReviewDisabled.value || !workbenchUiRequestCurrent(api, request)) return false
  const action = request.action ?? 'open'
  if (documentReviewActionRequiresWrite(action) && reviewWritesDisabled.value) return false
  request.assertCurrent()
  if (action === 'toggle') {
    reviewUiVersion++; restoreReviewFocus = undefined
    try { return api.setLocalRevisionTracking(!documentReviewTracking.value) }
    catch (error) {
      if (api === liveDocumentApi.value && request.source === model.value && request.userId === permissionContext.value.userId) {
        notify(error instanceof Error ? error.message : '未能改变修订跟踪设置。')
      }
      return false
    }
  }
  const version = ++reviewUiVersion, root = workbenchRef.value
  restoreReviewFocus = undefined
  documentReviewOpen.value = true
  void nextTick(() => {
    const assertCurrent = () => {
      if (version !== reviewUiVersion || root !== workbenchRef.value || !documentReviewOpen.value || documentReviewDisabled.value
        || !workbenchUiRequestCurrent(api, request) || documentReviewActionRequiresWrite(action) && reviewWritesDisabled.value) {
        throw new RangeError('审阅动作的文档、选区、参数或界面宿主已改变。')
      }
      request.assertCurrent()
    }
    try { assertCurrent(); documentReviewPanel.value?.invoke(action, assertCurrent) }
    catch { /* Superseded or invalidated actions must not run in the current drawer. */ }
  })
  return true
}

const watermarkEditor = useDocumentWatermarkEditor({ model: () => model.value, api: () => liveDocumentApi.value, permission: () => permissionContext.value,
  layout: () => layoutSource.value === model.value ? layout.value : undefined,
  composing: () => !inputStateActive.value || documentInputComposing.value, user: () => watermarkUser.value, pageIndex: () => activePageIndex.value,
  apply: watermark => {
    const feedback = { selectionCurrent: true, error: undefined as string | undefined }
    if (!execute({ id: DOCUMENT_WATERMARK_COMMAND, watermark }, false, feedback)) throw new Error(feedback.error ?? '当前文档无法应用作者水印。')
  }, focus: () => scheduleInputFocus(() => canvasRef.value?.focus()) })
const watermarkEditorDisabled = computed(() => !inputStateActive.value || documentInputComposing.value
  || !resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'view',
    (model.value.watermark?.rules ?? []).flatMap(rule => documentWatermarkRuleTargets(model.value, rule))).allowed)
const printEditor = useDocumentPrintEditor({ model: () => model.value, drawingInstances: refs => canvasRef.value?.captureDrawingInstances(refs), listSelectionRanges: () => activeListSelection.value?.ranges,
  selection: () => paragraphContext.value, api: () => liveDocumentApi.value, permission: () => permissionContext.value,
  drawings: () => selectedDrawingRefs.value.length ? selectedDrawingRefs.value : selectedShapeId.value
    ? [{ kind: 'shape' as const, id: selectedShapeId.value }] : selectedImageIds.value.map(id => ({ kind: 'image' as const, id })),
  composing: () => !inputStateActive.value || documentInputComposing.value, user: () => watermarkUser.value, instance: () => effectiveWatermark.value,
  pageIndex: () => activePageIndex.value, pageCount: () => pages.value.length, focus: () => scheduleInputFocus(() => canvasRef.value?.focus()), chartThemes: () => chartThemes.value })
const outlineToggleDisabled = computed(() => !inputStateActive.value || documentInputComposing.value || !canViewDocument.value || !chrome.value.leftSidebar
  || documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.outline))
const focusToggleDisabled = computed(() => !inputStateActive.value || documentInputComposing.value || !canViewDocument.value
  || documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.focus))
const fullscreenToggleDisabled = computed(() => !inputStateActive.value || documentInputComposing.value || !canViewDocument.value
  || documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.fullscreen) || !workbenchRef.value
  || (workbenchRef.value.ownerDocument.fullscreenElement
    ? typeof workbenchRef.value.ownerDocument.exitFullscreen !== 'function' : typeof workbenchRef.value.requestFullscreen !== 'function'))
const printDisabled = computed(() => !printEditor.canOpen())
const permissionPanelDisabled = computed(() => !inputStateActive.value || documentInputComposing.value
  || !resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'view').allowed)
watch(permissionPanelDisabled, disabled => { if (disabled) permissionPanelOpen.value = false })
const pageSettingsDisabled = computed(() => !inputStateActive.value || documentInputComposing.value || documentCommandLocked('docs.command.page-setup')
  || !documentPageSetupCommandState(model.value, permissionContext.value).allowed)
const zoomOwner = computed(() => [liveDocumentApi.value, props.studio, model.value.id, permissionContext.value.userId])
const zoomDisabled = computed(() => !inputStateActive.value || documentInputComposing.value
  || !!(liveDocumentApi.value?.getCommandDisabledReasons('doc.operation.set-zoom-ratio')
    ?? props.studio?.getCommandDisabledReasons('doc.operation.set-zoom-ratio', model.value.id))?.length
  || !resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'view').allowed)
// After explicit blur, the last body selection is only a return address.
// Object focus still supplies a real segment for previous/next navigation.
const noteNavigationInactive = computed(() => !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value
  || tableInputCleared.value && !noteTableFocus.value && !noteObjectFocus.value)
const noteInsertState = computed(() => documentNoteInsertState(model.value, selection.value, {
  permission: permissionContext.value, host: editingHost.value,
  disabled: noteNavigationInactive.value,
}))
const noteAdjacent = computed(() => {
  if (noteNavigationInactive.value) return { footnote: {}, endnote: {} } as Record<DocumentNoteKind, { previous?: string; next?: string }>
  const position = { selection: selection.value, host: editingHost.value }
  return Object.fromEntries(DOCUMENT_NOTE_KINDS.map(kind => [kind, {
    previous: adjacentDocumentNote(model.value, kind, 'previous', position, noteNavigationMemory),
    next: adjacentDocumentNote(model.value, kind, 'next', position, noteNavigationMemory),
  }])) as Record<DocumentNoteKind, { previous?: string; next?: string }>
})
watch([model, selection, editingHost], () => {
  if (!legacyStoryActive.value && (!tableInputCleared.value || editingHost.value?.kind === DocHostKind.Note)) noteNavigationMemory.observe(model.value, { selection: selection.value, host: editingHost.value })
}, { immediate: true, flush: 'sync' })
const canRefreshFields = computed(() => !documentInputComposing.value && canRefreshDocumentStoryFields(model.value, permissionContext.value))
const fieldCacheState = computed(() => props.fieldCacheAdapter?.getState())
const fieldOpenHistoryGeneration = computed(() => {
  void inputStateVersion.value
  return liveDocumentApi.value
    ? liveDocumentApi.value.id === model.value.id ? liveDocumentApi.value.getHistoryGeneration() : undefined
    : fieldCacheState.value?.unitId === model.value.id ? fieldCacheState.value?.historyGeneration : undefined
})
watch([() => model.value.id, liveDocumentApi, () => props.studio, fieldOpenHistoryGeneration, canViewDocument,
  () => permissionContext.value.userId], () => {
  // Reopening a snapshot can reuse both the unit id and paragraph ids.
  outlineOwnerVersion.value++
  visibleBlockId.value = undefined
  outlineNavigationTarget.value = undefined
}, { flush: 'sync' })
watch([() => liveDocumentApi.value, () => props.fieldCacheAdapter, () => model.value.id, fieldOpenHistoryGeneration], () => {
  if (pageSettingsOpen.value && !pageSettingsTargetCurrent()) setPageSettingsOpen(false, false)
}, { flush: 'sync' })
function commentRangeVisible(range: DocumentSelection) {
  return resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'view',
    permissionTargetsForSelection(editingModel.value, range)).allowed
}
const canSubmitComment = computed(() => inputStateActive.value && !documentInputComposing.value && canComment.value
  && !!commentDraftSelection.value && sameDocumentBlockHost(commentDraftHost.value, editingHost.value) && commentRangeVisible(commentDraftSelection.value))
const canCreateComment = computed(() => {
  if (!inputStateActive.value || documentInputComposing.value || legacyStoryActive.value || editingHost.value?.kind === DocHostKind.Story || !canComment.value || selectionCollapsed(selection.value)
    || !commentRangeVisible(selection.value)) return false
  try { return documentCommentAnchorsForSelection(editingModel.value, selection.value).length > 0 }
  catch (error) { if (error instanceof RangeError || error instanceof TypeError) return false; throw error }
})
const deletableCommentIds = computed(() => Object.values(visibleComments.value)
  .filter(comment => canComment.value && comment.messages[0]?.authorId === permissionContext.value.userId)
  .map(comment => comment.id))
const activeTextBlock = computed(() => !selection.value.tableSelection && !legacyStoryActive.value ? blockAtPoint(editingModel.value, selection.value.focus) : undefined)
const activeStructuredBlock = computed(() => legacyStoryActive.value ? undefined : documentStructuredBlockAtSelection(editingModel.value, selection.value))
const selectionHasCode = computed(() => !legacyStoryActive.value && documentRibbonSelectionHasCode(editingModel.value, selection.value))
const activeCodeBlock = computed(() => legacyStoryActive.value ? undefined : documentStructuredBlockAtSelection(editingModel.value, selection.value, 'code') ?? activeTextBlock.value)
const activeCodeBlockData = computed(() => activeCodeBlock.value && codeBlockData(activeCodeBlock.value))
const activeLatexFormula = computed(() => legacyStoryActive.value ? undefined : selectedLatexFormula(editingModel.value, selection.value))
const pages = computed(() => layout.value.pages)
const footerLocale = computed(() => officeLocale.value.replaceAll('_', '-'))
const footerSelection = computed(() => !editingHost.value && !legacyStoryActive.value && !selectionCollapsed(selection.value) ? selection.value : undefined)
const { statistics: footerDocumentStatistics, pending: footerDocumentStatisticsPending } = useDocumentFooterStatistics(() => chrome.value.footer && inputStateActive.value && canViewDocument.value
  ? { model: model.value, locale: footerLocale.value, permission: permissionContext.value } : undefined)
const { statistics: footerSelectionStatistics, pending: footerSelectionStatisticsPending } = useDocumentFooterStatistics(() => chrome.value.footer && inputStateActive.value && canViewDocument.value && footerSelection.value
  ? { model: model.value, locale: footerLocale.value, selection: footerSelection.value, permission: permissionContext.value } : undefined)
const footerStatisticsOpen = ref(false)
const footerCurrentPage = ref<number | null>(null)
let footerPageTimer: ReturnType<typeof setTimeout> | undefined
function clearFooterPageTimer() {
  if (footerPageTimer !== undefined) globalThis.clearTimeout(footerPageTimer)
  footerPageTimer = undefined
}
watch([model, liveDocumentApi, workbenchRef, canvasRef, blockHostInspection, inputStateActive, canViewDocument, () => permissionContext.value.userId,
  () => props.pageLayoutType, () => props.pageMarginLeft, () => props.pageMarginTop, () => props.fitToWidth, () => props.container], () => {
  clearFooterPageTimer()
  footerCurrentPage.value = null
}, { flush: 'sync' })
watch(canvasRef, () => {
  // Layout/font generations belong to a Canvas instance, which may be rebuilt
  // while the document model stays the same.
  tocLayoutPublication.value = undefined
  tocLayoutSnapshot.value = undefined
  layoutSource.value = undefined
  inspectionLayoutSource.value = undefined
  for (const listener of tocLayoutListeners) listener()
}, { flush: 'sync' })
watch([() => model.value.id, liveDocumentApi, inputStateActive, canViewDocument, () => chrome.value.footer, () => permissionContext.value.userId], () => {
  footerStatisticsOpen.value = false
}, { flush: 'sync' })
onUnmounted(clearFooterPageTimer)
const footerLayoutPublication = computed(() => {
  const publication = tocLayoutPublication.value
  return inputStateActive.value && canViewDocument.value && publication?.source === model.value ? publication : undefined
})
const footerPhysicalStatistics = computed(() => {
  const publication = footerLayoutPublication.value
  if (footerStatisticsOpen.value && publication?.complete && publication.layout) {
    return documentPhysicalStatistics(publication.layout, model.value, footerSelection.value, permissionContext.value)
  }
  return undefined
})
const toolbarState = computed<DocumentToolbarState>(() => {
  const story = currentStoryRange.value
  if (story) return documentStoryToolbarState(model.value, story, pendingMarks.value)
  if (noteObjectFocus.value || legacyStoryActive.value || tableInputCleared.value) return { marks: {}, mixedMarks: [], paragraph: {}, hasSelection: false }
  return documentToolbarState(editingModel.value, selection.value, pendingMarks.value)
})
const tableRibbonContext = computed<DocumentTableRibbonContext>(() => {
  void storyActionVersion.value
  const focus = noteTableFocus.value
  const noteTable = focus && sameDocumentBlockHost(focus.host, editingHost.value)
    && resolveDocumentNoteTableFocus(model.value, focus, permissionContext.value)?.tableSelection
  const id = noteTable ? noteTable.tableId : toolbarState.value.table?.blockId, source = id && findDocumentBlock(editingModel.value, id), table = source && tableForBlock(source)
  const fragment = layoutSource.value === model.value ? editingLayout.value.tableFragments?.find(fragment => fragment.tableId === id && !fragment.repeatedHeader) : undefined
  const heights = fragment?.rows.map(row => row.contentHeight ?? row.height)
  const blocked = !!focus && (!noteTable || !nativeDocumentProtectionAllows(model.value, 'edit')
    || !resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'edit',
      documentNotePermissionTargets(model.value, focus.host.noteKind, focus.host.noteId)).allowed)
  return { model: editingModel.value, selection: selection.value, permission: permissionContext.value, mode: pageMode.value,
    ...(noteTable ? { noteTable } : {}),
    noteTableDisabled: blocked, composing: !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value || !!editingHost.value && storyLinkedToPrevious.value, floatingToolbarOpen: tableFloatingToolbarOpen.value,
    lastBackgroundColor: tableColors.value.background, lastBorderColor: tableColors.value.border,
    disabledUiCommands: Object.values(DOCUMENT_TABLE_UI_COMMANDS).filter(id => documentCommandLocked(id)),
    disabledCommands: DOCUMENT_TABLE_COMMAND_IDS.filter(id => documentCommandLocked(id)),
    ...(table && heights?.length === table.rows.length ? { measuredRowHeights: heights } : {}) }
})
const tableContextActions = computed(() => {
  const context = tableRibbonContext.value, note = context.noteTable
  const table = note ? { blockId: note.tableId, ...note.range } : toolbarState.value.table
  if (!table) return []
  const { blockId: tableId, startRow, endRow, startColumn, endColumn } = table
  const target = { tableId, range: { startRow, endRow, startColumn, endColumn } }
  const structure = documentTableContextMenuItems(createRibbonTranslator(officeLocale.value, 'doc')).map(menu => {
    const children = (menu.children ?? []).map(item => {
      const params = { ...target, ...(item.params as object) }
      const command = documentCommandFromRibbon(item.commandId ?? '', params)
      const state = context.noteTableDisabled ? { available: false, reason: '当前注释表格不可编辑' }
        : command && isDocumentTableCommand(command) ? note ? documentNoteTableCommandState(context.model, note, command, context.permission)
          : documentTableCommandState(context.model, context.selection, command, context.permission)
        : { available: false, reason: '表格命令无效' }
      return { ...item, params, disabled: !!context.composing || !state.available || !!item.commandId && context.disabledCommands?.includes(item.commandId), disabledReason: state.reason }
    })
    return { ...menu, children, disabled: children.every(child => child.disabled), group: 'table-structure' as const }
  })
  const ribbon = createDocumentTableRibbon(context)?.groups.flatMap(group => group.items) ?? []
  const options = ribbon.filter(item => (item.id === 'doc-table-title' || item.id === 'doc-table-header') && !item.hidden)
    .map(item => ({ ...item, group: 'table-options' as const }))
  const extra = ribbon.filter(item => !['doc-table-insert', 'doc-table-delete', 'doc-table-title', 'doc-table-header'].includes(item.id) && !item.hidden)
    .map(item => {
      if (!item.inlineComponent && item.type !== 'select') return item
      // A standard Menu entry opens the existing Ant properties form for cell styling.
      return { ...item, type: 'button' as const, inlineComponent: undefined, children: undefined, commandId: DOCUMENT_TABLE_UI_COMMANDS.properties,
        disabled: item.disabled || context.disabledUiCommands?.includes(DOCUMENT_TABLE_UI_COMMANDS.properties),
        params: { ...target, kind: item.id === 'doc-table-background' ? 'background' : 'border' } }
    })
  const tools = [...extra, ...documentTableExtraContextItems(context)].map(item => ({ ...item, group: 'table-tools' as const }))
  return [...structure, ...options, ...tools]
})
const selectedTocId = computed(() => !editingHost.value && !legacyStoryActive.value && supportsDocumentTableOfContents(model.value)
  ? documentTocIdForSelection(model.value, selection.value)
  : undefined)
const selectedTocOptions = computed(() => documentTocOptionsAtBlock(blockAtPoint(model.value, selection.value.focus)) ?? { ...DEFAULT_DOCUMENT_TOC_OPTIONS })
const previousTabBeforeToc = ref<string>()
const canEditContextSelection = computed(() => !noteTableFocus.value && !noteObjectFocus.value && resolveDocumentPermission(
  model.value.permissionRules ?? [], permissionContext.value, 'edit', permissionTargetsForSelection(editingModel.value, selection.value),
).allowed && !(editingHost.value?.kind === DocHostKind.Story && storyLinkedToPrevious.value))
const editingDisabled = computed(() => !inputStateActive.value || documentInputComposing.value
  || (legacyStoryActive.value ? !canEditStory.value || storyLinkedToPrevious.value : !canEditContextSelection.value))
function documentCommandLocked(command: string) {
  return !!(liveDocumentApi.value?.getCommandDisabledReasons(command) ?? props.studio?.getCommandDisabledReasons(command, model.value.id))?.length
}
const sectionSettingsVisible = computed(() => pageMode.value === 'traditional' && !editingHost.value && !legacyStoryActive.value
  && !selection.value.tableSelection && !!activeParagraphPoint.value && activeParagraphPoint.value.row == null)
const sectionSettingsEditable = computed(() => sectionSettingsVisible.value && inputStateActive.value && !documentInputComposing.value
  && canEditContextSelection.value && nativeDocumentProtectionAllows(model.value, 'edit') && !documentCommandLocked('doc.command.set-section-setup'))
watch(() => sectionSettingsPanelOpen.value && !sectionSettingsEditable.value, unavailable => { if (unavailable) sectionSettingsPanelOpen.value = false }, { flush: 'sync' })
const tableInsertionDisabled = computed(() => !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value
  || !selectionCollapsed(selection.value) || !canEditContextSelection.value || documentCommandLocked('doc.command.create-table'))
const contentControlInsertionLocked = computed(() => documentCommandLocked('doc.operation.insert-content-control')
  || documentCommandLocked('doc.command.add-content-control'))
const openTableInsertionDisabled = computed(() => tableInsertionDisabled.value || documentCommandLocked('doc.operation.create-table'))
const persistentHistoryState = computed(() => {
  const api = liveDocumentApi.value, studio = props.studio, unitId = model.value.id
  const available = !!unitId && (api?.id === unitId ? api.hasHistory() : !!studio && !studio.isDisposed && canOpenOfficeHistory(studio, unitId))
  const canOpen = available && (api?.id === unitId ? api.canOpenHistory() : !documentCommandLocked(OFFICE_HISTORY_COMMANDS.docs))
  const disabled = !canOpen || !inputStateActive.value || documentInputComposing.value || !canViewDocument.value
  const reason = (api?.getCommandDisabledReasons(OFFICE_HISTORY_COMMANDS.docs) ?? studio?.getCommandDisabledReasons(OFFICE_HISTORY_COMMANDS.docs, unitId))?.[0]?.message
  return { available, disabled, reason }
})
const codeInsertionDisabled = computed(() => editingDisabled.value || codeDialogComposing.value || !!paragraphContext.value.selection.tableSelection)
const flowBreakTargetDisabled = computed(() => !documentFlowBreakTarget(editingModel.value, selection.value).allowed)
const openEmbeddingTarget = ref<{ blockId: string; host?: DocumentAuxiliaryBlockHost }>()
function embeddingAtTarget(blockId: string, host?: DocumentAuxiliaryBlockHost) {
  let source = model.value
  try { if (host) source = documentModelForBlockHost(model.value, host) }
  catch { return undefined }
  const carrier = documentEmbeddedCarrier(source, blockId)
  if (!carrier || !resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'view',
    permissionTargetsForBlock(source, carrier.block.id)).allowed) return undefined
  return carrier.anchor
}
const documentEmbedding = computed(() => {
  const target = openEmbeddingTarget.value
  return target ? embeddingAtTarget(target.blockId, target.host) : undefined
})
const selectedEmbeddingBlock = computed(() => {
  if (legacyStoryActive.value) return undefined
  const block = blockAtPoint(editingModel.value, selection.value.focus)
  return block && embeddingAtTarget(block.id, editingHost.value) ? block : undefined
})
function openDocumentEmbedding(blockId: string, host?: DocumentAuxiliaryBlockHost): void {
  if (!inputStateActive.value || !props.studio || documentInputComposing.value) return
  const resolvedHost = host ?? documentEmbeddedCarrier(model.value, blockId)?.host
  if (!embeddingAtTarget(blockId, resolvedHost)) return
  canvasRef.value?.cancelInput(false)
  openEmbeddingTarget.value = { blockId, ...(resolvedHost ? { host: { ...resolvedHost } } : {}) }
}
function closeDocumentEmbedding(): void {
  openEmbeddingTarget.value = undefined
  if (inputStateActive.value) void nextTick(() => canvasRef.value?.focus())
}
watch(documentEmbedding, anchor => { if (!anchor) openEmbeddingTarget.value = undefined }, { flush: 'sync' })
watch(() => model.value.id, () => { openEmbeddingTarget.value = undefined }, { flush: 'sync' })
const currentStoryRange = computed<DocumentStoryRange | undefined>(() => legacyStoryActive.value && storyKey.value
  ? { sectionId: headerFooterSectionId.value, story: storyKey.value, ...clampDocumentTextRange(storyValue.value ?? '', storySelection.value) } : undefined)
watch([model, () => liveDocumentApi.value, currentStoryRange, editingHost, selection, pendingMarks], () => { storyActionVersion.value++ }, { flush: 'sync' })
const currentStorySelection = computed(() => currentStoryRange.value ?? storySelection.value)
const textFormattingState = computed(() => documentInputComposing.value ? { available: false, reason: '请先完成当前输入法输入。' }
  : currentStoryRange.value ? documentStoryTextFormattingState(model.value, currentStoryRange.value, permissionContext.value)
  : legacyStoryActive.value ? { available: false, reason: '当前页眉页脚片段不可用。' }
  : documentTextFormattingState(editingModel.value, selection.value, permissionContext.value))
const fontSizeFormattingState = computed(() => documentInputComposing.value ? { available: false, reason: '请先完成当前输入法输入。' }
  : currentStoryRange.value ? documentStoryFontSizeFormattingState(model.value, currentStoryRange.value, permissionContext.value)
  : legacyStoryActive.value ? { available: false, reason: '当前页眉页脚片段不可用。' }
  : documentFontSizeFormattingState(editingModel.value, selection.value, permissionContext.value))
const canSamplePainter = computed(() => inputStateActive.value && !documentInputComposing.value && !legacyStoryActive.value && canEditContextSelection.value)
const clearFormattingState = computed(() => !inputStateActive.value ? { available: false }
  : documentInputComposing.value ? { available: false, reason: '请先完成当前输入法输入。' }
  : documentClearFormattingState(currentStoryRange.value ? model.value : editingModel.value, selection.value, permissionContext.value, currentStoryRange.value))
const currentTocPageLocations = computed(() => tocLayoutPublication.value?.complete && tocLayoutPublication.value.source === model.value
  ? documentTocPageLocations(model.value, tocLayoutPublication.value.layout!) : {})
const currentTocPageNumbers = computed(() => tocLayoutPublication.value?.complete && tocLayoutPublication.value.source === model.value
  ? documentTocPageNumbers(tocLayoutPublication.value.layout!.headings, tocLayoutPublication.value.layout!.pages, currentTocPageLocations.value) : {})
const selectedTocActionStates = computed<Record<DocumentTocUpdateMode | 'delete', DocumentTocActionState>>(() => {
  const tocId = selectedTocId.value
  if (!tocId || documentInputComposing.value) {
    const unavailable = { available: false, reason: tocId ? '请先完成当前输入法输入。' : '请先选择目录。' }
    return { pageNumbersOnly: unavailable, all: unavailable, delete: unavailable }
  }
  if (!tocLayoutPublication.value?.complete || tocLayoutPublication.value.source !== model.value) {
    const pending = { available: false, reason: '目录更新正在等待当前文档的完整排版。' }
    return { pageNumbersOnly: pending, all: pending,
      delete: documentTocActionState(model.value, selection.value, tocId, 'delete', {}, permissionContext.value) }
  }
  return {
    pageNumbersOnly: documentTocActionState(model.value, selection.value, tocId, 'pageNumbersOnly', currentTocPageNumbers.value, permissionContext.value, currentTocPageLocations.value),
    all: documentTocActionState(model.value, selection.value, tocId, 'all', currentTocPageNumbers.value, permissionContext.value, currentTocPageLocations.value),
    delete: documentTocActionState(model.value, selection.value, tocId, 'delete', currentTocPageNumbers.value, permissionContext.value),
  }
})
const tocContextActionStates = computed<DocumentTocContextActionStates>(() => ({
  update: selectedTocActionStates.value.pageNumbersOnly.available || selectedTocActionStates.value.all.available
    ? { available: true } : { available: false, reason: selectedTocActionStates.value.pageNumbersOnly.reason ?? selectedTocActionStates.value.all.reason },
  delete: selectedTocActionStates.value.delete,
}))
const canEditSelectedToc = computed(() => tocContextActionStates.value.update.available)
const canInsertToc = computed(() => inputStateActive.value && !documentInputComposing.value && !editingHost.value && !legacyStoryActive.value
  && tocLayoutPublication.value?.complete === true && tocLayoutPublication.value.source === model.value
  && documentTocInsertionState(model.value, selection.value, permissionContext.value).available)
watch(selectedTocId, (tocId) => {
  if (tocId) {
    if (activeTab.value !== 'table-of-contents') previousTabBeforeToc.value = activeTab.value
    activeTab.value = 'table-of-contents'
  } else if (activeTab.value === 'table-of-contents') {
    activeTab.value = previousTabBeforeToc.value ?? 'home'
    previousTabBeforeToc.value = undefined
  }
})
const tocDialog = ref<{ open: boolean; mode: 'insert' | 'update'; insertMode: 'automatic' | 'custom'; tocId?: string; updateMode: DocumentTocUpdateMode }>({
  open: false,
  mode: 'insert',
  insertMode: 'custom',
  updateMode: 'pageNumbersOnly',
})
const tocDialogOptions = ref<DocumentTocOptions>({ ...DEFAULT_DOCUMENT_TOC_OPTIONS })
const tocDialogTarget = shallowRef<StructureDialogTarget>()
const tocDialogError = ref('')
let tocDialogClosingTarget: StructureDialogTarget | undefined
const tocDialogDisabled = computed(() => !tocDialogTarget.value || !structureTargetCurrent(tocDialogTarget.value)
  || (tocDialog.value.mode === 'insert' ? !canInsertToc.value : !canEditSelectedToc.value))
watch([() => liveDocumentApi.value, () => model.value.id, fieldOpenHistoryGeneration], () => {
  const target = tocDialogTarget.value
  if (tocDialog.value.open && target && (target.api !== liveDocumentApi.value || target.unitId !== (model.value.id ?? '')
    || target.api && target.historyGeneration !== target.api.getHistoryGeneration())) setTocDialogOpen(false, false)
}, { flush: 'sync' })
const baseContextMenuActions = computed(() => {
  const translate = createRibbonTranslator(officeLocale.value, 'doc')
  const story = currentStoryRange.value
  if (story) return [{
    id: 'doc-context-paragraph-settings', title: translate('doc.context.paragraph-settings', 'Paragraph settings'),
    commandId: 'sidebar.operation.doc-paragraph-setting-panel', params: undefined,
    disabled: paragraphFormattingDisabled.value || documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.paragraphSettings), group: 'layout' as const,
  }, ...(documentStoryRangeHasField(resolveSectionHeaderFooter(model.value, story.sectionId), story.story, story) ? [{
    id: 'doc-context-update-fields', title: translate('docs-ui.headerFooter.refreshFields', '更新字段'),
    commandId: 'doc.command.update-selected-fields', params: undefined,
    disabled: !canEditStory.value || storyLinkedToPrevious.value || storyComposing.value, group: 'format' as const,
  }] : [])]
  const pasteSpecialActions = DOCUMENT_PASTE_OPTIONS.map(({ value: mode, label }) => ({
    id: `doc-context-paste-special-${mode}`,
    title: translate(`doc.context.paste-special.${mode}`, label),
    commandId: 'doc.command.paste-special',
    params: { value: mode },
    disabled: !clipboardRibbonState.value.paste,
    group: 'paste-special' as const,
  }))
  const structuralTableSelection = selection.value.tableSelection
  const clearTable = structuralTableSelection && documentTableCommandState(editingModel.value, selection.value,
    { id: 'doc.command.table-set-range-text', tableId: structuralTableSelection.tableId, range: structuralTableSelection.range, mode: 'clear' }, permissionContext.value)
  const quickActions = [
    { id: 'doc-context-copy', title: translate('doc.context.copy', '复制'), commandId: 'doc.command.copy', params: undefined, disabled: !clipboardRibbonState.value.copy, group: 'quick' as const },
    { id: 'doc-context-cut', title: translate('doc.context.cut', '剪切'), commandId: 'doc.command.cut', params: undefined, disabled: !clipboardRibbonState.value.cut, group: 'quick' as const },
    { id: 'doc-context-paste', title: translate('doc.context.paste', '粘贴'), commandId: 'doc.command.paste', params: undefined, disabled: !clipboardRibbonState.value.paste, group: 'quick' as const },
    { id: 'doc-context-delete', title: toolbarState.value.table ? translate('doc.context.table-clear-content', '清除文本内容') : translate('doc.context.delete', '删除'),
      commandId: 'doc.command.delete', params: { direction: -1 }, disabled: !inputStateActive.value || documentInputComposing.value || !canEditContextSelection.value
        || documentCommandLocked('doc.command.delete') || (clearTable ? !clearTable.available || documentCommandLocked('doc.command.table-set-range-text') : !toolbarState.value.hasSelection),
      group: 'format' as const },
  ]
  const paragraphSettings = {
    id: 'doc-context-paragraph-settings', title: translate('doc.context.paragraph-settings', 'Paragraph settings'),
    commandId: 'sidebar.operation.doc-paragraph-setting-panel', params: undefined,
    disabled: paragraphFormattingDisabled.value || documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.paragraphSettings), group: 'layout' as const,
  }
  const layoutActions = toolbarState.value.table ? [] : [paragraphSettings]
  if (sectionSettingsVisible.value) layoutActions.push({
    id: 'doc-context-section-settings', title: translate('doc.context.section-settings', 'Section settings'),
    commandId: 'sidebar.operation.doc-section-setting-panel', params: undefined,
    disabled: !sectionSettingsEditable.value || documentCommandLocked('sidebar.operation.doc-section-setting-panel'), group: 'layout' as const,
  })
  const tocActions = selectedTocId.value
    ? documentTocContextMenuItems(selectedTocId.value, tocContextActionStates.value, translate).map(action => ({ ...action, group: 'layout' as const }))
    : []
  const fieldActions = documentBodySelectionHasField(editingModel.value, selection.value) ? [{
    id: 'doc-context-update-fields', title: translate('docs-ui.headerFooter.refreshFields', '更新字段'),
    commandId: 'doc.command.update-selected-fields', params: undefined,
    disabled: documentInputComposing.value || !canRefreshSelectedDocumentBodyFields(editingModel.value, selection.value, permissionContext.value), group: 'format' as const,
  }] : []
  const noteActions = editingHost.value?.kind === DocHostKind.Note
    ? [{ ...documentNoteReturnContextItem(editingHost.value.noteKind, editingHost.value.noteId, documentInputComposing.value), group: 'layout' as const }]
    : []
  const noteMarker = documentContextMenu.value?.noteMarker
  const markerActions = noteMarker ? [{
    id: 'doc-context-remove-note-body-marker', title: translate('doc.context.remove-note-body-marker', '删除注释正文标记'),
    commandId: DOCUMENT_NOTE_COMMANDS['edit-body-marker'][noteMarker.kind], params: noteMarker, group: 'format' as const,
    disabled: !documentNoteEditState(model.value, noteMarker.kind, noteMarker.noteId, { permission: permissionContext.value,
      disabled: !inputStateActive.value || documentInputComposing.value }).available,
  }] : []
  const structured = activeStructuredBlock.value
  const structuredActions = structured && (structured.type === DocBlockType.Quote || structured.type === DocBlockType.Callout || structured.type === DocBlockType.Code || structured.type === DocBlockType.Columns)
    ? documentStructureContextItems({ blockId: structured.id, type: structured.type,
      code: structured.code, columns: structured.columns,
      columnId: structured.columns?.columns.find(column => !!documentBlockAncestry({ blocks: column.blocks }, selection.value.focus.cellBlockId ?? selection.value.focus.blockId))?.id,
      disabled: !inputStateActive.value || documentInputComposing.value || !canEditContextSelection.value }).map(action => ({ ...action, group: 'layout' as const })) : []
  const latex = activeLatexFormula.value
  const latexActions = latex ? documentLatexContextItems(latex,
    documentLatexSelectionState(editingModel.value, selection.value, permissionContext.value, !inputStateActive.value || documentInputComposing.value), t)
    .map(action => ({ ...action, group: 'layout' as const })) : []
  const paragraph = blockAtPoint(editingModel.value, selection.value.focus), paragraphId = selection.value.focus.cellBlockId ?? selection.value.focus.blockId
  const emptyLatexActions = paragraph && isDocumentTextBlock(paragraph) && runText(paragraph.runs).length === 0 && selectionCollapsed(selection.value)
    ? [{ ...documentLatexMountedMenuItem('empty-layout', documentLatexSelectionState(editingModel.value, selection.value, permissionContext.value,
      !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value), t), group: 'layout' as const }] : []
  const columnGroup = documentStructuredBlockAtSelection(editingModel.value, selection.value, 'columns')
  const afterBlockId = selection.value.tableSelection?.tableId ?? structured?.id ?? paragraphId
  const menuContext: DocumentStructuredParagraphMenuContext = { paragraphId, afterBlockId,
    disabled: !inputStateActive.value || documentInputComposing.value || !canEditContextSelection.value,
    modern: documentUsesModernFlavor(editingModel.value), columnTargetRoot: editingModel.value.blocks.some(block => block.id === paragraphId), collapsed: selectionCollapsed(selection.value),
    columnBelowRoot: editingModel.value.blocks.some(block => block.id === afterBlockId && block.type !== DocBlockType.Columns),
    inColumns: !!columnGroup, belowInColumns: !!documentBlockAncestry(editingModel.value, afterBlockId)?.slice(0, -1).some(block => block.type === DocBlockType.Columns),
    activeBlockId: structured?.id, activeType: structured && ['quote', 'callout', 'code', 'columns'].includes(structured.type) ? structured.type as DocumentStructuredParagraphMenuContext['activeType'] : undefined,
    codeAllowed: structured?.children ? structured.children.every(isDocumentTextBlock) : !!paragraph && isDocumentTextBlock(paragraph),
    columns: columnGroup?.columns, columnGroupId: columnGroup?.id,
    columnId: columnGroup?.columns?.columns.find(column => !!documentBlockAncestry({ blocks: column.blocks }, paragraphId))?.id,
    chartInsertion: { ...documentChartMenuState(model.value, selection.value, editingHost.value, afterBlockId, permissionContext.value,
      !inputStateActive.value || documentInputComposing.value || documentCommandLocked(DOCUMENT_CHART_UI_COMMANDS.insert)
      || documentCommandLocked(DOCUMENT_CHART_UI_COMMANDS.legacyEditor)), title: translate('doc.items.doc-insert-chart', '图表') } }
  const paragraphActions = !selection.value.tableSelection && paragraph ? [
    documentStructuredParagraphMenuItems({ paragraphId, disabled: menuContext.disabled, inColumns: menuContext.inColumns })[0]!,
    ...(isDocumentTextBlock(paragraph) && runText(paragraph.runs).length === 0 ? [{ id: 'doc-context-empty-paragraph-insert', type: 'menu' as const, title: '插入内容',
      children: [...documentStructuredMountedMenuItems(menuContext, 'empty-paragraph'), {
        id: 'doc-context-empty-default-table', type: 'button' as const, title: translate('doc.table-insert.title', '插入表格'),
        commandId: 'doc.command.create-table', params: { rowCount: 3, colCount: 5 }, disabled: tableInsertionDisabled.value,
      }] }] : []),
    { id: 'doc-context-layout-insert-below', type: 'menu' as const, title: '在下方插入', children: documentStructuredMountedMenuItems(menuContext, 'layout-below') },
  ].map(action => ({ ...action, group: 'layout' as const })) : selection.value.tableSelection ? [
    { id: 'doc-context-table-structured-insert-below', type: 'menu' as const, title: '在表格下方插入',
      children: documentStructuredMountedMenuItems(menuContext, 'table-below'), group: 'layout' as const },
  ] : []
  const point = documentContextMenu.value?.spellingPoint
  const spellingActions = point && spelling.issueAt(point, editingHost.value) ? [{
    id: 'doc-context-open-spelling', title: translate('doc.context.open-spelling', '拼写建议'),
    commandId: DOCUMENT_SPELLING_COMMANDS.open, disabled: documentInputComposing.value, group: 'quick' as const,
  }] : []
  return [...spellingActions, ...quickActions, ...pasteSpecialActions, ...markerActions, ...fieldActions, ...latexActions, ...structuredActions, ...layoutActions, ...paragraphActions, ...tableContextActions.value, ...emptyLatexActions, ...tocActions, ...noteActions]
})
const extensionContextGroups = computed(() => menuExtensions.value?.contextGroups('contextMenu.paragraph') ?? [])
const extensionContextMenu = computed(() => createRibbonMenuModel(extensionContextGroups.value.filter(group => !group.hidden).flatMap(group => group.items)))
const contextMenuActions = computed(() => documentContextItems(baseContextMenuActions.value, (id, commandId) => menuExtensions.value?.getMenuConfig(id, commandId)))
const noteTableActions = computed(() => tableRibbonContext.value.noteTable
  ? documentContextItems(tableContextActions.value, (id, commandId) => menuExtensions.value?.getMenuConfig(id, commandId)) : [])
const noteTableMenuItems = computed<MenuItemType[]>(() => noteTableActions.value.map(documentContextMenuItem))
const documentContextMenuItems = computed<MenuItemType[]>(() => {
  const actions = contextMenuActions.value
  const quickItems = actions.filter(item => item.group === 'quick')
  const pasteSpecialActions = actions.filter(item => item.group === 'paste-special')
  const formatItems = actions.filter(item => item.group === 'format')
  const layoutItems = actions.filter(item => item.group === 'layout')
  const tableStructure = actions.filter(item => item.group === 'table-structure')
  const tableOptions = actions.filter(item => item.group === 'table-options')
  const tableTools = actions.filter(item => item.group === 'table-tools')
  return [
    ...quickItems.map(action => ({ key: action.id, label: action.title, disabled: action.disabled })),
    ...(pasteSpecialActions.length || formatItems.length ? [
      { type: 'divider' as const },
      ...(pasteSpecialActions.length ? [{
        key: 'doc-context-paste-special',
        popupClassName: 'office-command-submenu',
        label: createRibbonTranslator(officeLocale.value, 'doc')('doc.context.paste-special', '选择性粘贴'),
        children: pasteSpecialActions.map(action => ({ key: action.id, label: action.title, disabled: action.disabled })),
      }] : []),
      ...formatItems.map(action => ({ key: action.id, label: action.title, disabled: action.disabled })),
    ] : []),
    ...(layoutItems.length ? [{ type: 'divider' as const }, ...layoutItems.map(action => documentContextMenuItem(action))] : []),
    ...[tableStructure, tableOptions, tableTools].flatMap(group => group.length
      ? [{ type: 'divider' as const }, ...group.map(documentContextMenuItem)] : []),
    ...(extensionContextMenu.value.items.length ? [{ type: 'divider' as const }, ...extensionContextMenu.value.items] : []),
  ]
})
function documentContextMenuItem(item: { id: string; title: string; disabled?: boolean; disabledReason?: string; children?: RibbonItem[] }): MenuItemType {
  return { key: item.id, label: item.title, disabled: item.disabled, title: item.disabledReason,
    ...(item.children?.length ? { popupClassName: 'office-command-submenu', children: item.children.map(documentContextMenuItem) } : {}) }
}
const currentMarks = computed(() => toolbarState.value.marks)
const paragraphFormattingDisabled = computed(() => !inputStateActive.value || documentInputComposing.value
  || (legacyStoryActive.value && !currentStoryRange.value)
  || (paragraphContext.value.host?.kind === DocHostKind.Story && (!canEditStory.value || storyLinkedToPrevious.value))
  || !canFormatDocumentParagraphs(paragraphContext.value.model, paragraphContext.value.selection, permissionContext.value))
const namedStyleState = computed(() => documentNamedParagraphStyleState(paragraphContext.value.model, paragraphContext.value.selection, permissionContext.value))
const shortcutPanelOpen = ref(false)
const workbenchUiHost = computed(() => liveDocumentApi.value?.workbenchUiHost())
const ribbonShortcuts = computed(() => [
  { title: t('items.doc-redo', '重做'), shortcut: 'Ctrl+Shift+Z' },
  { title: t('items.doc-copy', '复制'), shortcut: 'Ctrl+C' },
  { title: t('items.doc-cut', '剪切'), shortcut: 'Ctrl+X' },
  { title: t('items.doc-paste-text', '仅保留文本'), shortcut: 'Ctrl+Shift+V' },
  { title: t('items.doc-font-size-increase', '增大字号'), shortcut: 'Ctrl+]' },
  { title: t('items.doc-font-size-decrease', '减小字号'), shortcut: 'Ctrl+[' },
  { title: t('shortcut-panel.nonbreaking-space', '不换行空格'), shortcut: 'Ctrl/Meta+Shift+Space' },
  { title: t('shortcut-panel.nonbreaking-hyphen', '非断行连字符'), shortcut: 'Ctrl/Meta+Shift+Minus' },
  { title: t('shortcut-panel.select-all', '全选'), shortcut: 'Ctrl+A' },
  { title: t('workspace.save', '保存'), shortcut: 'Ctrl+S' },
  { title: t('shortcut-panel.refresh-fields', '更新选中字段'), shortcut: 'F9' },
  { title: t('items.doc-align-left', '左对齐'), shortcut: 'Ctrl+Shift+L' },
  { title: t('items.doc-align-center', '居中'), shortcut: 'Ctrl+Shift+E' },
  { title: t('items.doc-align-right', '右对齐'), shortcut: 'Ctrl+Shift+R' },
  { title: t('items.doc-align-justify', '两端对齐'), shortcut: 'Ctrl+Shift+J' },
  ...(!legacyStoryActive.value ? [
    { title: t('shortcut-panel.insert-paragraph', '插入段落'), shortcut: 'Enter' },
    { title: t('shortcut-panel.line-break', '插入换行'), shortcut: 'Shift+Enter' },
    { title: t('shortcut-panel.previous-word', '移到上一个词'), shortcut: 'Ctrl+←' },
    { title: t('shortcut-panel.next-word', '移到下一个词'), shortcut: 'Ctrl+→' },
    { title: t('shortcut-panel.document-start', '移到文档开头'), shortcut: 'Ctrl+Home' },
    { title: t('shortcut-panel.document-end', '移到文档末尾'), shortcut: 'Ctrl+End' },
  ] : []),
  ...(!legacyStoryActive.value && !editingHost.value && activeStructuredBlock.value?.type !== DocBlockType.Code
    ? [{ title: t('items.doc-page-break', '分页符'), shortcut: 'Ctrl+Enter' }] : []),
  ...(toolbarState.value.table && activeStructuredBlock.value?.type !== DocBlockType.Code ? [
    { title: t('shortcut-panel.next-cell', '移到下一个单元格'), shortcut: 'Tab' },
    { title: t('shortcut-panel.previous-cell', '移到上一个单元格'), shortcut: 'Shift+Tab' },
  ] : []),
  ...(activeStructuredBlock.value?.type === DocBlockType.Code ? [
    { title: t('shortcut-panel.exit-code', '退出代码块'), shortcut: 'Ctrl+Enter' },
    { title: t('shortcut-panel.indent-code', '增加代码缩进'), shortcut: 'Tab' },
    { title: t('shortcut-panel.unindent-code', '减少代码缩进'), shortcut: 'Shift+Tab' },
  ] : []),
])
const officeFonts = inject(OfficeFontListKey, undefined)
const documentFontList = computed(() => {
  let assets: DocumentFontAsset[] = []
  try { assets = documentFontAssets(model.value) } catch { /* The font dialog/layout reports invalid resource metadata. */ }
  const catalog = menuExtensions.value?.fonts(officeFonts?.value) ?? officeFonts?.value
  return { ...catalog, families: [...catalog?.families ?? [], ...new Set(assets.map(asset => asset.family))].map(value =>
    typeof value === 'string' ? { value, label: value } : value) }
})
function applyFontAsset(asset: DocumentFontAsset) { execute({ id: 'doc.command.set-font-asset', asset }, false) }
function removeFontAsset(fontId: string) { execute({ id: 'doc.command.remove-font-asset', fontId }, false) }
function onFontsPanelClosed() {
  const owner = fontsPanelOwner
  if (!owner || fontsPanelOpen.value) return
  scheduleInputFocus(() => {
    if (fontsPanelOwner === owner && !fontsPanelOpen.value && !documentInputComposing.value && owner.api === liveDocumentApi.value
      && owner.unitId === (model.value.id ?? '') && owner.userId === permissionContext.value.userId && owner.workbench === workbenchRef.value) {
      fontsPanelOwner = undefined; canvasRef.value?.focus()
    }
  })
}
let applyingPainter = false
const painter = shallowRef<{ format: DocumentPainterFormat; continuous: boolean }>()
const modalTitle = computed(() => modalKind.value === 'link'
  ? hyperlinkDialog.value?.link ? t('document.hyperlink.edit', '编辑链接') : t('document.hyperlink.insert', '插入链接')
  : pictureReplacementRequest.value ? '更换图片' : '插入图片')
const signatureReplacement = computed(() => {
  const request = pictureReplacementRequest.value
  const control = request && documentContentControlInHost(request.source, request.controlId, request.host)
  return !!control && isDocumentNativeSignatureField(control)
})
function pictureOrSignatureCommandState(source: DocumentModel, controlId: string, options: ContentControlCommandOptions) {
  const control = documentContentControlInHost(source, controlId, options.host)
  return control && isDocumentNativeSignatureField(control) ? contentControlSignatureCommandState(source, controlId, options)
    : contentControlPictureCommandState(source, controlId, options)
}
const pictureReplacementState = computed(() => {
  const request = pictureReplacementRequest.value
  return request ? pictureOrSignatureCommandState(model.value, request.controlId, {
    host: editingHost.value, permission: permissionContext.value, disabled: !pictureRequestCurrent(request),
  }) : { available: true }
})
const insertModalAvailable = computed(() => modalKind.value === 'link'
  ? !!hyperlinkDialog.value && structureTargetCurrent(hyperlinkDialog.value.target) && hyperlinkState.value.available
  : pictureReplacementState.value.available)
const structureInsertion = computed(() => {
  const { model: target, selection: range } = paragraphContext.value
  if (!nativeDocumentProtectionAllows(model.value, 'edit')) return {
    wrap: { available: false, reason: '文档保护不允许编辑高级块。' }, canOpenCallout: false, canOpenColumns: false,
  }
  const wrap = documentWrapSelectionState(target, range)
  return { wrap, canOpenCallout: wrap.available || !!documentStructuredBlockAtSelection(target, range, 'callout'),
    canOpenColumns: wrap.available || !!documentStructuredBlockAtSelection(target, range, 'columns') }
})
const textControlInsertion = computed(() => {
  const { model: target, selection: range } = paragraphContext.value
  return !liveDocumentApi.value || range.tableSelection ? undefined : documentContentControlTextInsertionState(target, range)
})
const tableControlInsertion = computed(() => {
  const { model: target, selection: range } = paragraphContext.value
  if (!range.tableSelection) return undefined
  try {
    documentContentControlInputForSelection(target, 'repeatingSection', range, 'ribbon-preview')
    return { repeatingAvailable: true }
  } catch (error) {
    if (!(error instanceof RangeError || error instanceof TypeError)) throw error
    return { repeatingAvailable: false }
  }
})
const latexInsertion = computed(() => {
  const target = paragraphContext.value
  return documentLatexSelectionState(target.model, target.selection, permissionContext.value,
    !inputStateActive.value || documentInputComposing.value || latexComposing.value || !!target.selection.tableSelection)
})
const imageInsertionDisabled = computed(() => {
  const range = selection.value
  return !!range.tableSelection || range.anchor.row != null || range.focus.row != null || !imageEditor.editable()
})
const undoDisabledReason = computed(() => historyDisabledReason('undo'))
const redoDisabledReason = computed(() => historyDisabledReason('redo'))
const ribbonTabs = computed(() => {
  void storyActionVersion.value
  const control = selectedContentControl.value
  const resetPlaceholder = control && (isDocumentNativeSignatureField(control) ? { ...contentControlSignatureCommandState(model.value, control.id,
    { host: editingHost.value, permission: permissionContext.value, disabled: !liveDocumentApi.value || !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value || !!control.showingPlaceholder }) }
    : contentControlValueCommandState(model.value,
    { id: 'doc.command.reset-content-control-placeholder', params: { controlId: control.id } },
    { host: editingHost.value, permission: permissionContext.value,
      disabled: !liveDocumentApi.value || !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value }))
  const parentSelection = control && documentContentControlParentSelection(model.value, control.id, editingHost.value)
  const pictureReplacement = control && pictureOrSignatureCommandState(model.value, control.id,
    { host: editingHost.value, permission: permissionContext.value,
      disabled: !liveDocumentApi.value || !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value })
  const repeatingOptions = { host: editingHost.value, permission: permissionContext.value,
    disabled: !liveDocumentApi.value || !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value }
  const duplicateItem = control && contentControlRepeatingItemCommandState(model.value,
    { id: 'doc.command.duplicate-repeating-section-item', params: { controlId: control.id } }, repeatingOptions)
  const deleteItem = control && contentControlRepeatingItemCommandState(model.value,
    { id: 'doc.command.delete-repeating-section-item', params: { controlId: control.id } }, repeatingOptions)
  return createDocumentRibbon({
    freehand: { tool: freehandTool.value, editable: freehandEditable.value, styles: freehandStyles.value },
    printDisabled: printDisabled.value, permissionPanelDisabled: permissionPanelDisabled.value, findDisabled: cannotOpenSearchPanel(),
    mailMergeDisabled: mailMergeDisabled.value || documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.mailMerge),
    reviewDisabled: documentReviewDisabled.value, reviewReadOnly: reviewWritesDisabled.value,
    reviewTracking: documentReviewTracking.value,
    shapes: {canInsert:shapeEditor.canInsert.value,shape:shapeEditor.selected.value,editable:shapeEditor.editable(),toolbarVisible:shapeEditor.toolbarVisible.value},
    latex: { visible: latexPanelOpen.value, disabled: latexReadOnly.value || latexComposing.value,
      reason: !latexTargetCurrent.value ? t('document.latex.stale') : undefined },
    structuredBlock: activeStructuredBlock.value && ['quote', 'callout', 'code', 'columns'].includes(activeStructuredBlock.value.type)
      ? { blockId: activeStructuredBlock.value.id, type: activeStructuredBlock.value.type as 'quote' | 'callout' | 'code' | 'columns', disabled: !canEditContextSelection.value || documentInputComposing.value } : undefined,
    notes: { visible: documentSupportsNotes(model.value), insert: noteInsertState.value,
      settings: documentNoteSettingsState(model.value, { permission: permissionContext.value, disabled: !inputStateActive.value || documentInputComposing.value }),
      adjacent: noteAdjacent.value, disabled: !inputStateActive.value || documentInputComposing.value },
    table: !legacyStoryActive.value && !noteObjectFocus.value && (!noteTableFocus.value || tableRibbonContext.value.noteTable) ? tableRibbonContext.value : undefined,
    fontList: documentFontList.value,
    locale: officeLocale.value,
    direction: officeDirection.value,
    fontSizeNotation: fontSizeNotation.value,
    fontsDisabled: fontAssetsDisabled.value || documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.fontAssets),
    watermarkDisabled: watermarkEditorDisabled.value,
    characterPreferences: characterPreferences.value,
    lastTextColor: colorMemory.value.color, lastHighlightColor: colorMemory.value.highlight,
    defaultTextColor: DOCUMENT_DEFAULT_TEXT_COLOR, defaultHighlightColor: themeToken.value.colorPrimary,
    numbering: { canRestart: canRestartDocumentNumbering(paragraphContext.value.model, paragraphContext.value.selection, permissionContext.value), canContinue: canContinueDocumentNumbering(paragraphContext.value.model, paragraphContext.value.selection, permissionContext.value) },
    listNesting: documentListNestingMenuState(paragraphContext.value.model, paragraphContext.value.selection, permissionContext.value),
    paragraphFormattingDisabled: paragraphFormattingDisabled.value,
    paragraphSettingsDisabled: paragraphFormattingDisabled.value || documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.paragraphSettings),
    indentation: { canDecrease: canChangeDocumentParagraphIndent(paragraphContext.value.model, paragraphContext.value.selection, -1, permissionContext.value), canIncrease: canChangeDocumentParagraphIndent(paragraphContext.value.model, paragraphContext.value.selection, 1, permissionContext.value) },
    painterActive: !!painter.value, painterUnavailable: !canSamplePainter.value,
    clearFormatting: clearFormattingState.value,
    clipboard: clipboardRibbonState.value,
    editingShapeText: shapeEditor.textOpen.value,
    hyperlink: hyperlinkState.value,
    bookmarks: { disabled: !inputStateActive.value || documentInputComposing.value },
    shortcutPanelOpen: shortcutPanelOpen.value,
    mode: pageMode.value,
    editingDisabled: editingDisabled.value,
    selectionHasCode: selectionHasCode.value,
    flowBreakTargetDisabled: flowBreakTargetDisabled.value,
    tableInsertionDisabled: tableInsertionDisabled.value,
    tableInsertionDialogDisabled: openTableInsertionDisabled.value,
    tableInsertionRequestScope: `${paragraphSettingsSelectionKey.value}:${permissionContext.value.userId}:${fieldOpenHistoryGeneration.value}`,
    tableInsertionOwner: model.value,
    persistentHistory: persistentHistoryState.value,
    structureInsertion: structureInsertion.value, chartInsertionDisabled: !chartEditor.canInsert.value
      || documentCommandLocked(DOCUMENT_CHART_UI_COMMANDS.insert) || documentCommandLocked(DOCUMENT_CHART_UI_COMMANDS.legacyEditor),
    controlInsertionDisabled: contentControlInsertionLocked.value || !nativeDocumentProtectionAllows(model.value, 'edit'), textControlInsertion: textControlInsertion.value, tableControlInsertion: tableControlInsertion.value, latexInsertion: latexInsertion.value,
    imageInsertionDisabled: imageInsertionDisabled.value,
    codeInsertionDisabled: codeInsertionDisabled.value,
    pageSettingsDisabled: pageSettingsDisabled.value || documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.pageSettings)
      || documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.legacyPageSettings),
    headerFooterOpenDisabled: !headerFooterNavigationAvailable.value || !headerFooterDefaultLocation.value
      || !canViewHeaderFooterStory(headerFooterDefaultLocation.value),
    textFormattingDisabled: !inputStateActive.value || !textFormattingState.value.available,
    fontSizeDisabled: !inputStateActive.value || !fontSizeFormattingState.value.available,
    fontSizeDisabledReason: fontSizeFormattingState.value.reason,
    namedStyleDisabled: !inputStateActive.value || documentInputComposing.value || !namedStyleState.value.available
      || (legacyStoryActive.value ? !canEditStory.value || storyLinkedToPrevious.value : !canEditContextSelection.value),
    namedStyleDisabledReason: namedStyleState.value.reason,
    editingHeaderFooter: !!storyLocation.value,
    editingAuxiliaryContent: !!storyLocation.value || !!editingHost.value,
    headerFooter: storyLocation.value && {
      visible: headerFooterRibbonVisible.value, area: storyLocation.value.area,
      disabled: !headerFooterNavigationAvailable.value || !canEditStory.value,
      navigationDisabled: !headerFooterNavigationAvailable.value,
      headerDisabled: !canViewHeaderFooterStory({ page: storyLocation.value.page, area: 'header' }),
      footerDisabled: !canViewHeaderFooterStory({ page: storyLocation.value.page, area: 'footer' }),
      sectionDisabled: !headerFooterNavigationAvailable.value || !canEditHeaderFooterSection.value || documentCommandLocked('doc.command.set-section-setup'),
      refreshDisabled: !headerFooterNavigationAvailable.value || storyComposing.value || !canRefreshFields.value,
      requestScope: storyActionVersion.value,
      locale: officeLocale.value.replaceAll('_', '-'),
      insertDateTime: action => {
        const feedback = { accepted: false }
        handleStoryAction(JSON.stringify(action), feedback)
        return feedback.accepted
      },
      captureDateTimeFocus: captureHeaderFooterDateTimeFocus,
      contentDisabled: storyLinkedToPrevious.value, canLinkToPrevious: headerFooterSectionId.value !== 'first',
      linkedToPrevious: storyLinkedToPrevious.value, differentFirstPage: storySection.value.differentFirstPage,
      differentOddEven: storySection.value.differentOddEven, marginHeader: activeSectionSetup.value.marginHeader ?? 48,
      marginFooter: activeSectionSetup.value.marginFooter ?? 48,
    },
    state: toolbarState.value,
    canUndo: !undoDisabledReason.value, undoDisabledReason: undoDisabledReason.value,
    canRedo: !redoDisabledReason.value, redoDisabledReason: redoDisabledReason.value,
    outline: showOutline.value && chrome.value.leftSidebar && canViewDocument.value, outlineDisabled: outlineToggleDisabled.value,
    focus: isFocusMode.value, focusDisabled: focusToggleDisabled.value,
    fullscreen: isFullscreen.value, fullscreenDisabled: fullscreenToggleDisabled.value,
    paper: paperSize.value,
    orientation: orientation.value,
    zoom: zoom.value,
    zoomDisabled: zoomDisabled.value,
    contentControlsAvailable: !!liveDocumentApi.value,
    selectedContentControl: control ? {
      id: control.id,
      disabledCommands: [
        ...Object.values(DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS).filter(id => documentCommandLocked(id)
          || documentCommandLocked(documentContentControlRibbonMutationCommand(id, control))),
        ...Object.values(DOCUMENT_CONTENT_CONTROL_UI_COMMANDS).filter(id => {
          const related = documentContentControlUiRelatedCommand(id, control)
          return documentCommandLocked(id) || !!related && documentCommandLocked(related)
        }),
      ],
      type: control.type,
      signature: isDocumentNativeSignatureField(control),
      lock: control.lock,
      placeholder: control.placeholder,
      showingPlaceholder: control.showingPlaceholder,
      appearance: control.appearance,
      multiLine: control.multiLine,
      temporary: control.temporary,
      checkboxStyle: contentControlCheckboxStyle(control),
      dateFormat: control.dateFormat,
      dateValue: control.dateValue,
      parentId: control.parentId,
      placement: control.placement,
      canSelectParent: !!parentSelection && !!liveDocumentApi.value && inputStateActive.value
        && !documentInputComposing.value && !legacyStoryActive.value,
      canResetPlaceholder: resetPlaceholder?.available ?? false,
      resetPlaceholderDisabledReason: resetPlaceholder?.reason,
      canReplacePicture: pictureReplacement?.available ?? false,
      replacePictureDisabledReason: pictureReplacement?.reason,
      canDuplicateItem: duplicateItem?.available ?? false,
      duplicateItemDisabledReason: duplicateItem?.reason,
      canDeleteItem: deleteItem?.available ?? false,
      deleteItemDisabledReason: deleteItem?.reason,
    } : undefined,
    commentPanelDisabled: !canViewDocument.value || !inputStateActive.value, commentsPanelOpen: commentsPanelOpen.value,
    canCreateComment: canCreateComment.value,
    tableOfContents: { available: !editingHost.value && !legacyStoryActive.value && supportsDocumentTableOfContents(model.value), insertDisabled: !canInsertToc.value, selectedId: selectedTocId.value, editDisabled: !canEditSelectedToc.value,
      updateDisabled: !tocContextActionStates.value.update.available, updateReason: tocContextActionStates.value.update.reason,
      deleteDisabled: !tocContextActionStates.value.delete.available, deleteReason: tocContextActionStates.value.delete.reason },
  }, createRibbonTranslator(officeLocale.value, 'doc'))
})
let resizeObserver: ResizeObserver | undefined
let imageRequest = 0
let pictureImageAbort: AbortController | undefined
function abortPictureImageRead() { imageRequest++; pictureImageAbort?.abort(); pictureImageAbort = undefined; pictureImageBusy.value = false }
let clipboardRequest = 0
let clipboardMediaAbort: AbortController | undefined
onMounted(() => {
  fullscreenDocument.value = workbenchRef.value?.ownerDocument
  fullscreenDocument.value?.addEventListener('fullscreenchange', syncFullscreen)
  syncFullscreen()
  const api = liveDocumentApi.value
  if (api) applyInputState(api, { unitId: api.id, state: api.getInputState() })
  if (!workbenchRef.value) return
  resizeObserver = new ResizeObserver(([entry]) => { if (entry) workbenchWidth.value = entry.contentRect.width })
  resizeObserver.observe(workbenchRef.value)
})
onActivated(() => {
  const hostDocument = workbenchRef.value?.ownerDocument
  if (fullscreenDocument.value !== hostDocument) {
    fullscreenDocument.value?.removeEventListener('fullscreenchange', syncFullscreen)
    fullscreenDocument.value = hostDocument
    hostDocument?.addEventListener('fullscreenchange', syncFullscreen)
  }
  syncFullscreen()
  inputStateActive.value = true
  bindTocLayout()
  storyActionVersion.value++
  const api = liveDocumentApi.value
  if (api) applyInputState(api, { unitId: api.id, state: api.getInputState() })
  refreshDocumentFieldsOnOpen()
  refreshContentSearch()
})
onUnmounted(() => { inputStateActive.value = false; dismissRecentPaste(); cancelContentSearch(); documentSearchCompute.dispose(); tocLayoutHandle?.dispose(); tocDialogEditorHandle?.dispose(); tocLayoutListeners.clear(); inputStateEpoch++; closeLatexPopup(true); storyActionVersion.value++; noteNavigationMemory.clear(); fullscreenDocument.value?.removeEventListener('fullscreenchange', syncFullscreen); resizeObserver?.disconnect(); clearInputMarks(); abortPictureImageRead(); clipboardRequest++; clipboardMediaAbort?.abort(); if (!inheritedCharacterPinia) { standaloneCharacterPreferences.releaseStorage(); standaloneCharacterPreferences.$dispose(); signatureLibrary.$dispose(); searchStore.$dispose() } })
onDeactivated(() => {
  inputStateActive.value = false
  dismissRecentPaste()
  tableInsertOpen.value = false
  clipboardMediaAbort?.abort()
  openEmbeddingTarget.value = undefined
  bookmarkPanelOpen.value = false; bookmarkPanelTarget.value = undefined
  hideHyperlinkInfo(true)
  cancelContentSearch()
  tocLayoutHandle?.dispose()
  tocDialogEditorHandle?.dispose()
  inputStateEpoch++
  storyActionVersion.value++
  painter.value = undefined
  // Clearing marks invalidates the input generation, even with no pending marks.
  // An open body-table draft still owns that generation while suspended.
  if (!tableProperties.value?.open || !tableProperties.value.target || editingHost.value) clearInputMarks()
  closeStory(false)
  abortPictureImageRead()
  clipboardRequest++
  modalOpen.value = false
  closeContentControlProperties(false)
  setPageSettingsOpen(false, false)
  paragraphSettingsPanelOpen.value = false
  sectionSettingsPanelOpen.value = false
  commentsPanelOpen.value = false
  closeLatexPopup(true)
  codeBlockPanelOpen.value = false
  codeDialogComposing.value = false
  codeDialogTarget.value = undefined
  codeDialogBlockId.value = undefined
  codeDialogFocus.value = undefined
  structureDialog.value = undefined
  notesPanelOpen.value = false
  noteSettings.value = undefined
  setTocDialogOpen(false, false)
  showFind.value = false
  const workbench = workbenchRef.value
  if (!workbench) return
  const hostDocument = workbench.ownerDocument
  if (hostDocument.fullscreenElement !== workbench) return
  void hostDocument.exitFullscreen().catch((error: unknown) => notify(error instanceof Error ? error.message : '无法退出全屏'))
})
let lastOrdinaryRibbonTab = 'home'
watch(activeTab, tab => {
  if (ribbonTabs.value.some(item => item.id === tab && !item.contextual)) lastOrdinaryRibbonTab = tab
}, { flush: 'sync' })
watch(latexPanelOpen, open => {
  if (open) { previousTabBeforeLatex.value = activeTab.value; activeTab.value = DOCUMENT_LATEX_RIBBON_TAB }
  else if (activeTab.value === DOCUMENT_LATEX_RIBBON_TAB) activeTab.value = previousTabBeforeLatex.value
}, { flush: 'sync' })
watch([latexPanelOpen, () => liveDocumentApi.value], ([open, api], _previous, onCleanup) => {
  if (open && api) {
    const handle = api.bindLatexTemplateEditor(insertLatexTemplateDraft)
    onCleanup(() => handle.dispose())
  }
}, { flush: 'post' })
watch(() => liveDocumentApi.value, (api, _previous, onCleanup) => {
  if (!api) return
  const handle = api.bindHyperlinkEditor({ execute: request => acceptHyperlinkOperation(api, request), hideInfo: force => hideHyperlinkInfo(force) })
  onCleanup(() => handle.dispose())
}, { immediate: true, flush: 'sync' })
watch([liveDocumentApi, () => model.value.id, inputStateActive], ([api, unitId, enabled], _previous, onCleanup) => {
  if (!api || !enabled || api.id !== unitId) return
  const handle = api.bindContentControlEditor(request => acceptContentControlUiRequest(api, request))
  const tableHandle = api.bindTableEditor(request => acceptTableUiRequest(api, request))
  onCleanup(() => { handle.dispose(); tableHandle.dispose() })
}, { immediate: true, flush: 'sync' })
watch([liveDocumentApi, () => model.value.id, () => permissionContext.value.userId, inputStateActive], (current, previous) => {
  if (!current[3] || previous && (current[0] !== previous[0] || current[1] !== previous[1] || current[2] !== previous[2])) {
    fontsPanelOpen.value = false; fontsPanelOwner = undefined
  }
}, { flush: 'sync' })
watch([liveDocumentApi, () => model.value.id, inputStateActive], ([api, unitId, enabled], _previous, onCleanup) => {
  if (!api || !enabled || api.id !== unitId) return
  const handle = api.bindWorkbenchUiEditor({ execute: request => acceptWorkbenchUiRequest(api, request), getListSelection,
    fullscreen: request => acceptWorkbenchFullscreenRequest(api, request) })
  const chartHandle = api.bindChartUiEditor({ execute: request => acceptChartUiRequest(api, request) })
  onCleanup(() => { handle.dispose(); chartHandle.dispose() })
}, { immediate: true, flush: 'sync' })
watch(() => liveDocumentApi.value, (api, _previous, onCleanup) => {
  if (!api) return
  const handle = api.bindLatexPopupEditor({ open: acceptLatexPopupTarget, close: closeLatexPopup })
  latexPopupOwner.value = handle
  onCleanup(() => { if (latexPopupOwner.value === handle) latexPopupOwner.value = undefined; handle.dispose() })
}, { immediate: true, flush: 'sync' })
watch([() => liveDocumentApi.value, () => liveDocumentApi.value?.getHistoryGeneration(), inputStateActive], ([api, , enabled], _previous, onCleanup) => {
  // Opening a story can create the first input session after document load.
  // The owner belongs to the mounted workbench, not to a pre-existing caret.
  if (!api || !enabled) return
  const handle = api.bindHeaderFooterEditor({ execute: target => acceptHeaderFooterEditorTarget(api, target), release: releaseHeaderFooterEditorView })
  headerFooterEditorOwner.value = handle
  onCleanup(() => { handle.dispose(); if (headerFooterEditorOwner.value === handle) headerFooterEditorOwner.value = undefined })
}, { immediate: true, flush: 'sync' })
watch([() => !!toolbarState.value.table, () => !!selectedContentControlId.value], ([table, control], [hadTable, hadControl]) => {
  const before = hadControl ? 'content-control' : hadTable ? 'table' : undefined
  const next = control ? 'content-control' : table ? 'table' : undefined
  if (before === next || selectedTocId.value) return
  const entering = next === 'content-control' && !hadControl || next === 'table' && !hadTable
  if (next && (entering || !before || activeTab.value === before)) activeTab.value = next
  else if (!next && activeTab.value === before) activeTab.value = lastOrdinaryRibbonTab
})
watch([() => liveDocumentApi.value, () => model.value, () => selection.value, () => editingHost.value,
  () => permissionContext.value, () => documentInputComposing.value, () => legacyStoryActive.value, inputStateVersion], () => {
  const request = pictureReplacementRequest.value
  if (modalOpen.value && request && !pictureRequestCurrent(request)) { abortPictureImageRead(); modalOpen.value = false }
  if (modalOpen.value && modalKind.value === 'link' && hyperlinkDialog.value && !structureTargetCurrent(hyperlinkDialog.value.target)) modalOpen.value = false
  if (bookmarkPanelOpen.value && bookmarkPanelTarget.value && !structureTargetCurrent(bookmarkPanelTarget.value)) bookmarkPanelOpen.value = false
  if (hyperlinkInfoTarget.value && !structureTargetCurrent(hyperlinkInfoTarget.value.target)) hideHyperlinkInfo()
  if (contentControlPanelOpen.value && !contentControlPropertiesViewCurrent()) closeContentControlProperties(false)
  const tableTarget = tableProperties.value?.target
  // Deactivation suspends an open body-table draft. The target checks below
  // still invalidate a changed document, host, selection, user or history.
  if (tableProperties.value?.open && tableTarget && (tableTarget.api !== liveDocumentApi.value
    || tableTarget.unitId !== model.value.id || tableTarget.userId !== permissionContext.value.userId
    || !sameDocumentBlockHost(tableTarget.host, editingHost.value) || JSON.stringify(tableTarget.selection) !== JSON.stringify(selection.value)
    || tableTarget.api?.getHistoryGeneration() !== tableTarget.historyGeneration
    || tableTarget.api && tableTarget.api.getModelRevision() === tableTarget.revision
      && tableTarget.api.getInputState()?.generation !== tableTarget.inputGeneration)) setTablePropertiesOpen(false, false)
}, { flush: 'post' })
watch(modalOpen, open => { insertModalComposing.value = false; if (!open) abortPictureImageRead() }, { flush: 'sync' })

watch(() => props.fileName, (value) => { if (value) documentTitle.value = value })
watch(() => liveDocumentApi.value, (next, previous, onCleanup) => {
  inputStateEpoch++
  if (next !== previous) setPageSettingsOpen(false, false)
  if (previous && previous !== next && previous.isDisposed) {
    blockHostInspection.value = undefined; inspectionLayoutSource.value = undefined; editingHost.value = undefined
    storyLocation.value = undefined; returnBodySelection.value = undefined; noteSettings.value = undefined; notesPanelOpen.value = false
  }
  if (previous && previous !== next) canvasRef.value?.cancelInput(false)
  if (previous && !previous.isDisposed && previous.id !== next?.id && previous.getInputState()) previous.clearInputMarks()
  standalonePendingMarks.value = {}
  if (!next) return
  const subscription = next.onInputStateChanged(event => applyInputState(next, event))
  const zoomSubscription = next.onZoomRatioChanged(event => {
    if (next !== liveDocumentApi.value || next.id !== model.value.id || event.documentId !== next.id
      || next.getZoomRatio() !== event.zoomRatio) return
    model.value = next.getModel()
    zoom.value = Math.round(event.zoomRatio * 100)
  })
  onCleanup(() => { inputStateEpoch++; subscription.dispose(); zoomSubscription.dispose() })
  void nextTick(() => {
    if (inputStateActive.value && next === liveDocumentApi.value) applyInputState(next, { unitId: next.id, state: next.getInputState() })
  })
}, { immediate: true, flush: 'sync' })
watch([() => liveDocumentApi.value, () => model.value.id, () => liveDocumentApi.value?.getHistoryGeneration()], bindTocLayout, { immediate: true, flush: 'sync' })
watch(documentInputComposing, () => { for (const listener of tocLayoutListeners) listener() }, { flush: 'sync' })
watch(() => props.modelValue, (value) => {
  if (value == null) return
  const owner = liveDocumentApi.value?.getModel()
  const authoritative = typeof value !== 'string' && owner?.id === value.id
    && (owner === value || JSON.stringify(owner) === JSON.stringify(value)) ? owner : undefined
  // A parent history undo/redo can legitimately return to a previously
  // emitted snapshot. Skip only when the local model is already at that
  // snapshot; comparing against lastEmitted alone would leave the canvas on
  // the undo state and make redo appear to do nothing.
  if (typeof value !== 'string' && (value === model.value
    || value.id === model.value.id && JSON.stringify(value) === JSON.stringify(model.value))) {
    if (authoritative && authoritative !== model.value) model.value = authoritative
    return
  }
  // A Facade already owns a normalized model. Its identity is part of image,
  // drawing and asynchronous editor guards, so keep that authoritative owner.
  const next = authoritative ?? normalizeDocument(typeof value === 'string' ? { ...createBlankDocument(), blocks: blocksFromHtml(value) } : value)
  inputStateEpoch++
  if (modelReceived && !liveDocumentApi.value) clearInputMarks()
  modelReceived = true
  if (typeof value === 'string' || next.id !== model.value.id) painter.value = undefined
  const sameDocument = next.id === model.value.id
  if (!sameDocument) setPageSettingsOpen(false, false)
  if (!sameDocument) { canvasRef.value?.cancelInput(false); blockHostInspection.value = undefined; inspectionLayoutSource.value = undefined; editingHost.value = undefined; storyLocation.value = undefined; returnBodySelection.value = undefined; notesPanelOpen.value = false; noteSettings.value = undefined; notesError.value = '' }
  model.value = next
  zoom.value = Math.round(documentEffectiveZoomRatio(model.value) * 100)
  documentTitle.value = next.name
  if (editingHost.value) {
    try {
      resolveDocumentBlockHost(model.value, editingHost.value)
      // Undo may leave a real note host but remove its last editable cell.
      // Retire the input bridge before sanitization can invent an empty point.
      if (editingHost.value.kind === DocHostKind.Note && !noteTableFocus.value && !noteObjectFocus.value
        && !textTargets(editingModel.value).length) releaseNoteObjectView(true)
    }
    catch (error) { if (error instanceof RangeError) closeStory(false); else throw error }
  }
  if (noteObjectFocus.value && (!sameDocument || !resolveDocumentNoteObjectFocus(next, noteObjectFocus.value, permissionContext.value)
    || liveDocumentApi.value && !sameDocumentNoteObjectFocus(liveDocumentApi.value.getInputState()?.noteObject, noteObjectFocus.value))) {
    noteObjectFocus.value = undefined
    editingHost.value = undefined
    blockHostInspection.value = undefined
    selection.value = returnBodySelection.value ?? selection.value
    returnBodySelection.value = undefined
  }
  if (noteTableFocus.value && (!sameDocument || !resolveDocumentNoteTableFocus(next, noteTableFocus.value, permissionContext.value)
    || liveDocumentApi.value && !sameDocumentNoteTableFocus(liveDocumentApi.value.getInputState()?.noteTable, noteTableFocus.value))) {
    releaseNoteObjectView(sameDocument && liveDocumentApi.value?.getInputState()?.noteFocusCleared === true)
  }
  const keepCleared = sameDocument && !!clearedTableInput.value && clearedTableInput.value === selection.value
  const normalizedSelection = noteTableFocus.value || noteObjectFocus.value ? selection.value : sanitizeDocumentInputSelection(editingModel.value, sameDocument ? selection.value : { anchor: selection.value.anchor, focus: selection.value.focus })
  selection.value = editingHost.value ? normalizedSelection : normalizeDocumentHeadingSelection(model.value, normalizedSelection, headingVisibility.value)
  if (keepCleared) clearedTableInput.value = selection.value
  if (returnBodySelection.value) returnBodySelection.value = sanitizeDocumentInputSelection(model.value, returnBodySelection.value)
  if (!sameDocument) { searchScopeSelection.value = undefined; searchInSelection.value = false }
  paperSize.value = documentPaperSize(next.page)
  orientation.value = documentPageOrientation(next)
}, { immediate: true })
watch([() => liveDocumentApi.value, () => props.fieldCacheAdapter, () => model.value,
  () => fieldCacheState.value?.modelRevision, fieldOpenHistoryGeneration, canRefreshFields], () => refreshDocumentFieldsOnOpen(), { immediate: true, flush: 'post' })
function refreshDocumentFieldsOnOpen() {
  const api = liveDocumentApi.value
  const adapter = props.fieldCacheAdapter, state = api ? undefined : fieldCacheState.value
  if (!inputStateActive.value || !canRefreshFields.value || documentInputComposing.value
    || api && api.id !== model.value.id || !api && (!adapter || state?.unitId !== model.value.id)) return
  const identity = api?.regionalSettings ?? adapter!.identity, unitId = model.value.id!
  const generation = fieldOpenHistoryGeneration.value
  if (generation === undefined || !reserveDocumentFieldOpenRefresh(identity, unitId, generation)) return
  const previous = applyingOpenFieldCache
  applyingOpenFieldCache = true
  let accepted = false
  try {
    accepted = execute({ id: 'doc.command.refresh-header-footer-fields', locale: officeLocale.value.replaceAll('_', '-'), timestamp: Date.now(), onOpen: true }, false)
  } finally {
    applyingOpenFieldCache = previous
    if (!accepted) releaseDocumentFieldOpenRefresh(identity, unitId, generation)
  }
}
function clearInputMarks() {
  standalonePendingMarks.value = {}
  const api = liveDocumentApi.value
  if (api && !api.isDisposed && api.getInputState() && !noteObjectFocus.value && !noteTableFocus.value) api.clearInputMarks()
}
function inputFocusAvailable(): boolean {
  const workbench = workbenchRef.value
  const owner = workbench?.ownerDocument.activeElement?.closest('.document-workbench')
  return !owner || owner === workbench
}
function applyInputState(api: FDocument, event: ApiEventMap['DocumentInputStateChanged']) {
  const epoch = ++inputStateEpoch
  if (api === liveDocumentApi.value) inputStateVersion.value++
  const state = event.state
  if (api === liveDocumentApi.value && event.unitId === api.id && (noteObjectFocus.value || noteTableFocus.value) && !state?.valid && !state?.noteObject && !state?.noteTable) {
    // A successful edit may renew object focus synchronously after invalidation.
    // Never turn a displaced or deleted object into a text insertion request.
    void nextTick(() => {
      if (!noteObjectFocus.value && !noteTableFocus.value || api !== liveDocumentApi.value || api.isDisposed || epoch !== inputStateEpoch
        || !inputStateActive.value || api.getInputState()?.noteObject || api.getInputState()?.noteTable || api.getInputState()?.valid) return
      if (state?.noteFocusCleared && state.modelRevision === api.getModelRevision()
        && api.getInputState()?.generation === state.generation) model.value = api.getModel()
      releaseNoteObjectView(!!state?.noteFocusCleared)
    })
  }
  const activeElement = workbenchRef.value?.ownerDocument.activeElement
  const controlInputFocused = !!activeElement?.closest('.content-control-overlay, .content-control-editor, .document-character-picker, .document-character-picker__variants, .document-character-picker__tone-menu')
  // Outline navigation owns its focus handoff (Canvas or floating toggle).
  const restoreFocus = !searchPanelDispatch && !activeElement?.closest('.find-replace-toolbar, .document-outline') && !applyingOpenFieldCache && !applyingPageSetup && !applyingHeaderFooterOperation && !pageSettingsOpen.value
    && !(tableProperties.value?.open && activeElement?.closest('[role="tab"]'))
    && !activeElement?.closest('.document-table-text-panel, .document-table-border-panel')
  const controlFocusReleased = () => !controlInputFocused || !activeElement?.isConnected
    && workbenchRef.value?.ownerDocument.activeElement === workbenchRef.value?.ownerDocument.body
  const current = () => {
    if (!inputStateActive.value || api.isDisposed || api !== liveDocumentApi.value || api.id !== model.value.id || event.unitId !== api.id || !state?.valid) return false
    const latest = api.getInputState()
    return latest?.valid === true && latest.generation === state.generation && latest.modelRevision === state.modelRevision
      && state.modelRevision === api.getModelRevision() && epoch === inputStateEpoch
  }
  if (state?.noteTable && !state.valid) {
    if (state.noteObject || !inputStateActive.value || api !== liveDocumentApi.value || api.isDisposed || api.id !== model.value.id
      || event.unitId !== api.id || state.modelRevision !== api.getModelRevision() || documentInputComposing.value) return
    const currentState = api.getInputState()
    if (currentState?.generation !== state.generation || currentState.valid || !sameDocumentNoteTableFocus(currentState.noteTable, state.noteTable)) return
    const next = api.getModel(), focus = resolveDocumentNoteTableFocus(next, state.noteTable, permissionContext.value)
    if (!focus || epoch !== inputStateEpoch) return
    if (model.value !== next) model.value = next
    showNoteObject(focus, false, restoreFocus && controlFocusReleased())
    return
  }
  if (state?.noteObject && !state.valid) {
    if (!inputStateActive.value || api !== liveDocumentApi.value || api.isDisposed || api.id !== model.value.id || event.unitId !== api.id
      || state.modelRevision !== api.getModelRevision() || documentInputComposing.value) return
    const currentState = api.getInputState()
    if (currentState?.generation !== state.generation || !sameDocumentNoteObjectFocus(currentState.noteObject, state.noteObject)) return
    const next = api.getModel(), focus = resolveDocumentNoteObjectFocus(next, state.noteObject, permissionContext.value)
    if (!focus || epoch !== inputStateEpoch) return
    if (model.value !== next) model.value = next
    showNoteObject(focus, false, restoreFocus && controlFocusReleased())
    return
  }
  if (!current() || !state) return
  noteObjectFocus.value = undefined
  noteTableFocus.value = undefined
  const next = api.getModel()
  applyingInputState = true
  try {
    if (next !== model.value) {
      model.value = next
      documentTitle.value = next.name
      paperSize.value = documentPaperSize(next.page)
      orientation.value = documentPageOrientation(next)
    }
    if (state.location.kind === DocInputKind.Body) {
      const range = state.location.selection, host = state.location.host
      if (!sameDocumentBlockHost(host, editingHost.value) || legacyStoryActive.value || JSON.stringify(selection.value) !== JSON.stringify(range)) canvasRef.value?.cancelInput(false)
      if (host && !editingHost.value && !returnBodySelection.value) returnBodySelection.value = sanitizeDocumentInputSelection(model.value, selection.value)
      updateBlockHostInspection(next, host, state.location.stored === true, state.location.stored === true)
      editingHost.value = host ? { ...host } : undefined
      if (host?.kind === DocHostKind.Story) {
        const area = host.story.toLowerCase().includes('header') ? 'header' : 'footer'
        const page = findDocumentStoryPage(layout.value, { area, sectionId: host.sectionId, story: host.story, preferredPage: storyLocation.value?.page })
        if (!storyLocation.value) { previousStoryTab.value = activeTab.value; headerFooterRibbonVisible.value = true }
        if (state.location.stored) storyLocation.value = undefined
        else if (page !== undefined) storyLocation.value = { page, area }
      } else {
        storyLocation.value = undefined
        headerFooterRibbonVisible.value = false
        if (activeTab.value === 'header-footer') activeTab.value = previousStoryTab.value
        if (!host) returnBodySelection.value = undefined
      }
      selection.value = cloneDocumentSelection(range)
      if (activeContentControlId.value) {
        try { resolveDocumentContentControlTextInputId(editingModel.value, range, activeContentControlId.value) }
        catch (error) {
          if (!(error instanceof RangeError)) throw error
          activeContentControlId.value = undefined
          activeContentControlPopupMode.value = 'value'
        }
      }
      visibleBlockId.value = range.focus.cellBlockId ?? range.focus.blockId
      if (outlineNavigationTarget.value !== visibleBlockId.value) outlineNavigationTarget.value = undefined
      void nextTick(() => { if (restoreFocus && controlFocusReleased() && inputFocusAvailable() && current() && sameDocumentBlockHost(host, editingHost.value)) canvasRef.value?.focus() })
      return
    }
  } finally { applyingInputState = false }
  if (state.location.kind !== DocInputKind.Story) return
  const range = state.location.range
  void nextTick(() => {
    if (!current()) return
    const area = range.story.toLowerCase().includes('header') ? 'header' : 'footer'
    const page = findDocumentStoryPage(layout.value, { area, sectionId: range.sectionId, story: range.story, preferredPage: storyLocation.value?.page })
    if (pageMode.value !== 'traditional' || page === undefined) return
    const previous = currentStoryRange.value
    if (!previous || previous.sectionId !== range.sectionId || previous.story !== range.story || previous.start !== range.start || previous.end !== range.end) canvasRef.value?.cancelInput(false)
    applyingInputState = true
    try {
      const enteringStory = !storyLocation.value
      if (enteringStory) { previousStoryTab.value = activeTab.value; headerFooterRibbonVisible.value = true }
      if (!returnBodySelection.value) returnBodySelection.value = sanitizeDocumentInputSelection(model.value, selection.value)
      editingHost.value = undefined
      blockHostInspection.value = undefined
      selection.value = sanitizeDocumentInputSelection(model.value, returnBodySelection.value)
      storyLocation.value = { page, area }
      storySelection.value = { start: range.start, end: range.end }
      if (enteringStory && headerFooterRibbonVisible.value) activeTab.value = 'header-footer'
    } finally { applyingInputState = false }
    void nextTick(() => { if (restoreFocus && controlFocusReleased() && inputFocusAvailable() && current()) canvasRef.value?.focusStory(range.start, range.end) })
  })
}
function publish(next: DocumentModel, preserveInputStyle = false) {
  if (!preserveInputStyle) clearInputMarks()
  next.name = documentTitle.value
  next.modified = true
  next.wordCount = textTargets(next).reduce((count, target) => count + runText(runsForTarget(next, target)).replace(/\s/g, '').length, 0)
  model.value = next
  emit('update:modelValue', next)
  emit('document-change', next)
}
function activateStoryBlockEditing(point?: DocumentSelection) {
  if (editingHost.value || !storyLocation.value || !storyKey.value) return
  const host: DocumentAuxiliaryBlockHost = { kind: 'story', sectionId: headerFooterSectionId.value, story: storyKey.value }
  const range = currentStoryRange.value ?? { start: 0, end: 0 }
  const scoped = documentModelForBlockHost(model.value, host)
  canvasRef.value?.cancelInput(false)
  selection.value = sanitizeDocumentInputSelection(scoped, point ?? documentBlockHostSelectionFromLegacyRange(model.value, host.sectionId, host.story, range.start, range.end))
  editingHost.value = host
  standalonePendingMarks.value = {}
  liveDocumentApi.value?.setInputSelection(selection.value, undefined, host)
}
function scheduleInputFocus(focus: () => void) {
  const epoch = inputStateEpoch, documentId = model.value.id, api = liveDocumentApi.value, userId = permissionContext.value.userId, workbench = workbenchRef.value
  void nextTick(() => {
    if (inputStateActive.value && !imageOverlayActive.value && !documentInputComposing.value && epoch === inputStateEpoch
      && documentId === model.value.id && api === liveDocumentApi.value && userId === permissionContext.value.userId && workbench === workbenchRef.value) focus()
  })
}
function captureNoteOverlayFocus(): () => void {
  const api = liveDocumentApi.value, source = model.value, session = api?.getInputState()
  const revision = api && !api.isDisposed ? api.getModelRevision() : undefined
  const epoch = inputStateEpoch, uiVersion = noteUiVersion, selected = cloneDocumentSelection(selection.value)
  const host = editingHost.value && { ...editingHost.value }
  return () => {
    if (!inputStateActive.value || documentInputComposing.value || epoch !== inputStateEpoch || uiVersion !== noteUiVersion
      || api !== liveDocumentApi.value || source.id !== model.value.id || notesPanelOpen.value || noteSettings.value?.open
      || modalOpen.value || imageOverlayActive.value || tableProperties.value?.open || pageSettingsOpen.value || headerFooterPanelOpen.value
      || permissionPanelOpen.value || tocDialog.value.open || !sameDocumentBlockHost(host, editingHost.value)
      || JSON.stringify(selected) !== JSON.stringify(selection.value)) return
    const latest = api?.getInputState()
    if (api ? api.isDisposed || api.getModelRevision() !== revision || (session ? !latest || latest.valid !== session.valid || latest.generation !== session.generation
      || latest.modelRevision !== session.modelRevision || !sameDocumentInputLocation(latest.location, session.location) : latest !== undefined) : source !== model.value) return
    if (!resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'view',
      permissionTargetsForSelection(editingModel.value, selected)).allowed) return
    canvasRef.value?.focus()
  }
}
function setNotesPanelOpen(open: boolean) {
  notesPanelOpen.value = open
  notesClosingFocus = open ? undefined : captureNoteOverlayFocus()
}
function onNotesPanelClosed() {
  const focus = notesClosingFocus; notesClosingFocus = undefined
  if (focus) scheduleInputFocus(focus)
}
function setNoteSettingsOpen(open: boolean) {
  if (!noteSettings.value) return
  noteSettings.value = { ...noteSettings.value, open }
  noteSettingsClosingFocus = open ? undefined : captureNoteOverlayFocus()
}
function onNoteSettingsClosed() {
  const focus = noteSettingsClosingFocus; noteSettingsClosingFocus = undefined
  if (focus) scheduleInputFocus(focus)
}
function syncCurrentInput(api: FDocument) {
  if (!inputStateActive.value || api !== liveDocumentApi.value || api.id !== model.value.id) return
  inputStateEpoch++
  canvasRef.value?.cancelInput(false)
  // A commit observer can close the document. Its missing session must not
  // turn a completed edit into a failed model read or restore an old focus.
  const state = api.getInputState()
  if (!state) return
  const next = api.getModel()
  model.value = next
  documentTitle.value = next.name
  if (state?.valid || state?.noteObject || state?.noteTable) applyInputState(api, { unitId: api.id, state })
  else if (!noteObjectFocus.value && !noteTableFocus.value) selection.value = sanitizeDocumentInputSelection(editingModel.value, selection.value)
}
function refreshStandaloneDocumentFieldCaches(locale: string, timestamp: number, feedback?: { selectionCurrent: boolean; modelRevision?: number }): boolean {
  const adapter = props.fieldCacheAdapter, source = model.value, epoch = inputStateEpoch
  const identity = adapter?.identity
  const state = adapter?.getState(), selected = cloneDocumentSelection(selection.value)
  if (!adapter || !state || state.unitId !== source.id || JSON.stringify(state.model) !== JSON.stringify(source)
    || !inputStateActive.value || documentInputComposing.value) return false
  const result = adapter.refresh({ unitId: state.unitId, expectedRevision: state.modelRevision,
    expectedHistoryGeneration: state.historyGeneration, inputGeneration: state.inputGeneration, locale, timestamp, selection: selected })
  if (!result.accepted) return false
  if (feedback) feedback.modelRevision = result.modelRevision
  const latest = adapter.getState()
  if (!result.selectionCurrent || !inputStateActive.value || documentInputComposing.value || liveDocumentApi.value
    || adapter !== props.fieldCacheAdapter || identity !== adapter.identity || source !== model.value || epoch !== inputStateEpoch
    || JSON.stringify(selection.value) !== JSON.stringify(selected) || !latest || latest.unitId !== state.unitId
    || latest.historyGeneration !== result.historyGeneration || latest.modelRevision !== result.modelRevision
    || JSON.stringify(latest.model) !== JSON.stringify(result.model)) {
    if (feedback) feedback.selectionCurrent = false
    return true
  }
  selection.value = result.selection
  if (result.changed) {
    model.value = result.model
    documentTitle.value = result.model.name
    emit('update:modelValue', result.model)
    emit('document-cache-change', result.model)
  }
  return true
}
function execute(command: DocumentCommand, restoreFocus = true, feedback?: { selectionCurrent: boolean; modelRevision?: number; error?: string; pasteReceipt?: string },
  sourceCommandId?: 'doc.command.insert-special-character', fromClipboard = false, fieldTarget?: DocumentSelection) {
  if (fieldTarget && (editingHost.value?.kind !== DocHostKind.Story || legacyStoryActive.value
    || command.id !== 'doc.command.insert-text' && command.id !== 'doc.command.insert-page-field')) return false
  if (noteObjectFocus.value) {
    if (!isDocumentImageCommand(command) || !('imageId' in command) || !sameDocumentBlockHost(command.host, noteObjectFocus.value.host)) return false
    const { host: _host, ...image } = command
    return executeNoteImage(image, feedback)
  }
  if (noteTableFocus.value) {
    if (!isDocumentNoteTableCommand(command) || command.host && !sameDocumentBlockHost(command.host, noteTableFocus.value.host)) return false
    const { host: _host, ...tableCommand } = command
    if ('selection' in tableCommand) return false
    return executeNoteTable(tableCommand, feedback)
  }
  if (tableInputCleared.value && !legacyStoryActive.value) return false
  const list = fieldTarget ? undefined : activeListSelection.value
  if (list && list.ranges.length > 1 && documentCommandSupportsListSelection(command)) {
    command = { ...command, listSelection: { markerBlockId: list.markerBlockId, mode: list.mode } }
  }
  const topLeftParagraph = (command.id === 'doc.command.set-paragraph-named-style' || command.id === 'doc.command.set-block-type') && command.tableScope === 'top-left'
  if ((command.id === 'doc.command.horizontal-line' || command.id === 'doc.command.insert-divider')
    && command.afterBlockId === undefined && (selectionHasCode.value || !legacyStoryActive.value && selection.value.tableSelection)) return false
  if ((command.id === 'doc.command.wrap-structured-block' || command.id === 'doc.command.wrap-column-group')
    && !nativeDocumentProtectionAllows(model.value, 'edit')) return false
  if (isDocumentFontCommand(command) && fontAssetsDisabled.value) return false
  if (command.id === SET_DOCUMENT_HEADING_COLLAPSED_COMMAND && (!inputStateActive.value || documentInputComposing.value || editingHost.value || legacyStoryActive.value)) return false
  if ((editingHost.value || legacyStoryActive.value)
    && (command.id === 'doc.command.insert-page-break'
      || command.id === 'doc.command.insert-column-break'
      || command.id === 'doc.command.insert-section-break')) return false
  if ((isDocumentStructureCommand(command) || isDocumentImageCommand(command) || isDocumentShapeCommand(command) || isDocumentChartCommand(command)||isDocumentDrawingCommand(command)|| isDocumentTableCommand(command)
    || ['doc.command.format-text', 'doc.command.change-font-size', 'doc.command.change-text-case', 'doc.command.format-paragraph', 'doc.command.set-block-type', 'doc.command.change-list-type',
      'docs-list.command.set-start-number', 'docs-list.command.set-glyph-type', 'docs-list.command.set-glyph-symbol', 'docs-list.command.set-prefix-suffix', 'docs-list.command.promote', 'docs-list.command.demote',
      'doc.command.restart-list-numbering', 'doc.command.continue-list-numbering', 'doc.command.set-list-nesting-level', 'doc.command.change-paragraph-indent', 'doc.command.toggle-paragraph-spacing',
      'doc.command.horizontal-line', 'doc.command.insert-divider', 'doc.command.insert-horizontal-line-bellow',
      'doc.command.create-table', 'doc.command.insert-table', 'docs.command.page-setup', DOCUMENT_WATERMARK_COMMAND].includes(command.id) || isDocumentBookmarkCommand(command))
    && (!inputStateActive.value || documentInputComposing.value)) return false
  if ((command.id === 'doc.command.format-paragraph' || command.id === 'doc.command.toggle-paragraph-spacing'
    || command.id.startsWith('docs-list.command.') || command.id === 'doc.command.change-list-type' || command.id === 'doc.command.set-block-type' && ['numbered', 'bullet', 'checklist'].includes(command.type))
    && !topLeftParagraph && paragraphFormattingDisabled.value) return false
  if (!command.host && legacyStoryActive.value && documentCommandSupportsBlockHost(command)
    && command.id !== 'doc.command.format-text' && command.id !== 'doc.command.clear-formatting'
    && command.id !== 'doc.command.change-font-size') {
    // Migrating a flat story range to its block host starts a new input session.
    // Capture pending caret formatting before that navigation clears it.
    if (command.id === 'doc.command.insert-text' || command.id === 'doc.command.insert-latex-formula') {
      command = { ...command, marks: { ...pendingMarks.value, ...command.marks } }
    }
    activateStoryBlockEditing()
  }
  // The legacy story transition above replaces the body selection with a host-local range.
  const editSelection = fieldTarget ?? selection.value
  if (editingHost.value && documentCommandSupportsBlockHost(command)) {
    if (command.host && !sameDocumentBlockHost(command.host, editingHost.value)) return false
    command = { ...command, host: { ...editingHost.value } }
  }
  if (isDocumentTableCommand(command)) {
    const state = documentTableCommandState(editingModel.value, selection.value, command, permissionContext.value)
    if (!state.available) { if (state.reason) notify(state.reason); return false }
  }
  if (topLeftParagraph && (!inputStateActive.value || documentInputComposing.value || (command.id === 'doc.command.set-block-type'
    ? !canFormatDocumentParagraphs(editingModel.value, selection.value, permissionContext.value, 'top-left')
    : !documentNamedParagraphStyleState(editingModel.value, selection.value, permissionContext.value, 'top-left').available))) return false
  if (command.id === 'doc.command.clear-formatting' && (applyingPainter || !clearFormattingState.value.available)) return false
  if (command.id === 'doc.command.change-font-size' && !fontSizeFormattingState.value.available) return false
  const documentApi = liveDocumentApi.value
  const fieldRefresh = command.id === 'doc.command.refresh-header-footer-fields' || command.id === 'doc.command.update-selected-fields'
  const derivedFieldRefresh = (command.id === 'doc.command.refresh-header-footer-fields' || command.id === 'doc.command.update-selected-fields') && command.onOpen === true
  if (documentApi && documentApi.id !== model.value.id) { notify('文档切换尚未完成，请稍后重试。'); return false }
  if ((command.id === 'doc.command.clear-formatting' || command.id === 'doc.command.format-text' || command.id === 'doc.command.change-font-size') && !command.story && currentStoryRange.value) command = { ...command, story: currentStoryRange.value }
  const targets = command.id === 'docs.command.page-setup' || command.id === DOCUMENT_WATERMARK_COMMAND || isDocumentFontCommand(command) ? []
    : (command.id === 'doc.command.clear-formatting' || command.id === 'doc.command.format-text' || command.id === 'doc.command.change-font-size') && command.story ? [{ scope: 'section' as const, id: command.story.sectionId }]
    : command.host ? permissionTargetsForSelection(editingModel.value, editSelection)
    : 'sectionId' in command ? [{ scope: 'section' as const, id: command.sectionId }] : permissionTargetsForSelection(editingModel.value, editSelection)
  if (command.id !== 'doc.command.set-document-permission-rules' && command.id !== 'doc.command.insert-table' && command.id !== 'doc.command.create-table' && command.id !== 'docs.command.page-setup' && command.id !== DOCUMENT_WATERMARK_COMMAND && !isDocumentBookmarkCommand(command) && !isDocumentTableCommand(command) && !isDocumentImageCommand(command) && !isDocumentShapeCommand(command) && !isDocumentChartCommand(command) && !isDocumentDrawingCommand(command) && !fieldRefresh && !topLeftParagraph && !canDocumentPermission('edit', targets)) return false
  // Clear exits the local painter session even if the content command is later cancelled.
  const clearing = command.id === 'doc.command.clear-formatting'
  if (clearing) applyingPainter = true
  try {
    if (clearing) painter.value = undefined
    if (derivedFieldRefresh && !documentApi) {
      if (command.id !== 'doc.command.refresh-header-footer-fields') return false
      return refreshStandaloneDocumentFieldCaches(command.locale, command.timestamp, feedback)
    }
    const textInput = documentContentControlCommandIsTextInput(command)
    if (textInput && !documentContentControlCommandUsesWholeCellInput(command, editSelection)) {
      const controlId = resolveDocumentContentControlTextInputId(editingModel.value, editSelection,
        fieldTarget ? undefined : command.activeContentControlId ?? activeContentControlId.value)
      command = { ...command, activeContentControlId: controlId }
    }
    const clearedStory = command.id === 'doc.command.clear-formatting' && command.story
      ? prepareDocumentStoryClearFormatting(model.value, command.story, permissionContext.value)?.range : undefined
    const storyFormat = command.id === 'doc.command.format-text' && command.story
      ? prepareDocumentStoryTextFormatting(model.value, command.story, documentRunFormatPatch(command.patch, command.clearFields), permissionContext.value) : undefined
    const collapsedFormat = !documentApi ? prepareCollapsedDocumentInputFormat(model.value,
      { unitId: model.value.id ?? 'standalone', selection: selection.value, command }, permissionContext.value, pendingMarks.value) : undefined
    const clearedInput = prepareDocumentClearFormattingInput(model.value,
      { unitId: model.value.id ?? 'standalone', selection: selection.value, command }, permissionContext.value)
    if (collapsedFormat) {
      standalonePendingMarks.value = { ...standalonePendingMarks.value, ...collapsedFormat.patch }
      colorMemory.value = rememberDocumentColors(colorMemory.value, command)
      const location = collapsedFormat.location
      if (restoreFocus) scheduleInputFocus(() => location.kind === DocInputKind.Story ? canvasRef.value?.focusStory(location.range.start, location.range.end) : canvasRef.value?.focus())
      return true
    }
    const nextCommand = !fieldTarget && !documentApi && (command.id === 'doc.command.insert-text' || command.id === 'doc.command.insert-latex-formula') ? { ...command, marks: { ...pendingMarks.value, ...command.marks } } : command
    if (documentApi) {
      const globalCommand = command.id === 'docs.command.page-setup' || command.id === DOCUMENT_WATERMARK_COMMAND || isDocumentBookmarkCommand(command) || isDocumentFontCommand(command)
      const pageInput = globalCommand ? documentApi.getInputState() : undefined
      const pageHistoryGeneration = globalCommand ? documentApi.getHistoryGeneration() : undefined
      const result: DocumentEditorCommandResult & { pasteReceipt?: string } = fromClipboard && isDocumentClipboardCommand(nextCommand)
        ? documentApi.executeClipboardCommand(nextCommand, selection.value) : documentApi.executeCommand(nextCommand, editSelection, sourceCommandId)
      if (result.accepted === false) { if (feedback) feedback.error = '命令已取消。'; return false }
      if (feedback) { feedback.modelRevision = result.modelRevision; feedback.pasteReceipt = result.pasteReceipt }
      const latestPageInput = globalCommand ? documentApi.getInputState() : undefined
      const pageCurrent = !globalCommand || documentApi.getHistoryGeneration() === pageHistoryGeneration
        && documentApi.getModelRevision() === result.modelRevision && (!pageInput?.valid || latestPageInput?.valid === true
          && latestPageInput.generation === pageInput.generation + (result.changed ? 1 : 0)
          && sameDocumentInputLocation(latestPageInput.location, pageInput.location))
      if (result.selectionCurrent === false || !pageCurrent || documentApi !== liveDocumentApi.value || documentApi.id !== model.value.id || !inputStateActive.value) {
        if (feedback) feedback.selectionCurrent = false
        syncCurrentInput(documentApi)
        return true
      }
      const next = documentApi.getModel()
      if (result.stored === true || blockHostInspection.value?.stored === true) {
        updateBlockHostInspection(next, result.host, result.stored === true, result.stored === true)
        editingHost.value = result.host ? { ...result.host } : undefined
        storyLocation.value = undefined
      }
      selection.value = result.selection
      if (result.changed) {
        model.value = next
        documentTitle.value = next.name
        emit('update:modelValue', next)
        if (derivedFieldRefresh) emit('document-cache-change', next)
        else emit('document-change', next)
      }
    } else {
      const next = cloneDocument(model.value)
      selection.value = isDocumentFontCommand(nextCommand) ? executeDocumentCommand(next, selection.value, nextCommand, permissionContext.value)
        : applyDocumentEditorCommand(next, { unitId: next.id ?? '', selection: editSelection, command: nextCommand }, permissionContext.value)
      if (JSON.stringify(next) !== JSON.stringify(model.value)) publish(next, command.id === 'doc.command.insert-text' || command.id === 'docs.command.page-setup' || command.id === DOCUMENT_WATERMARK_COMMAND || isDocumentBookmarkCommand(command) || isDocumentFontCommand(command))
    }
    if (textInput) {
      const control = command.activeContentControlId && documentContentControlInHost(editingModel.value, command.activeContentControlId)
      activeContentControlId.value = control && !selection.value.tableSelection && sameTarget(selection.value.anchor, selection.value.focus)
        && (selection.value.focus.cellBlockId ?? selection.value.focus.blockId) === control.blockId
        && selection.value.anchor.offset >= control.startOffset && selection.value.anchor.offset <= control.endOffset
        && selection.value.focus.offset >= control.startOffset && selection.value.focus.offset <= control.endOffset ? control.id : undefined
    }
    if (command.id === 'doc.command.clear-formatting') {
      if (!clearedInput) clearInputMarks()
      else if (!documentApi) standalonePendingMarks.value = { ...clearedInput.patch }
      if (clearedStory && clearedStory.sectionId === headerFooterSectionId.value && clearedStory.story === storyKey.value) {
        storySelection.value = { start: clearedStory.start, end: clearedStory.end }
      }
    }
    if (!documentApi && command.id !== 'doc.command.insert-text' && command.id !== 'docs.command.page-setup' && command.id !== DOCUMENT_WATERMARK_COMMAND && !isDocumentBookmarkCommand(command) && !collapsedFormat && !clearedInput && !fieldRefresh) standalonePendingMarks.value = {}
    if (outlineNavigationTarget.value !== (selection.value.focus.cellBlockId ?? selection.value.focus.blockId)) outlineNavigationTarget.value = undefined
    colorMemory.value = rememberDocumentColors(colorMemory.value, command)
    if (command.id === 'doc.command.table-set-background' && typeof command.color === 'string') tableColors.value = { ...tableColors.value, background: command.color }
    if (command.id === 'doc.command.table-set-border-color' && typeof command.color === 'string') tableColors.value = { ...tableColors.value, border: command.color }
    if (restoreFocus) scheduleInputFocus(() => {
      const range = clearedStory ?? storyFormat?.range ?? (command.id === 'doc.command.change-font-size' ? command.story : undefined)
      if (range && range.sectionId === headerFooterSectionId.value && range.story === storyKey.value) canvasRef.value?.focusStory(range.start, range.end)
      else canvasRef.value?.focus()
    })
    return true
  } catch (error) {
    if (feedback) feedback.error = error instanceof Error ? error.message : String(error)
    notify(error instanceof Error ? error.message : String(error))
    if (restoreFocus) scheduleInputFocus(() => canvasRef.value?.focus())
    return false
  } finally {
    if (clearing) applyingPainter = false
  }
}
function captureStructureTarget(requireEdit = true, passiveHover = false): StructureDialogTarget | undefined {
  if (!inputStateActive.value || documentInputComposing.value || requireEdit && !canEditContextSelection.value) return undefined
  if (legacyStoryActive.value) activateStoryBlockEditing()
  const api = liveDocumentApi.value, source = model.value, input = api && captureInputSession(passiveHover ? undefined : source)
  if (api && (api.id !== source.id || (input ? !input.valid || input.location.kind !== DocInputKind.Body : !passiveHover))) return undefined
  return { unitId: source.id ?? '', source, api, userId: permissionContext.value.userId, ...(api ? { revision: api.getModelRevision(), historyGeneration: api.getHistoryGeneration(), inputGeneration: input?.generation,
    ...(passiveHover && !input ? { passiveHover: true as const } : {}) }
    : { standaloneSnapshot: JSON.stringify(source), standaloneEpoch: inputStateEpoch, standaloneParentSource: props.modelValue }), selection: cloneDocumentSelection(selection.value), ...(editingHost.value ? { host: { ...editingHost.value } } : {}) }
}
function structureTargetCurrent(target: StructureDialogTarget): boolean {
  if (!inputStateActive.value || documentInputComposing.value || target.unitId !== (model.value.id ?? '') || target.api !== liveDocumentApi.value
    || target.userId !== undefined && target.userId !== permissionContext.value.userId
    || !sameDocumentBlockHost(target.host, editingHost.value) || JSON.stringify(target.selection) !== JSON.stringify(selection.value)) return false
  if (!target.api) return documentStandaloneStructureTargetCurrent(target, { model: model.value, epoch: inputStateEpoch, parentSource: props.modelValue })
  const state = captureInputSession()
  const current = target.passiveHover ? !state && target.source === model.value && !target.api.isDisposed
    : !!state?.valid && state.location.kind === DocInputKind.Body && state.generation === target.inputGeneration
  return current && target.api.getModelRevision() === target.revision && target.api.getHistoryGeneration() === target.historyGeneration
}
function structuredCanvasTargetCurrent(target: DocumentStructuredCanvasTarget): boolean {
  if (target.userId !== undefined && target.userId !== permissionContext.value.userId) return false
  return documentStructuredCanvasTargetCurrent(target, { source: model.value, selection: selection.value, host: editingHost.value,
    session: captureInputSession(), requireSession: !!liveDocumentApi.value,
    disabled: !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value })
}
function onStructuredCanvasCommand(request: DocumentStructuredCanvasCommandRequest) {
  const accepted = structuredCanvasTargetCurrent(request) && execute(request.command, !request.keepOpen)
  request.onResult?.(!!accepted)
}
function onStructuredCanvasOperation(request: DocumentStructuredCanvasOperationRequest) {
  if (!structuredCanvasTargetCurrent(request)) return
  if (isDocumentChartUiCommand(request.id)) {
    const params = documentChartUiInput(request.params)
    requestChartUiCommand(request.id, bindWorkbookCommandGuard(params, () => {
      if (!structuredCanvasTargetCurrent(request)) throw new RangeError('图表上下文的文档或输入位置已改变。')
    }))
    return
  }
  const command = documentLatexCommandFromMenu(request.id, request.params)
  if (command) {
    if (selectedLatexFormula(editingModel.value, request.selection)?.rangeId === command.rangeId) execute(command)
    return
  }
  onRibbonExecute(request.id, request.params)
}
function onLatexCanvasEdit(request: DocumentLatexCanvasEditRequest) {
  if (documentLatexCanvasRequestCurrent(request, { source: model.value, selection: selection.value, host: editingHost.value,
    session: captureInputSession(), requireSession: !!liveDocumentApi.value,
    disabled: !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value })) openLatexPanel(request.rangeId)
}
function closeStructureDialog(target?: StructureDialogTarget) {
  if (target && structureTargetCurrent(target)) {
    scheduleInputFocus(() => { if (structureTargetCurrent(target)) canvasRef.value?.focus() })
  }
}
function openCodeBlockPanel(blockId?: string, focus?: 'font' | 'language' | 'settings') {
  if (codeDialogComposing.value) return
  const target = captureStructureTarget()
  if (!target || selection.value.tableSelection) return
  const block = blockId ? findDocumentBlock(editingModel.value, blockId) : activeCodeBlock.value
  const data = block && codeBlockData(block)
  if (blockId && !data) return
  codeDialogTarget.value = target; codeDialogBlockId.value = block?.id; codeDialogFocus.value = focus; codeDialogData.value = data ? { ...data } : undefined; codeBlockPanelOpen.value = true
}
function applyCodeBlock(data: DocumentCodeBlockData) {
  if (!codeBlockPanelOpen.value || codeDialogComposing.value) return
  const target = codeDialogTarget.value
  if (!target || !structureTargetCurrent(target)) { notify('文档或代码块输入位置已变化，请重新打开代码块设置。'); return }
  const existing = codeDialogBlockId.value ? findDocumentBlock(editingModel.value, codeDialogBlockId.value) : undefined,
    patch = { language: data.language, showLineNumbers: data.lineNumbers, tabSize: data.tabSize ?? 4, wrap: data.wrap ?? true }
  const command: DocumentCommand = existing && codeBlockData(existing)
    ? { id: 'doc.command.update-code-block', blockId: existing.id, source: data.source, patch, ...(data.fontFamily === undefined ? {} : { fontFamily: data.fontFamily }) }
    : { id: 'doc.command.insert-structured-block', blockType: 'code', source: data.source, code: patch, ...(data.fontFamily === undefined ? {} : { fontFamily: data.fontFamily }) }
  if (execute(command)) codeBlockPanelOpen.value = false
}
function openStructurePanel(kind: 'quote' | 'callout' | 'columns', blockId?: string) {
  if (!nativeDocumentProtectionAllows(model.value, 'edit') || editingDisabled.value) return
  const target = captureStructureTarget()
  if (!target) return
  const block = blockId ? findDocumentBlock(editingModel.value, blockId) : documentStructuredBlockAtSelection(editingModel.value, target.selection, kind)
  if ((blockId && block?.type !== kind) || (!block && !structureInsertion.value.wrap.available)) return
  structureDialog.value = { open: true, kind, ...(block ? { block: cloneModel(block) } : {}), target }
}
function executeStructurePanelCommand(command: DocumentStructureCommand) {
  const dialog = structureDialog.value
  if (!dialog?.open || !canEditContextSelection.value || !nativeDocumentProtectionAllows(model.value, 'edit')) return
  if (!structureTargetCurrent(dialog.target)) { notify('文档或高级块范围已变化，请重新打开设置。'); return }
  if (execute(command)) structureDialog.value = { ...dialog, open: false }
}
function applyStructurePanel(value: DocumentStructurePanelValue) {
  const dialog = structureDialog.value
  if (!dialog || value.kind !== dialog.kind) return
  if (value.kind === 'callout') executeStructurePanelCommand(dialog.block
    ? value.textColor === undefined ? { id: 'docs-callout.command.update', blockId: dialog.block.id, config: value.config }
      : { id: 'doc.command.update-callout', blockId: dialog.block.id, patch: value.config, textColor: value.textColor }
    : { id: 'doc.command.wrap-structured-block', blockType: 'callout', callout: value.config, ...(value.textColor === undefined ? {} : { textColor: value.textColor }) })
  else if (value.kind === 'quote') executeStructurePanelCommand(dialog.block
    ? { id: 'docs-quote.command.update-style', blockId: dialog.block.id, ...value.style }
    : { id: 'doc.command.wrap-structured-block', blockType: 'quote', quote: value.style })
  else {
    const { columnCount, gap, horizontalPadding, minHeight, layout: columnLayout, responsive, widthRatios, minWidths } = value
    executeStructurePanelCommand(dialog.block ? { id: 'doc.command.update-column-group', blockId: dialog.block.id,
      patch: { gap, horizontalPadding, minHeight, layout: columnLayout, responsive }, widthRatios, minWidths }
      : { id: 'doc.command.wrap-column-group', columnCount, gap, horizontalPadding, minHeight, layout: columnLayout, responsive, widthRatios, minWidths })
  }
}
function showLatexPanel(rangeId?: string, initialLatex?: string): boolean {
  const target = captureStructureTarget()
  if (!target || selection.value.tableSelection || liveDocumentApi.value && !latexPopupOwner.value?.isCurrent()) return false
  const item = rangeId ? getLatexFormulas(editingModel.value).find(item => item.rangeId === rangeId) : activeLatexFormula.value
  if (rangeId && (!item || selectedLatexFormula(editingModel.value, target.selection)?.rangeId !== rangeId)) return false
  const state = documentLatexSelectionState(editingModel.value, target.selection, permissionContext.value)
  if (!state.available) { if (state.reason) notify(state.reason); return false }
  latexDialogTarget.value = target; latexDialogRangeId.value = item?.rangeId; latexDialogData.value = item ? { ...item.formula } : undefined
  latexDialogSource.value = initialLatex ?? item?.formula.latex ?? documentLatexSourceForSelection(editingModel.value, target.selection)
  latexError.value = ''; latexClosingTarget = undefined; latexEditorKey.value++; latexPanelOpen.value = true
  return true
}
function openLatexPanel(rangeId?: string) { requestLatexPopup(rangeId ? { rangeId } : {}) }
function requestLatexPopup(params?: unknown): boolean {
  const request = params ?? {}, api = liveDocumentApi.value
  if (!inputStateActive.value || documentInputComposing.value || latexComposing.value) return false
  try {
    assertDocumentLatexPopupRequest(request)
    if (legacyStoryActive.value) activateStoryBlockEditing()
    if (request.unitId !== undefined && request.unitId !== (model.value.id ?? '')) return false
    if (!api) {
      if (request.selection || request.startIndex !== undefined || request.segmentId !== undefined) return false
      return showLatexPanel(request.rangeId, request.initialLatex)
    }
    const input = captureInputSession()
    if (!input?.valid || input.location.kind !== DocInputKind.Body) return false
    return api.openLatexPopup({ ...request, expectedRevision: request.expectedRevision ?? api.getModelRevision(),
      expectedHistoryGeneration: request.expectedHistoryGeneration ?? api.getHistoryGeneration(), expectedInputGeneration: request.expectedInputGeneration ?? input.generation })
  } catch (cause) {
    const message = cause instanceof Error ? cause.message : t('document.latex.failed')
    if (latexPanelOpen.value) latexError.value = message
    else notify(message)
    return false
  }
}
function acceptLatexPopupTarget(target: DocumentLatexPopupTarget): boolean {
  const api = liveDocumentApi.value, current = api?.getInputState()
  if (!api || !inputStateActive.value || documentInputComposing.value || latexComposing.value || !latexPopupOwner.value?.isCurrent()
    || api.getModel() !== target.source || target.unitId !== model.value.id || target.unitId !== api.id || api.getModelRevision() !== target.modelRevision
    || api.getHistoryGeneration() !== target.historyGeneration || !current?.valid || current.location.kind !== DocInputKind.Body
    || current.generation !== target.inputGeneration) return false
  const targetLocation = { kind: 'body' as const, selection: target.selection, ...(target.host ? { host: target.host } : {}) }
  const viewMatches = () => sameDocumentInputLocation(targetLocation, { kind: 'body', selection: selection.value,
    ...(editingHost.value ? { host: editingHost.value } : {}) })
  const same = sameDocumentInputLocation(targetLocation, current.location)
  if (same && viewMatches()) {
    latexOpeningGeneration++; return showLatexPanel(target.rangeId, target.initialLatex)
  }
  const generation = ++latexOpeningGeneration
  latexClosingTarget = undefined; latexPanelOpen.value = false
  if (!same) api.setInputSelection(cloneDocumentSelection(target.selection), undefined, target.host)
  const next = api.getInputState()
  if (!next?.valid || !sameDocumentInputLocation(next.location, targetLocation)) return false
  // The workbench owns a normalized rendering snapshot; the API owns the live model.
  const inputGeneration = next.generation, viewSource = model.value
  void nextTick(() => {
    const latest = api.getInputState()
    if (generation !== latexOpeningGeneration || api !== liveDocumentApi.value || model.value !== viewSource || !inputStateActive.value
      || documentInputComposing.value || !latexPopupOwner.value?.isCurrent() || api.getModelRevision() !== target.modelRevision
      || api.getModel() !== target.source
      || api.getHistoryGeneration() !== target.historyGeneration || !latest?.valid || latest.location.kind !== DocInputKind.Body
      || latest.generation !== inputGeneration || !sameDocumentInputLocation(latest.location, targetLocation) || !viewMatches()) return
    showLatexPanel(target.rangeId, target.initialLatex)
  }).catch((cause: unknown) => {
    if (generation === latexOpeningGeneration && api === liveDocumentApi.value && inputStateActive.value) notify(cause instanceof Error ? cause.message : t('document.latex.failed'))
  })
  return true
}
function closeLatexPopup(force = false): boolean {
  if (!force && latexComposing.value) return false
  latexOpeningGeneration++
  latexClosingTarget = force ? undefined : latexPanelOpen.value ? latexDialogTarget.value : undefined
  latexPanelOpen.value = false
  if (force) { latexDialogTarget.value = undefined; latexComposing.value = false }
  return true
}
function insertLatexTemplateDraft(templateId: string): boolean {
  if (!latexPanelOpen.value || latexReadOnly.value || latexComposing.value || !getDocumentLatexTemplate(templateId)) return false
  return latexPanelRef.value?.insertTemplate(templateId) ?? false
}
function requestLatexTemplate(params: unknown): boolean {
  if (!params || typeof params !== 'object' || !('templateId' in params) || typeof params.templateId !== 'string') return false
  if (!latexPanelOpen.value || latexReadOnly.value || latexComposing.value) return false
  try { return liveDocumentApi.value ? liveDocumentApi.value.insertLatexTemplate(params.templateId) : insertLatexTemplateDraft(params.templateId) }
  catch (cause) { latexError.value = cause instanceof Error ? cause.message : t('document.latex.failed'); return false }
}
function closeLatexPanel(open: boolean) {
  if (open) { latexPanelOpen.value = true; return }
  try {
    if (liveDocumentApi.value) { if (!liveDocumentApi.value.closeLatexPopup()) latexError.value = '关闭操作已取消。' }
    else closeLatexPopup()
  } catch (cause) { latexError.value = cause instanceof Error ? cause.message : t('document.latex.failed') }
}
function onLatexPanelClosed() {
  if (latexPanelOpen.value) return
  const target = latexClosingTarget; latexClosingTarget = undefined
  closeStructureDialog(target)
}
function applyLatexFormula(data: { latex: string; mode: LatexFormulaMode }) {
  const target = latexDialogTarget.value
  if (!target || !structureTargetCurrent(target)) { latexError.value = t('document.latex.stale'); return }
  const rangeId = latexDialogRangeId.value
  if (rangeId && !getLatexFormulas(editingModel.value).some(item => item.rangeId === rangeId)) { latexError.value = t('document.latex.stale'); return }
  const command: DocumentCommand = rangeId ? { id: 'doc.command.update-latex-formula', rangeId, latex: data.latex }
    : { id: 'doc.command.insert-latex-formula', latex: data.latex, mode: data.mode }
  const feedback: { selectionCurrent: boolean; error?: string } = { selectionCurrent: true }
  latexError.value = ''
  if (!execute(command, false, feedback)) { latexError.value = feedback.error ?? t('document.latex.failed'); return }
  latexClosingTarget = feedback.selectionCurrent ? captureStructureTarget() : undefined
  latexPanelOpen.value = false
}
function insertNote(kind: DocumentNoteKind) {
  if (!noteInsertState.value.available) { notify(noteInsertState.value.reason ?? '当前不能插入注释。'); return }
  executeNoteMutation({ type: 'insert', kind, selection: cloneDocumentSelection(selection.value) })
}
/** API feedback protects observer re-entry; standalone editing uses the same candidate planner. */
function executeNoteMutation(request: DocumentNoteMutationRequest, source = model.value): boolean {
  if (!inputStateActive.value || documentInputComposing.value || source !== model.value) { notesError.value = '文档或输入位置已变化，请重新执行注释操作。'; return false }
  const api = liveDocumentApi.value, previousHost = editingHost.value && { ...editingHost.value }, previousSelection = cloneDocumentSelection(selection.value)
  const previousStory = storyLocation.value && { ...storyLocation.value }, dialog = noteSettings.value, uiVersion = noteUiVersion
  const savedBody = !previousHost && !legacyStoryActive.value ? sanitizeDocumentInputSelection(source, previousSelection) : returnBodySelection.value
  if (api && api.id !== source.id) { notesError.value = '文档切换尚未完成，请稍后重试。'; return false }
  notesError.value = ''
  try {
    if (api) {
      const result = api.executeNoteCommand(request)
      const inputCurrent = () => {
        const state = api.getInputState()
        return result.selectionCurrent && api === liveDocumentApi.value && api.id === model.value.id && inputStateActive.value
          && !documentInputComposing.value && state?.valid === true && state.modelRevision === result.modelRevision
          && api.getModelRevision() === result.modelRevision && state.generation === result.inputGeneration
          && state.location.kind === DocInputKind.Body && sameDocumentBlockHost(state.location.host, result.host)
          && (!result.selection || JSON.stringify(state.location.selection) === JSON.stringify(result.selection))
      }
      if (!inputCurrent()) { syncCurrentInput(api); return false }
      const next = api.getModel()
      if (result.selection) {
        canvasRef.value?.cancelInput(false)
        updateBlockHostInspection(next, result.host)
        editingHost.value = result.host ? { ...result.host } : undefined
        selection.value = cloneDocumentSelection(result.selection)
        storyLocation.value = undefined
        if (result.host) returnBodySelection.value = savedBody
        else if (!result.host) returnBodySelection.value = undefined
      }
      if (result.changed) {
        model.value = next; documentTitle.value = next.name; emit('update:modelValue', next)
        if (!inputCurrent()) { syncCurrentInput(api); return false }
        emit('document-change', next)
      }
      if (!inputCurrent()) { syncCurrentInput(api); return false }
      const epoch = inputStateEpoch, generation = result.inputGeneration, revision = result.modelRevision
      scheduleInputFocus(() => {
        const latest = api.getInputState()
        if (epoch === inputStateEpoch && latest?.valid && latest.generation === generation && latest.modelRevision === revision
          && api.getModelRevision() === revision && sameDocumentBlockHost(result.host, editingHost.value)) canvasRef.value?.focus()
      })
    } else {
      const plan = prepareDocumentNoteMutation(source, request, permissionContext.value)
      if (!plan.changed) return true
      const deletedActive = request.type === 'delete' && previousHost?.kind === DocHostKind.Note && previousHost.noteKind === request.kind && previousHost.noteId === request.noteId
      const usePlannedSelection = request.type === 'insert' || deletedActive
      const nextSelection = usePlannedSelection && plan.selection ? plan.selection : mapDocumentNoteSelection(source, plan.model, previousSelection, previousHost)
      const host = usePlannedSelection ? plan.host : previousHost
      canvasRef.value?.cancelInput(false)
      if (source !== model.value || api !== liveDocumentApi.value || !inputStateActive.value) return false
      clearInputMarks()
      updateBlockHostInspection(plan.model, host)
      editingHost.value = host ? { ...host } : undefined; storyLocation.value = request.type === 'settings' ? previousStory : undefined
      selection.value = cloneDocumentSelection(nextSelection)
      returnBodySelection.value = host || request.type === 'settings' && previousStory ? savedBody : undefined
      const epoch = inputStateEpoch
      publish(plan.model)
      if (epoch !== inputStateEpoch || api !== liveDocumentApi.value || !inputStateActive.value || documentInputComposing.value
        || model.value !== plan.model || !sameDocumentBlockHost(host, editingHost.value)
        || JSON.stringify(nextSelection) !== JSON.stringify(selection.value)) return false
      scheduleInputFocus(() => canvasRef.value?.focus())
    }
    if (request.type === 'insert' && noteUiVersion === uiVersion) {
      notesPanelOpen.value = false
      if (noteSettings.value === dialog) noteSettings.value = undefined
    }
    return true
  } catch (error) { notesError.value = error instanceof Error ? error.message : String(error); notify(notesError.value); return false }
}
function applyNotes(kind: DocumentNoteKind, values: Record<string, string>) {
  executeNoteMutation({ type: 'update-text', kind, values })
}
function removeNote(kind: DocumentNoteKind, id: string) {
  executeNoteMutation({ type: 'delete', kind, noteId: id })
}
function moveNoteToCaret(kind: DocumentNoteKind, id: string) {
  if (!noteInsertState.value.available || !selectionCollapsed(selection.value)) return
  const point = selection.value.focus
  executeNoteMutation({ type: 'move', kind, noteId: id, destination: { blockId: point.cellBlockId ?? point.blockId, offset: point.offset } })
}
function navigateToNote(kind: DocumentNoteKind, id: string) {
  navigateNote(kind, id, true)
}
function openNoteCanvas(kind: DocumentNoteKind, id: string) {
  navigateNote(kind, id, false)
}
function onNoteCanvasNavigation(request: DocumentNoteCanvasNavigationRequest) {
  if (!documentNoteCanvasRequestCurrent(request, { source: model.value, host: editingHost.value, session: captureInputSession(),
    requireSession: !!liveDocumentApi.value, disabled: !inputStateActive.value || documentInputComposing.value, permission: permissionContext.value })) return
  if (request.type === 'body') { activateNotePosition({ selection: collapsedSelection(request.point) }); return }
  if (request.tableSelection) {
    const focus = documentNoteTablePosition(model.value, { kind: 'note', noteKind: request.kind, noteId: request.noteId },
      permissionContext.value, request.tableSelection)
    if (focus) activateNoteTable(focus)
    return
  }
  if (!request.toReference && request.point) {
    activateNotePosition({ host: { kind: 'note', noteKind: request.kind, noteId: request.noteId }, selection: collapsedSelection(request.point) })
  } else navigateNote(request.kind, request.noteId, request.toReference, request.imageId)
}
function releaseNoteObjectView(cleared = false) {
  if (!noteObjectFocus.value && !noteTableFocus.value && !(cleared && editingHost.value?.kind === DocHostKind.Note)) return
  noteTableFocus.value = undefined
  canvasRef.value?.cancelInput(false)
  noteObjectFocus.value = undefined
  editingHost.value = undefined
  blockHostInspection.value = undefined
  inspectionLayoutSource.value = undefined
  if (returnBodySelection.value) selection.value = sanitizeDocumentInputSelection(model.value, returnBodySelection.value)
  returnBodySelection.value = undefined
  if (cleared) {
    clearedTableInput.value = selection.value
    standalonePendingMarks.value = {}
    activeContentControlId.value = undefined
    clipboardRequest++
    clipboardMediaAbort?.abort()
    selectedDrawingRefs.value = []
    activeTab.value = 'references'
  }
  selectedImageId.value = undefined
  imageEditor.close(true)
}
function showNoteObject(focus: DocumentNoteObjectFocus | DocumentNoteTableFocus, inspect = false, restoreFocus = true) {
  const source = model.value, closingNotes = notesPanelOpen.value, api = liveDocumentApi.value
  const generation = api?.getInputState()?.generation
  if (!editingHost.value && !storyLocation.value) {
    previousStoryTab.value = activeTab.value
    returnBodySelection.value = cloneDocumentSelection(selection.value)
  }
  canvasRef.value?.cancelInput(false)
  if (api && generation !== api.getInputState()?.generation) return
  clipboardRequest++; clipboardMediaAbort?.abort(); abortPictureImageRead()
  standalonePendingMarks.value = {}; activeContentControlId.value = undefined
  painter.value = undefined; documentContextMenu.value = undefined; notesPanelOpen.value = false
  storyLocation.value = undefined; headerFooterRibbonVisible.value = false
  updateBlockHostInspection(source, focus.host, inspect)
  noteObjectFocus.value = 'imageId' in focus ? focus : undefined
  noteTableFocus.value = 'tableSelection' in focus ? focus : undefined
  if (noteTableFocus.value) {
    selectedImageId.value = undefined
    selectedDrawingRefs.value = []
    imageEditor.close(true)
  }
  editingHost.value = { ...focus.host }
  activeTab.value = 'tableSelection' in focus ? 'table' : 'references'
  const epoch = ++inputStateEpoch
  if (closingNotes) notesClosingFocus = captureNoteOverlayFocus()
  void nextTick(() => {
    if (epoch !== inputStateEpoch || !inputStateActive.value || model.value !== source || liveDocumentApi.value !== api
      || api && (api.isDisposed || generation !== api.getInputState()?.generation || !captureInputSession())
      || !sameDocumentBlockHost(editingHost.value, focus.host)) return
    if ('imageId' in focus) {
      if (!sameDocumentNoteObjectFocus(focus, noteObjectFocus.value) || !resolveDocumentNoteObjectFocus(source, focus, permissionContext.value)) return
      imageEditor.selectImages([focus.imageId])
    } else if (!sameDocumentNoteTableFocus(focus, noteTableFocus.value) || !resolveDocumentNoteTableFocus(source, focus, permissionContext.value)) return
    if (restoreFocus && inputFocusAvailable()) canvasRef.value?.focus()
  })
}
function activateNoteObject(focus: DocumentNoteObjectFocus, inspect = false) {
  const api = liveDocumentApi.value
  if (!api) { showNoteObject(focus, inspect); return }
  if (api.isDisposed || api.id !== model.value.id || !inputStateActive.value) return
  const previous = captureInputSession(model.value)
  if (!previous?.valid && !previous?.noteObject && !previous?.noteTable && !previous?.noteFocusCleared) return
  if (!api.setNoteObjectFocus(focus)) return
  const current = api.getInputState()
  if (api !== liveDocumentApi.value || !current || current.valid || current.modelRevision !== previous.modelRevision
    || current.generation !== previous.generation + 1 || !sameDocumentNoteObjectFocus(current.noteObject, focus)) return
  if (!sameDocumentNoteObjectFocus(noteObjectFocus.value, focus)) showNoteObject(focus, inspect)
  else if (inspect) updateBlockHostInspection(model.value, focus.host, true)
}
function activateNoteTable(focus: DocumentNoteTableFocus, inspect = false) {
  const api = liveDocumentApi.value
  if (!api) { showNoteObject(focus, inspect); return }
  if (api.isDisposed || api.id !== model.value.id || !inputStateActive.value) return
  const previous = captureInputSession(model.value)
  if (!previous?.valid && !previous?.noteObject && !previous?.noteTable && !previous?.noteFocusCleared) return
  if (!api.setNoteTableFocus(focus)) return
  const current = api.getInputState()
  if (api !== liveDocumentApi.value || !current || current.valid || current.modelRevision !== previous.modelRevision
    || current.generation !== previous.generation + 1 || !sameDocumentNoteTableFocus(current.noteTable, focus)) return
  if (!sameDocumentNoteTableFocus(noteTableFocus.value, focus)) showNoteObject(focus, inspect)
  else if (inspect) updateBlockHostInspection(model.value, focus.host, true)
}
function navigateNote(kind: DocumentNoteKind, id: string, toReference: boolean, imageId?: string) {
  if (!inputStateActive.value || documentInputComposing.value) return
  try {
    const position = documentNoteNavigationPosition(model.value, kind, id, toReference)
    if (!position && !toReference) {
      const focus = documentNoteObjectPosition(model.value, { kind: 'note', noteKind: kind, noteId: id }, permissionContext.value, imageId)
      if (focus) { activateNoteObject(focus); return }
      const table = imageId === undefined && documentNoteTablePosition(model.value, { kind: 'note', noteKind: kind, noteId: id }, permissionContext.value)
      if (table) { activateNoteTable(table); return }
    }
    if (!position) throw new RangeError('注释没有可访问的引用、段落、图片或表格。')
    activateNotePosition(position, false, { kind: 'note', noteKind: kind, noteId: id })
  } catch (error) { notify(error instanceof Error ? error.message : String(error)) }
}
function updateBlockHostInspection(source: DocumentModel, host?: DocumentAuxiliaryBlockHost, force = false, stored = false) {
  const required = !!host && (force || stored || blockHostInspection.value?.stored !== true && blockHostInspection.value?.documentId === source.id && sameDocumentBlockHost(blockHostInspection.value?.host, host) || host.kind === DocHostKind.NoteDecoration
    || host.kind === DocHostKind.Note && !documentNoteReferenceLocation(source, host.noteKind, host.noteId))
  if (!required || !host) { blockHostInspection.value = undefined; inspectionLayoutSource.value = undefined; return }
  if (blockHostInspection.value?.documentId === source.id && blockHostInspection.value?.stored === (stored ? true : undefined) && sameDocumentBlockHost(blockHostInspection.value?.host, host)) return
  blockHostInspection.value = { host: { ...host }, documentId: source.id,
    scroll: blockHostInspection.value?.scroll ?? canvasRef.value?.captureScrollOffset(), zoom: blockHostInspection.value?.zoom ?? zoom.value, ...(stored ? { stored: true as const } : {}) }
  inspectionLayout.value = emptyLayout(); inspectionLayoutSource.value = undefined
}
function openBlockHostInspection(source: DocumentModel, host: DocumentAuxiliaryBlockHost) {
  if (source !== model.value || !inputStateActive.value || documentInputComposing.value) return
  try {
    const scoped = documentModelForBlockHost(source, host), target = textTargets(scoped)[0]
    if (!target) {
      const focus = documentNoteObjectPosition(source, host, permissionContext.value)
      if (focus) activateNoteObject(focus, true)
      else {
        const table = documentNoteTablePosition(source, host, permissionContext.value)
        if (!table) throw new RangeError('此内容区没有可访问的段落、图片或表格。')
        activateNoteTable(table, true)
      }
      if (noteSettings.value?.source === source && sameDocumentBlockHost(editingHost.value, host)) noteSettings.value = undefined
      return
    }
    activateNotePosition({ host: { ...host }, selection: collapsedSelection({ ...target, offset: 0 }) }, true)
    if (noteSettings.value?.source === source && sameDocumentBlockHost(editingHost.value, host)) noteSettings.value = undefined
  } catch (error) { notify(error instanceof Error ? error.message : String(error)) }
}
function activateNotePosition(position: DocumentNoteNavigationPosition, inspect = false, origin?: DocumentAuxiliaryBlockHost) {
  const source = model.value, api = liveDocumentApi.value
  const previousSession = api ? captureInputSession(source) : undefined, closingNotes = notesPanelOpen.value
  if (api && (api.id !== source.id || !previousSession?.valid && !previousSession?.noteObject && !previousSession?.noteTable && !previousSession?.noteFocusCleared)) return
  const revision = api?.getModelRevision()
  const body = !editingHost.value && !legacyStoryActive.value ? sanitizeDocumentInputSelection(source, selection.value) : returnBodySelection.value
  const scoped = position.host ? documentModelForBlockHost(source, position.host) : source
  const targets = permissionTargetsForSelection(scoped, position.selection)
  const note = position.host?.kind === DocHostKind.Note ? position.host : origin
  if (position.host?.kind === DocHostKind.Note) targets.push(...documentNotePermissionTargets(source, position.host.noteKind, position.host.noteId))
  else if (note?.kind === DocHostKind.Note) targets.push({ scope: 'entity', id: documentBlockHostId(note) })
  if (!resolveDocumentPermission(source.permissionRules ?? [], permissionContext.value, 'view', targets).allowed) {
    notify('当前内容区没有查看权限。'); return
  }
  noteNavigationMemory.observe(source, { selection: selection.value, host: editingHost.value })
  canvasRef.value?.cancelInput(false)
  if (!previousSession?.noteObject && !previousSession?.noteTable && !previousSession?.noteFocusCleared) clearInputMarks()
  if (source !== model.value || api !== liveDocumentApi.value || !inputStateActive.value) return
  const afterMarks = api?.getInputState()
  if (api && (!afterMarks || api.getModelRevision() !== revision || previousSession?.valid
    && (!sameDocumentInputLocation(previousSession.location, afterMarks.location)
      || afterMarks.generation < previousSession.generation || afterMarks.generation > previousSession.generation + 1))) return
  if (!editingHost.value && !storyLocation.value) previousStoryTab.value = activeTab.value
  clipboardRequest++; abortPictureImageRead(); inputStateEpoch++
  if (previousSession?.noteObject && (afterMarks?.generation !== previousSession.generation
    || !sameDocumentNoteObjectFocus(previousSession.noteObject, afterMarks.noteObject))) return
  if (previousSession?.noteFocusCleared && (!afterMarks?.noteFocusCleared || previousSession.generation !== afterMarks.generation)) return
  if (previousSession?.noteTable && (afterMarks?.generation !== previousSession.generation
    || !sameDocumentNoteTableFocus(previousSession.noteTable, afterMarks.noteTable))) return
  noteObjectFocus.value = undefined
  noteTableFocus.value = undefined
  updateBlockHostInspection(source, position.host, inspect)
  editingHost.value = position.host ? { ...position.host } : undefined; storyLocation.value = undefined
  returnBodySelection.value = position.host ? body ?? sanitizeDocumentInputSelection(source, selection.value) : undefined
  selection.value = cloneDocumentSelection(position.selection); activeContentControlId.value = undefined
  notesPanelOpen.value = false; documentContextMenu.value = undefined; activeTab.value = 'references'
  if (api && !api.setInputSelection(position.selection, undefined, position.host)) { syncCurrentInput(api); return }
  const session = api?.getInputState(), epoch = inputStateEpoch
  const positionCurrent = sameDocumentBlockHost(position.host, editingHost.value)
    && JSON.stringify(position.selection) === JSON.stringify(selection.value)
    && (!api || session?.valid && api.getModelRevision() === revision && session.location.kind === DocInputKind.Body
      && sameDocumentBlockHost(session.location.host, position.host) && JSON.stringify(session.location.selection) === JSON.stringify(position.selection))
  if (closingNotes) notesClosingFocus = positionCurrent ? captureNoteOverlayFocus() : undefined
  scheduleInputFocus(() => {
    const current = api?.getInputState()
    if (epoch === inputStateEpoch && api === liveDocumentApi.value && inputStateActive.value && !documentInputComposing.value
      && (api ? api.id === model.value.id && current?.valid && api.getModelRevision() === revision && current.generation === session?.generation
        && current.modelRevision === session?.modelRevision && api.getModelRevision() === session?.modelRevision : source === model.value)
      && sameDocumentBlockHost(position.host, editingHost.value) && JSON.stringify(position.selection) === JSON.stringify(selection.value)) canvasRef.value?.focus()
  })
}
function adjacentNote(kind: DocumentNoteKind, direction: 'previous' | 'next') {
  const id = noteAdjacent.value[kind][direction]
  if (id) openNoteCanvas(kind, id)
}
function returnFromNote() {
  const host = editingHost.value
  if (host?.kind === DocHostKind.Note) navigateToNote(host.noteKind, host.noteId)
}
function openNoteSettings(kind: DocumentNoteKind) {
  if (!inputStateActive.value || documentInputComposing.value || !documentSupportsNotes(model.value)) return
  const host = editingHost.value, reference = host?.kind === DocHostKind.Note ? documentNoteReferenceLocation(model.value, host.noteKind, host.noteId) : undefined
  const sectionId = editingHost.value?.kind === DocHostKind.Story ? editingHost.value.sectionId
    : reference?.sectionId ?? currentStoryRange.value?.sectionId ?? sectionIdForBlock(model.value, returnBodySelection.value?.focus.blockId ?? selection.value.focus.blockId)
  notesError.value = ''
  noteSettingsClosingFocus = undefined
  noteSettings.value = { open: true, kind, sectionId, source: model.value, selection: cloneDocumentSelection(selection.value) }
}
function applyNoteSettings(source: DocumentModel, request: DocumentNoteMutationRequest) {
  const dialog = noteSettings.value
  if (dialog && dialog.source === source && executeNoteMutation(request, source) && noteSettings.value === dialog) noteSettings.value = undefined
}
function leaveCodeBlock(blockId: string) {
  execute({ id: 'doc.command.exit-structured-block', blockId })
}
function onUnresolvedTableInput(source: DocumentModel, previous: DocumentSelection) {
  if (source !== model.value || selection.value !== previous || !previous.tableSelection || !inputStateActive.value
    || legacyStoryActive.value || documentInputComposing.value) return
  const api = liveDocumentApi.value, state = api?.getInputState()
  if (api && (api.id !== source.id || api.getModel() !== source || state?.valid && (state.modelRevision !== api.getModelRevision()
    || state.location.kind !== DocInputKind.Body || !sameDocumentBlockHost(state.location.host, editingHost.value)
    || !sameDocumentTableViewSelection(previous.tableSelection, state.location.selection.tableSelection)))) return
  inputStateEpoch++
  clipboardMediaAbort?.abort()
  activeContentControlId.value = undefined
  activeContentControlPopupMode.value = 'value'
  const inactive = collapsedSelection({ ...previous.focus })
  clearedTableInput.value = inactive
  selection.value = inactive
  clearInputMarks()
}
function onCanvasSelection(value: DocumentSelection) {
  onSelection(value)
  if (commentDraftSelection.value || documentInputComposing.value || !inputStateActive.value
    || noteObjectFocus.value || noteTableFocus.value || legacyStoryActive.value) return
  const commentId = documentCommentAtSelection(visibleComments.value, selection.value)
  activeCommentId.value = commentId ?? ''
  if (commentId && !commentsPanelOpen.value) {
    paragraphSettingsPanelOpen.value = false
    sectionSettingsPanelOpen.value = false
    commentsPanelOpen.value = true
  }
}
function onSelection(value: DocumentSelection) {
  if (noteObjectFocus.value || noteTableFocus.value) return
  if (!sameDocumentInputLocation({ kind: 'body', selection: value }, { kind: 'body', selection: selection.value })) clipboardMediaAbort?.abort()
  if (!editingHost.value && !legacyStoryActive.value) value = normalizeDocumentHeadingSelection(model.value, value, headingVisibility.value)
  activeContentControlId.value = undefined
  activeContentControlPopupMode.value = 'value'
  standalonePendingMarks.value = {}
  selection.value = value
  visibleBlockId.value = value.focus.cellBlockId ?? value.focus.blockId
  if (outlineNavigationTarget.value !== (value.focus.cellBlockId ?? value.focus.blockId)) outlineNavigationTarget.value = undefined
  liveDocumentApi.value?.setInputSelection(value, undefined, editingHost.value, blockHostInspection.value?.stored === true)
}
function contentControlRequestCurrent(request: DocumentContentControlSelectionRequest, requireSession = false): boolean {
  return documentContentControlInteractionCurrent(request, {
    source: model.value, host: editingHost.value, session: captureInputSession(), requireSession: requireSession && !!liveDocumentApi.value,
    disabled: !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value,
  })
}
function onContentControlSignature(request: DocumentContentControlSelectionRequest) {
  if (contentControlRequestCurrent(request, true)) executeSelectedContentControlUiCommand(DOCUMENT_CONTENT_CONTROL_UI_COMMANDS.picture)
}

function onContentControlSelection(request: DocumentContentControlSelectionRequest) {
  if (!contentControlRequestCurrent(request)) return
  onSelection(cloneDocumentSelection(request.selection))
  activeContentControlId.value = request.controlId
  activeContentControlPopupMode.value = request.mode ?? 'value'
}
function contentControlPropertiesViewCurrent(): boolean {
  const owner = contentControlPropertiesTarget.value
  return !!owner && inputStateActive.value && !legacyStoryActive.value && owner.target.api === liveDocumentApi.value
    && (owner.target.userId === undefined || owner.target.userId === permissionContext.value.userId)
    && owner.target.unitId === model.value.id && sameDocumentBlockHost(owner.target.host, editingHost.value)
    && JSON.stringify(owner.target.selection) === JSON.stringify(selection.value)
    && selectedContentControlId.value === owner.controlId
    && resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'view',
      permissionTargetsForSelection(editingModel.value, owner.target.selection)).allowed
}
function contentControlPropertiesCurrent(): boolean {
  const owner = contentControlPropertiesTarget.value
  return !!owner && contentControlPropertiesViewCurrent() && structureTargetCurrent(owner.target)
}
const contentControlPropertiesStale = computed(() => {
  const owner = contentControlPropertiesTarget.value
  return !!owner && !structureTargetCurrent(owner.target)
})
function openContentControlProperties(): boolean {
  if (contentControlPanelOpen.value || legacyStoryActive.value) return false
  const controlId = selectedContentControlId.value, target = controlId && captureStructureTarget(false)
  if (!controlId || !target || !target.api) return false
  contentControlPropertiesTarget.value = { controlId, target }
  if (!contentControlPropertiesCurrent()) { contentControlPropertiesTarget.value = undefined; return false }
  canvasRef.value?.cancelContentControlPopup()
  contentControlPropertiesClosingTarget = undefined
  contentControlPanelOpen.value = true
  return true
}
function acceptContentControlUiRequest(api: FDocument, request: DocumentContentControlUiRequest): boolean {
  request.assertCurrent()
  const input = request.inputSession, current = api.getInputState()
  if (api !== liveDocumentApi.value || request.unitId !== model.value.id || request.source !== model.value
    || !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value
    || api.getCurrentUserId() !== request.userId || api.getModelRevision() !== request.revision
    || api.getHistoryGeneration() !== request.historyGeneration || !sameDocumentBlockHost(request.host, editingHost.value)
    || !input?.valid || !current?.valid || input.generation !== current.generation || input.modelRevision !== current.modelRevision
    || input.location.kind !== DocInputKind.Body || current.location.kind !== DocInputKind.Body
    || !sameDocumentInputLocation(input.location, current.location)
    || !sameDocumentInputLocation({ kind: DocInputKind.Body, selection: request.selection }, { kind: DocInputKind.Body, selection: selection.value })) return false
  if (request.kind === 'select-parent') {
    canvasRef.value?.cancelContentControlPopup()
    activeContentControlId.value = request.controlId
    activeContentControlPopupMode.value = 'properties'
    canvasRef.value?.scrollToBlock(request.selection.focus.blockId)
    return true
  }
  if (selectedContentControlId.value !== request.controlId) return false
  return request.kind === 'picture' ? openSelectedPictureReplacement() : openContentControlProperties()
}
function closeContentControlProperties(restoreFocus = true) {
  const owner = contentControlPropertiesTarget.value
  contentControlPropertiesClosingTarget = restoreFocus && owner && contentControlPropertiesCurrent() ? owner.target : undefined
  contentControlPanelOpen.value = false
  contentControlPropertiesTarget.value = undefined
}
function afterSaveContentControlProperties() {
  const target = contentControlPropertiesTarget.value?.target
  closeContentControlProperties(false)
  const api = target?.api
  if (!target || !api || target.revision === undefined || target.inputGeneration === undefined || api !== liveDocumentApi.value
    || !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value || target.unitId !== model.value.id
    || !sameDocumentBlockHost(target.host, editingHost.value) || api.getModelRevision() !== target.revision + 1
    || api.getHistoryGeneration() !== target.historyGeneration) return
  const latest = api.getInputState()
  if (!latest || latest.generation !== target.inputGeneration || latest.location.kind !== DocInputKind.Body
    || !sameDocumentBlockHost(latest.location.host, target.host)) return
  const { selection: restored, stored } = latest.location
  if (!api.setInputSelection(restored, undefined, target.host, stored)) return
  const session = captureInputSession()
  if (session?.valid && session.generation === target.inputGeneration + 1 && session.modelRevision === target.revision + 1
    && session.location.kind === DocInputKind.Body && sameDocumentBlockHost(session.location.host, target.host)
    && JSON.stringify(session.location.selection) === JSON.stringify(restored)) {
    contentControlPropertiesClosingTarget = captureStructureTarget(false)
  }
}
function focusAfterContentControlProperties() {
  const target = contentControlPropertiesClosingTarget
  contentControlPropertiesClosingTarget = undefined
  if (target && structureTargetCurrent(target)) scheduleInputFocus(() => {
    if (structureTargetCurrent(target)) canvasRef.value?.focus()
  })
}
function onContentControlCommand(request: DocumentContentControlCommandRequest) {
  const api = liveDocumentApi.value
  if (!api || request.command.params.controlId !== request.controlId || !contentControlRequestCurrent(request, true)) return
  const state = contentControlValueCommandState(model.value, request.command, { host: editingHost.value, permission: permissionContext.value })
  if (!state.available) { notify(state.reason ?? '无法修改此内容控件。'); return }
  const host = editingHost.value && { ...editingHost.value }, sourceId = model.value.id
  try {
    onSelection(cloneDocumentSelection(request.selection))
    const session = captureInputSession()
    if (!session?.valid) return
    const changed = api.executeContentControlCommand(request.command.id, { ...request.command.params, host,
      expectedRevision: session.modelRevision, inputGeneration: session.generation })
    if (!inputStateActive.value || api !== liveDocumentApi.value || sourceId !== model.value.id || !sameDocumentBlockHost(host, editingHost.value)) return
    const latest = api.getInputState()
    // General history publication invalidates the captured session without
    // changing its generation. An observer selection/edit must keep its caret.
    if (api.getModelRevision() !== session.modelRevision + (changed ? 1 : 0) || latest?.generation !== session.generation) return
    const current = api.getModel(), nextSelection = documentContentControlSelectionAfterValueEdit(request, current)
    if (nextSelection) {
      model.value = current
      onSelection(nextSelection)
      activeContentControlId.value = current.contentControls?.some(control => control.id === request.controlId) ? request.controlId : undefined
    }
  } catch (error) { notify(error instanceof Error ? error.message : String(error)) }
}
function toggleFormat(field: 'bold' | 'italic' | 'underline' | 'strike' | 'subscript' | 'superscript', source?: DocumentModel, story?: DocumentStoryRange) {
  if (source || story) {
    const api = liveDocumentApi.value, scope = storyActionVersion.value, previous = api?.getInputState()
    const current = () => {
      const range = currentStoryRange.value
      return inputStateActive.value && source === model.value && api === liveDocumentApi.value && (!api || api.id === model.value.id) && !!story && !!range
        && range.sectionId === story.sectionId && range.story === story.story && range.start === story.start && range.end === story.end
    }
    if (!source || !story || !current()) return
    const input = captureInputSession(source)
    const ownRenewal = previous?.valid === false && input?.valid === true && input.generation === previous.generation + 1
      && JSON.stringify(input.marks) === JSON.stringify(previous.marks)
    if (!current() || scope !== storyActionVersion.value && !ownRenewal || api && (!input?.valid || input.location.kind !== DocInputKind.Story
      || input.location.range.sectionId !== story.sectionId || input.location.range.story !== story.story
      || input.location.range.start !== story.start || input.location.range.end !== story.end)) {
      if (api) syncCurrentInput(api)
      return
    }
  }
  const marks = story ? documentStoryToolbarState(model.value, story, pendingMarks.value).marks : currentMarks.value
  if (field === 'subscript' || field === 'superscript') {
    execute({ id: 'doc.command.format-text', ...(story ? { story } : {}), patch: { verticalAlign: marks.verticalAlign === field ? 'baseline' : field } })
    return
  }
  execute({ id: 'doc.command.format-text', ...(story ? { story } : {}), patch: { [field]: marks[field] !== true } })
}
function historyHostCurrent() {
  const studio = props.studio, api = props.documentApi, id = model.value.id
  return inputStateActive.value && (!api || !api.isDisposed && api.id === id)
    && (!studio || !studio.isDisposed && studio.editor.state.activeKind === 'document'
      && studio.activeDocumentId === id && studio.editor.history.activeUnit === id)
}
function historyDisabledReason(direction: ContentHistoryDirection, canvasRequest = false): string | undefined {
  if (!historyHostCurrent()) return '文档工作台已切换或关闭'
  if (permissionContext.value.readOnly || !canViewDocument.value) return '当前文档不可更改'
  if (documentInputComposing.value || searchInputComposing.value || insertModalComposing.value || bookmarkPanelComposing.value
    || codeDialogComposing.value || latexComposing.value || imageOverlayActive.value || shapeEditor.textOpen.value) return '请先完成当前输入'
  const command = CONTENT_HISTORY_COMMANDS[direction]
  const reasons = liveDocumentApi.value?.getCommandDisabledReasons(command) ?? props.studio?.getCommandDisabledReasons(command, model.value.id)
  if (reasons?.length) return reasons.map(reason => reason.message).join('；')
  const reported = direction === 'undo' ? props.canUndo : props.canRedo
  const stack = props.studio?.editor.history.units[model.value.id ?? '']?.[direction]
  // Standalone hosts may handle Canvas requests without publishing Ribbon stack counts.
  if (reported === false || (!canvasRequest && !reported) || (props.studio && !stack?.length))
    return direction === 'undo' ? '没有可撤销的文档更改' : '没有可重做的文档更改'
}
function requestHistory(direction: ContentHistoryDirection, canvasRequest = false) {
  if (historyDisabledReason(direction, canvasRequest)) return
  const root = workbenchRef.value, doc = root?.ownerDocument, previous = doc?.activeElement
  const unit = model.value.id, api = props.documentApi, studio = props.studio, user = permissionContext.value.userId
  if (direction === 'undo') emit('undo', unit)
  else emit('redo', unit)
  if (previous && previous !== doc?.body && !root?.contains(previous)) return
  scheduleInputFocus(() => {
    if (!root?.isConnected || root !== workbenchRef.value || !doc || unit !== model.value.id || api !== props.documentApi
      || studio !== props.studio || user !== permissionContext.value.userId || !historyHostCurrent() || !canViewDocument.value
      || (doc.activeElement !== previous && !(doc.activeElement === doc.body && !previous?.isConnected))) return
    canvasRef.value?.focus()
  })
}
function pageSettingsTargetCurrent() {
  const target = pageSettingsTarget.value
  return !!target && target.unitId === model.value.id && target.api === liveDocumentApi.value && target.adapter === props.fieldCacheAdapter
    && target.historyGeneration === (target.api?.getHistoryGeneration() ?? fieldOpenHistoryGeneration.value)
}
function setPageSettingsOpen(open: boolean, restoreFocus = true) {
  if (open) {
    if (pageSettingsDisabled.value || documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.pageSettings)
      || documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.legacyPageSettings) || liveDocumentApi.value && liveDocumentApi.value.id !== model.value.id) return
    pageSettingsClosingFocus = undefined
    pageSettingsError.value = ''
    pageSettingsTarget.value = { unitId: model.value.id, api: liveDocumentApi.value, adapter: props.fieldCacheAdapter,
      historyGeneration: liveDocumentApi.value?.getHistoryGeneration() ?? fieldOpenHistoryGeneration.value }
    pageSettingsOpen.value = true
    return
  }
  const current = restoreFocus && pageSettingsTargetCurrent()
  pageSettingsOpen.value = false
  pageSettingsClosingFocus = current ? captureNoteOverlayFocus() : undefined
  pageSettingsTarget.value = undefined
}
function onPageSettingsClosed() {
  const focus = pageSettingsClosingFocus
  pageSettingsClosingFocus = undefined
  if (focus) scheduleInputFocus(focus)
}
function changePageSetup(paper = paperSize.value, direction = orientation.value) {
  applyPageSetup(documentOrientedPage(model.value.page, direction, paper), pageMode.value, direction)
}
function applyPageSetup(page: DocumentPageSetup, mode: DocumentPageMode = pageMode.value,
  direction: 'portrait' | 'landscape' = mode === 'modern' ? orientation.value : page.width > page.height ? 'landscape' : 'portrait') {
  if (pageSettingsOpen.value && !pageSettingsTargetCurrent()) { setPageSettingsOpen(false, false); return }
  if (pageSettingsDisabled.value) return
  const api = liveDocumentApi.value, unitId = model.value.id, generation = api?.getHistoryGeneration() ?? fieldOpenHistoryGeneration.value
  const target = pageSettingsOpen.value ? pageSettingsTarget.value : undefined
  const feedback: { selectionCurrent: boolean; modelRevision?: number; error?: string } = { selectionCurrent: true }
  pageSettingsError.value = ''
  const previous = applyingPageSetup
  applyingPageSetup = true
  try {
    const accepted = execute({ id: 'docs.command.page-setup', pageSize: { width: page.width, height: page.height },
      pageOrient: direction === 'landscape' ? 1 : 0, documentFlavor: mode === 'modern' ? 2 : 1,
      marginTop: page.marginTop, marginBottom: page.marginBottom, marginLeft: page.marginLeft, marginRight: page.marginRight }, false, feedback)
    if (!accepted) { pageSettingsError.value = feedback.error ?? '页面设置未应用。'; return }
    if (!feedback.selectionCurrent || api !== liveDocumentApi.value || unitId !== model.value.id
      || generation !== (api?.getHistoryGeneration() ?? fieldOpenHistoryGeneration.value)
      || target && pageSettingsTarget.value !== target) return
    paperSize.value = documentPaperSize(model.value.page)
    orientation.value = direction
    if (pageSettingsOpen.value) { setPageSettingsOpen(false); return }
    scheduleInputFocus(() => canvasRef.value?.focus())
  } finally { applyingPageSetup = previous }
}
function applyHeaderFooter(patch: SectionHeaderFooterPatch, input?: DocumentStoryInputCommit, sectionId = headerFooterSectionId.value) {
  const feedback: { selectionCurrent: boolean; modelRevision?: number } = { selectionCurrent: true }
  const accepted = execute({ id: 'doc.command.set-section-header-footer', sectionId, patch, ...(input ? { input } : {}) }, false, feedback)
  return { accepted, selectionCurrent: feedback.selectionCurrent, modelRevision: feedback.modelRevision }
}
function applyParagraphSettings(patch: Partial<DocumentParagraphStyle>) {
  execute({ id: 'doc.command.format-paragraph', patch }, false)
}
function setParagraphSettingsPanelOpen(open: boolean) {
  if (open && (paragraphFormattingDisabled.value || documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.paragraphSettings))) return
  if (open && legacyStoryActive.value) activateStoryBlockEditing()
  if (open) sectionSettingsPanelOpen.value = false
  paragraphSettingsPanelOpen.value = open
  if (!open) { scheduleInputFocus(() => canvasRef.value?.focus()); return }
  commentsPanelOpen.value = false
}
function resizeDocumentDock(sizes: number[]) {
  if (!documentDockOpen.value || sizes[1] === undefined || !Number.isFinite(sizes[1])) return
  const width = commentsPanelOpen.value ? documentDockWidth : settingsDockWidth
  width.value = Math.max(280, Math.min(800, sizes[1]))
}
function closeSectionSettings() {
  if (!sectionSettingsPanelOpen.value) return
  const root = workbenchRef.value, doc = root?.ownerDocument, previous = doc?.activeElement
  sectionSettingsPanelOpen.value = false
  scheduleInputFocus(() => {
    if (root === workbenchRef.value && !documentDockOpen.value && doc && (doc.activeElement === previous
      || doc.activeElement === doc.body && previous && !previous.isConnected)) canvasRef.value?.focus()
  })
}
function applySectionSettings(sectionId: string, patch: Partial<ReturnType<typeof documentSectionSetup>>) {
  if (!sectionSettingsPanelOpen.value || !sectionSettingsEditable.value || sectionId !== headerFooterSectionId.value) return
  execute({ id: 'doc.command.set-section-setup', sectionId, patch }, false)
}
function applyHeaderFooterPosition(patch: Pick<ReturnType<typeof documentSectionSetup>, 'marginHeader' | 'marginFooter'>) {
  if (!headerFooterPanelOpen.value || !inputStateActive.value || documentInputComposing.value || !canEditHeaderFooterSection.value
    || !nativeDocumentProtectionAllows(model.value, 'edit') || documentCommandLocked('doc.command.set-section-setup')) return
  execute({ id: 'doc.command.set-section-setup', sectionId: headerFooterSectionId.value, patch }, false)
}
function selectSection(sectionId: string) {
  if (!documentSectionIds(model.value).includes(sectionId)) return
  closeStory(false)
  const targets = textTargets(model.value).filter(target => sectionIdForBlock(model.value, target.blockId) === sectionId)
  const target = targets.at(-1)
  if (target) {
    const offset = runText(runsForTarget(model.value, target)).length
    onSelection(collapsedSelection({ ...target, offset }))
    canvasRef.value?.scrollToBlock(target.blockId)
  }
}
function insertContentControl(type: DocumentContentControlType | 'signature') {
  if (!liveDocumentApi.value || contentControlInsertionLocked.value || editingDisabled.value || !nativeDocumentProtectionAllows(model.value, 'edit')) return
  if (legacyStoryActive.value) activateStoryBlockEditing()
  if (!inputStateActive.value || !canEditContextSelection.value || documentInputComposing.value) return
  const api = liveDocumentApi.value, source = model.value, host = editingHost.value && { ...editingHost.value }
  const selected = cloneDocumentSelection(selection.value), inputSession = captureInputSession(source)
  if (!inputSession?.valid || api !== liveDocumentApi.value || source !== model.value || inputSession.location.kind !== DocInputKind.Body
    || !sameDocumentBlockHost(inputSession.location.host, host) || JSON.stringify(inputSession.location.selection) !== JSON.stringify(selected)) return
  try {
    const input = documentContentControlInputForSelection(editingModel.value, type, selected)
    const changed = api.executeContentControlCommand('doc.command.add-content-control', { control: input, host,
      expectedRevision: inputSession.modelRevision, inputGeneration: inputSession.generation })
    const latest = api.getInputState()
    if (!changed || !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value || api !== liveDocumentApi.value
      || source.id !== model.value.id || !sameDocumentBlockHost(host, editingHost.value)
      || api.getModelRevision() !== inputSession.modelRevision + 1 || latest?.generation !== inputSession.generation
      || latest.location.kind !== DocInputKind.Body || !sameDocumentBlockHost(latest.location.host, host)) return
    const current = api.getModel(), result = documentContentControlSelectionAfterInsertion(source, current, input, host)
    if (!result) return
    model.value = current; onSelection(result.selection)
    const restored = captureInputSession()
    if (!inputStateActive.value || documentInputComposing.value || legacyStoryActive.value || api !== liveDocumentApi.value || model.value !== current
      || !sameDocumentBlockHost(host, editingHost.value) || !restored?.valid || restored.modelRevision !== inputSession.modelRevision + 1
      || restored.generation !== inputSession.generation + 1 || restored.location.kind !== DocInputKind.Body
      || !sameDocumentBlockHost(restored.location.host, host) || JSON.stringify(restored.location.selection) !== JSON.stringify(result.selection)) return
    activeContentControlId.value = result.controlId
    closeContentControlProperties(false)
    activeTab.value = 'content-control'
    canvasRef.value?.scrollToBlock(result.selection.focus.blockId)
    const request = { source, controlId: result.controlId, selection: selected, host, inputSession }
    const token = captureDocumentContentControlFocusToken(request, restored), epoch = inputStateEpoch
    if (token) void nextTick(() => {
      if (api === liveDocumentApi.value && epoch === inputStateEpoch && documentContentControlFocusCurrent(token, {
        source: model.value, host: editingHost.value, session: captureInputSession(), selection: selection.value,
        disabled: !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value,
      })) canvasRef.value?.focus()
    })
  } catch (error) {
    notify(error instanceof Error ? error.message : String(error))
  }
}
function insertPageField(story: DocumentStoryKey, field: 'PAGE' | 'NUMPAGES') {
  const sectionId = headerFooterSectionId.value, area = story.toLowerCase().includes('header') ? 'header' : 'footer'
  const preferredPage = storyLocation.value?.page ?? activePageIndex.value
  const pageIndex = findDocumentStoryPage(layout.value, { area, sectionId, story, preferredPage })
    ?? findDocumentStoryPage(layout.value, { area, sectionId, preferredPage })
  if (pageIndex === undefined) { notify('当前节尚未完成排版，暂时无法插入页码。'); return }
  try {
    const page = layout.value.pages[pageIndex]!
    execute({ id: 'doc.command.insert-page-field', sectionId, story, ...createDocumentNumericPageField(field, page.pageNumber, layout.value.pages.length) }, false)
  } catch (error) { notify(error instanceof Error ? error.message : String(error)) }
}
function updateTitle() { if (!permissionContext.value.readOnly) { emit('update:fileName', documentTitle.value); publish(cloneDocument(model.value)) } }
function saveDocument() { emit('save', { fileName: documentTitle.value, html: documentHtml(model.value), model: model.value }) }
function toggleCommentsPanel() {
  if (!inputStateActive.value || !canViewDocument.value) return
  commentsPanelOpen.value = !commentsPanelOpen.value
  if (commentsPanelOpen.value) { paragraphSettingsPanelOpen.value = false; sectionSettingsPanelOpen.value = false }
  else { activeCommentId.value = ''; scheduleInputFocus(() => { if (!documentDockOpen.value) canvasRef.value?.focus() }) }
}
function startAddComment() {
  if (!canCreateComment.value) {
    const key = !canComment.value || !selectionCollapsed(selection.value) ? 'doc.comments.permission-denied' : 'doc.comments.select-text'
    const fallback = key === 'doc.comments.permission-denied' ? 'You do not have permission to comment' : 'Select text to add a comment'
    notify(createRibbonTranslator(officeLocale.value, 'doc')(key, fallback))
    return
  }
  commentDraftSelection.value = cloneDocumentSelection(selection.value)
  commentDraftHost.value = editingHost.value && { ...editingHost.value }
  commentDraftReference.value = selectedPlainText(editingModel.value, selection.value)
  activeCommentId.value = ''
  paragraphSettingsPanelOpen.value = false
  sectionSettingsPanelOpen.value = false
  commentsPanelOpen.value = true
  commentFocusRequest.value++
}
function commentActor() {
  const userId = permissionContext.value.userId
  return { ...permissionContext.value, userId, displayName: userId }
}
function commitCommentMutation(edit: DocumentCommentEdit): string | undefined {
  if (!canComment.value || !inputStateActive.value || documentInputComposing.value || !commentsPanelOpen.value) return
  if (edit.kind !== 'create' && !Object.hasOwn(visibleComments.value, edit.commentId)) return
  const api = liveDocumentApi.value, source = model.value
  try {
    let next: DocumentModel, id: string | undefined
    if (api) {
      if (api.id !== source.id) return
      const authoritative = api.getModel()
      if (authoritative !== source && JSON.stringify(authoritative) !== JSON.stringify(source)) return
      const revision = api.getModelRevision()
      const result = api.editThreadComment(edit, revision)
      if (!result?.changed || !result.commentId || api !== liveDocumentApi.value || !inputStateActive.value
        || api.id !== model.value.id || api.getModelRevision() !== revision + 1) return
      next = api.getModel()
      id = result.commentId
    } else {
      next = cloneDocument(source)
      id = applyDocumentCommentEdit(next, edit, commentActor())
      next.modified = true
    }
    model.value = next
    emit('update:modelValue', next)
    emit('document-change', next)
    return id
  } catch (error) {
    notify(error instanceof Error ? error.message : String(error))
  }
}
function createComment(text: string) {
  const range = commentDraftSelection.value
  const host = commentDraftHost.value
  if (!range || !canSubmitComment.value) return false
  let referenceCurrent = false
  try { referenceCurrent = selectedPlainText(editingModel.value, range) === commentDraftReference.value && documentCommentAnchorsForSelection(editingModel.value, range).length > 0 }
  catch (error) { if (!(error instanceof RangeError || error instanceof TypeError)) throw error }
  if (!referenceCurrent) {
    notify(createRibbonTranslator(officeLocale.value, 'doc')('doc.comments.selection-changed', 'The selected text changed. Select it again before commenting'))
    clearCommentDraft()
    return false
  }
  const commentId = commitCommentMutation({ kind: 'create', selection: range, host, text })
  if (!commentId) return false
  if (commentDraftSelection.value === range) {
    clearCommentDraft()
    activeCommentId.value = commentId
    if (sameDocumentBlockHost(host, editingHost.value) && JSON.stringify(range) === JSON.stringify(selection.value)) {
      onSelection(collapsedSelection(range.focus))
      scheduleInputFocus(() => canvasRef.value?.focus())
    }
  }
  return true
}
function replyToComment(commentId: string, text: string, mentions: readonly { userId: string; label: string }[] = []) {
  return !!commitCommentMutation({ kind: 'reply', commentId, text, mentions })
}
function editComment(commentId: string, messageId: string, text: string) {
  return !!commitCommentMutation({ kind: 'edit', commentId, messageId, text })
}
function removeComment(commentId: string) {
  if (deletableCommentIds.value.includes(commentId) && commitCommentMutation({ kind: 'delete', commentId }) && activeCommentId.value === commentId) activeCommentId.value = ''
}
function removeCommentMessage(commentId: string, messageId: string) {
  if (commitCommentMutation({ kind: 'deleteMessage', commentId, messageId }) && !model.value.comments?.[commentId] && activeCommentId.value === commentId) activeCommentId.value = ''
}
function resolveComment(commentId: string, resolved: boolean) {
  if (commitCommentMutation({ kind: 'resolve', commentId, resolved }) && resolved && activeCommentId.value === commentId) activeCommentId.value = ''
}
function selectComment(commentId: string) {
  if (!commentId) { activeCommentId.value = ''; return }
  let comment: NonNullable<DocumentModel['comments']>[string] | undefined = visibleComments.value[commentId]
  if (!comment) return
  if (!comment.anchor.length) { activeCommentId.value = commentId; return }
  const host = documentBlockHostForId(model.value, comment.anchor[0]!.blockId)
  if (!sameDocumentBlockHost(host, editingHost.value)) {
    if (!host) closeStory(false)
    else if (host.kind === DocHostKind.Note) openNoteCanvas(host.noteKind, host.noteId)
    else if (host.kind === DocHostKind.NoteDecoration) openBlockHostInspection(model.value, host)
    else {
      const area = host.story.toLowerCase().includes('header') ? 'header' : 'footer'
      const page = findDocumentStoryPage(layout.value, { area, sectionId: host.sectionId, story: host.story, preferredPage: activePageIndex.value })
      if (page === undefined) return
      openStory({ page, area })
    }
    comment = editingModel.value.comments?.[commentId]
    if (!comment) return
  }
  activeCommentId.value = commentId
  const firstAnchor = comment.anchor[0]
  const lastAnchor = comment.anchor.at(-1)
  const targets = textTargets(editingModel.value)
  const firstTarget = firstAnchor && targets.find(target => (target.cellBlockId ?? target.blockId) === firstAnchor.blockId)
  const lastTarget = lastAnchor && targets.find(target => (target.cellBlockId ?? target.blockId) === lastAnchor.blockId)
  const firstBlock = firstTarget && blockAtPoint(editingModel.value, firstTarget)
  const lastBlock = lastTarget && blockAtPoint(editingModel.value, lastTarget)
  if (!firstAnchor || !lastAnchor || !firstTarget || !lastTarget || !firstBlock || !lastBlock) {
    notify(createRibbonTranslator(officeLocale.value, 'doc')('doc.comments.anchor-unavailable', 'Text anchor unavailable'))
    return
  }
  // Imported threads and command updates may leave anchors stale. Clamp before navigating.
  const startOffset = Math.max(0, Math.min(firstAnchor.startOffset, runText(firstBlock.runs).length))
  const endOffset = Math.max(0, Math.min(lastAnchor.endOffset, runText(lastBlock.runs).length))
  const fallback = { anchor: { ...firstTarget, offset: startOffset }, focus: { ...lastTarget, offset: endOffset } }
  const tableSelection = documentCommentTableSelection(editingModel.value, comment, fallback)
  onSelection(tableSelection ?? (comment.metadata?.officeTableCellAnchor ? { anchor: fallback.anchor, focus: { ...firstTarget, offset: Math.min(firstAnchor.endOffset, runText(firstBlock.runs).length) } } : fallback))
  canvasRef.value?.scrollToBlock(firstTarget.blockId)
  canvasRef.value?.focus()
}
function importFile(file: File): false { emit('import-file', file); return false }
function movePage(direction: -1 | 1) { setActivePage(Math.max(0, Math.min(pages.value.length - 1, activePageIndex.value + direction))) }
function setActivePage(index: number): boolean {
  if (!inputStateActive.value || documentInputComposing.value || !canViewDocument.value || blockHostInspection.value
    || !footerLayoutPublication.value?.complete || layoutSource.value !== model.value
    || !Number.isSafeInteger(index) || index < 0 || index >= pages.value.length) return false
  const source = model.value, api = liveDocumentApi.value, root = workbenchRef.value, canvas = canvasRef.value
  const publication = footerLayoutPublication.value, page = pages.value[index], userId = permissionContext.value.userId
  if (!root?.isConnected || !canvas) return false
  const current = () => source === model.value && api === liveDocumentApi.value && root === workbenchRef.value
    && root.isConnected && canvas === canvasRef.value && inputStateActive.value && !documentInputComposing.value
    && !blockHostInspection.value
    && canViewDocument.value && userId === permissionContext.value.userId && publication === footerLayoutPublication.value
    && publication?.complete && layoutSource.value === source && pages.value[index] === page
  if (!current()) return false
  activePageIndex.value = index
  canvas.scrollToPage(index)
  return true
}
function jumpToHeading(id: string, offset = 0, focusCanvas = true) {
  if (!inputStateActive.value || documentInputComposing.value) return
  const source = model.value, api = liveDocumentApi.value
  const owner = outlineOwnerVersion.value, canvas = canvasRef.value
  const focused = workbenchRef.value?.ownerDocument.activeElement
  const target = outlineItems.value.find(item => item.id === id)?.target ?? textTargets(source).find(target => (target.cellBlockId ?? target.blockId) === id)
  if (!target) return
  const next = normalizeDocumentHeadingSelection(model.value, collapsedSelection({ ...target, offset }), headingVisibility.value)
  if (!resolveDocumentPermission(source.permissionRules ?? [], permissionContext.value, 'view', permissionTargetsForSelection(source, next)).allowed) return
  if ((storyLocation.value || editingHost.value || blockHostInspection.value) && !closeStory(false)) return
  if (model.value !== source || liveDocumentApi.value !== api || owner !== outlineOwnerVersion.value) return
  const paragraphId = next.focus.cellBlockId ?? next.focus.blockId
  outlineNavigationTarget.value = paragraphId; onSelection(next)
  scheduleInputFocus(() => {
    if (model.value !== source || liveDocumentApi.value !== api || owner !== outlineOwnerVersion.value
      || !canvas || canvas !== canvasRef.value || outlineNavigationTarget.value !== paragraphId || !canViewDocument.value) return
    canvas.scrollToBlock(paragraphId)
    const host = workbenchRef.value?.ownerDocument
    if (focusCanvas && host && (host.activeElement === focused || host.activeElement === host.body)) canvas.focus()
  })
}
function onDocumentLayout(value: DocumentLayout, source: DocumentModel, canvasOwner?: object) {
  if (!canvasRef.value || (canvasOwner && canvasOwner !== canvasRef.value.getLayoutOwner()) || source !== model.value) return
  if (value.inspectionHost) {
    if (blockHostInspection.value?.documentId === source.id && sameDocumentBlockHost(value.inspectionHost, blockHostInspection.value?.host)) {
      inspectionLayout.value = value; inspectionLayoutSource.value = source
    }
    return
  }
  if (blockHostInspection.value) return
  layout.value = value
  layoutSource.value = source
}
function bindTocLayout() {
  const api = liveDocumentApi.value
  if (!inputStateActive.value || !api || api.id !== model.value.id) { tocLayoutHandle?.dispose(); tocDialogEditorHandle?.dispose(); return }
  if (tocLayoutApi === api && tocLayoutHandle?.isCurrent() && tocDialogEditorHandle?.isCurrent()) return
  tocLayoutHandle?.dispose()
  tocDialogEditorHandle?.dispose()
  tocLayoutApi = api
  tocLayoutHandle = api.bindTocLayout({
    read: () => {
      const snapshot = tocLayoutSnapshot.value, publication = tocLayoutPublication.value
      if (!inputStateActive.value || documentInputComposing.value || api !== liveDocumentApi.value || !snapshot
        || snapshot.unitId !== api.id || publication?.source !== model.value || api.getModel() !== snapshot.source
        || api.getModelRevision() !== snapshot.modelRevision || api.getHistoryGeneration() !== snapshot.historyGeneration) return undefined
      return snapshot
    },
    subscribe: listener => { tocLayoutListeners.add(listener); return () => tocLayoutListeners.delete(listener) },
  })
  tocDialogEditorHandle = api.bindTocDialogEditor({ openUpdate: () => {
    if (!inputStateActive.value || api !== liveDocumentApi.value || api.id !== model.value.id || !selectedTocId.value) return false
    return openTocUpdateDialog(selectedTocId.value)
  } })
}
function onDocumentLayoutState(publication: DocumentTocLayoutPublication, canvasOwner?: object) {
  if (!canvasRef.value || (canvasOwner && canvasOwner !== canvasRef.value.getLayoutOwner()) || publication.source !== model.value) return
  const previous = tocLayoutPublication.value
  if (previous?.source === publication.source && (publication.layoutGeneration < previous.layoutGeneration
    || publication.fontVersion < previous.fontVersion)) return
  tocLayoutPublication.value = publication
  if (previous?.source === publication.source && previous.layoutGeneration === publication.layoutGeneration
    && previous.fontVersion === publication.fontVersion && previous.complete === publication.complete
    && previous.pending === publication.pending && previous.layout === publication.layout && previous.engine === publication.engine) return
  tocLayoutSnapshot.value = undefined
  const api = liveDocumentApi.value
  if (inputStateActive.value && api && !api.isDisposed && api.id === model.value.id && publication.source === model.value) {
    const source = api.getModel()
    if (source === publication.source || JSON.stringify(source) === JSON.stringify(publication.source)) {
      tocLayoutSnapshot.value = { ...publication, source, unitId: api.id, modelRevision: api.getModelRevision(), historyGeneration: api.getHistoryGeneration() }
    }
  }
  for (const listener of tocLayoutListeners) listener()
}
function onViewportChange(location: DocumentViewportLocation, source?: DocumentModel, canvasOwner?: object) {
  if (canvasOwner && canvasOwner !== canvasRef.value?.getLayoutOwner()) return
  if (blockHostInspection.value) return
  clearFooterPageTimer()
  if (!inputStateActive.value || !canViewDocument.value || !canvasRef.value || source !== model.value || layoutSource.value !== source) {
    footerCurrentPage.value = null
    return
  }
  const api = liveDocumentApi.value, root = workbenchRef.value, canvas = canvasRef.value, userId = permissionContext.value.userId
  const updatePage = () => {
    footerPageTimer = undefined
    if (inputStateActive.value && canViewDocument.value && root?.isConnected && canvas && source === model.value && layoutSource.value === source
      && api === liveDocumentApi.value && root === workbenchRef.value && canvas === canvasRef.value
      && userId === permissionContext.value.userId && !blockHostInspection.value) footerCurrentPage.value = location.pageIndex ?? null
  }
  if (location.scrollbar !== 'dragging') {
    if (location.reason === 'scroll') footerPageTimer = globalThis.setTimeout(updatePage, 120)
    else updatePage()
  }
  if (location.pageIndex !== undefined) activePageIndex.value = location.pageIndex
  const horizontal = layout.value.pageLayoutType === 'horizontal' ? { left: location.left, right: location.right } : undefined
  const target = outlineNavigationTarget.value
  if (target === null && location.reason === 'scroll') outlineNavigationTarget.value = undefined
  if (target) {
    const heading = outlineParagraphBounds.value.find(candidate => candidate.blockId === target)
    // A short page may not scroll at all; keep the explicitly selected heading
    // while it is visible, including the programmatic scroll emitted by navigation.
    if (heading && documentOutlineBoundVisible(heading, location.top, location.bottom, horizontal)) { visibleBlockId.value = target; return }
    if (location.reason !== 'scroll') return
    outlineNavigationTarget.value = undefined
  }
  const outlineId = activeOutlineIdInViewport(outlineItems.value, outlineParagraphBounds.value, location.top, location.bottom, horizontal)
  visibleBlockId.value = outlineItems.value.find(item => item.id === outlineId)?.blockId ?? location.firstVisibleParagraphId ?? location.firstVisibleBlockId
}
function navigateOutline(item: DocumentOutlineItem) {
  if (!inputStateActive.value || documentInputComposing.value || !canViewDocument.value || blockHostInspection.value) return
  const current = outlineItems.value.find(entry => entry.id === item.id)
  if (!current || current.blockId !== item.blockId) return
  if (current.blockId) jumpToHeading(current.blockId, 0, outlineMode.value !== 'float')
  else if (current.isTitle && layoutSource.value === model.value) {
    const owner = outlineOwnerVersion.value, source = model.value
    if (canvasRef.value?.scrollToDocumentStart() && owner === outlineOwnerVersion.value && source === model.value) {
      outlineNavigationTarget.value = null
    }
  }
}
function captureDocumentContextTarget(story = currentStoryRange.value): DocumentContextTarget {
  return {
    ...(!story ? { structuredTarget: captureDocumentStructuredCanvasTarget(model.value, selection.value, editingHost.value, liveDocumentApi.value ? captureInputSession(model.value) : undefined, permissionContext.value.userId) } : {}),
    tableId: !story ? toolbarState.value.table?.blockId : undefined,
    fieldRequest: { source: model.value, requestScope: storyActionVersion.value,
      ...(editingHost.value ? { host: { ...editingHost.value } } : {}),
      ...(story ? { story: { ...story } } : { bodySelection: cloneDocumentSelection(selection.value) }) },
  }
}
function featureSearchContext(): RibbonGroup[] {
  if (legacyStoryActive.value && !currentStoryRange.value) return []
  featureSearchTarget.value = captureDocumentContextTarget()
  return [...new Set(contextMenuActions.value.map(action => action.group))].map(group => ({
    id: group,
    title: group === 'paste-special' ? t('doc.context.paste-special', '选择性粘贴') : undefined,
    items: contextMenuActions.value.filter(action => action.group === group).map(action => ({ type: 'button' as const, ...action })),
  }))
}
function openNoteTableContext(source: DocumentModel, requested: DocumentNoteTableFocus, point: { x: number; y: number }, before?: DocumentInputSession) {
  const root = workbenchRef.value, api = liveDocumentApi.value, userId = permissionContext.value.userId
  if (!root || source !== model.value || !inputStateActive.value || documentInputComposing.value || api?.isDisposed) return
  const focus = resolveDocumentNoteTableFocus(source, requested, permissionContext.value)
  if (!focus) return
  if (api) {
    const state = captureInputSession()
    if (!before || !state || before.generation !== state.generation || before.modelRevision !== state.modelRevision
      || state.modelRevision !== api.getModelRevision()) return
  } else if (before) return
  documentContextMenu.value = undefined
  noteTableContext.value = undefined
  if (!sameDocumentNoteTableFocus(noteTableFocus.value, focus)) activateNoteTable(focus)
  const epoch = inputStateEpoch
  const current = () => inputStateActive.value && !documentInputComposing.value && root === workbenchRef.value && api === liveDocumentApi.value
    && !api?.isDisposed && source === model.value && userId === permissionContext.value.userId && epoch === inputStateEpoch
    && sameDocumentBlockHost(editingHost.value, focus.host) && sameDocumentNoteTableFocus(noteTableFocus.value, focus)
    && documentNoteTableContextCurrent(focus, before, captureInputSession())
    && !!resolveDocumentNoteTableFocus(source, focus, permissionContext.value)
  if (!current() || !noteTableActions.value.length) return
  const local = officeEmbedClientPoint(root, point.x, point.y)
  noteTableContext.value = { left: local.x, top: local.y, current }
}
function selectNoteTableMenuItem(info: { key: string | number }) {
  const menu = noteTableContext.value
  if (!menu?.current()) { noteTableContext.value = undefined; return }
  const findAction = (items: readonly RibbonItem[]): RibbonItem | undefined => {
    for (const item of items) {
      if (item.disabled || item.hidden) continue
      if (item.id === String(info.key)) return item
      const child = item.children && findAction(item.children)
      if (child) return child
    }
  }
  const item = findAction(noteTableActions.value)
  if (!item?.commandId) return
  const config = menuExtensions.value?.getMenuConfig(item.id, item.commandId)
  if (config?.hidden || config?.disabled) return
  const params = typeof config?.params === 'function' ? config.params() : config?.params ?? item.params
  const id = config?.commandId ?? item.commandId
  if (noteTableContext.value !== menu || !menu.current()) return
  noteTableContext.value = undefined
  if (isDocumentTableUiCommand(id)) { executeTableUiCommand(id, params); return }
  const command = documentCommandFromRibbon(id, params)
  if (!menu.current()) return
  if (command && isDocumentNoteTableCommand(command)) execute(command)
}
watch([model, noteTableFocus, inputStateActive, documentInputComposing, liveDocumentApi, inputStateVersion,
  () => permissionContext.value.userId, documentContextMenu], () => {
  if (documentContextMenu.value || !noteTableContext.value?.current()) noteTableContext.value = undefined
})
function openDocumentContextMenu(payload: { x: number; y: number; point: DocumentPoint; source?: DocumentModel; story?: DocumentStoryRange; host?: DocumentAuxiliaryBlockHost; noteMarkerId?: string; listMarker?: DocumentListMarkerMode }) {
  if (payload.source && payload.source !== model.value) return
  if (!sameDocumentBlockHost(payload.host, editingHost.value)) return
  const story = payload.story, current = currentStoryRange.value
  if (story ? !current || current.sectionId !== story.sectionId || current.story !== story.story || current.start !== story.start || current.end !== story.end : legacyStoryActive.value) return
  if (!payload.listMarker && !contextMenuActions.value.length && !extensionContextMenu.value.items.length) return
  const host = workbenchRef.value
  if (!host) return
  const local = officeEmbedClientPoint(host, payload.x, payload.y)
  documentContextMenu.value = {
    left: local.x,
    top: local.y,
    // Let the menu scroll on the larger side of the pointer. A full-height
    // popup can otherwise flip above the viewport when a submenu opens.
    menuHeight: Math.max(payload.y, host.ownerDocument.documentElement.clientHeight - payload.y),
    ...captureDocumentContextTarget(story),
    listMarker: payload.listMarker && { point: { ...payload.point }, mode: payload.listMarker },
    ...(payload.host?.kind === DocHostKind.Note && payload.noteMarkerId ? { noteMarker: { type: 'edit-body-marker',
      kind: payload.host.noteKind, noteId: payload.host.noteId, markerId: payload.noteMarkerId } } : {}),
    spellingPoint: !story && spelling.issueAt(payload.point, payload.host) ? payload.point : undefined,
  }
}
const listMarkerMenu = computed(() => {
  if (!documentContextMenu.value?.listMarker) return
  const { point, mode } = documentContextMenu.value.listMarker
  const owner = editingModel.value, range = { anchor: point, focus: point }, permission = permissionContext.value
  const markerBlockId = point.cellBlockId ?? point.blockId
  const selectableModes = (['item', 'level', 'list'] as const).filter(mode => {
    try { return getListSelectionRanges({ markerBlockId, mode }).length > 0 } catch { return false }
  })
  if (!selectableModes.includes('item')) return
  const state = documentListNestingMenuState(owner, range, permission)
    ?? { kind: selectDocumentListMarker(owner, point, 'item').members.get(markerBlockId)!, options: [], markerModes: [] }
  return { state, selectableModes, initialMode: mode, canRestart: canRestartDocumentNumbering(owner, range, permission), canContinue: canContinueDocumentNumbering(owner, range, permission) }
})
function listMarkerCommandLocked(id: string) {
  return documentCommandLocked(id) || !!menuExtensions.value?.getMenuConfig(id, id)?.disabled
}
function listMarkerCommandHidden(id: string) {
  return !!menuExtensions.value?.getMenuConfig(id, id)?.hidden
}
function updateListMarkerScope(mode: DocumentListMarkerMode) {
  const context = documentContextMenu.value
  if (context?.listMarker && context.structuredTarget && structuredCanvasTargetCurrent(context.structuredTarget)) {
    canvasRef.value?.setMarkerMode(context.listMarker.point, mode)
  }
}
function closeListMarkerMenu() {
  documentContextMenu.value = undefined
  canvasRef.value?.focus()
}
function executeListMarker(id: string, params?: Record<string, unknown>) {
  const target = documentContextMenu.value?.structuredTarget
  if (!target || !listMarkerMenu.value || !structuredCanvasTargetCurrent(target) || listMarkerCommandLocked(id) || listMarkerCommandHidden(id)) {
    documentContextMenu.value = undefined
    return
  }
  const point = documentContextMenu.value?.listMarker?.point
  if (point && id === DOCUMENT_WORKBENCH_UI_COMMANDS.selectList) {
    documentContextMenu.value = undefined
    requestWorkbenchUiCommand(id, { markerBlockId: point.cellBlockId ?? point.blockId, mode: params?.mode })
    return
  }
  const command = id === 'doc.command.restart-list-numbering' || id === 'doc.command.continue-list-numbering'
    ? documentCommandFromRibbon(id, params) : documentListMarkerCommand(id, params)
  documentContextMenu.value = undefined
  if (!point || !command) return
  const markerBlockId = point.cellBlockId ?? point.blockId
  if (command.id === 'doc.command.restart-list-numbering' || command.id === 'doc.command.continue-list-numbering') execute({ ...command, markerBlockId })
  else {
    const edit = documentListMarkerCommand(id, { ...params, markerBlockId })
    if (edit) execute(edit)
  }
}
function runContextMenuAction(action: { id: string; commandId?: string; params?: unknown }, context: DocumentContextTarget | undefined = documentContextMenu.value) {
  if (context?.tableId && !tableContextTargetCurrent(context)) { documentContextMenu.value = undefined; return }
  if (action.commandId && isDocumentChartUiCommand(action.commandId)) {
    const target = context?.structuredTarget; documentContextMenu.value = undefined
    if (!target || !structuredCanvasTargetCurrent(target)) return
    const params = documentChartUiInput(action.params)
    requestChartUiCommand(action.commandId, bindWorkbookCommandGuard(params, () => {
      if (!structuredCanvasTargetCurrent(target)) throw new RangeError('图表上下文的文档或输入位置已改变。')
    }))
    return
  }
  const marker = context?.noteMarker
  if (marker && action.commandId === DOCUMENT_NOTE_COMMANDS['edit-body-marker'][marker.kind]) {
    documentContextMenu.value = undefined
    if (context?.structuredTarget && structuredCanvasTargetCurrent(context.structuredTarget)) executeNoteMutation(marker, context.fieldRequest.source)
    return
  }
  if (action.commandId === DOCUMENT_SPELLING_COMMANDS.open) {
    documentContextMenu.value = undefined
    const point = context?.spellingPoint
    if (point && spelling.issueAt(point, editingHost.value)) openDocumentSpelling(point)
    return
  }
  if (action.commandId === DOCUMENT_LATEX_POPUP_OPERATIONS.open || action.commandId === DOCUMENT_LATEX_POPUP_OPERATIONS.localOpen) {
    const target = context?.structuredTarget; documentContextMenu.value = undefined
    if (target && structuredCanvasTargetCurrent(target)) requestLatexPopup(action.params)
    return
  }
  if (['doc-context-latex-edit', 'doc-context-latex-remove', 'doc-context-latex-text'].includes(action.id)) {
    const target = context?.structuredTarget; documentContextMenu.value = undefined
    if (!target || !structuredCanvasTargetCurrent(target) || !action.params || typeof action.params !== 'object'
      || !('rangeId' in action.params) || typeof action.params.rangeId !== 'string') return
    const item = selectedLatexFormula(editingModel.value, target.selection)
    if (!item || item.rangeId !== action.params.rangeId) return
    const command = action.commandId && documentLatexCommandFromMenu(action.commandId, action.params)
    if (command) execute(command)
    return
  }
  if (action.id === 'doc-context-empty-default-table') {
    const target = context?.structuredTarget
    documentContextMenu.value = undefined
    if (target && structuredCanvasTargetCurrent(target) && !tableInsertionDisabled.value)
      onRibbonExecute('doc.command.create-table', action.params)
    return
  }
  const structure = action.commandId && documentStructureCommandFromMenu(action.commandId, action.params)
  if (structure || ['doc.operation.edit-structured-block', 'doc.operation.edit-code-font', 'doc.operation.edit-code-settings',
    'doc.command.horizontal-line', 'doc.command.insert-horizontal-line-bellow'].includes(action.commandId ?? '')) {
    const target = context?.structuredTarget; documentContextMenu.value = undefined
    if (!target || !structuredCanvasTargetCurrent(target)) return
    if (structure) execute(structure)
    else onRibbonExecute(action.commandId!, action.params)
    return
  }
  if (action.commandId === 'doc.command.update-selected-fields') {
    const request = context?.fieldRequest, native = canvasRef.value?.storyRange()
    documentContextMenu.value = undefined
    if (!request || request.requestScope !== storyActionVersion.value
      || !sameDocumentBlockHost(request.host, editingHost.value)
      || request.story && native && (native.start !== request.story.start || native.end !== request.story.end)) return
    refreshSelectedFields(request.source, request.story, request.bodySelection)
    return
  }
  const commandId = action.commandId ?? action.id
  onRibbonExecute(commandId, action.params)
  documentContextMenu.value = undefined
  if (['doc.command.copy', 'doc.command.cut', 'doc.command.paste', 'doc.command.paste-special'].includes(commandId)) return
  if (!tableProperties.value?.open) void nextTick(() => canvasRef.value?.focus())
}
function selectDocumentContextMenuItem(info: { key: string | number; commandId?: string; params?: unknown }, context: DocumentContextTarget | undefined = documentContextMenu.value) {
  const extensions = menuExtensions.value, invocation = ribbonMenuInvocation(extensionContextMenu.value, String(info.key))
  if (extensions && invocation?.commandId === INVOKE_WORKBENCH_MENU) {
    documentContextMenu.value = undefined
    if (context?.tableId && !tableContextTargetCurrent(context)) return
    void extensions.execute(invocation.params).catch(error => extensions.reportError(error))
    return
  }
  const find = (items: readonly { id: string; commandId?: string; params?: unknown; disabled?: boolean; hidden?: boolean; children?: RibbonItem[] }[]): { id: string; commandId?: string; params?: unknown } | undefined => {
    for (const item of items) {
      if (item.disabled || item.hidden) continue
      if (item.id === String(info.key)) return item
      const nested = item.children && find(item.children)
      if (nested) return nested
    }
    return undefined
  }
  const action = find(contextMenuActions.value)
  const config = action && menuExtensions.value?.getMenuConfig(action.id, action.commandId)
  if (config?.hidden || config?.disabled) return
  if (action) runContextMenuAction(config ? { ...action, commandId: config.commandId ?? info.commandId ?? action.commandId,
    params: typeof config.params === 'function' ? config.params() : config.params ?? info.params ?? action.params }
    : info.commandId ? { ...action, commandId: info.commandId, params: info.params } : action, context)
}
function tableContextTargetCurrent(context: DocumentContextTarget) {
  return context.tableId === toolbarState.value.table?.blockId && !!context.structuredTarget && structuredCanvasTargetCurrent(context.structuredTarget)
}
function captureNoteTableDialogTarget(): NoteTableDialogTarget | undefined {
  const focus = noteTableFocus.value, api = liveDocumentApi.value, source = model.value, user = permissionContext.value.userId
  if (!focus || api?.isDisposed) return
  const before = captureInputSession(source), epoch = inputStateEpoch, history = api?.getHistoryGeneration()
  if (api && !before?.noteTable) return
  const standalone = !api && { unitId: source.id ?? '', source, standaloneEpoch: epoch,
    standaloneSnapshot: JSON.stringify(source), standaloneParentSource: props.modelValue }
  const current = () => {
    void inputStateVersion.value
    return source === model.value && liveDocumentApi.value === api && !api?.isDisposed && inputStateEpoch === epoch
      && inputStateActive.value && !documentInputComposing.value && user === permissionContext.value.userId
      && (api ? api.getHistoryGeneration() === history && api.getModel() === source && api.getCurrentUserId() === user
        : !!standalone && documentStandaloneStructureTargetCurrent(standalone, { model: model.value, epoch: inputStateEpoch, parentSource: props.modelValue }))
      && sameDocumentBlockHost(focus.host, editingHost.value) && sameDocumentNoteTableFocus(noteTableFocus.value, focus)
      && documentNoteTableContextCurrent(focus, before, captureInputSession())
      && !tableRibbonContext.value.noteTableDisabled && !!tableRibbonContext.value.noteTable
      && !documentCommandLocked(DOCUMENT_TABLE_UI_COMMANDS.properties)
  }
  return current() ? { focus, current } : undefined
}
function openNoteTableProperties(values: ReturnType<typeof documentTableUiInput>): boolean {
  const target = captureNoteTableDialogTarget(), api = liveDocumentApi.value
  if (!target || !canViewDocument.value || !documentNoteTablePropertiesMatch(target.focus.tableSelection, values)
    || values.unitId !== undefined && values.unitId !== model.value.id
    || values.expectedRevision !== undefined && values.expectedRevision !== api?.getModelRevision()
    || values.expectedHistoryGeneration !== undefined && values.expectedHistoryGeneration !== api?.getHistoryGeneration()
    || values.inputGeneration !== undefined && values.inputGeneration !== captureInputSession()?.generation
    || values.expectedUserId !== undefined && values.expectedUserId !== permissionContext.value.userId
    || Object.hasOwn(values, 'host') && !sameDocumentBlockHost(values.host, target.focus.host)
    || !target.current()) return false
  const { tableId, range } = target.focus.tableSelection
  noteTableClosingTarget = undefined
  tablePropertiesClosingTarget = undefined
  tableProperties.value = { open: true, tableId, range: { ...range }, kind: values.kind ?? 'table', type: values.type,
    host: { ...target.focus.host }, noteTarget: target }
  return true
}
watch(() => tableProperties.value?.open && tableProperties.value.noteTarget && !tableProperties.value.noteTarget.current(), stale => {
  if (stale) setTablePropertiesOpen(false, false)
})
function acceptTableUiRequest(api: FDocument, request: DocumentTableUiRequest): boolean {
  request.assertCurrent()
  if (api !== liveDocumentApi.value || !inputStateActive.value || request.unitId !== model.value.id || request.source !== model.value
    || request.userId !== permissionContext.value.userId || api.getCurrentUserId() !== request.userId
    || api.getModelRevision() !== request.revision || api.getHistoryGeneration() !== request.historyGeneration
    || !sameDocumentBlockHost(request.host, editingHost.value)) return false
  if (request.inputSession?.noteTable || noteTableFocus.value) {
    if (request.selection || !request.inputSession?.noteTable || request.inputSession.valid
      || request.inputSession.generation !== captureInputSession()?.generation
      || !sameDocumentNoteTableFocus(request.inputSession.noteTable, noteTableFocus.value)
      || !documentNoteTablePropertiesMatch(request.inputSession.noteTable.tableSelection, request)) return false
    if (request.kind === 'toggle-toolbar') return toggleNoteTableToolbar()
    return openNoteTableProperties({ tableId: request.tableId, range: request.range, kind: request.propertiesKind,
      type: request.columnType, host: request.host, inputGeneration: request.inputSession.generation })
  }
  if (request.kind === 'toggle-toolbar') { tableFloatingToolbarOpen.value = !tableFloatingToolbarOpen.value; return true }
  if (documentInputComposing.value || legacyStoryActive.value || !request.tableId || !request.range || !request.propertiesKind
    || !request.inputSession?.valid || !request.selection || JSON.stringify(request.selection) !== JSON.stringify(selection.value)) return false
  const target = captureStructureTarget(false)
  if (!target || !structureTargetCurrent(target)) return false
  tablePropertiesClosingTarget = undefined
  tableProperties.value = { open: true, tableId: request.tableId, range: { ...request.range }, kind: request.propertiesKind,
    host: request.host && { ...request.host }, type: request.columnType, target }
  return true
}
function toggleNoteTableToolbar(): boolean {
  if (!tableRibbonContext.value.noteTable || tableRibbonContext.value.noteTableDisabled || tableRibbonContext.value.composing
    || !canViewDocument.value || documentCommandLocked(DOCUMENT_TABLE_UI_COMMANDS.floatingToolbar)
    || documentCommandLocked(DOCUMENT_TABLE_UI_COMMANDS.legacyFloatingToolbar)) return false
  tableFloatingToolbarOpen.value = !tableFloatingToolbarOpen.value
  return true
}
function executeTableUiCommand(id: DocumentTableUiCommandId, params?: unknown): boolean {
  const api = liveDocumentApi.value
  if (!inputStateActive.value || api && api.id !== model.value.id) return false
  try {
    const values = documentTableUiInput(params)
    const note = noteTableFocus.value
    if (note) {
      if (id === DOCUMENT_TABLE_VIEWPORT_COMMANDS.setScrollLeft || id === DOCUMENT_TABLE_VIEWPORT_COMMANDS.ensureColumns
        || !documentNoteTablePropertiesMatch(note.tableSelection, values) || !sameDocumentBlockHost(editingHost.value, note.host)
        || Object.hasOwn(values, 'host') && !sameDocumentBlockHost(values.host, note.host)) return false
      if (api) {
        const session = captureInputSession(model.value)
        if (!session?.noteTable) return false
        return api.executeTableUiCommand(id, { ...values, host: { ...note.host },
          expectedRevision: values.expectedRevision ?? session.modelRevision, inputGeneration: values.inputGeneration ?? session.generation,
          expectedHistoryGeneration: values.expectedHistoryGeneration ?? api.getHistoryGeneration(),
          expectedUserId: values.expectedUserId ?? permissionContext.value.userId })
      }
    }
    if (!api) {
      if (!canViewDocument.value || documentCommandLocked(id)) return false
      if (values.unitId !== undefined && values.unitId !== model.value.id
        || values.expectedUserId !== undefined && values.expectedUserId !== permissionContext.value.userId
        || values.expectedRevision !== undefined || values.expectedHistoryGeneration !== undefined || values.inputGeneration !== undefined
        || Object.hasOwn(values, 'host') && !sameDocumentBlockHost(values.host, editingHost.value)) return false
      if (note) return id === DOCUMENT_TABLE_UI_COMMANDS.properties ? openNoteTableProperties(values) : toggleNoteTableToolbar()
      if (id === DOCUMENT_TABLE_VIEWPORT_COMMANDS.setScrollLeft || id === DOCUMENT_TABLE_VIEWPORT_COMMANDS.ensureColumns) {
        if (editingHost.value && editingHost.value.kind !== DocHostKind.Story || !values.tableId || !resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value,
          'view', permissionTargetsForBlock(editingModel.value, values.tableId)).allowed) return false
        return canvasRef.value?.positionTable(id, { ...values, host: editingHost.value }) ?? false
      }
      if (id !== DOCUMENT_TABLE_UI_COMMANDS.properties) {
        const alias = id === DOCUMENT_TABLE_UI_COMMANDS.floatingToolbar ? DOCUMENT_TABLE_UI_COMMANDS.legacyFloatingToolbar : DOCUMENT_TABLE_UI_COMMANDS.floatingToolbar
        if (documentCommandLocked(alias)) return false
        tableFloatingToolbarOpen.value = !tableFloatingToolbarOpen.value
        return true
      }
      const target = captureStructureTarget(false)
      if (!target || !structureTargetCurrent(target)) return false
      const properties = resolveDocumentTableUiProperties(editingModel.value, selection.value, values)
      if (!properties || !resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'view',
        permissionTargetsForBlock(editingModel.value, properties.tableId)).allowed) return false
      tablePropertiesClosingTarget = undefined
      tableProperties.value = { open: true, tableId: properties.tableId, range: { ...properties.range }, kind: properties.propertiesKind,
        host: target.host && { ...target.host }, type: properties.columnType, target }
      return true
    }
    const input = api.getInputState(), host = editingHost.value && { ...editingHost.value }
    return api.executeTableUiCommand(id, { ...values, host, expectedRevision: api.getModelRevision(),
      expectedHistoryGeneration: api.getHistoryGeneration(), expectedUserId: api.getCurrentUserId(),
      ...(input?.valid && input.location.kind === DocInputKind.Body && sameDocumentBlockHost(input.location.host, host) ? { inputGeneration: input.generation } : {}) })
  } catch (error) { notify(error instanceof Error ? error.message : String(error)); return false }
}
function applyTableProperties(command: DocumentTableCommand) {
  const dialog = tableProperties.value, target = dialog?.target
  if (dialog?.open && dialog.noteTarget) {
    if (!dialog.noteTarget.current() || !isDocumentNoteTableCommand(command) || command.tableId !== dialog.tableId
      || !documentNoteTablePropertiesMatch(dialog.noteTarget.focus.tableSelection, { tableId: command.tableId, range: command.range })) return
    const feedback = { selectionCurrent: false }
    if (executeNoteTable(command, feedback) && tableProperties.value === dialog) {
      noteTableClosingTarget = feedback.selectionCurrent ? captureNoteTableDialogTarget() : undefined
      tableProperties.value = { ...dialog, open: false }
    }
    return
  }
  if (!dialog?.open || !target || !structureTargetCurrent(target) || command.tableId !== dialog.tableId
    || !sameDocumentBlockHost(dialog.host, editingHost.value)) return
  const feedback = { selectionCurrent: true }
  if (execute(command, false, feedback) && tableProperties.value === dialog) {
    tablePropertiesClosingTarget = feedback.selectionCurrent ? captureStructureTarget(false) : undefined
    tableProperties.value = { ...dialog, open: false }
  }
}
function setTablePropertiesOpen(open: boolean, restoreFocus = true) {
  const dialog = tableProperties.value
  if (!dialog) return
  noteTableClosingTarget = !open && restoreFocus && dialog.noteTarget?.current() ? dialog.noteTarget : undefined
  tablePropertiesClosingTarget = !open && restoreFocus && dialog.target && structureTargetCurrent(dialog.target) ? dialog.target : undefined
  tableProperties.value = { ...dialog, open }
}
function closeTableProperties() {
  const note = noteTableClosingTarget; noteTableClosingTarget = undefined
  if (note?.current()) scheduleInputFocus(() => { if (note.current() && inputFocusAvailable()) canvasRef.value?.focus() })
  if (tableProperties.value?.noteTarget && !tableProperties.value.open) tableProperties.value = undefined
  const target = tablePropertiesClosingTarget; tablePropertiesClosingTarget = undefined
  if (target && structureTargetCurrent(target)) scheduleInputFocus(() => { if (structureTargetCurrent(target)) canvasRef.value?.focus() })
}
function insertTableFromDialog(size: { rows: number; columns: number; options?: DocumentTableInsertOptions }) {
  if (!tableInsertOpen.value || tableInsertionDisabled.value) return
  tableInsertOpen.value = false
  execute({ ...size.options, id: 'doc.command.create-table', rowCount: size.rows, colCount: size.columns })
}
function openTocInsertDialog(mode: 'automatic' | 'custom') {
  if (!canInsertToc.value) return
  if (mode === 'automatic' && !collectDocumentTocHeadings(model.value, DEFAULT_DOCUMENT_TOC_OPTIONS.levels).length) {
    notify(createRibbonTranslator(officeLocale.value, 'doc')('document.toc.no-headings', 'There are no headings to include in a table of contents.'))
    return
  }
  if (mode === 'automatic') {
    const translate = createRibbonTranslator(officeLocale.value, 'doc')
    execute({ id: 'doc.command.insert-table-of-contents', ...DEFAULT_DOCUMENT_TOC_OPTIONS,
      pageNumbers: currentTocPageNumbers.value, pageLocations: currentTocPageLocations.value, title: translate('document.toc.contents-title', 'Contents') })
    return
  }
  const target = captureTocDialogTarget()
  if (!target) return
  tocDialogTarget.value = target; tocDialogError.value = ''; tocDialogClosingTarget = undefined
  tocDialogOptions.value = { ...DEFAULT_DOCUMENT_TOC_OPTIONS }
  tocDialog.value = { open: true, mode: 'insert', insertMode: 'custom', updateMode: 'pageNumbersOnly' }
}
function openTocUpdateDialog(tocId: string) {
  if (!canEditSelectedToc.value || selectedTocId.value !== tocId) return false
  const target = captureTocDialogTarget()
  if (!target) return false
  tocDialogTarget.value = target; tocDialogError.value = ''; tocDialogClosingTarget = undefined
  tocDialogOptions.value = selectedTocOptions.value
  tocDialog.value = { open: true, mode: 'update', insertMode: 'custom', tocId, updateMode: selectedTocActionStates.value.pageNumbersOnly.available ? 'pageNumbersOnly' : 'all' }
  return true
}
function captureTocDialogTarget(): StructureDialogTarget | undefined {
  const api = liveDocumentApi.value
  if (api && !api.getInputState()) {
    if (api.id !== model.value.id || !api.setInputSelection(selection.value)) return undefined
  }
  return captureStructureTarget()
}
function setTocDialogOpen(open: boolean, restoreFocus = true) {
  if (open) return
  const target = tocDialogTarget.value
  tocDialogClosingTarget = restoreFocus && target && structureTargetCurrent(target) ? target : undefined
  tocDialog.value = { ...tocDialog.value, open: false }
  tocDialogTarget.value = undefined
}
function onTocDialogClosed() {
  const target = tocDialogClosingTarget
  tocDialogClosingTarget = undefined
  closeStructureDialog(target)
}
function applyTocDialog(payload: { options: DocumentTocOptions; updateMode?: DocumentTocUpdateMode }) {
  if (!tocDialog.value.open || tocDialogDisabled.value) return
  const dialog = tocDialog.value, target = tocDialogTarget.value
  if (!target || !structureTargetCurrent(target)) return
  const updateMode = payload.updateMode ?? 'pageNumbersOnly'
  if (dialog.mode === 'update' && (!dialog.tocId || selectedTocId.value !== dialog.tocId || !selectedTocActionStates.value[updateMode].available)) return
  tocDialogError.value = ''
  const feedback: { selectionCurrent: boolean; modelRevision?: number; error?: string } = { selectionCurrent: true }
  const command: DocumentCommand = dialog.mode === 'insert'
    ? { id: 'doc.command.insert-table-of-contents', ...payload.options, pageNumbers: currentTocPageNumbers.value, pageLocations: currentTocPageLocations.value }
    : { id: 'doc.command.update-table-of-contents', tocId: dialog.tocId!, mode: updateMode, pageNumbers: currentTocPageNumbers.value, pageLocations: currentTocPageLocations.value }
  const accepted = execute(command, false, feedback)
  if (tocDialog.value !== dialog) return
  if (!accepted) { tocDialogError.value = feedback.error ?? '目录未应用，请检查文档、输入位置和编辑权限。'; return }
  tocDialogClosingTarget = feedback.selectionCurrent ? captureStructureTarget() : undefined
  tocDialog.value = { ...dialog, open: false }
  tocDialogTarget.value = undefined
}
function dismissTableContextMenu(event?: Event) {
  if (event && documentContextPopup.value && event.composedPath().includes(documentContextPopup.value)) return
  noteTableContext.value = undefined
  documentContextMenu.value = undefined
}
function documentContextPopupContainer(trigger: HTMLElement): HTMLElement {
  return documentContextPopup.value ?? trigger.ownerDocument.body
}
watch([model, selection, editingHost, inputStateActive, () => permissionContext.value.userId], () => {
  const menu = documentContextMenu.value, target = menu?.structuredTarget
  if (!menu) return
  if (!inputStateActive.value || menu.fieldRequest.source !== model.value || !sameDocumentBlockHost(menu.fieldRequest.host, editingHost.value)
    || target && (target.userId !== permissionContext.value.userId
      || !sameDocumentInputLocation({ kind: 'body', selection: target.selection }, { kind: 'body', selection: selection.value }))) dismissTableContextMenu()
}, { flush: 'post' })
function documentShortcutsEnabled() { return menuExtensions.value?.shortcuts.isEnabled() !== false }
function scheduleSearchFocus(open: boolean) {
  const root = workbenchRef.value, doc = root?.ownerDocument, previous = doc?.activeElement
  if (!root || !doc) return
  const owner = previous?.closest('.document-workbench,.excel-workbench,.pdf-workbench')
  if (owner && owner !== root) return
  if (!open && previous && previous !== doc.body && !root.contains(previous)) return
  scheduleInputFocus(() => {
    if (root !== workbenchRef.value || !root.isConnected || showFind.value !== open || searchDisabled.value || searchInputComposing.value) return
    // Removal of the old button/field can release focus to body. A newly focused control owns it instead.
    const released = doc.activeElement === doc.body && (!previous?.isConnected || previous.matches(':disabled'))
    if (doc.activeElement !== previous && !released) return
    if (open) searchPanelRef.value?.focus()
    else canvasRef.value?.focus()
  })
}
function cannotOpenSearchPanel(replace = false) {
  const id = replace ? 'ui.operation.open-replace-dialog' : 'ui.operation.open-find-dialog'
  return searchDisabled.value || searchInputComposing.value || documentCommandLocked(id)
}
function openSearchPanel(replace = false) {
  if (cannotOpenSearchPanel(replace)) return
  replaceRevealed.value = replace || (showFind.value && replaceRevealed.value)
  showFind.value = true
  scheduleSearchFocus(true)
}
function onWorkbenchKeydown(event: KeyboardEvent) {
  if (event.defaultPrevented || event.isComposing || event.keyCode === 229) return
  if (officeEmbedHasInnerBoundary(workbenchRef.value, event.target)) return
  const key = event.key.toLowerCase()
  const inSearchPanel = event.target instanceof Element && !!event.target.closest('.find-replace-toolbar')
  // Panel Escape never falls through to note exit, context menus or format painter.
  if (inSearchPanel && key === 'escape') return
  if ((event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey && ['f', 'h', 's', 'p'].includes(key)) {
    if (!inputStateActive.value || documentInputComposing.value || searchInputComposing.value) return
    if (key === 'f' || key === 'h') {
      const mac = /Mac|iPhone|iPad/u.test(workbenchRef.value?.ownerDocument.defaultView?.navigator.platform ?? '')
      if (inSearchPanel && (key === 'f' || replaceRevealed.value)) {
        event.preventDefault(); event.stopPropagation(); scheduleSearchFocus(true); return
      }
      if (cannotOpenSearchPanel(key === 'h') || !documentShortcutsEnabled() || event.repeat || (event.ctrlKey === event.metaKey)
        || event.metaKey && !(mac && key === 'f')) return
    }
    event.preventDefault(); event.stopPropagation()
    if (key === 'f' || key === 'h') {
      onRibbonExecute(key === 'h' ? 'ui.operation.open-replace-dialog' : 'ui.operation.open-find-dialog')
    } else if (key === 'p') onRibbonExecute('doc.command.print')
    else saveDocument()
    return
  }
  if ((event.ctrlKey || event.metaKey) && !event.altKey && (key === 'z' || key === 'y')
    && inputStateActive.value && !documentInputComposing.value && !searchInputComposing.value && documentShortcutsEnabled()
    && event.target instanceof HTMLElement && !event.target.closest('input, textarea, select, [contenteditable="true"], [role="dialog"]')) {
    event.preventDefault(); event.stopPropagation()
    requestHistory(key === 'y' || event.shiftKey ? 'redo' : 'undo')
    return
  }
  if (event.ctrlKey !== event.metaKey && !event.altKey && !event.shiftKey && !event.repeat
    && (event.keyCode ? event.keyCode === 75 : key === 'k') && documentShortcutsEnabled() && hyperlinkState.value.available
    && event.target instanceof HTMLElement && event.target === workbenchRef.value?.ownerDocument.activeElement
    && event.target.closest('.document-input-bridge, .document-story-bridge')) {
    event.preventDefault(); event.stopPropagation(); onRibbonExecute('doc.operation.show-hyper-link-edit-popup'); return
  }
  if (event.key === 'Escape' && painter.value && !event.isComposing) { event.preventDefault(); painter.value = undefined; canvasRef.value?.focus(); return }
  if (event.key === 'Escape' && noteTableContext.value) { event.preventDefault(); noteTableContext.value = undefined; canvasRef.value?.focus(); return }
  if (event.key === 'Escape' && documentContextMenu.value) { event.preventDefault(); documentContextMenu.value = undefined; canvasRef.value?.focus(); return }
  if (event.key === 'Escape' && editingHost.value?.kind === DocHostKind.Note) { event.preventDefault(); closeStory() }
}
watch([workbenchRef, menuExtensions], ([root, registry], _previous, cleanup) => {
  if (!root || !registry) return
  const owner = registry.shortcuts.bind(root, () => inputStateActive.value && !documentInputComposing.value && !searchInputComposing.value)
  cleanup(() => owner.dispose())
}, { immediate: true, flush: 'post' })
const imageEditor = useDocumentImageEditor({ source: () => model.value, model: () => editingModel.value, host: () => editingHost.value, selection: () => selection.value,
  api: () => liveDocumentApi.value, session: () => captureInputSession(), permission: () => permissionContext.value,
  noteObject: () => noteObjectFocus.value,
  inactive: () => !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value,
  layout: () => editingLayoutSource.value === model.value ? editingLayout.value : undefined, execute, focus: () => canvasRef.value?.focus(), notify })
const { selectedId: selectedImageId, selectedIds: selectedImageIds, open: imagePanelOpen, mode: imagePanelMode, image: imagePanelImage, editorKey: imagePanelKey,
  busy: imagePanelBusy, error: imagePanelError, readOnly: imagePanelReadOnly, composing: imagePanelComposing,
  close: closeImageEditor, apply: applyImageEditor, choose: chooseImageEditor, closed: closedImageEditor } = imageEditor
watch([model, () => permissionContext.value.userId, () => model.value.permissionRules, liveDocumentApi],
  ([source, user, , api], [oldSource, oldUser, , oldApi]) => {
    const table = noteTableFocus.value
    if (table && (user !== oldUser || api !== oldApi || source.id !== oldSource.id || !resolveDocumentNoteTableFocus(source, table, permissionContext.value)
      || api && !captureInputSession()?.noteTable)) releaseNoteObjectView()
    const object = noteObjectFocus.value
    if (!object) return
    if (user !== oldUser || api !== oldApi || source.id !== oldSource.id || !resolveDocumentNoteObjectFocus(source, object, permissionContext.value)
      || api && !captureInputSession()?.noteObject) releaseNoteObjectView()
  }, { flush: 'post' })
const shapeEditor=useDocumentShapes({source:()=>model.value,model:()=>editingModel.value,host:()=>editingHost.value,selection:()=>selection.value,
  api:()=>liveDocumentApi.value,session:()=>captureInputSession(),permission:()=>permissionContext.value,inactive:()=>!inputStateActive.value||documentInputComposing.value||legacyStoryActive.value,
  layout:()=>editingLayoutSource.value===model.value?editingLayout.value:undefined,execute,focus:()=>canvasRef.value?.focus(),navigate:navigateShapeOwner})
const {selectedId:selectedShapeId,toolbarVisible:shapeToolbarVisible}=shapeEditor
const freehandEditable = computed(() => shapeEditor.canInsert.value && !documentInputComposing.value
  && inputStateActive.value && !legacyStoryActive.value && !blockHostInspection.value)
const freehandStyle = computed(() => freehandTool.value === 'pen' || freehandTool.value === 'highlighter'
  ? freehandStyles.value[freehandTool.value] : undefined)
watch([() => model.value.id, editingHost, freehandEditable], () => { freehandTool.value = 'select' })
const selectedDrawingRefs=ref<DocumentDrawingRef[]>([]),chartEditor=useDocumentChartEditor({source:()=>model.value,model:()=>editingModel.value,selection:()=>selection.value,host:()=>editingHost.value,session:()=>captureInputSession(),beginSession:()=>captureInputSession(model.value),permission:()=>permissionContext.value,
  owner:()=>liveDocumentApi.value??props.studio,root:()=>workbenchRef.value??undefined,historyGeneration:()=>liveDocumentApi.value?.getHistoryGeneration(),
  assertHostAccess: action => {
    const unitId = model.value.id, studio = props.studio, api = liveDocumentApi.value
    if (unitId) studio?.assertContentReadAllowed(unitId)
    if (action === 'copy') {
      if (api) api.assertCanCopyContent()
      else if (unitId) studio?.assertCanCopyContent(unitId)
    } else if (action === 'print') {
      if (api) api.assertCanPrint()
      else if (unitId) studio?.assertCanPrintDocument(unitId)
    } else if (action === 'export') {
      if (api) api.assertCanExport()
      else if (unitId) studio?.assertCanExportDocument(unitId)
    }
  },
  inactive:()=>!inputStateActive.value||documentInputComposing.value||legacyStoryActive.value||!canViewDocument.value,execute,
  workerFactory:()=>liveDocumentApi.value?.createAuxiliaryWorker('documentChartData')??props.studio?.createAuxiliaryWorker('documentChartData',model.value.id)
    ??new Worker(new URL('../features/document/charts/document-chart-data.worker.ts',import.meta.url),{type:'module',name:'office-document-chart-data'}),
  translate:(key,fallback)=>documentTranslator.value(key,fallback),
  focus:()=>scheduleInputFocus(()=>canvasRef.value?.focus())})
const {open:chartPanelOpen,inserting:chartInserting,draft:chartDraft,error:chartError,
  apply:applyChartEditor,remove:removeChartEditor,close:closeChartEditor,closed:closedChartEditor}=chartEditor
const chartEditorDisabled=computed(()=>!chartPanelOpen.value||!chartEditor.current()||!chartEditor.dataReady.value)
function onDrawingSelection(refs:DocumentDrawingRef[]){selectedDrawingRefs.value=refs;if(refs.length){selectedImageId.value=undefined;shapeEditor.select();documentContextMenu.value=undefined}}
function onDrawingCommand(request:DocumentDrawingCanvasRequest){const session=captureInputSession();if(request.source!==model.value||JSON.stringify(request.selection)!==JSON.stringify(selection.value)||!sameDocumentBlockHost(request.host,editingHost.value)||!inputStateActive.value||documentInputComposing.value
  ||request.userId!==undefined&&request.userId!==permissionContext.value.userId
  ||request.drawingSelection&&JSON.stringify(request.drawingSelection)!==JSON.stringify(selectedDrawingRefs.value.length?selectedDrawingRefs.value:selectedShapeId.value?[{kind:'shape',id:selectedShapeId.value}]:selectedImageIds.value.map(id=>({kind:'image',id})))
  ||liveDocumentApi.value&&(!request.session?.valid||!session?.valid||request.session.generation!==session.generation||request.session.modelRevision!==session.modelRevision||!sameDocumentInputLocation(request.session.location,session.location)))return
  const selected=selectedDrawingRefs.value,feedback={selectionCurrent:true}
  const accepted=execute({...request.command,...(request.host?{host:request.host}:{})},true,feedback)
  if(accepted&&feedback.selectionCurrent&&selected===selectedDrawingRefs.value&&['doc.command.remove-drawings','doc.command.group-drawings','doc.command.ungroup-drawings'].includes(request.command.id))selectedDrawingRefs.value=[]}
let chartDrawingUiGuard: { source: DocumentModel; api: FDocument | undefined; refs: DocumentDrawingRef[] } | undefined
function onDrawingOperation(object:DocumentCanvasDrawing,target:DocumentDrawingUiTarget){const session=captureInputSession();if(object.ref.kind===DocDrawingKind.Chart&&target.source===model.value&&target.userId===permissionContext.value.userId
  &&inputStateActive.value&&!documentInputComposing.value&&sameDocumentBlockHost(target.host,editingHost.value)&&JSON.stringify(target.selection)===JSON.stringify(selection.value)
  &&target.refs.length===1&&target.refs[0]?.kind==='chart'&&target.refs[0]?.id===object.ref.id
  &&selectedDrawingRefs.value.length===1&&selectedDrawingRefs.value[0]?.kind==='chart'&&selectedDrawingRefs.value[0]?.id===object.ref.id
  &&(!liveDocumentApi.value||target.session?.valid&&session?.valid&&target.session.generation===session.generation&&target.session.modelRevision===session.modelRevision&&sameDocumentInputLocation(target.session.location,session.location))){
    const chart=editingModel.value.charts?.find(chart=>chart.id===object.ref.id)
    if(!chart)return
    const previous=chartDrawingUiGuard
    chartDrawingUiGuard={source:model.value,api:liveDocumentApi.value,refs:selectedDrawingRefs.value}
    try{requestChartUiCommand(DOCUMENT_CHART_UI_COMMANDS.edit,{chartId:documentChartResourceIds(chart).chartId,drawingId:chart.id})}
    finally{chartDrawingUiGuard=previous}
  }}
watch([() => model.value.id, liveDocumentApi, () => editingHost.value && documentBlockHostId(editingHost.value),
  () => permissionContext.value.userId, inputStateActive], () => { selectedDrawingRefs.value = [] }, { flush: 'sync' })
function navigateShapeOwner(shape:DocumentDrawingShapeDTO):boolean{
  const point=documentShapePlaceholderIndex(model.value).get(shape.id),scoped=shape.placement.host?documentModelForBlockHost(model.value,shape.placement.host):model.value
  const target=point&&textTargets(scoped).find(target=>(target.cellBlockId??target.blockId)===point.paragraph.id)
  if(!point||!target)return false
  activateNotePosition({host:shape.placement.host,selection:collapsedSelection({...target,offset:point.offset})})
  return sameDocumentBlockHost(editingHost.value,shape.placement.host)
}
function shapeCanvasCurrent(target:DocumentShapeCanvasTarget):boolean{return documentShapeCanvasTargetCurrent(target,{source:model.value,model:editingModel.value,selection:selection.value,host:editingHost.value,
  session:captureInputSession(),requireSession:!!liveDocumentApi.value,disabled:!inputStateActive.value||documentInputComposing.value||legacyStoryActive.value})}
function onShapeSelection(target?:DocumentShapeCanvasTarget){if(!target){shapeEditor.select();return}if(shapeCanvasCurrent(target)){selectedImageId.value=undefined;shapeEditor.select(target.shapeId,target.instance);documentContextMenu.value=undefined}}
function onShapeCommand(request:DocumentShapeCanvasCommandRequest){if(shapeCanvasCurrent(request.target)&&documentShapeCanvasCommandMatchesTarget(request)&&shapeEditor.select(request.target.shapeId,request.target.instance))shapeEditor.commit(request.command)}
function onShapeOperation(request:DocumentShapeCanvasOperationRequest){if(shapeCanvasCurrent(request.target)&&shapeEditor.select(request.target.shapeId,request.target.instance))shapeEditor.show(request.mode==='text'?'text':'format')}
watch(selectedShapeId,id=>{if(id){selectedImageId.value=undefined;activeTab.value='docs-shape-ui.ribbon.shape-format'}})
watch(selectedImageId,id=>{if(id)shapeEditor.select()})
watch(imagePanelOpen, open => { imageOverlayActive.value = open; if (open) inputStateEpoch++ }, { flush: 'sync' })
// The object transaction belongs to the shared Facade. Never publish a
// standalone replacement when a studio owns the document and its history.
function executeNoteTable(command: DocumentNoteTableCommand, feedback?: { selectionCurrent: boolean; error?: string }): boolean {
  const focus = noteTableFocus.value, source = model.value, api = liveDocumentApi.value, context = permissionContext.value
  if (!focus || !inputStateActive.value || documentInputComposing.value
    || documentCommandLocked(command.id) || !nativeDocumentProtectionAllows(source, 'edit')
    || !sameDocumentBlockHost(focus.host, editingHost.value) || !resolveDocumentNoteTableFocus(source, focus, context)
    || !resolveDocumentPermission(source.permissionRules ?? [], context, 'edit',
      documentNotePermissionTargets(source, focus.host.noteKind, focus.host.noteId)).allowed) return false
  try {
    if (api) {
      const before = captureInputSession(source)
      if (!before?.noteTable || !sameDocumentNoteTableFocus(before.noteTable, focus) || !api.executeNoteTableCommand(command)) return false
      if (feedback) {
        const current = api === liveDocumentApi.value && !api.isDisposed && inputStateActive.value ? api.getInputState() : undefined
        feedback.selectionCurrent = current?.generation === before.generation + 1 && current.modelRevision === before.modelRevision + 1
          && current.modelRevision === api.getModelRevision() && (current.valid
            ? current.location.kind === DocInputKind.Body && sameDocumentBlockHost(current.location.host, focus.host)
              && current.location.selection.focus.blockId === focus.tableSelection.tableId
            : current.noteFocusCleared === true || sameDocumentBlockHost(current.noteTable?.host ?? current.noteObject?.host, focus.host))
      }
    } else {
      const next = cloneModel(source), scoped = documentModelForBlockHost(next, focus.host, true)
      const result = applyDocumentNoteTableEdit(scoped, focus.tableSelection, command, context)
      applyDocumentBlockHostModel(next, focus.host, scoped)
      if (JSON.stringify(next) === JSON.stringify(source)) return false
      const destination = result.kind === 'table' ? resolveDocumentNoteTableFocus(next, { host: focus.host, tableSelection: result.tableSelection }, context)
        : result.kind === 'image' ? resolveDocumentNoteObjectFocus(next, { host: focus.host, imageId: result.imageId }, context) : undefined
      if ((result.kind === 'table' || result.kind === 'image') && !destination) return false
      if (result.kind === 'text' && !resolveDocumentPermission(next.permissionRules ?? [], context, 'view',
        permissionTargetsForSelection(documentModelForBlockHost(next, focus.host), result.selection)).allowed) return false
      const epoch = inputStateEpoch
      publish(next, true)
      if (feedback) feedback.selectionCurrent = false
      // The standalone host can change document or pick a different object in an emit listener.
      if (model.value !== next || epoch !== inputStateEpoch || liveDocumentApi.value || !inputStateActive.value
        || noteTableFocus.value !== focus || !sameDocumentBlockHost(focus.host, editingHost.value)) return true
      if (destination) showNoteObject(destination)
      else if (result.kind === 'text') activateNotePosition({ host: focus.host, selection: result.selection })
      else releaseNoteObjectView(true)
      if (feedback) feedback.selectionCurrent = model.value === next && !liveDocumentApi.value && (result.kind === 'clear'
        ? !noteTableFocus.value && !noteObjectFocus.value && tableInputCleared.value
        : sameDocumentBlockHost(editingHost.value, focus.host) && (result.kind === 'text'
          ? JSON.stringify(selection.value) === JSON.stringify(result.selection)
          : result.kind === 'image' ? noteObjectFocus.value?.imageId === result.imageId
            : sameDocumentTableViewSelection(noteTableFocus.value?.tableSelection, result.tableSelection)))
    }
    if (command.id === 'doc.command.table-set-background' && command.color) tableColors.value = { ...tableColors.value, background: command.color }
    if (command.id === 'doc.command.table-set-border-color' && command.color) tableColors.value = { ...tableColors.value, border: command.color }
    return true
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error)
    if (feedback) feedback.error = message
    else notify(message)
    return false
  }
}
function executeNoteImage(command: DocumentImageObjectCommand, feedback?: { selectionCurrent: boolean; error?: string }): boolean {
  const object = noteObjectFocus.value, source = model.value, api = liveDocumentApi.value, context = permissionContext.value
  if (!object || !inputStateActive.value || documentInputComposing.value || object.imageId !== command.imageId
    || !sameDocumentBlockHost(object.host, editingHost.value) || !resolveDocumentNoteObjectFocus(source, object, context)
    || !resolveDocumentPermission(source.permissionRules ?? [], context, 'edit',
      documentNotePermissionTargets(source, object.host.noteKind, object.host.noteId)).allowed) return false
  try {
    if (api) {
      const before = captureInputSession(source)
      if (!before?.noteObject || !sameDocumentNoteObjectFocus(before.noteObject, object)) return false
      const changed = api.executeNoteImageCommand(command)
      const current = captureInputSession()
      if (feedback) feedback.selectionCurrent = changed && current?.generation === before.generation + 1
        && current.modelRevision === before.modelRevision + 1 && sameDocumentNoteObjectFocus(current.noteObject, object)
      return changed
    }
    const next = cloneModel(source), scoped = documentModelForBlockHost(next, object.host, true)
    applyDocumentNoteImageCommand(scoped, command, context)
    applyDocumentBlockHostModel(next, object.host, scoped)
    if (JSON.stringify(next) === JSON.stringify(source)) return false
    publish(next, true)
    const retained = resolveDocumentNoteObjectFocus(next, object, context)
    if (feedback) feedback.selectionCurrent = !!retained
    if (!retained && model.value === next) closeStory()
    return true
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error)
    if (feedback) feedback.error = message
    else notify(message)
    return false
  }
}
function imageCanvasCurrent(target: DocumentImageCanvasTarget, requireImageSelection = false): boolean {
  if (noteObjectFocus.value && (noteObjectFocus.value.imageId !== target.imageId || (target.imageIds?.length ?? 1) !== 1
    || !resolveDocumentNoteObjectFocus(model.value, noteObjectFocus.value, permissionContext.value))) return false
  return documentImageCanvasTargetCurrent(target, { source: model.value, model: editingModel.value, selection: selection.value, host: editingHost.value,
    ...(requireImageSelection ? { imageIds: selectedImageIds.value } : {}),
    session: captureInputSession(), requireSession: !!liveDocumentApi.value, disabled: !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value })
}
function onImageSelection(target?: DocumentImageCanvasTarget) {
  if (!target) { if (!noteObjectFocus.value) selectedImageId.value = undefined; return }
  if (imageCanvasCurrent(target)) { imageEditor.selectImages(target.imageIds ?? [target.imageId]); documentContextMenu.value = undefined }
}
function onImageCommand(request: DocumentImageCanvasCommandRequest) {
  if (!imageCanvasCurrent(request.target, true) || !documentImageCanvasCommandMatchesTarget(request)
    || (request.target.imageIds ?? [request.target.imageId]).some(id => !imageEditor.editable(id))) return
  execute({ ...request.command, ...(request.target.host ? { host: request.target.host } : {}) })
}
function onImageOperation(request: DocumentImageCanvasOperationRequest) {
  if (selectedImageIds.value.length === 1 && imageCanvasCurrent(request.target, true)) imageEditor.show(request.mode, request.target.imageId)
}
function insertImage(paragraphMenuPlacement?: 'below') { imageEditor.show('insert', undefined, paragraphMenuPlacement) }
function insertLink(params?: unknown) {
  if (!inputStateActive.value || documentInputComposing.value || insertModalComposing.value) return
  hideHyperlinkInfo()
  const resolved = resolveDocumentHyperlinkOperation(model.value, 'doc.operation.show-hyper-link-edit-popup', params, permissionContext.value)
  if (!resolved) return
  if (resolved.kind === 'link') {
    const source = model.value, previousTab = activeTab.value
    const changeHost = legacyStoryActive.value || !sameDocumentBlockHost(resolved.host, editingHost.value)
    if (changeHost) {
      activateNotePosition({ host: resolved.host, selection: resolved.link.selection }, !!resolved.host)
      activeTab.value = previousTab
    }
    if (!changeHost) onSelection(cloneDocumentSelection(resolved.link.selection))
    if (source !== model.value || !sameDocumentBlockHost(resolved.host, editingHost.value)
      || JSON.stringify(resolved.link.selection) !== JSON.stringify(selection.value)) return
  }
  if (!hyperlinkState.value.available) return
  const target = captureStructureTarget()
  if (!target) return
  const link = resolved.kind === 'link' ? resolved.link : hyperlinkState.value.link
  abortPictureImageRead(); pictureReplacementRequest.value = undefined; pendingPictureFocus = undefined
  hyperlinkDialog.value = { target, link }; pendingHyperlinkFocus = undefined
  modalKind.value = 'link'; modalValue.value = link?.target ?? currentMarks.value.href ?? ''
  modalLabel.value = link?.label ?? ''; modalError.value = ''; modalOpen.value = true
}
function applyHyperlink(command: DocumentHyperlinkCommand) {
  if (!modalOpen.value || modalKind.value !== 'link' || insertModalComposing.value || !insertModalAvailable.value) return
  const feedback: { selectionCurrent: boolean; error?: string } = { selectionCurrent: true }
  if (!execute(command, false, feedback)) {
    modalError.value = feedback.error ?? hyperlinkState.value.reason ?? t('document.hyperlink.unavailable', '当前选区无法编辑链接。')
    return
  }
  modalOpen.value = false
  if (!feedback.selectionCurrent) return
  const source = model.value, api = liveDocumentApi.value, epoch = inputStateEpoch
  void nextTick(() => {
    if (!modalOpen.value && source === model.value && api === liveDocumentApi.value && epoch === inputStateEpoch) pendingHyperlinkFocus = captureStructureTarget()
  })
}
function removeHyperlink() {
  const link = hyperlinkDialog.value?.link
  if (link) applyHyperlink({ id: 'docs.command.delete-hyper-link', linkId: link.id })
}
function openHyperlink(target: string) {
  if (!inputStateActive.value || documentInputComposing.value) return false
  if (!target.startsWith('#')) {
    const url = safeUrl(target)
    if (!url) return false
    const browser = workbenchRef.value?.ownerDocument.defaultView ?? window
    browser.open(url, '_blank', 'noopener,noreferrer')
    return true
  }
  const destination = documentHyperlinkTargetLocation(model.value, target, permissionContext.value)
  return !!destination && activateSearchSelection(destination.selection, destination.host)
}
function acceptHyperlinkOperation(api: FDocument, request: DocumentHyperlinkOperationRequest): boolean {
  if (!inputStateActive.value || documentInputComposing.value || insertModalComposing.value || api !== liveDocumentApi.value || api.id !== model.value.id
    || request.unitId !== api.id || request.source !== api.getModel() || request.revision !== api.getModelRevision()
    || request.historyGeneration !== api.getHistoryGeneration() || request.inputGeneration !== api.getInputState()?.generation || request.userId !== api.getCurrentUserId()) return false
  if (request.id === 'doc.operation.toggle-hyper-link-info-popup') return toggleHyperlinkInfo(request.params)
  if (request.id === 'doc.operation.click-hyper-link') return request.target.kind === 'link' && openHyperlink(request.target.link.target)
  insertLink(request.params)
  return modalOpen.value && modalKind.value === 'link' && !!hyperlinkDialog.value
    && (request.target.kind !== 'link' || hyperlinkDialog.value.link?.id === request.target.link.id)
}
function hideHyperlinkInfo(force = false): boolean {
  if (hyperlinkInfoHideTimer) clearTimeout(hyperlinkInfoHideTimer)
  hyperlinkInfoHideTimer = undefined; hyperlinkInfoTarget.value = undefined; hyperlinkInfoError.value = ''; hyperlinkInfoCopying.value = false
  if (force && modalKind.value === 'link') { modalOpen.value = false; hyperlinkDialog.value = undefined; pendingHyperlinkFocus = undefined }
  return true
}
function keepHyperlinkInfo() {
  if (hyperlinkInfoHideTimer) clearTimeout(hyperlinkInfoHideTimer)
  hyperlinkInfoHideTimer = undefined
}
function deferHyperlinkInfoHide() {
  const current = hyperlinkInfoTarget.value
  if (!current?.fromHover) return
  keepHyperlinkInfo()
  hyperlinkInfoHideTimer = setTimeout(() => { if (current === hyperlinkInfoTarget.value) hideHyperlinkInfo() }, 500)
}
function toggleHyperlinkInfo(params?: unknown): boolean {
  if (params === undefined) return hideHyperlinkInfo()
  if (!inputStateActive.value || documentInputComposing.value || insertModalComposing.value || bookmarkPanelComposing.value || !params || typeof params !== 'object' || Array.isArray(params)) return false
  const input = params as Record<string, unknown>
  if (input.source !== undefined && input.source !== model.value) return false
  const resolved = resolveDocumentHyperlinkOperation(model.value, 'doc.operation.toggle-hyper-link-info-popup', params, permissionContext.value)
  if (!resolved || resolved.kind !== 'link') return false
  if (!sameDocumentBlockHost(resolved.host, editingHost.value) || legacyStoryActive.value) {
    if (input.fromHover === true || !activateSearchSelection(resolved.link.selection, resolved.host)) return false
  }
  const target = captureStructureTarget(false, input.fromHover === true)
  if (!target) return false
  keepHyperlinkInfo(); hyperlinkInfoError.value = ''; hyperlinkInfoCopying.value = false
  const { source: _source, fromHover: _fromHover, ...publicParams } = input
  hyperlinkInfoTarget.value = { target, link: resolved.link, host: resolved.host, params: publicParams, fromHover: input.fromHover === true }
  return true
}
function onHyperlinkPopupAction(action: DocumentHyperlinkPopupAction) {
  if (action === 'close') { hideHyperlinkInfo(); return }
  const info = hyperlinkInfoTarget.value
  if (!info || !structureTargetCurrent(info.target)) return
  keepHyperlinkInfo(); hyperlinkInfoError.value = ''
  if (action === 'open') { if (openHyperlink(info.link.target)) hideHyperlinkInfo(); return }
  if (action === 'copy') {
    const clipboard = workbenchRef.value?.ownerDocument.defaultView?.navigator.clipboard
    if (!clipboard) { hyperlinkInfoError.value = '当前环境未提供剪贴板写入接口。'; return }
    hyperlinkInfoCopying.value = true
    void clipboard.writeText(info.link.target).then(() => {
      if (info === hyperlinkInfoTarget.value && structureTargetCurrent(info.target)) notify('链接已复制。')
    }).catch(error => { if (info === hyperlinkInfoTarget.value) hyperlinkInfoError.value = error instanceof Error ? error.message : String(error) })
      .finally(() => { if (info === hyperlinkInfoTarget.value) hyperlinkInfoCopying.value = false })
    return
  }
  const scoped = info.host ? documentModelForBlockHost(model.value, info.host) : model.value
  if (!documentHyperlinkSelectionState(scoped, info.link.selection, permissionContext.value).available) return
  if (action === 'edit') { insertLink({ link: info.params }); return }
  if (!activateSearchSelection(info.link.selection, info.host)) return
  const feedback: { selectionCurrent: boolean; error?: string } = { selectionCurrent: true }
  if (execute({ id: 'docs.command.delete-hyper-link', linkId: info.link.id }, true, feedback)) hideHyperlinkInfo()
  else {
    const target = captureStructureTarget(false)
    if (target) hyperlinkInfoTarget.value = { ...info, target }
    hyperlinkInfoError.value = feedback.error ?? '无法移除此链接。'
  }
}
function openBookmarks() {
  if (bookmarkPanelComposing.value) return
  const target = captureStructureTarget(false)
  if (!target) return
  bookmarkPanelTarget.value = target; bookmarkClosingTarget = undefined; bookmarkPanelError.value = ''; bookmarkPanelOpen.value = true
}
function setBookmarkPanelOpen(open: boolean) {
  if (!open && bookmarkPanelComposing.value) return
  bookmarkPanelOpen.value = open
  if (!open) bookmarkClosingTarget = bookmarkPanelTarget.value
}
function onBookmarkPanelClosed() {
  const target = bookmarkClosingTarget ?? bookmarkPanelTarget.value
  bookmarkPanelTarget.value = undefined; bookmarkClosingTarget = undefined
  closeStructureDialog(target)
}
function onBookmarkAction(action: DocumentBookmarkDialogAction) {
  const target = bookmarkPanelTarget.value
  if (!target || !bookmarkPanelOpen.value || bookmarkPanelComposing.value || !structureTargetCurrent(target)) return
  bookmarkPanelError.value = ''
  try {
    if (action.type === 'navigate') {
      const location = documentBookmarkLocation(model.value, action.id, permissionContext.value)
      if (!location || !activateSearchSelection(location.selection, location.host, location.stored === true)) return
      bookmarkClosingTarget = captureStructureTarget(false); bookmarkPanelOpen.value = false
      return
    }
    const range = { range: cloneDocumentSelection(target.selection), rangeHost: target.host }
    const command: DocumentBookmarkCommand = action.type === 'add' ? { id: 'doc.command.add-bookmark', name: action.name, ...range }
      : action.type === 'rename' ? { id: 'doc.command.update-bookmark', bookmarkId: action.id, name: action.name, hidden: action.name.startsWith('_') }
        : action.type === 'move' ? { id: 'doc.command.update-bookmark', bookmarkId: action.id, ...range }
          : { id: 'doc.command.remove-bookmark', bookmarkId: action.id }
    const feedback: { selectionCurrent: boolean; error?: string } = { selectionCurrent: true }
    if (!execute(command, false, feedback)) { bookmarkPanelError.value = feedback.error ?? '无法修改此书签。'; return }
    if (!feedback.selectionCurrent) { bookmarkPanelOpen.value = false; bookmarkPanelTarget.value = undefined; return }
    bookmarkPanelTarget.value = captureStructureTarget(false)
  } catch (error) { bookmarkPanelError.value = error instanceof Error ? error.message : String(error) }
}
function pictureRequestCurrent(request: DocumentPictureReplacementRequest): boolean {
  return request === pictureReplacementRequest.value && request.api === liveDocumentApi.value
    && request.userId === permissionContext.value.userId && request.userId === request.api.getCurrentUserId() && contentControlRequestCurrent(request, true)
    && pictureOrSignatureCommandState(model.value, request.controlId, { host: editingHost.value, permission: permissionContext.value }).available
}
function openSelectedPictureReplacement(): boolean {
  const control = selectedContentControl.value, source = model.value, api = liveDocumentApi.value
  if (control?.type !== DocControlType.Picture || !api) return false
  const inputSession = captureInputSession(source)
  if (!inputSession?.valid || api !== liveDocumentApi.value) return false
  const request: DocumentPictureReplacementRequest = { api, source, controlId: control.id, userId: api.getCurrentUserId(), selection: cloneDocumentSelection(selection.value),
    host: editingHost.value && { ...editingHost.value }, inputSession }
  if (!contentControlRequestCurrent(request, true)) return false
  const state = pictureOrSignatureCommandState(source, control.id, { host: request.host, permission: permissionContext.value })
  if (!state.available) { notify(state.reason ?? '无法更换此内容控件的图片。'); return false }
  abortPictureImageRead(); pendingPictureFocus = undefined; pictureReplacementRequest.value = request
  hyperlinkDialog.value = undefined; pendingHyperlinkFocus = undefined
  modalKind.value = 'image'; modalValue.value = ''; modalError.value = ''; modalOpen.value = true
  return true
}
function executeSelectedRepeatingItem(id: DocumentContentControlRepeatingItemCommand['id'], ribbonCommandId?: DocumentContentControlRibbonCommandId) {
  const control = selectedContentControl.value, source = model.value, api = liveDocumentApi.value
  if (control?.type !== DocControlType.RepeatingSectionItem || !api) return
  const inputSession = captureInputSession(source), host = editingHost.value && { ...editingHost.value }
  if (!inputSession?.valid || api !== liveDocumentApi.value) return
  const command: DocumentContentControlRepeatingItemCommand = { id, params: { controlId: control.id } }
  const request = { source, controlId: control.id, selection: cloneDocumentSelection(selection.value), host, inputSession, command }
  if (!contentControlRequestCurrent(request, true)) return
  const state = contentControlRepeatingItemCommandState(source, command, { host, permission: permissionContext.value })
  if (!state.available) { notify(state.reason ?? '无法修改此重复项目。'); return }
  try {
    const changed = api.executeContentControlCommand(ribbonCommandId ?? id, { ...command.params, host,
      expectedRevision: inputSession.modelRevision, inputGeneration: inputSession.generation })
    const latest = api.getInputState()
    if (!changed || !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value || api !== liveDocumentApi.value
      || source.id !== model.value.id || !sameDocumentBlockHost(host, editingHost.value)
      || api.getModelRevision() !== inputSession.modelRevision + 1 || latest?.generation !== inputSession.generation
      || latest.location.kind !== DocInputKind.Body || !sameDocumentBlockHost(latest.location.host, host)) return
    const current = api.getModel(), result = documentContentControlSelectionAfterRepeatingItemEdit(request, current)
    if (!result) return
    model.value = current; onSelection(result.selection)
    const selected = captureInputSession()
    if (!inputStateActive.value || documentInputComposing.value || legacyStoryActive.value || api !== liveDocumentApi.value || model.value !== current
      || !sameDocumentBlockHost(host, editingHost.value) || !selected?.valid || selected.modelRevision !== inputSession.modelRevision + 1
      || selected.generation !== inputSession.generation + 1 || selected.location.kind !== DocInputKind.Body
      || !sameDocumentBlockHost(selected.location.host, host) || JSON.stringify(selected.location.selection) !== JSON.stringify(result.selection)) return
    activeContentControlId.value = result.controlId
    canvasRef.value?.scrollToBlock(result.selection.focus.blockId)
  } catch (error) {
    notify(error instanceof Error ? error.message : String(error))
  } finally {
    const token = api === liveDocumentApi.value && captureDocumentContentControlFocusToken(request, captureInputSession()), epoch = inputStateEpoch
    if (token) void nextTick(() => {
      if (api === liveDocumentApi.value && epoch === inputStateEpoch && documentContentControlFocusCurrent(token, {
        source: model.value, host: editingHost.value, session: captureInputSession(), selection: selection.value,
        disabled: !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value,
      })) canvasRef.value?.focus()
    })
  }
}
function onInsertModalClosed() {
  if (modalOpen.value) return
  if (modalKind.value === 'link') {
    const target = pendingHyperlinkFocus ?? hyperlinkDialog.value?.target
    hyperlinkDialog.value = undefined; pendingHyperlinkFocus = undefined
    closeStructureDialog(target)
    return
  }
  const request = pictureReplacementRequest.value
  const token = pendingPictureFocus ?? (request && captureDocumentContentControlFocusToken(request, captureInputSession()))
  abortPictureImageRead(); pictureReplacementRequest.value = undefined; pendingPictureFocus = undefined
  if (!token || !request || request.api !== liveDocumentApi.value) return
  void nextTick(() => {
    if (request.api === liveDocumentApi.value && documentContentControlFocusCurrent(token, { source: model.value, host: editingHost.value,
      session: captureInputSession(), selection: selection.value,
      disabled: !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value || imageOverlayActive.value })) canvasRef.value?.focus()
  })
}
function confirmModal() {
  if (!modalOpen.value || insertModalComposing.value || pictureImageBusy.value || !insertModalAvailable.value) return
  modalError.value = ''
  if (modalKind.value === 'link') {
    const target = modalValue.value.trim()
    if (target.startsWith('#') && !documentHyperlinkTargetLocation(model.value, target, permissionContext.value)) {
      modalError.value = t('document.hyperlink.missing-target', '找不到链接指向的书签或标题。')
      return
    }
    const link = hyperlinkDialog.value!.link
    applyHyperlink(link
      ? { id: 'docs.command.update-hyper-link', linkId: link.id, payload: modalValue.value, label: modalLabel.value }
      : { id: 'docs.command.add-hyper-link', payload: modalValue.value })
    return
  }
  const value = safeUrl(modalValue.value)
  if (!value) { modalError.value = '请输入有效的 http 或 https 地址'; return }
  void applyPictureImageSource(value)
}
function beforeImageUpload(file: File): false { void applyPictureImageSource(file); return false }
async function applyPictureImageSource(source: string | File) {
  if (!modalOpen.value || modalKind.value !== 'image' || insertModalComposing.value || pictureImageBusy.value || !pictureReplacementState.value.available) return
  const request = ++imageRequest
  const base = model.value
  const host = editingHost.value && { ...editingHost.value }
  const range = cloneDocumentSelection(selection.value)
  const replacement = pictureReplacementRequest.value
  const api = liveDocumentApi.value, input = api ? captureInputSession() : undefined
  if (replacement && !pictureRequestCurrent(replacement) || api && !input?.valid) return
  const active = new AbortController(); pictureImageAbort?.abort(); pictureImageAbort = active; pictureImageBusy.value = true; modalError.value = ''
  const release = trackDocumentImageTask(base, active)
  const current = () => {
    if (active.signal.aborted || request !== imageRequest || !modalOpen.value || modalKind.value !== 'image' || model.value !== base || api !== liveDocumentApi.value
      || !sameDocumentBlockHost(host, editingHost.value) || JSON.stringify(range) !== JSON.stringify(selection.value)
      || replacement && !pictureRequestCurrent(replacement)) return false
    const latest = input && captureInputSession()
    return !input || latest?.valid === true && latest.generation === input.generation && latest.modelRevision === input.modelRevision
  }
  try {
    const resource = await prepareDocumentImageSource(source, active.signal, current)
    if (!current()) return
    const imageInfo = documentImageFromResource(resource, { alt: typeof source === 'string' ? '图片' : source.name, width: Math.min(500, resource.width) }, typeof source === 'string' ? source : undefined)
    if (replacement) { if (!replaceSelectedPicture(imageInfo)) return }
    else if (!execute({ id: 'doc.command.insert-image', image: imageInfo }, false)) return
    modalOpen.value = false
  } catch (error) {
    if (current()) modalError.value = error instanceof Error ? error.message : String(error)
  } finally {
    release()
    if (pictureImageAbort === active) { pictureImageAbort = undefined; pictureImageBusy.value = false }
  }
}
function replaceSelectedPicture(image: DocumentImage | undefined): boolean {
  const request = pictureReplacementRequest.value, api = liveDocumentApi.value
  if (!request || !api || !pictureRequestCurrent(request) || !request.inputSession?.valid) return false
  const input = request.inputSession, host = request.host, controlId = request.controlId
  try {
    if (!image && !signatureReplacement.value) return false
    const command = signatureReplacement.value ? image ? 'doc.command.set-signature-form-image' : 'doc.command.clear-signature-form'
      : 'doc.command.replace-picture-content-control-image'
    const changed = api.executeContentControlCommand(command, {
      controlId, image, host, expectedRevision: input.modelRevision, inputGeneration: input.generation,
    })
    const latest = api.getInputState()
    if (changed && inputStateActive.value && !documentInputComposing.value && !legacyStoryActive.value && api === liveDocumentApi.value && request.source.id === model.value.id
      && sameDocumentBlockHost(host, editingHost.value) && api.getModelRevision() === input.modelRevision + 1
      && latest?.generation === input.generation && latest.location.kind === DocInputKind.Body && sameDocumentBlockHost(latest.location.host, host)) {
      const current = api.getModel(), nextSelection = documentContentControlSelectionForId(current, controlId, host)
      if (nextSelection) {
        model.value = current; onSelection(nextSelection)
        const selected = captureInputSession()
        if (inputStateActive.value && api === liveDocumentApi.value && request === pictureReplacementRequest.value && model.value === current
          && !documentInputComposing.value && !legacyStoryActive.value && sameDocumentBlockHost(host, editingHost.value)
          && selected?.valid && selected.modelRevision === input.modelRevision + 1 && selected.generation === input.generation + 1
          && selected.location.kind === DocInputKind.Body && sameDocumentBlockHost(selected.location.host, host)
          && JSON.stringify(selected.location.selection) === JSON.stringify(nextSelection)) {
          activeContentControlId.value = controlId
          const pictureBlockId = documentContentControlInHost(current, controlId, host)?.metadata?.pictureBlockId
          canvasRef.value?.scrollToBlock(typeof pictureBlockId === 'string' ? pictureBlockId : nextSelection.focus.blockId)
        }
      }
    }
    pendingPictureFocus = api === liveDocumentApi.value ? captureDocumentContentControlFocusToken(request, captureInputSession()) : undefined
    return true
  } catch (error) {
    modalError.value = error instanceof Error ? error.message : String(error)
    return false
  }
}
function cancelContentSearch(status = '') {
  searchEpoch++; searchAbort?.abort(); searchAbort = undefined
  if (searchSchedule !== undefined) clearTimeout(searchSchedule)
  searchSchedule = undefined; searchBusy.value = false; searchProgress.value = undefined
  searchStatus.value = status
}
function refreshContentSearch() {
  cancelContentSearch()
  searchResult.value = { matches: [], error: '' }
  if (searchDisabled.value || !showFind.value || !searchText.value || searchInputComposing.value
    || searchInSelection.value && !searchScopeSelection.value) return
  const epoch = searchEpoch, source = model.value, api = liveDocumentApi.value
  const owner = api?.getModel(), revision = api?.getModelRevision(), history = api?.getHistoryGeneration(), permission = permissionContext.value
  const query = searchText.value, host = searchHost.value ? { ...searchHost.value } : undefined
  const options = { scope: searchScope.value, host, caseSensitive: searchCaseSensitive.value, wholeWord: searchWholeWord.value,
    locale: officeLocale.value.replaceAll('_', '-'), selection: searchInSelection.value && searchScopeSelection.value ? cloneDocumentSelection(searchScopeSelection.value) : undefined,
    permissionContext: permission }
  const abort = new AbortController(); searchAbort = abort; searchBusy.value = true; searchProgress.value = 0
  const current = () => epoch === searchEpoch && !abort.signal.aborted && !searchDisabled.value && showFind.value
    && source === model.value && api === liveDocumentApi.value && permission === permissionContext.value
    && !searchInputComposing.value && !documentInputComposing.value
    && (!api || api.id === source.id && api.getModel() === owner && api.getModelRevision() === revision && api.getHistoryGeneration() === history)
  searchSchedule = setTimeout(() => {
    searchSchedule = undefined
    if (!current()) { if (epoch === searchEpoch) cancelContentSearch(); return }
    void findDocumentContentMatchesAsync(source, query, { ...options, signal: abort.signal, computeService: documentSearchCompute, revision,
      assertCurrent: () => { if (!current()) throw new DOMException('查找宿主或文档版本已变化。', 'AbortError') },
      onProgress: progress => { if (current()) searchProgress.value = progress.totalTargets ? progress.processedTargets / progress.totalTargets : 1 },
    }).then(matches => { if (current()) searchResult.value = { matches, error: '' } }, error => {
      if (current()) searchResult.value = { matches: [], error: error instanceof Error ? error.message : String(error) }
    }).finally(() => { if (epoch === searchEpoch) { searchAbort = undefined; searchBusy.value = false; searchProgress.value = undefined } })
  }, 100)
}
watch([model, () => liveDocumentApi.value, showFind, searchText, searchCaseSensitive, searchWholeWord, searchScope,
  searchInSelection, searchScopeSelection, () => searchHost.value ? documentBlockHostId(searchHost.value) : '',
  officeLocale, permissionContext, searchInputComposing, searchDisabled,
  () => { void inputStateVersion.value; const api = liveDocumentApi.value; return api && !api.isDisposed ? api.getModelRevision() : undefined },
], refreshContentSearch, { immediate: true, flush: 'sync' })

function currentSearchMatchIndex() {
  return documentSearchMatchIndex(searchMatches.value, selection.value, editingHost.value)
}
function activateSearchSelection(range: DocumentSelection, host?: DocumentAuxiliaryBlockHost, stored = false, focusCanvas = true): boolean {
  if (searchDisabled.value || searchInputComposing.value) return false
  const source = model.value, api = liveDocumentApi.value
  const scoped = host ? (stored ? documentModelForStoredBlockHost : documentModelForBlockHost)(source, host) : source
  if (!resolveDocumentPermission(source.permissionRules ?? [], permissionContext.value, 'view', permissionTargetsForSelection(scoped, range)).allowed) return false
  canvasRef.value?.cancelInput(false)
  if (api) {
    if (api.id !== source.id) return false
    const owner = api.getModel(), revision = api.getModelRevision()
    // The operation returns whether input state changed. An already selected
    // range is still a successful navigation after its actual state is checked.
    api.setInputSelection(range, undefined, host, stored)
    const state = api.getInputState()
    if (api !== liveDocumentApi.value || source !== model.value || api.getModel() !== owner || api.getModelRevision() !== revision
      || !state?.valid || state.location.kind !== DocInputKind.Body || state.location.stored !== (stored ? true : undefined) || !sameDocumentBlockHost(state.location.host, host)
      || JSON.stringify(state.location.selection) !== JSON.stringify(range)) return false
    syncCurrentInput(api)
  } else {
    if (source !== model.value || !inputStateActive.value) return false
    if (host && !editingHost.value && !returnBodySelection.value) returnBodySelection.value = sanitizeDocumentInputSelection(source, selection.value)
    updateBlockHostInspection(source, host, stored, stored)
    editingHost.value = host ? { ...host } : undefined
    if (host?.kind === DocHostKind.Story) {
      const area = host.story.toLowerCase().includes('header') ? 'header' : 'footer'
      const page = findDocumentStoryPage(layout.value, { area, sectionId: host.sectionId, story: host.story, preferredPage: storyLocation.value?.page })
      if (!storyLocation.value) previousStoryTab.value = activeTab.value
      headerFooterRibbonVisible.value = true
      if (stored) storyLocation.value = undefined
      else if (page !== undefined) storyLocation.value = { page, area }
    } else {
      storyLocation.value = undefined; headerFooterRibbonVisible.value = false
      if (activeTab.value === 'header-footer') activeTab.value = previousStoryTab.value
      if (!host) returnBodySelection.value = undefined
    }
    selection.value = cloneDocumentSelection(range); standalonePendingMarks.value = {}
    visibleBlockId.value = range.focus.cellBlockId ?? range.focus.blockId
  }
  outlineNavigationTarget.value = undefined
  activeContentControlId.value = undefined; documentContextMenu.value = undefined
  const state = api?.getInputState(), epoch = inputStateEpoch
  void nextTick(() => {
    if (api !== liveDocumentApi.value || !canViewDocument.value || !inputStateActive.value || searchInputComposing.value || documentInputComposing.value || epoch !== inputStateEpoch
      || !sameDocumentBlockHost(host, editingHost.value) || JSON.stringify(selection.value) !== JSON.stringify(range)) return
    const latest = api?.getInputState()
    if (api && (!state?.valid || !latest?.valid || state.generation !== latest.generation || state.modelRevision !== api.getModelRevision())) return
    canvasRef.value?.scrollToBlock(range.focus.cellBlockId ?? range.focus.blockId)
    if (focusCanvas) canvasRef.value?.focus()
  })
  return true
}
function selectSearchMatch(match: DocumentContentSearchMatch) {
  if (!showFind.value || searchDisabled.value || searchBusy.value || searchInputComposing.value) return
  const current = searchMatches.value.find(current => current.key === match.key && current.matchedText === match.matchedText)
  if (!current) return
  try { fromSearchPanel(() => activateSearchSelection(pointForMatch(current), current.host, false, false)) }
  catch (error) { searchActionError.value = error instanceof Error ? error.message : String(error) }
}
function navigateSearch(direction: -1 | 1) {
  if (searchDisabled.value || searchBusy.value || searchInputComposing.value) return
  const match = adjacentDocumentSearchMatch(model.value, searchMatches.value, selection.value, editingHost.value, direction, blockHostInspection.value?.stored === true)
  if (match) selectSearchMatch(match)
}
function findNext() { navigateSearch(1) }
function findPrevious() { navigateSearch(-1) }
function findLabel(key: string, fallback: string) { return createRibbonTranslator(officeLocale.value, 'doc')(`document.search.${key}`, fallback) }
function replaceCurrent() {
  const match = searchMatches.value[currentSearchMatchIndex()]
  if (!match?.replaceable) return
  fromSearchPanel(() => replaceSearchMatches([match]))
}
function replaceAll() {
  fromSearchPanel(() => replaceSearchMatches(searchMatches.value, true))
}
function replaceSearchMatches(matches: readonly DocumentContentSearchMatch[], focusQuery = false) {
  if (!showFind.value || !matches.some(match => match.replaceable) || searchDisabled.value || searchBusy.value || searchInputComposing.value
    || searchInSelection.value && !searchScopeSelection.value) return
  const source = model.value, api = liveDocumentApi.value
  try {
    searchActionError.value = ''
    if (api) {
      if (api.id !== source.id) return
      const result = api.replaceMatches({ findString: searchText.value, caseSensitive: searchCaseSensitive.value, matchesTheWholeWord: searchWholeWord.value },
        replaceText.value, { scope: searchScope.value, host: searchHost.value, matches,
          selection: searchInSelection.value ? searchScopeSelection.value : undefined })
      if (api !== liveDocumentApi.value || api.id !== model.value.id || !inputStateActive.value) return
      searchFeedback.value = { success: result.success, failure: result.failure }
      if (!result.selectionCurrent) return
      model.value = api.getModel(); syncCurrentInput(api)
      if (result.selection) activateSearchSelection(result.selection, result.host, false, false)
    } else {
      const result = prepareDocumentContentSearchReplacement(source, matches, replaceText.value, permissionContext.value)
      if (source !== model.value || api !== liveDocumentApi.value || !inputStateActive.value) return
      if (result.changed) publish(result.model)
      searchFeedback.value = { success: result.success, failure: result.failure }
      if (result.changed && result.selection) activateSearchSelection(result.selection, result.host, false, false)
    }
    if (focusQuery) scheduleSearchFocus(true)
  } catch (error) {
    searchActionError.value = error instanceof Error ? error.message : String(error)
  }
}
function closeFind() {
  if (searchInputComposing.value) return
  if (!showFind.value) return
  showFind.value = false
  scheduleSearchFocus(false)
}
const clipboardPermissions = computed(() => documentInputComposing.value || legacyStoryActive.value || imageOverlayActive.value
  ? { copy: false, cut: false }
  : activeListSelection.value && activeListSelection.value.ranges.length > 1 ? {
    copy: activeListSelection.value.ranges.every(range => {
      const targets = permissionTargetsForSelection(editingModel.value, range)
      return (['view', 'copy'] as const).every(action => resolveDocumentPermission(editingModel.value.permissionRules ?? [], permissionContext.value, action, targets).allowed)
    }), cut: !(editingHost.value?.kind === DocHostKind.Story && storyLinkedToPrevious.value) && activeListSelection.value.ranges.every(range => {
      const targets = permissionTargetsForSelection(editingModel.value, range)
      return (['view', 'copy', 'edit'] as const).every(action => resolveDocumentPermission(editingModel.value.permissionRules ?? [], permissionContext.value, action, targets).allowed)
    }),
  } : selectedDrawingRefs.value.length ? documentDrawingClipboardPermissions(editingModel.value, selectedDrawingRefs.value, permissionContext.value,
    !(editingHost.value?.kind === DocHostKind.Story && storyLinkedToPrevious.value))
  : selectedShapeId.value ? documentShapeClipboardPermissions(editingModel.value,selectedShapeId.value,permissionContext.value)
  : documentClipboardPermissions(editingModel.value, selection.value, permissionContext.value, selectedImageIds.value,
    !(editingHost.value?.kind === DocHostKind.Story && storyLinkedToPrevious.value)))
const canCutSelection = computed(() => nativeDocumentProtectionAllows(model.value, 'edit') && clipboardPermissions.value.cut)
const canPasteSelection = computed(() => !documentInputComposing.value && !imageOverlayActive.value && canEditContextSelection.value
  && resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value,
    'view', permissionTargetsForSelection(editingModel.value, selection.value)).allowed)
const canStartPaste = computed(() => inputStateActive.value && nativeDocumentProtectionAllows(model.value, 'edit') && !shapeEditor.textOpen.value && (legacyStoryActive.value
  ? !documentInputComposing.value && !imageOverlayActive.value && canEditStory.value && !storyLinkedToPrevious.value : canPasteSelection.value))
const clipboardRibbonState = computed(() => {
  const clipboard = typeof navigator === 'undefined' ? undefined : navigator.clipboard
  const writable = !!clipboard?.write || !!clipboard?.writeText
  return { copy: writable && clipboardPermissions.value.copy, cut: writable && canCutSelection.value, paste: canStartPaste.value }
})

function captureClipboardTarget() {
  clipboardMediaAbort?.abort()
  recentPasteChange.value?.controller.abort()
  const listSelection = activeListSelection.value
  const request = ++clipboardRequest, scope = storyActionVersion.value, epoch = inputStateEpoch
  const api = liveDocumentApi.value, source = api?.getModel(), historyGeneration = api?.getHistoryGeneration()
  const permission = permissionContext.value, images = selectedImageIds.value,shapeId=selectedShapeId.value, drawings = selectedDrawingRefs.value
  return (clearedImages = false) => inputStateActive.value && !documentInputComposing.value && !imageOverlayActive.value
    && listSelection === activeListSelection.value && clipboardRequest === request && storyActionVersion.value === scope && inputStateEpoch === epoch
    && api === liveDocumentApi.value && permissionContext.value === permission && (clearedImages ? !selectedImageIds.value.length : selectedImageIds.value === images)
    && selectedShapeId.value===shapeId
    && selectedDrawingRefs.value === drawings
    && (!api || api.getModel() === source && api.getHistoryGeneration() === historyGeneration)
}

async function copySelection(cut = false, transfer?: DataTransfer) {
  if (!inputStateActive.value || legacyStoryActive.value || documentInputComposing.value || imageOverlayActive.value) return
  if (!(cut ? canCutSelection.value : clipboardPermissions.value.copy)) {
    notify(cut ? '此选区不允许剪切。' : '此选区不允许复制。')
    return
  }
  try {
    if (liveDocumentApi.value) liveDocumentApi.value.assertCanCopyContent()
    else if (model.value.id) props.studio?.assertCanCopyContent(model.value.id)
    const images = selectedImageIds.value
    const shapeId=selectedShapeId.value
    const drawings = selectedDrawingRefs.value
    if (cut) for (const imageId of images) assertDocumentImageEditable(editingModel.value, imageId, true)
    const current = captureClipboardTarget()
    const studio = props.studio
    const rawData = activeListSelection.value && activeListSelection.value.ranges.length > 1
      ? documentListClipboardData(editingModel.value, activeListSelection.value.ranges, permissionContext.value)
      : drawings.length ? documentDrawingClipboardData(editingModel.value, drawings)
      : shapeId?documentShapeClipboardData(editingModel.value,shapeId):documentSelectionClipboardData(editingModel.value, selection.value, images)
    const captured = studio ? captureDocumentClipboardEmbeds(studio, editingModel.value, rawData) : undefined
    const data = captured?.data ?? rawData
    const assertCurrent = () => {
      if (!current() || props.studio !== studio || !(cut ? canCutSelection.value : clipboardPermissions.value.copy)) throw new Error('复制期间文档、选区或权限已更改。')
      captured?.assertCurrent()
      if (liveDocumentApi.value) liveDocumentApi.value.assertCanCopyContent()
      else if (model.value.id) studio?.assertCanCopyContent(model.value.id)
    }
    assertCurrent()
    const needsPreparation = documentClipboardOleNeedsPreparation(data)
    if (transfer && !needsPreparation) {
      transfer.setData('text/plain', data.text)
      if (data.html) transfer.setData('text/html', data.html)
    }
    let rich: boolean
    if (needsPreparation) {
      const controller = new AbortController(); clipboardMediaAbort = controller
      const io = studio ? officeOleClipboardIo(studio, model.value.id!, assertCurrent) : undefined
      const pending = prepareDocumentClipboardOle(data, io, controller.signal, assertCurrent)
      try {
        rich = await writeDocumentClipboardPending(navigator.clipboard, pending, { signal: controller.signal,
          current: () => { assertCurrent(); return true } })
      } finally { if (clipboardMediaAbort === controller) clipboardMediaAbort = undefined }
    } else rich = !!transfer || await writeDocumentClipboard(navigator.clipboard, data).catch(() => {
        if (current()) scheduleInputFocus(() => canvasRef.value?.focus())
        throw new Error(cut ? '无法访问剪贴板，请使用 Ctrl+X 剪切。' : '无法访问剪贴板，请使用 Ctrl+C 复制。')
      })
    if (!current()) { if (cut && inputStateActive.value) notify('文档或选区已变化，请重新剪切。'); return }
    assertCurrent()
    if (cut && rich) {
      if (drawings.length) {
        if (execute({ id: 'doc.command.remove-drawings', selection: cloneModel(drawings) }, !transfer)) selectedDrawingRefs.value = []
        return
      }
      if(shapeId){execute({id:'doc.command.remove-shapes',shapeIds:[shapeId]},!transfer);return}
      const imageId = images[0]
      execute(images.length > 1
        ? { id: 'doc.command.batch-images', commands: images.map(id => ({ id: 'doc.command.remove-image', imageId: id })) }
        : imageId ? { id: 'doc.command.remove-image', imageId } : { id: 'doc.command.insert-text', text: '' }, !transfer)
      return
    }
    if (!rich) notify(cut ? '请使用 Ctrl+X 保留格式并剪切。' : '请使用 Ctrl+C 复制格式。')
    if (!transfer) scheduleInputFocus(() => canvasRef.value?.focus())
  } catch (error) {
    if (inputStateActive.value) notify(error instanceof Error ? error.message : String(error))
  }
}

interface RecentDocumentPaste {
  api: FDocument
  receipt: string
  revision: number
  permission: typeof permissionContext.value
  host?: DocumentAuxiliaryBlockHost
  selection: DocumentSelection
  mode: DocumentPasteMode
  data: DocumentClipboardData
  build(mode: DocumentPasteMode, data: DocumentClipboardData): DocumentClipboardCommand | undefined
}
const recentPaste = shallowRef<RecentDocumentPaste>()
const recentPasteChange = shallowRef<{ paste: RecentDocumentPaste; controller: AbortController }>()
const visiblePasteOptions = computed(() => {
  const paste = recentPaste.value
  return paste && inputStateActive.value && canPasteSelection.value && !legacyStoryActive.value && !paste.api.isDisposed && paste.api === liveDocumentApi.value
    && paste.api.id === model.value.id && paste.revision === paste.api.getModelRevision() && paste.permission === permissionContext.value
    && sameDocumentInputLocation({ kind: 'body', selection: paste.selection, host: paste.host },
      { kind: 'body', selection: selection.value, host: editingHost.value }) ? paste : undefined
})
const pasteOptionsBusy = computed(() => !!recentPasteChange.value && recentPasteChange.value.paste === visiblePasteOptions.value)
watch(visiblePasteOptions, current => { if (!current) dismissRecentPaste() })

function focusAfterPaste(origin = workbenchRef.value?.ownerDocument.activeElement) {
  const scope = storyActionVersion.value, permission = permissionContext.value, ownerDocument = workbenchRef.value?.ownerDocument
  scheduleInputFocus(() => {
    const active = ownerDocument?.activeElement
    if (scope === storyActionVersion.value && permission === permissionContext.value && canPasteSelection.value
      && (!active || active === origin || active === ownerDocument?.body)) canvasRef.value?.focus()
  })
}

function dismissRecentPaste(restoreFocus = false) {
  const paste = recentPaste.value
  if (!paste) return
  const shouldFocus = restoreFocus && visiblePasteOptions.value === paste
  if (recentPasteChange.value?.paste === paste) recentPasteChange.value.controller.abort()
  recentPaste.value = undefined
  if (shouldFocus) focusAfterPaste()
}

async function changeRecentPasteMode(mode: DocumentPasteMode): Promise<void> {
  const paste = visiblePasteOptions.value
  if (!paste || pasteOptionsBusy.value) return
  if (paste.mode === mode) { focusAfterPaste(); return }
  const focusOrigin = workbenchRef.value?.ownerDocument.activeElement, targetCurrent = captureClipboardTarget()
  const controller = new AbortController()
  const task = { paste, controller }
  recentPasteChange.value = task
  const current = () => !controller.signal.aborted && targetCurrent() && visiblePasteOptions.value === paste
  try {
    const data = mode !== 'text' && paste.data.files?.length
      ? await prepareDocumentClipboardMedia(paste.data, controller.signal, current)
      : paste.data
    if (!current()) return
    const command = paste.build(mode, data)
    if (!command) { focusAfterPaste(focusOrigin); return }
    const result = paste.api.changePasteMode(paste.receipt, command)
    if (recentPaste.value !== paste) return
    if (result.selectionCurrent === false || liveDocumentApi.value !== paste.api || !inputStateActive.value) {
      dismissRecentPaste(); syncCurrentInput(paste.api); return
    }
    if (result.changed) {
      const next = paste.api.getModel()
      model.value = next
      documentTitle.value = next.name
      selection.value = cloneDocumentSelection(result.selection)
      emit('update:modelValue', next)
      emit('document-change', next)
    }
    if (recentPaste.value === paste) {
      recentPaste.value = { ...paste, data, revision: result.modelRevision ?? paste.revision, mode, selection: cloneDocumentSelection(selection.value) }
      focusAfterPaste(focusOrigin)
    }
  } catch (error) {
    // Dismiss the failed choice, not a replacement receipt published by a command observer.
    if (recentPaste.value === paste && !controller.signal.aborted) {
      dismissRecentPaste()
      focusAfterPaste(focusOrigin)
      notify(error instanceof Error ? error.message : String(error))
    }
  } finally {
    if (recentPasteChange.value === task) recentPasteChange.value = undefined
  }
}

function applyClipboardPaste(data: DocumentClipboardData, mode: DocumentPasteMode) {
  if (!canStartPaste.value) return
  dismissRecentPaste()
  try {
    if (legacyStoryActive.value) {
      const source = model.value, api = liveDocumentApi.value
      activateStoryBlockEditing()
      if (!inputStateActive.value || source !== model.value || api !== liveDocumentApi.value || legacyStoryActive.value || !canPasteSelection.value) return
    }
    const target = cloneDocumentSelection(selection.value), destination = editingModel.value, code = !!activeCodeBlockData.value
    const paragraph = target.tableSelection || code ? undefined : blockAtPoint(destination, target.focus)
    const destinationStyle = paragraph && { paragraphStyle: { ...paragraph.style },
      textStyle: { ...marksAtPoint(destination, target.focus), ...pendingMarks.value } }
    const listTarget = activeListSelection.value
    const build = (choice: DocumentPasteMode, payload: DocumentClipboardData) => {
      const command = target.tableSelection ? documentTablePasteCommand(destination, target, payload, choice === 'text', choice === 'destination' ? 'destination' : 'source')
        : code ? documentPasteCommand(payload, true)
        : choice === 'source' || destinationStyle ? documentPasteSpecialCommand(payload, choice, destinationStyle) : undefined
      if (!isDocumentClipboardCommand(command)) return undefined
      return listTarget && listTarget.ranges.length > 1
        ? { ...command, listSelection: { markerBlockId: listTarget.markerBlockId, mode: listTarget.mode } } : command
    }
    const command = build(mode, data)
    if (!command) { scheduleInputFocus(() => canvasRef.value?.focus()); return }
    if (selectedImageIds.value.length) {
      const current = captureClipboardTarget()
      canvasRef.value?.clearImageSelection()
      if (!current(true)) return
    }
    const feedback: { selectionCurrent: boolean; modelRevision?: number; pasteReceipt?: string } = { selectionCurrent: true }
    const api = liveDocumentApi.value
    if (execute(command, true, feedback, undefined, !code) && api === liveDocumentApi.value && api && feedback.pasteReceipt
      && feedback.selectionCurrent && feedback.modelRevision !== undefined) {
      recentPaste.value = { api, receipt: feedback.pasteReceipt, revision: feedback.modelRevision, permission: permissionContext.value, mode, data, build,
        selection: cloneDocumentSelection(selection.value), host: editingHost.value ? { ...editingHost.value } : undefined }
    }
  } catch (error) {
    notify(error instanceof Error ? error.message : String(error))
    scheduleInputFocus(() => canvasRef.value?.focus())
  }
}

async function pasteSelection(mode: DocumentPasteMode = 'source') {
  if (!canStartPaste.value) return
  try {
    const current = captureClipboardTarget()
    let data: DocumentClipboardData
    try {
      data = await readDocumentClipboard(navigator.clipboard)
    } catch {
      // The menu is permission-gated, not Clipboard API-gated: native paste may still work.
      if (!current() || !canStartPaste.value) return
      const nav = workbenchRef.value?.ownerDocument.defaultView?.navigator
      const mobile = /Android|iPhone|iPad|iPod/i.test(nav?.userAgent ?? '') || (nav?.platform === 'MacIntel' && nav.maxTouchPoints > 1)
      const shortcut = /Mac/i.test(nav?.platform ?? '') ? '⌘+V' : 'Ctrl+V'
      notify(mobile ? t('doc.paste.use-system', '请使用设备的粘贴操作，再通过“粘贴选项”切换格式。')
        : t('doc.paste.use-keyboard', '无法读取剪贴板。请按 {0} 粘贴，再通过“粘贴选项”切换格式。').replace('{0}', shortcut))
      scheduleInputFocus(() => { if (current() && canStartPaste.value) canvasRef.value?.focus() })
      return
    }
    if (!current()) { if (inputStateActive.value) notify('文档或选区已变化，请重新粘贴。'); return }
    await publishClipboardData(data, mode, current)
  } catch (error) { if (inputStateActive.value) notify(error instanceof Error ? error.message : String(error)) }
}
function onNativeClipboardCopy(transfer: DataTransfer, cut: boolean) { void copySelection(cut, transfer) }
function pasteFromCanvas(data: DocumentClipboardData, mode: DocumentPasteMode) {
  if (!canStartPaste.value) return
  void publishClipboardData(data, mode, captureClipboardTarget())
}
async function publishClipboardData(data: DocumentClipboardData, mode: DocumentPasteMode, current: () => boolean): Promise<void> {
  if (!data.files?.length || activeCodeBlockData.value || mode === 'text') {
    if (current()) applyClipboardPaste(data, mode)
    return
  }
  dismissRecentPaste()
  const controller = new AbortController()
  clipboardMediaAbort = controller
  try {
    const prepared = await prepareDocumentClipboardMedia(data, controller.signal, current)
    if (!controller.signal.aborted && current()) applyClipboardPaste(prepared, mode)
  } catch (error) {
    if (!controller.signal.aborted && current()) notify(error instanceof Error ? error.message : String(error))
  } finally {
    if (clipboardMediaAbort === controller) clipboardMediaAbort = undefined
  }
}
function savePermissionRules(rules: DocumentPermissionRule[]) {
  if (!permissionPanelOpen.value || permissionPanelDisabled.value || !canManagePermissionRules.value) return
  execute({ id: 'doc.command.set-document-permission-rules', rules })
}
function setZoom(value: number): boolean {
  if (zoomDisabled.value) return false
  const percent = clampDocumentZoom(value), ratio = percent / 100
  const api = liveDocumentApi.value, unitId = model.value.id
  if (api) {
    if (api.id !== unitId) return false
    try {
      if (!api.setZoomRatio(ratio) || api !== liveDocumentApi.value || unitId !== model.value.id) return false
      zoom.value = Math.round(api.getZoomRatio() * 100)
      return true
    } catch (error) { emit('notify', error instanceof Error ? error.message : '文档缩放未应用。'); return false }
  }
  zoom.value = percent
  if (documentEffectiveZoomRatio(model.value) !== ratio) {
    model.value = { ...model.value, metadata: { ...model.value.metadata, documentZoomRatio: ratio } }
    // Standalone hosts may persist view settings without creating content history.
    emit('document-view-change', model.value)
  }
  return true
}
function onCanvasWheelZoom(event: WheelEvent) {
  const next = nextDocumentWheelZoom(zoom.value, event)
  if (next !== zoom.value) setZoom(next)
}
function printDocument() {
  if (!printEditor.canOpen()) return
  if (liveDocumentApi.value) liveDocumentApi.value.print()
  else printEditor.open()
}
function canDocumentPermission(action: 'edit' | 'copy' | 'comment' | 'print' | 'export', targets: Array<{ scope: 'section' | 'paragraph' | 'entity'; id: string }> = []): boolean {
  const decision = resolveDocumentPermission(model.value.permissionRules ?? [], {
    ...permissionContext.value,
  }, action, targets)
  if (!decision.allowed) notify(`当前用户没有${({ edit: '编辑', copy: '复制', comment: '评论', print: '打印', export: '导出' })[action]}权限。`)
  return decision.allowed
}
function syncFullscreen() { isFullscreen.value = workbenchRef.value?.ownerDocument.fullscreenElement === workbenchRef.value }
function workbenchUiRequestCurrent(api: FDocument | undefined, request: DocumentWorkbenchUiRequest): boolean {
  try { request.assertCurrent() } catch { return false }
  return api === liveDocumentApi.value && inputStateActive.value && !documentInputComposing.value
    && request.unitId === (model.value.id ?? '') && request.source === model.value && request.userId === permissionContext.value.userId
    && canViewDocument.value && !documentCommandLocked(request.commandId)
}
function acceptWorkbenchUiRequest(api: FDocument | undefined, request: DocumentWorkbenchUiRequest): boolean {
  request.assertCurrent()
  if (!workbenchUiRequestCurrent(api, request)) return false
  switch (request.commandId) {
    case DOCUMENT_WORKBENCH_UI_COMMANDS.insertHeaderFooterField: {
      const location = storyLocation.value, story = storyKey.value, sectionId = headerFooterSectionId.value
      if (!location || !story || !request.headerFooterField || !canEditStory.value || storyLinkedToPrevious.value
        || documentCommandLocked('doc.command.insert-page-field') || !layout.value.pages[location.page]) return false
      const host = { kind: 'story' as const, story, sectionId }
      const range = currentStorySelection.value, native = canvasRef.value?.storyRange()
      if (legacyStoryActive.value && native && (native.start !== range.start || native.end !== range.end)) return false
      const selected = legacyStoryActive.value ? documentBlockHostSelectionFromLegacyRange(model.value, sectionId, story, range.start, range.end)
        : sameDocumentBlockHost(host, editingHost.value) ? selection.value : undefined
      if (!selected) return false
      const plan = resolveHeaderFooterFieldPlan(model.value, host, location.page, selected, request.headerFooterField)
      if (!plan || !workbenchUiRequestCurrent(api, request)) return false
      const target = plan.selection === selected ? undefined : plan.selection
      const legacy = target && legacyStoryActive.value ? headerFooterFieldLegacyRange(model.value, host, target) : undefined
      if (target && legacyStoryActive.value && !legacy) return false
      const feedback = { accepted: false }
      handleStoryAction(JSON.stringify({ ...plan.action, requestScope: storyActionVersion.value }), feedback, target, legacy)
      return feedback.accepted
    }
    case DOCUMENT_WORKBENCH_UI_COMMANDS.selectList:
      return replaceListSelection(api, request)
    case DOCUMENT_WORKBENCH_UI_COMMANDS.outline:
      if (outlineToggleDisabled.value) return false
      showOutline.value = request.value ?? !showOutline.value
      return true
    case DOCUMENT_WORKBENCH_UI_COMMANDS.focus: {
      if (focusToggleDisabled.value) return false
      const value = request.value ?? !isFocusMode.value
      isFocusMode.value = value
      scheduleInputFocus(() => {
        if (isFocusMode.value === value && workbenchUiRequestCurrent(api, request)) canvasRef.value?.focus()
      })
      return true
    }
    case DOCUMENT_WORKBENCH_UI_COMMANDS.fontAssets:
      if (request.value !== false && fontAssetsDisabled.value) return false
      if (request.value !== false) fontsPanelOwner = { api, unitId: request.unitId, userId: request.userId, workbench: workbenchRef.value }
      fontsPanelOpen.value = request.value ?? true
      return true
    case DOCUMENT_WORKBENCH_UI_COMMANDS.paragraphSettings:
      setParagraphSettingsPanelOpen(request.value ?? true)
      return paragraphSettingsPanelOpen.value === (request.value ?? true)
    case DOCUMENT_WORKBENCH_UI_COMMANDS.sectionSettings:
      if (request.value === false) { closeSectionSettings(); return true }
      if (!sectionSettingsEditable.value) return false
      paragraphSettingsPanelOpen.value = false; commentsPanelOpen.value = false; sectionSettingsPanelOpen.value = true
      return true
    case DOCUMENT_WORKBENCH_UI_COMMANDS.pageSettings:
    case DOCUMENT_WORKBENCH_UI_COMMANDS.legacyPageSettings:
      if (documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.pageSettings) || documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.legacyPageSettings)) return false
      setPageSettingsOpen(request.value ?? true)
      return pageSettingsOpen.value === (request.value ?? true)
    case DOCUMENT_WORKBENCH_UI_COMMANDS.mailMerge:
      if (mailMergePanelComposing.value) return false
      if (request.value === false) { mailMerge.close(); return !mailMergeOpen.value }
      return mailMerge.open()
    case DOCUMENT_WORKBENCH_UI_COMMANDS.review:
      if (request.value === false) return closeReviewPanel()
      return reviewRibbonOperation(request)
    default: return false
  }
}
async function acceptWorkbenchFullscreenRequest(api: FDocument | undefined, request: DocumentWorkbenchUiRequest): Promise<boolean> {
  request.assertCurrent()
  if (!workbenchUiRequestCurrent(api, request) || fullscreenToggleDisabled.value) return false
  const workbench = workbenchRef.value
  if (!workbench) return false
  const hostDocument = workbench.ownerDocument, requestId = ++fullscreenRequest, entering = !hostDocument.fullscreenElement
  try {
    if (entering) await workbench.requestFullscreen()
    else await hostDocument.exitFullscreen()
    if (requestId !== fullscreenRequest || workbench !== workbenchRef.value || !workbenchUiRequestCurrent(api, request)) {
      if (entering && requestId === fullscreenRequest && hostDocument.fullscreenElement === workbench) await hostDocument.exitFullscreen()
      return false
    }
    syncFullscreen()
    return true
  } catch (error) {
    if (requestId === fullscreenRequest && workbenchUiRequestCurrent(api, request)) notify(error instanceof Error ? error.message : '无法切换全屏')
    return false
  }
}
function requestWorkbenchUiCommand(id: DocumentWorkbenchUiCommandId, params?: unknown): void {
  const api = liveDocumentApi.value, source = model.value, userId = permissionContext.value.userId
  const report = (error: unknown) => {
    if (api === liveDocumentApi.value && source === model.value && userId === permissionContext.value.userId) notify(error instanceof Error ? error.message : String(error))
  }
  try {
    const guard = workbookCommandGuard(params)
    guard?.()
    const input = documentWorkbenchUiInput(params, id), signature = workbookCommandParamsSignature(params), assertParams = () => {
      guard?.(); documentWorkbenchUiInput(params, id)
      if (workbookCommandParamsSignature(params) !== signature) throw new RangeError('文档工作台命令参数已改变。')
    }
    if (api) {
      const state = api.getInputState(), request = bindWorkbookCommandGuard({ ...input, expectedRevision: input.expectedRevision ?? api.getModelRevision(),
        expectedHistoryGeneration: input.expectedHistoryGeneration ?? api.getHistoryGeneration(), expectedUserId: input.expectedUserId ?? userId,
        ...(state?.valid ? { inputGeneration: input.inputGeneration ?? state.generation } : {}) }, assertParams)
      if (id === DOCUMENT_WORKBENCH_UI_COMMANDS.fullscreen) void api.executeWorkbenchUiCommandAsync(id, request).catch(report)
      else api.executeWorkbenchUiCommand(id, request)
      return
    }
    if (input.unitId !== undefined && input.unitId !== source.id
      || input.expectedRevision !== undefined || input.expectedHistoryGeneration !== undefined || input.inputGeneration !== undefined
      || input.expectedUserId !== undefined && input.expectedUserId !== userId) return
    if (id === DOCUMENT_WORKBENCH_UI_COMMANDS.fullscreen && input.value !== undefined) return
    const epoch = inputStateEpoch, host = editingHost.value && cloneModel(editingHost.value), selected = cloneDocumentSelection(selection.value)
    const request: DocumentWorkbenchUiRequest = { commandId: id, unitId: source.id ?? '', source, userId, value: input.value, action: input.action,
        ...(id === DOCUMENT_WORKBENCH_UI_COMMANDS.insertHeaderFooterField ? { headerFooterField: input as DocumentHeaderFooterFieldInput } : {}), markerBlockId: input.markerBlockId, mode: input.mode, revision: 0, historyGeneration: 0,
      assertCurrent() {
        assertParams()
        if (liveDocumentApi.value || source !== model.value || userId !== permissionContext.value.userId || epoch !== inputStateEpoch
          || !inputStateActive.value || !sameDocumentInputLocation({ kind: 'body', host, selection: selected },
            { kind: 'body', host: editingHost.value, selection: selection.value })) throw new RangeError('独立文档工作台的宿主或输入位置已改变。')
      } }
    if (id === DOCUMENT_WORKBENCH_UI_COMMANDS.fullscreen) void acceptWorkbenchFullscreenRequest(undefined, request).catch(report)
    else acceptWorkbenchUiRequest(undefined, request)
  } catch (error) { report(error) }
}
function acceptChartUiRequest(api: FDocument | undefined, request: DocumentChartUiRequest): boolean {
  request.assertCurrent()
  if (api !== liveDocumentApi.value || !inputStateActive.value || documentInputComposing.value
    || request.source !== model.value || request.unitId !== (model.value.id ?? '') || request.userId !== permissionContext.value.userId
    || !canViewDocument.value || !sameDocumentBlockHost(request.host, editingHost.value)
    || documentCommandLocked(request.commandId)
    || documentChartUiCommandAliases(request.commandId, request.kind).some(documentCommandLocked)) return false
  const guard = chartDrawingUiGuard
  if (guard && (guard.api !== api || guard.source !== request.source || guard.refs !== selectedDrawingRefs.value
    || guard.refs.length !== 1 || guard.refs[0]?.kind !== 'chart' || guard.refs[0]?.id !== request.chart?.id)) return false
  if (request.kind === 'edit' && !request.chart) return false
  if (request.kind === 'insert' && request.commandId !== DOCUMENT_CHART_UI_COMMANDS.legacyEditor
    && (request.host || !request.insertAfterBlockId && ((request.selection ?? selection.value).focus.row !== undefined
      || (request.selection ?? selection.value).focus.cellBlockId))) return false
  const options = request.kind === 'insert'
    ? { type: documentChartTypeFromPublicValue(request.input.defaultChartType ?? request.input.value ?? 4),
      ...(request.input.defaultTableText !== undefined ? { tableText: request.input.defaultTableText } : {}),
      ...(request.selection ? { selection: request.selection } : {}),
      ...(request.insertAfterBlockId ? { insertAfterBlockId: request.insertAfterBlockId } : {}) }
    : { ...(request.input.route ? { route: request.input.route } : {}) }
  request.assertCurrent()
  return chartEditor.show(request.chart?.id, { ...options, assertCurrent: request.assertCurrent })
}
function documentChartDialogContainer(): HTMLElement { return workbenchRef.value ?? document.body }
function requestChartUiCommand(id: DocumentChartUiCommandId, params?: unknown): boolean {
  const api = liveDocumentApi.value, source = model.value, userId = permissionContext.value.userId
  try {
    const guard = workbookCommandGuard(params)
    guard?.()
    const input = documentChartUiInput(params), kind = documentChartUiCommandKind(id, input), signature = workbookCommandParamsSignature(params),
      assertParams = () => {
        guard?.(); documentChartUiInput(params)
        if (workbookCommandParamsSignature(params) !== signature) throw new RangeError('图表界面命令参数已改变。')
      }
    if (api) {
      const state = captureInputSession(source)
      return api.executeChartUiCommand(id, bindWorkbookCommandGuard({ ...input, expectedRevision: input.expectedRevision ?? api.getModelRevision(),
        expectedHistoryGeneration: input.expectedHistoryGeneration ?? api.getHistoryGeneration(), expectedUserId: input.expectedUserId ?? userId,
        ...(state?.valid ? { inputGeneration: input.inputGeneration ?? state.generation } : {}) }, assertParams))
    }
    if (input.unitId !== undefined && input.unitId !== source.id
      || input.expectedRevision !== undefined || input.expectedHistoryGeneration !== undefined || input.inputGeneration !== undefined
      || input.expectedUserId !== undefined && input.expectedUserId !== userId) return false
    const legacy = id === DOCUMENT_CHART_UI_COMMANDS.legacyEditor,
      index = kind === 'insert' && !input.insertRange && !legacy ? documentPublicBodyIndex(source) : undefined,
      insertRange = index && documentChartUiRangeAtSelection(source, selection.value, index)
    if (index && (editingHost.value || !insertRange)) return false
    const target = resolveDocumentChartUiTarget(source, kind, insertRange ? { ...input, insertRange } : input, undefined, legacy, index)
    if (!target) return false
    if (kind === 'insert' && !input.insertRange && legacy) {
      target.host = editingHost.value && cloneModel(editingHost.value)
      target.selection = cloneDocumentSelection(selection.value)
    }
    const epoch = inputStateEpoch, host = editingHost.value && cloneModel(editingHost.value), selected = cloneDocumentSelection(selection.value),
      root = workbenchRef.value
    const request: DocumentChartUiRequest = { ...target, commandId: id, input, unitId: source.id ?? '', source, userId, revision: 0, historyGeneration: 0,
      assertCurrent() {
        assertParams()
        if (liveDocumentApi.value || source !== model.value || userId !== permissionContext.value.userId || epoch !== inputStateEpoch
          || root !== workbenchRef.value || !inputStateActive.value
          || !sameDocumentInputLocation({ kind: 'body', host, selection: selected }, { kind: 'body', host: editingHost.value, selection: selection.value })) {
          throw new RangeError('独立图表工作台的宿主或输入位置已改变。')
        }
      } }
    return acceptChartUiRequest(undefined, request)
  } catch (error) {
    if (api === liveDocumentApi.value && source === model.value && userId === permissionContext.value.userId) notify(error instanceof Error ? error.message : String(error))
    return false
  }
}
function notify(message: string) { notice.value = message; emit('notify', message) }
const canEditStory = computed(() => (!storyLocation.value || !!storyPage.value) && resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'edit', [
  { scope: 'section', id: headerFooterSectionId.value },
  ...(storyKey.value ? [{ scope: 'entity' as const, id: `${headerFooterSectionId.value}:${storyKey.value}` }] : []),
  ...(storyLocation.value ? [{ scope: 'entity' as const, id: `${headerFooterSectionId.value}:${storyLocation.value.area}` }] : []),
]).allowed)
const canEditHeaderFooterSection = computed(() => resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'edit', [{ scope: 'section', id: headerFooterSectionId.value }]).allowed)
const editableHeaderFooterStories = computed(() => DOCUMENT_STORY_KEYS.filter(story => resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'edit', [
  { scope: 'section', id: headerFooterSectionId.value }, { scope: 'entity', id: `${headerFooterSectionId.value}:${story}` },
  { scope: 'entity', id: `${headerFooterSectionId.value}:${story.toLowerCase().includes('header') ? 'header' : 'footer'}` },
]).allowed))
const headerFooterNavigationAvailable = computed(() => {
  void storyActionVersion.value; void inputStateVersion.value
  return inputStateActive.value && !documentInputComposing.value && !imageOverlayActive.value
    && !modalOpen.value && !pageSettingsOpen.value && !tableInsertOpen.value && !tableProperties.value?.open
    && !headerFooterPanelOpen.value && !latexPanelOpen.value && !codeBlockPanelOpen.value && !structureDialog.value?.open
})
const headerFooterDefaultLocation = computed<StoryLocation | undefined>(() => {
  const preferred = storyLocation.value?.page ?? lineForPoint(editingLayout.value, selection.value.focus)?.page ?? activePageIndex.value
  const preferredPage = preferred >= 0 && preferred < layout.value.pages.length ? preferred : 0
  const page = findDocumentStoryPage(layout.value, { area: 'header', preferredPage })
  return page === undefined ? undefined : { page, area: 'header' }
})
function canViewHeaderFooterStory(location: StoryLocation): boolean {
  const page = layout.value.pageHeaderFooters[location.page], key = location.area === 'header' ? page?.headerStory : page?.footerStory
  return pageMode.value === 'traditional' && !!page && !page.isParityBlank && !!key && documentSectionIds(model.value).includes(page.sectionId)
    && documentHeaderFooterStoryViewState(model.value, page.sectionId, key, permissionContext.value).available
}
function validTabAfterHeaderFooter() {
  const tabs = ribbonTabs.value.filter(tab => tab.id !== 'header-footer')
  activeTab.value = tabs.some(tab => tab.id === previousStoryTab.value) ? previousStoryTab.value : tabs[0]?.id ?? 'home'
}
/** Owner replacement clears only this view; it cannot write the new owner's input session. */
function releaseHeaderFooterEditorView() {
  inputStateEpoch++; storyActionVersion.value++
  headerFooterRibbonVisible.value = false
  if (!storyLocation.value && editingHost.value?.kind !== DocHostKind.Story) return
  const restore = returnBodySelection.value
  canvasRef.value?.cancelInput(false)
  storyLocation.value = undefined; editingHost.value = undefined; blockHostInspection.value = undefined; inspectionLayoutSource.value = undefined
  returnBodySelection.value = undefined
  selection.value = sanitizeDocumentInputSelection(model.value, restore ?? selection.value)
  tableProperties.value = undefined; documentContextMenu.value = undefined
  if (activeTab.value === 'header-footer') validTabAfterHeaderFooter()
}
function runHeaderFooterRequest(request: DocumentHeaderFooterRequest): boolean {
  if (!headerFooterNavigationAvailable.value || pageMode.value !== 'traditional') return false
  if (request.action === 'open') {
    const current = headerFooterDefaultLocation.value
    if (!current) return false
    return openStory({ page: current.page, area: request.editArea === 'FOOTER' ? 'footer' : 'header' })
  }
  const location = storyLocation.value
  if (!location || !canViewHeaderFooterStory(location)) return false
  if (request.action === 'close') {
    const restored = sanitizeDocumentInputSelection(model.value, returnBodySelection.value ?? selection.value)
    if (!resolveDocumentPermission(model.value.permissionRules ?? [], permissionContext.value, 'view', permissionTargetsForSelection(model.value, restored)).allowed) return false
    return closeStory()
  }
  headerFooterRibbonVisible.value = request.visible
  storyActionVersion.value++
  if (request.visible) activeTab.value = 'header-footer'
  else if (activeTab.value === 'header-footer') validTabAfterHeaderFooter()
  return true
}
function acceptHeaderFooterEditorTarget(api: FDocument, target: DocumentHeaderFooterEditorTarget): boolean {
  if (api !== liveDocumentApi.value || api.id !== model.value.id || target.unitId !== api.id
    || !headerFooterEditorOwner.value?.isCurrent() || target.source !== api.getModel()
    || target.revision !== api.getModelRevision() || target.historyGeneration !== api.getHistoryGeneration()) return false
  const input = api.getInputState()
  if (input?.valid && input.modelRevision !== target.revision
    || target.inputGeneration !== undefined && (!input?.valid || input.generation !== target.inputGeneration)) return false
  applyingHeaderFooterOperation = true
  try { return runHeaderFooterRequest(target) } finally { applyingHeaderFooterOperation = false }
}
function requestHeaderFooterOperation(commandId: string, params?: unknown): boolean {
  try {
    if (liveDocumentApi.value) return headerFooterEditorOwner.value?.execute(commandId, params) ?? false
    const request = resolveDocumentHeaderFooterRequest(commandId, params)
    if (request.unitId !== undefined && request.unitId !== model.value.id) return false
    return runHeaderFooterRequest(request)
  } catch (error) { notify(error instanceof Error ? error.message : '页眉页脚操作未执行。'); return false }
}
function closeActiveStory(): boolean {
  return storyLocation.value ? requestHeaderFooterOperation(DOCUMENT_HEADER_FOOTER_COMMANDS.close) : closeStory()
}
function openStory(location: StoryLocation, point?: DocumentPoint): boolean {
  const page = layout.value.pageHeaderFooters[location.page]
  if (!headerFooterNavigationAvailable.value || !page || !canViewHeaderFooterStory(location)) return false
  const api = liveDocumentApi.value, documentId = model.value.id, source = api?.getModel(), revision = api?.getModelRevision(), historyGeneration = api?.getHistoryGeneration()
  const current = () => inputStateActive.value && api === liveDocumentApi.value && documentId === model.value.id
    && (!api || api.id === documentId && api.getModel() === source && api.getModelRevision() === revision && api.getHistoryGeneration() === historyGeneration)
  painter.value = undefined
  clipboardRequest++
  abortPictureImageRead()
  if (!storyLocation.value) previousStoryTab.value = activeTab.value
  if (!returnBodySelection.value) returnBodySelection.value = sanitizeDocumentInputSelection(model.value, selection.value)
  if (storyLocation.value?.page !== location.page || storyLocation.value?.area !== location.area) storySelection.value = { start: 0, end: 0 }
  clearInputMarks()
  if (!current()) return false
  blockHostInspection.value = undefined
  editingHost.value = undefined
  selection.value = sanitizeDocumentInputSelection(model.value, returnBodySelection.value)
  storyLocation.value = location
  headerFooterRibbonVisible.value = true
  activeTab.value = 'header-footer'
  const key = location.area === 'header' ? page.headerStory : page.footerStory
  if (key && resolveSectionHeaderFooter(model.value, page.sectionId).storyContent?.[key]?.blocks) {
    activateStoryBlockEditing(point ? collapsedSelection(point) : undefined)
  } else if (api && !api.setInputSelection(selection.value, currentStoryRange.value)) { syncCurrentInput(api); return false }
  if (!current() || storyLocation.value?.page !== location.page || storyLocation.value?.area !== location.area) return false
  scheduleInputFocus(() => {
    if (storyLocation.value?.page === location.page && storyLocation.value.area === location.area) canvasRef.value?.revealStory(location)
  })
  return true
}
function closeStory(refocus = true): boolean {
  if (!storyLocation.value && !editingHost.value && !blockHostInspection.value) return false
  const restore = returnBodySelection.value
  const inspection = blockHostInspection.value
  const api = liveDocumentApi.value, documentId = model.value.id, previousSession = api?.getInputState()
  const revision = previousSession ? api?.getModelRevision() : undefined
  canvasRef.value?.cancelInput(false)
  const beforeMarks = api?.getInputState()
  if (inputStateActive.value && api && (api !== liveDocumentApi.value || documentId !== model.value.id
    || previousSession?.valid && (!beforeMarks?.valid || beforeMarks.generation !== previousSession.generation
      || api.getModelRevision() !== revision || !sameDocumentInputLocation(previousSession.location, beforeMarks.location)))) return false
  clearInputMarks()
  const afterMarks = api?.getInputState()
  if (inputStateActive.value && api && (api !== liveDocumentApi.value || documentId !== model.value.id
    || previousSession?.valid && (!afterMarks || afterMarks.valid || afterMarks.generation !== previousSession.generation + 1
      || afterMarks.modelRevision !== previousSession.modelRevision || api.getModelRevision() !== revision
      || !sameDocumentInputLocation(previousSession.location, afterMarks.location)))) return false
  blockHostInspection.value = undefined; inspectionLayoutSource.value = undefined
  storyLocation.value = undefined
  headerFooterRibbonVisible.value = false
  editingHost.value = undefined
  returnBodySelection.value = undefined
  selection.value = sanitizeDocumentInputSelection(model.value, restore ?? selection.value)
  tableProperties.value = undefined
  documentContextMenu.value = undefined
  clipboardRequest++; abortPictureImageRead()
  if (activeTab.value === 'header-footer' || activeTab.value === 'table' || activeTab.value === 'content-control') validTabAfterHeaderFooter()
  const restoredSelection = cloneDocumentSelection(selection.value)
  if (inputStateActive.value && api?.getInputState() && !api.setInputSelection(restoredSelection)) { syncCurrentInput(api); return false }
  const session = api?.getInputState()
  if (refocus) scheduleInputFocus(() => {
    if (storyLocation.value || editingHost.value || documentInputComposing.value || documentId !== model.value.id || api !== liveDocumentApi.value
      || JSON.stringify(selection.value) !== JSON.stringify(restoredSelection)) return
    const current = api?.getInputState()
    if (api && (!session?.valid || !current?.valid || current.generation !== session.generation
      || current.modelRevision !== session.modelRevision || api.getModelRevision() !== revision
      || !sameDocumentInputLocation(current.location, { kind: 'body', selection: restoredSelection }))) return
    canvasRef.value?.focus()
    if (inspection && inspection.documentId === model.value.id && inspection.scroll) {
      const ratio = zoom.value / inspection.zoom
      canvasRef.value?.restoreScrollOffset({ left: inspection.scroll.left * ratio, top: inspection.scroll.top * ratio })
    }
  })
  return true
}
function restoreStoryAfterOptions(location: StoryLocation, sectionId: string, range: { start: number; end: number }, modelRevision?: number) {
  const epoch = ++inputStateEpoch, documentId = model.value.id, source = model.value, api = liveDocumentApi.value
  const host = editingHost.value && { ...editingHost.value }, previousSelection = cloneDocumentSelection(selection.value)
  storyOptionsPendingEpoch = epoch
  let stop: (() => void) | undefined
  const restore = () => {
    const current = inputStateActive.value && epoch === inputStateEpoch && documentId === model.value.id && source === model.value && api === liveDocumentApi.value
      && (!api || !api.isDisposed && (modelRevision === undefined || api.getModelRevision() === modelRevision))
    const publication = tocLayoutPublication.value
    if (current && (!publication?.complete || publication.source !== source || layoutSource.value !== source)) return
    stop?.()
    try {
      if (!current) return
      const page = findDocumentStoryPage(layout.value, { area: location.area, sectionId, preferredPage: location.page })
      if (page === undefined) { closeStory(false); return }
      storyLocation.value = { page, area: location.area }
      storySelection.value = clampDocumentTextRange(storyValue.value ?? '', range)
      if (host?.kind === DocHostKind.Story) {
        const entry = layout.value.pageHeaderFooters[page], key = location.area === 'header' ? entry?.headerStory : entry?.footerStory
        if (!key) { closeStory(false); return }
        editingHost.value = { kind: 'story', sectionId, story: key }
        const scoped = documentModelForBlockHost(model.value, editingHost.value)
        const target = textTargets(scoped)[0]
        if (!target) { closeStory(false); return }
        selection.value = sanitizeDocumentInputSelection(scoped, sameDocumentBlockHost(host, editingHost.value) ? previousSelection : collapsedSelection({ ...target, offset: 0 }))
        api?.setInputSelection(selection.value, undefined, editingHost.value)
      } else {
        const story = currentStoryRange.value
        if (story) api?.setInputSelection(selection.value, story)
      }
      scheduleInputFocus(() => canvasRef.value?.revealStory({ page, area: location.area }))
    } finally { if (storyOptionsPendingEpoch === epoch) storyOptionsPendingEpoch = undefined }
  }
  // Font/Worker layout preparation can outlast nextTick. Retarget the story
  // only after this exact content revision publishes its page variants.
  stop = watch([tocLayoutPublication, model, liveDocumentApi, inputStateActive, inputStateVersion], restore, { flush: 'post' })
  restore()
}
watch([pageMode, () => model.value.id, storyPage], ([mode, id, page], [, oldId, previousPage]) => {
  const location = storyLocation.value
  if (!location) return
  if (mode !== 'traditional' || id !== oldId) { closeStory(false); return }
  if (storyOptionsPendingEpoch === inputStateEpoch) return
  if (previousPage && (!page || page.sectionId !== previousPage.sectionId)) {
    const story = location.area === 'header' ? previousPage.headerStory : previousPage.footerStory
    const next = findDocumentStoryPage(layout.value, { area: location.area, sectionId: previousPage.sectionId, story, preferredPage: location.page })
    if (next === undefined) { closeStory(false); return }
    canvasRef.value?.cancelInput(false)
    storyLocation.value = { ...location, page: next }
    scheduleInputFocus(() => canvasRef.value?.revealStory({ ...location, page: next }))
  } else if (!page) closeStory(false)
})
watch(() => {
  const range = currentStoryRange.value
  return range ? `${model.value.id}\u0000${range.sectionId}\u0000${range.story}` : ''
}, (scope, previous) => {
  if (scope !== previous && !applyingInputState) standalonePendingMarks.value = {}
}, { flush: 'sync' })
watch(editingHost, (host, previous) => {
  if (sameDocumentBlockHost(host, previous)) return
  if (noteTableFocus.value && !sameDocumentBlockHost(host, noteTableFocus.value.host)) noteTableFocus.value = undefined
  if (noteObjectFocus.value && !sameDocumentBlockHost(host, noteObjectFocus.value.host)) noteObjectFocus.value = undefined
  if (!applyingInputState) standalonePendingMarks.value = {}
  documentContextMenu.value = undefined
  if (tableProperties.value && !sameDocumentBlockHost(tableProperties.value.host, host)) tableProperties.value = undefined
}, { flush: 'sync' })
function onStorySelection(range: { start: number; end: number }, preserveInputStyle = false) {
  storySelection.value = range
  if (preserveInputStyle) return
  standalonePendingMarks.value = {}
  const story = currentStoryRange.value
  const api = liveDocumentApi.value, state = api?.getInputState()
  if (story && !(state?.valid && state.location.kind === DocInputKind.Story && state.location.range.sectionId === story.sectionId
    && state.location.range.story === story.story && state.location.range.start === story.start && state.location.range.end === story.end)) api?.setInputSelection(selection.value, story)
}
function captureInputSession(sourceModel?: DocumentModel): DocumentInputSession | undefined {
  const api = liveDocumentApi.value
  if (!inputStateActive.value || !api || api.isDisposed || api.id !== model.value.id) return undefined
  let state = api.getInputState()
  if (noteTableFocus.value || state?.noteTable) {
    if (!state?.noteTable || state.valid || state.noteObject || !sameDocumentNoteTableFocus(state.noteTable, noteTableFocus.value)
      || !sameDocumentBlockHost(state.noteTable.host, editingHost.value) || sourceModel && sourceModel !== model.value
      || state.modelRevision !== api.getModelRevision()) return undefined
    return state
  }
  if (noteObjectFocus.value || state?.noteObject) {
    if (!state?.noteObject || state.valid || !sameDocumentNoteObjectFocus(state.noteObject, noteObjectFocus.value)
      || !sameDocumentBlockHost(state.noteObject.host, editingHost.value) || sourceModel && sourceModel !== model.value
      || state.modelRevision !== api.getModelRevision() || !inputStateActive.value) return undefined
    return state
  }
  const locationCurrent = (candidate: DocumentInputSession | undefined) => {
    const story = currentStoryRange.value
    if (!candidate) return false
    if (candidate.location.kind === DocInputKind.Story) return !!story && candidate.location.range.sectionId === story.sectionId
      && candidate.location.range.story === story.story && candidate.location.range.start === story.start && candidate.location.range.end === story.end
    return !story && sameDocumentBlockHost(candidate.location.host, editingHost.value)
      && sameDocumentInputLocation({ kind: DocInputKind.Body, selection: candidate.location.selection }, { kind: DocInputKind.Body, selection: selection.value })
  }
  // Only the beginning of a real input may renew an absent or invalid session.
  // Observer reads stay passive, and an older Canvas model cannot authorize it.
  if (tableInputCleared.value) {
    if (state?.noteFocusCleared && (state.modelRevision !== api.getModelRevision() || sourceModel && sourceModel !== model.value)) return undefined
    return state ? { ...state, valid: false } : undefined
  }
  if (sourceModel !== undefined) {
    if (sourceModel !== model.value) return state ? { ...state, valid: false } : undefined
    try {
      if (JSON.stringify(api.getModel()) !== JSON.stringify(sourceModel)) return state ? { ...state, valid: false } : undefined
      if (!state?.valid || state.modelRevision !== api.getModelRevision() || !locationCurrent(state)) {
        api.setInputSelection(selection.value, currentStoryRange.value, editingHost.value)
        if (!inputStateActive.value || api !== liveDocumentApi.value || api.id !== model.value.id) return undefined
        state = api.getInputState()
        if (sourceModel !== model.value || JSON.stringify(api.getModel()) !== JSON.stringify(sourceModel)) return state ? { ...state, valid: false } : undefined
      }
    } catch (error) {
      notify(error instanceof Error ? error.message : String(error))
      return state ? { ...state, valid: false } : undefined
    }
  }
  return state ? { ...state, valid: state.valid && state.modelRevision === api.getModelRevision() && locationCurrent(state) } : undefined
}
function captureStoryInputCommit(caret: number, source = model.value): DocumentStoryInputCommit | undefined {
  const state = captureInputSession(source), story = currentStoryRange.value
  if (!state?.valid || state.location.kind !== DocInputKind.Story || !story || state.location.range.sectionId !== story.sectionId || state.location.range.story !== story.story) return undefined
  return { range: { ...state.location.range }, caret, modelRevision: state.modelRevision, generation: state.generation }
}
function advanceStoryInput(caret: number, marks: RunPatch, input?: DocumentStoryInputCommit, modelRevision = input ? input.modelRevision + 1 : undefined): boolean {
  const story = currentStoryRange.value
  if (!story) return false
  const api = liveDocumentApi.value
  if (api) {
    if (!input || input.range.sectionId !== story.sectionId || input.range.story !== story.story) { syncCurrentInput(api); return false }
    const target = { ...input.range, start: caret, end: caret }
    const advanced = api.advanceInputMarks(selection.value, target), state = api.getInputState()
    if (!advanced || api !== liveDocumentApi.value || !state?.valid || state.modelRevision !== modelRevision || state.generation !== input.generation + 1
      || state.location.kind !== DocInputKind.Story || state.location.range.sectionId !== target.sectionId || state.location.range.story !== target.story
      || state.location.range.start !== caret || state.location.range.end !== caret) { syncCurrentInput(api); return false }
    storySelection.value = { start: caret, end: caret }
    return true
  }
  const range = clampDocumentTextRange(storyValue.value ?? '', { start: caret, end: caret })
  storySelection.value = range
  standalonePendingMarks.value = { ...marks }
  return true
}
function editStory(value: string, caret: number, marks: RunPatch = pendingMarks.value, input?: DocumentStoryInputCommit, sourceRange?: { start: number; end: number }) {
  const range = input?.range ?? sourceRange
  if (!storyKey.value || value === storyValue.value && (!range || range.start === range.end)) return
  if (storyLinkedToPrevious.value || !canEditStory.value) { canvasRef.value?.focusStory(); return }
  try {
    if (liveDocumentApi.value && !input) throw new Error('页眉页脚输入会话已更改，请重新输入。')
    const result = applyHeaderFooter(editStoryBuffer(storySection.value, storyKey.value, value, caret, model.value, marks, range), input)
    if (!result.selectionCurrent) return
    if (result.accepted) {
      advanceStoryInput(caret, marks, input, result.modelRevision)
      return
    }
  }
  catch (error) { notify(error instanceof Error ? error.message : String(error)) }
  const api = liveDocumentApi.value
  if (api) { syncCurrentInput(api); return }
  if (range) storySelection.value = clampDocumentTextRange(storyValue.value ?? '', range)
  scheduleInputFocus(() => canvasRef.value?.focusStory(currentStorySelection.value.start, currentStorySelection.value.end))
}
function captureHeaderFooterDateTimeFocus(): () => void {
  const api = liveDocumentApi.value, source = model.value, epoch = inputStateEpoch, scope = storyActionVersion.value
  const location = storyLocation.value && { ...storyLocation.value }, host = editingHost.value && { ...editingHost.value }
  const range = { ...currentStorySelection.value }, generation = api?.getHistoryGeneration()
  const root = workbenchRef.value
  return () => {
    if (!root?.isConnected || root !== workbenchRef.value) return
    const doc = root.ownerDocument, previous = doc.activeElement
    scheduleInputFocus(() => {
      const active = doc.activeElement
      // Closing a teleported modal can release focus to body. Do not treat another editor as that fallback.
      if (root !== workbenchRef.value || !root.isConnected || !doc.hasFocus() || active && active !== doc.body
        && (active !== previous || !root.contains(active) || officeEmbedHasInnerBoundary(root, active))) return
      if (documentInputComposing.value || epoch !== inputStateEpoch || scope !== storyActionVersion.value
        || api !== liveDocumentApi.value || source !== model.value || generation !== api?.getHistoryGeneration()
        || !location || location.page !== storyLocation.value?.page || location.area !== storyLocation.value?.area
        || !sameDocumentBlockHost(host, editingHost.value)) return
      if (host?.kind === DocHostKind.Story) canvasRef.value?.focus()
      else canvasRef.value?.focusStory(range.start, range.end)
    })
  }
}
function handleStoryAction(raw: unknown, feedback?: { accepted: boolean }, target?: DocumentSelection, legacy?: { start: number; end: number }) {
  const action = parseHeaderFooterAction(raw), currentLocation = storyLocation.value, key = storyKey.value
  if (!inputStateActive.value || !currentLocation || !key || !action || !headerFooterRequestScopeMatches({ requestScope: storyActionVersion.value }, action)) return
  if (editingHost.value?.kind === DocHostKind.Story) { handleBlockStoryAction(action, currentLocation, key, feedback, target); return }
  const location = { ...currentLocation }, source = model.value, api = liveDocumentApi.value, sectionId = headerFooterSectionId.value, captureScope = storyActionVersion.value
  const targetCurrent = () => inputStateActive.value && api === liveDocumentApi.value && source.id === model.value.id
    && (!api || api.id === model.value.id) && sectionId === headerFooterSectionId.value && key === storyKey.value
    && location.page === storyLocation.value?.page && location.area === storyLocation.value?.area
  const sourceCurrent = () => targetCurrent() && source === model.value
  const rangeCurrent = (start: number, end: number) => {
    const range = currentStoryRange.value
    return !!range && range.start === start && range.end === end
  }
  const recoverCurrentInput = () => {
    if (!inputStateActive.value) return
    const currentApi = liveDocumentApi.value
    if (currentApi) syncCurrentInput(currentApi)
    else scheduleInputFocus(() => { if (storyLocation.value) canvasRef.value?.focusStory(currentStorySelection.value.start, currentStorySelection.value.end) })
  }
  if (!targetCurrent()) return
  if (action.action === 'navigate') { requestHeaderFooterOperation(DOCUMENT_HEADER_FOOTER_COMMANDS.open, { editArea: action.area === 'header' ? 'HEADER' : 'FOOTER' }); return }
  if (headerFooterActionDisabled({ disabled: !canEditStory.value, canLinkToPrevious: headerFooterSectionId.value !== 'first',
    sectionDisabled: !canEditHeaderFooterSection.value || documentCommandLocked('doc.command.set-section-setup'), contentDisabled: storyLinkedToPrevious.value,
    refreshDisabled: storyComposing.value || !canRefreshFields.value }, action)) return
  if (action.action === 'refresh-fields') {
    const range = canvasRef.value?.storyRange() ?? currentStorySelection.value
    if (range.start !== currentStorySelection.value.start || range.end !== currentStorySelection.value.end) onStorySelection(range)
    if (!sourceCurrent() || captureScope !== storyActionVersion.value || !rangeCurrent(range.start, range.end)) { recoverCurrentInput(); return }
    const feedback: { selectionCurrent: boolean; modelRevision?: number } = { selectionCurrent: true }
    const accepted = execute({ id: 'doc.command.refresh-header-footer-fields', locale: officeLocale.value.replaceAll('_', '-'), timestamp: Date.now() }, false, feedback)
    if (!accepted || !feedback.selectionCurrent || !targetCurrent() || api && feedback.modelRevision !== undefined && feedback.modelRevision !== api.getModelRevision()) { recoverCurrentInput(); return }
    scheduleInputFocus(() => canvasRef.value?.focusStory(range.start, range.end))
    return
  }
  if (action.action === 'set-options') {
    const { marginHeader, marginFooter, linkToPrevious, ...options } = action.patch
    const range = { ...currentStorySelection.value }
    if (marginHeader !== undefined || marginFooter !== undefined) {
      const feedback: { selectionCurrent: boolean; modelRevision?: number } = { selectionCurrent: true }
      const geometry = { ...(marginHeader === undefined ? {} : { marginHeader }), ...(marginFooter === undefined ? {} : { marginFooter }) }
      if (!execute({ id: 'doc.command.set-section-setup', sectionId, patch: geometry }, false, feedback) || !feedback.selectionCurrent || !targetCurrent()
        || api && feedback.modelRevision !== undefined && feedback.modelRevision !== api.getModelRevision()) { recoverCurrentInput(); return }
    }
    const patch: SectionHeaderFooterPatch = { ...options, ...(linkToPrevious === undefined ? {} : { storyLinkToPrevious: { [key]: linkToPrevious } }) }
    if (Object.keys(patch).length) {
      const result = applyHeaderFooter(patch, undefined, sectionId)
      if (result.accepted && result.selectionCurrent && (options.differentFirstPage !== undefined || options.differentOddEven !== undefined)) {
        restoreStoryAfterOptions(location, sectionId, range, result.modelRevision)
        return
      }
    }
  } else {
    const section = resolveSectionHeaderFooter(source, sectionId)
    if (sectionStoryLinkedToPrevious(section, key)) return
    const now = new Date(), locale = officeLocale.value.replaceAll('_', '-')
    if (action.action === 'insert-field' || action.action === 'insert-date-time') {
      const { start, end } = canvasRef.value?.storyRange() ?? currentStorySelection.value
      if (start !== currentStorySelection.value.start || end !== currentStorySelection.value.end) onStorySelection({ start, end })
      if (!sourceCurrent() || captureScope !== storyActionVersion.value || !rangeCurrent(start, end)) { recoverCurrentInput(); return }
      const marks = legacy ? {} : { ...pendingMarks.value }
      try {
        const date = action.action === 'insert-date-time' ? storyDateField(action.format, locale, now) : undefined
        const page = layout.value.pages[location.page]!
        const insert = action.action === 'insert-field' ? createDocumentNumericPageField(action.field, page.pageNumber, layout.value.pages.length)
          : action.automatic ? date! : date!.cachedResult
        const destination = legacy ?? { start, end }
        const caret = destination.start + (typeof insert === 'string' ? insert.length : 1)
        const input = captureStoryInputCommit(caret, source)
        if (!sourceCurrent() || captureScope !== storyActionVersion.value || !rangeCurrent(start, end)) { recoverCurrentInput(); return }
        if (api && (!input || input.range.start !== start || input.range.end !== end)) throw new Error('页眉页脚输入会话已更改，请重新输入。')
        const result = applyHeaderFooter(replaceStoryRange(section, key, destination.start, destination.end, insert, source, marks), input, sectionId)
        if (feedback) feedback.accepted = result.accepted
        if (!result.selectionCurrent) return
        if (result.accepted) {
          if (advanceStoryInput(caret, marks, input, result.modelRevision)) scheduleInputFocus(() => canvasRef.value?.focusStory(caret))
          return
        }
      } catch (error) { notify(error instanceof Error ? error.message : String(error)) }
      const currentApi = liveDocumentApi.value
      if (currentApi) syncCurrentInput(currentApi)
      else scheduleInputFocus(() => canvasRef.value?.focusStory(start, end))
      return
    }
  }
  if (targetCurrent()) canvasRef.value?.focusStory()
}
function handleBlockStoryAction(action: NonNullable<ReturnType<typeof parseHeaderFooterAction>>, location: StoryLocation, key: DocumentStoryKey, feedback?: { accepted: boolean }, target?: DocumentSelection) {
  if (action.action === 'navigate') {
    requestHeaderFooterOperation(DOCUMENT_HEADER_FOOTER_COMMANDS.open, { editArea: action.area === 'header' ? 'HEADER' : 'FOOTER' })
    return
  }
  if (headerFooterActionDisabled({ disabled: !canEditStory.value, canLinkToPrevious: headerFooterSectionId.value !== 'first',
    sectionDisabled: !canEditHeaderFooterSection.value || documentCommandLocked('doc.command.set-section-setup'), contentDisabled: storyLinkedToPrevious.value,
    refreshDisabled: documentInputComposing.value || !canRefreshFields.value }, action)) return
  const sectionId = headerFooterSectionId.value
  if (action.action === 'refresh-fields') {
    execute({ id: 'doc.command.refresh-header-footer-fields', locale: officeLocale.value.replaceAll('_', '-'), timestamp: Date.now() })
  } else if (action.action === 'set-options') {
    const { marginHeader, marginFooter, linkToPrevious, ...options } = action.patch
    if (marginHeader !== undefined || marginFooter !== undefined) {
      const geometry = { ...(marginHeader === undefined ? {} : { marginHeader }), ...(marginFooter === undefined ? {} : { marginFooter }) }
      if (!execute({ id: 'doc.command.set-section-setup', sectionId, patch: geometry }, false)) return
    }
    const patch: SectionHeaderFooterPatch = { ...options, ...(linkToPrevious === undefined ? {} : { storyLinkToPrevious: { [key]: linkToPrevious } }) }
    if (Object.keys(patch).length) {
      const result = applyHeaderFooter(patch, undefined, sectionId)
      if (result.accepted && result.selectionCurrent && (options.differentFirstPage !== undefined || options.differentOddEven !== undefined)) {
        restoreStoryAfterOptions(location, sectionId, storySelection.value, result.modelRevision)
        return
      }
    }
  } else {
    const page = layout.value.pages[location.page]
    if (!page) return
    const date = action.action === 'insert-date-time' ? storyDateField(action.format, officeLocale.value.replaceAll('_', '-'), new Date()) : undefined
    if (action.action === 'insert-date-time' && !action.automatic) {
      const accepted = execute({ id: 'doc.command.insert-text', text: date!.cachedResult }, true, undefined, undefined, false, target)
      if (feedback) feedback.accepted = accepted
    }
    else if (action.action === 'insert-field' || action.action === 'insert-date-time') {
      const field = action.action === 'insert-field' ? createDocumentNumericPageField(action.field, page.pageNumber, layout.value.pages.length) : date!
      const accepted = execute({ id: 'doc.command.insert-page-field', sectionId, story: key, ...field, textStyle: { ...documentDefaultStyle(model.value).text, ...(target ? {} : pendingMarks.value) } }, true, undefined, undefined, false, target)
      if (feedback) feedback.accepted = accepted
    }
  }
  scheduleInputFocus(() => canvasRef.value?.focus())
}
function refreshSelectedFields(source = model.value, story?: DocumentStoryRange, bodySelection?: DocumentSelection) {
  if (!inputStateActive.value || source !== model.value || documentInputComposing.value) return
  const current = currentStoryRange.value, api = liveDocumentApi.value
  if (story ? !current || current.sectionId !== story.sectionId || current.story !== story.story || current.start !== story.start || current.end !== story.end : legacyStoryActive.value) return
  if (bodySelection && (!sameTarget(bodySelection.anchor, selection.value.anchor) || !sameTarget(bodySelection.focus, selection.value.focus)
    || bodySelection.anchor.offset !== selection.value.anchor.offset || bodySelection.focus.offset !== selection.value.focus.offset
    || !sameDocumentTableViewSelection(bodySelection.tableSelection, selection.value.tableSelection))) return
  const feedback: { selectionCurrent: boolean; modelRevision?: number } = { selectionCurrent: true }
  if (!execute({ id: 'doc.command.update-selected-fields', locale: officeLocale.value.replaceAll('_', '-'), timestamp: Date.now(), stories: story ? [{ ...story }] : [],
    ...(!story ? { bodySelection: bodySelection ?? cloneDocumentSelection(selection.value) } : {}) }, false, feedback)) return
  if (!feedback.selectionCurrent || api !== liveDocumentApi.value || api && feedback.modelRevision !== undefined && feedback.modelRevision !== api.getModelRevision()) return
  scheduleInputFocus(() => story ? canvasRef.value?.focusStory(story.start, story.end) : canvasRef.value?.focus())
}
function activatePainter(continuous: boolean) {
  if (painter.value) {
    painter.value = continuous ? { ...painter.value, continuous } : undefined
  } else {
    if (!canSamplePainter.value) return
    const format = captureDocumentFormat(editingModel.value, selection.value)
    if (!format) return
    painter.value = { format, continuous }
  }
  if (!documentInputComposing.value && inputStateActive.value) canvasRef.value?.focus()
}
function applyPainter() {
  const session = painter.value
  if (!session || applyingPainter || !canSamplePainter.value || !documentPainterTarget(editingModel.value, selection.value)) return
  // Command observers run synchronously and can activate another painter before this apply returns.
  applyingPainter = true
  try {
    if (execute({ id: 'doc.command.apply-format-painter', format: session.format })
      && painter.value === session && !session.continuous) painter.value = undefined
  } finally {
    applyingPainter = false
  }
}
function openDocumentSpelling(point = selection.value.focus): void {
  if (!inputStateActive.value || legacyStoryActive.value || documentInputComposing.value) return
  const api = liveDocumentApi.value
  if (!api || api.id !== model.value.id) return
  try { api.openSpelling(point, editingHost.value) }
  catch (error) { notify(error instanceof Error ? error.message : '无法打开拼写检查。') }
}
function executeSelectedContentControlUiCommand(id: DocumentContentControlUiCommandId): boolean {
  const api = liveDocumentApi.value, control = selectedContentControl.value, source = model.value
  if (!api || !control || !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value) return false
  const input = captureInputSession(source), host = editingHost.value && { ...editingHost.value }
  if (!input?.valid || input.location.kind !== DocInputKind.Body || !sameDocumentBlockHost(input.location.host, host)) return false
  try {
    return api.executeContentControlCommand(id, { controlId: control.id, host, expectedRevision: input.modelRevision,
      inputGeneration: input.generation, expectedHistoryGeneration: api.getHistoryGeneration(), expectedUserId: api.getCurrentUserId() })
  } catch (error) { notify(error instanceof Error ? error.message : String(error)); return false }
}
function executeSelectedContentControlRibbonCommand(id: DocumentContentControlRibbonCommandId, params?: unknown): boolean {
  const api = liveDocumentApi.value, control = selectedContentControl.value, source = model.value, userId = permissionContext.value.userId
  if (!api || !control || !inputStateActive.value || documentInputComposing.value || legacyStoryActive.value) return false
  const inputSession = captureInputSession(source), host = editingHost.value && { ...editingHost.value }
  if (!inputSession?.valid) return false
  const request: DocumentContentControlSelectionRequest = { source, controlId: control.id, selection: cloneDocumentSelection(selection.value), host, inputSession }
  if (!contentControlRequestCurrent(request, true)) return false
  if (params !== undefined && (!params || typeof params !== 'object' || Array.isArray(params))) return false
  const value = params && typeof params === 'object' && 'value' in params ? params.value : undefined
  if (value !== undefined && typeof value !== 'string') return false
  try {
    const changed = api.executeContentControlCommand(id, { controlId: control.id, host, ...(typeof value === 'string' ? { value } : {}),
      expectedRevision: inputSession.modelRevision, inputGeneration: inputSession.generation,
      expectedHistoryGeneration: api.getHistoryGeneration(), expectedUserId: api.getCurrentUserId() })
    if (!changed || !inputStateActive.value || documentInputComposing.value || api !== liveDocumentApi.value || source.id !== model.value.id
      || permissionContext.value.userId !== userId || !sameDocumentBlockHost(host, editingHost.value)) return changed
    const latest = api.getInputState()
    if (api.getModelRevision() !== inputSession.modelRevision + 1 || latest?.generation !== inputSession.generation
      || latest.location.kind !== DocInputKind.Body || !sameDocumentBlockHost(latest.location.host, host)) return changed
    const current = api.getModel(), scoped = host ? documentModelForBlockHost(current, host) : current
    const textChanged = [DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.resetPlaceholder, DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.checkboxStyle,
      DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.dateFormat].some(command => command === id)
    const resetCommand = id === DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.resetPlaceholder
      ? { id: 'doc.command.reset-content-control-placeholder' as const, params: { controlId: control.id } } : undefined
    const nextSelection = (textChanged && documentContentControlSelectionAfterValueEdit({ ...request, command: resetCommand }, current))
      || sanitizeDocumentInputSelection(scoped, request.selection)
    model.value = current; onSelection(nextSelection)
    if (api === liveDocumentApi.value && model.value === current && permissionContext.value.userId === userId) {
      activeContentControlId.value = current.contentControls?.some(candidate => candidate.id === control.id) ? control.id : undefined
    }
    return changed
  } catch (error) { notify(error instanceof Error ? error.message : String(error)); return false }
}
function onRibbonExecute(id: string, params?: unknown) {
  if (isDocumentWorkbenchUiCommand(id)) { requestWorkbenchUiCommand(id, params); return }
  if (isDocumentChartUiCommand(id)) { requestChartUiCommand(id, params); return }
  if (isDocumentTableUiCommand(id)) { executeTableUiCommand(id, params); return }
  if (isDocumentContentControlUiCommand(id)) { executeSelectedContentControlUiCommand(id); return }
  if (isDocumentContentControlRibbonCommand(id) && id !== DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.duplicateItem
    && id !== DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.deleteItem) {
    executeSelectedContentControlRibbonCommand(id, params); return
  }
  if (id === OFFICE_HISTORY_COMMANDS.docs) {
    if (persistentHistoryState.value.disabled) return
    const api = liveDocumentApi.value, studio = props.studio, unitId = model.value.id
    try {
      if (api && api.id === unitId) api.openHistory()
      else if (studio && unitId) studio.executeCommandSync<{ unitId: string }, boolean>(id, { unitId })
    } catch (error) { notify(error instanceof Error ? error.message : '无法打开编辑历史。') }
    return
  }
  if (id === freehandCommands.mode) {
    const tool = freehandToolFromInput(params)
    if (tool && (tool === 'select' || freehandEditable.value)) {
      freehandTool.value = tool === freehandTool.value ? 'select' : tool
      canvasRef.value?.focus()
    }
    return
  }
  if (id === freehandCommands.style) {
    const style = freehandEditable.value && freehandStyleFromInput(params, freehandStyles.value)
    if (style) freehandStyles.value = { ...freehandStyles.value, [style.tool]: style }
    return
  }
  if (id === DOCUMENT_SPELLING_COMMANDS.open) { openDocumentSpelling(); return }
  const extensions = menuExtensions.value
  if (id === INVOKE_WORKBENCH_MENU && extensions) { void extensions.execute(params).catch(error => extensions.reportError(error)); return }
  if(Object.values(DOCUMENT_SHAPE_UI_COMMANDS).some(value=>value===id)||isDocumentShapeCommand({id})){shapeEditor.dispatch(id,params);return}
  if (isDocumentHeaderFooterCommand(id)) { requestHeaderFooterOperation(id, params); return }
  if (id === DOCUMENT_LATEX_POPUP_OPERATIONS.open || id === DOCUMENT_LATEX_POPUP_OPERATIONS.localOpen) { requestLatexPopup(params); return }
  if (id === DOCUMENT_LATEX_POPUP_OPERATIONS.close || id === DOCUMENT_LATEX_POPUP_OPERATIONS.localClose) { closeLatexPanel(false); return }
  if (id === DOCUMENT_LATEX_TEMPLATE_OPERATION || id === DOCUMENT_LATEX_TEMPLATE_LOCAL_OPERATION) { requestLatexTemplate(params); return }
  if (id === 'doc.command.menu-insert-column-group' || id.startsWith('docs-quote.command.') || id.startsWith('docs-callout.command.')) {
    const structure = documentStructureCommandFromMenu(id, params)
    if (structure) execute(structure)
    return
  }
  if ((id === 'doc.command.unwrap-structured-block' || id === 'doc.command.exit-structured-block' || id === 'doc.command.remove-structured-block')
    && params && typeof params === 'object' && 'blockId' in params && typeof params.blockId === 'string') { execute({ id, blockId: params.blockId }); return }
  if (id === 'ui.operation.activate-format-painter' || id === 'ui.operation.continuous-format-painter') { activatePainter(id === 'ui.operation.continuous-format-painter'); return }
  if (id === 'doc.operation.header-footer-control') { handleStoryAction(params); return }
  if (id === CONTENT_HISTORY_COMMANDS.undo) { requestHistory('undo'); return }
  if (id === CONTENT_HISTORY_COMMANDS.redo) { requestHistory('redo'); return }
  if ((id === 'doc.command.insert-page-break' || id === 'doc.command.insert-column-break' || id === 'doc.command.insert-section-break')
    && (!inputStateActive.value || documentInputComposing.value || selectionHasCode.value || toolbarState.value.table)) return
  if ((id === 'doc.command.insert-column-break' || id === 'doc.command.insert-section-break')
    && (pageMode.value === 'modern' || legacyStoryActive.value || editingHost.value || toolbarState.value.hasSelection || flowBreakTargetDisabled.value)) return
  const command = documentCommandFromRibbon(id, params)
  if (command) {
    const specialCharacter = id === 'doc.command.insert-special-character'
    const keepOpen = specialCharacter && params && typeof params === 'object' && 'keepOpen' in params && params.keepOpen === true
    const allowed = !specialCharacter || (!editingDisabled.value && !selectionHasCode.value)
    const accepted = allowed && execute(command, !keepOpen, undefined, specialCharacter ? id : undefined)
    if (accepted && command.id === 'doc.command.format-text' && command.patch.fontSize !== undefined
      && params && typeof params === 'object' && 'fontSizeNotation' in params
      && (params.fontSizeNotation === 'named' || params.fontSizeNotation === 'numeric')) fontSizeNotation.value = params.fontSizeNotation
    if (specialCharacter && params && typeof params === 'object' && 'onResult' in params && typeof params.onResult === 'function') params.onResult(accepted)
    return
  }
  switch (id) {
    case DOCUMENT_WATERMARK_EDITOR_OPERATION:
      if (liveDocumentApi.value) liveDocumentApi.value.openWatermarkEditor()
      else watermarkEditor.open()
      break
    case 'doc.operation.insert-table-of-contents':
      if (params && typeof params === 'object' && 'mode' in params && (params.mode === 'automatic' || params.mode === 'custom')) openTocInsertDialog(params.mode)
      break
    case 'doc.operation.update-table-of-contents':
    case 'doc.operation.open-table-of-contents-dialog':
      if (params && typeof params === 'object' && 'tocId' in params && params.tocId !== selectedTocId.value) break
      if (liveDocumentApi.value) {
        try { liveDocumentApi.value.openTableOfContentsDialog() }
        catch (error) { notify(error instanceof Error ? error.message : String(error)) }
      }
      else if (selectedTocId.value) openTocUpdateDialog(selectedTocId.value)
      break
    case 'docs.operation.toggle-comment-panel': toggleCommentsPanel(); break
    case 'docs.operation.start-add-comment': startAddComment(); break
    case 'docs.operation.insert-footnote':
    case 'doc.operation.insert-footnote': insertNote('footnote'); break
    case 'docs.operation.insert-endnote':
    case 'doc.operation.insert-endnote': insertNote('endnote'); break
    case 'docs.operation.open-footnote-settings':
    case 'doc.operation.open-footnote-settings': openNoteSettings('footnote'); break
    case 'docs.operation.open-endnote-settings':
    case 'doc.operation.open-endnote-settings': openNoteSettings('endnote'); break
    case 'docs.operation.previous-footnote': adjacentNote('footnote', 'previous'); break
    case 'docs.operation.next-footnote': adjacentNote('footnote', 'next'); break
    case 'docs.operation.previous-endnote': adjacentNote('endnote', 'previous'); break
    case 'docs.operation.next-endnote': adjacentNote('endnote', 'next'); break
    case 'docs.operation.navigate-footnote': {
      try {
        const request = resolveDocumentNoteNavigationRequest(model.value, params, editingHost.value)
        if (request) navigateNote(request.kind, request.noteId, request.toReference)
      } catch (error) { notify(error instanceof Error ? error.message : String(error)) }
      break
    }
    case 'doc.operation.open-notes': notesError.value = ''; setNotesPanelOpen(true); break
    case 'doc.operation.open-permissions': if (!permissionPanelDisabled.value) permissionPanelOpen.value = true; break
    case 'doc.operation.insert-code-block':
      if (!codeInsertionDisabled.value) execute({ id: 'doc.command.toggle-structured-block', blockType: DocBlockType.Code })
      break
    case 'doc.operation.insert-quote': execute({ id: 'doc.command.toggle-structured-block', blockType: 'quote' }); break
    case 'doc.operation.insert-callout': execute({ id: 'doc.command.toggle-structured-block', blockType: 'callout' }); break
    case 'doc.operation.insert-column-group': {
      const count = params && typeof params === 'object' && 'columnCount' in params ? params.columnCount : undefined
      if (typeof count === 'number' && Number.isInteger(count) && count >= 2 && count <= 5) execute({ id: 'doc.command.wrap-column-group', columnCount: count })
      else if (params === undefined) openStructurePanel('columns')
      break
    }
    case 'doc.operation.edit-code-font':
    case 'doc.operation.edit-code-settings': {
      const blockId = params && typeof params === 'object' && 'blockId' in params && typeof params.blockId === 'string' ? params.blockId : undefined
      if (blockId) openCodeBlockPanel(blockId, id === 'doc.operation.edit-code-font' ? 'font' : 'settings')
      break
    }
    case 'doc.operation.edit-structured-block': {
      const blockId = params && typeof params === 'object' && 'blockId' in params && typeof params.blockId === 'string' ? params.blockId : undefined
      const block = blockId ? findDocumentBlock(editingModel.value, blockId) : activeStructuredBlock.value
      if (block?.type === DocBlockType.Code) openCodeBlockPanel(block.id)
      else if (block?.type === DocBlockType.Quote || block?.type === DocBlockType.Callout || block?.type === DocBlockType.Columns) openStructurePanel(block.type, block.id)
      break
    }
    case 'doc.operation.open-latex': openLatexPanel(); break
    case 'doc.command.copy': void copySelection(); break
    case 'doc.command.cut': void copySelection(true); break
    case 'doc.command.paste': void pasteSelection(); break
    case 'doc.command.paste-text': void pasteSelection('text'); break
    case 'doc.command.paste-special': {
      const value = params && typeof params === 'object' ? ('value' in params ? params.value : 'mode' in params ? params.mode : undefined) : undefined
      if (value === 'source' || value === 'destination' || value === 'text') void pasteSelection(value)
      break
    }
    case 'doc.command.print': printDocument(); break
    case 'doc.command.refresh-header-footer-fields': execute({ id, locale: officeLocale.value.replaceAll('_', '-'), timestamp: Date.now() }); break
    case 'doc.command.update-selected-fields': refreshSelectedFields(model.value, currentStoryRange.value); break
    case 'doc.operation.create-table':
    case 'doc.operation.open-table':
      if (openTableInsertionDisabled.value || documentCommandLocked(id)) break
      tableInsertOpen.value = true
      break
    case 'doc.operation.open-image':
    case 'doc.command.insert-float-image': {
      const below = params && typeof params === 'object' && Reflect.get(params, 'paragraphMenuPlacement') === 'below'
      if (id === 'doc.command.insert-float-image' && !below && imageInsertionDisabled.value) break
      insertImage(below ? 'below' : undefined)
      break
    }
    case 'doc.operation.edit-doc-image': if (selectedImageIds.value.length === 1) imageEditor.show('edit', selectedImageId.value); break
    case 'doc.operation.crop-image': if (selectedImageIds.value.length === 1) imageEditor.show('crop', selectedImageId.value); break
    case 'doc.operation.replace-image': if (selectedImageIds.value.length === 1) imageEditor.show('replace', selectedImageId.value); break
    case 'doc.operation.show-hyper-link-edit-popup':
    case 'doc.operation.open-link': insertLink(params); break
    case 'doc.operation.open-bookmarks': openBookmarks(); break
    case 'doc.operation.toggle-hyper-link-info-popup': toggleHyperlinkInfo(params); break
    case 'doc.operation.click-hyper-link': {
      if (params && typeof params === 'object' && 'source' in params && params.source !== model.value) break
      if (params && typeof params === 'object' && 'target' in params && typeof params.target === 'string') {
        openHyperlink(params.target)
        break
      }
      const resolved = resolveDocumentHyperlinkOperation(model.value, id, params, permissionContext.value)
      if (resolved?.kind === 'link') openHyperlink(resolved.link.target)
      break
    }
    case 'doc.operation.insert-content-control':
      if (typeof params === 'string' && ['text', 'richText', 'checkbox', 'date', 'dropDownList', 'comboBox', 'picture', 'signature', 'group', 'repeatingSection', 'repeatingSectionItem', 'docPartObj'].includes(params)) insertContentControl(params as DocumentContentControlType | 'signature')
      else if (params === undefined) insertContentControl('richText')
      break
    case 'doc.command.duplicate-selected-repeating-sdt-item': {
      executeSelectedRepeatingItem('doc.command.duplicate-repeating-section-item', DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.duplicateItem)
      break
    }
    case 'doc.command.delete-selected-repeating-sdt-item': {
      executeSelectedRepeatingItem('doc.command.delete-repeating-section-item', DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.deleteItem)
      break
    }
    case 'doc.operation.set-zoom':
      if (typeof params !== 'number') break
      if (setZoom(params)) scheduleInputFocus(() => canvasRef.value?.focus())
      break
    case 'doc.operation.set-zoom-ratio':
      if (!params || typeof params !== 'object' || !('zoomRatio' in params) || typeof params.zoomRatio !== 'number') break
      if (setZoom(params.zoomRatio * 100)) scheduleInputFocus(() => canvasRef.value?.focus())
      break
    case 'doc.operation.toggle-find':
      if (searchInputComposing.value) break
      if (showFind.value) { closeFind(); break }
      openSearchPanel(true)
      break
    case 'ui.operation.open-find-dialog': openSearchPanel(); break
    case 'ui.operation.open-replace-dialog': openSearchPanel(true); break
    case 'doc.command.set-paper-size':
      if (pageSettingsDisabled.value) break
      if (params === 'Custom') { setPageSettingsOpen(true); break }
      if (params === 'A4' || params === 'Letter') {
        changePageSetup(params)
      }
      break
    case 'doc.command.set-orientation':
      if (pageSettingsDisabled.value) break
      if (params === 'portrait' || params === 'landscape') {
        changePageSetup(paperSize.value, params)
      }
      break
  }
}
function getListSelectionRanges(request: DocumentListRangeRequest) {
  if (!inputStateActive.value || legacyStoryActive.value || !canViewDocument.value) throw new RangeError('列表内容区不可用。')
  return documentListSelectionRanges(editingModel.value, request, permissionContext.value)
}
function getListSelection(): DocumentListSelectionSnapshot | undefined {
  const current = activeListSelection.value
  if (!current || !inputStateActive.value || !canViewDocument.value || legacyStoryActive.value
    || !sameDocumentBlockHost(current.host, editingHost.value) || current.unitId !== model.value.id) return
  return cloneModel(current)
}
function releaseListSelection() {
  if (!activeListSelection.value) return
  activeListSelection.value = undefined
  clipboardMediaAbort?.abort()
  emit('list-selection-change', undefined)
}
watch([selection, model, editingHost, liveDocumentApi, inputStateActive, legacyStoryActive, permissionContext,
  selectedImageId, selectedShapeId, () => selectedDrawingRefs.value.length], releaseListSelection, { flush: 'sync' })
onUnmounted(releaseListSelection)
function replaceListSelection(api: FDocument | undefined, request: DocumentWorkbenchUiRequest): boolean {
  const canvas = canvasRef.value, host = editingHost.value && { ...editingHost.value }, source = model.value
  if (!canvas?.canReplaceListSelection() || !request.markerBlockId || imageOverlayActive.value || !inputFocusAvailable()) return false
  const selectionRequest = { markerBlockId: request.markerBlockId, mode: request.mode ?? 'item' }
  const ranges = getListSelectionRanges(selectionRequest), activeIndex = ranges.length - 1, primary = ranges[activeIndex]
  if (!primary || !host && ranges.some(range => !sameDocumentInputLocation({ kind: 'body', selection: range },
    { kind: 'body', selection: normalizeDocumentHeadingSelection(source, range, headingVisibility.value) }))) return false
  request.assertCurrent()
  const stored = blockHostInspection.value?.stored === true
  if (api) {
    if (!api.setInputSelection(cloneDocumentSelection(primary), undefined, host, stored)) return false
    const state = api.getInputState()
    if (!state?.valid || state.modelRevision !== request.revision || state.location.kind !== DocInputKind.Body
      || !sameDocumentInputLocation(state.location, { kind: 'body', selection: primary, host, ...(stored ? { stored: true as const } : {}) })) return false
  } else onSelection(cloneDocumentSelection(primary))
  if (api !== liveDocumentApi.value || source !== model.value || request.userId !== permissionContext.value.userId
    || !inputStateActive.value || !sameDocumentBlockHost(host, editingHost.value) || !canvas.canReplaceListSelection()
    || !sameDocumentInputLocation({ kind: 'body', selection: selection.value }, { kind: 'body', selection: primary })) return false
  documentContextMenu.value = undefined
  activeContentControlId.value = undefined
  selectedDrawingRefs.value = []
  shapeEditor.select()
  canvas.clearImageSelection()
  standalonePendingMarks.value = {}
  const snapshot: DocumentListSelectionSnapshot = { ...selectionRequest, ranges, activeIndex, unitId: request.unitId, ...(host ? { host } : {}) }
  activeListSelection.value = snapshot
  emit('list-selection-change', cloneModel(snapshot))
  scheduleInputFocus(() => {
    if (activeListSelection.value === snapshot && canvas === canvasRef.value && inputFocusAvailable() && canvas.canReplaceListSelection()) canvas.focus()
  })
  return activeListSelection.value === snapshot
}
defineExpose({ getListSelection, getListSelectionRanges, save: saveDocument, focus: () => canvasRef.value?.focus() })
const { request: watermarkRequest, busy: watermarkBusy, error: watermarkError, readonlyReason: watermarkReadonlyReason,
  apply: applyWatermarkEditor, cancel: cancelWatermarkEditor, closed: closedWatermarkEditor } = watermarkEditor
const { request: printRequest, busy: printBusy, error: printError, progress: printProgress, readonlyReason: printReadonlyReason,
  print: printDocumentEditor, cancel: cancelPrintEditor, closed: closedPrintEditor } = printEditor
</script>

<template>
  <ConfigProvider :locale="componentLocale" :direction="officeDirection" :theme="componentTheme">
  <section v-show="menuExtensions?.isUIVisible('global') !== false && menuExtensions?.isUIVisible('unit') !== false" v-bind="$attrs" ref="workbenchRef" class="document-workbench" :class="{ 'focus-mode': isFocusMode }" :style="workbenchStyle" :dir="officeDirection" aria-label="文档工作台" @pointerdown="dismissTableContextMenu" @keydown="onWorkbenchKeydown">
    <WorkbenchUIPart part="global" :unit-id="model.id" />
    <WorkbenchUIPart part="unit" :unit-id="model.id" />
    <WorkbenchUIPart part="custom-header" :unit-id="model.id" />
    <WorkbenchUIPart part="header" :unit-id="model.id" />
    <header v-if="showHeader && chrome.header && !isFocusMode" class="document-header">
      <FileText class="document-mark" :size="20" />
      <Input v-model:value="documentTitle" class="document-name" aria-label="文档名称" :readonly="permissionContext.readOnly" variant="borderless" @change="updateTitle" @press-enter="($event.target as HTMLInputElement).blur()" />
      <Tooltip title="打印文档"><Button type="text" aria-label="打印文档" @click="printDocument"><Printer :size="16" /></Button></Tooltip>
      <Button @click="saveDocument"><Save :size="15" />保存</Button>
      <Upload accept=".doc,.docx,.odt,.txt,.office.json" :show-upload-list="false" :before-upload="importFile">
        <Button type="primary"><FileUp :size="15" />打开文档</Button>
      </Upload>
    </header>
    <WorkbenchUIPart part="header-menu" :unit-id="model.id" />
    <WorkbenchUIPart part="toolbar" :unit-id="model.id" />
    <WorkbenchRibbon v-if="chrome.toolbar && !isFocusMode" v-model="activeTab" class="document-ribbon" :tabs="ribbonTabs" :variant="props.ribbonVariant"
      :feature-search-scope="workbenchRef" :feature-search-context="featureSearchContext" :ui-host="workbenchUiHost" :shortcuts="ribbonShortcuts" label="文档功能区"
      @context-command="(key, commandId, params) => selectDocumentContextMenuItem({ key, commandId, params }, featureSearchTarget)"
      @shortcut-panel="value => { shortcutPanelOpen = value }" @execute="onRibbonExecute">
      <template #tab-extra>
        <DocumentFindReplacePanel v-if="showFind && canViewDocument" ref="searchPanelRef" :replace-revealed="replaceRevealed" :reveal-disabled="cannotOpenSearchPanel(true)" :is-shortcut-enabled="documentShortcutsEnabled"
          @reveal-replace="onRibbonExecute('ui.operation.open-replace-dialog')" v-model:query="searchText" v-model:replacement="replaceText"
          v-model:case-sensitive="searchCaseSensitive" v-model:whole-word="searchWholeWord" v-model:in-selection="searchInSelection" v-model:scope="searchScope"
          :matches="searchMatches" :selected-index="currentSearchMatchIndex()" :disabled="searchDisabled" :selection-available="!selectionCollapsed(selection)"
          :can-replace-current="canReplaceCurrentSearch" :can-replace-all="canReplaceAllSearch" :error="searchActionError || searchResult.error" :result="searchFeedback" :label="findLabel"
          :busy="searchBusy" :progress="searchProgress" :status="searchStatus"
          @next="findNext" @previous="findPrevious" @replace="replaceCurrent" @replace-all="replaceAll" @select="selectSearchMatch" @close="closeFind" @cancel="cancelContentSearch(findLabel('cancelled', '查找已取消。'))" @composing="searchInputComposing = $event" />
      </template>
    </WorkbenchRibbon>
    <div v-if="blockHostInspection" class="document-note-editing" data-document-content-inspection :data-document-inspection-host="documentBlockHostId(blockHostInspection.host)">
      <span>独立内容检查 · {{ inspectionCaption }}；正文分页将在返回后更新。</span>
      <Button size="small" :disabled="documentInputComposing" @click="closeActiveStory()">返回正文</Button>
    </div>
    <div v-else-if="editingHost?.kind === DocHostKind.Note" class="document-note-editing" data-document-note-canvas>
      <span>{{ createRibbonTranslator(officeLocale, 'doc')(editingHost.noteKind === DocNoteKind.Footnote ? 'doc.notes.footnote-content' : 'doc.notes.endnote-content', editingHost.noteKind === DocNoteKind.Footnote ? '脚注内容' : '尾注内容') }}</span>
      <Button size="small" :disabled="documentInputComposing" @click="returnFromNote">{{ createRibbonTranslator(officeLocale, 'doc')('doc.notes.finish-editing', '返回引用') }}</Button>
    </div>
    <div v-if="studio && selectedEmbeddingBlock">
      <Button size="small" type="link" :disabled="!inputStateActive || documentInputComposing"
        @click="openDocumentEmbedding(selectedEmbeddingBlock.id, editingHost)">打开嵌入文档</Button>
    </div>
    <WorkbenchUIPart part="content" :unit-id="model.id" />
    <main v-show="menuExtensions?.isUIVisible('content') !== false" class="editor-workspace">
      <WorkbenchUIPart part="custom-left" :unit-id="model.id" />
      <WorkbenchUIPart part="left-sidebar" :unit-id="model.id" />
      <DocumentOutline :key="outlineOwnerVersion" :items="outlineItems" v-if="chrome.leftSidebar && canViewDocument && showOutline && !isFocusMode && !blockHostInspection && editingHost?.kind !== DocHostKind.Note" :model="model" :active-id="activeOutlineId" :mode="outlineMode" :max-width="256" :disabled="!inputStateActive || documentInputComposing" @navigate="navigateOutline" />
      <Splitter class="document-editor-splitter" :styles="documentSplitterStyles" :destroy-on-hidden="false" @resize="resizeDocumentDock">
        <SplitterPanel class="document-canvas-panel" :min="160" :resizable="documentDockOpen">
          <DocumentCanvasViewport ref="canvasRef" :list-text-ranges="activeListSelection?.ranges" :list-range-request="activeListSelection" :table-input-cleared="tableInputCleared" @unresolved-table-input="onUnresolvedTableInput" @unresolved-note-table="onUnresolvedNoteTable" :studio="studio" :chart-themes="chartThemes" :model="model" :heading-visibility="editingHost ? undefined : headingVisibility" :remote-presence="remotePresence" :host="editingHost" :inspection-host="blockHostInspection?.host" :selection="selection" :zoom="zoom" :scrollbar-config="scrollbarConfig" :page-layout-type="pageLayoutType" :page-margin-left="pageMarginLeft" :page-margin-top="pageMarginTop" :fit-to-width="fitToWidth" :container="container" :locale="footerLocale" :region="officeRegion" :translate="t" wheel-zoom-enabled @wheel-zoom="onCanvasWheelZoom" :search-matches="searchMatches" :spelling-matches="spellingMatches"
            :chart-command-disabled="documentCommandLocked(DOCUMENT_CHART_UI_COMMANDS.insert) || documentCommandLocked(DOCUMENT_CHART_UI_COMMANDS.legacyEditor)"
            :freehand-tool="freehandTool" :freehand-style="freehandStyle" @freehand-exit="freehandTool = 'select'"
            :hyperlink-info="canvasHyperlinkInfo" @hyperlink-popup-action="onHyperlinkPopupAction" @hyperlink-popup-hold="keepHyperlinkInfo" @hyperlink-hover-end="deferHyperlinkInfoHide"
            :watermark="effectiveWatermark" :watermark-user="watermarkUser" :watermark-owner="props.documentApi"
            :selected-drawing-refs="selectedDrawingRefs" @drawing-selection="onDrawingSelection" @drawing-command="onDrawingCommand" @drawing-operation="onDrawingOperation"
            :selected-shape-id="selectedShapeId" :shape-toolbar-visible="shapeToolbarVisible" @shape-selection="onShapeSelection" @shape-command="onShapeCommand" @shape-operation="onShapeOperation"
            :note-table-focus="noteTableFocus" :note-object-focus="noteObjectFocus" :selected-image-id="selectedImageId" :selected-image-ids="selectedImageIds" @image-selection="onImageSelection" @image-command="onImageCommand" @image-operation="onImageOperation"
            :active-content-control-id="activeContentControlId" :active-content-control-popup-mode="activeContentControlPopupMode" @content-control-selection="onContentControlSelection" @content-control-command="onContentControlCommand"
            @content-control-signature="onContentControlSignature"
            @note-navigation="onNoteCanvasNavigation" @open-embedding="openDocumentEmbedding"
            @structured-command="onStructuredCanvasCommand" @structured-operation="onStructuredCanvasOperation" @latex-edit="onLatexCanvasEdit"
            :permission-context="permissionContext" :table-floating-toolbar="tableFloatingToolbarOpen" :table-command-locked="documentCommandLocked" :table-fonts="documentFontList" @operation="onRibbonExecute"
            :table-block-menu-override="(id, commandId) => menuExtensions?.getMenuConfig(id, commandId)"
            @clipboard-copy="onNativeClipboardCopy" @clipboard-paste="pasteFromCanvas"
            :paste-options-mode="visiblePasteOptions?.mode" :paste-options-busy="pasteOptionsBusy" @change-paste-mode="changeRecentPasteMode" @dismiss-paste-options="dismissRecentPaste"
            @selection-committed="applyPainter"
            :stories-enabled="pageMode === 'traditional'" :story="storyLocation" :story-value="storyValue" :story-selection="currentStorySelection" :story-readonly="!canEditStory || storyLinkedToPrevious" :typing-marks="pendingMarks" :capture-input-session="props.documentApi ? captureInputSession : undefined"
            @open-story="openStory" @close-story="closeActiveStory()" @edit-story="editStory" @update:story-selection="onStorySelection" @story-composing="storyComposing = $event" @command="execute" @refresh-fields="refreshSelectedFields" @code-block-exit="leaveCodeBlock" @toggle-format="toggleFormat" @update:selection="onCanvasSelection" @navigate-to-heading="jumpToHeading" @note-table-context="openNoteTableContext" @context-menu="openDocumentContextMenu" @layout="onDocumentLayout" @layout-state="onDocumentLayoutState" @viewport-change="onViewportChange" @undo="requestHistory('undo', true)" @redo="requestHistory('redo', true)" @save="saveDocument" @notify="notify" />
        </SplitterPanel>
        <SplitterPanel :style="{ flexShrink: 0, padding: 0 }" :size="documentDockOpen ? (commentsPanelOpen ? documentDockWidth : settingsDockWidth) : 0" :min="documentDockOpen ? 280 : 0" :max="800" :resizable="documentDockOpen" :destroy-on-hidden="false">
          <aside v-if="paragraphSettingsPanelOpen" class="document-settings-dock" :aria-label="createRibbonTranslator(officeLocale, 'doc')('doc.paragraph-settings.title', 'Paragraph settings')">
            <DocumentParagraphSettingsPanel :open="paragraphSettingsPanelOpen" :style="paragraphSettingsStyle" :mixed="toolbarState.mixedParagraph" :font-size="paragraphSettingsFontSize"
              :line-metrics="paragraphSettingsLineMetrics" :selection-key="paragraphSettingsSelectionKey" :read-only="paragraphFormattingDisabled" @apply="applyParagraphSettings" @update:open="setParagraphSettingsPanelOpen" />
          </aside>
          <aside v-else-if="sectionSettingsPanelOpen" class="document-settings-dock" :aria-label="t('doc.section-settings.title', 'Section settings')">
            <DocumentSectionSettingsPanel :open="sectionSettingsPanelOpen" @update:open="closeSectionSettings" :section-id="headerFooterSectionId" :setup="activeSectionSetup" :section-options="sectionOptions" @apply="applySectionSettings" @select-section="selectSection" />
          </aside>
          <aside v-else-if="commentsPanelOpen" class="document-comments-dock" :aria-label="createRibbonTranslator(officeLocale, 'doc')('doc.comments.title', 'Comments')">
            <DocumentCommentsPanel :key="permissionContext.userId" :create-focus-request="commentDraftSelection ? commentFocusRequest : undefined"
              :comments="visibleComments"
              :current-user-id="permissionContext.userId"
              :can-comment="canComment"
              :can-create="canSubmitComment"
              :can-start-create="canCreateComment"
              :deletable-comment-ids="deletableCommentIds"
              :selected-comment-id="activeCommentId"
              :on-create-comment="createComment"
              :on-reply-comment="replyToComment"
              :on-edit-comment="editComment"
              @delete="removeComment"
              @delete-message="removeCommentMessage"
              @resolve="resolveComment"
              @select="selectComment"
              @add="startAddComment"
              @close="toggleCommentsPanel"
            />
          </aside>
        </SplitterPanel>
      </Splitter>
      <WorkbenchUIPart part="custom-right" :unit-id="model.id" />
    </main>
    <OfficeAnchoredEmbedding v-if="studio && model.id" :studio="studio" :unit-id="model.id"
      :anchor="documentEmbedding" @close="closeDocumentEmbedding" />
    <WorkbenchUIPart part="footer" :unit-id="model.id" />
    <WorkbenchUIPart part="custom-footer" :unit-id="model.id" />
    <DocumentFooter v-if="chrome.footer && canViewDocument" :get-zoom-owner="() => zoomOwner" :active-page="activePageIndex"
      :current-page="!blockHostInspection && footerLayoutPublication?.layout && layoutSource === model ? footerCurrentPage : null"
      :page-count="footerLayoutPublication?.complete ? pages.length : undefined"
      :page-navigation-disabled="!inputStateActive || documentInputComposing || !canViewDocument || !!blockHostInspection || !footerLayoutPublication?.complete || layoutSource !== model || footerCurrentPage === null"
      :show-pages="pageMode === 'traditional'" :viewing-selection="!!footerSelection" :locale="footerLocale" :region="officeRegion" :direction="officeDirection" :translate="t" :layout-pending="footerLayoutPublication?.pending"
      :layout-progress="footerLayoutPublication?.progress"
      :document-statistics="footerDocumentStatistics" :selection-statistics="footerSelectionStatistics" :physical-statistics="footerPhysicalStatistics"
      :statistics-pending="footerDocumentStatisticsPending || footerSelectionStatisticsPending" :zoom="zoom" :zoom-disabled="zoomDisabled"
      :modified="model.modified" :focus-mode="isFocusMode" :focus-disabled="focusToggleDisabled" @statistics-open="footerStatisticsOpen = $event"
      @navigate="movePage" @zoom="setZoom" @exit-focus="onRibbonExecute(DOCUMENT_WORKBENCH_UI_COMMANDS.focus, { value: false })" />
    <DocumentBookmarkDialog :open="bookmarkPanelOpen" :items="bookmarkItems" :editable-ids="bookmarkEditableIds" :can-add="bookmarkSelectionState.available"
      :disabled="!bookmarkPanelCurrent" :error="bookmarkPanelError" :locale="officeLocale.replaceAll('_', '-')" :include-hidden="bookmarkIncludeHidden"
      @update:open="setBookmarkPanelOpen" @update:include-hidden="bookmarkIncludeHidden = $event" @action="onBookmarkAction" @composing="bookmarkPanelComposing = $event" @closed="onBookmarkPanelClosed" />
    <div v-if="notice" class="document-notice" role="status"><span>{{ notice }}</span><Tooltip title="关闭提示"><Button type="text" aria-label="关闭提示" @click="notice = ''"><X :size="14" /></Button></Tooltip></div>
    <Dropdown v-if="noteTableContext" :key="`note:${noteTableContext.left}:${noteTableContext.top}`" :open="true" :trigger="['click']" :auto-focus="true" placement="bottomLeft" destroy-on-hidden
      @open-change="(value, info) => { if (!value && info.source !== 'menu') noteTableContext = undefined }">
      <span class="document-context-anchor" :style="{ left: `${noteTableContext.left}px`, top: `${noteTableContext.top}px` }" aria-hidden="true" tabindex="-1" />
      <template #popupRender>
        <div ref="documentContextPopup" class="document-context-menu" aria-label="注释表格菜单" @pointerdown.stop @contextmenu.prevent
          @keydown.esc.stop.prevent="noteTableContext = undefined; canvasRef?.focus()">
          <Menu class="office-command-menu" mode="vertical" :get-popup-container="documentContextPopupContainer" :selectable="false" :items="noteTableMenuItems" @click="selectNoteTableMenuItem" />
        </div>
      </template>
    </Dropdown>
    <Dropdown v-if="documentContextMenu" :key="`${documentContextMenu.left}:${documentContextMenu.top}`" :open="true" :trigger="['click']" :auto-focus="true" placement="bottomLeft" destroy-on-hidden
      @open-change="(value, info) => { if (!value && info.source !== 'menu') documentContextMenu = undefined }">
      <span class="document-context-anchor" :style="{ left: `${documentContextMenu.left}px`, top: `${documentContextMenu.top}px` }" aria-hidden="true"
        tabindex="-1" @focus="canvasRef?.focus()" />
      <template #popupRender>
        <div ref="documentContextPopup" class="document-context-menu" :style="{ maxHeight: `calc(${documentContextMenu.menuHeight}px - 32px)` }" :aria-label="createRibbonTranslator(officeLocale, 'doc')('doc.context.menu-label', 'Document context menu')"
          @pointerdown.stop @contextmenu.prevent @keydown.esc.stop.prevent="documentContextMenu = undefined; canvasRef?.focus()">
          <DocumentListMarkerMenu v-if="listMarkerMenu" v-bind="listMarkerMenu" :disabled="editingDisabled || paragraphFormattingDisabled"
            :hidden="listMarkerCommandHidden" :locked="listMarkerCommandLocked" @execute="executeListMarker" @scope="updateListMarkerScope" @close="closeListMarkerMenu" />
          <Menu v-else class="office-command-menu" mode="vertical" style="max-height: inherit"
            :get-popup-container="documentContextPopupContainer" :selectable="false" :items="documentContextMenuItems" @click="selectDocumentContextMenuItem" />
        </div>
      </template>
    </Dropdown>
    <DocumentSignatureFormDialog v-if="signatureReplacement" v-model:open="modalOpen" :disabled="!pictureReplacementState.available" :compute-client-factory="documentComputeClientFactory"
      :library="signatureLibrary" :user-id="liveDocumentApi?.getCurrentUserId() ?? permissionUserId"
      :can-clear="!selectedContentControl?.showingPlaceholder" :fonts="documentFontList.families" :error="modalError"
      :is-current="() => !!pictureReplacementRequest && pictureRequestCurrent(pictureReplacementRequest)" :apply="replaceSelectedPicture" :after-close="onInsertModalClosed" />
    <Modal v-else v-model:open="modalOpen" :title="modalTitle" ok-text="确定" cancel-text="取消" :width="440" destroy-on-hidden
      :focus-trigger-after-close="modalKind === 'image' && !pictureReplacementRequest"
      :keyboard="!insertModalComposing" :closable="{ afterClose: onInsertModalClosed, disabled: insertModalComposing }" :mask-closable="!insertModalComposing" :cancel-button-props="{ disabled: insertModalComposing }"
      :confirm-loading="pictureImageBusy" :ok-button-props="{ disabled: insertModalComposing || pictureImageBusy || !insertModalAvailable }" @ok="confirmModal">
      <Form layout="vertical" class="insert-form" :model="insertModalFormModel" :disabled="pictureImageBusy || !insertModalAvailable" @submit.prevent @compositionstart="insertModalComposing = true" @compositionend="insertModalComposing = false">
        <FormItem v-if="modalKind === 'link' && hyperlinkDialog?.link" name="label" :html-for="`${insertModalFormId}-label`" :label="t('document.hyperlink.label', '显示文字')"><Input :id="`${insertModalFormId}-label`" v-model:value="modalLabel" :disabled="!insertModalAvailable" @press-enter="confirmModal" /></FormItem>
        <FormItem name="value" :html-for="`${insertModalFormId}-value`" :label="modalKind === 'image' ? '图片地址' : t('document.hyperlink.address', '链接地址')"><Input :id="`${insertModalFormId}-value`" v-model:value="modalValue" placeholder="https://" allow-clear :disabled="pictureImageBusy || !insertModalAvailable" @press-enter="confirmModal" @compositionstart="insertModalComposing = true" @compositionend="insertModalComposing = false" /></FormItem>
        <FormItem v-if="modalKind === 'image'" label="本地图片"><Upload accept="image/png,image/jpeg,image/gif,image/webp,image/bmp" :show-upload-list="false" :before-upload="beforeImageUpload" :disabled="pictureImageBusy || !pictureReplacementState.available">
          <Button type="primary" :disabled="pictureImageBusy || !pictureReplacementState.available"><FileUp :size="15" />选择本地图片</Button>
        </Upload></FormItem>
      </Form>
      <Alert v-if="modalError" type="error" show-icon :message="modalError" role="alert" class="insert-error" />
      <template v-if="modalKind === 'link'" #footer>
        <Button v-if="hyperlinkDialog?.link" :disabled="insertModalComposing || !insertModalAvailable" @click="removeHyperlink">{{ t('document.hyperlink.remove', '移除链接') }}</Button>
        <Button :disabled="insertModalComposing" @click="modalOpen = false">{{ t('common.cancel', '取消') }}</Button>
        <Button type="primary" :disabled="insertModalComposing || !insertModalAvailable" @click="confirmModal">{{ t('common.apply', '应用') }}</Button>
      </template>
    </Modal>
    <DocumentReviewPanel ref="documentReviewPanel" :open="documentReviewOpen" @update:open="open => { if (!open) requestWorkbenchUiCommand(DOCUMENT_WORKBENCH_UI_COMMANDS.review, { value: false }) }" :document-api="liveDocumentApi"
      :model-revision="documentReviewRevision" :user-id="permissionContext.userId ?? 'local-user'" :read-only="documentReviewReadOnly"
      :navigation-disabled="documentReviewDisabled || legacyStoryActive" :selection="legacyStoryActive ? undefined : selection" :host="editingHost"
      @navigate="(next, host) => activateSearchSelection(next, host, !!host)" @closed="reviewPanelClosed" @composing="documentReviewPanelComposing = $event" />
    <DocumentSpellingPanel v-model:open="spellingOpen" v-bind="spellingPanelProps" v-on="spellingPanelEvents" />
    <DocumentMailMergePanel ref="mailMergePanel" :open="mailMergeOpen" :document-api="liveDocumentApi" :selection="mailMergeSelection" :host="mailMergeHost"
      :read-only="mailMergeReadOnly" :close-disabled="documentCommandLocked(DOCUMENT_WORKBENCH_UI_COMMANDS.mailMerge) || documentInputComposing"
      :after-close="mailMerge.closed" :output-busy="mailMergeBusy" :output-progress="mailMergeProgress"
      :output-error="mailMergeError" :downloads="mailMergeDownloads"
      @update:open="open => { if (!open) requestWorkbenchUiCommand(DOCUMENT_WORKBENCH_UI_COMMANDS.mailMerge, { value: false }) }"
      @saved="mailMerge.saved" @inserted="mailMerge.inserted" @preview="mailMerge.preview" @output="mailMerge.output"
      @cancel-output="mailMerge.cancelOutput" @download="mailMerge.download" @composing="mailMergePanelComposing=$event" @error="notify" />
    <Modal :open="!!mailMergePreview" title="邮件合并预览" :width="1000" :footer="null" destroy-on-hidden @cancel="mailMerge.closePreview">
      <div v-if="mailMergePreview && mailMergePreviewSelection" style="height: 70vh; overflow: auto">
        <DocumentCanvasViewport :model="mailMergePreview" :selection="mailMergePreviewSelection" :zoom="100" :stories-enabled="true"
          :permission-context="{ documentId: mailMergePreview.id ?? permissionContext.documentId, userId: permissionContext.userId, readOnly: true }" />
      </div>
    </Modal>
    <DocumentChartPanel :open="chartPanelOpen" :chart="chartDraft" :unit-id="model.id" :compute-client-factory="documentComputeClientFactory" :parser-factory="documentChartParserFactory" :writer-factory="documentChartWriterFactory"
      :link-reader="props.chartLinkReader"
      :route="chartEditor.route.value" :shared-data="chartEditor.sharedData.value" :get-container="documentChartDialogContainer"
      :inserting="chartInserting" :disabled="chartEditorDisabled" :data-preparing="chartEditor.preparingData.value" :error="chartError" :user-id="permissionContext.userId"
      :locale="officeLocale" :region="officeRegion" :direction="officeDirection" :theme-service="workbenchThemeService" :ribbon-variant="ribbonVariant"
      :assert-grid-access="chartEditor.assertGridAccess" @apply="applyChartEditor" @remove="removeChartEditor" @close="closeChartEditor" @closed="closedChartEditor" />
    <DocumentShapePanels :editor="shapeEditor" />
    <DocumentImagePanel :open="imagePanelOpen" :mode="imagePanelMode" :image="imagePanelImage" :editor-key="imagePanelKey" :busy="imagePanelBusy" :error="imagePanelError" :read-only="imagePanelReadOnly"
      @update:open="value => { if (!value) closeImageEditor() }" @apply="applyImageEditor" @source="chooseImageEditor" @closed="closedImageEditor" @composing="value => imagePanelComposing = value" />
    <DocumentWatermarkDialog :request="watermarkRequest" :busy="watermarkBusy" :error="watermarkError"
      :readonly-reason="watermarkReadonlyReason" @apply="applyWatermarkEditor" @cancel="cancelWatermarkEditor" @closed="closedWatermarkEditor" />
    <DocumentPrintDialog :request="printRequest" :busy="printBusy" :error="printError" :progress="printProgress"
      :readonly-reason="printReadonlyReason" @print="printDocumentEditor" @cancel="cancelPrintEditor" @closed="closedPrintEditor" />
    <DocumentContentControlPanel :open="contentControlPanelOpen" :selected-control-id="contentControlPropertiesTarget?.controlId"
      :document-api="contentControlPropertiesTarget?.target.api" :input-target="contentControlPropertiesTarget?.target"
      :glossary-entries="contentControlGlossary"
      :is-current="contentControlPropertiesCurrent" :after-close="focusAfterContentControlProperties"
      :read-only="!canEditContextSelection || legacyStoryActive || contentControlPropertiesStale"
      :stale="canEditContextSelection && contentControlPropertiesStale" @update:open="open => { if (!open) closeContentControlProperties() }"
      @saved="afterSaveContentControlProperties" @error="notify" />
    <DocumentTableInsertDialog v-model:open="tableInsertOpen" :disabled="tableInsertionDisabled" @insert="insertTableFromDialog" />
    <DocumentTablePropertiesDialog v-if="tableProperties" :open="tableProperties.open" :model="editingModel"
      :note-table="tableProperties.noteTarget?.focus.tableSelection" :selection="tableProperties.noteTarget ? undefined : selection" :permission="permissionContext"
      :table-id="tableProperties.tableId" :range="tableProperties.range" :kind="tableProperties.kind" :type="tableProperties.type" :composing="tableRibbonContext.composing"
      :stale="tableProperties.noteTarget ? !tableProperties.noteTarget.current() : !!tableProperties.target && !structureTargetCurrent(tableProperties.target)" :disabled-commands="tableRibbonContext.disabledCommands"
      :layout="editingLayoutSource === model ? editingLayout : undefined"
      @update:open="open => setTablePropertiesOpen(open)" @submit="applyTableProperties" @closed="closeTableProperties" />
    <DocumentPageSettings :open="pageSettingsOpen" :page="model.page" :mode="pageMode" :disabled="pageSettingsDisabled" :error="pageSettingsError"
      :document-id="model.id" :history-generation="fieldOpenHistoryGeneration" @update:open="setPageSettingsOpen" @apply="applyPageSetup" @closed="onPageSettingsClosed" />
    <DocumentHeaderFooterPanel :position-locked="documentCommandLocked('doc.command.set-section-setup')" v-model:open="headerFooterPanelOpen" :model="model" :section-id="headerFooterSectionId" :setup="activeSectionSetup" :read-only="!canEditHeaderFooterSection" :editable-stories="editableHeaderFooterStories" @apply="applyHeaderFooter" @position="applyHeaderFooterPosition" @insert-page-field="insertPageField" @closed="canvasRef?.focus()" />
    <DocumentCodeBlockPanel v-model:open="codeBlockPanelOpen" :initial="codeDialogData" :initial-focus="codeDialogFocus" @apply="applyCodeBlock" @composition-change="value => codeDialogComposing = value" @closed="closeStructureDialog(codeDialogTarget)" />
    <DocumentStructuredBlockPanel v-if="structureDialog" :open="structureDialog.open" :kind="structureDialog.kind" :block="structureDialog.block"
      :read-only="!structureDialog.open || !canEditContextSelection || !structureTargetCurrent(structureDialog.target)" @submit="applyStructurePanel" @command="executeStructurePanelCommand"
      @update:open="open => { if (structureDialog) structureDialog = { ...structureDialog, open } }" @closed="closeStructureDialog(structureDialog?.target)" />
    <DocumentLatexPanel ref="latexPanelRef" :host="workbenchRef" :open="latexPanelOpen" :initial="latexDialogData" :initial-source="latexDialogSource" :editor-key="latexEditorKey" :compact="workbenchWidth <= 640" :readonly="latexReadOnly"
      :error="latexError || (latexPanelOpen && !latexTargetCurrent ? t('document.latex.stale') : '')"
      @update:open="closeLatexPanel" @apply="applyLatexFormula" @template-request="templateId => requestLatexTemplate({ templateId })"
      @composition-change="value => latexComposing = value" @draft-change="latexError = ''" @closed="onLatexPanelClosed" />
    <DocumentNotesPanel :open="notesPanelOpen" :model="model" :labels="layoutSource === model ? Object.fromEntries([...(layout.noteLabels ?? [])].map(([id, value]) => [id, value.label])) : undefined" :permission="permissionContext" :disabled="documentInputComposing"
      :can-move-to-caret="noteInsertState.available && selectionCollapsed(selection)" :error="notesError" @update:open="setNotesPanelOpen"
      @closed="onNotesPanelClosed" @apply="applyNotes" @remove="removeNote" @move="moveNoteToCaret" @navigate="navigateToNote" @edit="openNoteCanvas" />
    <DocumentFontsPanel v-model:open="fontsPanelOpen" :model="model" :disabled="fontAssetsDisabled" @apply="applyFontAsset" @remove="removeFontAsset" @closed="onFontsPanelClosed" />
    <DocumentNoteSettingsDialog v-if="noteSettings" :open="noteSettings.open" :model="model" :kind="noteSettings.kind" :section-id="noteSettings.sectionId" :selection="noteSettings.selection"
      :permission="permissionContext" :disabled="documentInputComposing" :insert-disabled="!!editingHost || legacyStoryActive" :error="notesError"
      @update:open="setNoteSettingsOpen" @submit="applyNoteSettings" @inspect="openBlockHostInspection" @closed="onNoteSettingsClosed" />
    <DocumentPermissionPanel :open="permissionPanelOpen" :rules="model.permissionRules ?? []" :targets="permissionTargets" :read-only="!canManagePermissionRules" @update:open="permissionPanelOpen = $event" @save="savePermissionRules" />
    <DocumentTableOfContentsDialog
      :open="tocDialog.open"
      :mode="tocDialog.mode"
      :options="tocDialogOptions"
      :update-mode="tocDialog.updateMode"
      :update-states="selectedTocActionStates"
      :disabled="tocDialogDisabled" :error="tocDialogError"
      @update:open="setTocDialogOpen" @closed="onTocDialogClosed"
      @apply="applyTocDialog"
    />
    <WorkbenchUIPart part="floating" :unit-id="model.id" />
    <WorkbenchExtensionHost v-if="menuExtensions && model.id" :unit-id="model.id" />
  </section>
  </ConfigProvider>
</template>

<style scoped>
.document-workbench { position: relative; min-width: 0; height: 100%; min-height: 0; flex: 1; display: flex; flex-direction: column; overflow: hidden; color: var(--document-text); background: var(--document-background); font: var(--document-font-size)/var(--document-line-height) var(--document-font-family); }
.document-header { flex: 0 0 44px; display: flex; align-items: center; gap: 8px; min-width: 0; padding: 0 12px; border-bottom: 1px solid var(--document-secondary-border); background: var(--document-surface); }
.document-mark { flex-shrink: 0; color: var(--document-primary); }
.document-name { min-width: 60px; flex: 1; }
.document-header :deep(.ant-btn) { display: inline-flex; align-items: center; justify-content: center; gap: 6px; height: 28px; }
.document-ribbon { flex-shrink: 0; }
.editor-workspace { position: relative; min-width: 0; min-height: 0; flex: 1; display: flex; overflow: hidden; }
.document-editor-splitter { flex: 1; min-width: 0; min-height: 0; height: 100%; }
.document-editor-splitter :deep(.document-canvas-panel) { display: flex; min-height: 0; }
.document-editor-splitter :deep(.document-canvas-viewport) { background: var(--document-background); }
.document-settings-dock, .document-comments-dock { z-index: 30; width: 100%; height: 100%; min-height: 0; border-inline-start: 1px solid var(--document-secondary-border); background: var(--document-surface); }
.find-replace-toolbar { position: absolute; z-index: 30; top: calc(100% - 1px); inset-inline-end: 8px; width: min(620px, calc(100vw - 24px)); display: flex; flex-direction: column; gap: 6px; padding: 8px; border: 1px solid var(--document-border); border-radius: 4px; background: var(--document-surface); box-shadow: var(--document-shadow); }
.document-notice { position: absolute; z-index: 40; bottom: 44px; inset-inline: 12px; display: flex; align-items: center; justify-content: space-between; gap: 10px; padding: 8px 12px; border: 1px solid var(--document-info-border); border-radius: 4px; color: var(--document-info-text); background: var(--document-info-background); font-size: 12px; box-shadow: var(--document-shadow); }
.document-notice :deep(.ant-btn) { display: grid; place-items: center; padding: 0; color: inherit; }
.document-context-anchor { position: absolute; width: 1px; height: 1px; pointer-events: none; }
.document-context-menu { position: relative; width: max-content; min-width: min(230px, calc(100vw - 32px)); max-width: calc(100vw - 32px); border-radius: 4px; }
.document-note-editing { display: flex; align-items: center; justify-content: space-between; gap: 12px; padding: 6px 12px; border-block-end: 1px solid var(--document-border); color: var(--document-text); background: var(--document-surface); }
.insert-form { display: flex; flex-direction: column; gap: 16px; padding: 12px 0; }
.insert-form :deep(.ant-form-item) { margin-bottom: 0; }
@media (max-width: 650px) { .find-replace-toolbar { inset-inline-end: 4px; width: calc(100vw - 16px); } .document-header { padding: 0 6px; } }
@media print { .document-header, .document-ribbon, .document-notice, :deep(.document-outline), :deep(.document-statusbar) { display: none !important; } .document-workbench, .editor-workspace { height: auto; overflow: visible; background: #fff; } }
</style>
