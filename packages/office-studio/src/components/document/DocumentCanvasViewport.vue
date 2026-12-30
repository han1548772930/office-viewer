<script setup lang="ts">
import { DocBlockType, DocDrawingKind, DocHostKind, DocInputKind, DocNoteKind, DocWrapStyle } from '../../domain/document-kinds'
import { selectDocumentListMarker, type DocumentListMarkerSelection } from '../../features/document/commands/document-commands'
import type { DocumentListMarkerMode, DocumentListRangeRequest } from '../../features/document/commands/document-list-marker' 
import { hitDocumentListMarker } from '../../features/document/layout/document-list-marker-hit' 
import { attachDocumentTablePanel, type DocumentTablePanelSurface } from './document-table-panel-viewport'
import { documentTablePanelScroll } from '../../features/document/layout/document-table-panel'
import type { DocumentSpellingMatch } from '../../features/document/spelling/document-spelling-model'
import { computed, nextTick, onActivated, onDeactivated, onMounted, onUnmounted, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Popover, Tooltip, theme, TextArea } from 'antdv-next'
import type { DocumentModel } from '../../domain/model'
import { DOCUMENT_TABLE_VIEWPORT_COMMANDS, bindDocumentTableViewport, documentTableViewportChange, type DocumentTableViewportCommandId, type DocumentTableUiInput } from '../../api/document-table-ui-commands'
import type { OfficeStudio } from '../../api/office-studio'
import type { OfficeFontList } from '../../platform/ribbon/ribbon-fonts'
import type { ComputeClientOptions } from '../../compute/client'
import type { ChartThemeRegistry } from '../../features/charts/chart-theme-registry'
import { useWorkbenchThemeColorTokens } from '../../platform/workbench-theme-colors'
import { readOfficeEmbeddedDocBlock } from '../../features/collaboration/office-server-embedding'
import { officeEmbedClientPoint } from '../../features/embedding/office-embed-client-point'
import type { DrawCommand, RenderSurface } from '../../rendering/contracts'
import { createRenderSurface } from '../../rendering/createRenderSurface'
import { interactionTint } from '../../rendering/interaction-colors'
import { blockAtPoint, documentTabCommand, graphemeOffsets, type DocumentCommand } from '../../features/document/commands/document-commands'
import { applyDocumentEditorCommand } from '../../api/document-editor-commands'
import { caretRect, createTextMeasurer, documentPhysicalLineNavigation, documentVisualHorizontalNavigation, documentStoryCaretRect, documentStoryLayoutLines, emptyLayout, hitTestDocument, hitTestDocumentStory, lineForPoint, type DocumentLayout } from '../../features/document/layout/document-layout'
import { cloneDocument, textTargets, collapsedSelection, orderedSelection, runText, runsForTarget, sameTarget, selectionCollapsed, type DocumentPoint, type DocumentSelection, type RunPatch, type TextTarget } from '../../features/document/model/document-model'
import { documentNextWordBoundaryOffset, documentWordBoundaryAt } from '../../features/document/model/document-word-boundary'
import { documentSelectionForContextMenu } from '../../features/document/model/document-selection'
import { isDocumentClipboardImageType, type DocumentClipboardData, type DocumentPasteMode } from '../../features/document/services/document-clipboard'
import { sceneFromDocument, sceneOffset, type DocumentSceneInteractionTheme, type DocumentViewport } from '../../features/document/rendering/document-scene'
import type { OfficePresenceMember } from '../../features/collaboration/office-presence-value'
import { documentPageAtPoint, documentRectScrollOffset, documentViewportLocation, zoomedDocumentScrollOffset, type DocumentScrollOffset, type DocumentViewportLocation } from '../../features/document/layout/document-viewport'
import { projectDocumentPagePresentation } from '../../features/document/layout/document-page-presentation'
import { calcDocumentFitToWidthScale, documentFitHorizontalScrollbarEnabled, documentHorizontalSceneExtent, normalizeDocumentFitToWidthOptions,
  resolveDocumentFitBaseWidth, resolveDocumentFitContainer, resolveDocumentFitPaddingX, resolveDocumentViewScale,
  type DocumentFitToWidthOptions } from '../../features/document/layout/document-view-scale'
import type { DocumentPageLayoutType, LayoutRect } from '../../features/document/layout/document-layout-types'
import { codeBlockData } from '../../features/document/code-blocks/code-blocks.ts'
import { documentStructuredBlockAtSelection } from '../../features/document/commands/document-structure-commands'
import { clampDocumentCodeScrollOffsets, documentCodeCaretScrollOffset, documentCodeScrollRegions, projectDocumentCodeScroll } from '../../features/document/layout/document-code-scroll'
import { captureDocumentStructuredCanvasTarget, documentStructuredCanvasTargetCurrent, type DocumentStructuredCanvasTarget, type DocumentStructuredCanvasCommandRequest, type DocumentStructuredCanvasOperationRequest } from '../../features/document/controllers/document-structured-canvas'
import { documentLatexCanvasRequestCurrent, type DocumentLatexCanvasEditRequest } from '../../features/document/controllers/document-latex-canvas'
import { documentLatexDragAnchor, hitTestDocumentLatex, type DocumentLatexHit } from '../../features/document/layout/document-latex-hit'
import DocumentStructuredOverlay from './DocumentStructuredOverlay.vue'
import DocumentAccessibilityMirror from './DocumentAccessibilityMirror.vue'
import { useDocumentFreehand } from './use-document-freehand'
import type { FreehandStyle, FreehandTool } from '../../features/drawing-groups/freehand-stroke'
import { documentLayoutShapes } from '../../features/document/layout/document-shape-layout'
import { createDocumentAccessibilityOwnerId, documentAccessibilityState, documentAccessibleParagraphPoint } from '../../features/document/accessibility/document-accessibility'
import DocumentEmbeddingOverlay from './DocumentEmbeddingOverlay.vue'
import type { DocumentEmbeddedLayoutFrame } from '../../features/document/layout/document-embedded-layout'
import { documentTocHeadingPoint } from '../../features/document/toc/document-toc'
import type { DocumentTocLayoutPublication } from '../../features/document/toc/document-toc-pagination'
import { documentHyperlinkForSelection } from '../../features/document/services/document-hyperlinks'
import { documentPublicBodyIndex } from '../../api/document-public-body'
import type { DocumentCanvasHyperlinkInfo, DocumentHyperlinkPopupAction } from '../../features/document/controllers/document-hyperlink-popup'
import DocumentHyperlinkInfoPopup from './DocumentHyperlinkInfoPopup.vue'
import { documentSegmentIdForHost } from '../../api/document-segments'
import type { StoryLocation } from '../../features/document/services/story-editor'
import { documentFormattingWordRange } from '../../features/document/services/document-format-painter'
import type { DocumentNoteTableFocus, DocumentNoteObjectFocus, DocumentInputSession, DocumentStoryInputCommit } from '../../features/document/model/document-input-session'
import { documentInputLocation, sameDocumentInputLocation, sameDocumentNoteTableFocus } from '../../features/document/model/document-input-session'
import type { DocumentStoryRange } from '../../features/document/model/document-story'
import { useDocumentStoryInput } from './use-document-story-input'
import { cloneDocumentSelection, sameDocumentTableViewSelection } from '../../features/document/model/document-table-selection'
import { documentTableControlTarget } from '../../features/document/layout/document-table-controls'
import { documentTableViewAtHit, documentTableKeyboardDestination, documentTableContextContains, documentTableRangeBetweenHits, documentTableSelectionAtHit, documentTableSelectionFocusCell, documentTableVisibleRect, hitTestDocumentTable, type DocumentTableDragPointer, type DocumentTableGesturePreview, type DocumentTableHit } from '../../features/document/layout/document-table-interaction'
import { sameDocumentTableViewSelection as samePhysicalSelectionView } from '../../features/document/model/document-table-selection'
import { navigateDocumentTableView, navigateDocumentTableSelection, type DocumentTableKeyboardCursor } from '../../features/document/model/document-table-navigation'
import { captureNoteHeaderGesture, documentNoteTableOverlayKey, documentNoteTablePanelSlice } from '../../features/document/controllers/document-note-table-touch'
import { isDocumentNoteTableCommand } from '../../features/document/commands/table-command-types'
import { documentTableCommandState } from '../../features/document/commands/table-commands'
import { assertDocumentTextSelectionEditable } from '../../features/document/services/document-text-formatting'
import { permissionTargetsForBlock, permissionTargetsForSelection, resolveDocumentPermission, type DocumentPermissionContext } from '../../features/document/permissions/document-permissions'
import DocumentTableOverlay from './DocumentTableOverlay.vue'
import { createNoteTableDrag, createNoteTableTouch, rebindNoteTableSlice } from '../../features/document/controllers/document-note-table-touch'
import { createDocumentTableTouchController } from './document-table-touch-controller'
import { hitTestDocumentTableTouch, documentTableTouchWindowAt, documentTableTouchDoubleClick } from '../../features/document/layout/document-table-touch-hit'
import { createDocumentTableScrollController } from './document-table-scroll-controller'
import { documentTableViewports, projectDocumentStoryTableViewports, projectDocumentTableViewports, documentTableCaretOffsets, documentTableDragOffset, documentTableColumnTarget, documentTableColumnOffsets, reconcileDocumentTableOffsets } from '../../features/document/layout/document-table-viewport'
import { documentTableTouchKey, documentTableTouchSlice } from '../../features/document/layout/document-table-touch-slice'
import { documentTableSelectionFrame, usesCompactTableTools } from '../../features/document/layout/document-table-touch'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../../features/document/model/document-block-host'
import { documentModelForBlockHost, documentModelForInspectionBlockHost } from '../../features/document/services/document-block-host'
import { documentLayoutForBlockHost } from '../../features/document/layout/document-auxiliary-layout'
import { layoutDocumentBlockHostInspection } from '../../features/document/layout/document-block-host-inspection'
import DocumentContentControlOverlay from './DocumentContentControlOverlay.vue'
import { documentContentControlGeometry, type DocumentContentControlHighlightTarget } from '../../features/document/layout/content-control-geometry'
import { appendDocumentContentControlScene, documentContentControlHoverTarget } from '../../features/document/rendering/content-control-scene'
import { documentContentControlForHighlight, selectedDocumentContentControlForSelection } from '../../features/document/services/content-controls'
import { canInputDocumentProtectedFormText } from '../../features/document/services/document-protected-form-input'
import { nativeDocumentProtectionAllows } from '../../features/document/model/document-review-protection'
import { contentControlValueCommandState } from '../../features/document/commands/content-control-command-state'
import type { DocumentContentControlCommandRequest, DocumentContentControlPopupMode, DocumentContentControlSelectionRequest } from '../../features/document/commands/content-control-command-types'
import { captureDocumentContentControlFocusToken, documentContentControlFocusCurrent, documentContentControlFocusTokenMatchesRequest, type DocumentContentControlFocusToken } from '../../features/document/controllers/content-control-interaction'
import { documentContentControlCommandIsTextInput, documentContentControlCommandUsesWholeCellInput, prepareDocumentContentControlTextInputSelection } from '../../features/document/services/content-control-editing'
import { documentDrawingEffectiveProperties } from '../../features/document/shapes/document-drawing-state'
import { documentLayoutCharts } from '../../features/document/layout/document-chart-layout'
import { documentDrawingCoversNote } from '../../features/document/controllers/document-note-drawing-hit'
import { activeDocumentNoteFragment, documentNoteControlAtPoint, documentNoteFragmentAtPoint, hitTestDocumentNoteDecoration, hitTestDocumentNoteGlyph, hitTestDocumentNoteRegion, type DocumentNoteGlyphHit } from '../../features/document/layout/document-note-hit'
import { documentNoteArrivalCurrent, documentNoteCanvasRequestCurrent, documentNotePreview, type DocumentNoteCanvasNavigationRequest, type DocumentNotePreview } from '../../features/document/controllers/document-note-canvas'
import { documentImageEntries } from '../../features/document/images/document-image-model'
import { assertDocumentImageEditable, type DocumentImageCommand } from '../../features/document/commands/document-image-commands'
import { documentImageBatchMembers, assertDocumentImageBatchMembers, documentImageBatchBounds, type DocumentImageAlign } from '../../features/document/images/document-image-batch'
import type { DocumentImageArrange } from '../../features/document/images/document-image-model'
import { permissionTargetsForImage } from '../../features/document/permissions/document-permissions'
import { captureDocumentImageCanvasTarget, documentImageCanvasTargetCurrent, documentImageCanvasCommandMatchesTarget, documentImageAtPoint, documentImageGestureResult, documentImageBatchGestureResult,
  type DocumentImageCanvasTarget, type DocumentImageCanvasCommandRequest, type DocumentImageCanvasOperationRequest, type DocumentImageGesture, type DocumentImageGestureResult, type DocumentImageBatchGesture, type DocumentImageBatchGestureResult } from '../../features/document/controllers/document-image-canvas'
import DocumentImageOverlay from './DocumentImageOverlay.vue'
import { officeOleCarriers } from '../../features/attachments/office-ole-carriers'
import { OFFICE_OLE_COMMANDS } from '../../features/attachments/office-ole-commands'
import { officeOleFor } from '../../features/attachments/office-ole-runtime'
import OfficeOleDocumentOverlay from '../../features/attachments/OfficeOleDocumentOverlay.vue'
import DocumentHeadingCollapseOverlay from './DocumentHeadingCollapseOverlay.vue'
import DocumentPasteOptions from './DocumentPasteOptions.vue'
import { documentHeadingVisibility, normalizeDocumentHeadingSelection, visibleDocumentTextTargets, type DocumentHeadingVisibility } from '../../features/document/headings/heading-collapse'
import type { SheetWatermarkModel, SheetWatermarkUser } from '../../domain/sheet-watermark'
import { appendDocumentWatermarkScene } from '../../features/document/rendering/document-watermark-scene'
import { documentRevisionMarkers } from '../../features/document/rendering/document-revision-markers'
import { useDocumentWatermarkCanvas } from './use-document-watermark-canvas'
import { useDocumentAuthorWatermark } from './use-document-author-watermark'
import { useDocumentShapeRaster } from './use-document-shape-raster'
import { useDocumentChartRender } from './use-document-chart-render'
import { useDocumentChartHover } from './use-document-chart-hover'
import { assertDocumentShapeEditable, type DocumentShapeCommand } from '../../features/document/commands/document-shape-commands'
import DocumentShapeOverlay from './DocumentShapeOverlay.vue'
import { documentShapeWrapPlacement } from './document-shape-ribbon'
import DocumentDrawingOverlay from './DocumentDrawingOverlay.vue'
import {captureDocumentDrawingInstances,documentDrawingCanvasObjects,documentDrawingAtPoint,documentDrawingHandleCursor,documentDrawingSelectionInstances,type DocumentDrawingAffinity,documentDrawingSelectedObjects,documentDrawingGroupCommand,documentDrawingUngroupCommand,documentDrawingEditable,documentDrawingTransformCommand,documentDrawingCanvasRequest,
  type DocumentCanvasDrawing,type DocumentDrawingCanvasRequest} from '../../features/document/controllers/document-drawing-canvas'
import type {DocumentDrawingRef} from '../../domain/document-shapes'
import {drawingRefKey} from '../../features/drawing-groups/drawing-group-model'
import { documentDrawingKeyAction, documentDrawingNudgeCommand } from '../../features/document/controllers/document-drawing-keyboard'
import { captureDocumentDrawingUiTarget, documentDrawingUiTargetCurrent, type DocumentDrawingUiTarget } from '../../features/document/controllers/document-drawing-interaction'
import {invertDrawingAffine,multiplyDrawingAffine} from '../../domain/drawing-affine'
import {cloneModel} from '../../domain/serialization'
import { documentShapeProjectionForInstance, captureDocumentShapeCanvasTarget, documentShapeAtPoint, documentShapeCanvasControlAt, documentShapeCanvasTargetCurrent, documentShapeGestureCommand, documentShapePointerGeometry,
  type DocumentShapeCanvasTarget, type DocumentShapeCanvasCommandRequest, type DocumentShapeCanvasOperationRequest, type DocumentShapeGesture } from '../../features/document/controllers/document-shape-canvas'
import { DocumentDrawingControlOwner, type DocumentDrawingControlTarget } from '../../features/document/controllers/document-drawing-controls'
import { documentImageFrameGeometry, documentImageInstanceKey } from '../../features/document/layout/document-image-layout'
import type { DrawingAffineGeometry } from '../../domain/drawing-affine'
import { DocumentTextPreparation, type DocumentPreparationProgress, type DocumentTextWorkerFactories } from '../../features/document/layout/document-text-preparation'
import { DocumentFontRegistry } from '../../features/document/fonts/document-font-registry'
import { DocumentGlyphRasterOwner } from '../../features/document/rendering/document-glyph-raster'
import { documentFontSizeShortcut, documentInlineFormatShortcut, documentNonbreakingCharacterShortcut } from '../../features/document/controllers/document-character-shortcuts'
import { createDocumentCaretBlink } from '../../features/document/controllers/document-caret-blink'
import { retainDocumentCaretScene } from '../../features/document/rendering/document-caret-scene'
import { documentScrollbarCommands, type DocumentScrollbarConfig } from '../../features/document/controllers/document-scrollbar'
import { documentUsesTraditionalPagination } from '../../features/document/model/document-paragraph-pagination'
import { documentFooterLocales } from '../../i18n/docs/locales/document-footer'
import type { OfficeLocale } from '../../i18n/regional-settings'
import type { OfficeTranslator } from '../../i18n/office-i18n'
import type { WorkbenchMenuOverride } from '../../platform/ribbon/workbench-menu-registry'
import { useDocumentScrollbar } from './use-document-scrollbar'

const props = defineProps<{ listRangeRequest?: DocumentListRangeRequest; listTextRanges?: readonly DocumentSelection[]; tableInputCleared?: boolean; studio?: OfficeStudio; chartThemes?: ChartThemeRegistry; remotePresence?: readonly OfficePresenceMember[]; model: DocumentModel; headingVisibility?: DocumentHeadingVisibility; selection: DocumentSelection; zoom: number; wheelZoomEnabled?: boolean; scrollbarConfig?: DocumentScrollbarConfig; pageLayoutType?: DocumentPageLayoutType; pageMarginLeft?: number; pageMarginTop?: number; fitToWidth?: DocumentFitToWidthOptions; container?: HTMLElement | string; locale?: string; region?: string; translate?: OfficeTranslator; watermark?: SheetWatermarkModel | null; watermarkUser?: SheetWatermarkUser; watermarkOwner?: object; selectedShapeId?: string; selectedDrawingRefs?:readonly DocumentDrawingRef[]; shapeToolbarVisible?: boolean; selectedImageId?: string; selectedImageIds?: readonly string[]; noteObjectFocus?: DocumentNoteObjectFocus; noteTableFocus?: DocumentNoteTableFocus; host?: DocumentAuxiliaryBlockHost; inspectionHost?: DocumentAuxiliaryBlockHost; activeContentControlId?: string; activeContentControlPopupMode?: DocumentContentControlPopupMode; permissionContext?: DocumentPermissionContext; tableFloatingToolbar?: boolean; tableCommandLocked?: (id: string) => boolean; tableFonts?: OfficeFontList; storiesEnabled?: boolean; story?: StoryLocation; storyValue?: string; storySelection?: { start: number; end: number }; storyReadonly?: boolean; typingMarks?: RunPatch; captureInputSession?: (sourceModel?: DocumentModel) => DocumentInputSession | undefined; searchMatches?: Array<{ host?: DocumentAuxiliaryBlockHost; target: TextTarget; start: number; end: number }>; spellingMatches?: readonly DocumentSpellingMatch[]; hyperlinkInfo?: DocumentCanvasHyperlinkInfo; pasteOptionsMode?: DocumentPasteMode; pasteOptionsBusy?: boolean; freehandTool?: FreehandTool; freehandStyle?: FreehandStyle; chartCommandDisabled?: boolean;
  tableBlockMenuOverride?: (id: string, commandId?: string) => WorkbenchMenuOverride | undefined }>()
const hostReadOnly = computed(() => props.permissionContext?.readOnly === true || props.host?.kind === DocHostKind.Story && props.storyReadonly === true)
const noteDrawingProperties = computed(() => props.model.drawingState ? documentDrawingEffectiveProperties(props.model) : undefined)
const visibleNoteImage = (id: string) => noteDrawingProperties.value?.get('image:' + id)?.visible !== false
const readOnly = computed(() => hostReadOnly.value || !nativeDocumentProtectionAllows(props.model, 'edit'))
const contentControlReadOnly = computed(() => hostReadOnly.value || !nativeDocumentProtectionAllows(props.model, 'fillForm'))
const emit = defineEmits<{
  'note-table-context': [source: DocumentModel, focus: DocumentNoteTableFocus, point: { x: number; y: number }, session?: DocumentInputSession]
  'unresolved-note-table': [source: DocumentModel, focus: DocumentNoteTableFocus, acknowledge: () => void]
  'unresolved-table-input': [source: DocumentModel, selection: DocumentSelection]
  command: [command: DocumentCommand, restoreFocus?: boolean]
  'clipboard-copy': [transfer: DataTransfer, cut: boolean]
  'clipboard-paste': [data: DocumentClipboardData, mode: DocumentPasteMode]
  'change-paste-mode': [mode: DocumentPasteMode]
  'dismiss-paste-options': [restoreFocus?: boolean]
  'structured-command': [request: DocumentStructuredCanvasCommandRequest]
  'structured-operation': [request: DocumentStructuredCanvasOperationRequest]
  'latex-edit': [request: DocumentLatexCanvasEditRequest]
  'image-selection': [target: DocumentImageCanvasTarget | undefined]
  'image-command': [request: DocumentImageCanvasCommandRequest]
  'image-operation': [request: DocumentImageCanvasOperationRequest]
  'shape-selection': [target: DocumentShapeCanvasTarget | undefined]
  'shape-command': [request: DocumentShapeCanvasCommandRequest]
  'shape-operation': [request: DocumentShapeCanvasOperationRequest]
  'drawing-selection':[selection:DocumentDrawingRef[]]
  'drawing-command':[request:DocumentDrawingCanvasRequest]
  'drawing-operation':[object:DocumentCanvasDrawing,target:DocumentDrawingUiTarget]
  'freehand-exit': []
  operation: [id: string, params?: unknown]
  'hyperlink-popup-action': [action: DocumentHyperlinkPopupAction]
  'hyperlink-popup-hold': []
  'hyperlink-hover-end': []
  'open-story': [location: StoryLocation, point?: DocumentPoint]
  'close-story': []
  'edit-story': [value: string, caret: number, marks?: RunPatch, input?: DocumentStoryInputCommit, sourceRange?: { start: number; end: number }]
  'update:story-selection': [range: { start: number; end: number }, preserveInputStyle?: boolean]
  'story-composing': [value: boolean]
  'code-block-exit': [blockId: string]
  'toggle-format': [field: 'bold' | 'italic' | 'underline' | 'strike' | 'subscript' | 'superscript', source?: DocumentModel, story?: DocumentStoryRange]
  'refresh-fields': [source: DocumentModel, story?: DocumentStoryRange, bodySelection?: DocumentSelection]
  'update:selection': [selection: DocumentSelection]
  'selection-committed': []
  'content-control-selection': [request: DocumentContentControlSelectionRequest]
  'content-control-command': [request: DocumentContentControlCommandRequest]
  'content-control-signature': [request: DocumentContentControlSelectionRequest]
  'navigate-to-heading': [headingId: string, offset?: number]
  'note-navigation': [request: DocumentNoteCanvasNavigationRequest]
  'open-embedding': [blockId: string, host?: DocumentAuxiliaryBlockHost]
  'context-menu': [payload: { x: number; y: number; point: DocumentPoint; source?: DocumentModel; story?: DocumentStoryRange; host?: DocumentAuxiliaryBlockHost; noteMarkerId?: string; listMarker?: DocumentListMarkerMode }]
  layout: [layout: DocumentLayout, source: DocumentModel, canvasOwner?: object]
  'layout-state': [publication: DocumentTocLayoutPublication, canvasOwner?: object]
  'active-page': [page: number]
  'viewport-change': [location: DocumentViewportLocation, source?: DocumentModel, canvasOwner?: object]
  'wheel-zoom': [event: WheelEvent]
  undo: []
  redo: []
  save: []
  notify: [message: string]
}>()
const canvasOwner = {}
const { token } = theme.useToken()
const workbenchColors = useWorkbenchThemeColorTokens()
const documentChartTheme = computed(() => ({
  tokenColors: workbenchColors.value, backgroundColor: token.value.colorBgContainer, textColor: token.value.colorText,
  axisColor: token.value.colorTextSecondary, splitLineColor: token.value.colorBorderSecondary,
}))
const viewportStyle = computed(() => ({ '--document-viewport-background': token.value.colorBgLayout }))
const interactionTheme = computed<DocumentSceneInteractionTheme>(() => ({
  background: token.value.colorBgLayout,
  pageBorder: token.value.colorBorderSecondary,
  pageShadow: token.value.colorFillSecondary,
  primary: token.value.colorPrimary,
  handle: token.value.colorBgElevated,
  // Paper retains the author's white background in dark themes; translucent
  // host colors preserve authored text contrast instead of covering it.
  selection: interactionTint(token.value.colorPrimary, 0.22),
  inactiveSelection: interactionTint(token.value.colorPrimary, 0.12),
  caret: token.value.colorPrimary,
  search: interactionTint(token.value.colorWarning, 0.32),
  composing: token.value.colorPrimary,
  error: token.value.colorError,
  placeholderBackground: token.value.colorFillAlter,
  placeholderBorder: token.value.colorBorder,
  placeholderText: token.value.colorTextSecondary,
  fontFamily: token.value.fontFamily,
}))
const viewportContainerRef = ref<HTMLDivElement | null>(null)
const viewportRootRef = ref<HTMLDivElement | null>(null)
const tablePanel = shallowRef<DocumentTablePanelSurface>()
const scrollRef = ref<HTMLDivElement | null>(null)
const hostRef = ref<HTMLDivElement | null>(null)
interface DocumentTextAreaBridgeRef { blur: () => void; nativeElement?: HTMLElement; $el?: Node }
const inputRef = ref<DocumentTextAreaBridgeRef | null>(null)
function bridgeTextArea(bridge: DocumentTextAreaBridgeRef | null | undefined): HTMLTextAreaElement | null {
  // Prefer antdv-next's exposed nativeElement. A component root may be a
  // wrapper or a fragment comment, so $el alone is not a stable input handle.
  for (const element of [bridge?.nativeElement, bridge?.$el]) {
    if (element instanceof HTMLTextAreaElement) return element
    if (element instanceof HTMLElement) {
      const input = element.querySelector('textarea')
      if (input) return input
    }
  }
  return null
}
function inputElement(): HTMLTextAreaElement | null { return bridgeTextArea(inputRef.value) }
const viewport = ref<DocumentViewport>({ width: 1, height: 1, scrollLeft: 0, scrollTop: 0, zoom: props.zoom })
const sourceLayout = shallowRef<DocumentLayout>(emptyLayout())
const pagePresentationLayout = computed(() => projectDocumentPagePresentation(sourceLayout.value,
  { pageLayoutType: props.pageLayoutType, pageMarginLeft: props.pageMarginLeft, pageMarginTop: props.pageMarginTop }))
const codeScrollOffsets = shallowRef<Record<string, number>>({})
const bodyTableOffsets = shallowRef<ReadonlyMap<string, number>>(new Map())
const storyTableOffsets = shallowRef<ReadonlyMap<string, number>>(new Map())
const storyTableHost = computed(() => !props.inspectionHost && (props.host?.kind === DocHostKind.Story || props.host?.kind === DocHostKind.Note) ? props.host : undefined)
const tableSourceLayout = computed(() => documentLayoutForBlockHost(pagePresentationLayout.value, storyTableHost.value))
const tableOffsets = computed({ get: () => storyTableHost.value ? storyTableOffsets.value : bodyTableOffsets.value,
  set(offsets: ReadonlyMap<string, number>) {
    if (storyTableHost.value) storyTableOffsets.value = offsets
    else bodyTableOffsets.value = offsets
  } })
// Vertical page scrolling does not change any horizontal table window.
const tableCanvasWidth = computed(() => viewport.value.width)
const tableCanvasLeft = computed(() => viewport.value.scrollLeft)
const tableCanvasZoom = computed(() => viewport.value.zoom)
const tableCanvasAlign = computed(() => viewport.value.pageAlign)
const tableCanvasPadding = computed(() => viewport.value.pagePaddingX)
const tableCanvasViewport = computed<DocumentViewport>(() => ({
  width: tableCanvasWidth.value, height: 0, zoom: tableCanvasZoom.value, scrollLeft: tableCanvasLeft.value, scrollTop: 0,
  pageAlign: tableCanvasAlign.value, pagePaddingX: tableCanvasPadding.value,
}))
const bodyTableWindows = computed(() => documentTableViewports(pagePresentationLayout.value, tableCanvasViewport.value,
  documentUsesTraditionalPagination(props.model), bodyTableOffsets.value))
const tableWindows = computed(() => storyTableHost.value ? documentTableViewports(tableSourceLayout.value, tableCanvasViewport.value,
  documentUsesTraditionalPagination(props.model), storyTableOffsets.value) : bodyTableWindows.value)
const bodyTableLayout = computed(() => projectDocumentTableViewports(pagePresentationLayout.value, bodyTableWindows.value))
const tableLayout = computed(() => storyTableHost.value ? projectDocumentStoryTableViewports(bodyTableLayout.value,
  tableSourceLayout.value, storyTableHost.value, tableWindows.value) : bodyTableLayout.value)
watch(storyTableHost, (next, previous) => {
  if (!sameDocumentBlockHost(next, previous)) storyTableOffsets.value = new Map()
}, { flush: 'sync' })
const sourceCodeScrollRegions = computed(() => documentCodeScrollRegions(tableLayout.value))
const layout = computed(() => projectDocumentCodeScroll(tableLayout.value, codeScrollOffsets.value, sourceCodeScrollRegions.value))
const structuredOverlay = ref<{ cancelInteraction: () => void }>()
const inspectionActive = computed(() => !!props.inspectionHost && sameDocumentBlockHost(props.inspectionHost, props.host))
const tableOverlay = ref<{ cancelGesture: () => void; cancelInteraction: () => void; continueGesture: (pointer: DocumentTableDragPointer) => void }>()
const contentControlOverlay = ref<{ cancelInteraction: () => void; openSelectedValue: () => boolean }>()
const contentControlActive = ref(true)
const hoverTable = shallowRef<DocumentTableHit['fragment']>()
function leaveTableSurface(event: PointerEvent) {
  const next = event.relatedTarget as Element | null
  if (next?.closest?.('.document-table-overlay') && viewportRootRef.value?.contains(next)) {
    tableScroll.control(hoverTable.value && documentTableTouchKey(hoverTable.value))
    return
  }
  tableScroll.leave()
  hoverTable.value = undefined
}
const noteTableTouch = createNoteTableTouch()
let noteDrag: ReturnType<typeof createNoteTableDrag> | undefined
let noteKeyboard: { source: DocumentModel; focus: DocumentNoteTableFocus; cursor: DocumentTableKeyboardCursor; generation?: number } | undefined
const noteTableSliceKey = shallowRef<string>()
const noteMobileSlice = shallowRef<string>()
let mobileNoteFocus: DocumentNoteTableFocus | undefined
let mobileNotePointer: { x: number; y: number } | undefined
const noteTableDragView = shallowRef<DocumentNoteTableFocus['tableSelection']>()
const unresolvedNoteTable = shallowRef<DocumentNoteTableFocus>()
const mobileFocusedTableId = ref<string>(), mobileTableSliceKey = ref<string>()
const noteHover = shallowRef<{ source: DocumentModel; glyph: DocumentNoteGlyphHit; preview: DocumentNotePreview }>()
let hyperlinkHoverTimer: ReturnType<typeof setTimeout> | undefined
let hyperlinkHoverKey: string | undefined
let noteHoverHide: ReturnType<typeof setTimeout> | undefined
const tablePreview = shallowRef<DocumentTableGesturePreview>()
const tableDeleteHeaders = shallowRef<readonly LayoutRect[]>()
const storyRef = ref<DocumentTextAreaBridgeRef>()
function storyElement() { return bridgeTextArea(storyRef.value) ?? undefined }
function storyBeforeInput(event: InputEvent) {
  if (!storyEventIsCurrent(event) || props.storyReadonly || readOnly.value) { event.preventDefault(); return }
  captureStoryInput(event)
  if (event.inputType === 'historyUndo' || event.inputType === 'historyRedo') { event.preventDefault(); event.inputType === 'historyUndo' ? emit('undo') : emit('redo') }
}
const paragraphShortcutCommands: Partial<Record<string, DocumentCommand>> = {
  KeyL: { id: 'doc.command.format-paragraph', patch: { align: 'left' } },
  KeyE: { id: 'doc.command.format-paragraph', patch: { align: 'center' } },
  KeyR: { id: 'doc.command.format-paragraph', patch: { align: 'right' } },
  KeyJ: { id: 'doc.command.format-paragraph', patch: { align: 'justify' } },
  Digit7: { id: 'doc.command.set-block-type', type: 'numbered' },
  Digit8: { id: 'doc.command.set-block-type', type: 'bullet' },
}
function resolveParagraphShortcut(event: KeyboardEvent) {
  if (event.ctrlKey === event.metaKey || !event.shiftKey || event.altKey) return undefined
  return paragraphShortcutCommands[event.code]
}
function storyKeys(event: KeyboardEvent) {
  if (!storyEventIsCurrent(event)) return
  if (event.isComposing || event.keyCode === 229) return
  const key = event.key.toLowerCase(), mod = event.ctrlKey || event.metaKey
  if (mod && !event.altKey && !event.shiftKey && ['f', 'h', 'p'].includes(key)) return
  if (readOnly.value && (mod && !['a', 'c'].includes(key) || key === 'f9')) { event.preventDefault(); event.stopPropagation(); return }
  if (key === 'f9' && !mod && !event.altKey && !event.shiftKey) {
    if (storyComposing.value || document.activeElement !== storyElement()) return
    event.preventDefault(); event.stopPropagation()
    const source = props.model, location = props.story, page = location && layout.value.pageHeaderFooters[location.page]
    const storyKey = location?.area === 'header' ? page?.headerStory : page?.footerStory, range = storyRange()
    if (!page || page.isParityBlank || !storyKey) return
    syncStorySelection(event)
    if (!storyEventIsCurrent(event) || source !== props.model) return
    emit('refresh-fields', source, { sectionId: page.sectionId, story: storyKey, ...range })
    return
  }
  const paragraphShortcut = resolveParagraphShortcut(event)
  const nonbreaking = documentNonbreakingCharacterShortcut(event)
  if (nonbreaking) {
    if (props.storyReadonly || storyComposing.value || selectedImageIds.value.length || document.activeElement !== storyElement()) return
    const source = props.model
    syncStorySelection(event)
    if (!storyEventIsCurrent(event) || source !== props.model) return
    event.preventDefault(); event.stopPropagation()
    emit('operation', 'doc.command.insert-special-character', { value: nonbreaking })
    return
  }
  if (paragraphShortcut) {
    if (props.storyReadonly || storyComposing.value || selectedImageIds.value.length || document.activeElement !== storyElement()) return
    const source = props.model
    syncStorySelection(event)
    if (!storyEventIsCurrent(event) || source !== props.model) return
    event.preventDefault(); event.stopPropagation()
    emit('command', paragraphShortcut)
    return
  }
  const sizeDirection = documentFontSizeShortcut(event)
  if (sizeDirection) {
    if (props.storyReadonly || storyComposing.value || selectedImageIds.value.length || document.activeElement !== storyElement()) return
    const source = props.model, location = props.story, page = location && layout.value.pageHeaderFooters[location.page]
    const storyKey = location?.area === 'header' ? page?.headerStory : page?.footerStory, range = storyRange()
    if (!page || page.isParityBlank || !storyKey) return
    syncStorySelection(event)
    if (!storyEventIsCurrent(event) || source !== props.model) return
    event.preventDefault(); event.stopPropagation()
    emit('command', { id: 'doc.command.change-font-size', direction: sizeDirection,
      story: { sectionId: page.sectionId, story: storyKey, ...range } })
    return
  }
  const inlineFormat = documentInlineFormatShortcut(event)
  if (inlineFormat) {
    if (selectedImageIds.value.length || document.activeElement !== storyElement()) return
    event.preventDefault(); event.stopPropagation()
    if (props.storyReadonly || storyComposing.value) return
    const source = props.model, location = props.story, page = location && layout.value.pageHeaderFooters[location.page]
    const storyKey = location?.area === 'header' ? page?.headerStory : page?.footerStory, range = storyRange()
    if (!page || page.isParityBlank || !storyKey) return
    syncStorySelection(event)
    if (!storyEventIsCurrent(event) || source !== props.model) return
    emit('toggle-format', inlineFormat, source, { sectionId: page.sectionId, story: storyKey, ...range })
    return
  }
  if (key !== 'escape' && (!mod || !['s', 'z', 'y'].includes(key))) return
  event.preventDefault(); event.stopPropagation()
  if (key === 'escape') { emit('close-story'); return }
  if (key === 's') { emit('save'); return }
  key === 'y' || event.shiftKey ? emit('redo') : emit('undo')
}
const preview = shallowRef<DocumentModel | null>(null)
const compositionSelection = shallowRef<DocumentSelection | null>(null)
const composing = ref(false)
const bodyBridgeVersion = ref(0)
const focused = ref(false)
const caretVisible = ref(true)
// Content commits replace the model snapshot. Keep the document's Worker
// factories stable so relayout retains its text preparation cache and clients.
const documentWorkerUnitId = computed(() => props.model.id)
const documentWorkerFactories = computed<DocumentTextWorkerFactories | undefined>(() => {
  const studio = props.studio, unitId = documentWorkerUnitId.value
  return studio ? { computeClientFactory: (options?: ComputeClientOptions) => studio.createComputeClient(options),
    mathWorkerFactory: () => studio.createAuxiliaryWorker('documentMath', unitId),
    paginationWorkerFactory: () => studio.createAuxiliaryWorker('documentPagination', unitId) } : undefined
})
const chartComputeFactory = computed(() => documentWorkerFactories.value?.computeClientFactory)
const fitContainerWidth = ref<number>()
const fitOptions = computed(() => normalizeDocumentFitToWidthOptions(props.fitToWidth))
const fitAvailableWidth = computed(() => fitOptions.value.target === 'container' && fitContainerWidth.value != null
  ? fitContainerWidth.value : viewport.value.width)
const fitScale = computed(() => calcDocumentFitToWidthScale({ availableWidth: fitAvailableWidth.value,
  baseWidth: resolveDocumentFitBaseWidth({ documentStylePageWidth: props.model.page.width,
    documentFlavor: documentUsesTraditionalPagination(props.model) ? 'traditional' : 'modern', skeletonPageWidth: sourceLayout.value.pages[0]?.width }),
  options: props.fitToWidth }))
const viewZoom = computed(() => resolveDocumentViewScale(props.zoom, fitScale.value))
const horizontalView = computed(() => fitOptions.value.mode === 'fit-width' && fitOptions.value.align === 'start'
  ? { pageAlign: 'start' as const, pagePaddingX: resolveDocumentFitPaddingX(fitAvailableWidth.value, fitOptions.value.paddingX) }
  : { pageAlign: 'center' as const, pagePaddingX: undefined })
const effectiveScrollbarConfig = computed(() => documentFitHorizontalScrollbarEnabled(props.fitToWidth)
  ? props.scrollbarConfig : { ...props.scrollbarConfig, enableHorizontal: false })
const watermarkCanvas = useDocumentWatermarkCanvas({ owner: () => props.watermarkOwner ?? props.model.id ?? props.model,
  model: () => props.watermark, user: () => props.watermarkUser ?? {}, size: () => viewport.value })
const authorWatermarkCanvas = useDocumentAuthorWatermark({ owner: () => props.watermarkOwner ?? props.model.id ?? props.model,
  workers: () => documentWorkerFactories.value,
  model: () => props.model, layout: () => layout.value, viewport: () => viewport.value,
  user: () => props.watermarkUser ?? {}, permission: () => props.permissionContext })
const shapeRaster = useDocumentShapeRaster({ owner: () => props.watermarkOwner ?? props.model.id ?? props.model,
  computeFactory: () => chartComputeFactory.value,
  model: () => props.model, layout: () => layout.value, viewport: () => viewport.value, permission: () => props.permissionContext })
const chartRender = useDocumentChartRender({ owner: () => props.watermarkOwner ?? props.model.id ?? props.model,
  computeFactory: () => chartComputeFactory.value,
  model: () => props.model, layout: () => layout.value, viewport: () => viewport.value, permission: () => props.permissionContext,
  chartThemes: () => props.chartThemes ?? props.studio?.chartThemes, renderTheme: () => documentChartTheme.value })
const shapeGesture = shallowRef<DocumentShapeGesture>(), shapePreview = shallowRef<DrawingAffineGeometry>()
const drawingAffinity = shallowRef(new Map<string, DocumentDrawingAffinity>())
function rememberDrawingInstance(ref: DocumentDrawingRef, instance: DocumentDrawingAffinity, additive = false) {
  const next = additive ? new Map(drawingAffinity.value) : new Map<string, DocumentDrawingAffinity>()
  next.set(drawingRefKey(ref), { page: instance.page, key: instance.key })
  drawingAffinity.value = next
}
watch(() => [props.model.id, props.host] as const, ([id, host], [previousId, previousHost]) => {
  if (id !== previousId || !sameDocumentBlockHost(host, previousHost)) drawingAffinity.value = new Map()
})
watch(() => [props.selectedShapeId, props.selectedDrawingRefs, props.selectedImageIds, props.selectedImageId] as const, ([shapeId, refs, imageIds, imageId]) => {
  const retained = new Set((refs ?? []).map(drawingRefKey))
  if (shapeId) retained.add('shape:' + shapeId)
  for (const id of imageIds ?? (imageId ? [imageId] : [])) retained.add('image:' + id)
  drawingAffinity.value = new Map([...drawingAffinity.value].filter(([key]) => retained.has(key)))
})
const drawingObjects = computed(() => documentDrawingCanvasObjects(props.model, layout.value, props.host))
const drawingSelectionObjects = computed(() => documentDrawingSelectionInstances(drawingObjects.value, drawingAffinity.value))
const selectedDrawings = computed(() => documentDrawingSelectedObjects(drawingSelectionObjects.value, props.selectedDrawingRefs ?? [])),
  drawingGesture=shallowRef<{object:DocumentCanvasDrawing;source:DocumentModel;host?:DocumentAuxiliaryBlockHost;input?:DocumentInputSession;selection:DocumentSelection;drawingSelection:DocumentDrawingRef[];start:{x:number;y:number};handle?:DocumentShapeGesture['handle'];pointerId:number}>(),drawingGeometryPreview=shallowRef<DrawingAffineGeometry>()
const contentDrawingObjects = computed(() => drawingObjects.value.map(object => object.selectable === false ? { ...object, selectable: true } : object))
const drawingPreview=computed(()=>drawingGesture.value&&drawingGeometryPreview.value?{refs:[drawingGesture.value.object.ref],transform:multiplyDrawingAffine(drawingGeometryPreview.value.matrix,invertDrawingAffine(drawingGesture.value.object.geometry.matrix))}:undefined)
function drawingsEditable(refs = props.selectedDrawingRefs ?? []){return !readOnly.value && active&&!disposed&&!legacyStoryActive.value&&!composing.value&&!storyComposing.value&&documentDrawingEditable(editingModel.value,refs,props.permissionContext??{documentId:props.model.id??'',userId:'local-user'})}
function drawingDispatch(command:DocumentCommand,target?:DocumentDrawingUiTarget){const refs=currentDrawingRefs();if((!target||drawingUiCurrent(target))&&drawingsEditable(refs))emit('drawing-command',documentDrawingCanvasRequest(props.model,props.selection,command,props.host,props.captureInputSession?.(props.model),refs,props.permissionContext?.userId??'local-user'))}
function drawingGroup(target?:DocumentDrawingUiTarget){if(target&&!drawingUiCurrent(target))return;try{drawingDispatch(documentDrawingGroupCommand(editingModel.value,layout.value,drawingSelectionObjects.value,[...(props.selectedDrawingRefs??[])]),target)}catch(error){emit('notify',error instanceof Error?error.message:String(error))}}
function drawingUngroup(target?:DocumentDrawingUiTarget){if(target&&!drawingUiCurrent(target))return;try{drawingDispatch(documentDrawingUngroupCommand(editingModel.value,layout.value,drawingSelectionObjects.value,props.selectedDrawingRefs??[]),target)}catch(error){emit('notify',error instanceof Error?error.message:String(error))}}
function drawingOperation(target=drawingToolbarTarget.value){const object=selectedDrawings.value[0];if(object&&selectedDrawings.value.length===1&&object.ref.kind===DocDrawingKind.Chart&&drawingUiCurrent(target)&&drawingsEditable())emit('drawing-operation',object,target)}
function cancelDrawingGesture(){drawingCursor.value=undefined;const gesture=drawingGesture.value;drawingGesture.value=undefined;drawingGeometryPreview.value=undefined;if(gesture&&scrollRef.value?.hasPointerCapture(gesture.pointerId))scrollRef.value.releasePointerCapture(gesture.pointerId);requestDraw()}
const drawingCursor = ref<string>()
function drawingHit(point: { x: number; y: number } | undefined, behind: boolean, pointerType = 'mouse', content = false) {
  if (!point || !active || disposed || composing.value || storyComposing.value || legacyStoryActive.value) return
  const selected = selectedDrawings.value.length === 1 ? selectedDrawings.value[0] : undefined
  const selectedShape = !selected && canvasShape.value
  const shapeHandle = selectedShape && shapeEditable() ? documentShapeCanvasControlAt(drawingControls.value.get('shape:'+selectedShape.shape.id)?.controls??[],point.x,point.y,viewport.value.zoom,pointerType)?.kind : undefined
  if (shapeHandle && selectedShape) return { object: {...selectedShape,ref:{kind:'shape' as const,id:selectedShape.shape.id},placement:selectedShape.shape.placement,groupId:selectedShape.drawingGroupId}, handle:shapeHandle }
  const handle = selected && drawingsEditable() ? documentShapeCanvasControlAt(drawingControls.value.get(drawingRefKey(selected.ref))?.controls??[],point.x,point.y,viewport.value.zoom,pointerType)?.kind : undefined
  const shape = documentShapeAtPoint(shapeRaster.sources.value, point.x, point.y, props.host, behind, content)
  const objects = (content ? contentDrawingObjects.value : drawingObjects.value).filter(object => object.ref.kind !== DocDrawingKind.Shape || !!shape && object.ref.id === shape.shape.id && object.key === shape.key)
  const object = handle ? selected : documentDrawingAtPoint(objects, point.x, point.y, behind)
  if (object) return { object, handle }
}
function updateDrawingCursor(result: ReturnType<typeof drawingHit>) {
  if (!result || !result.handle && result.object.ref.kind !== DocDrawingKind.Group && result.object.ref.kind !== DocDrawingKind.Chart && result.object.ref.kind !== DocDrawingKind.Shape) {
    drawingCursor.value = undefined
    return false
  }
  const { object, handle } = result
  const movable = handle || object.ref.kind !== DocDrawingKind.Shape || object.placement?.wrappingStyle !== DocWrapStyle.Inline || object.groupId
  drawingCursor.value = movable && drawingsEditable([object.ref]) ? documentDrawingHandleCursor(object.geometry, handle) : 'default'
  return true
}
function drawingPointerDown(event:PointerEvent,point?:{x:number;y:number}):boolean{
  if (!point) return false
  const result = drawingHit(point, event.altKey, event.pointerType), hit = result?.object, handle = result?.handle
  // The shape controller owns shape-only transforms and their source anchors.
  if (handle && hit?.ref.kind === DocDrawingKind.Shape && props.selectedShapeId === hit.ref.id) return false
  if(!hit||!handle&&hit.ref.kind!==DocDrawingKind.Group&&hit.ref.kind!==DocDrawingKind.Chart&&!event.ctrlKey&&!event.metaKey&&!event.shiftKey)return false
  // Keep image-only selections in the image controller, which owns batch
  // transforms and clipboard. Mixed selections enter the shared drawing path.
  if (!handle && hit.ref.kind === DocDrawingKind.Image && !props.selectedShapeId
    && !(props.selectedDrawingRefs ?? []).some(ref => ref.kind !== DocDrawingKind.Image)) return false
  const additive=event.ctrlKey||event.metaKey||event.shiftKey,selection:DocumentDrawingRef[]=additive?[...(props.selectedDrawingRefs?.length?props.selectedDrawingRefs:props.selectedShapeId?[{kind:'shape' as const,id:props.selectedShapeId}]:(props.selectedImageIds??[]).map(id=>({kind:'image' as const,id})))]:[],at=selection.findIndex(ref=>drawingRefKey(ref)===drawingRefKey(hit.ref))
  if(at>=0&&additive)selection.splice(at,1);else if(at<0)selection.push(hit.ref)
  if (at < 0) rememberDrawingInstance(hit.ref, hit, additive)
  event.preventDefault();cancelShapeGesture();cancelImageGesture();cancelSelectionDrag();emit('shape-selection',undefined);emit('image-selection',undefined);emit('drawing-selection',selection)
  updateDrawingCursor(result)
  if(!additive&&drawingsEditable([hit.ref])){
    drawingGesture.value={object:hit,source:props.model,...(props.host?{host:cloneModel(props.host)}:{}),input:props.captureInputSession?.(props.model),selection:cloneDocumentSelection(props.selection),drawingSelection:cloneModel(selection),start:point,pointerId:event.pointerId,...(handle?{handle}:{})};scrollRef.value?.setPointerCapture(event.pointerId)}
  focus();requestDraw();return true
}
function drawingGestureCurrent(){const gesture=drawingGesture.value,latest=props.captureInputSession?.(props.model);return !!gesture&&drawingsEditable()&&selectedDrawings.value.length===1
    && selectedDrawings.value[0]?.key === gesture.object.key && selectedDrawings.value[0]?.page === gesture.object.page
    && JSON.stringify(selectedDrawings.value[0]?.geometry) === JSON.stringify(gesture.object.geometry) && gesture.source===props.model&&sameDocumentBlockHost(gesture.host,props.host)&&JSON.stringify(gesture.drawingSelection)===JSON.stringify(props.selectedDrawingRefs??[])&&JSON.stringify(gesture.selection)===JSON.stringify(props.selection)&&(!props.captureInputSession||!!gesture.input?.valid&&!!latest?.valid&&gesture.input.generation===latest.generation&&gesture.input.modelRevision===latest.modelRevision&&sameDocumentInputLocation(gesture.input.location,latest.location))}
function drawingPointerMove(event:PointerEvent):boolean{const gesture=drawingGesture.value;if(!gesture||gesture.pointerId!==event.pointerId)return false;if(!drawingGestureCurrent()){cancelDrawingGesture();return true}const point=coordinatesFromEvent(event);if(point && (point.x !== gesture.start.x || point.y !== gesture.start.y))drawingGeometryPreview.value=documentShapePointerGeometry(gesture.object.geometry,gesture.start,point,gesture.handle,gesture.object.ref.kind!==DocDrawingKind.Group||event.shiftKey,event.shiftKey);else drawingGeometryPreview.value=undefined;event.preventDefault();requestDraw();return true}
function drawingPointerUp(event:PointerEvent):boolean{const gesture=drawingGesture.value;if(!gesture||gesture.pointerId!==event.pointerId)return false;if(event.type==='pointerup')drawingPointerMove(event);const geometry=drawingGeometryPreview.value,current=drawingGestureCurrent();cancelDrawingGesture();if(event.type==='pointerup'&&current&&geometry&&JSON.stringify(geometry)!==JSON.stringify(gesture.object.geometry))drawingDispatch(documentDrawingTransformCommand(editingModel.value,layout.value,gesture.object,geometry));if(event.type==='pointerup')updateDrawingCursor(drawingHit(coordinatesFromEvent(event),event.altKey,event.pointerType));return true}
const canvasShape = computed(() => {
  const id = props.selectedShapeId
  if (!id) return
  const preferred = drawingAffinity.value.get('shape:' + id)
  const shapes = [...shapeRaster.sources.value.values()].map(value => value.shape)
  return documentShapeProjectionForInstance(shapes, id, props.host, preferred)
})
function shapeTarget(shapeId = props.selectedShapeId) {
  if (!shapeId) return undefined
  const target = captureDocumentShapeCanvasTarget(props.model, shapeId, props.selection, props.host, props.captureInputSession?.(props.model))
  const instance = drawingAffinity.value.get('shape:' + shapeId)
  if (instance) target.instance = { page: instance.page, key: instance.key }
  return target
}
function shapeOperation(mode:'format'|'text',ui?:DocumentDrawingUiTarget){if(ui&&!drawingUiCurrent(ui))return;const target=shapeTarget();if(target&&shapeTargetCurrent(target)&&shapeEditable())emit('shape-operation',{target,mode})}
function shapeCommand(command:DocumentShapeCommand,ui?:DocumentDrawingUiTarget){if(ui&&!drawingUiCurrent(ui))return;const target=shapeTarget();if(target&&shapeTargetCurrent(target)&&shapeEditable())emit('shape-command',{target,command})}
function shapeTargetCurrent(target: DocumentShapeCanvasTarget) { return documentShapeCanvasTargetCurrent(target,{source:props.model,model:editingModel.value,host:props.host,
  selection:props.selection,session:props.captureInputSession?.(props.model),requireSession:!!target.inputSession||!!props.captureInputSession?.(),disabled:!active||disposed||composing.value||storyComposing.value}) }
function shapeEditable(shapeId = props.selectedShapeId) {
  if (!shapeId || readOnly.value || !active || disposed || composing.value || storyComposing.value || legacyStoryActive.value) return false
  try { assertDocumentShapeEditable(editingModel.value,shapeId,props.permissionContext??{documentId:props.model.id??'',userId:'local-user'}); return true } catch { return false }
}
const drawingControlOwner = new DocumentDrawingControlOwner()
function cancelShapeGesture() { const gesture=shapeGesture.value; shapeGesture.value=undefined; shapePreview.value=undefined; drawingCursor.value=undefined
  if (gesture && scrollRef.value?.hasPointerCapture(gesture.pointerId)) scrollRef.value.releasePointerCapture(gesture.pointerId); requestDraw() }
function shapePointerDown(event: PointerEvent,coordinates?: {x:number;y:number}): boolean {
  if (!coordinates) return false
  const selected=canvasShape.value,handle=selected&&shapeEditable()?documentShapeCanvasControlAt(drawingControls.value.get('shape:'+selected.shape.id)?.controls??[],coordinates.x,coordinates.y,viewport.value.zoom,event.pointerType)?.kind:undefined,
    hit=handle?selected:documentShapeAtPoint(shapeRaster.sources.value,coordinates.x,coordinates.y,props.host,event.altKey)
  if (!hit) return false
  rememberDrawingInstance({ kind: 'shape', id: hit.shape.id }, hit)
  const target=shapeTarget(hit.shape.id)!
  event.preventDefault(); cancelShapeGesture();cancelSelectionDrag();cancelImageGesture();emit('image-selection',undefined);emit('shape-selection',target)
  if (shapeEditable(hit.shape.id) && (handle || hit.shape.placement.wrappingStyle!==DocWrapStyle.Inline || hit.glyph.shapeAtom?.group)) {
    shapeGesture.value={target,shape:hit,start:coordinates,pointerId:event.pointerId,...(handle?{handle}:{})};drawingCursor.value=documentDrawingHandleCursor(hit.geometry,handle);scrollRef.value?.setPointerCapture(event.pointerId)
  }
  focus();requestDraw();return true
}
function shapePointerMove(event: PointerEvent): boolean {
  const gesture=shapeGesture.value
  if (!gesture || gesture.pointerId!==event.pointerId) return false
  if (canvasShape.value?.key !== gesture.shape.key || JSON.stringify(canvasShape.value?.geometry) !== JSON.stringify(gesture.shape.geometry)
    || !shapeTargetCurrent(gesture.target) || !shapeEditable(gesture.shape.shape.id)) {cancelShapeGesture();return true}
  const point=coordinatesFromEvent(event);if(point) shapePreview.value=documentShapePointerGeometry(gesture.shape.geometry,gesture.start,point,gesture.handle,true,event.shiftKey)
  event.preventDefault();requestDraw();return true
}
function shapePointerUp(event: PointerEvent): boolean {
  const gesture=shapeGesture.value
  if (!gesture || gesture.pointerId!==event.pointerId) return false
  if(event.type==='pointerup') shapePointerMove(event)
  const preview=shapePreview.value,current=shapeGesture.value===gesture&&shapeTargetCurrent(gesture.target)&&shapeEditable(gesture.shape.shape.id);cancelShapeGesture()
  if(event.type==='pointerup'&&preview&&current&&JSON.stringify(preview)!==JSON.stringify(gesture.shape.geometry)) emit('shape-command',{target:gesture.target,command:documentShapeGestureCommand(gesture,preview)})
  if(event.type==='pointerup') updateDrawingCursor(drawingHit(coordinatesFromEvent(event),event.altKey,event.pointerType))
  return true
}
const backend = ref('初始化画布')
const error = ref('')
const images = new Map<string, HTMLImageElement>()
let surface: RenderSurface | null = null
let preparedScene: ReturnType<typeof retainDocumentCaretScene> | undefined
let resizeObserver: ResizeObserver | undefined
let fitContainerObserver: ResizeObserver | undefined
let fitContainerElement: HTMLElement | undefined
let fitContainerGeneration = 0
let dprQuery: MediaQueryList | undefined
let lastSurfaceSize: { width: number; height: number; dpr: number } | undefined
let frame = 0
let viewportDocument: Document | undefined
const documentVisible = ref(true)
const hasVisibleCaret = ref(false)
const caretBlink = createDocumentCaretBlink(() => { caretVisible.value = !caretVisible.value; scheduleDraw() })
let dragAnchor: DocumentPoint | undefined
let latexDragSelection: DocumentSelection | undefined
let tableDragAnchor: DocumentTableHit | undefined
let tableDragStart: { x: number; y: number } | undefined
let tableStructuralDrag = false
let tableScrollTimer: ReturnType<typeof setTimeout> | undefined
let tableKeyboardCursor: DocumentTableKeyboardCursor | undefined
let dragSelectionSource: DocumentModel | undefined
let lastDragSelection: DocumentSelection | undefined
let dragScrollFrame = 0
let dragScrollPointer: DocumentTableDragPointer | undefined
let dragScrollSource: 'selection' | 'overlay' | 'image' | 'note-table' | undefined
let storyDragAnchor: { location: StoryLocation; offset: number } | undefined
const selectionPointerId = shallowRef<number>()
let pendingText = ''
let compositionModel: DocumentModel | undefined
let compositionRange: DocumentSelection | undefined
let compositionInput: HTMLTextAreaElement | null | undefined
let compositionMarks: RunPatch = {}
let compositionSession: DocumentInputSession | undefined
let compositionHost: DocumentAuxiliaryBlockHost | undefined
let compositionControlId: string | undefined
let blockedBodyInput: HTMLTextAreaElement | null | undefined
let disposed = false
let active = true
let nextPasteMode: DocumentPasteMode = 'source'
let leaveEditorOnTab = false
let viewportRestoreVersion = 0
let viewTransformVersion = 0
let pendingCaretReveal = false
let pendingScrollRestore: { version: number; source: DocumentModel; selection: string; host?: DocumentAuxiliaryBlockHost;
  session?: DocumentInputSession; offset: DocumentScrollOffset } | undefined
let pendingContentControlFocus: DocumentContentControlFocusToken | undefined
let measurer = createTextMeasurer()
let layoutGeneration = 0
let textPreparation = new DocumentTextPreparation(undefined, undefined, documentWorkerFactories.value)
let layoutController: AbortController | undefined
let layoutSource: DocumentModel | undefined
let resourceDocumentId: string | undefined
let fontRegistry: DocumentFontRegistry | undefined
let glyphRaster: DocumentGlyphRasterOwner | undefined
let fontVersion = 0
let fontSet: FontFaceSet | undefined
let fontsReady = false
let layoutPreparationProgress: DocumentPreparationProgress | undefined
let layoutProgressFrame: number | undefined
function clearLayoutProgress() {
  layoutPreparationProgress = undefined
  if (layoutProgressFrame !== undefined) cancelAnimationFrame(layoutProgressFrame)
  layoutProgressFrame = undefined
}
function publishLayoutState(complete = false) {
  const officeLayout = active && !disposed && !preview.value && !composing.value && !storyComposing.value && !inspectionActive.value
  const ready = complete && officeLayout && layoutSource === displayModel.value && fontsReady && fontSet?.status !== 'loading'
  const loadingFonts = fontSet?.status === 'loading' || layoutPreparationProgress?.phase === 'fonts'
  const pending = officeLayout && !ready ? loadingFonts ? 'fonts' : layoutController ? 'layout' : undefined : undefined
  const progress = pending && (pending === 'fonts') === (layoutPreparationProgress?.phase === 'fonts')
    ? layoutPreparationProgress : undefined
  emit('layout-state', { source: displayModel.value, layoutGeneration, fontVersion,
    complete: ready, pending, progress, layout: pagePresentationLayout.value, engine: 'main-thread' }, canvasOwner)
}
function fontsLoading() { fontVersion++; fontsReady = false; clearLayoutProgress(); publishLayoutState() }
function fontsChanged() {
  fontVersion++; fontsReady = fontSet?.status !== 'loading'
  // Widths cached for fallback fonts cannot serve a new font generation.
  measurer.dispose?.()
  measurer = createTextMeasurer(hostRef.value?.ownerDocument)
  if (!disposed && active) { shapeRaster.invalidate(); chartRender.invalidate(); relayout() }
}
const { inputValue: storyInputValue, composing: storyComposing, bridgeVersion: storyBridgeVersion, storyRange, storyEventIsCurrent, syncStorySelection, focusStory, storyInputChanged,
  captureStoryInput, storyCompositionStart, captureStoryCompositionEnd, storyCompositionEnd, storyFocused, cancelStoryInput } = useDocumentStoryInput(props, {
  element: storyElement, layout: () => layout.value, active: () => active && !disposed,
  edit: (value, caret, marks, input, sourceRange) => emit('edit-story', value, caret, marks, input, sourceRange), select: (range, preserveInputStyle) => emit('update:story-selection', range, preserveInputStyle),
  composing: value => emit('story-composing', value), preview: model => { preview.value = model; relayout() },
  draw: () => { caretVisible.value = true; requestDraw() }, notify: message => emit('notify', message),
})
function bodyFocusChanged(event: FocusEvent) {
  if (event.type === 'focus' && (props.tableInputCleared || mobileFocusedTableId.value && props.selection.tableSelection)) {
    inputElement()?.blur()
    return
  }
  if (!bodyEventIsCurrent(event)) return
  focused.value = event.type === 'focus'
  if (!focused.value) { nextPasteMode = 'source'; leaveEditorOnTab = false }
  requestDraw()
}
function storyFocusChanged(event: FocusEvent) {
  if (!storyEventIsCurrent(event)) return
  focused.value = event.type === 'focus'
  if (focused.value) storyFocused(event)
  else requestDraw()
}
const displayModel = computed(() => preview.value ?? props.model)
const revisionMarkers = computed(() => displayModel.value === props.model && props.permissionContext
  ? documentRevisionMarkers(props.model, props.permissionContext) : undefined)
const editingModel = computed(() => props.host ? (inspectionActive.value ? documentModelForInspectionBlockHost : documentModelForBlockHost)(props.model, props.host) : props.model)
const freehandMode = computed(() => !!props.freehandTool && props.freehandTool !== 'select' && !readOnly.value)
const freehand = useDocumentFreehand({
  source: () => props.model, scoped: () => editingModel.value, selection: () => props.selection, host: () => props.host,
  session: () => props.captureInputSession?.(props.model), active: () => active && !disposed && freehandMode.value && !composing.value
    && !storyComposing.value && !inspectionActive.value && !legacyStoryActive.value && layoutSource === props.model,
  coordinates: coordinatesFromEvent, element: () => scrollRef.value, drawings: () => documentLayoutShapes(editingLayout.value),
  physicalPage: index => layout.value.pages[index],
  permission: () => props.permissionContext ?? { documentId: props.model.id ?? '', userId: 'local-user' }, requestDraw,
  commit: request => emit('drawing-command', request),
})
watch(() => [props.model, props.host, viewZoom.value, props.freehandTool, readOnly.value, composing.value, storyComposing.value], freehand.cancel)
const headingVisibility = computed(() => (!props.host && props.headingVisibility) || documentHeadingVisibility(editingModel.value))
const visibleTextTargets = computed(() => visibleDocumentTextTargets(editingModel.value, headingVisibility.value))
const displayEditingModel = computed(() => props.host ? (inspectionActive.value ? documentModelForInspectionBlockHost : documentModelForBlockHost)(displayModel.value, props.host) : displayModel.value)
const editingLayout = computed(() => documentLayoutForBlockHost(layout.value, props.host))
const sourceEditingLayout = computed(() => documentLayoutForBlockHost(tableLayout.value, props.host))
const selectedImageIds = computed(() => props.selectedImageIds ?? (props.selectedImageId ? [props.selectedImageId] : []))
const selectedImagePage = ref<number>()
const selectedImage = computed(() => documentImageEntries(editingModel.value).find(entry => entry.imageId === selectedImageIds.value.at(-1)))
const selectedOleImage = computed(() => selectedImageIds.value.length === 1 && officeOleCarriers(props.model)
  .some(carrier => carrier.kind === 'document' && carrier.imageId === selectedImageIds.value[0]))
const selectedImageMembers = computed(() => {
  if (!selectedImageIds.value.length) return []
  try { return documentImageBatchMembers(editingModel.value, editingLayout.value, selectedImageIds.value, selectedImagePage.value, drawingAffinity.value) } catch { return [] }
})
const selectedImageRectangle = computed(() => selectedImageMembers.value.find(member => member.imageId === selectedImageIds.value.at(-1))?.rectangle)
const selectedImageFrame = computed(() => selectedImageMembers.value.length > 1 ? documentImageBatchBounds(selectedImageMembers.value) : selectedImageRectangle.value)
const imageGeometryState = computed(() => {
  if (selectedImageMembers.value.length !== selectedImageIds.value.length || !selectedImageMembers.value.length) return { available: false, reason: '请等待图片排版完成。' }
  try { assertDocumentImageBatchMembers(editingModel.value, selectedImageMembers.value); return { available: true } }
  catch (cause) { return { available: false, reason: cause instanceof Error ? cause.message : String(cause) } }
})
const imageArrangeAvailable = computed(() => {
  const entries = documentImageEntries(editingModel.value), first = entries.find(entry => entry.imageId === selectedImageIds.value[0])
  return !!first && selectedImageIds.value.every(id => entries.some(entry => entry.imageId === id && entry.container === first.container))
})
const imageGesture = shallowRef<DocumentImageGesture | DocumentImageBatchGesture>(), imageGesturePreview = shallowRef<DocumentImageGestureResult | DocumentImageBatchGestureResult>()
const imageContextPoint = shallowRef<{ x: number; y: number }>()
const drawingContextPoint = shallowRef<{ x: number; y: number }>(), shapeContextPoint = shallowRef<{ x: number; y: number }>()
const drawingUiOwner = {}
let objectContextVersion = 0, drawingFocusVersion = 0
function currentDrawingRefs(): DocumentDrawingRef[] {
  return props.selectedDrawingRefs?.length ? [...props.selectedDrawingRefs] : props.selectedShapeId ? [{kind:'shape',id:props.selectedShapeId}]
    : selectedImageIds.value.map(id=>({kind:'image',id}))
}
function captureDrawingUi(refs: readonly DocumentDrawingRef[]) {
  return captureDocumentDrawingUiTarget(drawingUiOwner,props.model,refs,props.selection,props.permissionContext?.userId??'local-user',props.host,props.captureInputSession?.())
}
const drawingToolbarTarget = computed(()=>captureDrawingUi(props.selectedDrawingRefs??[])),
  shapeToolbarTarget = computed(()=>captureDrawingUi(props.selectedShapeId?[{kind:'shape',id:props.selectedShapeId}]:[])),
  imageToolbarTarget = computed(()=>captureDrawingUi(selectedImageIds.value.map(id=>({kind:'image',id}))))
function drawingUiCurrent(target?:DocumentDrawingUiTarget):target is DocumentDrawingUiTarget {
  return !drawingInstanceMissing.value && documentDrawingUiTargetCurrent(target,{owner:drawingUiOwner,source:props.model,refs:currentDrawingRefs(),selection:props.selection,
    userId:props.permissionContext?.userId??'local-user',host:props.host,session:props.captureInputSession?.(),requireSession:!!target?.session||!!props.captureInputSession?.(),
    disabled:!active||disposed||!contentControlActive.value||!documentVisible.value||composing.value||storyComposing.value||legacyStoryActive.value})
}
function closeObjectContexts() { objectContextVersion++; drawingFocusVersion++; imageContextPoint.value=undefined;drawingContextPoint.value=undefined;shapeContextPoint.value=undefined }
function closeDrawingContext(target:DocumentDrawingUiTarget) { if(drawingUiCurrent(target))closeObjectContexts() }
function restoreDrawingUiFocus(target:DocumentDrawingUiTarget) {
  const root=viewportRootRef.value,doc=root?.ownerDocument,expected=doc?.activeElement,version=++drawingFocusVersion
  const owned=(element:Element|null|undefined)=>!!element&&(!!root?.contains(element)||element.closest('[data-document-drawing-owner]')?.getAttribute('data-document-drawing-owner')===accessibilityId)
  if(!root||!doc||!drawingUiCurrent(target)||!owned(expected))return
  void nextTick(()=>{
    const focused=doc.activeElement
    if(version!==drawingFocusVersion||!root.isConnected||!drawingUiCurrent(target)
      ||focused!==expected&&focused!==doc.body&&!owned(focused))return
    focus()
  })
}
function clearObjectSelection() {
  closeObjectContexts();imageSelectionRequest++;cancelDrawingGesture();cancelShapeGesture();cancelImageGesture()
  emit('drawing-selection',[]);emit('shape-selection',undefined);emit('image-selection',undefined)
}
function objectKeydown(event:KeyboardEvent):boolean {
  const refs=currentDrawingRefs()
  if(!refs.length)return false
  const action=documentDrawingKeyAction(event)
  if(!action)return false
  event.preventDefault();event.stopPropagation()
  if(action.kind==='escape'){
    const dragging=!!drawingGesture.value||!!shapeGesture.value||!!imageGesture.value
    closeObjectContexts();imageSelectionRequest++;cancelDrawingGesture();cancelShapeGesture();cancelImageGesture()
    if(!dragging){emit('drawing-selection',[]);emit('shape-selection',undefined);emit('image-selection',undefined)}
    return true
  }
  if(action.kind==='blocked'||readOnly.value)return true
  if(action.kind==='move'){
    if(drawingsEditable(refs))try{const command=documentDrawingNudgeCommand(editingModel.value,layout.value,drawingSelectionObjects.value,refs,action.x,action.y);if(command)drawingDispatch(command)}
    catch(error){emit('notify',error instanceof Error?error.message:String(error))}
  }else if(action.kind==='group'||action.kind==='ungroup'){if(props.selectedDrawingRefs?.length){if(action.kind==='group')drawingGroup();else drawingUngroup()}}
  else if(props.selectedDrawingRefs?.length){if(action.kind==='remove')drawingDispatch({id:'doc.command.remove-drawings',selection:[...props.selectedDrawingRefs]});else drawingOperation()}
  else if(props.selectedShapeId){if(action.kind==='remove')shapeCommand({id:'doc.command.remove-shapes',shapeIds:[props.selectedShapeId]});else shapeOperation('text')}
  else if(action.kind==='remove')removeCanvasImages();else imageOperation('edit')
  return true
}
let notePointerNavigation = 0
let arrivingTablePointer: number | undefined
let imageSelectionRequest = 0, imagePointerModifiers = { altKey: false, shiftKey: false }
function imageTarget(imageId = selectedImageIds.value.at(-1), ids: readonly string[] = selectedImageIds.value): DocumentImageCanvasTarget | undefined {
  return imageId ? captureDocumentImageCanvasTarget(props.model, imageId, props.selection, props.host, props.captureInputSession?.(props.model), ids) : undefined
}
function imageEditable(imageId = selectedImageIds.value.at(-1)): boolean {
  if (!imageId || readOnly.value || !active || disposed || composing.value || storyComposing.value || legacyStoryActive.value || props.host?.kind === DocHostKind.Story && props.storyReadonly) return false
  const context = props.permissionContext ?? { documentId: props.model.id ?? '', userId: 'local-user' }
  const targets = permissionTargetsForImage(editingModel.value, imageId), rules = props.model.permissionRules ?? []
  if (!resolveDocumentPermission(rules, context, 'edit', targets).allowed || !resolveDocumentPermission(rules, context, 'view', targets).allowed) return false
  try { assertDocumentImageEditable(editingModel.value, imageId); return true } catch { return false }
}
const imageReadOnly = computed(() => !selectedImageIds.value.length || selectedImageIds.value.some(id => !imageEditable(id)))
const selectedImageControlKey = computed(() => 'images:'+JSON.stringify(selectedImageIds.value))
const drawingControls = computed(() => {
  const view=viewport.value,offset=sceneOffset(layout.value,view),selected=canvasShape.value,preview=drawingPreview.value
  const targets: DocumentDrawingControlTarget[] = selectedDrawings.value.map(object=>({key:drawingRefKey(object.ref),handles:selectedDrawings.value.length===1&&drawingsEditable(),
    geometry:preview?{...object.geometry,matrix:multiplyDrawingAffine(preview.transform,object.geometry.matrix)}:object.geometry}))
  if (selected) targets.unshift({key:'shape:'+selected.shape.id,handles:shapeEditable(),
    geometry:shapeGesture.value?.shape.key===selected.key&&shapePreview.value?shapePreview.value:selected.geometry})
  const imageFrame=imageGesturePreview.value?.rectangle??selectedImageFrame.value
  if (imageFrame) targets.push({key:selectedImageControlKey.value,geometry:documentImageFrameGeometry(imageFrame),
    handles:!imageReadOnly.value&&imageGeometryState.value.available})
  return drawingControlOwner.prepare(targets,view.zoom,{offset,bounds:{left:0,top:0,right:view.width,bottom:view.height}})
})
function imageControlAt(point: { x:number; y:number } | undefined, pointerType = 'mouse') {
  return point && imageGeometryState.value.available && !imageReadOnly.value
    ? documentShapeCanvasControlAt(drawingControls.value.get(selectedImageControlKey.value)?.controls??[],point.x,point.y,viewZoom.value,pointerType) : undefined
}
function imageHitAt(point: { x:number; y:number } | undefined, behind = false, pointerType = 'mouse') {
  if (!point || !active || disposed || composing.value || storyComposing.value || legacyStoryActive.value) return
  const control=imageControlAt(point,pointerType),rectangle=control?selectedImageRectangle.value:documentImageAtPoint(editingModel.value,editingLayout.value,point.x,point.y,behind)
  return rectangle?{rectangle,handle:control?.kind}:undefined
}
function updateImageCursor(hit: ReturnType<typeof imageHitAt>) {
  if (!hit) return false
  const frame=hit.handle?(imageGesturePreview.value?.rectangle??selectedImageFrame.value):hit.rectangle
  drawingCursor.value=frame&&imageEditable(hit.rectangle.blockId)?documentDrawingHandleCursor(documentImageFrameGeometry(frame),hit.handle):'default'
  return true
}
function imageTargetCurrent(target: DocumentImageCanvasTarget, requireEditable = true): boolean {
  return documentImageCanvasTargetCurrent(target, { source: props.model, model: editingModel.value, selection: props.selection, host: props.host,
    imageIds: selectedImageIds.value, session: props.captureInputSession?.(), requireSession: !!target.inputSession||!!props.captureInputSession?.(),
    disabled: !active || disposed || composing.value || storyComposing.value || legacyStoryActive.value
      || requireEditable && (target.imageIds ?? [target.imageId]).some(id => !imageEditable(id)) })
}
function imageOperation(mode: 'edit' | 'crop' | 'replace',ui?:DocumentDrawingUiTarget) {
  if(ui&&!drawingUiCurrent(ui))return
  if (selectedImageIds.value.length !== 1) return
  const target = imageTarget()
  if (target && imageTargetCurrent(target)) { imageContextPoint.value = undefined; emit('image-operation', { target, mode }) }
}
function imageCommand(command: DocumentImageCommand) {
  const target = imageTarget()
  if (target && imageTargetCurrent(target) && documentImageCanvasCommandMatchesTarget({ target, command })) {
    imageContextPoint.value = undefined; cancelImageGesture(); emit('image-command', { target, command })
  }
}
function removeCanvasImages(ui?:DocumentDrawingUiTarget) {
  if(ui&&!drawingUiCurrent(ui))return
  const ids = selectedImageIds.value
  if (ids.length === 1) imageCommand({ id: 'doc.command.remove-image', imageId: ids[0]! })
  else if (ids.length) imageCommand({ id: 'doc.command.batch-images', commands: ids.map(imageId => ({ id: 'doc.command.remove-image', imageId })) })
}
function resetCanvasImage(ui?:DocumentDrawingUiTarget) {
  if(ui&&!drawingUiCurrent(ui))return
  const id = selectedImageIds.value.length === 1 ? selectedImageIds.value[0] : undefined
  if (id) imageCommand({ id: 'doc.command.reset-image-size', imageId: id })
}
function arrangeCanvasImages(arrange: DocumentImageArrange,ui?:DocumentDrawingUiTarget) {
  if(ui&&!drawingUiCurrent(ui))return
  if (!imageArrangeAvailable.value) return
  const ids = selectedImageIds.value
  if (ids.length === 1) imageCommand({ id: 'doc.command.arrange-image', imageId: ids[0]!, arrange })
  else imageCommand({ id: 'doc.command.arrange-images', imageIds: [...ids], arrange })
}
function alignCanvasImages(align: DocumentImageAlign,ui?:DocumentDrawingUiTarget) {
  if(ui&&!drawingUiCurrent(ui))return
  if (imageGeometryState.value.available && selectedImageIds.value.length > 1) imageCommand({ id: 'doc.command.align-images', members: selectedImageMembers.value, align })
}
function closeImageContext(target:DocumentDrawingUiTarget) { if(drawingUiCurrent(target))imageContextPoint.value=undefined }
function selectCanvasImage(imageId: string, page: number, after?: (target: DocumentImageCanvasTarget) => void, ids: readonly string[] = [imageId], preserveSelection = false, occurrence?: DocumentDrawingAffinity & { id: string }) {
  const source = props.model, host = props.host && { ...props.host }, entry = documentImageEntries(editingModel.value).find(entry => entry.imageId === imageId)
  if (!entry || !ids.includes(imageId)) return
  const activeNote = props.noteObjectFocus ?? props.noteTableFocus
  if (activeNote) {
    if (ids.length !== 1 || !sameDocumentBlockHost(activeNote.host, host)) return
    if (imageId !== props.noteObjectFocus?.imageId) {
      const note = activeNote.host, before = props.captureInputSession?.(source), user = props.permissionContext?.userId
      const intent = ++notePointerNavigation, zoom = viewZoom.value
      const snapshot = props.captureInputSession ? undefined : JSON.stringify(source)
      if (!navigateCanvasNote({ type: 'note', kind: note.noteKind, noteId: note.noteId, toReference: false, imageId })) return
      void nextTick(() => {
        if (!active || disposed || composing.value || storyComposing.value || props.model !== source || props.noteObjectFocus?.imageId !== imageId
          || intent !== notePointerNavigation || zoom !== viewZoom.value || snapshot !== undefined && snapshot !== JSON.stringify(source)
          || user !== props.permissionContext?.userId || !documentNoteArrivalCurrent(note, before, props.captureInputSession?.(source), imageId)
          || !sameDocumentBlockHost(props.host, host) || !editingLayout.value.images.some(item => item.blockId === imageId && item.page === page
            && (!occurrence || documentImageInstanceKey(item) === occurrence.key))) return
        const session = props.captureInputSession?.()
        if (!documentNoteCanvasRequestCurrent({ type: 'note', kind: note.noteKind, noteId: note.noteId, toReference: false,
          imageId, source, originHost: note, inputSession: session }, { source, host: props.host, session,
          requireSession: !!props.captureInputSession, permission: props.permissionContext })) return
        selectCanvasImage(imageId, page, after, ids, true, occurrence)
      })
      return
    }
  }
  const request = ++imageSelectionRequest
  const before = props.captureInputSession?.(source), snapshot = props.captureInputSession ? undefined : JSON.stringify(source)
  const selection: DocumentSelection = !preserveSelection && ids.length === 1 && entry.inline ? {
    anchor: { ...entry.inline.target, offset: entry.inline.startOffset, pageAffinity: page },
    focus: { ...entry.inline.target, offset: entry.inline.endOffset, pageAffinity: page },
  } : cloneDocumentSelection(props.selection)
  if (JSON.stringify(selection) !== JSON.stringify(props.selection)) select(selection)
  focus()
  void nextTick(() => {
    const current = props.captureInputSession?.(source)
    if (request !== imageSelectionRequest || !active || disposed || composing.value || storyComposing.value || source !== props.model || !sameDocumentBlockHost(host, props.host)
      || JSON.stringify(selection) !== JSON.stringify(props.selection)
      || props.noteObjectFocus && (props.noteObjectFocus.imageId !== imageId || props.captureInputSession && (!current?.noteObject || current.generation !== before?.generation))
      || before && current?.modelRevision !== before.modelRevision || snapshot !== undefined && snapshot !== JSON.stringify(source)) return
    const target = imageTarget(imageId, ids)
    if (!target) return
    if (occurrence && ids.includes(occurrence.id)) rememberDrawingInstance({ kind: 'image', id: occurrence.id }, occurrence, ids.length > 1)
    selectedImagePage.value = drawingAffinity.value.get('image:' + imageId)?.page ?? page
    emit('image-selection', target); requestDraw()
    if (after) void nextTick(() => { if (request === imageSelectionRequest && imageTargetCurrent(target, false)) after(target) })
  })
}
function cancelImageGesture() {
  const gesture=imageGesture.value
  imageGesture.value = undefined; imageGesturePreview.value = undefined; drawingCursor.value = undefined
  if (gesture && gesture.pointerId === selectionPointerId.value) cancelSelectionDrag()
  else if (gesture && scrollRef.value?.hasPointerCapture(gesture.pointerId)) scrollRef.value.releasePointerCapture(gesture.pointerId)
  if (dragScrollSource === 'image') cancelDragAutoscroll()
  requestDraw()
}
function moveImageGesture(pointer: Pick<PointerEvent, 'pointerId' | 'clientX' | 'clientY' | 'altKey' | 'shiftKey'>) {
  const gesture = imageGesture.value, coordinates = coordinatesFromEvent(pointer)
  if (!gesture || !coordinates || pointer.pointerId !== gesture.pointerId) return
  if (!imageTargetCurrent(gesture.target) || gesture.zoom !== viewZoom.value) { cancelImageGesture(); return }
  imagePointerModifiers = { altKey: pointer.altKey, shiftKey: pointer.shiftKey }
  if (Math.hypot(coordinates.x - gesture.start.x, coordinates.y - gesture.start.y) * gesture.zoom / 100 < 2) { imageGesturePreview.value = undefined; requestDraw(); return }
  try {
    imageGesturePreview.value = 'members' in gesture ? documentImageBatchGestureResult(gesture, coordinates.x, coordinates.y, pointer.shiftKey)
      : documentImageGestureResult(gesture, coordinates.x, coordinates.y, pointer.altKey, pointer.shiftKey)
  } catch (cause) { cancelImageGesture(); emit('notify', cause instanceof Error ? cause.message : String(cause)); return }
  requestDraw()
}
watch(() => [props.model, props.host, viewZoom.value], () => { imageSelectionRequest++; cancelImageGesture(); imageContextPoint.value = undefined })
watch(()=>[props.model,props.host,viewZoom.value,props.permissionContext?.userId,readOnly.value,composing.value,storyComposing.value],closeObjectContexts,{flush:'sync'})
watch(()=>[JSON.stringify(currentDrawingRefs()),JSON.stringify(props.selection),props.captureInputSession?.()?.generation],()=>{
  if(imageContextPoint.value||drawingContextPoint.value||shapeContextPoint.value)closeObjectContexts()
  else drawingFocusVersion++
},{flush:'sync'})
watch([()=>props.permissionContext,()=>props.model.permissionRules],()=>{if(imageContextPoint.value||drawingContextPoint.value||shapeContextPoint.value)closeObjectContexts()},{deep:true,flush:'sync'})
watch(() => JSON.stringify(selectedImageIds.value), () => {
  if (imageGesture.value && !imageTargetCurrent(imageGesture.value.target)) cancelImageGesture()
  requestDraw()
})
watch(() => [JSON.stringify(props.selection), props.captureInputSession?.()?.generation, composing.value, storyComposing.value], () => {
  if (imageGesture.value && !imageTargetCurrent(imageGesture.value.target)) cancelImageGesture()
})
const legacyStoryActive = computed(() => !!props.story && !props.host)
const protectedFormTextInput = computed(() => readOnly.value && !contentControlReadOnly.value && !inspectionActive.value && !legacyStoryActive.value
  && !!props.permissionContext && canInputDocumentProtectedFormText(props.model, props.selection, props.permissionContext, explicitInputControlId(), props.host))
const drawingInstanceMissing = computed(() =>
  !!props.selectedDrawingRefs?.some(ref => drawingAffinity.value.has(drawingRefKey(ref))) && !selectedDrawings.value.length
  || !!props.selectedShapeId && drawingAffinity.value.has('shape:' + props.selectedShapeId) && !canvasShape.value)
const bodyTextReadOnly = computed(() => drawingInstanceMissing.value || !!props.noteTableFocus || !!props.noteObjectFocus || readOnly.value && !protectedFormTextInput.value)
const accessibilityId = createDocumentAccessibilityOwnerId()
const accessibilityState = computed(() => props.noteTableFocus || props.noteObjectFocus || legacyStoryActive.value ? undefined : documentAccessibilityState(props.model, editingModel.value, props.selection,
  { host: props.host, permission: props.permissionContext, readOnly: bodyTextReadOnly.value,
    page: lineForPoint(editingLayout.value, props.selection.focus)?.page }))
function clearImageSelection() {
  if (!selectedImageIds.value.length) return
  imageSelectionRequest++; cancelImageGesture(); imageContextPoint.value = undefined; emit('image-selection', undefined)
}
function dispatchCommand(command: DocumentCommand, restoreFocus?: boolean) {
  if (readOnly.value && (!protectedFormTextInput.value || (command.id !== 'doc.command.insert-text' && command.id !== 'doc.command.delete'))) return
  if (documentContentControlCommandIsTextInput(command)) clearImageSelection()
  const input = documentContentControlCommandIsTextInput(command) && !documentContentControlCommandUsesWholeCellInput(command, props.selection)
    ? { ...command, activeContentControlId: command.activeContentControlId ?? explicitInputControlId() } : command
  emit('command', props.host ? { ...input, host: { ...props.host } } : input, restoreFocus)
}
function structuredTargetCurrent(target: DocumentStructuredCanvasTarget): boolean {
  return documentStructuredCanvasTargetCurrent(target, { source: props.model, selection: props.selection, host: props.host,
    session: props.captureInputSession?.(), requireSession: !!props.captureInputSession,
    disabled: !active || disposed || composing.value || storyComposing.value || legacyStoryActive.value || props.host?.kind === DocHostKind.Story && props.storyReadonly })
}
function dispatchStructuredCommand(request: DocumentStructuredCanvasCommandRequest) {
  if (!readOnly.value && structuredTargetCurrent(request)) emit('structured-command', request)
  else request.onResult?.(false)
}
function dispatchStructuredOperation(request: DocumentStructuredCanvasOperationRequest) { if (!readOnly.value && structuredTargetCurrent(request)) emit('structured-operation', request) }
function focusStructured(target: DocumentStructuredCanvasTarget) { if (structuredTargetCurrent(target)) focus() }
function requestLatexEdit(hit: DocumentLatexHit) {
  const source = props.model, host = props.host && { ...props.host }, before = props.captureInputSession?.(source)
  const snapshot = props.captureInputSession ? undefined : JSON.stringify(source)
  select(hit.selection); focus()
  // Selection publication advances the input session. Capture the new session
  // after Vue has delivered it, while retaining the pre-selection content revision.
  void nextTick(() => {
    if (source !== props.model || !sameDocumentBlockHost(host, props.host)) return
    const session = props.captureInputSession?.(source)
    if (before && session?.modelRevision !== before.modelRevision || snapshot !== undefined && snapshot !== JSON.stringify(source)) return
    const request: DocumentLatexCanvasEditRequest = {
      ...captureDocumentStructuredCanvasTarget(source, hit.selection, host, session), rangeId: hit.item.rangeId,
    }
    if (documentLatexCanvasRequestCurrent(request, { source: props.model, selection: props.selection, host: props.host, session,
      requireSession: !!props.captureInputSession, disabled: !active || disposed || composing.value || storyComposing.value || legacyStoryActive.value
        || props.host?.kind === DocHostKind.Story && props.storyReadonly })) emit('latex-edit', request)
  })
}
function scrollCode(request: { source: DocumentModel; key: string; value: number }) {
  if (!active || disposed || composing.value || storyComposing.value || request.source !== props.model || !Number.isFinite(request.value)) return
  const region = sourceCodeScrollRegions.value.find(region => region.key === request.key)
  if (!region) return
  codeScrollOffsets.value = { ...codeScrollOffsets.value, [request.key]: Math.max(0, Math.min(region.maxScroll, request.value)) }
  // A user scroll supersedes caret reveals queued by an earlier selection or
  // font/layout pass. The next real selection still requests its own reveal.
  pendingCaretReveal = false
  viewportRestoreVersion++
}
const displaySelection = computed(() => compositionSelection.value ?? props.selection)
const mobileTableSlice = computed(() => mobileTableSliceKey.value && mobileFocusedTableId.value === displaySelection.value.tableSelection?.tableId
  ? documentTableTouchSlice(editingLayout.value.tableFragments ?? [], mobileTableSliceKey.value) : undefined)
const contentControlGeometries = computed(() => documentContentControlGeometry(displayEditingModel.value, editingLayout.value))
// A document selection carries only a page affinity. Keep the exact column
// and segment local to this viewport and invalidate it with the selected range.
const desktopSliceHint = shallowRef<{ model: DocumentModel; key: string; view: DocumentSelection['tableSelection'] }>()
function rememberDesktopSlice(selection: DocumentSelection, fragment?: DocumentTableHit['fragment']) {
  tableKeyboardCursor = undefined
  const view = selection.tableSelection
  desktopSliceHint.value = fragment && view && fragment.tableId === view.tableId && fragment.page === view.pageAffinity
    ? { model: props.model, key: documentTableTouchKey(fragment), view } : undefined
}
function selectFromTableControls(selection: DocumentSelection, fragment?: DocumentTableHit['fragment']) {
  rememberDesktopSlice(selection, fragment)
  select(selection)
}
const desktopTableSlice = computed(() => {
  const hint = desktopSliceHint.value
  if (!hint || hint.model !== props.model || mobileTableSliceKey.value || props.tableInputCleared
    || !samePhysicalSelectionView(hint.view, displaySelection.value.tableSelection)) return
  const range = hint.view?.range
  if (!range) return
  return editingLayout.value.tableFragments?.find(item => documentTableTouchKey(item) === hint.key
    && item.rows.some(row => row.row >= range.startRow && row.row <= range.endRow))
})
const desktopTableSliceKey = computed(() => desktopTableSlice.value && documentTableTouchKey(desktopTableSlice.value))
watch(desktopTableSliceKey, () => requestDraw())
const activeContentControl = computed(() => {
  return selectedDocumentContentControlForSelection(displayEditingModel.value, displaySelection.value, props.activeContentControlId, props.model)
})
const selectedContentControlHighlight = computed<DocumentContentControlHighlightTarget | undefined>(() => {
  const model = displayEditingModel.value, selection = displaySelection.value
  if (!model.contentControls?.length) return
  const control = documentContentControlForHighlight(model, selection, props.activeContentControlId, props.model)
  if (!control) return
  const page = selection.focus.pageAffinity ?? selection.anchor.pageAffinity ?? (props.host?.kind === DocHostKind.Story ? props.story?.page : undefined)
  return { controlId: control.id, page }
})
const contentControlHover = shallowRef<DocumentContentControlHighlightTarget>()
const contentControlTableDrag = ref(false)
const contentControlInteractionBlocked = computed(() => !contentControlActive.value || legacyStoryActive.value || composing.value || storyComposing.value
  || selectionPointerId.value !== undefined || !!drawingGesture.value || !!shapeGesture.value || !!imageGesture.value
  || contentControlTableDrag.value || !!tablePreview.value && tablePreview.value.resize !== 'hover')
const contentControlValueTarget = computed(() => contentControlInteractionBlocked.value ? undefined : selectedContentControlHighlight.value ?? contentControlHover.value)
let contentControlHoverPointer: Pick<PointerEvent, 'clientX' | 'clientY'> | undefined
let contentControlHoverTimer: ReturnType<typeof setTimeout> | undefined
let contentControlAnchorHovered = false
function contentControlHoverAt(point?: { x: number; y: number }) {
  if (!point || contentControlInteractionBlocked.value) return
  const hit = documentContentControlHoverTarget(contentControlGeometries.value, point, true)
  if (hit && !documentDrawingAtPoint(drawingObjects.value, point.x, point.y)
    && !documentShapeAtPoint(shapeRaster.sources.value, point.x, point.y, props.host)
    && !documentImageAtPoint(editingModel.value, editingLayout.value, point.x, point.y)) return hit
}
function setContentControlHover(target?: DocumentContentControlHighlightTarget) {
  if (target?.controlId === contentControlHover.value?.controlId && target?.page === contentControlHover.value?.page) return
  contentControlHover.value = target
  if (!selectedContentControlHighlight.value) requestDraw()
}
function cancelContentControlHoverTimer() {
  clearTimeout(contentControlHoverTimer)
  contentControlHoverTimer = undefined
}
function deferContentControlHoverHide() {
  if (contentControlAnchorHovered || contentControlHoverTimer || !contentControlHover.value) return
  // The pointer crosses from the scroll surface to its sibling Ant button.
  contentControlHoverTimer = setTimeout(() => { contentControlHoverTimer = undefined; setContentControlHover() }, 180)
}
function setContentControlAnchorHovered(hovered: boolean) {
  contentControlAnchorHovered = hovered
  if (hovered) cancelContentControlHoverTimer()
  else deferContentControlHoverHide()
}
function leaveContentControlHover() {
  contentControlHoverPointer = undefined
  deferContentControlHoverHide()
}
function clearContentControlHover() {
  contentControlHoverPointer = undefined
  contentControlAnchorHovered = false
  cancelContentControlHoverTimer()
  setContentControlHover()
}
function updateContentControlHover(event: PointerEvent) {
  if (event.pointerType === 'touch' || event.buttons || contentControlInteractionBlocked.value) { clearContentControlHover(); return }
  contentControlHoverPointer = event
  const hit = contentControlHoverAt(coordinatesFromEvent(event, true))
  if (!hit) { deferContentControlHoverHide(); return }
  cancelContentControlHoverTimer()
  setContentControlHover(hit)
}
watch([layout, editingLayout, viewport], () => {
  // A physical page may have moved or disappeared under the stationary pointer.
  const client = contentControlHoverPointer
  clearContentControlHover()
  if (client && !contentControlInteractionBlocked.value) {
    contentControlHoverPointer = client
    setContentControlHover(contentControlHoverAt(coordinatesFromEvent(client, true)))
  }
})
watch(contentControlInteractionBlocked, blocked => { if (blocked) clearContentControlHover() }, { flush: 'sync' })
function explicitInputControlId(): string | undefined {
  const selection = props.selection
  if (selection.tableSelection || !sameTarget(selection.anchor, selection.focus)) return undefined
  const id = props.activeContentControlId
  return id && selectedDocumentContentControlForSelection(editingModel.value, selection, id, props.model)?.id === id ? id : undefined
}
function contentControlRequestCurrent(request: DocumentContentControlSelectionRequest): boolean {
  if (!active || disposed || composing.value || storyComposing.value || legacyStoryActive.value
    || contentControlReadOnly.value || request.source !== props.model || !sameDocumentBlockHost(request.host, props.host)) return false
  if (selectedDocumentContentControlForSelection(editingModel.value, request.selection, request.controlId, props.model)?.id !== request.controlId) return false
  const captured = request.inputSession, current = captured && props.captureInputSession?.(request.source)
  return !captured || !!current && current.valid && captured.valid && captured.generation === current.generation
    && captured.modelRevision === current.modelRevision && sameDocumentInputLocation(captured.location, current.location)
}
function selectContentControl(request: DocumentContentControlSelectionRequest) {
  if (!contentControlRequestCurrent(request)) return
  pendingContentControlFocus = undefined
  emit('content-control-selection', request)
  caretVisible.value = true; requestDraw()
}
function dispatchContentControlCommand(request: DocumentContentControlCommandRequest) {
  pendingContentControlFocus = undefined
  if (contentControlReadOnly.value) return
  if (!contentControlRequestCurrent(request) || request.command.params.controlId !== request.controlId
    || props.captureInputSession && !request.inputSession?.valid) return
  const state = contentControlValueCommandState(props.model, request.command, { host: props.host, permission: props.permissionContext })
  if (!state.available) { emit('notify', state.reason ?? '无法修改内容控件。'); return }
  emit('content-control-command', request)
  // Read passively after the shared command has restored its checked selection.
  // Passing an old source model here must not renew a stale input session.
  pendingContentControlFocus = captureDocumentContentControlFocusToken(request, props.captureInputSession?.())
}
/** Ribbon value actions share the overlay's checked command and delayed focus path. */
function executeContentControlCommand(request: DocumentContentControlCommandRequest) {
  dispatchContentControlCommand(request)
  void nextTick(() => focusContentControl(request))
}
function focusContentControl(request: DocumentContentControlSelectionRequest) {
  if (!active || disposed || composing.value || storyComposing.value || legacyStoryActive.value
    || props.host?.kind === DocHostKind.Story && props.storyReadonly || props.model.id !== request.source.id || !sameDocumentBlockHost(request.host, props.host)) return
  if (request.mode !== undefined && request.mode !== (props.activeContentControlPopupMode ?? 'value')) return
  const pending = pendingContentControlFocus
  if (pending && documentContentControlFocusTokenMatchesRequest(pending, request)) {
    pendingContentControlFocus = undefined
    if (!documentContentControlFocusCurrent(pending, { source: props.model, host: props.host,
      session: props.captureInputSession?.(), selection: props.selection })) return
  } else if (!contentControlRequestCurrent(request)) return
  focus()
}
const storyStyle = computed(() => {
  const target = props.story, entry = target && layout.value.pageHeaderFooters[target.page]
  if (!entry || entry.isParityBlank || !target) return { display: 'none' }
  const k = viewZoom.value / 100, off = sceneOffset(layout.value, viewport.value)
  const caret = documentStoryCaretRect(documentStoryLayoutLines(layout.value, target), props.storySelection?.end ?? 0)
  return { left: `${off.x + (caret?.x ?? entry.x) * k}px`, top: `${off.y + (caret?.y ?? (target.area === 'header' ? entry.headerTop : entry.footerBottom)) * k}px`, fontSize: `${Math.max(12, (caret?.height ?? 12) * k)}px` }
})
const spacerStyle = computed(() => ({ width: `${Math.max(viewport.value.width, documentHorizontalSceneExtent(layout.value, viewport.value))}px`, height: `${layout.value.height * viewZoom.value / 100}px` }))
const scrollbarViewAllowed = computed(() => resolveDocumentPermission(props.model.permissionRules ?? [], props.permissionContext
  ?? { documentId: props.model.id ?? '', userId: 'local-user' }, 'view').allowed)
const documentScrollbars = useDocumentScrollbar({ model: () => props.model, root: () => scrollRef.value, viewport: () => viewport.value,
  config: () => effectiveScrollbarConfig.value, user: () => props.permissionContext?.userId, host: () => props.inspectionHost ?? props.host,
  active: () => active && !disposed && documentVisible.value && scrollbarViewAllowed.value,
  page: () => !preview.value && !composing.value && !storyComposing.value && !inspectionActive.value && layoutSource === props.model
    && fontsReady && fontSet?.status !== 'loading' && documentUsesTraditionalPagination(props.model)
    ? documentViewportLocation(layout.value, viewport.value).pageIndex : undefined,
  changed: phase => syncViewport('scroll', phase), redraw: requestDraw })
function applyTableOffsets(changes: readonly { tableId: string; value: number }[]) {
  if (!changes.every(change => tableWindowViewAllowed(change.tableId))) return false
  let next: Map<string, number> | undefined
  for (const { tableId, value } of changes) {
    if (((next ?? tableOffsets.value).get(tableId) ?? 0) === value) continue
    next ??= new Map(tableOffsets.value)
    if (value) next.set(tableId, value)
    else next.delete(tableId)
  }
  if (next) {
    tableOffsets.value = next
    requestDraw()
  }
  return true
}
function setTableScrollOffset(tableId: string, value: number) {
  applyTableOffsets([{ tableId, value }])
}
function selectedTableWindowKey() {
  if (mobileTableSliceKey.value) return mobileTableSliceKey.value
  if (desktopTableSliceKey.value) return desktopTableSliceKey.value
  const view = displaySelection.value.tableSelection
  if (!view) return
  for (const region of tableWindows.value.values()) {
    if (region.tableId !== view.tableId) continue
    if (view.pageAffinity === undefined || editingLayout.value.tableFragments?.some(item => item.page === view.pageAffinity
      && documentTableTouchKey(item) === region.key)) return region.key
  }
}
function tableViewportEnabled() {
  return active && !disposed && (!props.host || !!storyTableHost.value) && !legacyStoryActive.value && !inspectionActive.value && !freehandMode.value
    && !composing.value && !storyComposing.value && scrollbarViewAllowed.value && layoutSource === displayModel.value
}
function tableWindowViewAllowed(tableId: string) {
  const context = props.permissionContext ?? { documentId: props.model.id ?? '', userId: 'local-user' }
  return resolveDocumentPermission(props.model.permissionRules ?? [], context, 'view',
    permissionTargetsForBlock(editingModel.value, tableId)).allowed
}
const tableScrollLocked = computed(() => !!props.tableCommandLocked?.(DOCUMENT_TABLE_VIEWPORT_COMMANDS.setScrollLeft))
const tableScroll = createDocumentTableScrollController({
  allowed: tableWindowViewAllowed,
  enabled: () => tableWindows.value.size > 0 && !tableScrollLocked.value && tableViewportEnabled(),
  regions: () => tableWindows.value.values(), scale: () => viewport.value.zoom / 100,
  activeKey: selectedTableWindowKey, element: () => scrollRef.value, origin: () => sceneOffset(layout.value, viewport.value),
  point: event => coordinatesFromEvent(event), offset: setTableScrollOffset, draw: requestDraw,
})
watch([pagePresentationLayout, tableCanvasZoom, tableCanvasWidth, tableCanvasLeft, tableCanvasAlign, tableCanvasPadding,
  () => props.model, () => props.host, () => props.inspectionHost, scrollbarViewAllowed, tableScrollLocked], () => tableScroll.cancel())
function reconcileTableScroll() {
  if (layoutController || layoutSource !== props.model || inspectionActive.value || preview.value || tableCanvasWidth.value <= 1) return
  bodyTableOffsets.value = reconcileDocumentTableOffsets(bodyTableOffsets.value, bodyTableWindows.value.values())
  if (storyTableHost.value) storyTableOffsets.value = reconcileDocumentTableOffsets(storyTableOffsets.value, tableWindows.value.values())
}
watch([tableCanvasWidth, tableCanvasZoom, tableCanvasAlign, tableCanvasPadding, pagePresentationLayout], reconcileTableScroll)
function columnRevealTarget(tableId: string) {
  const view = displaySelection.value.tableSelection
  return documentTableColumnTarget(tableSourceLayout.value.tableFragments ?? [], tableWindows.value, tableId,
    mobileTableSliceKey.value ?? desktopTableSliceKey.value, view?.tableId === tableId ? view.pageAffinity : undefined)
}
function currentTableViewport(tableId: string) {
  if (!tableViewportEnabled() || layoutController || layoutSource !== props.model || preview.value) return
  const key = tableScroll.draggingKey ?? selectedTableWindowKey()
  const regions = [...tableWindows.value.values()].filter(item => item.tableId === tableId)
  const region = regions.find(item => item.key === key) ?? regions[0]
  if (!region) return
  const fragment = tableSourceLayout.value.tableFragments?.find(item => documentTableTouchKey(item) === region.key)
  if (fragment) return { region, fragment }
}
function applyTablePosition(tableId: string, change: ReturnType<typeof documentTableViewportChange>) {
  if (!tableViewportEnabled() || layoutController || layoutSource !== props.model || preview.value
    || tableScroll.dragging || !tableWindowViewAllowed(tableId)) return false
  if (props.tableCommandLocked?.('scrollLeft' in change ? DOCUMENT_TABLE_VIEWPORT_COMMANDS.setScrollLeft : DOCUMENT_TABLE_VIEWPORT_COMMANDS.ensureColumns)) return false
  if ('scrollLeft' in change) {
    const current = currentTableViewport(tableId)
    if (!current) return false
    return applyTableOffsets([{ tableId, value: Math.max(0, Math.min(current.region.maxScroll, change.scrollLeft)) }])
  }
  const fragment = columnRevealTarget(tableId)
  if (!fragment) return false
  const changes = documentTableColumnOffsets(fragment, tableWindows.value, change.startColumn, change.endColumn)
  return !!changes && applyTableOffsets(changes)
}
function positionTable(id: DocumentTableViewportCommandId, input: DocumentTableUiInput) {
  const change = documentTableViewportChange(id, input)
  return !!input.tableId && sameDocumentBlockHost(input.host, props.host) && applyTablePosition(input.tableId, change)
}
const tableCanvasActive = ref(true)
watch([() => props.studio, () => props.model, tableCanvasActive, storyTableHost], ([studio, model, enabled, host], _, cleanup) => {
  if (!studio || !enabled || !model.id) return
  const binding = bindDocumentTableViewport(studio, model, {
    read(tableId) {
      const current = currentTableViewport(tableId)
      if (!current) return null
      const { region, fragment } = current
      return { tableId, page: fragment.page, viewportLeft: region.x, viewportWidth: region.width,
        leadingInsetLeft: region.leading, contentWidth: region.virtualWidth - region.leading,
        scrollLeft: region.scrollLeft, maxScrollLeft: region.maxScroll, isDraggingScrollbar: tableScroll.draggingKey === region.key }
    },
    apply: applyTablePosition,
  }, host)
  cleanup(() => binding.dispose())
}, { immediate: true, flush: 'sync' })
const scrollbarTooltip = documentScrollbars.tooltip
const scrollbarTooltipLabel = computed(() => {
  const locale = (props.locale ?? 'zh-CN').replaceAll('_', '-') as OfficeLocale
  const key = 'docs-ui.statistics.currentPage', fallback = documentFooterLocales[locale]?.[key] ?? '第 {0} 页'
  const label = props.translate?.(key, fallback) ?? fallback
  return scrollbarTooltip.value ? label.replace(/\{0\}/gu, new Intl.NumberFormat(props.region ?? locale).format(scrollbarTooltip.value.page + 1)) : ''
})
const inputStyle = computed(() => {
  const caret = caretRect(editingLayout.value, displaySelection.value.focus)
  const view = displaySelection.value.tableSelection
  const selectedCell = view && documentTableSelectionFocusCell(editingLayout.value, displaySelection.value, tableKeyboardCursor?.focus, mobileTableSlice.value ?? desktopTableSlice.value)
  const offset = sceneOffset(layout.value, viewport.value)
  return {
    left: `${offset.x + (selectedCell?.x ?? caret?.x ?? 0) * viewZoom.value / 100}px`,
    top: `${offset.y + (selectedCell?.y ?? caret?.y ?? 0) * viewZoom.value / 100}px`,
    fontSize: `${Math.max(12, (caret?.height ?? 18) * viewZoom.value / 100)}px`,
  }
})
const pasteOptionsPosition = computed(() => {
  if (!props.pasteOptionsMode || readOnly.value || composing.value || storyComposing.value) return
  const selection = displaySelection.value, view = viewport.value
  const rectangle = selection.tableSelection
    ? documentTableSelectionFocusCell(editingLayout.value, selection, tableKeyboardCursor?.focus, mobileTableSlice.value ?? desktopTableSlice.value)
    : lineForPoint(editingLayout.value, selection.focus) && caretRect(editingLayout.value, selection.focus)
  if (!rectangle) return
  const offset = sceneOffset(layout.value, view), scale = viewZoom.value / 100
  const x = offset.x + rectangle.x * scale, y = offset.y + (rectangle.y + rectangle.height) * scale
  if (x < 0 || x >= view.width || y < 0 || y >= view.height) return
  return { x, y: y + 30 < view.height ? y + 6 : Math.max(0, y - 30) }
})
const hyperlinkInfoPosition = computed(() => {
  const info = props.hyperlinkInfo
  if (!info) return undefined
  const infoLayout = sameDocumentBlockHost(info.host, props.host) ? editingLayout.value : documentLayoutForBlockHost(layout.value, info.host)
  const line = lineForPoint(infoLayout, info.link.selection.anchor)
  if (!line) return undefined
  const rect = caretRect(infoLayout, info.link.selection.anchor), offset = sceneOffset(layout.value, viewport.value), scale = viewZoom.value / 100
  return rect ? { x: offset.x + rect.x * scale, y: offset.y + (rect.y + rect.height) * scale } : undefined
})
const noteHoverStyle = computed(() => {
  const hover = noteHover.value
  if (!hover) return { display: 'none' }
  const offset = sceneOffset(layout.value, viewport.value), scale = viewZoom.value / 100
  return { left: `${offset.x + hover.glyph.rect.x * scale}px`, top: `${offset.y + hover.glyph.rect.y * scale}px`,
    width: `${Math.max(1, hover.glyph.rect.width * scale)}px`, height: `${Math.max(1, hover.glyph.rect.height * scale)}px` }
})

const chartContentHover = useDocumentChartHover({ model: () => props.model, owner: () => props.watermarkOwner ?? props.model.id ?? props.model,
  host: () => props.host, layout: () => layout.value, viewport: () => viewport.value, root: () => scrollRef.value ?? undefined,
  objects: point => {
    const shape = documentShapeAtPoint(shapeRaster.sources.value, point.x, point.y, props.host, true, true)
    return contentDrawingObjects.value.filter(object => object.ref.kind !== DocDrawingKind.Shape || !!shape && object.ref.id === shape.shape.id && object.key === shape.key)
  }, sources: () => chartRender.sources.value, contentAt: chartRender.contentAt,
  blocked: () => !active || disposed || composing.value || storyComposing.value || legacyStoryActive.value || freehandMode.value
    || !!drawingGesture.value || !!shapeGesture.value || !!imageGesture.value || selectionPointerId.value !== undefined })
const chartHover = chartContentHover.current
watch([() => props.permissionContext, () => props.model.permissionRules, readOnly], chartContentHover.clear, { deep: true, flush: 'sync' })
watch(() => props.model, () => { desktopSliceHint.value = undefined; clearHyperlinkHover(); clearNoteHover(); hoverTable.value = undefined; cancelSelectionDrag(); tableKeyboardCursor = undefined; if (composing.value && !bodyCompositionCurrent()) cancelBodyComposition(); if (!composing.value && !storyComposing.value) preview.value = null; relayout() }, { deep: false })
watch(() => props.story, story => { if (story && composing.value) cancelBodyComposition(); hoverTable.value = undefined; cancelSelectionDrag(); tableKeyboardCursor = undefined; requestDraw() })
watch(() => props.storySelection, requestDraw, { deep: true })
watch([() => props.host, () => props.inspectionHost], ([nextHost, nextInspection], [previousHost, previousInspection]) => {
  if (sameDocumentBlockHost(nextHost, previousHost) && sameDocumentBlockHost(nextInspection, previousInspection)) return
  drawingControlOwner.clear()
  desktopSliceHint.value = undefined
  clearNoteHover(); cancelInput(false); preview.value = null; hoverTable.value = undefined; relayout()
  const source = props.model, host = props.host && { ...props.host }, session = props.captureInputSession?.(), restoreVersion = viewportRestoreVersion
  void nextTick(() => {
    const current = props.captureInputSession?.()
    if (disposed || !active || source !== props.model || !sameDocumentBlockHost(host, props.host)
      || session && (!current?.valid || current.generation !== session.generation || current.modelRevision !== session.modelRevision)) return
    // A search or outline jump can change the story while the panel owns keyboard focus.
    const activeElement = scrollRef.value?.ownerDocument.activeElement
    if (!activeElement?.closest('.find-replace-toolbar, .document-outline')) focus()
    if (restoreVersion === viewportRestoreVersion) ensureCaretVisible()
  })
}, { deep: true })
const compactTableTools = computed(() => usesCompactTableTools(viewport.value.width))
const tableTouchEnabled = computed(() => compactTableTools.value && contentControlActive.value && documentVisible.value
  && !legacyStoryActive.value && !readOnly.value && !composing.value && !storyComposing.value && !freehandMode.value)
const tableTouch = createDocumentTableTouchController({
  element: () => scrollRef.value,
  enabled: () => active && !disposed && tableTouchEnabled.value && layoutSource === displayModel.value,
  model: () => editingModel.value, layout: () => editingLayout.value, viewport: () => viewport.value,
  origin: () => sceneOffset(layout.value, viewport.value),
  permission: () => props.permissionContext ?? { documentId: props.model.id ?? '', userId: 'local-user' },
  windowAt: point => (!props.host || !!storyTableHost.value) && tableWindows.value.size
    ? documentTableTouchWindowAt(editingLayout.value, point, tableWindows.value.values()) : undefined,
  selection: () => props.selection, focusedTable: () => mobileFocusedTableId.value,
  setFocusedTable(id, key) {
    mobileFocusedTableId.value = id
    mobileTableSliceKey.value = key
  },
  syncScroll: () => syncViewport('scroll'),
  unresolved(selection) {
    if (props.selection !== selection) return
    inputElement()?.blur()
    focused.value = false
    caretVisible.value = false
    pendingCaretReveal = false
    tableKeyboardCursor = undefined
    hoverTable.value = undefined
    tableOverlay.value?.cancelInteraction()
    emit('unresolved-table-input', props.model, selection)
    requestDraw()
  },
  publish(selection, editing) {
    if (!editing) {
      inputElement()?.blur()
      focused.value = false
    }
    select(selection, editing)
    if (editing) void nextTick(() => {
      if (!props.selection.tableSelection && sameDocumentInputLocation({ kind: 'body', selection },
        { kind: 'body', selection: props.selection })) focus()
    })
  },
})
function revealTablePanelTarget() {
  const note = props.noteTableFocus, element = scrollRef.value, view = note?.tableSelection ?? displaySelection.value.tableSelection
  if (!element || !view || !active || disposed || !tablePanel.value || tableTouch.pending || layoutSource !== displayModel.value) return
  const slice = note ? documentNoteTablePanelSlice(editingLayout.value, note, noteMobileSlice.value ?? noteTableSliceKey.value) : mobileTableSlice.value
  if (note && !captureNoteOverlayGesture(true)?.() || (note || mobileTableSliceKey.value) && !slice) return
  const focusCell = !note && !slice && documentTableSelectionFocusCell(editingLayout.value, displaySelection.value)
  const table = slice ?? (focusCell && editingLayout.value.tableFragments?.find(fragment => fragment.tableId === view.tableId
    && fragment.page === focusCell.page && fragment.sectionId === focusCell.sectionId && fragment.column === focusCell.column
    && fragment.sectionFragment === focusCell.sectionFragment && fragment.depth === (focusCell.depth ?? 0)))
  if (!table) return
  const rect = documentTableVisibleRect(table), zoom = viewport.value.zoom / 100
  const origin = sceneOffset(layout.value, { ...viewport.value, scrollLeft: element.scrollLeft, scrollTop: element.scrollTop })
  const delta = documentTablePanelScroll({ x: rect.x * zoom + origin.x, y: rect.y * zoom + origin.y,
    width: rect.width * zoom, height: rect.height * zoom }, { width: element.clientWidth, height: element.clientHeight })
  if (!delta.x && !delta.y) return
  tableTouch.stopInertia()
  element.scrollLeft += delta.x
  element.scrollTop += delta.y
  syncViewport('selection')
}
let panelBinding: ReturnType<typeof attachDocumentTablePanel>
watch([viewportContainerRef, viewportRootRef, () => tablePanel.value?.element, contentControlActive], ([container, canvas, panel, enabled], _, cleanup) => {
  if (!enabled || !container || !canvas || !panel) return
  panelBinding = attachDocumentTablePanel(container, canvas, panel, () => !!tablePanel.value?.dragging, revealTablePanelTarget)
  cleanup(() => { panelBinding?.dispose(); panelBinding = undefined })
}, { flush: 'post' })
watch(() => tablePanel.value?.dragging, () => panelBinding?.schedule(), { flush: 'post' })
// Refresh only after the viewport has published the new physical layout.
watch(pagePresentationLayout, () => tableTouch.stopInertia())
watch(editingLayout, () => tableTouch.layoutChanged(), { flush: 'post' })
// Equivalent host permission objects can be republished with the selection.
// Only an actual context change should break the same-cell tap sequence.
watch([tableTouchEnabled, () => props.model.id, () => JSON.stringify(props.permissionContext), () => JSON.stringify(props.model.permissionRules)],
  () => tableTouch.cancel(true))
watch(editingModel, () => tableTouch.selectionChanged())
watch(() => props.selection, () => {
  tableTouch.selectionChanged()
  if (desktopSliceHint.value && !samePhysicalSelectionView(desktopSliceHint.value.view, props.selection.tableSelection)) desktopSliceHint.value = undefined
  clearNoteHover()
  const view = props.selection.tableSelection, range = tableKeyboardCursor?.range
  if (tableKeyboardCursor && (!view || view.tableId !== tableKeyboardCursor.tableId || view.range.startRow !== range!.startRow
    || view.range.endRow !== range!.endRow || view.range.startColumn !== range!.startColumn || view.range.endColumn !== range!.endColumn)) tableKeyboardCursor = undefined
  if (composing.value && !bodyCompositionCurrent()) cancelBodyComposition()
  const restoreVersion = viewportRestoreVersion
  caretVisible.value = true; requestDraw(); void nextTick(() => { if (restoreVersion === viewportRestoreVersion) ensureCaretVisible() })
}, { deep: true })
watch(() => props.captureInputSession?.(), () => {
  clearNoteHover()
  if (composing.value && !bodyCompositionCurrent()) cancelBodyComposition(false)
}, { flush: 'sync' })
watch([composing, storyComposing], ([body, story]) => {
  if (body || story) { clearNoteHover(); publishLayoutState() }
  else if (!disposed && active) publishLayoutState(true)
  requestDraw()
}, { flush: 'sync' })
watch(() => props.searchMatches, requestDraw, { deep: true })
watch(() => props.listTextRanges, ranges => {
  if (ranges?.length) clearListMarker()
  requestDraw()
})
watch(() => props.spellingMatches, requestDraw)
watch(revisionMarkers, requestDraw)
watch(() => props.remotePresence, requestDraw)
watch(() => props.permissionContext, requestDraw, { deep: true })
watch([() => props.permissionContext, readOnly, composing, storyComposing], () => {
  if (drawingGesture.value && !drawingsEditable()) cancelDrawingGesture()
  if (shapeGesture.value && !shapeEditable(shapeGesture.value.shape.shape.id)) cancelShapeGesture()
  if (imageGesture.value && !imageTargetCurrent(imageGesture.value.target)) cancelImageGesture()
  chartContentHover.clear()
  if (!drawingGesture.value && !shapeGesture.value && !imageGesture.value) drawingCursor.value = undefined
  requestDraw()
}, { deep: true, flush: 'sync' })
watch(readOnly, readonly => { if (readonly) cancelInput(false); requestDraw() }, { flush: 'sync' })
watch(codeScrollOffsets, requestDraw)
watch([() => props.model.id, () => props.studio, () => props.permissionContext?.userId], () => {
  tableScroll.cancel()
  drawingControlOwner.clear()
  bodyTableOffsets.value = new Map()
  storyTableOffsets.value = new Map()
  codeScrollOffsets.value = {}
  clearContentControlHover()
})
watch(documentWorkerFactories, workers => {
  layoutController?.abort(); textPreparation.dispose()
  textPreparation = new DocumentTextPreparation(undefined, undefined, workers)
  if (!disposed && active) relayout()
}, { flush: 'sync' })
watch(interactionTheme, requestDraw)
watch(workbenchColors, requestDraw)
watch(() => props.activeContentControlId, () => {
  if (composing.value && !bodyCompositionCurrent()) cancelBodyComposition(false)
  requestDraw()
}, { flush: 'sync' })
watch([tablePreview, tableDeleteHeaders, mobileFocusedTableId, mobileTableSliceKey], requestDraw)
watch(watermarkCanvas.sceneOptions, requestDraw)
watch(authorWatermarkCanvas.sources, requestDraw)
watch(shapeRaster.sources, requestDraw)
watch(chartRender.sources, requestDraw)
watch(chartContentHover.overlay, requestDraw, { flush: 'sync' })
watch(() => props.selectedShapeId, () => {
  if (shapeGesture.value && props.selectedShapeId !== shapeGesture.value.target.shapeId) cancelShapeGesture()
  requestDraw()
})
const caretBlinkEnabled = computed(() => {
  if (props.noteTableFocus || props.noteObjectFocus || !contentControlActive.value || !documentVisible.value || !hasVisibleCaret.value || !focused.value) return false
  if (legacyStoryActive.value && props.story) {
    const range = props.storySelection ?? storyRange()
    return !readOnly.value && !props.storyReadonly && range.start === range.end
  }
  if (bodyTextReadOnly.value || selectedImageFrame.value || canvasShape.value || selectedDrawings.value.length || !selectionCollapsed(displaySelection.value)) return false
  const rules = props.model.permissionRules ?? [], permission = props.permissionContext ?? { documentId: props.model.id ?? '', userId: 'local-user' }
  if (rules.length || permission.defaultAllow === false) {
    const targets = permissionTargetsForSelection(editingModel.value, displaySelection.value)
    if (!resolveDocumentPermission(rules, permission, 'edit', targets).allowed) return false
  }
  return true
})
watch(caretBlinkEnabled, enabled => {
  caretBlink.setEnabled(enabled)
  // ONLYOFFICE sdkjs 9d213886, word/Drawing/DrawingDocument.js:2557 DrawTarget:
  // view restrictions keep the position visible without blinking. A restriction
  // arriving in the hidden phase must not leave the caret permanently hidden.
  const changed = !caretVisible.value
  caretVisible.value = true
  if (changed && documentVisible.value) scheduleDraw()
}, { immediate: true, flush: 'sync' })
watch(()=>props.selectedDrawingRefs,()=>{if(drawingGesture.value&&!drawingGestureCurrent())cancelDrawingGesture();requestDraw()},{deep:true})
watch(()=>[props.model,props.host,viewZoom.value],cancelDrawingGesture)
watch(() => [props.model, props.host, viewZoom.value], cancelShapeGesture)
watch([viewZoom, horizontalView, () => fitOptions.value.mode, () => fitOptions.value.target, fitAvailableWidth] as const, ([zoom, horizontal, mode], previous) => {
  clearNoteHover()
  cancelSelectionDrag()
  documentScrollbars.cancel(); cancelDrawingGesture(); cancelShapeGesture(); cancelImageGesture(); freehand.cancel()
  closeObjectContexts(); clearHyperlinkHover(); chartContentHover.clear()
  tableOverlay.value?.cancelInteraction()
  const previousView = viewport.value
  const offset = zoomedDocumentScrollOffset(layout.value, previousView, zoom)
  // DocPageLayoutService resets X when applying fit positioning, including
  // target/padding changes; normal user zoom retains its existing anchor.
  if (mode === 'fit-width' || previous[2] !== mode || previous[3] !== fitOptions.value.target) offset.left = 0
  const source = displayModel.value, sourceModel = props.model, canonical = sourceLayout.value,
    root = scrollRef.value, renderHost = hostRef.value, host = props.host && { ...props.host },
    inspection = props.inspectionHost && { ...props.inspectionHost }, user = props.permissionContext?.userId,
    generation = layoutGeneration, restoreVersion = viewportRestoreVersion, version = ++viewTransformVersion
  viewport.value = { ...viewport.value, zoom, ...horizontal }
  requestDraw()
  void nextTick(() => {
    if (!root?.isConnected || !renderHost?.isConnected || root !== scrollRef.value || renderHost !== hostRef.value
      || disposed || !active || !scrollbarViewAllowed.value || viewZoom.value !== zoom || version !== viewTransformVersion
      || restoreVersion !== viewportRestoreVersion || sourceModel !== props.model || source !== displayModel.value
      || canonical !== sourceLayout.value || generation !== layoutGeneration || layoutSource !== source
      || user !== props.permissionContext?.userId || !sameDocumentBlockHost(host, props.host)
      || !sameDocumentBlockHost(inspection, props.inspectionHost)) return
    // Zoom can move the outline from a dock into an overlay in this same render.
    root.scrollLeft = mode !== 'fit-width' && previous[2] === mode && previous[3] === fitOptions.value.target
      && root.clientWidth !== previousView.width
      ? zoomedDocumentScrollOffset(layout.value, previousView, zoom, undefined, root.clientWidth).left : offset.left
    root.scrollTop = offset.top
    syncViewport('zoom')
  })
}, { flush: 'pre' })
watch([() => props.container, () => fitOptions.value.target, () => props.model,
  () => props.permissionContext?.userId, scrollbarViewAllowed, scrollRef], bindFitContainer, { flush: 'post' })
watch([() => props.pageLayoutType, () => props.pageMarginLeft, () => props.pageMarginTop] as const, (_current, previous) => {
  documentScrollbars.cancel(); cancelDrawingGesture(); cancelShapeGesture(); cancelImageGesture(); freehand.cancel(); cancelSelectionDrag()
  tableOverlay.value?.cancelInteraction(); closeObjectContexts(); clearHyperlinkHover(); clearNoteHover()
  const before = projectDocumentPagePresentation(sourceLayout.value,
    { pageLayoutType: previous[0], pageMarginLeft: previous[1], pageMarginTop: previous[2] })
  const view = viewport.value, location = documentViewportLocation(before, view), page = location.pageIndex === undefined ? undefined : before.pages[location.pageIndex]
  const ratio = viewZoom.value / 100, offset = sceneOffset(before, view)
  const anchor = page && ratio > 0 && { index: page.index,
    x: Math.max(0, Math.min(page.width, (view.width / 2 - offset.x) / ratio - page.x)),
    y: Math.max(0, Math.min(page.height, (view.height / 2 - offset.y) / ratio - page.y)) }
  const source = displayModel.value, sourceModel = props.model, canonical = sourceLayout.value,
    root = scrollRef.value, renderHost = hostRef.value, host = props.host && { ...props.host },
    inspection = props.inspectionHost && { ...props.inspectionHost }, user = props.permissionContext?.userId,
    generation = layoutGeneration, version = ++viewportRestoreVersion
  const current = () => !!root?.isConnected && !!renderHost?.isConnected && root === scrollRef.value && renderHost === hostRef.value
    && active && !disposed && scrollbarViewAllowed.value && sourceModel === props.model && source === displayModel.value
    && canonical === sourceLayout.value && generation === layoutGeneration && viewZoom.value / 100 === ratio
    && sameDocumentBlockHost(host, props.host) && sameDocumentBlockHost(inspection, props.inspectionHost)
    && user === props.permissionContext?.userId && version === viewportRestoreVersion && layoutSource === source
  pendingScrollRestore = undefined
  if (current()) {
    emit('layout', pagePresentationLayout.value, source, canvasOwner)
    publishLayoutState(!layoutController)
  }
  requestDraw()
  void nextTick(() => {
    if (!current() || !root) return
    const next = anchor && layout.value.pages[anchor.index]
    if (next && anchor) {
      const origin = sceneOffset(layout.value, { ...viewport.value, scrollLeft: 0, scrollTop: 0 })
      root.scrollLeft = Math.max(0, origin.x + (next.x + anchor.x) * ratio - view.width / 2)
      root.scrollTop = Math.max(0, (next.y + anchor.y) * ratio - view.height / 2)
    }
    syncViewport('layout')
  })
})

onActivated(() => { active = true; tableCanvasActive.value = true; contentControlActive.value = true; void nextTick(() => {
  if (!active || disposed || !scrollRef.value?.isConnected) return
  bindFitContainer(); resize(); relayout()
}) })
onDeactivated(() => {
  cancelNoteTableTouch(true)
  notePointerNavigation++
  closeObjectContexts()
  drawingControlOwner.clear()
  chartContentHover.clear()
  clearHyperlinkHover()
  active = false
  tableCanvasActive.value = false
  tableScroll.cancel()
  tableTouch.cancel(true)
  disconnectFitContainer()
  clearContentControlHover()
  layoutController?.abort(); layoutController = undefined; clearLayoutProgress()
  cancelDrawingGesture();cancelShapeGesture()
  freehand.cancel()
  publishLayoutState()
  nextPasteMode = 'source'
  cancelImageGesture(); imageContextPoint.value = undefined
  clearNoteHover()
  pendingContentControlFocus = undefined
  contentControlActive.value = false
  contentControlOverlay.value?.cancelInteraction()
  structuredOverlay.value?.cancelInteraction()
  cancelBodyComposition()
  cancelStoryInput()
  focused.value = false
  inputRef.value?.blur()
  storyElement()?.blur()
  if (selectionPointerId.value != null && scrollRef.value?.hasPointerCapture(selectionPointerId.value)) scrollRef.value.releasePointerCapture(selectionPointerId.value)
  selectionPointerId.value = undefined
  dragAnchor = undefined
  tableDragAnchor = undefined
  storyDragAnchor = undefined
  cancelDragAutoscroll()
  tableOverlay.value?.cancelInteraction()
  cancelAnimationFrame(frame)
  frame = 0
  surface?.resize(0, 0, window.devicePixelRatio || 1)
  preparedScene = undefined
  hasVisibleCaret.value = false
  lastSurfaceSize = undefined
})

onMounted(async () => {
  if (!hostRef.value || !scrollRef.value) return
  viewportDocument = hostRef.value.ownerDocument
  viewportDocument.addEventListener('visibilitychange', onDocumentVisibilityChange)
  viewportDocument.defaultView?.addEventListener('blur',cancelObjectUiOnBlur)
  onDocumentVisibilityChange()
  fontSet = hostRef.value.ownerDocument.fonts
  fontRegistry = new DocumentFontRegistry(hostRef.value.ownerDocument)
  glyphRaster = new DocumentGlyphRasterOwner(hostRef.value.ownerDocument)
  resourceDocumentId = props.model.id
  measurer.dispose?.(); measurer = createTextMeasurer(hostRef.value.ownerDocument)
  fontsReady = !fontSet
  fontSet?.addEventListener('loading', fontsLoading)
  fontSet?.addEventListener('loadingdone', fontsChanged)
  fontSet?.addEventListener('loadingerror', fontsChanged)
  void fontSet?.ready.then(() => { if (!disposed) fontsChanged() })
  bindFitContainer()
  resize()
  relayout()
  try {
    const nextSurface = await createRenderSurface(hostRef.value, { preferredBackend: 'webgpu', onBackendChange: (value) => {
      backend.value = value
      // Recovery replaces the backend canvas even at the same viewport size.
      // The surface replays its last scene; refresh our prepared owner as well.
      requestDraw()
    } })
    if (disposed) { nextSurface.dispose(); return }
    surface = nextSurface
    backend.value = nextSurface.backend
    lastSurfaceSize = undefined
    resize()
    resizeObserver = new ResizeObserver(resize)
    resizeObserver.observe(scrollRef.value)
    watchDevicePixelRatio()
    window.addEventListener('resize', onViewportResize)
    window.visualViewport?.addEventListener('resize', onViewportResize)
  } catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
})

onUnmounted(() => {
  cancelNoteTableTouch(true)
  tableScroll.cancel()
  tableTouch.cancel(true)
  closeObjectContexts()
  viewportDocument?.defaultView?.removeEventListener('blur',cancelObjectUiOnBlur)
  drawingControlOwner.clear()
  disposed = true
  disconnectFitContainer()
  clearContentControlHover()
  layoutController?.abort(); layoutController = undefined; clearLayoutProgress(); textPreparation.dispose()
  fontRegistry?.dispose(); glyphRaster?.dispose(); fontRegistry = undefined; glyphRaster = undefined
  measurer.dispose?.()
  clearHyperlinkHover()
  cancelDrawingGesture();cancelShapeGesture()
  publishLayoutState()
  fontSet?.removeEventListener('loading', fontsLoading)
  fontSet?.removeEventListener('loadingdone', fontsChanged)
  fontSet?.removeEventListener('loadingerror', fontsChanged)
  cancelImageGesture()
  structuredOverlay.value?.cancelInteraction()
  clearNoteHover()
  pendingContentControlFocus = undefined
  cancelDragAutoscroll()
  cancelBodyComposition()
  cancelStoryInput()
  resizeObserver?.disconnect()
  dprQuery?.removeEventListener('change', onDevicePixelRatioChange)
  window.removeEventListener('resize', onViewportResize)
  window.visualViewport?.removeEventListener('resize', onViewportResize)
  viewportDocument?.removeEventListener('visibilitychange', onDocumentVisibilityChange)
  caretBlink.dispose()
  cancelAnimationFrame(frame)
  surface?.dispose()
  preparedScene = undefined
  hasVisibleCaret.value = false
  images.forEach((image) => { image.onload = null; image.onerror = null; image.src = '' })
})

function disconnectFitContainer() {
  fitContainerGeneration++
  fitContainerObserver?.disconnect()
  fitContainerObserver = undefined
  fitContainerElement = undefined
}

function fitContainerMeasurement(element: HTMLElement | undefined): number | undefined {
  const width = element?.isConnected ? element.clientWidth : undefined
  return width != null && Number.isFinite(width) && width > 0 ? width : undefined
}

function bindFitContainer() {
  disconnectFitContainer()
  const root = scrollRef.value, renderHost = hostRef.value
  if (!active || disposed || !root?.isConnected || !renderHost?.isConnected || !scrollbarViewAllowed.value) return
  const element = fitOptions.value.target === 'container' ? resolveDocumentFitContainer(props.container, root.ownerDocument) : undefined
  fitContainerElement = element
  fitContainerWidth.value = fitContainerMeasurement(element)
  if (!element) return
  const generation = fitContainerGeneration, source = props.model, user = props.permissionContext?.userId,
    configured = props.container
  fitContainerObserver = new ResizeObserver(() => {
    if (!active || disposed || generation !== fitContainerGeneration || element !== fitContainerElement
      || root !== scrollRef.value || renderHost !== hostRef.value || !root.isConnected || !renderHost.isConnected
      || source !== props.model || user !== props.permissionContext?.userId || configured !== props.container
      || !scrollbarViewAllowed.value) return
    fitContainerWidth.value = fitContainerMeasurement(element)
  })
  fitContainerObserver.observe(element)
}

function resize() {
  if (!scrollRef.value) return
  if (active && !disposed && scrollbarViewAllowed.value) {
    const element = fitOptions.value.target === 'container' ? resolveDocumentFitContainer(props.container, scrollRef.value.ownerDocument) : undefined
    if (element !== fitContainerElement) bindFitContainer()
    else fitContainerWidth.value = fitContainerMeasurement(element)
  }
  const width = scrollRef.value.clientWidth
  const height = scrollRef.value.clientHeight
  const previous = viewport.value
  if (previous.width > 1 && previous.width !== width && width > 0 && fitOptions.value.mode !== 'fit-width'
    && previous.scrollLeft === scrollRef.value.scrollLeft && previous.scrollLeft > 0) {
    scrollRef.value.scrollLeft = zoomedDocumentScrollOffset(layout.value, previous, previous.zoom, undefined, width).left
  }
  const dpr = Math.max(1, window.devicePixelRatio || 1)
  viewport.value = { ...viewport.value, width, height, scrollLeft: scrollRef.value.scrollLeft, scrollTop: scrollRef.value.scrollTop }
  if (surface && (lastSurfaceSize?.width !== width || lastSurfaceSize.height !== height || lastSurfaceSize.dpr !== dpr)) {
    surface.resize(width, height, dpr)
    lastSurfaceSize = { width, height, dpr }
  }
  publishViewport('resize')
  requestDraw()
}

function watchDevicePixelRatio() {
  dprQuery?.removeEventListener('change', onDevicePixelRatioChange)
  dprQuery = window.matchMedia(`(resolution: ${window.devicePixelRatio || 1}dppx)`)
  dprQuery.addEventListener('change', onDevicePixelRatioChange, { once: true })
}

function onDevicePixelRatioChange() {
  watchDevicePixelRatio()
  resize()
}

function onViewportResize() {
  watchDevicePixelRatio()
  resize()
}

function onDocumentVisibilityChange() {
  documentVisible.value = viewportDocument?.visibilityState !== 'hidden'
  if(!documentVisible.value)cancelObjectUiOnBlur()
  if (documentVisible.value) scheduleDraw()
}
function cancelObjectUiOnBlur(){cancelNoteTableTouch();notePointerNavigation++;cancelSelectionDrag();tableScroll.cancel();tableTouch.cancel();closeObjectContexts();imageSelectionRequest++;cancelDrawingGesture();cancelShapeGesture();cancelImageGesture();documentScrollbars.cancel()}

function relayout() {
  if (disposed || !active || !hostRef.value) return
  preparedScene = undefined
  hasVisibleCaret.value = false
  layoutGeneration++
  layoutController?.abort(); clearLayoutProgress()
  const controller = new AbortController(), generation = layoutGeneration, source = displayModel.value,
    sourceModel = props.model, inspection = inspectionActive.value ? props.inspectionHost : undefined, fontGeneration = fontVersion
  layoutController = controller
  if (resourceDocumentId !== sourceModel.id) {
    fontRegistry?.dispose(); glyphRaster?.dispose(); textPreparation.clear()
    fontRegistry = new DocumentFontRegistry(hostRef.value.ownerDocument)
    glyphRaster = new DocumentGlyphRasterOwner(hostRef.value.ownerDocument)
    resourceDocumentId = sourceModel.id; layoutSource = undefined; sourceLayout.value = emptyLayout()
    for (const image of images.values()) { image.onload = null; image.onerror = null; image.src = '' }
    images.clear()
    surface?.render({ width: viewport.value.width, height: viewport.value.height, background: token.value.colorBgLayout, commands: [] })
  }
  const registry = fontRegistry ??= new DocumentFontRegistry(hostRef.value.ownerDocument)
  publishLayoutState()
  const current = () => !disposed && active && !controller.signal.aborted && generation === layoutGeneration && source === displayModel.value
    && sourceModel === props.model && fontGeneration === fontVersion
  const onProgress = (progress?: DocumentPreparationProgress) => {
    if (!current()) return
    layoutPreparationProgress = progress
    layoutProgressFrame ??= requestAnimationFrame(() => {
      layoutProgressFrame = undefined
      if (current()) publishLayoutState()
    })
  }
  void registry.prepare(source, { signal: controller.signal, isCurrent: current,
    onProgress: (completed, total) => onProgress({ phase: 'fonts', completed, total }) }).then(fonts => {
    if (!current()) return undefined
    // This compute revision identifies the display-layout generation, including
    // composition previews; it is not the persisted content revision.
    const options = { documentId: sourceModel.id ?? 'docs-layout', modelRevision: generation,
      signal: controller.signal, isCurrent: current, fonts, onProgress }
    return inspection
      ? textPreparation.layout(prepared => layoutDocumentBlockHostInspection(source, inspection, prepared), measurer, options)
      : textPreparation.layoutModel(source, measurer, options)
  }).then(prepared => {
    if (!prepared || !current()) return
    layoutController = undefined; clearLayoutProgress(); layoutSource = source; sourceLayout.value = prepared
    publishPreparedLayout(source, generation)
  }).catch(cause => {
    if (!current()) return
    layoutController = undefined; clearLayoutProgress(); publishLayoutState()
    error.value = cause instanceof Error ? cause.message : String(cause)
  })
}

function publishPreparedLayout(source: DocumentModel, generation: number) {
  reconcileTableScroll()
  codeScrollOffsets.value = clampDocumentCodeScrollOffsets(tableLayout.value, codeScrollOffsets.value, sourceCodeScrollRegions.value)
  const oleImages = new Set(officeOleCarriers(source).filter(carrier => carrier.kind === 'document').map(carrier => carrier.kind === 'document' ? carrier.imageId : undefined))
  const layoutImages = [...layout.value.images, ...(layout.value.auxiliaryContent ?? []).flatMap(content => content.images),
    ...(layout.value.noteDecorations ?? []).flatMap(content => content.images)].filter(image => !oleImages.has(image.blockId))
  const sources = new Set(layoutImages.map((image) => image.src))
  for (const [src, image] of images) {
    if (sources.has(src)) continue
    image.onload = null
    image.onerror = null
    image.src = ''
    images.delete(src)
  }
  for (const image of layoutImages) {
    if (!image.src || images.has(image.src)) continue
    const source = new Image()
    source.crossOrigin = image.src.startsWith('data:') || image.src.startsWith('blob:') ? null : 'anonymous'
    source.onload = () => { if (!disposed && images.get(image.src) === source) requestDraw() }
    source.onerror = () => { if (!disposed && images.get(image.src) === source) { emit('notify', `图片无法载入：${image.alt || image.src.slice(0, 80)}`); requestDraw() } }
    images.set(image.src, source)
    source.src = image.src
  }
  emit('layout', pagePresentationLayout.value, source, canvasOwner)
  publishLayoutState(true)
  publishViewport('layout')
  void nextTick(() => {
    if (!disposed && active && layoutSource === displayModel.value && generation === layoutGeneration) {
      syncViewport('layout')
      if (pendingCaretReveal && !pendingScrollRestore) ensureCaretVisible()
    }
  })
  applyPendingScrollRestore()
  requestDraw()
}

function requestDraw() {
  preparedScene = undefined
  scheduleDraw()
}

function scheduleDraw() {
  if (frame || disposed || !active) return
  frame = requestAnimationFrame(() => {
    frame = 0
    if (disposed || !active || layoutSource !== displayModel.value) return
    if (!surface || viewport.value.width <= 0 || viewport.value.height <= 0) {
      hasVisibleCaret.value = false
      return
    }
    if (!preparedScene) {
      preparedScene = prepareScene()
      hasVisibleCaret.value = preparedScene.visible !== preparedScene.hidden
    }
    const scene = caretVisible.value ? preparedScene.visible : preparedScene.hidden
    surface.render(scene)
    viewportRootRef.value?.dispatchEvent(new CustomEvent('office-canvas-rendered', { bubbles: true }))
  })
}

function prepareScene() {
  const caretCommands: DrawCommand[] = []
  const inactiveText = drawingInstanceMissing.value || !!props.noteObjectFocus || !!props.noteTableFocus || !!props.tableInputCleared
  const scene = sceneFromDocument(displayModel.value, layout.value, viewport.value, { selection: displaySelection.value,
    tableFocus: props.noteTableFocus && props.noteTableFocus !== unresolvedNoteTable.value ? noteTableDragView.value ?? props.noteTableFocus.tableSelection : undefined, objectFocus: inactiveText,
    focused: focused.value, caretVisible: !inactiveText, caretCommands, composing: composing.value || storyComposing.value, images,
    listTextRanges: inactiveText || composing.value || storyComposing.value ? undefined : props.listTextRanges,
    listMarkerSelection: inactiveText ? undefined : selectedListMarker.value?.members,
    interactionTheme: interactionTheme.value,
    revisionMarkers: revisionMarkers.value,
    glyphRaster,
    remotePresence: displayModel.value === props.model ? props.remotePresence : undefined,
    authorWatermarks: authorWatermarkCanvas.sources.value,
    shapes: shapeRaster.sources.value, shapeSelection: canvasShape.value, shapeHandles: shapeEditable(),
    charts: chartRender.sources.value,
    chartHover: chartContentHover.overlay.value,
    permission:props.permissionContext,
    drawingSelection:selectedDrawings.value,drawingHandles:drawingsEditable(),drawingPreview:drawingPreview.value,drawingControls:drawingControls.value,
    ...(shapeGesture.value && shapePreview.value ? {shapePreview:{key:shapeGesture.value.shape.key,geometry:shapePreview.value}} : {}),
    imageSelection: imageGesturePreview.value?.rectangle ?? selectedImageFrame.value, imageSelectionKey:selectedImageControlKey.value, imageHandleColor: token.value.colorBgElevated,
    imageHandles: !imageReadOnly.value && imageGeometryState.value.available,
    ...(selectedImageMembers.value.length > 1 ? { imageSelections: selectedImageMembers.value.map(member => {
      const result = imageGesturePreview.value
      return result && 'updates' in result ? result.updates.find(update => update.imageId === member.imageId)?.rectangle ?? member.rectangle : member.rectangle
    }) } : {}),
    ...(imageGesture.value && imageGesturePreview.value ? { imagePreviews: 'updates' in imageGesturePreview.value
      ? imageGesturePreview.value.updates.map(update => ({ imageId: update.imageId, page: selectedImageMembers.value.find(member => member.imageId === update.imageId)?.rectangle.page,
        rectangle: update.rectangle, wrappingStyle: update.patch.wrappingStyle }))
      : [{ imageId: imageGesture.value.target.imageId, page: selectedImageRectangle.value?.page,
        rectangle: imageGesturePreview.value.rectangle, wrappingStyle: imageGesturePreview.value.patch.wrappingStyle }] } : {}),
    searchMatches: props.searchMatches,
    spellingMatches: !preview.value && !composing.value && !storyComposing.value ? props.spellingMatches : undefined, tocPrimaryColor: token.value.colorPrimary, formulaErrorColor: token.value.colorError, tableGesture: tablePreview.value,
    tableDeleteHeaders: tableDeleteHeaders.value, mobileFocusedTableId: tableTouchEnabled.value ? props.noteTableFocus
      ? noteMobileSlice.value ? props.noteTableFocus.tableSelection.tableId : undefined : mobileFocusedTableId.value : undefined,
    mobileTableSliceKey: tableTouchEnabled.value ? props.noteTableFocus ? noteMobileSlice.value : mobileTableSliceKey.value : undefined, desktopTableSliceKey: props.noteTableFocus ? noteTableSliceKey.value : desktopTableSliceKey.value,
    host: props.host, selectionModel: displayEditingModel.value, selectionLayout: editingLayout.value,
    ...(legacyStoryActive.value && props.story ? { story: { location: props.story, selection: props.storySelection ?? storyRange() } } : {}) })
  if (!legacyStoryActive.value) {
    // A repeated story outlines only its chosen replica; a body SDT can span pages.
    const targetForScene = (target?: DocumentContentControlHighlightTarget) => target && (props.host?.kind === DocHostKind.Story ? target : { controlId: target.controlId })
    const selected = targetForScene(selectedContentControlHighlight.value), hovered = targetForScene(contentControlHover.value)
    if (selected || hovered) appendDocumentContentControlScene(scene, contentControlGeometries.value, layout.value, viewport.value,
      { selected, hovered, primary: token.value.colorPrimary })
  }
  appendDocumentWatermarkScene(scene, watermarkCanvas.sceneOptions.value)
  const ink = freehand.preview(viewport.value.zoom / 100, sceneOffset(layout.value, viewport.value))
  if (ink) scene.commands.push(ink)
  const tableThumb = tableScroll.command()
  if (tableThumb) scene.commands.push(tableThumb)
  if (scrollbarViewAllowed.value) scene.commands.push(...documentScrollbarCommands(documentScrollbars.geometry(), {
    track: interactionTint(workbenchColors.value?.['gray.0'] ?? token.value.colorBgContainer, .5),
    border: interactionTint(workbenchColors.value?.['gray.0'] ?? token.value.colorBgContainer, .7),
    thumb: workbenchColors.value?.['gray.300'] ?? token.value.colorTextQuaternary,
    hover: workbenchColors.value?.['gray.400'] ?? token.value.colorTextTertiary,
    active: workbenchColors.value?.['gray.500'] ?? token.value.colorTextSecondary, tokens: workbenchColors.value,
  }, effectiveScrollbarConfig.value, documentScrollbars.hover.value, documentScrollbars.dragging.value))
  return retainDocumentCaretScene(scene, caretCommands)
}

function closeWatermarkError() {
  watermarkCanvas.error.value = ''
  if (!composing.value && !storyComposing.value) focus()
}
function closeAuthorWatermarkError() {
  authorWatermarkCanvas.error.value = ''
  if (!composing.value && !storyComposing.value) focus()
}

function onScroll() {
  chartContentHover.clear()
  closeObjectContexts()
  drawingCursor.value = undefined
  if (!scrollRef.value || viewport.value.scrollLeft === scrollRef.value.scrollLeft
    && viewport.value.scrollTop === scrollRef.value.scrollTop) return
  clearHyperlinkHover(); emit('hyperlink-hover-end')
  clearNoteHover()
  syncViewport('scroll', documentScrollbars.dragging.value ? 'dragging' : undefined)
}

function onWheel(event: WheelEvent) {
  tableTouch.stopInertia()
  if (documentScrollbars.dragging.value || tableScroll.dragging) { event.preventDefault(); return }
  if (scrollRef.value && event.composedPath().includes(scrollRef.value) && tableScroll.wheel(event)) return
  const root = viewportRootRef.value
  if (!active || !props.wheelZoomEnabled || event.defaultPrevented || !(event.ctrlKey || event.metaKey)
    || !root?.contains(root.ownerDocument.activeElement)) return
  event.preventDefault()
  event.stopPropagation()
  emit('wheel-zoom', event)
}

function syncViewport(reason: NonNullable<DocumentViewportLocation['reason']>, scrollbar?: DocumentViewportLocation['scrollbar']) {
  if (!scrollRef.value) return
  const { scrollLeft, scrollTop } = scrollRef.value
  const changed = viewport.value.scrollLeft !== scrollLeft || viewport.value.scrollTop !== scrollTop
  if (changed) viewport.value = { ...viewport.value, scrollLeft, scrollTop }
  else if (reason === 'scroll' && !scrollbar) return
  publishViewport(reason, scrollbar)
  requestDraw()
}

function publishViewport(reason: NonNullable<DocumentViewportLocation['reason']>, scrollbar?: DocumentViewportLocation['scrollbar']) {
  if (!active || disposed || layout.value.inspectionHost) return
  const location = documentViewportLocation(layout.value, viewport.value)
  const source = !preview.value && layoutSource === props.model ? layoutSource : undefined
  if (source && location.pageIndex != null) emit('active-page', location.pageIndex)
  emit('viewport-change', { ...location, reason, ...(scrollbar ? { scrollbar } : {}) }, source, canvasOwner)
}

function coordinatesFromEvent(event: Pick<MouseEvent, 'clientX' | 'clientY'>, insideViewport = false): { x: number; y: number } | undefined {
  const element = scrollRef.value
  if (!element || viewZoom.value <= 0 || !Number.isFinite(viewZoom.value)) return undefined
  // Keep the prepared transformer placement and content hit conversion on the
  // same native scroll position before a delayed scroll notification arrives.
  syncViewport('scroll')
  const local = officeEmbedClientPoint(element, event.clientX, event.clientY)
  if (insideViewport && (local.x < 0 || local.y < 0 || local.x >= viewport.value.width || local.y >= viewport.value.height)) return undefined
  // Native scrolling can precede its scroll notification. Hit testing must use
  // the current scroll position even when the next Canvas frame is still queued.
  const offset = sceneOffset(layout.value, { ...viewport.value, scrollLeft: element.scrollLeft, scrollTop: element.scrollTop })
  return { x: (local.x - offset.x) / (viewZoom.value / 100), y: (local.y - offset.y) / (viewZoom.value / 100) }
}

function pointFromEvent(event: Pick<MouseEvent, 'clientX' | 'clientY'>): DocumentPoint | undefined {
  const coordinates = coordinatesFromEvent(event)
  if (!coordinates) return undefined
  if (props.host?.kind === DocHostKind.Note) {
    return activeDocumentNoteFragment(layout.value, props.host, coordinates.x, coordinates.y)?.region.point
  }
  return hitTestDocument(editingLayout.value, coordinates.x, coordinates.y)
}

function startFreehand(event: PointerEvent, coordinates: { x: number; y: number } | undefined): boolean {
  const tool = props.freehandTool
  if (!freehandMode.value || !tool || tool === 'select') return false
  if (coordinates) {
    const page = documentPageAtPoint(layout.value.pages, coordinates.x, coordinates.y)
    const note = hitTestDocumentNoteRegion(layout.value, coordinates.x, coordinates.y)
    const story = storyAt(coordinates), storyPage = story && layout.value.pageHeaderFooters[story.page]
    if (!page || page.isParityBlank || hitTestDocumentNoteDecoration(layout.value, coordinates.x, coordinates.y)
      || note && !sameDocumentBlockHost(note.host, props.host)
      || props.host?.kind === DocHostKind.Note && !note
      || story && (props.host?.kind !== DocHostKind.Story || storyPage?.sectionId !== props.host.sectionId
        || (story.area === 'header' ? storyPage?.headerStory : storyPage?.footerStory) !== props.host.story)
      || props.host?.kind === DocHostKind.Story && !story) return true
    const anchor = note ? note.point : hitTestDocument(editingLayout.value, coordinates.x, coordinates.y)
    if (tool !== 'eraser') {
      if (!anchor) return true
      const selection = collapsedSelection(anchor)
      const permission = props.permissionContext ?? { documentId: props.model.id ?? '', userId: 'local-user' }
      const targets = permissionTargetsForSelection(editingModel.value, selection)
      if (!resolveDocumentPermission(props.model.permissionRules ?? [], permission, 'view', targets).allowed
        || !resolveDocumentPermission(props.model.permissionRules ?? [], permission, 'edit', targets).allowed) return true
      try { assertDocumentTextSelectionEditable(editingModel.value, selection) } catch { return true }
    }
    freehand.start(event, coordinates, page, tool, anchor, props.freehandStyle)
  }
  return true
}

function select(selection: DocumentSelection, activateControl = true, skipUnchangedDrag = false) {
  if (props.noteObjectFocus || props.noteTableFocus) return
  clearListMarker()
  if (!props.host && !legacyStoryActive.value) selection = normalizeDocumentHeadingSelection(editingModel.value, selection, headingVisibility.value)
  if (skipUnchangedDrag && sameDocumentInputLocation({ kind: 'body', selection },
    { kind: 'body', selection: lastDragSelection ?? props.selection })) return
  // Preserve the last publication until Vue delivers it back as a prop. Several
  // pointer events in one frame can hit the same glyph or merged table cell.
  if (selectionPointerId.value !== undefined) lastDragSelection = selection
  emit('update:selection', selection)
  if (activateControl && !legacyStoryActive.value) {
    const control = selectedDocumentContentControlForSelection(editingModel.value, selection, undefined, props.model)
    if (control && !control.metadata?.officeStoryLockSource) emit('content-control-selection', { controlId: control.id, selection, source: props.model,
      host: props.host ? { ...props.host } : undefined, inputSession: props.captureInputSession?.(props.model) })
  }
  caretVisible.value = true
  requestDraw()
}

function focus() {
  if (!active || disposed) return
  if (props.noteObjectFocus || props.noteTableFocus) {
    pendingCaretReveal = false
    focused.value = false
    scrollRef.value?.focus({ preventScroll: true })
    requestDraw()
    return
  }
  if (mobileFocusedTableId.value && props.selection.tableSelection) return
  if (props.tableInputCleared) {
    void nextTick(() => { if (!props.tableInputCleared) focus() })
    return
  }
  if (legacyStoryActive.value) { focusStory(); return }
  // antdv-next 1.8.3 TextArea.focus() does not forward focus options. Keep the
  // library bridge, but focus its native textarea so returning to a story does
  // not scroll the document before its captured viewport is restored.
  inputElement()?.focus({ preventScroll: true })
  focused.value = true; requestDraw()
}

function enterEmbedding(_frame: DocumentEmbeddedLayoutFrame) {
  if (!active || disposed || composing.value || storyComposing.value) return
  cancelInput(false)
  inputRef.value?.blur()
  storyElement()?.blur()
  focused.value = false
  requestDraw()
}

function expandEmbedding(frame: DocumentEmbeddedLayoutFrame) {
  if (!active || disposed || composing.value || storyComposing.value) return
  emit('open-embedding', frame.hostAnchorId ?? frame.blockId, frame.host)
}

function keepNoteHover() { if (noteHoverHide) clearTimeout(noteHoverHide); noteHoverHide = undefined }
function clearNoteHover() { keepNoteHover(); noteHover.value = undefined }
function deferNoteHoverHide() { keepNoteHover(); noteHoverHide = setTimeout(clearNoteHover, 150) }
const noteChartInstances = computed(() => documentLayoutCharts(layout.value))
function visibleNoteGlyphAt({ x, y }: { x: number; y: number }) {
  const glyph = hitTestDocumentNoteGlyph(layout.value, x, y, visibleNoteImage)
  if (glyph && !documentDrawingCoversNote(glyph.page, x, y, shapeRaster.sources.value,
    noteChartInstances.value, chartRender.sources.value, key => noteDrawingProperties.value?.get(key)?.visible !== false)) return glyph
}
function updateNoteHover(coordinates?: { x: number; y: number }) {
  if (!active || disposed || composing.value || storyComposing.value || selectionPointerId.value !== undefined) { clearNoteHover(); return }
  const glyph = coordinates && visibleNoteGlyphAt(coordinates)
  if (!glyph || glyph.role !== 'reference') { if (noteHover.value) deferNoteHoverHide(); return }
  keepNoteHover()
  const source = props.model, content = documentNotePreview(source, glyph.noteKind, glyph.noteId, layout.value.noteLabels, props.permissionContext)
  if (!content) { clearNoteHover(); return }
  noteHover.value = { source, glyph, preview: content }
}
function navigateCanvasNote(target: Omit<Extract<DocumentNoteCanvasNavigationRequest, { type: 'note' }>, 'source' | 'originHost' | 'inputSession'>
  | { type: 'body'; point: DocumentPoint }, source = props.model): boolean {
  const request: DocumentNoteCanvasNavigationRequest = { ...target, source, originHost: props.host && { ...props.host },
    inputSession: props.captureInputSession?.(source) }
  if (!documentNoteCanvasRequestCurrent(request, { source: props.model, host: props.host, session: props.captureInputSession?.(),
    requireSession: !!props.captureInputSession, disabled: !active || disposed || composing.value || storyComposing.value, permission: props.permissionContext })) return false
  clearNoteHover(); emit('note-navigation', request)
  return true
}
/** Pointer intents survive the expected host transition, but never a new
 * pointer, user, permission scope, model revision or competing edit. */
function onNotePointerArrival(host: Parameters<typeof documentNoteArrivalCurrent>[0], point: DocumentPoint | undefined,
  arrive: () => void, imageId?: string): boolean {
  const source = props.model
  const before = props.captureInputSession?.(source), request = ++notePointerNavigation
  const snapshot = props.captureInputSession ? undefined : JSON.stringify(source)
  const zoom = viewZoom.value, user = props.permissionContext?.userId
  if (!navigateCanvasNote({ type: 'note', kind: host.noteKind, noteId: host.noteId, toReference: false, point, imageId })) return true
  void nextTick(() => {
    if (!active || disposed || inspectionActive.value || composing.value || storyComposing.value || source !== props.model
      || !sameDocumentBlockHost(host, props.host) || request !== notePointerNavigation || zoom !== viewZoom.value
      || user !== props.permissionContext?.userId || snapshot !== undefined && snapshot !== JSON.stringify(source)
      || !documentNoteArrivalCurrent(host, before, props.captureInputSession?.(source), imageId)
      || props.noteObjectFocus && props.noteObjectFocus.imageId !== imageId) return
    const requestNow: DocumentNoteCanvasNavigationRequest = { type: 'note', kind: host.noteKind, noteId: host.noteId,
      toReference: false, point, imageId, source, originHost: host, inputSession: props.captureInputSession?.(source) }
    if (!documentNoteCanvasRequestCurrent(requestNow, { source, host: props.host, session: props.captureInputSession?.(),
      requireSession: !!props.captureInputSession, permission: props.permissionContext })) return
    arrive()
  })
  return true
}

function noteTouchEnvironment(host: DocumentNoteTableFocus['host']) {
  return { source: props.model, host, layout: sameDocumentBlockHost(props.host, host) ? editingLayout.value : documentLayoutForBlockHost(layout.value, host),
    session: props.captureInputSession?.(), scale: viewZoom.value / 100,
    user: props.permissionContext ?? { documentId: props.model.id ?? '', userId: 'local-user' } }
}
function captureNoteOverlayGesture(allowMobileToolbar = false) {
  const owner = props.noteTableFocus, mobileKey = noteMobileSlice.value
  if (!owner) return
  const current = captureNoteHeaderGesture(noteTouchEnvironment(owner.host), owner, !!props.captureInputSession)
  if (!current) return
  return () => active && !disposed && !readOnly.value && !composing.value && !storyComposing.value
    && !unresolvedNoteTable.value && !noteDrag && noteTableTouch.pointer === undefined
    && (allowMobileToolbar ? noteMobileSlice.value === mobileKey : !noteMobileSlice.value)
    && layoutSource === props.model && sameDocumentBlockHost(props.host, owner.host)
    && current(noteTouchEnvironment(owner.host), props.noteTableFocus)
}
function selectNoteHeader(tableSelection: DocumentNoteTableFocus['tableSelection'], fragment: DocumentTableHit['fragment']) {
  const owner = props.noteTableFocus
  if (!owner || !captureNoteOverlayGesture()?.() || !sameDocumentBlockHost(fragment.host, owner.host)
    || tableSelection.tableId !== owner.tableSelection.tableId || fragment.tableId !== tableSelection.tableId
    || tableSelection.pageAffinity !== fragment.page) return
  const { host } = owner
  if (navigateCanvasNote({ type: 'note', kind: host.noteKind, noteId: host.noteId, toReference: false, tableSelection })) {
    noteTableSliceKey.value = documentTableTouchKey(fragment)
    requestDraw()
  }
}
function previewNoteHeader(view?: DocumentNoteTableFocus['tableSelection']) {
  noteTableDragView.value = view
  requestDraw()
}
function currentNoteOverlayKey() {
  const focus = props.noteTableFocus
  if (!focus) return undefined
  return documentNoteTableOverlayKey(focus, props.permissionContext ?? { documentId: props.model.id ?? '', userId: 'local-user' },
    props.captureInputSession?.(), noteMobileSlice.value, noteTableSliceKey.value)
}
const noteOverlayKey = computed(currentNoteOverlayKey)
function submitTableOverlayCommand(command: DocumentCommand, restoreFocus?: boolean, ownerKey?: string) {
  if (ownerKey !== currentNoteOverlayKey()) return
  if (!props.noteTableFocus) { dispatchCommand(command, restoreFocus); return }
  if (captureNoteOverlayGesture(true)?.() && isDocumentNoteTableCommand(command) && !('host' in command) && !('selection' in command)) {
    emit('command', command, restoreFocus)
  }
}
function cancelNoteTableTouch(clearFocus = false) {
  const pointer = noteTableTouch.pointer, element = scrollRef.value
  noteTableTouch.reset()
  if (pointer !== undefined && element?.hasPointerCapture(pointer)) element.releasePointerCapture(pointer)
  noteTableDragView.value = undefined
  if (clearFocus) {
    mobileNotePointer = undefined; mobileNoteFocus = undefined; noteMobileSlice.value = undefined
  }
}
function beginNoteTableTouch(event: PointerEvent, point: { x: number; y: number }, host: DocumentNoteTableFocus['host'], cornerOnly = false) {
  const element = scrollRef.value
  if (!element || event.pointerType !== 'touch' || !tableTouchEnabled.value || layoutSource !== displayModel.value) return false
  const env = noteTouchEnvironment(host), origin = sceneOffset(layout.value, viewport.value), scale = env.scale
  if (props.captureInputSession && !env.session) return false
  if (!noteTableTouch.begin(env, event.pointerId, { x: event.clientX, y: event.clientY }, point, performance.now(),
    unresolvedNoteTable.value ? undefined : props.noteTableFocus, noteMobileSlice.value,
    { x: -origin.x / scale, y: -origin.y / scale, width: viewport.value.width / scale, height: viewport.value.height / scale }, cornerOnly)) return false
  event.preventDefault()
  try { element.setPointerCapture(event.pointerId) } catch { cancelNoteTableTouch() }
  return true
}
function moveNoteTableTouch(event: PointerEvent) {
  const host = noteTableTouch.host, element = scrollRef.value
  if (!host || noteTableTouch.pointer !== event.pointerId) return false
  event.preventDefault()
  if (!active || disposed || !element || !tableTouchEnabled.value || layoutSource !== displayModel.value) { cancelNoteTableTouch(); return true }
  const delta = noteTableTouch.move(noteTouchEnvironment(host), { x: event.clientX, y: event.clientY }, coordinatesFromEvent(event, true), performance.now())
  if (noteTableTouch.pointer === undefined) {
    if (element.hasPointerCapture(event.pointerId)) element.releasePointerCapture(event.pointerId)
    noteTableDragView.value = undefined; requestDraw(); return true
  }
  if (delta?.scroll) {
    element.scrollLeft += delta.scroll.x; element.scrollTop += delta.scroll.y
    syncViewport('scroll')
  }
  if (delta?.preview) { noteTableDragView.value = delta.preview; requestDraw() }
  return true
}
function endNoteTableTouch(event: PointerEvent) {
  const host = noteTableTouch.host, element = scrollRef.value
  if (!host || noteTableTouch.pointer !== event.pointerId) return false
  if (event.type !== 'pointerup' || !active || disposed || !element || !tableTouchEnabled.value || layoutSource !== displayModel.value) {
    cancelNoteTableTouch(); requestDraw(); return true
  }
  const focused = noteMobileSlice.value && sameDocumentBlockHost(props.noteTableFocus?.host, host) ? props.noteTableFocus?.tableSelection.tableId : undefined
  const result = noteTableTouch.end(noteTouchEnvironment(host), focused, performance.now(), noteTableDragView.value)
  if (element.hasPointerCapture(event.pointerId)) element.releasePointerCapture(event.pointerId)
  noteTableDragView.value = undefined
  if (result?.velocity) tableTouch.coast(result.velocity)
  if (result?.unresolved) {
    const focus = props.noteTableFocus
    let accepted = false
    if (focus) emit('unresolved-note-table', props.model, focus, () => { accepted = true })
    if (accepted && active && !disposed && element === scrollRef.value && props.noteTableFocus === focus) {
      unresolvedNoteTable.value = focus
      pendingTableReveal = undefined
      element.blur()
    }
  } else if (result?.view) {
    if (navigateCanvasNote({ type: 'note', kind: host.noteKind, noteId: host.noteId, toReference: false, tableSelection: result.view })) {
      mobileNotePointer = coordinatesFromEvent(event, true)
      mobileNoteFocus = { host, tableSelection: result.view }
      noteTableSliceKey.value = noteMobileSlice.value = result.key
      unresolvedNoteTable.value = undefined
    } else cancelNoteTableTouch(true)
  }
  requestDraw()
  return true
}

function cancelNoteDrag() {
  if (!noteDrag) return
  const { pointer } = noteDrag, element = scrollRef.value
  noteDrag = undefined
  noteTableDragView.value = undefined
  if (dragScrollSource === 'note-table') cancelDragAutoscroll()
  if (element?.hasPointerCapture(pointer)) element.releasePointerCapture(pointer)
  requestDraw()
}

function updateNoteDrag(pointer: DocumentTableDragPointer, finish = false) {
  const drag = noteDrag
  if (!drag || drag.pointer !== pointer.pointerId) return false
  const env = noteTouchEnvironment(drag.host)
  if (!active || disposed || composing.value || storyComposing.value || layoutSource !== props.model
    || !sameDocumentBlockHost(props.host, drag.host) || !drag.current(env, props.noteTableFocus)) {
    cancelNoteDrag(); return true
  }
  const point = coordinatesFromEvent(pointer, true)
  const result = point && drag.range(env, point, finish)
  if (!finish) {
    noteTableDragView.value = result?.view
    requestDraw()
    return true
  }
  const preview = noteTableDragView.value, { host } = drag
  cancelNoteDrag()
  if (preview && result && sameDocumentNoteTableFocus({ host, tableSelection: preview }, { host, tableSelection: result.view })
    && navigateCanvasNote({ type: 'note', kind: host.noteKind, noteId: host.noteId, toReference: false, tableSelection: result.view })) {
    noteTableSliceKey.value = result.key
  }
  return true
}

function selectNoteGridCell(host: DocumentNoteTableFocus['host'], hit: DocumentTableHit,
  coordinates: { x: number; y: number }, pointer?: PointerEvent) {
  const tableSelection = documentTableViewAtHit(hit), source = props.model
  const before = props.captureInputSession?.(source), scale = viewZoom.value, user = props.permissionContext?.userId
  if (!navigateCanvasNote({ type: 'note', kind: host.noteKind, noteId: host.noteId, toReference: false, tableSelection })) return
  noteTableSliceKey.value = documentTableTouchKey(hit.fragment)
  requestDraw()
  if (!pointer || pointer.button !== 0) return
  const id = pointer.pointerId, request = ++notePointerNavigation
  arrivingTablePointer = id
  void nextTick(() => {
    if (arrivingTablePointer !== id || request !== notePointerNavigation) return
    arrivingTablePointer = undefined
    const element = scrollRef.value, env = noteTouchEnvironment(host)
    if (!active || disposed || !element || props.model !== source || layoutSource !== source || scale !== viewZoom.value
      || user !== props.permissionContext?.userId || !sameDocumentBlockHost(host, props.host)
      || props.captureInputSession && (!before || !env.session || env.session.generation !== before.generation + 1 || env.session.modelRevision !== before.modelRevision)) return
    const drag = createNoteTableDrag(env, id, coordinates, hit)
    if (!drag.current(env, props.noteTableFocus)) return
    try { element.setPointerCapture(id) } catch { return }
    noteDrag = drag
  })
}

function selectTextlessNoteTable(hit: NonNullable<ReturnType<typeof documentNoteControlAtPoint>>, coordinates: { x: number; y: number }, pointer?: PointerEvent): boolean {
  if (hit.kind !== 'table' || hit.point || textTargets(documentModelForBlockHost(props.model, hit.host)).length) return false
  if (pointer?.pointerType === 'touch') beginNoteTableTouch(pointer, coordinates, hit.host)
  else selectNoteGridCell(hit.host, hit.cellHit, coordinates, pointer)
  return true
}

function selectInactiveNoteControl(coordinates: { x: number; y: number }, context?: { x: number; y: number },
  pointer?: PointerEvent): boolean {
  if (inspectionActive.value) return false
  const mode = !pointer ? 'context' : pointer.pointerType === 'touch' ? 'touch' : 'desktop'
  if (mode === 'touch' && !tableTouchEnabled.value) return false
  const hit = documentNoteControlAtPoint(layout.value, coordinates.x, coordinates.y, mode)
  if (!hit) return false
  if (context && hit.kind === 'table' && !hit.point && !textTargets(documentModelForBlockHost(props.model, hit.host)).length) {
    openNoteTableContext({ host: hit.host, tableSelection: documentTableViewAtHit(hit.cellHit) }, context, hit.cellHit.fragment)
    return true
  }
  if (selectTextlessNoteTable(hit, coordinates, pointer)) return true
  if (pointer && hit.kind === 'table') arrivingTablePointer = pointer.pointerId
  const source = props.model
  return onNotePointerArrival(hit.host, hit.point, () => {
    if (pointer && hit.kind === 'table') {
      if (pointer.pointerId !== arrivingTablePointer) return
      arrivingTablePointer = undefined
    }
    const position = pointer ? coordinatesFromEvent(pointer) : coordinates
    if (!position) return
    const current = documentNoteControlAtPoint(layout.value, position.x, position.y, mode)
    if (!current || current.key !== hit.key || !sameDocumentBlockHost(current.host, hit.host)) return
    if (current.kind === 'marker') {
      const listMarker = setMarkerMode(current.point, context ? 'context' : 'click')
      if (listMarker && context && source === props.model) {
        emit('context-menu', { ...context, point: current.point, listMarker, source, host: hit.host })
      }
      return
    }
    const { cellHit } = current
    if (pointer && mode === 'touch') {
      if (tableTouchEnabled.value) tableTouch.begin(pointer, position, cellHit)
      return
    }
    if (pointer) {
      const element = scrollRef.value
      if (!element || selectionPointerId.value !== undefined || dragSelectionSource) return
      try { element.setPointerCapture(pointer.pointerId) } catch { return }
      tableDragStart = position
      tableStructuralDrag = false
      tableDragAnchor = cellHit
      dragAnchor = current.point
      dragSelectionSource = source
      selectionPointerId.value = pointer.pointerId
      if (current.point) { focus(); return }
    }
    const selection = documentTableSelectionAtHit(editingModel.value, cellHit, props.selection)
    if (selection.tableSelection?.tableId !== cellHit.fragment.tableId) {
      if (pointer) cancelSelectionDrag()
      return
    }
    if (context) {
      rememberDesktopSlice(selection, cellHit.fragment)
      select(selection)
      if (source === props.model) emit('context-menu', { ...context, point: selection.focus, source, host: hit.host })
    } else {
      selectFromTableControls(selection, cellHit.fragment)
      focus()
    }
  })
}

/** Enter the target story first. Never replay the original pointerdown as a
 * drag, or let a late host switch choose a different physical image. */
function selectInactiveNoteImage(coordinates: { x: number; y: number }, behind: boolean,
  action: 'select' | 'edit' | { context: { x: number; y: number } } = 'select'): boolean {
  if (inspectionActive.value) return false
  const hit = documentNoteFragmentAtPoint(layout.value, coordinates.x, coordinates.y)
  if (!hit || !hit.fragment.images.length) return false
  const { host, page } = hit.region, source = props.model
  const model = documentModelForBlockHost(source, host)
  const image = documentImageAtPoint(model, hit.fragment, coordinates.x, coordinates.y, behind)
  if (!image) return false
  const id = image.blockId, key = documentImageInstanceKey(image)
  const allowed = () => resolveDocumentPermission(source.permissionRules ?? [],
    props.permissionContext ?? { documentId: source.id ?? '', userId: 'local-user' }, 'view', permissionTargetsForImage(model, id)).allowed
  if (!allowed()) return true
  return onNotePointerArrival(host, hit.region.point, () => {
    if (!allowed()) return
    const current = activeDocumentNoteFragment(layout.value, host, coordinates.x, coordinates.y)
    const image = current && documentImageAtPoint(editingModel.value, current.fragment, coordinates.x, coordinates.y, behind)
    if (!image || image.blockId !== id || image.page !== page || documentImageInstanceKey(image) !== key) return
    const request = notePointerNavigation, version = objectContextVersion
    selectCanvasImage(id, page, target => {
      if (request !== notePointerNavigation || version !== objectContextVersion || !allowed()) return
      if (typeof action === 'object') imageContextPoint.value = action.context
      else if (action === 'edit' && imageEditable(id)) emit('image-operation', { target, mode: 'edit' })
    }, [id], false, { id, page, key })
  }, id)
}
function navigateNotePreview() {
  const hover = noteHover.value
  if (hover) navigateCanvasNote({ type: 'note', kind: hover.preview.kind, noteId: hover.preview.noteId, toReference: false }, hover.source)
}
watch([() => props.permissionContext, () => props.model.permissionRules], clearNoteHover, { deep: true })

function storyAt(pos: { x: number; y: number } | undefined): StoryLocation | undefined {
  if (!pos || !props.storiesEnabled || inspectionActive.value || props.host?.kind === DocHostKind.Note) return
  const page = documentPageAtPoint(layout.value.pages, pos.x, pos.y)
  const entry = page && layout.value.pageHeaderFooters[page.index]
  if (!page || !entry || page.isParityBlank) return
  if (!props.host && !props.story && pos.x >= page.content.x && pos.x <= page.content.x + page.content.width
    && pos.y >= page.content.y && pos.y < page.content.y + page.content.height) return
  if (entry.headerBlockLayout && pos.y >= entry.headerBlockLayout.y && pos.y <= entry.headerBlockLayout.y + entry.headerBlockLayout.height) return { page: page.index, area: 'header' }
  if (entry.footerBlockLayout && pos.y >= entry.footerBlockLayout.y && pos.y <= entry.footerBlockLayout.y + entry.footerBlockLayout.height) return { page: page.index, area: 'footer' }
  if (pos.y < page.content.y || entry.headerLayoutLines.some(line => pos.y >= line.y && pos.y < line.y + line.height)) return { page: page.index, area: 'header' }
  if (pos.y >= page.content.y + page.content.height || entry.footerLayoutLines.some(line => pos.y >= line.y && pos.y < line.y + line.height)) return { page: page.index, area: 'footer' }
}

const selectedListMarker = shallowRef<DocumentListMarkerSelection>()
function setMarkerMode(point: DocumentPoint, gesture: 'click' | 'context' | DocumentListMarkerMode) {
  try {
    selectedListMarker.value = selectDocumentListMarker(editingModel.value, point, gesture, selectedListMarker.value)
    requestDraw()
    return selectedListMarker.value.mode
  } catch { clearListMarker() }
}
function clearListMarker() {
  if (selectedListMarker.value) { selectedListMarker.value = undefined; requestDraw() }
}
watch([() => props.model, () => props.host, () => props.selection, () => props.permissionContext?.userId, composing, storyComposing], clearListMarker)
onDeactivated(clearListMarker)

function pointerDown(event: PointerEvent) {
  cancelNoteDrag()
  noteKeyboard = undefined
  if (noteTableTouch.pointer !== undefined || event.pointerType === 'touch' && !event.isPrimary) {
    const pending = noteTableTouch.pointer !== undefined
    cancelNoteTableTouch()
    if (pending && event.pointerType === 'touch') return
  }
  if (event.pointerType !== 'touch') cancelNoteTableTouch(true)
  arrivingTablePointer = undefined
  notePointerNavigation++
  tableTouch.stopInertia()
  if (tableTouch.pending || event.pointerType === 'touch' && !event.isPrimary) {
    tableTouch.cancel()
    if (event.pointerType === 'touch') return
  }
  if (event.pointerType !== 'touch') tableTouch.cancel(true)
  if (documentScrollbars.pointerDown(event)) return
  if (tableScroll.dragging) { tableScroll.cancel(); return }
  if (tableScroll.down(event)) {
    tableTouch.cancel()
    drawingCursor.value = 'pointer'
    hoverTable.value = undefined
    chartContentHover.clear(); clearContentControlHover(); clearHyperlinkHover(); clearNoteHover()
    return
  }
  chartContentHover.clear()
  clearContentControlHover()
  if (!active || disposed || event.button !== 0 || composing.value || storyComposing.value) return
  closeObjectContexts()
  lastDragSelection = undefined
  clearHyperlinkHover()
  emit('hyperlink-hover-end')
  clearNoteHover()
  nextPasteMode = 'source'
  tableKeyboardCursor = undefined
  const coordinates = coordinatesFromEvent(event)
  if (coordinates && props.noteTableFocus && noteMobileSlice.value && !unresolvedNoteTable.value
    && beginNoteTableTouch(event, coordinates, props.noteTableFocus.host, true)) return
  const markerLine = coordinates && !freehandMode.value && !legacyStoryActive.value && event.pointerType !== 'touch'
    ? hitDocumentListMarker(editingLayout.value, coordinates.x, coordinates.y) : undefined
  if (!markerLine) clearListMarker()
  if (startFreehand(event, coordinates)) return
  const noteGlyph = coordinates && visibleNoteGlyphAt(coordinates)
  if (noteGlyph) {
    event.preventDefault()
    navigateCanvasNote({ type: 'note', kind: noteGlyph.noteKind, noteId: noteGlyph.noteId, toReference: noteGlyph.role === 'bodyLabel' })
    return
  }
  const noteRegion = coordinates && hitTestDocumentNoteRegion(layout.value, coordinates.x, coordinates.y)
  if (!inspectionActive.value && noteRegion && (props.noteTableFocus || !sameDocumentBlockHost(noteRegion.host, props.host))) {
    event.preventDefault()
    if (coordinates && selectInactiveNoteImage(coordinates, event.altKey)) return
    if (coordinates && selectInactiveNoteControl(coordinates, undefined, event)) return
    if (noteRegion.point) navigateCanvasNote({ type: 'note', kind: noteRegion.host.noteKind, noteId: noteRegion.host.noteId, toReference: false, point: noteRegion.point })
    return
  }
  if (coordinates && hitTestDocumentNoteDecoration(layout.value, coordinates.x, coordinates.y)) { event.preventDefault(); return }
  if (!inspectionActive.value && props.host?.kind === DocHostKind.Note && !noteRegion) {
    const point = coordinates && hitTestDocument(layout.value, coordinates.x, coordinates.y)
    if (point) { event.preventDefault(); navigateCanvasNote({ type: 'body', point }) }
    return
  }
  const story = storyAt(coordinates)
  const storyPage = story && layout.value.pageHeaderFooters[story.page], activeStory = story && props.host?.kind === DocHostKind.Story
    && props.host.sectionId === storyPage?.sectionId && props.host.story === (story.area === 'header' ? storyPage?.headerStory : storyPage?.footerStory)
  if (story && !activeStory) {
    event.preventDefault()
    if (props.story?.page === story.page && props.story.area === story.area && coordinates) {
      const offset = hitTestDocumentStory(documentStoryLayoutLines(layout.value, story), coordinates.x, coordinates.y)
      storyDragAnchor = { location: story, offset: event.shiftKey ? props.storySelection?.start ?? offset : offset }
      selectionPointerId.value = event.pointerId
      dragSelectionSource = props.model
      scrollRef.value?.setPointerCapture(event.pointerId)
      focusStory(Math.min(storyDragAnchor.offset, offset), Math.max(storyDragAnchor.offset, offset))
    }
    return
  }
  if (props.story && !props.host) emit('close-story')
  if (!inspectionActive.value && props.host?.kind === DocHostKind.Story && !story) {
    event.preventDefault()
    const clientX = event.clientX, clientY = event.clientY, sourceModel = props.model
    emit('close-story')
    void nextTick(() => {
      if (!active || disposed || props.host?.kind === DocHostKind.Story || props.model !== sourceModel) return
      const target = pointFromEvent({ clientX, clientY } as PointerEvent)
      if (target) {
        preferredCaretX = undefined
        select({ anchor: target, focus: target })
      }
      focus()
    })
    return
  }
  const imageControl = imageControlAt(coordinates,event.pointerType)
  if(!imageControl&&drawingPointerDown(event,coordinates))return
  emit('drawing-selection',[])
  if (!imageControl&&shapePointerDown(event,coordinates)) return
  emit('shape-selection',undefined)
  const corner = imageControl?.kind === 'rotate' ? undefined : imageControl?.kind
  const rotate = imageControl?.kind === 'rotate'
  const imageHit = corner || rotate ? selectedImageRectangle.value : coordinates && documentImageAtPoint(editingModel.value, editingLayout.value, coordinates.x, coordinates.y, event.altKey)
  if (imageHit && coordinates) {
    const image = documentImageEntries(editingModel.value).find(entry => entry.imageId === imageHit.blockId)?.image
    if (!image) return
    event.preventDefault(); cancelImageGesture(); cancelSelectionDrag(); imageContextPoint.value = undefined
    const previous = selectedImageIds.value, toggle = !props.noteObjectFocus && !props.noteTableFocus && !corner && !rotate && (event.ctrlKey || event.metaKey || event.shiftKey)
    const ids = toggle ? previous.includes(imageHit.blockId) ? previous.filter(id => id !== imageHit.blockId) : [...previous, imageHit.blockId]
      : previous.includes(imageHit.blockId) ? [...previous] : [imageHit.blockId]
    if (ids.length > 1000) { emit('notify', '一次图片操作最多选择 1000 张图片。'); return }
    if (!ids.length) { imageSelectionRequest++; emit('image-selection', undefined); focus(); return }
    const primary = ids.at(-1)!, preserveSelection = ids.length > 1 || previous.includes(imageHit.blockId)
    if (!props.noteTableFocus && !toggle && ids.every(id => imageEditable(id))) {
      selectionPointerId.value = event.pointerId; dragSelectionSource = props.model; scrollRef.value?.setPointerCapture(event.pointerId)
    }
    selectCanvasImage(primary, imageHit.page, target => {
      if (toggle || selectionPointerId.value !== event.pointerId || dragSelectionSource !== props.model || !imageTargetCurrent(target)) return
      if (ids.length > 1) {
        try {
          const members = documentImageBatchMembers(editingModel.value, editingLayout.value, ids, imageHit.page, drawingAffinity.value)
          assertDocumentImageBatchMembers(editingModel.value, members)
          imageGesture.value = { target, members, rectangle: documentImageBatchBounds(members), corner: corner || undefined, rotate,
            start: coordinates, pointerId: event.pointerId, zoom: viewZoom.value }
          updateImageCursor({rectangle:imageHit,handle:imageControl?.kind})
        } catch (cause) { cancelSelectionDrag(); emit('notify', cause instanceof Error ? cause.message : String(cause)) }
        return
      }
      const page = layout.value.pages[imageHit.page]
      imageGesture.value = { target, image: { ...image }, rectangle: { ...imageHit }, corner: corner || undefined, rotate,
        start: coordinates, pageOrigin: { x: page?.x ?? 0, y: page?.y ?? 0 }, pointerId: event.pointerId, zoom: viewZoom.value, canvasResize:true }
      updateImageCursor({rectangle:imageHit,handle:imageControl?.kind})
    }, ids, preserveSelection, { id: imageHit.blockId, page: imageHit.page, key: documentImageInstanceKey(imageHit) })
    requestDraw(); return
  }
  if (props.noteTableFocus || props.noteObjectFocus) {
    event.preventDefault()
    if (inspectionActive.value && coordinates && props.host?.kind === DocHostKind.Note) {
      const hit = hitTestDocumentTable(editingLayout.value, coordinates.x, coordinates.y)
      if (hit) {
        if (event.pointerType === 'touch') beginNoteTableTouch(event, coordinates, props.host)
        else selectNoteGridCell(props.host, hit, coordinates, event)
        return
      }
    }
    if (coordinates && selectInactiveNoteControl(coordinates, undefined, event)) return
    focus(); return
  }
  imageSelectionRequest++; emit('image-selection', undefined); imageContextPoint.value = undefined
  if (markerLine && setMarkerMode({ ...markerLine.target, offset: markerLine.start }, 'click')) {
    event.preventDefault()
    cancelSelectionDrag()
    return
  }
  const touchHit = coordinates && event.pointerType === 'touch' && tableTouchEnabled.value
    ? hitTestDocumentTableTouch(editingLayout.value, coordinates) : undefined
  if (coordinates && tableTouch.begin(event, coordinates, touchHit)) {
    hoverTable.value = undefined
    return
  }
  const tableHit = coordinates && hitTestDocumentTable(editingLayout.value, coordinates.x, coordinates.y)
  hoverTable.value = tableHit?.fragment
  tableDragStart = tableHit ? coordinates : undefined
  tableStructuralDrag = false
  const point = pointFromEvent(event)
  const line = point && lineForPoint(editingLayout.value, point)
  if (tableHit && (!point || line?.tableCellId !== tableHit.cell.cellId)) {
    event.preventDefault()
    selectFromTableControls(documentTableSelectionAtHit(editingModel.value, tableHit, props.selection), tableHit.fragment)
    tableDragAnchor = tableHit; selectionPointerId.value = event.pointerId
    dragSelectionSource = props.model
    scrollRef.value?.setPointerCapture(event.pointerId)
    focus()
    return
  }
  if (!point) return
  event.preventDefault()
  preferredCaretX = undefined
  if (event.button === 0 && event.detail >= 3 && !event.ctrlKey && !event.metaKey && !event.shiftKey) {
    const text = runText(runsForTarget(editingModel.value, point))
    select({ anchor: { ...point, offset: 0 }, focus: { ...point, offset: text.length } })
    focus()
    emit('selection-committed')
    return
  }
  if (event.ctrlKey || event.metaKey) {
    const headingPoint = documentTocHeadingPoint(editingModel.value, blockAtPoint(editingModel.value, point))
    if (headingPoint) {
      emit('navigate-to-heading', headingPoint.cellBlockId ?? headingPoint.blockId, headingPoint.offset)
      return
    }
    const link = documentHyperlinkForSelection(editingModel.value, { anchor: point, focus: point })
    if (link) {
      emit('operation', 'doc.operation.click-hyper-link', { unitId: props.model.id, linkId: link.id,
        ...(props.host ? { segmentId: documentSegmentIdForHost(props.model, props.host) } : {}), source: props.model })
      return
    }
  }
  const latexHit = coordinates && hitTestDocumentLatex(editingModel.value, editingLayout.value, coordinates.x, coordinates.y)
  latexDragSelection = latexHit && !event.shiftKey ? latexHit.selection : undefined
  dragAnchor = event.shiftKey ? { ...props.selection.anchor } : point
  if (latexDragSelection) dragAnchor = latexDragSelection.anchor
  tableDragAnchor = tableHit
  selectionPointerId.value = event.pointerId
  dragSelectionSource = props.model
  scrollRef.value?.setPointerCapture(event.pointerId)
  select(latexDragSelection ?? { anchor: dragAnchor,
    focus: latexHit ? documentLatexDragAnchor(editingModel.value, latexHit.selection, dragAnchor) : point })
  focus()
  if (!event.shiftKey && !latexHit) {
    const source = props.model, linkPoint = { ...point }
    void nextTick(() => {
      if (source === props.model && selectionCollapsed(props.selection) && sameTarget(props.selection.focus, linkPoint) && props.selection.focus.offset === linkPoint.offset) emitHyperlinkInfo(linkPoint, false, source)
    })
  }
}

function openNoteTableContext(focus: DocumentNoteTableFocus, point: { x: number; y: number }, fragment: DocumentTableHit['fragment']) {
  if (!active || disposed || composing.value || storyComposing.value || freehandMode.value || layoutSource !== props.model
    || fragment.tableId !== focus.tableSelection.tableId || !sameDocumentBlockHost(focus.host, fragment.host)) return
  const source = props.model, session = props.captureInputSession?.(source)
  if (props.captureInputSession && !session) return
  noteTableSliceKey.value = documentTableTouchKey(fragment)
  emit('note-table-context', source, focus, point, session)
}
function noteHeaderContext(view: DocumentNoteTableFocus['tableSelection'], event: MouseEvent, fragment: DocumentTableHit['fragment']) {
  if (!props.noteTableFocus || !captureNoteOverlayGesture()?.()) return
  openNoteTableContext({ host: props.noteTableFocus.host, tableSelection: view }, { x: event.clientX, y: event.clientY }, fragment)
}

function tableHeaderContextMenu(selection: DocumentSelection, event: MouseEvent, fragment: DocumentTableHit['fragment']) {
  if (!active || disposed || composing.value || storyComposing.value || legacyStoryActive.value || freehandMode.value) return
  const source = props.model, host = props.host
  clearObjectSelection()
  if (source !== props.model || !sameDocumentBlockHost(host, props.host)) return
  rememberDesktopSlice(selection, fragment)
  if (selection !== props.selection) select(selection)
  if (source === props.model && sameDocumentBlockHost(host, props.host))
    emit('context-menu', { x: event.clientX, y: event.clientY, point: selection.focus, source, host })
}

function contextMenu(event: MouseEvent) {
  notePointerNavigation++
  if (tableTouch.pending || noteTableTouch.pointer !== undefined) { event.preventDefault(); return }
  if (freehandMode.value) { event.preventDefault(); return }
  if (!active || disposed) return
  if(composing.value||storyComposing.value){event.preventDefault();return}
  closeObjectContexts()
  const source = props.model, coordinates = coordinatesFromEvent(event), location = legacyStoryActive.value ? props.story : undefined
  const root = scrollRef.value, contextVersion = objectContextVersion
  const noteRegion = coordinates && hitTestDocumentNoteRegion(layout.value, coordinates.x, coordinates.y)
  if (coordinates && props.noteTableFocus && !event.altKey && !unresolvedNoteTable.value) {
    const hit = hitTestDocumentTable(editingLayout.value, coordinates.x, coordinates.y)
    if (hit && sameDocumentBlockHost(props.noteTableFocus.host, hit.fragment.host)
      && documentTableContextContains(props.noteTableFocus.tableSelection, hit)) {
      event.preventDefault()
      openNoteTableContext(props.noteTableFocus, { x: event.clientX, y: event.clientY }, hit.fragment)
      return
    }
  }
  const otherNote = noteRegion && (props.noteTableFocus || !sameDocumentBlockHost(noteRegion.host, props.host))
  const drawing = otherNote ? undefined : drawingHit(coordinates, event.altKey)?.object
  if(drawing&&root){
    event.preventDefault();cancelDrawingGesture();cancelShapeGesture();cancelImageGesture();cancelSelectionDrag()
    const point=officeEmbedClientPoint(root,event.clientX,event.clientY),key=drawingRefKey(drawing.ref),
      mixed=(props.selectedDrawingRefs??[]).some(ref=>drawingRefKey(ref)===key)
    if (mixed || drawing.ref.kind !== DocDrawingKind.Image) rememberDrawingInstance(drawing.ref, drawing, mixed)
    if(mixed||drawing.ref.kind===DocDrawingKind.Chart||drawing.ref.kind===DocDrawingKind.Group){
      const refs=mixed?[...(props.selectedDrawingRefs??[])]:[drawing.ref]
      props.captureInputSession?.(source)
      const target=captureDrawingUi(refs)
      emit('shape-selection',undefined);emit('image-selection',undefined);emit('drawing-selection',refs)
      if(source!==props.model)return
      focus();void nextTick(()=>{if(contextVersion===objectContextVersion&&drawingUiCurrent(target))drawingContextPoint.value=point})
    }else if(drawing.ref.kind===DocDrawingKind.Shape){
      const target=shapeTarget(drawing.ref.id)!
      emit('drawing-selection',[]);emit('image-selection',undefined);emit('shape-selection',target)
      if(source!==props.model)return
      const ui=captureDrawingUi([drawing.ref])
      focus();void nextTick(()=>{if(contextVersion===objectContextVersion&&drawingUiCurrent(ui)&&shapeTargetCurrent(target))shapeContextPoint.value=point})
    }else{
      const ids=selectedImageIds.value.includes(drawing.ref.id)?[...selectedImageIds.value]:[drawing.ref.id]
      emit('drawing-selection',[]);emit('shape-selection',undefined)
      if(source!==props.model)return
      selectCanvasImage(ids.at(-1)!,drawing.page,()=>{if(contextVersion===objectContextVersion)imageContextPoint.value=point},ids,selectedImageIds.value.includes(drawing.ref.id),{id:drawing.ref.id,page:drawing.page,key:drawing.key})
    }
    requestDraw();return
  }
  const noteGlyph = coordinates && visibleNoteGlyphAt(coordinates)
  if (noteGlyph?.role === 'bodyLabel' && noteGlyph.markerId && noteRegion?.point
    && noteGlyph.noteKind === noteRegion.host.noteKind && noteGlyph.noteId === noteRegion.host.noteId) {
    event.preventDefault()
    if (navigateCanvasNote({ type: 'note', kind: noteGlyph.noteKind, noteId: noteGlyph.noteId, toReference: false, point: noteRegion.point }, source)) {
      emit('context-menu', { x: event.clientX, y: event.clientY, point: noteRegion.point, source, host: noteRegion.host, noteMarkerId: noteGlyph.markerId })
    }
    return
  }
  if (noteRegion && props.noteObjectFocus && !otherNote && coordinates
    && selectInactiveNoteControl(coordinates, { x: event.clientX, y: event.clientY })) { event.preventDefault(); return }
  if (noteRegion && otherNote) {
    event.preventDefault()
    if (coordinates && root && selectInactiveNoteImage(coordinates, event.altKey,
      { context: officeEmbedClientPoint(root, event.clientX, event.clientY) })) return
    if (coordinates && selectInactiveNoteControl(coordinates, { x: event.clientX, y: event.clientY })) return
    if (noteRegion.point && navigateCanvasNote({ type: 'note', kind: noteRegion.host.noteKind, noteId: noteRegion.host.noteId,
      toReference: false, point: noteRegion.point }, source)) {
      emit('context-menu', { x: event.clientX, y: event.clientY, point: noteRegion.point, source, host: noteRegion.host })
    }
    return
  }
  if (coordinates && hitTestDocumentNoteDecoration(layout.value, coordinates.x, coordinates.y)) { event.preventDefault(); return }
  if (!inspectionActive.value && props.host?.kind === DocHostKind.Note && !noteRegion) {
    event.preventDefault()
    const point = coordinates && hitTestDocument(layout.value, coordinates.x, coordinates.y)
    if (point && navigateCanvasNote({ type: 'body', point }, source)) emit('context-menu', { x: event.clientX, y: event.clientY, point, source })
    return
  }
  if (location) {
    event.preventDefault()
    const target = storyAt(coordinates), page = layout.value.pageHeaderFooters[location.page]
    const storyKey = location.area === 'header' ? page?.headerStory : page?.footerStory
    if (storyComposing.value || !coordinates || !target || target.page !== location.page || target.area !== location.area || !page || page.isParityBlank || !storyKey) return
    const lines = documentStoryLayoutLines(layout.value, location), offset = hitTestDocumentStory(lines, coordinates.x, coordinates.y)
    const range = storyRange(), element = storyElement()
    if (!element || !storyEventIsCurrent()) return
    let selected = range
    if (range.start === range.end || offset < range.start || offset > range.end) {
      const line = lines.find(candidate => coordinates.y >= candidate.y && coordinates.y < candidate.y + candidate.height)
      const glyph = line?.glyphs.find(candidate => coordinates.x >= candidate.x && coordinates.x < candidate.x + candidate.width)
      selected = glyph && (props.storyValue ?? '')[glyph.offset] === '\uFFFC' ? { start: glyph.offset, end: glyph.end } : { start: offset, end: offset }
      element.setSelectionRange(selected.start, selected.end)
    }
    syncStorySelection()
    if (source !== props.model || !storyEventIsCurrent()) return
    const actual = storyRange()
    if (actual.start !== selected.start || actual.end !== selected.end) return
    emit('context-menu', { x: event.clientX, y: event.clientY, point: props.selection.focus, source,
      story: { sectionId: page.sectionId, story: storyKey, ...selected } })
    caretVisible.value = true
    requestDraw()
    return
  }
  emit('drawing-selection',[]);emit('shape-selection',undefined)
  if(source!==props.model)return
  imageSelectionRequest++; cancelImageGesture(); emit('image-selection', undefined); imageContextPoint.value = undefined
  const marker = coordinates && hitDocumentListMarker(editingLayout.value, coordinates.x, coordinates.y)
  if (marker) {
    event.preventDefault()
    const point = { ...marker.target, offset: marker.start }
    const listMarker = setMarkerMode(point, 'context')
    if (listMarker && source === props.model) emit('context-menu', { x: event.clientX, y: event.clientY, point, listMarker, source, host: props.host })
    requestDraw()
    return
  }
  const tableHit = coordinates && hitTestDocumentTable(editingLayout.value, coordinates.x, coordinates.y)
  const keepTable = tableHit && documentTableContextContains(props.selection.tableSelection, tableHit)
  const point = keepTable ? undefined : pointFromEvent(event)
  if (tableHit && (keepTable || !point || lineForPoint(editingLayout.value, point)?.tableCellId !== tableHit.cell.cellId)) {
    event.preventDefault()
    const selection = keepTable ? props.selection : documentTableSelectionAtHit(editingModel.value, tableHit, props.selection)
    rememberDesktopSlice(selection, tableHit.fragment)
    if (selection !== props.selection) select(selection)
    if (source === props.model) emit('context-menu', { x: event.clientX, y: event.clientY, point: selection.focus, source, host: props.host })
    return
  }
  if (!point) return
  event.preventDefault()
  const latexHit = coordinates && hitTestDocumentLatex(editingModel.value, editingLayout.value, coordinates.x, coordinates.y)
  const selection = latexHit?.selection ?? documentSelectionForContextMenu(editingModel.value, props.selection, point)
  if (selection !== props.selection) select(selection)
  if (source !== props.model) return
  emit('context-menu', { x: event.clientX, y: event.clientY, point, source, host: props.host })
  caretVisible.value = true
  requestDraw()
}

function pointerMove(event: PointerEvent) {
  if (updateNoteDrag(event)) {
    event.preventDefault()
    if (noteDrag) startDragAutoscroll(event, 'note-table')
    return
  }
  if (moveNoteTableTouch(event)) return
  if (tableScroll.dragging && tableScroll.move(event)) return
  if (tableTouch.move(event, () => coordinatesFromEvent(event, true))) return
  if ((documentScrollbars.dragging.value || !drawingGesture.value && !shapeGesture.value && !imageGesture.value
    && selectionPointerId.value === undefined && !freehandMode.value) && documentScrollbars.pointerMove(event)) {
    drawingCursor.value = undefined; chartContentHover.clear(); clearContentControlHover(); clearHyperlinkHover(); clearNoteHover(); hoverTable.value = undefined
    return
  }
  if (!drawingGesture.value && !shapeGesture.value && !imageGesture.value && selectionPointerId.value === undefined && tableScroll.move(event)) {
    drawingCursor.value = 'pointer'
    hoverTable.value = undefined
    return
  }
  if (freehand.move(event) || freehandMode.value) { drawingCursor.value = undefined; return }
  if ((drawingGesture.value && drawingGesture.value.pointerId !== event.pointerId) || (shapeGesture.value && shapeGesture.value.pointerId !== event.pointerId)
    || (imageGesture.value && imageGesture.value.pointerId !== event.pointerId)) return
  if(drawingPointerMove(event))return
  if (shapePointerMove(event)) return
  if (imageGesture.value?.pointerId === event.pointerId) { event.preventDefault(); moveImageGesture(event); startDragAutoscroll(event, 'image'); return }
  if (selectionPointerId.value === event.pointerId) {
    if (dragSelectionSource !== props.model) { cancelSelectionDrag(); return }
    updateDragSelection(event)
    startDragAutoscroll(event, 'selection')
    return
  }
  const coordinates = coordinatesFromEvent(event)
  const image = imageHitAt(coordinates,event.altKey,event.pointerType)
  const drawing = image?.handle ? undefined : drawingHit(coordinates, event.altKey, event.pointerType)
  chartContentHover.move(event, image?.handle || drawing?.handle ? undefined : drawingHit(coordinates, event.altKey, event.pointerType, true)?.object, coordinates)
  if (image?.handle ? updateImageCursor(image) : updateDrawingCursor(drawing) || updateImageCursor(image)) {
    clearContentControlHover(); clearHyperlinkHover(); emit('hyperlink-hover-end'); clearNoteHover(); hoverTable.value = undefined
    return
  }
  updateContentControlHover(event)
  updateHyperlinkHover(coordinates)
  updateNoteHover(coordinates)
  if (!composing.value && !storyComposing.value) {
    hoverTable.value = coordinates && !legacyStoryActive.value && event.pointerType !== 'touch'
      ? documentTableControlTarget(editingLayout.value.tableFragments ?? [], coordinates, viewport.value.zoom / 100, hoverTable.value)
      : undefined
  }
}
function clearHyperlinkHover() {
  if (hyperlinkHoverTimer) clearTimeout(hyperlinkHoverTimer)
  hyperlinkHoverTimer = undefined; hyperlinkHoverKey = undefined
}
function emitHyperlinkInfo(point: DocumentPoint, fromHover: boolean, source = props.model) {
  if (!active || disposed || composing.value || storyComposing.value || source !== props.model || legacyStoryActive.value) return
  const link = documentHyperlinkForSelection(editingModel.value, collapsedSelection(point))
  if (!link) { if (fromHover) emit('hyperlink-hover-end'); return }
  if (!resolveDocumentPermission(props.model.permissionRules ?? [], props.permissionContext ?? { documentId: props.model.id ?? '', userId: 'local-user' }, 'view', permissionTargetsForSelection(editingModel.value, link.selection)).allowed) return
  const index = documentPublicBodyIndex(props.model, props.host), range = index.data.body.customRanges?.find(range => range.rangeType === 0 && range.rangeId === link.id)
  if (!range || source !== props.model) return
  emit('operation', 'doc.operation.toggle-hyper-link-info-popup', { unitId: props.model.id, linkId: link.id,
    ...(props.host ? { segmentId: documentSegmentIdForHost(props.model, props.host) } : {}), startIndex: range.startIndex, endIndex: range.endIndex, fromHover, source })
}
function updateHyperlinkHover(coordinates: { x: number; y: number } | undefined) {
  if (!active || disposed || composing.value || storyComposing.value || selectionPointerId.value !== undefined || legacyStoryActive.value || !coordinates) {
    clearHyperlinkHover(); emit('hyperlink-hover-end'); return
  }
  const geometry = editingLayout.value, page = documentPageAtPoint(geometry.pages, coordinates.x, coordinates.y)
  const line = (page ? geometry.pageContent[page.index]?.lines ?? [] : geometry.lines).find(line => coordinates.y >= line.y && coordinates.y < line.y + line.height
    && line.glyphs.some(glyph => coordinates.x >= glyph.x && coordinates.x < glyph.x + glyph.width))
  const point = line && hitTestDocument(editingLayout.value, coordinates.x, coordinates.y)
  if (!point) { clearHyperlinkHover(); emit('hyperlink-hover-end'); return }
  const key = JSON.stringify(point)
  if (key === hyperlinkHoverKey) return
  clearHyperlinkHover(); hyperlinkHoverKey = key
  // Hover only observes the session. Renewing it here restores the old caret
  // and scrolls the page under the pointer before the actual pointerdown.
  const source = props.model, host = props.host, session = props.captureInputSession?.()
  hyperlinkHoverTimer = setTimeout(() => {
    hyperlinkHoverTimer = undefined
    const current = props.captureInputSession?.()
    if (key !== hyperlinkHoverKey || source !== props.model || !sameDocumentBlockHost(host, props.host)
      || session?.generation !== current?.generation || session?.modelRevision !== current?.modelRevision
      || session?.valid !== current?.valid) return
    emitHyperlinkInfo(point, true, source)
  }, 350)
}

function updateDragSelection(event: Pick<PointerEvent, 'clientX' | 'clientY' | 'pointerId'>) {
  if (selectionPointerId.value !== event.pointerId || dragSelectionSource !== props.model) return
  const coordinates = coordinatesFromEvent(event)
  if (!coordinates) return
  if (storyDragAnchor) {
    const offset = hitTestDocumentStory(documentStoryLayoutLines(layout.value, storyDragAnchor.location), coordinates.x, coordinates.y)
    focusStory(Math.min(storyDragAnchor.offset, offset), Math.max(storyDragAnchor.offset, offset))
    return
  }
  if (!dragAnchor && !tableDragAnchor) return
  const host = props.host
  const local = host?.kind === DocHostKind.Note ? activeDocumentNoteFragment(layout.value, host, coordinates.x, coordinates.y) : undefined
  if (host?.kind === DocHostKind.Note && !local) return
  const geometry = local?.fragment ?? editingLayout.value
  // Keep the last text endpoint when the pointer leaves a cell. A structural
  // range takes ownership only after the controller's movement threshold.
  const tableHit = tableDragAnchor && !legacyStoryActive.value ? hitTestDocumentTable(geometry, coordinates.x, coordinates.y, tableDragAnchor.fragment.tableId) : undefined
  const crossedCell = tableHit && tableDragAnchor && tableHit.cell.cellId !== tableDragAnchor.cell.cellId
  if (tableDragAnchor && tableHit && tableDragAnchor.fragment.tableId === tableHit.fragment.tableId
    && (tableStructuralDrag || crossedCell && tableDragStart && Math.hypot(coordinates.x - tableDragStart.x, coordinates.y - tableDragStart.y) >= 4)) {
    const range = documentTableRangeBetweenHits(editingModel.value, tableDragAnchor, tableHit, props.selection)
    if (range) {
      tableStructuralDrag = true
      dragAnchor = undefined
      latexDragSelection = undefined
      const selection = crossedCell ? range : documentTableSelectionAtHit(editingModel.value, tableHit, props.selection)
      rememberDesktopSlice(selection, tableHit.fragment)
      select(selection, true, true)
    }
    return
  }
  if (tableStructuralDrag || crossedCell || !dragAnchor) return
  const point = local ? local.region.point : hitTestDocument(geometry, coordinates.x, coordinates.y)
  if (point) {
    const latexHit = hitTestDocumentLatex(editingModel.value, geometry, coordinates.x, coordinates.y)
    const focus = latexHit ? documentLatexDragAnchor(editingModel.value, latexHit.selection, dragAnchor) : point
    const anchor = latexDragSelection ? documentLatexDragAnchor(editingModel.value, latexDragSelection, focus) : dragAnchor
    select({ anchor, focus }, true, true)
  }
}

function cancelSelectionDrag() {
  cancelNoteDrag()
  tableDragStart = undefined
  tableStructuralDrag = false
  tableTouch.cancel()
  if (selectionPointerId.value !== undefined && scrollRef.value?.hasPointerCapture(selectionPointerId.value)) scrollRef.value.releasePointerCapture(selectionPointerId.value)
  selectionPointerId.value = undefined; dragAnchor = undefined; latexDragSelection = undefined; tableDragAnchor = undefined; storyDragAnchor = undefined; dragSelectionSource = undefined; lastDragSelection = undefined
  if (dragScrollSource === 'selection') cancelDragAutoscroll()
}

function cancelDragAutoscroll() {
  if (tableScrollTimer !== undefined) clearTimeout(tableScrollTimer)
  tableScrollTimer = undefined
  cancelAnimationFrame(dragScrollFrame); dragScrollFrame = 0; dragScrollPointer = undefined; dragScrollSource = undefined
}

function startDragAutoscroll(pointer: DocumentTableDragPointer, source: 'selection' | 'overlay' | 'image' | 'note-table') {
  dragScrollPointer = { clientX: pointer.clientX, clientY: pointer.clientY, pointerId: pointer.pointerId, ctrlKey: pointer.ctrlKey, metaKey: pointer.metaKey }
  dragScrollSource = source
  if (!dragScrollFrame) dragScrollFrame = requestAnimationFrame(scrollDrag)
}

function repeatTableSelectionEdge() {
  tableScrollTimer = undefined
  if (dragScrollSource !== 'selection' || !dragScrollPointer) return
  // A pointer may have moved out of the table while this timeout owned the
  // scroll loop. Give page scrolling a frame even without a new pointermove.
  if (!scrollTableSelectionEdge() && !dragScrollFrame && dragScrollPointer && dragScrollSource === 'selection') {
    dragScrollFrame = requestAnimationFrame(scrollDrag)
  }
}
function scrollTableSelectionEdge() {
  const pointer = dragScrollPointer
  if (!active || disposed || !pointer || dragScrollSource !== 'selection' || !tableDragAnchor || dragSelectionSource !== props.model
    || pointer.pointerId !== selectionPointerId.value || !tableViewportEnabled() || tableScrollLocked.value || !tableWindows.value.size
    || !sameDocumentBlockHost(tableDragAnchor.fragment.host, props.host)) return false
  const key = documentTableTouchKey(tableDragAnchor.fragment)
  const region = [...tableWindows.value.values()].find(item => item.key === key)
  const point = region && coordinatesFromEvent(pointer)
  if (!region || !point) return false
  const offset = documentTableDragOffset(region, point, viewport.value.zoom / 100)
  if (offset === undefined || !applyTableOffsets([{ tableId: region.tableId, value: offset }])) return false
  updateDragSelection(pointer)
  if (dragScrollSource === 'selection' && selectionPointerId.value === pointer.pointerId && tableScrollTimer === undefined) {
    tableScrollTimer = setTimeout(repeatTableSelectionEdge, 16)
  }
  return true
}
function scrollDrag() {
  dragScrollFrame = 0
  const element = scrollRef.value, pointer = dragScrollPointer, source = dragScrollSource
  if (!element || !pointer || !source || !active || disposed) { cancelDragAutoscroll(); return }
  if (source === 'selection' && (tableScrollTimer !== undefined || scrollTableSelectionEdge())) return
  const local = officeEmbedClientPoint(element, pointer.clientX, pointer.clientY), edge = 26
  const step = (value: number, start: number, end: number) => value < start + edge ? -Math.min(24, (start + edge - value) * 0.65)
    : value > end - edge ? Math.min(24, (value - end + edge) * 0.65) : 0
  const x = step(local.x, 0, element.clientWidth), y = step(local.y, 0, element.clientHeight)
  if (!x && !y) return
  const left = element.scrollLeft, top = element.scrollTop
  element.scrollLeft += x; element.scrollTop += y
  if (left === element.scrollLeft && top === element.scrollTop) return
  syncViewport('scroll')
  if (source === 'note-table') updateNoteDrag(pointer)
  else if (source === 'selection') updateDragSelection(pointer)
  else if (source === 'image') moveImageGesture({ ...pointer, ...imagePointerModifiers })
  else tableOverlay.value?.continueGesture(pointer)
  if (dragScrollPointer) dragScrollFrame = requestAnimationFrame(scrollDrag)
}

function overlayDragPointer(pointer?: DocumentTableDragPointer) {
  contentControlTableDrag.value = !!pointer
  if (pointer) startDragAutoscroll(pointer, 'overlay')
  else if (dragScrollSource === 'overlay') cancelDragAutoscroll()
}

function onLostCapture(event: PointerEvent) {
  if (noteDrag?.pointer === event.pointerId) { cancelNoteDrag(); return }
  if (endNoteTableTouch(event)) return
  if (arrivingTablePointer === event.pointerId) arrivingTablePointer = undefined
  if (tableScroll.end(event) || tableTouch.end(event)) return
  documentScrollbars.lostCapture(event)
  if (tableDragAnchor && selectionPointerId.value === event.pointerId) cancelSelectionDrag()
  freehand.end(event)
  if (drawingGesture.value?.pointerId === event.pointerId) cancelDrawingGesture()
  if (shapeGesture.value?.pointerId === event.pointerId) cancelShapeGesture()
  if (imageGesture.value?.pointerId === event.pointerId) cancelImageGesture()
}
function pointerUp(event: PointerEvent) {
  if (noteDrag?.pointer === event.pointerId) {
    if (event.type === 'pointerup') updateNoteDrag(event, true)
    else cancelNoteDrag()
    return
  }
  if (endNoteTableTouch(event)) return
  if (arrivingTablePointer === event.pointerId) arrivingTablePointer = undefined
  if (tableScroll.end(event) || tableTouch.end(event)) return
  if (documentScrollbars.pointerUp(event)) return
  if (freehand.end(event)) return
  if (event.type === 'pointercancel') clearContentControlHover()
  if(drawingPointerUp(event))return
  if (shapePointerUp(event)) return
  if (imageGesture.value?.pointerId === event.pointerId) {
    const gesture = imageGesture.value
    if (event.type === 'pointerup') moveImageGesture(event)
    const preview = imageGesturePreview.value
    if (event.type === 'pointerup' && preview && imageTargetCurrent(gesture.target)) {
      if ('members' in gesture && 'updates' in preview && preview.updates.length) emit('image-command', { target: gesture.target,
        command: { id: 'doc.command.transform-images', members: gesture.members, transform: preview.transform } })
      else if (!('members' in gesture) && 'patch' in preview) emit('image-command', { target: gesture.target,
        command: { id: 'doc.command.update-image', imageId: gesture.target.imageId, patch: preview.patch } })
    }
    cancelImageGesture(); cancelDragAutoscroll()
    if(event.type==='pointerup')updateImageCursor(imageHitAt(coordinatesFromEvent(event),event.altKey,event.pointerType))
    focus(); return
  }
  if (selectionPointerId.value !== event.pointerId) return
  if (event.type === 'pointerup' && dragSelectionSource === props.model && (dragAnchor || tableDragAnchor)) {
    updateDragSelection(event)
    emit('selection-committed')
  }
  cancelSelectionDrag()
  focus()
}

function hitTableFromTouch(event: MouseEvent & { pointerType?: string; sourceCapabilities?: { firesTouchEvents?: boolean } | null }) {
  if (event.pointerType !== 'touch' && !event.sourceCapabilities?.firesTouchEvents) return false
  const point = coordinatesFromEvent(event, true)
  return point && documentTableTouchDoubleClick(event, editingLayout.value, point,
    !props.host || storyTableHost.value ? tableWindows.value.values() : [])
}
function doubleClick(event: MouseEvent) {
  notePointerNavigation++
  if (compactTableTools.value && hitTableFromTouch(event)) { event.preventDefault(); return }
  if (freehandMode.value) { event.preventDefault(); return }
  const initialPoint=coordinatesFromEvent(event)
  if (imageControlAt(initialPoint)) { event.preventDefault(); return }
  const objectHit = drawingHit(initialPoint, event.altKey)
  if (objectHit && (objectHit.handle || objectHit.object.ref.kind === DocDrawingKind.Chart || objectHit.object.ref.kind === DocDrawingKind.Group)) {
    event.preventDefault()
    if (!objectHit.handle && objectHit.object.ref.kind === DocDrawingKind.Chart && drawingsEditable([objectHit.object.ref])) emit('drawing-operation', objectHit.object,captureDrawingUi([objectHit.object.ref]))
    return
  }
  const shapePoint=coordinatesFromEvent(event),shapeHit=shapePoint&&documentShapeAtPoint(shapeRaster.sources.value,shapePoint.x,shapePoint.y,props.host,event.altKey)
  if(shapeHit&&shapeEditable(shapeHit.shape.id)){event.preventDefault();rememberDrawingInstance({ kind: 'shape', id: shapeHit.shape.id }, shapeHit);const target=shapeTarget(shapeHit.shape.id)!;emit('shape-selection',target);emit('shape-operation',{target,mode:'text'});return}
  if (!active || disposed) return
  const coordinates = coordinatesFromEvent(event), location = storyAt(coordinates)
  if (composing.value || storyComposing.value) {
    if (!location || location.page === props.story?.page && location.area === props.story.area) return
    cancelInput(false)
  }
  if (coordinates && (visibleNoteGlyphAt(coordinates)
    || hitTestDocumentNoteDecoration(layout.value, coordinates.x, coordinates.y))) { event.preventDefault(); return }
  const noteRegion = coordinates && hitTestDocumentNoteRegion(layout.value, coordinates.x, coordinates.y)
  if (!inspectionActive.value && noteRegion && (props.noteTableFocus || !sameDocumentBlockHost(noteRegion.host, props.host))) {
    event.preventDefault()
    if (coordinates && selectInactiveNoteImage(coordinates, event.altKey, 'edit')) return
    if (coordinates && props.noteTableFocus && selectInactiveNoteControl(coordinates)) return
    if (noteRegion.point) navigateCanvasNote({ type: 'note', kind: noteRegion.host.noteKind, noteId: noteRegion.host.noteId,
      toReference: false, point: noteRegion.point })
    return
  }
  if (!inspectionActive.value && props.host?.kind === DocHostKind.Note && !noteRegion) {
    const point = coordinates && hitTestDocument(layout.value, coordinates.x, coordinates.y)
    if (point) { event.preventDefault(); navigateCanvasNote({ type: 'body', point }) }
    return
  }
  const storyPage = location && layout.value.pageHeaderFooters[location.page], activeStory = location && props.host?.kind === DocHostKind.Story
    && props.host.sectionId === storyPage?.sectionId && props.host.story === (location.area === 'header' ? storyPage?.headerStory : storyPage?.footerStory)
  if (location && coordinates && !activeStory) {
    event.preventDefault()
    const blockLayout = location.area === 'header' ? storyPage?.headerBlockLayout : storyPage?.footerBlockLayout
    if (blockLayout) {
      const point = hitTestDocument(documentLayoutForBlockHost(layout.value, blockLayout.host), coordinates.x, coordinates.y)
      emit('open-story', location, point)
      void nextTick(focus)
      return
    }
    const offset = hitTestDocumentStory(documentStoryLayoutLines(layout.value, location), coordinates.x, coordinates.y)
    const word = props.story?.page === location.page && props.story.area === location.area ? documentFormattingWordRange(props.storyValue ?? '', offset) : undefined
    emit('open-story', location)
    focusStory(word?.start ?? offset, word?.end ?? offset, location)
    return
  }
  const latexHit = coordinates && hitTestDocumentLatex(editingModel.value, editingLayout.value, coordinates.x, coordinates.y)
  const imageHit = coordinates && documentImageAtPoint(editingModel.value, editingLayout.value, coordinates.x, coordinates.y, event.altKey)
  if (imageHit) {
    event.preventDefault()
    const studio = props.studio, unitId = props.model.id
    if (studio && unitId && !readOnly.value) {
      const carrier = officeOleCarriers(editingModel.value).find(item => item.kind === 'document' && item.imageId === imageHit.blockId)
      if (carrier) {
        const target = { unitId, carrierId: carrier.id }
        const capabilities = officeOleFor(studio).capabilities(target)
        const command = capabilities.editDocument ? OFFICE_OLE_COMMANDS.editDocument : capabilities.editWorkbook ? OFFICE_OLE_COMMANDS.editWorkbook : undefined
        if (command) {
          void studio.executeCommand(command, target).catch(error => {
            if (!(error instanceof DOMException && error.name === 'AbortError'))
              emit('notify', error instanceof Error ? error.message : '嵌入附件打开失败。')
          })
          return
        }
      }
    }
    selectCanvasImage(imageHit.blockId, imageHit.page, target => emit('image-operation', { target, mode: 'edit' }), [imageHit.blockId], false,
      { id: imageHit.blockId, page: imageHit.page, key: documentImageInstanceKey(imageHit) })
    return
  }
  if (latexHit) { event.preventDefault(); requestLatexEdit(latexHit); return }
  const point = pointFromEvent(event)
  if (!point) return
  if ((!location || props.host) && coordinates) {
    const block = blockAtPoint(editingModel.value, point)
    const line = block && readOfficeEmbeddedDocBlock(block.metadata) && editingLayout.value.lines.find(line =>
      sameTarget(line.target, point) && coordinates.x >= line.x && coordinates.x <= line.x + line.width
      && coordinates.y >= line.y && coordinates.y <= line.y + line.height)
    if (block && line) {
      event.preventDefault()
      emit('open-embedding', block.id, props.host)
      return
    }
  }
  preferredCaretX = undefined
  const text = runText(runsForTarget(editingModel.value, point))
  const word = documentWordBoundaryAt(text, point.offset)
  if (word) {
    select({ anchor: { ...point, offset: word.start }, focus: { ...point, offset: word.end } })
    emit('selection-committed')
  }
}

function revealTableColumns() {
  const view = displaySelection.value.tableSelection
  if (!view || !tableWindows.value.size || props.host && !storyTableHost.value || tableScroll.dragging) return
  if (!tableWindowViewAllowed(view.tableId) || props.tableCommandLocked?.(DOCUMENT_TABLE_VIEWPORT_COMMANDS.ensureColumns)) return
  const fragment = columnRevealTarget(view.tableId)
  if (!fragment) return
  const start = tableKeyboardCursor?.focus.column ?? view.range.startColumn
  const end = tableKeyboardCursor?.focus.column ?? view.range.endColumn
  const changes = documentTableColumnOffsets(fragment, tableWindows.value, start, end, true)
  if (changes) applyTableOffsets(changes)
}
function ensureCaretVisible() {
  if (props.noteObjectFocus || props.tableInputCleared) return
  if (layoutController || layoutSource !== displayModel.value) { pendingCaretReveal = true; return }
  const element = scrollRef.value
  if (!element || !focused.value || selectionPointerId.value !== undefined || dragScrollSource || selectedImageIds.value.length) return
  revealTableColumns()
  if (!displaySelection.value.tableSelection) {
    if (!props.host || storyTableHost.value) {
      const offsets = documentTableCaretOffsets(tableSourceLayout.value, tableWindows.value, displaySelection.value.focus)
      applyTableOffsets(offsets)
    }
    const code = documentCodeCaretScrollOffset(sourceEditingLayout.value, displaySelection.value.focus, codeScrollOffsets.value, sourceCodeScrollRegions.value)
    if (code && Math.abs(code.offset - (codeScrollOffsets.value[code.key] ?? 0)) > 1e-6) codeScrollOffsets.value = { ...codeScrollOffsets.value, [code.key]: code.offset }
  }
  const cell = documentTableSelectionFocusCell(editingLayout.value, displaySelection.value, tableKeyboardCursor?.focus, mobileTableSlice.value ?? desktopTableSlice.value)
  // A structural focus hidden by a locked window has no text caret to reveal.
  if (displaySelection.value.tableSelection && !cell) { pendingCaretReveal = false; return }
  const rectangle = cell && documentTableVisibleRect(cell)
  const caret = rectangle ? { ...rectangle, width: Math.min(30, rectangle.width), height: Math.min(30, rectangle.height) } : caretRect(editingLayout.value, displaySelection.value.focus)
  if (!caret) { pendingCaretReveal = true; return }
  pendingCaretReveal = false
  const offset = documentRectScrollOffset(layout.value, viewport.value, caret)
  if (element.scrollLeft !== offset.left) element.scrollLeft = offset.left
  if (element.scrollTop !== offset.top) element.scrollTop = offset.top
  syncViewport('selection')
}

function bodyEventIsCurrent(event: Event): boolean {
  const input = inputElement()
  return active && !disposed && !drawingInstanceMissing.value && !props.noteTableFocus && !props.noteObjectFocus && !props.tableInputCleared && !legacyStoryActive.value && !(props.host?.kind === DocHostKind.Story && props.storyReadonly && !readOnly.value) && !!input && input !== blockedBodyInput && event.target === input
}

function beforeInput(event: InputEvent) {
  preferredCaretX = undefined
  if (props.pasteOptionsMode) emit('dismiss-paste-options')
  if (!bodyEventIsCurrent(event) || bodyTextReadOnly.value) { event.preventDefault(); return }
  if (protectedFormTextInput.value && (event.inputType === 'insertParagraph' || event.inputType === 'insertLineBreak')) { event.preventDefault(); return }
  if (composing.value || event.isComposing || event.inputType === 'insertCompositionText') return
  if (event.inputType === 'insertText' && event.data != null) {
    event.preventDefault()
    dispatchCommand({ id: 'doc.command.insert-text', text: event.data, autoFormat: event.data === ' ' ? 'space' : 'typing' })
  }
  else if (event.inputType === 'insertLineBreak' || event.inputType === 'insertParagraph') {
    event.preventDefault()
    dispatchCommand(event.inputType === 'insertParagraph' ? { id: 'doc.command.insert-text', text: '\n', autoFormat: 'enter' }
      : { id: 'doc.command.insert-text', text: '\u2028' })
  }
  else if (event.inputType.startsWith('delete')) {
    event.preventDefault()
    if (!readOnly.value && selectedImageIds.value.length && selectedImage.value) removeCanvasImages()
    else dispatchCommand({ id: 'doc.command.delete', direction: event.inputType.includes('Forward') ? 1 : -1 })
  }
  else if (event.inputType === 'historyUndo') { event.preventDefault(); emit('undo') }
  else if (event.inputType === 'historyRedo') { event.preventDefault(); emit('redo') }
}

function inputFallback(event: Event) {
  const input = inputElement()
  if (!bodyEventIsCurrent(event) || composing.value || !input?.value) return
  if (bodyTextReadOnly.value) { input.value = ''; return }
  const text = input.value
  input.value = ''
  dispatchCommand({ id: 'doc.command.insert-text', text, ...((event as InputEvent).inputType === 'insertText' ? { autoFormat: text === ' ' ? 'space' : 'typing' } : {}) })
}

function compositionStart(event: CompositionEvent) {
  preferredCaretX = undefined
  if (!bodyEventIsCurrent(event) || bodyTextReadOnly.value) return
  try {
    const context = props.permissionContext ?? { documentId: props.model.id ?? '', userId: 'local-user' }
    const inputSelection = prepareDocumentContentControlTextInputSelection(editingModel.value, props.selection, { controlId: explicitInputControlId() })
    const permission = resolveDocumentPermission(props.model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(editingModel.value, inputSelection))
    if (!permission.allowed) throw new Error('此选区不允许编辑')
    if (props.selection.tableSelection) {
      const state = documentTableCommandState(editingModel.value, props.selection, { id: 'doc.command.table-set-range-text', mode: 'replace', text: '' }, context)
      if (!state.available) throw new Error(state.reason ?? '此表格选区不允许输入')
    } else assertDocumentTextSelectionEditable(editingModel.value, inputSelection)
  } catch (error) {
    const input = inputElement()
    if (input) input.value = ''
    blockedBodyInput = input; bodyBridgeVersion.value++
    emit('notify', error instanceof Error ? error.message : String(error))
    return
  }
  compositionSession = props.captureInputSession?.(props.model)
  if ((props.captureInputSession && !compositionSession?.valid) || !bodyInputSessionCurrent()) {
    compositionSession = undefined
    const input = inputElement()
    if (input) input.value = ''
    blockedBodyInput = input
    bodyBridgeVersion.value++
    return
  }
  if (selectedImageIds.value.length) { imageSelectionRequest++; cancelImageGesture(); imageContextPoint.value = undefined; emit('image-selection', undefined) }
  composing.value = true
  pendingText = ''
  compositionSelection.value = cloneDocumentSelection(props.selection)
  compositionRange = compositionSelection.value
  compositionModel = props.model
  compositionHost = props.host ? { ...props.host } : undefined
  compositionControlId = explicitInputControlId()
  compositionInput = inputElement()
  compositionMarks = { ...props.typingMarks }
}

function bodyCompositionCurrent() {
  return active && !disposed && !bodyTextReadOnly.value && !legacyStoryActive.value && sameDocumentBlockHost(compositionHost, props.host) && compositionModel === props.model && !!compositionRange
    && compositionControlId === explicitInputControlId()
    && compositionInput === inputElement()
    && sameTarget(compositionRange.anchor, props.selection.anchor) && compositionRange.anchor.offset === props.selection.anchor.offset
    && sameTarget(compositionRange.focus, props.selection.focus) && compositionRange.focus.offset === props.selection.focus.offset
    && sameDocumentTableViewSelection(compositionRange.tableSelection, props.selection.tableSelection)
    && bodyInputSessionCurrent()
}

function bodyInputSessionCurrent() {
  if (!props.captureInputSession) return true
  const current = props.captureInputSession()
  // A public draft starts only after its current Canvas model has captured a
  // session. The standalone editor has no public-session callback.
  return compositionSession?.valid === true && current?.valid === true
    && compositionSession.modelRevision === current.modelRevision && compositionSession.generation === current.generation
    && current.location.kind === DocInputKind.Body && sameDocumentInputLocation(current.location, compositionSession.location)
    && sameDocumentInputLocation(current.location, documentInputLocation(props.selection, undefined, props.host))
}

function cancelBodyComposition(refocus = true) {
  const hadComposition = composing.value
  composing.value = false
  compositionSelection.value = null
  compositionRange = undefined
  compositionModel = undefined
  compositionInput = undefined
  compositionMarks = {}
  compositionSession = undefined
  compositionHost = undefined
  compositionControlId = undefined
  pendingText = ''
  if (hadComposition) { preview.value = null; if (active && !disposed) relayout() }
  const input = inputElement()
  if (input) input.value = ''
  if (hadComposition) {
    blockedBodyInput = input
    bodyBridgeVersion.value++
    if (refocus) void nextTick(() => { if (active && !disposed && !legacyStoryActive.value) inputElement()?.focus({ preventScroll: true }) })
  }
}

function compositionUpdate(event: CompositionEvent) {
  if (!bodyEventIsCurrent(event)) return
  if (!composing.value) return
  if (!bodyCompositionCurrent() || !compositionRange) { cancelBodyComposition(); return }
  pendingText = event.data
  if (!pendingText) {
    preview.value = null; compositionSelection.value = cloneDocumentSelection(compositionRange); relayout(); return
  }
  const model = cloneDocument(props.model)
  try {
    const selection = applyDocumentEditorCommand(model, { unitId: props.model.id ?? '', selection: compositionRange,
      command: { id: 'doc.command.insert-text', text: pendingText, marks: compositionMarks,
        ...(props.listRangeRequest && (props.listTextRanges?.length ?? 0) > 1 ? { listSelection: {
          markerBlockId: props.listRangeRequest.markerBlockId, mode: props.listRangeRequest.mode } } : {}),
        host: props.host, activeContentControlId: compositionControlId } }, props.permissionContext ?? { documentId: props.model.id ?? '', userId: 'local-user' })
    preview.value = model
    compositionSelection.value = selection
    relayout()
  } catch (error) { cancelBodyComposition(); emit('notify', error instanceof Error ? error.message : String(error)) }
}

function compositionEnd(event: CompositionEvent) {
  if (!bodyEventIsCurrent(event)) return
  if (!composing.value || !bodyCompositionCurrent()) { cancelBodyComposition(); return }
  // UI Events §3.6.7.3: an empty final result is valid, including cancellation.
  // A previous candidate is never an authoritative replacement for that result.
  const text = event.data
  const marks = compositionMarks
  const input = inputElement(), focusedInput = document.activeElement === input
  const sourceUnit = props.model.id, sourceHost = props.host && { ...props.host }
  if (focusedInput) focused.value = false
  composing.value = false
  compositionRange = undefined
  compositionModel = undefined
  compositionInput = undefined
  compositionMarks = {}
  compositionSession = undefined
  compositionHost = undefined
  compositionControlId = undefined
  compositionSelection.value = null
  preview.value = null
  if (input) input.value = ''
  // The SDK keeps native composition state until completion (Word SDK 9.4.0,
  // sdk-all.js:15910-15912). Our Ant bridge owns one session: retire its native
  // node before publishing so synchronous or delayed completion input cannot
  // write a second transaction. No timed suppression swallows later typing.
  blockedBodyInput = input
  const bridgeVersion = ++bodyBridgeVersion.value
  if (text) dispatchCommand({ id: 'doc.command.insert-text', text, marks })
  pendingText = ''
  if (focusedInput) void nextTick(() => {
    if (!disposed && active && bodyBridgeVersion.value === bridgeVersion && props.model.id === sourceUnit
      && sameDocumentBlockHost(props.host, sourceHost) && !legacyStoryActive.value
      && (document.activeElement === input || document.activeElement === document.body)) inputElement()?.focus({ preventScroll: true })
  })
  relayout()
}

let preferredCaretX: number | undefined

function movePage(direction: 'up' | 'down', extend: boolean) {
  const element = scrollRef.value
  if (!element || !editingLayout.value.lines.length) return
  const caret = caretRect(editingLayout.value, props.selection.focus)
  if (!caret) return
  const scale = Math.max(0.1, viewZoom.value / 100)
  const cssStep = Math.max(120, Math.round(viewport.value.height * 0.85)) * (direction === 'down' ? 1 : -1)
  const layoutStep = cssStep / scale
  if (preferredCaretX === undefined) preferredCaretX = caret.x
  const target = hitTestDocument(editingLayout.value, preferredCaretX, caret.y + layoutStep)
  if (!target) return
  const maxScroll = Math.max(0, element.scrollHeight - element.clientHeight)
  element.scrollTop = Math.max(0, Math.min(maxScroll, element.scrollTop + cssStep))
  syncViewport('selection')
  select({ anchor: extend ? props.selection.anchor : target, focus: target }, false)
}

function move(direction: 'left' | 'right' | 'up' | 'down' | 'home' | 'end', extend: boolean, byWord: boolean) {
  const model = editingModel.value
  if (direction !== 'up' && direction !== 'down' || byWord) preferredCaretX = undefined
  if (props.selection.tableSelection) {
    const result = navigateDocumentTableSelection(model, props.selection, direction, extend, byWord, tableKeyboardCursor)
    if (!result) return
    const context = props.permissionContext ?? { documentId: props.model.id ?? '', userId: 'local-user' }
    if (!tableWindowViewAllowed(result.cursor.tableId) || !resolveDocumentPermission(props.model.permissionRules ?? [], context,
      'view', permissionTargetsForSelection(model, result.selection)).allowed) return
    const affinitySelection = { ...result.selection, tableSelection: { ...result.selection.tableSelection!,
      ...(props.selection.tableSelection.pageAffinity === undefined ? {} : { pageAffinity: props.selection.tableSelection.pageAffinity }) } }
    // Resolve the physical page before the horizontal window clips its destination column.
    const source = props.host && !storyTableHost.value ? editingLayout.value : tableSourceLayout.value
    const destination = documentTableKeyboardDestination(source, affinitySelection, result.cursor.focus, desktopTableSlice.value)
    const cell = destination?.cell
    const next = cell ? { ...result.selection, tableSelection: { ...result.selection.tableSelection!, pageAffinity: cell.page },
      anchor: { ...result.selection.anchor, pageAffinity: cell.page }, focus: { ...result.selection.focus, pageAffinity: cell.page } } : result.selection
    rememberDesktopSlice(next, destination?.fragment)
    tableKeyboardCursor = result.cursor
    select(next, false)
    return
  }
  tableKeyboardCursor = undefined
  if (byWord && (direction === 'up' || direction === 'down')) {
    const point = documentAccessibleParagraphPoint(props.model, model, visibleTextTargets.value, props.selection.focus,
      direction === 'up' ? -1 : 1, props.permissionContext)
    if (point) select({ anchor: extend ? props.selection.anchor : point, focus: point }, false)
    return
  }
  const ordered = orderedSelection(model, props.selection)
  let point = { ...props.selection.focus }
  if (!extend && !selectionCollapsed(props.selection) && (direction === 'left' || direction === 'right')) point = { ...(direction === 'left' ? ordered.start : ordered.end) }
  else if (direction === 'home' || direction === 'end') {
    if (byWord) {
      const targets = visibleTextTargets.value
      const target = direction === 'home' ? targets[0] : targets.at(-1)
      if (target) point = { ...target, offset: direction === 'home' ? 0 : runText(runsForTarget(model, target)).length }
    } else {
      point = documentPhysicalLineNavigation(editingLayout.value, point, direction) ?? point
    }
  } else if (direction === 'left' || direction === 'right') {
    const text = runText(runsForTarget(model, point))
    if (byWord) {
      const nextOffset = documentNextWordBoundaryOffset(text, point.offset, direction)
      if (nextOffset !== point.offset) {
        point.offset = nextOffset
      } else {
        const targets = visibleTextTargets.value
        const index = targets.findIndex((target) => sameTarget(target, point))
        const target = targets[index + (direction === 'left' ? -1 : 1)]
        if (target) point = { ...target, offset: direction === 'left' ? runText(runsForTarget(model, target)).length : 0 }
      }
      select({ anchor: extend ? props.selection.anchor : point, focus: point }, false)
      return
    }
    const offsets = graphemeOffsets(text)
    const visual = documentVisualHorizontalNavigation(editingLayout.value, point, direction)
    if (visual) { select({ anchor: extend ? props.selection.anchor : visual, focus: visual }, false); return }
    const offset = direction === 'left' ? offsets.filter((value) => value < point.offset).at(-1) : offsets.find((value) => value > point.offset)
    if (offset != null) point.offset = offset
    else {
      const targets = visibleTextTargets.value
      const index = targets.findIndex((target) => sameTarget(target, point))
      const target = targets[index + (direction === 'left' ? -1 : 1)]
      if (target) point = { ...target, offset: direction === 'left' ? runText(runsForTarget(model, target)).length : 0 }
    }
  } else {
    if (preferredCaretX === undefined) preferredCaretX = caretRect(editingLayout.value, point)?.x
    point = documentPhysicalLineNavigation(editingLayout.value, point, direction, preferredCaretX) ?? point
  }
  select({ anchor: extend ? props.selection.anchor : point, focus: point }, false)
}

function keydown(event: KeyboardEvent) {
  if(event.defaultPrevented||!bodyEventIsCurrent(event)||!inputElement()?.matches(':focus'))return
  if (!['Control', 'Meta', 'Shift', 'Alt'].includes(event.key)) clearListMarker()
  if (props.pasteOptionsMode && !['Control', 'Meta', 'Shift', 'Alt'].includes(event.key)) emit('dismiss-paste-options')
  if (event.isComposing || composing.value || storyComposing.value || event.keyCode === 229) return
  const command = event.ctrlKey || event.metaKey
  const key = event.key.toLowerCase()
  if (key === 'escape' && !command && freehandMode.value) {
    event.preventDefault(); event.stopPropagation(); freehand.cancel(); emit('freehand-exit'); return
  }
  if (key === 'tab' && !command && !event.altKey && (readOnly.value || leaveEditorOnTab)) {
    leaveEditorOnTab = false
    return
  }
  if (!['control', 'meta', 'shift', 'alt'].includes(key)) {
    leaveEditorOnTab = key === 'escape' && !command && !event.altKey
  }
  if (command && !event.altKey && !event.shiftKey && ['f', 'h', 'p'].includes(key)) return
  if(objectKeydown(event))return
  if (readOnly.value) {
    if (command && key === 'c') return
    const fillForm = !contentControlReadOnly.value, comment = nativeDocumentProtectionAllows(props.model, 'comment')
    if (fillForm && event.key === 'ArrowDown' && event.altKey && !command && !event.shiftKey
      && selectedContentControlHighlight.value && contentControlOverlay.value?.openSelectedValue()) {
      event.preventDefault(); event.stopPropagation(); return
    }
    if (!hostReadOnly.value && (fillForm || comment) && command && !event.altKey && (key === 'z' || key === 'y')) {
      event.preventDefault(); event.stopPropagation()
      if (key === 'y' || event.shiftKey) emit('redo'); else emit('undo')
      return
    }
    if (protectedFormTextInput.value && !command && !event.altKey && (key === 'backspace' || key === 'delete')) {
      event.preventDefault()
      dispatchCommand({ id: 'doc.command.delete', direction: key === 'backspace' ? -1 : 1 })
      return
    }
    if (command && key === 'a') {
      event.preventDefault()
      clearObjectSelection()
      const targets = visibleTextTargets.value, first = targets[0], last = targets.at(-1)
      if (first && last) select({ anchor: { ...first, offset: 0 }, focus: { ...last, offset: runText(runsForTarget(editingModel.value, last)).length } })
    } else if (event.key === 'Escape') {
      event.preventDefault()
      cancelInput(false); emit('image-selection', undefined); emit('shape-selection', undefined); emit('drawing-selection', [])
      if (props.host?.kind === DocHostKind.Story) emit('close-story')
    } else if ((event.key === 'PageUp' || event.key === 'PageDown') && !command && !event.altKey) {
      event.preventDefault()
      movePage(event.key === 'PageDown' ? 'down' : 'up', event.shiftKey)
    } else {
      const direction = ({ ArrowLeft: 'left', ArrowRight: 'right', ArrowUp: 'up', ArrowDown: 'down', Home: 'home', End: 'end' } as const)[event.key as 'ArrowLeft']
      if (direction) { event.preventDefault(); move(direction, event.shiftKey, command) }
    }
    return
  }
  if (!['Control', 'Meta', 'Shift', 'Alt'].includes(event.key)) nextPasteMode = command && event.shiftKey && key === 'v' ? 'text' : 'source'
  if (event.key === 'ArrowDown' && event.altKey && !command && !event.shiftKey && !selectedImageIds.value.length
    && !selectedDrawings.value.length && !canvasShape.value && selectedContentControlHighlight.value
    && contentControlOverlay.value?.openSelectedValue()) {
    event.preventDefault(); event.stopPropagation(); return
  }
  const paragraphShortcut = resolveParagraphShortcut(event)
  const nonbreaking = documentNonbreakingCharacterShortcut(event)
  if (nonbreaking) {
    if (selectedImageIds.value.length || selectedDrawings.value.length || canvasShape.value || document.activeElement !== inputElement()) return
    event.preventDefault(); event.stopPropagation()
    emit('operation', 'doc.command.insert-special-character', { value: nonbreaking })
    return
  }
  if (paragraphShortcut) {
    if (selectedImageIds.value.length || selectedDrawings.value.length || canvasShape.value || document.activeElement !== inputElement()) return
    event.preventDefault(); event.stopPropagation()
    dispatchCommand(paragraphShortcut)
    return
  }
  const sizeDirection = documentFontSizeShortcut(event)
  if (sizeDirection) {
    if (selectedImageIds.value.length || selectedDrawings.value.length || canvasShape.value || document.activeElement !== inputElement()) return
    event.preventDefault(); event.stopPropagation()
    dispatchCommand({ id: 'doc.command.change-font-size', direction: sizeDirection })
    return
  }
  const inlineFormat = documentInlineFormatShortcut(event)
  if (inlineFormat) {
    if (selectedImageIds.value.length || selectedDrawings.value.length || canvasShape.value || document.activeElement !== inputElement()) return
    event.preventDefault(); event.stopPropagation()
    emit('toggle-format', inlineFormat)
    return
  }
  if (event.key === 'Escape') {
    tableOverlay.value?.cancelInteraction(); cancelSelectionDrag(); tablePreview.value = undefined
    if (props.host?.kind === DocHostKind.Story) { event.preventDefault(); cancelInput(false); emit('close-story'); return }
  }
  if (key === 'f9' && !command && !event.altKey && !event.shiftKey) {
    if (document.activeElement !== inputElement()) return
    event.preventDefault(); event.stopPropagation()
    emit('refresh-fields', props.model, undefined, cloneDocumentSelection(props.selection))
    return
  }
  const activeBlock = blockAtPoint(editingModel.value, props.selection.focus)
  const codeBlock = documentStructuredBlockAtSelection(editingModel.value, props.selection, 'code') ?? activeBlock
  if (!props.selection.tableSelection && codeBlock && codeBlockData(codeBlock)) {
    if (command && event.key === 'Enter') {
      event.preventDefault()
      emit('code-block-exit', codeBlock.id)
      return
    }
    if (event.key === 'Tab' && !command) {
      event.preventDefault()
      dispatchCommand({ id: 'doc.command.indent-code-block', blockId: codeBlock.id, direction: event.shiftKey ? -1 : 1 })
      return
    }
  }
  if (event.key === ' ' && !command && activeBlock?.type === DocBlockType.Checklist && props.selection.focus.offset === 0 && selectionCollapsed(props.selection)) {
    event.preventDefault()
    dispatchCommand({ id: 'doc.command.toggle-checklist-item', blockId: activeBlock.id })
  } else if (command && key === 'a') {
    event.preventDefault()
    clearObjectSelection()
    const targets = visibleTextTargets.value
    const first = targets[0]
    const last = targets.at(-1)
    if (first && last) select({ anchor: { ...first, offset: 0 }, focus: { ...last, offset: runText(runsForTarget(editingModel.value, last)).length } })
  } else if (command && (key === 'z' || key === 'y')) {
    event.preventDefault()
    if (key === 'y' || event.shiftKey) emit('redo')
    else emit('undo')
  }
  else if (command && key === 's') { event.preventDefault(); event.stopPropagation(); emit('save') }
  else if (event.key === 'Enter') {
    event.preventDefault()
    dispatchCommand(command && !props.host ? { id: 'doc.command.insert-page-break' } : {
      id: 'doc.command.insert-text', text: event.shiftKey ? '\u2028' : '\n', ...(!event.shiftKey && !event.altKey && !command ? { autoFormat: 'enter' } : {}),
    })
  } else if (event.key === 'Backspace' || event.key === 'Delete') {
    event.preventDefault()
    const isMac = /Mac|iPhone|iPad/u.test(scrollRef.value?.ownerDocument.defaultView?.navigator.platform ?? '')
    const granularity = (isMac ? event.altKey : command) && !event.shiftKey ? 'word' : 'character'
    dispatchCommand({ id: 'doc.command.delete', direction: event.key === 'Backspace' ? -1 : 1, granularity })
  } else if (event.key === 'Tab') {
    if (command || event.altKey) return
    event.preventDefault()
    const tab = documentTabCommand(editingModel.value, props.selection, event.shiftKey)
    if (tab) dispatchCommand(tab)
    else if (!event.shiftKey) dispatchCommand({ id: 'doc.command.insert-text', text: '\t' })
  } else if ((event.key === 'PageUp' || event.key === 'PageDown') && !command && !event.altKey) {
    event.preventDefault()
    movePage(event.key === 'PageDown' ? 'down' : 'up', event.shiftKey)
  } else {
    const direction = ({ ArrowLeft: 'left', ArrowRight: 'right', ArrowUp: 'up', ArrowDown: 'down', Home: 'home', End: 'end' } as const)[event.key as 'ArrowLeft']
    if (direction) { event.preventDefault(); move(direction, event.shiftKey, command) }
  }
}

function copy(event: ClipboardEvent, cut = false) {
  if (!bodyEventIsCurrent(event) || composing.value || !selectedImage.value && !canvasShape.value && !selectedDrawings.value.length && !props.listTextRanges?.length && selectionCollapsed(props.selection)) return
  event.preventDefault()
  if (cut && readOnly.value) return
  if (event.clipboardData) emit('clipboard-copy', event.clipboardData, cut)
}
function paste(event: ClipboardEvent) {
  if (!bodyEventIsCurrent(event)) return
  event.preventDefault()
  if (readOnly.value) return
  const mode = nextPasteMode
  nextPasteMode = 'source'
  if (!composing.value && event.clipboardData) emit('clipboard-paste', {
    html: event.clipboardData.getData('text/html'),
    text: event.clipboardData.getData('text/plain'),
    files: Array.from(event.clipboardData.files).filter(file => isDocumentClipboardImageType(file.type)),
  }, mode)
}

function scrollToDocumentStart(): boolean {
  const element = scrollRef.value
  if (!active || disposed || !element?.isConnected || !scrollbarViewAllowed.value || composing.value || storyComposing.value || preview.value
    || layoutSource !== props.model || layout.value.inspectionHost || !layout.value.pages.length) return false
  // The outline title addresses the viewport origin, independent of the page
  // inset. A pending caret reveal must not undo this view-only navigation.
  viewportRestoreVersion++
  pendingCaretReveal = false
  pendingScrollRestore = undefined
  element.scrollTo({ top: 0, ...(layout.value.pageLayoutType === 'horizontal' ? { left: 0 } : {}), behavior: 'instant' })
  syncViewport('selection')
  return true
}
function scrollToPage(index: number) {
  const page = layout.value.pages[index]
  const origin = sceneOffset(layout.value, { ...viewport.value, scrollLeft: 0, scrollTop: 0 })
  if (page && scrollRef.value) scrollRef.value.scrollTo({ ...(layout.value.pageLayoutType === 'horizontal'
    ? { left: Math.max(0, origin.x + page.x * viewZoom.value / 100 - 16) } : { top: Math.max(0, page.y * viewZoom.value / 100 - 16) }), behavior: 'smooth' })
}
const noteImageLabel = computed(() => {
  const object = props.noteObjectFocus
  const image = object && documentImageEntries(editingModel.value).find(entry => entry.imageId === object.imageId)?.image
  return `${object?.host.noteKind === DocNoteKind.Footnote ? '脚注' : '尾注'}图片${image?.alt ? '，' + image.alt : ''}`
})
function noteTableKeys(event: KeyboardEvent, focus: DocumentNoteTableFocus) {
  if (event.key === 'Escape' && noteDrag) { event.preventDefault(); event.stopPropagation(); cancelNoteDrag(); return }
  if (event.defaultPrevented || event.isComposing || event.altKey || !active || disposed || noteDrag || noteTableTouch.pointer !== undefined
    || composing.value || storyComposing.value || unresolvedNoteTable.value || layoutSource !== props.model
    || !sameDocumentBlockHost(focus.host, props.host)) return
  const directions = { ArrowLeft: 'left', ArrowRight: 'right', ArrowUp: 'up', ArrowDown: 'down', Home: 'home', End: 'end' } as const
  if (!Object.hasOwn(directions, event.key)) return
  event.preventDefault(); event.stopPropagation()
  const { host, tableSelection } = focus, source = props.model, session = props.captureInputSession?.(source)
  if (props.captureInputSession && (!session || !sameDocumentNoteTableFocus(session.noteTable, focus))) return
  const previous = noteKeyboard?.source === source && noteKeyboard.generation === session?.generation
    && sameDocumentNoteTableFocus(noteKeyboard.focus, focus) ? noteKeyboard.cursor : undefined
  const geometry = editingLayout.value
  const strip = geometry.tableFragments?.find(item => documentTableTouchKey(item) === noteTableSliceKey.value)
  try {
    const { view, cursor } = navigateDocumentTableView(editingModel.value, tableSelection, directions[event.key as keyof typeof directions],
      event.shiftKey, event.ctrlKey || event.metaKey, previous)
    const destination = documentTableKeyboardDestination(geometry, { tableSelection: { ...view, pageAffinity: tableSelection.pageAffinity } }, cursor.focus, strip)
    if (!destination || !sameDocumentBlockHost(destination.cell.host, host)) return
    const next = { ...view, pageAffinity: destination.cell.page }
    if (!navigateCanvasNote({ type: 'note', kind: host.noteKind, noteId: host.noteId, toReference: false, tableSelection: next })) return
    noteKeyboard = { source, focus: { host, tableSelection: next }, cursor, generation: session && session.generation + 1 }
    noteTableSliceKey.value = destination.fragment && documentTableTouchKey(destination.fragment)
  } catch (error) {
    if (!(error instanceof RangeError || error instanceof TypeError)) throw error
    noteKeyboard = undefined
  }
}

function noteObjectKeys(event: KeyboardEvent) {
  if (props.noteTableFocus) { noteTableKeys(event, props.noteTableFocus); return }
  const object = props.noteObjectFocus
  if (!object || !active || disposed || selectedImageIds.value.length !== 1 || selectedImageIds.value[0] !== object.imageId) return
  const action = documentDrawingKeyAction(event)
  if (!action) return
  // Escape bubbles to the workbench to restore the real body selection.
  if (action.kind === 'escape' && !imageContextPoint.value && !imageGesture.value) return
  if (action.kind === 'escape') { event.preventDefault(); closeObjectContexts(); cancelImageGesture(); focus(); return }
  if (action.kind !== 'move') { objectKeydown(event); return }
  event.preventDefault(); event.stopPropagation()
  if (!imageEditable()) return
  try {
    const command = documentDrawingNudgeCommand(editingModel.value, layout.value, drawingSelectionObjects.value,
      [{ kind: 'image', id: object.imageId }], action.x, action.y)
    const position = command?.id === 'doc.command.transform-drawings' && command.positions?.[0]
    if (position && position.ref.kind === DocDrawingKind.Image && position.ref.id === object.imageId) {
      imageCommand({ id: 'doc.command.update-image', imageId: object.imageId, patch: {
        ...(position.positionH ? { positionH: position.positionH } : {}), ...(position.positionV ? { positionV: position.positionV } : {}),
      } })
    }
  } catch (error) { emit('notify', error instanceof Error ? error.message : String(error)) }
}
// A late layout may publish after the inspector opens. Reveal only once per
// focus transition so later scrolling never snaps back to the first page.
let pendingTableReveal: DocumentNoteTableFocus | undefined
watch(() => props.noteTableFocus, value => {
  if (noteKeyboard && !sameDocumentNoteTableFocus(value, noteKeyboard.focus)) noteKeyboard = undefined
  if (noteDrag) cancelNoteDrag()
  if (!sameDocumentNoteTableFocus(value, mobileNoteFocus)) cancelNoteTableTouch(true)
  unresolvedNoteTable.value = undefined
  pendingTableReveal = value
  if (!value || value.tableSelection.pageAffinity === undefined) noteTableSliceKey.value = undefined
  pendingCaretReveal = false
  requestDraw()
}, { flush: 'sync' })
pendingTableReveal = props.noteTableFocus
watch(() => props.tableInputCleared, () => requestDraw())
watch(editingLayout, (next, previous) => {
  const focus = props.noteTableFocus, key = noteMobileSlice.value
  if (!key || !focus || !sameDocumentNoteTableFocus(focus, mobileNoteFocus) || layoutSource !== props.model
    || !sameDocumentBlockHost(props.host, focus.host) || !sameDocumentBlockHost(layout.value.inspectionHost, props.inspectionHost)) return
  const rebound = rebindNoteTableSlice(previous, next, focus, key, mobileNotePointer, viewZoom.value / 100)
  if (rebound === key) return
  cancelNoteTableTouch(!rebound)
  noteTableSliceKey.value = noteMobileSlice.value = rebound
  requestDraw()
}, { flush: 'post' })
watch([() => props.noteTableFocus, editingLayout, scrollRef], () => {
  const focus = pendingTableReveal, element = scrollRef.value
  if (!focus || focus !== props.noteTableFocus || !element || !active || disposed || layoutSource !== props.model
    || !sameDocumentBlockHost(props.host, focus.host) || !sameDocumentBlockHost(layout.value.inspectionHost, props.inspectionHost)) return
  const view = focus.tableSelection
  const candidates = (editingLayout.value.tableFragments ?? []).filter(strip => strip.tableId === view.tableId
    && (view.pageAffinity === undefined || strip.page === view.pageAffinity))
  const pointed = candidates.filter(strip => documentTableTouchKey(strip) === noteTableSliceKey.value)
  for (const strip of pointed.length ? pointed : candidates) {
    const frame = documentTableSelectionFrame(strip, view, documentTableVisibleRect(strip))
    if (!frame) continue
    pendingTableReveal = undefined
    if (view.pageAffinity !== undefined) noteTableSliceKey.value = documentTableTouchKey(strip)
    const endpoint = noteKeyboard?.source === props.model && sameDocumentNoteTableFocus(noteKeyboard.focus, focus)
      ? documentTableKeyboardDestination(editingLayout.value, { tableSelection: view }, noteKeyboard.cursor.focus, strip)?.cell : undefined
    const offset = documentRectScrollOffset(layout.value, viewport.value, endpoint ? documentTableVisibleRect(endpoint) : frame.bounds)
    element.scrollLeft = offset.left; element.scrollTop = offset.top
    syncViewport('selection'); requestDraw()
    return
  }
}, { flush: 'post' })
let pendingNoteReveal: DocumentNoteObjectFocus | undefined
watch(() => props.noteObjectFocus, value => { pendingNoteReveal = value }, { immediate: true, flush: 'sync' })
watch([() => props.noteObjectFocus, editingLayout, () => selectedImageIds.value, scrollRef], () => {
  const object = pendingNoteReveal, element = scrollRef.value
  if (!object || object !== props.noteObjectFocus || !element || !active || disposed || layoutSource !== props.model
    || !sameDocumentBlockHost(props.host, object.host) || !sameDocumentBlockHost(layout.value.inspectionHost, props.inspectionHost)
    || selectedImageIds.value[0] !== object.imageId) return
  const image = editingLayout.value.images.find(item => item.objectImage && item.blockId === object.imageId && !item.drawingGroupId)
  if (!image) return
  pendingNoteReveal = undefined; pendingCaretReveal = false
  selectedImagePage.value = image.page
  rememberDrawingInstance({ kind: 'image', id: object.imageId }, { page: image.page, key: documentImageInstanceKey(image) }, false)
  const offset = documentRectScrollOffset(layout.value, viewport.value, image)
  element.scrollLeft = offset.left; element.scrollTop = offset.top
  syncViewport('selection'); requestDraw()
}, { flush: 'post' })
function scrollToBlock(id: string) {
  const line = editingLayout.value.lines.find((candidate) => (candidate.target.cellBlockId ?? candidate.target.blockId) === id)
  const origin = sceneOffset(layout.value, { ...viewport.value, scrollLeft: 0, scrollTop: 0 })
  if (line && scrollRef.value) scrollRef.value.scrollTo({ top: Math.max(0, line.y * viewZoom.value / 100 - 28),
    ...(layout.value.pageLayoutType === 'horizontal' ? { left: Math.max(0, origin.x + line.x * viewZoom.value / 100 - 28) } : {}), behavior: 'smooth' })
}
function captureScrollOffset(): DocumentScrollOffset | undefined {
  const element = scrollRef.value
  return element ? { left: element.scrollLeft, top: element.scrollTop } : undefined
}
function restoreScrollOffset(offset: DocumentScrollOffset) {
  const element = scrollRef.value
  if (!element || !active || disposed || !Number.isFinite(offset.left) || !Number.isFinite(offset.top)) return
  pendingCaretReveal = false
  // A captured body viewport takes precedence over caret/zoom reveals queued
  // by the same host transition. The next user selection captures this version.
  pendingScrollRestore = { version: ++viewportRestoreVersion, source: props.model, selection: JSON.stringify(props.selection),
    host: props.host ? { ...props.host } : undefined, session: props.captureInputSession?.(), offset: { ...offset } }
  applyPendingScrollRestore()
}
function applyPendingScrollRestore() {
  const request = pendingScrollRestore
  if (!request) return
  const current = () => {
    const session = props.captureInputSession?.()
    return !disposed && active && request.version === viewportRestoreVersion && request.source === props.model
      && request.selection === JSON.stringify(props.selection) && sameDocumentBlockHost(request.host, props.host)
      && (!request.session || session?.valid && session.generation === request.session.generation && session.modelRevision === request.session.modelRevision)
  }
  const ready = () => !layoutController && layoutSource === displayModel.value && sameDocumentBlockHost(layout.value.inspectionHost, props.inspectionHost)
  if (!current()) { pendingScrollRestore = undefined; return }
  if (!ready()) return
  pendingScrollRestore = undefined
  void nextTick(() => {
    if (!current()) return
    if (!ready()) { pendingScrollRestore = request; return }
    const element = scrollRef.value
    if (!element) return
    element.scrollLeft = Math.max(0, request.offset.left); element.scrollTop = Math.max(0, request.offset.top)
    syncViewport('selection')
  })
}
function revealStory(target: StoryLocation) {
  const entry = layout.value.pageHeaderFooters[target.page], el = scrollRef.value
  if (!entry || entry.isParityBlank || !el) return
  const y = (target.area === 'header' ? entry.headerTop : entry.footerBottom) * viewZoom.value / 100
  if (layout.value.pageLayoutType === 'horizontal') {
    const origin = sceneOffset(layout.value, { ...viewport.value, scrollLeft: 0, scrollTop: 0 })
    const left = origin.x + entry.x * viewZoom.value / 100
    if (left < el.scrollLeft + 30 || left > el.scrollLeft + el.clientWidth - 30) el.scrollLeft = Math.max(0, left - 16)
  }
  if (y < el.scrollTop + 30 || y > el.scrollTop + el.clientHeight - 30) el.scrollTop = Math.max(0, y - el.clientHeight / 2)
  focus()
}
/** SDT navigation closes value UI without canceling the document's text/IME session. */
function cancelContentControlPopup() { pendingContentControlFocus = undefined; contentControlOverlay.value?.cancelInteraction() }
function cancelInput(refocus = true) { if (noteTableTouch.pointer !== undefined) cancelNoteTableTouch(); tableScroll.cancel(); tableTouch.cancel(true); clearHyperlinkHover(); clearContentControlHover(); cancelDrawingGesture(); cancelShapeGesture(); freehand.cancel(); imageSelectionRequest++; nextPasteMode = 'source'; clearNoteHover(); cancelImageGesture(); imageContextPoint.value = undefined; structuredOverlay.value?.cancelInteraction(); cancelContentControlPopup(); tableOverlay.value?.cancelInteraction(); cancelSelectionDrag(); tableKeyboardCursor = undefined; cancelBodyComposition(refocus); cancelStoryInput(refocus) }
function canReplaceListSelection() {
  return active && !disposed && !legacyStoryActive.value && !composing.value && !storyComposing.value
    && selectionPointerId.value === undefined && !drawingGesture.value && !shapeGesture.value && !imageGesture.value
    && !contentControlTableDrag.value && (!tablePreview.value || tablePreview.value.resize === 'hover')
}
function captureDrawingInstances(refs: readonly DocumentDrawingRef[]) {
  return drawingAffinity.value.size ? captureDocumentDrawingInstances(drawingObjects.value, refs, drawingAffinity.value) : undefined
}

defineExpose({ captureDrawingInstances, canReplaceListSelection, setMarkerMode, positionTable, focus, focusStory, revealStory, storyRange, cancelInput, cancelContentControlPopup, clearImageSelection, executeContentControlCommand, scrollToPage, scrollToDocumentStart, scrollToBlock, captureScrollOffset, restoreScrollOffset, backend, getLayout: () => layout.value, getLayoutOwner: () => canvasOwner, isBodyComposing: () => composing.value })
</script>

<template>
  <div ref="viewportContainerRef" class="document-canvas-container" :style="viewportStyle">
  <div ref="viewportRootRef" class="document-canvas-viewport" @wheel="onWheel" @pointerleave="hoverTable = undefined; tableScroll.leave()">
    <div ref="hostRef" class="document-surface" aria-hidden="true" />
    <div ref="scrollRef" class="document-scroll" :style="{ cursor: documentScrollbars.hover.value || documentScrollbars.dragging.value ? 'default' : freehandMode ? undefined : drawingCursor }" :class="{ 'document-freehand-active': freehandMode }" role="region" :data-note-table="noteTableFocus?.tableSelection.tableId" :data-note-image="noteObjectFocus?.imageId" @keydown.self="noteObjectKeys" :aria-label="noteTableFocus ? (noteTableFocus.host.noteKind === DocNoteKind.Footnote ? '脚注表格' : '尾注表格') : noteObjectFocus ? noteImageLabel : readOnly ? '文档历史预览' : '文档画布编辑区'" tabindex="-1" @scroll="onScroll" @pointerdown="event => { if (pasteOptionsMode) emit('dismiss-paste-options'); pointerDown(event) }" @pointermove="pointerMove" @pointerleave="event => { documentScrollbars.leave(); chartContentHover.clear(); if (!drawingGesture && !shapeGesture && !imageGesture) drawingCursor = undefined; leaveContentControlHover(); clearHyperlinkHover(); emit('hyperlink-hover-end'); leaveTableSurface(event); deferNoteHoverHide() }" @pointerup="pointerUp" @pointercancel="pointerUp" @lostpointercapture="onLostCapture" @dblclick="event => { if (documentScrollbars.contains(event)) event.preventDefault(); else doubleClick(event) }" @contextmenu="event => { if (documentScrollbars.contains(event)) event.preventDefault(); else contextMenu(event) }">
      <div class="document-scroll-spacer" :style="spacerStyle" />
    </div>
    <Tooltip v-if="scrollbarTooltip" :open="true" :trigger="[]" :title="scrollbarTooltipLabel" :unique="false" placement="left" :arrow="false"
      :align="{ offset: [0, 0] }" :auto-adjust-overflow="false" destroy-on-hidden fresh
      :styles="{ root: { pointerEvents: 'none' }, container: { pointerEvents: 'none', whiteSpace: 'nowrap', padding: '4px 8px',
        fontSize: '12px', fontWeight: 500, lineHeight: '16px', fontVariantNumeric: 'tabular-nums', color: token.colorTextSecondary,
        background: token.colorBgElevated, border: `1px solid ${token.colorBorder}`, borderRadius: '4px', boxShadow: token.boxShadowSecondary } }">
      <span aria-hidden="true" class="document-scrollbar-tooltip-anchor" :style="{ left: scrollbarTooltip.left + 'px', top: scrollbarTooltip.top + 'px' }" />
    </Tooltip>
    <Tooltip v-if="chartHover?.text" :open="true" :trigger="[]" :title="chartHover.text" :unique="false" placement="top" :arrow="false" fresh
      :styles="{ root: { pointerEvents: 'none' }, container: { whiteSpace: 'pre-line' } }">
      <span aria-hidden="true" class="document-chart-hover-anchor" :style="{ left: chartHover.x + 'px', top: chartHover.y + 'px' }" />
    </Tooltip>
    <DocumentContentControlOverlay ref="contentControlOverlay" :source="model" :model="displayEditingModel" :layout="layout" :geometries="contentControlGeometries"
      :selection="displaySelection" :viewport="viewport" :value-target="contentControlValueTarget" :value-selected="!!selectedContentControlHighlight" :active-control-id="activeContentControl?.id" :popup-mode="activeContentControlPopupMode" :host="host" :permission="permissionContext"
      :capture-input-session="captureInputSession" :inactive="legacyStoryActive || !contentControlActive" :disabled="contentControlReadOnly || composing || storyComposing"
      @anchor-hover="setContentControlAnchorHovered" @selection="selectContentControl" @command="dispatchContentControlCommand" @signature="request => emit('content-control-signature', request)" @focus="focusContentControl" @notify="message => emit('notify', message)" />

    <!-- Keep child sessions alive while a new parent layout is prepared. -->
    <DocumentEmbeddingOverlay v-if="studio && model.id" :studio="studio" :model="model" :layout="layout" :viewport="viewport"
      :permission="permissionContext" :active="contentControlActive"
      :disabled="composing || storyComposing" @enter="enterEmbedding" @open="expandEmbedding" @return-focus="focus" />
    <DocumentDrawingOverlay :objects="selectedDrawings" :layout="layout" :viewport="viewport" :disabled="!drawingsEditable()" :inactive="legacyStoryActive||!contentControlActive||!!drawingGesture"
      :target="drawingToolbarTarget" :owner="accessibilityId" :context-point="drawingContextPoint" @close-context="closeDrawingContext" @focus="restoreDrawingUiFocus" @group="drawingGroup" @ungroup="drawingUngroup" @format="drawingOperation"
      @remove="target=>drawingDispatch({id:'doc.command.remove-drawings',selection:[...(selectedDrawingRefs??[])]},target)"
      @arrange="(arrange,target)=>drawingDispatch({id:'doc.command.arrange-drawings',selection:[...(selectedDrawingRefs??[])],arrange},target)" />
    <DocumentShapeOverlay :shape="canvasShape" :layout="layout" :viewport="viewport" :visible="shapeToolbarVisible !== false && !shapeGesture" :disabled="!shapeEditable()"
      :inactive="legacyStoryActive||!contentControlActive||!!shapeGesture" :target="shapeToolbarTarget" :owner="accessibilityId" :context-point="shapeContextPoint" @close-context="closeDrawingContext" @focus="restoreDrawingUiFocus"
      @format="target=>shapeOperation('format',target)" @text="target=>shapeOperation('text',target)" @remove="target=>{if(selectedShapeId)shapeCommand({id:'doc.command.remove-shapes',shapeIds:[selectedShapeId]},target)}"
      @arrange="(arrange,target)=>{if(selectedShapeId)shapeCommand({id:'doc.command.arrange-shapes',shapeIds:[selectedShapeId],arrange},target)}"
      @wrap="(wrap,target)=>{if(canvasShape)shapeCommand({id:'doc.command.update-shape-placement',shapeId:canvasShape.shape.id,placement:documentShapeWrapPlacement(canvasShape.shape,wrap)},target)}" />
    <OfficeOleDocumentOverlay v-if="studio && model.id" :studio="studio" :model="model" :layout="layout" :viewport="viewport"
      :image-ids="selectedImageIds" :rectangle="imageGesturePreview?.rectangle ?? selectedImageFrame" :active="contentControlActive && !legacyStoryActive"
      :disabled="composing || storyComposing" :gesture="!!imageGesture" @focus="focus" @notify="message => emit('notify', message)" />
    <DocumentImageOverlay v-if="!selectedOleImage" :image="selectedImage?.image" :rectangle="imageGesturePreview?.rectangle ?? selectedImageFrame" :selected-count="selectedImageIds.length"
      :layout="layout" :viewport="viewport" :disabled="imageReadOnly" :rotation-above="drawingControls.get(selectedImageControlKey)?.rotationSide === 'top'" :geometry-disabled="!imageGeometryState.available" :geometry-reason="imageGeometryState.reason" :arrange-disabled="!imageArrangeAvailable"
      :inactive="legacyStoryActive || !contentControlActive || !!imageGesture" :context-point="imageContextPoint" :target="imageToolbarTarget" :owner="accessibilityId" @close-context="closeImageContext" @focus="restoreDrawingUiFocus" @edit="imageOperation"
      @remove="removeCanvasImages" @reset="resetCanvasImage"
      @arrange="arrangeCanvasImages" @align="alignCanvasImages" />
    <DocumentTableOverlay :key="noteOverlayKey" :note-owner-key="noteOverlayKey" v-if="!noteObjectFocus && (noteTableFocus ? !unresolvedNoteTable : !tableInputCleared)" ref="tableOverlay"
      :note-view="noteTableFocus?.tableSelection" :capture-note-gesture="captureNoteOverlayGesture" @note-context="noteHeaderContext" @note-selection="selectNoteHeader" @note-preview="previewNoteHeader" @control-hover="fragment => tableScroll.control(documentTableTouchKey(fragment))" @panel="value => tablePanel = value" :model="displayEditingModel" :layout="editingLayout" :selection="displaySelection" :viewport="viewport" :permission="permissionContext" :hover="hoverTable" :mobile-focused="noteTableFocus ? !!noteMobileSlice : !!mobileFocusedTableId" :mobile-table-slice-key="noteTableFocus ? noteMobileSlice : mobileTableSliceKey" :desktop-table-slice-key="noteTableFocus ? noteTableSliceKey : desktopTableSliceKey"
      :font-list="tableFonts" :locale="locale" :translate="translate" :floating-toolbar="tableFloatingToolbar" :command-locked="tableCommandLocked"
      :disabled="!contentControlActive || !documentVisible || readOnly || composing || storyComposing || (host?.kind === DocHostKind.Story && storyReadonly)"
      :composing="composing && contentControlActive && documentVisible && !readOnly && !(host?.kind === DocHostKind.Story && storyReadonly)" :story-active="legacyStoryActive"
      @selection="selectFromTableControls" @command="submitTableOverlayCommand" @operation="(id, params) => { if (!readOnly) emit('operation', id, params) }" @context-menu="tableHeaderContextMenu" @preview="value => tablePreview = value" @delete-preview="value => tableDeleteHeaders = value" @drag-pointer="overlayDragPointer" @focus="focus" @notify="value => emit('notify', value)" />
    <DocumentHeadingCollapseOverlay v-if="!host && !inspectionActive && !legacyStoryActive" :model="model" :layout="layout" :viewport="viewport"
      :permission="permissionContext" :capture-input-session="captureInputSession" :disabled="readOnly || !contentControlActive || composing || storyComposing"
      @command="dispatchCommand" />
    <DocumentStructuredOverlay ref="structuredOverlay" :drawings="drawingObjects" :source="model" :model="displayEditingModel" :layout="editingLayout" :source-layout="sourceEditingLayout" :code-scroll-regions="sourceCodeScrollRegions" :selection="displaySelection" :viewport="viewport"
      :host="host" :permission="permissionContext" :capture-input-session="captureInputSession" :code-scroll-offsets="codeScrollOffsets" :content-control-label="!!activeContentControl && activeContentControl.appearance !== 'hidden'"
      :inactive="legacyStoryActive || !contentControlActive || !documentVisible" :disabled="readOnly || composing || storyComposing || (host?.kind === DocHostKind.Story && storyReadonly)" :chart-command-disabled="chartCommandDisabled"
      :table-command-locked="tableCommandLocked" :table-block-menu-override="tableBlockMenuOverride"
      @command="dispatchStructuredCommand" @operation="dispatchStructuredOperation" @code-scroll="scrollCode" @focus="focusStructured" />
   <Popover :open="!!noteHover" placement="bottomLeft" :title="noteHover ? `${noteHover.preview.kind === DocNoteKind.Footnote ? '脚注' : '尾注'} ${noteHover.preview.label}` : ''">
      <template #content>
        <div v-if="noteHover" class="document-note-preview" data-document-note-preview :style="{ color: token.colorText }" @pointerenter="keepNoteHover" @pointerleave="deferNoteHoverHide">
          <p>{{ noteHover.preview.text || '空注释' }}</p>
          <span v-if="noteHover.preview.truncated" :style="{ color: token.colorTextSecondary }">…</span>
          <Button type="link" size="small" @click="navigateNotePreview">转到注释</Button>
        </div>
      </template>
      <span class="document-note-preview-anchor" :style="noteHoverStyle" aria-hidden="true" />
    </Popover>
    <DocumentHyperlinkInfoPopup v-if="hyperlinkInfo && hyperlinkInfoPosition" :info="hyperlinkInfo" :position="hyperlinkInfoPosition"
      @action="action => emit('hyperlink-popup-action', action)" @hold="emit('hyperlink-popup-hold')" @leave="emit('hyperlink-hover-end')" />
    <DocumentPasteOptions v-if="pasteOptionsMode && pasteOptionsPosition" :mode="pasteOptionsMode" :position="pasteOptionsPosition"
      :busy="pasteOptionsBusy" :translate="translate" @change="mode => emit('change-paste-mode', mode)" @dismiss="emit('dismiss-paste-options', true)" />
    <DocumentAccessibilityMirror :id="accessibilityId" :state="accessibilityState" :active="focused && !legacyStoryActive" :composing="composing || storyComposing" />
    <TextArea v-if="!noteObjectFocus && !noteTableFocus" :key="bodyBridgeVersion" ref="inputRef" class="document-input-bridge" :aria-describedby="legacyStoryActive ? undefined : accessibilityId" :aria-description="readOnly ? undefined : '按 Esc 再按 Tab 可将焦点移出编辑器'" aria-keyshortcuts="Control+ArrowUp Control+ArrowDown Meta+ArrowUp Meta+ArrowDown" :style="inputStyle" :aria-label="host?.kind === DocHostKind.Story ? host.story.toLowerCase().includes('header') ? '编辑页眉' : '编辑页脚' : '文档文字输入'" :readonly="bodyTextReadOnly" autocapitalize="off" autocomplete="off" spellcheck="false" variant="borderless" @beforeinput="beforeInput" @input="inputFallback" @keydown="keydown" @compositionstart="compositionStart" @compositionupdate="compositionUpdate" @compositionend="compositionEnd" @focus="bodyFocusChanged" @blur="bodyFocusChanged" @copy="copy($event)" @cut="copy($event, true)" @paste="paste" />
    <TextArea v-if="legacyStoryActive && story" :key="`${model.id}:${story.page}:${story.area}:${storyBridgeVersion}`" ref="storyRef" class="document-story-bridge" :style="storyStyle" :aria-label="story.area === 'header' ? '编辑页眉' : '编辑页脚'" :value="storyInputValue" :readonly="readOnly || storyReadonly" :rows="1" :change-on-composing="true" variant="borderless" @keydown="storyKeys" @keyup="syncStorySelection" @select="syncStorySelection" @beforeinput="storyBeforeInput" @compositionstart="storyCompositionStart" @compositionend.capture="captureStoryCompositionEnd" @compositionend="storyCompositionEnd" @change="storyInputChanged" @focus="storyFocusChanged" @blur="storyFocusChanged" />
    <Alert v-if="error" class="canvas-error" type="error" show-icon :message="error" role="alert" />
    <Alert v-if="watermarkCanvas.error.value" class="document-watermark-error" type="error" show-icon closable
      :title="watermarkCanvas.error.value" aria-label="水印显示错误" @close="closeWatermarkError" @pointerdown.stop />
    <Alert v-if="shapeRaster.error.value||chartRender.error.value" class="document-shape-error" type="error" show-icon closable :title="shapeRaster.error.value||chartRender.error.value" aria-label="绘图呈现错误" @close="()=>{shapeRaster.error.value='';chartRender.error.value=''}" @pointerdown.stop />
    <Alert v-if="authorWatermarkCanvas.error.value" class="document-author-watermark-error" type="error" show-icon closable
      :title="authorWatermarkCanvas.error.value" aria-label="作者水印显示错误" @close="closeAuthorWatermarkError" @pointerdown.stop />
    <span class="backend-announcement" aria-hidden="true">{{ backend }}</span>
  </div>
  </div>
</template>

<style scoped>
.document-canvas-viewport { position: absolute; inset: 0; overflow: hidden; }
.document-canvas-container { position: relative; min-width: 0; min-height: 0; flex: 1; overflow: hidden; background: var(--document-viewport-background); }
.document-surface { position: absolute; inset: 0; pointer-events: none; }
.document-scroll { position: absolute; inset: 0; overflow: auto; scrollbar-width: none; overscroll-behavior: contain; touch-action: none; direction: ltr; cursor: text; outline: none; }
.document-scroll::-webkit-scrollbar { display: none; }
.document-scrollbar-tooltip-anchor { position: absolute; width: 0; height: 0; pointer-events: none; }
.document-chart-hover-anchor { position: absolute; width: 1px; height: 1px; pointer-events: none; }
.document-scroll.document-freehand-active { cursor: crosshair; }
.document-scroll-spacer { pointer-events: none; }
.document-note-preview-anchor { position: absolute; pointer-events: none; }
.document-note-preview { max-width: 320px; }
.document-note-preview p { display: -webkit-box; -webkit-box-orient: vertical; -webkit-line-clamp: 6; max-height: 9em; overflow: hidden; margin: 0 0 6px; white-space: pre-wrap; overflow-wrap: anywhere; }
.document-story-bridge { position: absolute; z-index: 3; width: 1px; height: 1px; min-height: 1px; padding: 0; border: 0; outline: 0; opacity: 0.01; resize: none; overflow: hidden; caret-color: transparent; color: transparent; background: transparent; white-space: pre; pointer-events: none; }
.document-story-bridge :deep(textarea) { width: 1px; height: 1px; min-height: 1px; padding: 0; border: 0; opacity: 0.01; resize: none; overflow: hidden; caret-color: transparent; color: transparent; background: transparent; white-space: pre; pointer-events: none; }
.document-input-bridge { position: absolute; z-index: 2; width: 1px; height: 1px; min-height: 1px; padding: 0; border: 0; outline: 0; opacity: 0.01; resize: none; overflow: hidden; caret-color: transparent; color: transparent; background: transparent; white-space: pre; }
.document-input-bridge :deep(textarea) { position: absolute; inset: 0; width: 1px; height: 1px; min-height: 1px; padding: 0; border: 0; outline: 0; opacity: 0.01; resize: none; overflow: hidden; caret-color: transparent; color: transparent; background: transparent; white-space: pre; }
.backend-announcement { position: absolute; width: 1px; height: 1px; overflow: hidden; clip-path: inset(50%); }
.canvas-error { position: absolute; top: 20px; left: 20px; right: 20px; }
.document-watermark-error { position: absolute; z-index: 6; bottom: 20px; inset-inline-start: 20px; max-width: calc(100% - 40px); }
.document-shape-error { position: absolute; z-index: 6; bottom: 110px; inset-inline-start: 20px; max-width: calc(100% - 40px); }
.document-author-watermark-error { position: absolute; z-index: 6; bottom: 70px; inset-inline-start: 20px; max-width: calc(100% - 40px); }
</style>
