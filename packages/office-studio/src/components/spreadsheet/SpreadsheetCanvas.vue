<script setup lang="ts">
import { SheetAxes, isSheetAxis, type SheetAxis } from '../../domain/sheet-axis-structure.ts'
import SheetCellImageGallery from './SheetCellImageGallery.vue'
import { hitSheetCellImage, type SheetCellImageHit } from '../../rendering/spreadsheet/cell-image-hit.ts'
import { isSheetCellImageVisible, sheetCellBodyContent as cellGalleryBody } from '../../features/sheet-images/sheet-cell-body-content.ts' 
import { sheetOutlineBlockedDepth, sheetOutlineCanvasCommandLevel } from '../../features/sheet-outline/sheet-outline-view.ts'
import '../../platform/ribbon/office-menu-popup.css'
import { readOfficeEmbeddedSheetDrawing } from '../../features/collaboration/office-server-embedding'
import { officeEmbedClientPoint, officeEmbedHasInnerBoundary } from '../../features/embedding/office-embed-client-point'
import { computed, h, inject, nextTick, onActivated, onDeactivated, onMounted, onUnmounted, ref, shallowRef, useId, watch, type VNode } from 'vue'
import { Alert, AutoComplete, Button, Dropdown, Form, FormItem, Input, Tooltip, theme } from 'antdv-next'
import type { RenderBackend, RenderSurface } from '../../rendering/contracts'
import type { DrawCommand } from '../../rendering/contracts'
import { interactionTint } from '../../rendering/interaction-colors'
import { useWorkbenchThemeColorTokens } from '../../platform/workbench-theme-colors.ts'
import { createSpreadsheetInteractionTheme, SHEET_DEFAULT_TEXT_COLOR, sheetEditorCaretColor } from '../../rendering/spreadsheet/interaction-theme.ts'
import { createSheetDragScrollState, stepSheetDragScroll, type SheetDragScrollState } from '../../rendering/spreadsheet/drag-scroll.ts'
import type { CellRange, TimelineLevel, SheetTableModel, ChartModel, PivotTableModel } from '../../domain/model'
import type { SheetCellCommentPoint } from '../../domain/sheet-cell-threads'
import { nativeSheetRestriction } from '../../domain/sheet-native-protection'
import { chartSheetFitRatio, chartSheetPageLayout } from '../../features/charts/chart-sheet-presentation.ts'
import type { OfficePresenceMember } from '../../features/collaboration/office-presence-value'
import type { ITimelineRange } from '../../domain/timeline-filters.ts'
import { createRenderSurface } from '../../rendering/createRenderSurface'
import { sheetShiftWheelDistance } from './sheet-shift-wheel.ts'
import { sheetWheelZoomRatio, sheetZoomPercent } from '../../domain/sheet-zoom.ts'
import type { SheetFormulaReferenceCanvasState } from '../../features/sheet-workbench/sheet-formula-reference-pick.ts'
import type { GridHit, GridRange, GridViewport, SpreadsheetRenderSheet } from '../../rendering/spreadsheet/layout'
import { cellAddress, GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH, parseAddress, SpreadsheetGeometry } from '../../rendering/spreadsheet/layout'
import { accessibleSheetCell, accessibleSheetRanges } from '../../rendering/spreadsheet/accessibility.ts'
import { composeSpreadsheetScene, createSpreadsheetCellPaint, createSpreadsheetSceneLayers, displayCell, sheetNumberFormatPreviewPatternAt } from '../../rendering/spreadsheet/scene'
import { threadPanelMarkCommands } from '../../rendering/spreadsheet/thread-panel-mark.ts'
import { sheetLinkRevealAddress, sheetHyperlinkAnchor, sheetLinkSelectionAnchor, sheetRichLinkHits, type SheetLinkAnchor } from '../../rendering/spreadsheet/hyperlink-anchor.ts'
import { sheetRichTextHyperlinks } from '../../features/sheet-workbench/sheet-cell-rich-text-hyperlinks.ts'
import { sheetHyperlinkLocales, type SheetHyperlinkLabels } from '../../i18n/sheets/locales/hyperlink.ts'
import { sheetPictureLinkAt, readSheetHyperlinkTooltip, type SheetHyperlinkHit, type SheetHyperlinkRequest, type SheetHyperlinkAccess } from '../../features/sheet-workbench/sheet-hyperlink.ts'
import SheetHyperlinkPopup from './SheetHyperlinkPopup.vue'
import type { SheetWatermarkModel, SheetWatermarkUser } from '../../domain/sheet-watermark.ts'
import { useSheetWatermarkCanvas } from './use-sheet-watermark-canvas.ts'
import { captureSheetScreenshot } from '../../features/sheet-print/sheet-print-screenshot.ts'
import { normalizeSheetPrintRange } from '../../features/sheet-print/sheet-print-model.ts'
import { prepareSheetPrintShape } from '../../features/sheet-print/sheet-print-shapes.ts'
import { useSheetShapeCanvas } from './use-sheet-shape-canvas.ts'
import { useSheetFreehandCanvas } from './use-sheet-freehand-canvas.ts'
import { isFreehandGeometry, type FreehandStyle, type FreehandTool } from '../../features/drawing-groups/freehand-stroke.ts'
import { readOfficeOleOccurrence, type OfficeOleFile } from '../../domain/office-ole-attachment'
import { officeOleCanvasCommands } from '../../features/attachments/office-ole-canvas'
import { useSheetShapeHandles } from './use-sheet-shape-handles.ts'
import { useSheetDrawingToolbarObstacles } from './use-sheet-drawing-toolbar-obstacles.ts'
import { useSheetSmartArtCanvas } from './use-sheet-smart-art-canvas.ts'
import SheetShapeColor from './SheetShapeColor.vue'
import { effectiveSheetDrawingProperties } from '../../features/sheet-drawings/sheet-drawing-properties.ts'
import type { ShapeRenderInput } from '../../domain/sheet-shapes.ts'
import { shapeEditWorldBounds } from '../../features/sheet-shapes/shape-edit-handles.ts'
import { sheetShapeDependentIds, sheetShapeReferencedIds } from '../../features/sheet-shapes/sheet-shape-dependencies.ts'
import { SHEET_SHAPE_COMMANDS } from '../../api/sheet-shape-commands.ts'
import { sheetShapeKeepRatio, sheetShapeRatioPatch } from '../../features/sheet-drawings/sheet-drawing-panel.ts'
import type { SheetPrintPage } from '../../features/sheet-print/sheet-print-layout.ts'
import { sheetPrintGridCommands } from '../../features/sheet-print/sheet-print-grid.ts'
import type { SheetNumberFormatPreview } from '../../rendering/spreadsheet/scene'
import { createCellEditorLayout, hitCellEditorFillHandle } from '../../rendering/spreadsheet/editor-layout'
import { createSheetRichTextEditorScene, hitSheetRichTextEditor, hitSheetRichTextEditorPosition, moveSheetRichTextEditorCaret,
  sheetRichTextEditorCaret, sheetRichTextEditorWord, type SheetRichTextEditorCaretAffinity } from '../../rendering/spreadsheet/rich-text-editor.ts'
import { clampSheetRichTextEditorScroll, stepSheetRichTextEditorDragScroll } from '../../rendering/spreadsheet/rich-text-editor-scroll.ts'
import type { ExcelCellView, ExcelSheetView } from '../../services/excelViewAdapter.ts'
import { sheetViewCellAt } from '../../services/excelViewAdapter.ts'
import { createSheetCellPresentationReader } from './sheet-cell-presentation.ts'
import { fillPreviewRange, hitSelectionFillHandle, resolveActiveSelectionIndex, SHEET_SELECTION_STROKE_WIDTH, sheetCopyOutlineCommands } from '../../rendering/spreadsheet/selection'
import { nextSheetCopyDashOffset, SHEET_CARET_BLINK_ON, SHEET_CARET_BLINK_OFF } from '../../rendering/spreadsheet/selection-animation.ts'
import { detectSheetFillDownEndRow, type SheetFillApplyType } from '../../features/sheet-workbench/sheet-fill.ts'
import { resolveSheetFillTarget, sheetFillPointerTarget } from '../../features/sheet-workbench/sheet-fill-target.ts'
import type { SheetFillOptionsView } from '../../features/sheet-workbench/sheet-fill-store.ts'
import { canResumeSheetFillGesture, sheetFillGestureSelectionMatches, sheetFillGestureStillCurrent, snapshotSheetFillGesture,
  type SheetFillCommitContext, type SheetFillGestureContext } from '../../features/sheet-workbench/sheet-fill-gesture.ts'
import type { SheetFormatPainterCanvasState } from '../../features/sheet-workbench/sheet-format-painter.ts'
import { canEditProtectedRanges, canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import { sheetAxisHeaderAffectedRange, sheetAxisHeaderDestination, sheetAxisHeaderMoveSource,
  type SheetAxisHeaderMoveSource } from '../../features/sheet-workbench/sheet-axis-header-gesture.ts'
import { sheetHeaderAxisIndexAt, sheetHeaderDragCommands } from '../../rendering/spreadsheet/header-drag.ts'
import { hitSheetFreezeGuide, sheetAxisResizeCommands, sheetAxisResizePreview, sheetFreezeDragTarget, sheetFreezeGuideCommands,
  type SheetAxisResizeGesture, type SheetFreezeDragTarget, type SheetInteractionAxis } from '../../rendering/spreadsheet/axis-interaction.ts'
import { SHEET_AXIS_DIMENSION_COMMANDS } from '../../features/sheet-workbench/sheet-axis-dimensions.ts'
import { SET_SHEET_FREEZE_COMMAND } from '../../api/sheet-freeze-commands.ts'
import { toSheetFreeze } from '../../domain/sheet-freeze.ts'
import { convertTextToNumber } from '../../features/sheet-workbench/text-to-number.ts'
import { sheetCellTextAlignment } from '../../features/sheet-workbench/sheet-cell-alignment.ts'
import { replaceSheetCellInputSelection, sheetCellInputActionForKey, sheetCellNeedsMultilineEditor } from '../../features/sheet-workbench/sheet-cell-edit-input.ts'
import { createSheetCellNativeInputBridge, type SheetCellInputBridgeContext } from '../../features/sheet-workbench/sheet-cell-native-input.ts'
import type { SheetCellNativeInputEvent } from '../../features/sheet-workbench/sheet-cell-input-trace.ts'
import { sheetCellWrapStrategy } from '../../features/sheet-workbench/sheet-cell-layout.ts'
import { layoutSheetCellText, sheetCellTextFont } from '../../features/sheet-workbench/sheet-cell-text-layout.ts'
import { layoutSheetCellRichText } from '../../features/sheet-workbench/sheet-cell-rich-text-layout.ts'
import { measureSpreadsheetText } from '../../rendering/spreadsheet/text-metrics.ts'
import { SHEET_IMAGE_POPUP_ACTIONS } from '../../features/sheet-images/sheet-image-popup.ts'
import { ArrowDownAZ, ArrowUpAZ, Image as ImagePopupIcon, ChevronDown, ChevronsLeftRight, ChevronsUpDown, ClipboardPaste, Filter, ListFilter, Minus, Plus } from 'lucide-vue-next'
import { sheetHiddenHeaderControls, type SheetHiddenHeaderControl } from '../../rendering/spreadsheet/header-hidden.ts'
import { OPEN_SHEET_TABLE_SETTINGS_OPERATION } from '../../features/sheet-tables/sheet-table-config.ts'
import SheetTableCanvasControls from './SheetTableCanvasControls.vue'
import { useSheetSelectAll } from './use-sheet-select-all.ts'
import { registerSheetTableFilterAnchor } from './use-sheet-table-filter-anchor.ts'
import { sheetTableHeaderAnchor } from '../../features/sheet-tables/sheet-table-filter-placement.ts'
import { sheetTableHeaderFilterVisible } from '../../features/sheet-tables/sheet-table-filter.ts'
import { sheetFilterHeaderControls, sheetTableFilterHeaderControls, type SheetFilterHeaderControl } from '../../features/sheet-sort-filter/sheet-filter-header.ts'
import { sheetFilterPermissionRanges } from '../../features/sheet-sort-filter/sheet-filter-column.ts'
import { sheetPivotTableCanvasControls, SHEET_PIVOT_TABLE_BUTTON_SIZE, SHEET_PIVOT_TABLE_FILTER_DELAY_MS, type SheetPivotTableCanvasControl,
  type SheetPivotTableCanvasCommandInput } from '../../features/pivot/services/sheet-pivot-table-canvas-controls.ts'
import { SHEET_PIVOT_TABLE_UI_COMMANDS } from '../../api/sheet-pivot-table-ui-commands.ts'
import { PIVOT_TABLE_COMMANDS } from '../../features/pivot/services/pivot-report-api-types.ts'
import { hitTestSlicerObjects, slicerObjectContentPoint, slicerObjectDrawCommands, slicerObjectLayouts, slicerObjectLocalPoint,
  timelineSerialAtOffset, type SlicerCanvasControl, type SlicerCanvasHit, type SlicerObjectLayout } from '../../features/slicer/slicer-renderer'
import { captureSlicerCanvasGesture, canResumeSlicerCanvasGesture, slicerCanvasGestureDelta, slicerCanvasGestureGeometry,
  slicerCanvasScrollOffset, timelineCanvasSelectionRange, timelineCanvasHandleRange, type SlicerCanvasGesture } from '../../features/slicer/slicer-canvas-gesture.ts'
import { slicerControlPaneLayouts, slicerControlTabIndex, type SlicerControlPaneLayout } from '../../features/slicer/slicer-control-overlay.ts'
import SlicerControlOverlay from './SlicerControlOverlay.vue'
import { resolveSlicerRenderProfile, type SlicerRenderProfile } from '../../features/slicer/slicer-style-rendering.ts'
import SheetContextMenu from './SheetContextMenu.vue'
import SheetFillOptions from './SheetFillOptions.vue'
import { sheetContextMenuFeatureSearchContext, sheetContextMenuSelectionHit, sheetContextStructureTarget, type SheetCellNoteMenuLocks, type SheetContextMenuContext } from './sheet-context-menu.ts'
import type { RibbonGroup } from '../../platform/ribbon/ribbon-schema.ts'
import type { SheetOutlineCommandInput } from '../../features/sheet-outline/sheet-outline-command.ts'
import { sparklineContextCapability } from '../../features/sparkline/sparkline-context-menu.ts'
import type { SparklineSamplesService } from '../../features/sparkline/sparkline-samples-service.ts'
import type { SparklineWorkbookContext } from '../../features/sparkline/sparkline-compute-types.ts'
import type { SparklineRenderContext } from '../../features/sparkline/sparkline-render.ts'
import { useSheetSparklineSamples } from './use-sheet-sparkline-samples.ts'
import { useSheetConditionalStatistics } from './use-sheet-conditional-statistics.ts'
import { useSheetConditionalExpressions } from './use-sheet-conditional-expressions.ts'
import { sheetAxisVisibilityTargetHasHidden } from '../../features/sheet-workbench/sheet-axis-visibility.ts'
import { OfficeDirectionKey, OfficeTranslatorKey, useOfficeRegion } from '../../i18n/office-i18n'
import { SHEET_CLIPBOARD_COMMANDS } from '../../features/sheet-workbench/sheet-clipboard.ts'
import { sheetClipboardCommandCapability, type SheetClipboardCapabilities } from '../../features/sheet-workbench/sheet-clipboard-capabilities.ts'
import { SHEET_CLIPBOARD_PASTE_OPTIONS, sheetClipboardGridRange, sheetClipboardOverlayPosition, type SheetClipboardPasteOptionsView } from './sheet-clipboard-overlay.ts'
import { useSheetImageCanvas } from './use-sheet-image-canvas.ts'
import { SHEET_IMAGE_COMMANDS, type SheetImageCommandInput } from '../../features/sheet-images/sheet-image-commands.ts'
import { sheetImagePlacement } from '../../features/sheet-images/sheet-image-placement.ts'
import { SHEET_IMAGE_CROP_PRESETS } from '../../features/sheet-images/sheet-image-crop.ts'
import { SHEET_IMAGE_ALIGN_OPERATIONS, SHEET_IMAGE_ALIGN_PRESETS } from '../../features/sheet-images/sheet-image-selection.ts'
import type { SheetDrawingAffineGeometry, SheetDrawingLeafRef, SheetDrawingRef } from '../../domain/sheet-drawings.ts'
import { drawingPaintOrder, DRAWING_ALIGN_MENU, DRAWING_ARRANGE_MENU, DRAWING_GROUP_MENU, SHEET_DRAWING_GROUP_COMMAND_IDS, type SheetDrawingScene } from '../../features/drawing-groups/index.ts'
import { pickSheetDrawing, sheetDrawingGeometryRange, sheetDrawingPaneLayouts, type SheetDrawingPaneLayout } from '../../features/sheet-drawings/sheet-drawing-viewport.ts'
import { sheetDrawingKeyboardAllowed } from '../../features/sheet-drawings/sheet-drawing-keyboard.ts'
import { captureSheetDrawingUiSession, type SheetDrawingUiSession } from '../../features/sheet-drawings/sheet-drawing-ui-session.ts'
import SheetDrawingCommonPanel from './SheetDrawingCommonPanel.vue'
import { useSheetDrawingCanvas } from './use-sheet-drawing-canvas.ts'
import type { SheetDrawingCommandInput } from '../../api/sheet-drawing-commands.ts'
import SheetValidationCellControl from './SheetValidationCellControl.vue'
import type { SheetValidationCellEntry, SheetValidationCellPopup } from './use-sheet-validation-cell.ts'
import type { SheetValidationDropdownUiOptions } from '../../features/sheet-validation/validation-dropdown-ui.ts'
import { sheetNotePreviewRect, sheetNoteResizeAnchor, sheetNoteSelectionKey, sheetNoteSize } from '../../rendering/spreadsheet/note-layout.ts'
import { useSheetNotePreview } from './use-sheet-note-preview.ts'
import { sheetValidationCellControlRect, sheetValidationCellVisibleRect } from '../../rendering/spreadsheet/validation-cell-layout.ts'
import SheetCheckboxValidationOverlay from './SheetCheckboxValidationOverlay.vue'
import type { SheetCheckboxCellEntry } from './use-sheet-validation-checkbox.ts'
import { sheetCheckboxCellPositions } from '../../rendering/spreadsheet/validation-checkbox-layout.ts'
import SheetValidationFeedbackPopup from './SheetValidationFeedbackPopup.vue'
import type { SheetValidationFeedbackReader } from '../../features/sheet-validation/validation-cell-feedback.ts'
import type { SheetValidationTagOptionsReader } from '../../features/sheet-validation/validation-cell-options.ts'
import { sheetCanvasReadOnlyEventAllowed } from './sheet-canvas-read-only.ts'
import { effectiveFormulaHyperlink, effectiveFormulaImage, formulaImageCellId, readFormulaPresentation } from '../../features/formula/formula-presentation.ts'
import { activeArrayFormulaRange, formulaSpillEditorKey } from '../../features/sheet-workbench/sheet-formula-spill-protection.ts'

const MAX_SHEET_ROWS = 1_048_576
const MAX_SHEET_COLUMNS = 16_384

interface SparklineCanvasProps {
  formulaWorkerFactory?: () => import('../../compute/client.ts').ComputeWorkerPort
  computeClientFactory?: (options?: import('../../compute/client.ts').ComputeClientOptions) => import('../../compute/client.ts').OfficeComputeClient
  textWorkerFactories?: import('../../features/document/layout/document-text-preparation').DocumentTextWorkerFactories
  sparklineWorkbookContext?: SparklineWorkbookContext
  sparklineSamplesService?: SparklineSamplesService
  sparklineAssertCurrent?: () => void
  sparklineCanReadSource?: (sheet: ExcelSheetView, range: CellRange, unitId?: string) => boolean
  sparklinePermissionGeneration?: number
}

type FreehandCanvasProps = { freehandTool?: FreehandTool; freehandStyles?: Record<FreehandStyle['tool'], FreehandStyle> }
type OleCanvasProps = { oleEditorLabel?: (shapeId: string) => string | undefined; canEditOleWorkbook?: (shapeId: string) => boolean }
type ChartCanvasView = { scrollLeft: number; scrollTop: number; headerWidth?: number; headerHeight?: number }
interface ChartCanvasProps {
  chartResizeControlAt?: (chartId: string, point: { x: number; y: number }, view: ChartCanvasView, pointerType?: string) => string | undefined
  chartGestureActive?: () => boolean
  chartScreenshotCommands?: (chartIds: readonly string[]) => readonly DrawCommand[]
}
interface PivotCanvasProps {
  pivotTableSelectorAvailable?: boolean
  pivotUnitId?: string
  pivotTables?: readonly PivotTableModel[]
  pivotControlsBlocked?: boolean
  pivotControlCanUse?: (pivotTableId: string, row: number, col: number) => boolean
  pivotControlDisabled?: (pivotTableId: string, kind: SheetPivotTableCanvasControl['kind']) => boolean
}
const props = defineProps<SparklineCanvasProps & FreehandCanvasProps & OleCanvasProps & ChartCanvasProps & PivotCanvasProps & { primaryChart?: ChartModel; oleFiles?: Readonly<Record<string, OfficeOleFile>>; remotePresence?: readonly OfficePresenceMember[]; readOnly?: boolean; shapeToolbarVisible?: boolean; printPages?: readonly SheetPrintPage[]; watermark?: SheetWatermarkModel | null; watermarkUser?: SheetWatermarkUser; filterTables?: readonly SheetTableModel[]; filterHeaderBlocked?: boolean; sort?: SheetContextMenuContext['sort']; cellNoteLocks?: SheetCellNoteMenuLocks;
  defaultNoteSize?: { readonly width: number; readonly height: number }; cellNoteEditorKey?: string; openNotePreview?: (key: string) => void;
  threadPanelMark?: { row: number; column: number };
  pictureHyperlinkCommands?: boolean | 'edit'
  hyperlinkEditor?: SheetLinkAnchor; hyperlinkLabels?: SheetHyperlinkLabels; hyperlinkAccess?: (key: string, target?: string) => SheetHyperlinkAccess | undefined;
  activeRangeIndex?: number; workbookOwner?: object; workbookId?: string; workbookHistoryGeneration?: number; sheet: SpreadsheetRenderSheet; sparklineSheets?: readonly ExcelSheetView[]; sparklineMetadata?: Record<string, unknown>; drawingScene?: SheetDrawingScene; selectedDrawingRefs?: readonly SheetDrawingRef[]; selectedImageId?: string; selectedImageIds?: readonly string[]; imageInteractionBlocked?: boolean; selectedKey: string; selectedRange: string[]; selectedRanges?: GridRange[]; editingKey: string | null; editValue: string; editSessionId?: string; arrowEditCommits?: boolean; richTextEditorCell?: ExcelCellView; editSelection?: { start: number; end: number; host?: 'cell' | 'formula' }; inputContext?: () => SheetCellInputBridgeContext; keepEditFocus?: (target: Element | null) => boolean; prepareFill?: () => SheetFillCommitContext | undefined; zoom: number; currentUserId?: string; workbookRevision?: number; canFormat?: boolean; searchMatchAt?: (key: string) => boolean; numberFormatPreview?: SheetNumberFormatPreview; conditionalFormatPreview?: readonly CellRange[]; protectionPreview?: readonly CellRange[]; validationOptions?: readonly string[]; validationCellEntry?: SheetValidationCellEntry; validationCellPopup?: SheetValidationCellPopup; validationDropdownUi?: SheetValidationDropdownUiOptions; validationCurrentYear?: number; validationCheckboxAt?: (row: number, column: number) => SheetCheckboxCellEntry | undefined; validationCheckboxError?: string; validationFeedback?: SheetValidationFeedbackReader; validationTagOptions?: SheetValidationTagOptionsReader; validationInputOwner?: string; overlayCommands?: readonly DrawCommand[]; slicers?: readonly SlicerCanvasControl[]; selectedSlicerId?: string; crosshairHighlight?: { enabled: boolean; color: string }; formulaReferencePick?: SheetFormulaReferenceCanvasState; formatPainter?: SheetFormatPainterCanvasState | null; copyRange?: CellRange; pasteOptions?: SheetClipboardPasteOptionsView; fillOptions?: SheetFillOptionsView; clipboardCapabilities?: SheetClipboardCapabilities; pasteOptionsCapabilities?: SheetClipboardCapabilities }>()
const forwardEvent = defineEmits<{
  (event: 'editor-cursor-change'): void
  (event: 'viewport-headers', headers: { width: number; height: number }): void
  (event: 'chart-page-fit', fit: { zoomRatio: number; accepted(): void }): void
  (event: 'formula-reference', owner: string, range: GridRange, append?: boolean): void
  (event: 'freehand-finish', result: NonNullable<ReturnType<ReturnType<typeof useSheetFreehandCanvas>['finish']>>): void
  (event: 'freehand-exit'): void
  (event: 'select-cell', key: string, pointer: PointerEvent): void
  (event: 'extend-selection', key: string): void
  (event: 'selection-end', value: { canceled: boolean; ranges: GridRange[]; key: string }): void
  (event: 'selection-cancel'): void
  (event: 'fill-selection', source: GridRange, target: { row: number; column: number }, applyType?: SheetFillApplyType): void
  (event: 'refill-selection', value: { sessionId: string; applyType: SheetFillApplyType }): void
  (event: 'select-header', hit: GridHit, pointer: PointerEvent): void
  (event: 'extend-header-selection', axis: SheetAxis, index: number): void
  (event: 'edit-cell', key: string): void
  (event: 'update:editValue', value: string): void
  (event: 'input-event', value: SheetCellNativeInputEvent): void
  (event: 'finish-edit'): void
  (event: 'composition-change', composing: boolean): void
  (event: 'editor-keydown', eventValue: KeyboardEvent): void
  (event: 'copy', eventValue: ClipboardEvent): void
  (event: 'cut', eventValue: ClipboardEvent): void
  (event: 'paste', eventValue: ClipboardEvent): void
  (event: 'context-command', commandId: string, params?: unknown): void
  (event: 'open-hyperlink', key: string, offset?: number, hit?: SheetHyperlinkHit, request?: SheetHyperlinkRequest): void
  (event: 'edit-hyperlink', key: string, offset: number | undefined, hit: SheetHyperlinkHit, request: SheetHyperlinkRequest): void
  (event: 'remove-hyperlink', hit: SheetHyperlinkHit, request: SheetHyperlinkRequest): void
  (event: 'copy-hyperlink', hit: SheetHyperlinkHit, request: SheetHyperlinkRequest): void
  (event: 'backend-change', backend: RenderBackend, reason?: string): void
  (event: 'select-slicer', slicerId: string): void
  (event: 'slicer-item', payload: { slicerId: string; value: string; index: number; anchorIndex?: number; ctrlKey: boolean; metaKey: boolean; shiftKey: boolean; multiSelect: boolean; expectedRevision?: number }): void
  (event: 'slicer-clear', slicerId: string, expectedRevision?: number): void
  (event: 'slicer-range', payload: { slicerId: string; range: ITimelineRange; expectedRevision?: number }): void
  (event: 'slicer-window', payload: { slicerId: string; start: number; count: number; expectedRevision?: number }): void
  (event: 'slicer-retry', slicerId: string): void
  (event: 'slicer-scroll-to', payload: { slicerId: string; position: number; expectedRevision?: number }): void
  (event: 'slicer-level', payload: { slicerId: string; level: TimelineLevel; expectedRevision?: number }): void
  (event: 'slicer-settings', slicerId: string): void
  (event: 'slicer-connections', slicerId: string): void
  (event: 'slicer-move', payload: { slicerId: string; left: number; top: number }): void
  (event: 'slicer-resize', payload: { slicerId: string; width: number; height: number }): void
  (event: 'slicer-geometry', payload: { slicerId: string; geometry: SheetDrawingAffineGeometry; expectedRevision?: number }): void
  (event: 'select-image', imageId?: string, additive?: boolean, preserve?: boolean): void
  (event: 'edit-image', imageId: string, row?: number, column?: number, input?: SheetImageCommandInput): void
  (event: 'save-image', imageId: string, input?: SheetImageCommandInput): void
  (event: 'image-command', commandId: string, input: SheetImageCommandInput): void
  (event: 'select-drawing', ref?: SheetDrawingRef, additive?: boolean, preserve?: boolean): void
  (event: 'open-embedding', shapeId: string): void
  (event: 'open-ole-workbook', shapeId: string): void
  (event: 'open-ole-attachment', shapeId: string): void
  (event: 'drawing-command', commandId: string, input: SheetDrawingCommandInput): void
  (event: 'zoom', percent: number): void
  (event: 'viewport-origin', origin: { x: number; y: number }): void
  (event: 'chart-hover-leave', chartId: string): void
  (event: 'chart-event', eventValue: MouseEvent | KeyboardEvent, chartId: string, view: { scrollLeft: number; scrollTop: number; headerWidth?: number; headerHeight?: number }, cursor?: (value: string) => void): void
  (event: 'clear-checkbox-error'): void
  (event: 'open-filter-column', column: number): void
  (event: 'open-table-filter-column', tableId: string, column: number, row: number): void
  (event: 'pivot-command', commandId: string, input: SheetPivotTableCanvasCommandInput): void
}>()
// Keep every input path behind the same boundary, including callbacks from overlays and late async gestures.
const emit = ((event: string, ...values: unknown[]) => {
  if (props.readOnly && !sheetCanvasReadOnlyEventAllowed(event, values[0])
    && !(event === 'formula-reference' && props.formulaReferencePick && props.formulaReferencePick.owner === values[0])) return
  ;(forwardEvent as (event: string, ...values: unknown[]) => void)(event, ...values)
}) as typeof forwardEvent
const root = ref<HTMLElement | null>(null), canvasHost = ref<HTMLElement | null>(null), scroller = ref<HTMLElement | null>(null), input = ref<{ focus: () => void } | null>(null)
const smartArtToolbarHost = ref<HTMLElement | null>(null), drawingToolbarHost = ref<HTMLElement | null>(null), imageToolbarHost = ref<HTMLElement | null>(null)
const drawingToolbarObstacles = useSheetDrawingToolbarObstacles({
  root: () => root.value, hosts: () => [smartArtToolbarHost.value, drawingToolbarHost.value, imageToolbarHost.value], enabled: () => !props.readOnly,
  owner: () => JSON.stringify([props.workbookId, props.sheet.id, props.workbookHistoryGeneration, props.currentUserId,
    props.selectedDrawingRefs, props.selectedImageId, props.selectedImageIds]),
})
// The synchronous callback also owns "no session" while Vue is still flushing the previous props.
const inputSessionId = () => props.readOnly ? undefined : props.inputContext ? props.inputContext().sessionId : props.editSessionId
const nativeInput = createSheetCellNativeInputBridge({ host: 'cell', sessionId: inputSessionId,
  value: () => props.inputContext?.().value ?? props.editValue, contains: element => Boolean(root.value?.contains(element)
    && !officeEmbedHasInnerBoundary(root.value, element) && element.closest('.canvas-cell-input')),
  emit: event => emit('input-event', event) })
const viewport = shallowRef<GridViewport>({ width: 1, height: 1, scrollLeft: 0, scrollTop: 0, zoom: props.zoom / 100 })
const chartPage = computed<ReturnType<typeof chartSheetPageLayout> | undefined>(previous => {
  const chart = props.primaryChart
  if (!chart || !props.sheet.chartSheet || chart.id !== props.sheet.chartSheet.primaryChartId || chart.sheetId !== props.sheet.id) return undefined
  const next = chartSheetPageLayout(chart, viewport.value.width, viewport.value.height, props.zoom / 100)
  return previous && next.originX === previous.originX && next.originY === previous.originY
    && next.paddingX === previous.paddingX && next.paddingY === previous.paddingY && next.width === previous.width && next.height === previous.height
    ? previous : next
})
const canvasTableControls = ref<InstanceType<typeof SheetTableCanvasControls>>()
const canvasTables = computed(() => {
  const user = props.currentUserId ?? ''
  if (props.readOnly || chartPage.value || !canViewWorksheetProtection(props.sheet, user) || !canEditWorksheetProtection(props.sheet, user)) return []
  return (props.filterTables ?? []).filter(table => table.sheetId === props.sheet.id && canViewProtectedRanges(props.sheet, [table.range], user)
    && canEditProtectedRanges(props.sheet, [table.range], user))
})
const geometry = computed(() => new SpreadsheetGeometry(props.sheet, chartPage.value, canvasTables.value.length
  ? canvasTables.value.reduce((first, table) => Math.min(first, table.range.startRow), Infinity) : undefined))
const sparklineWorkbookContext = computed<SparklineWorkbookContext>(() => props.sparklineWorkbookContext ?? {
  sheets: props.sparklineSheets ?? [props.sheet], metadata: props.sparklineMetadata,
  tables: props.filterTables ?? props.sheet.tables,
})
const canReadSparklineSource = (sheet: ExcelSheetView, range: CellRange, unitId?: string) => props.sparklineCanReadSource
  ? props.sparklineCanReadSource(sheet, range, unitId)
  : canViewWorksheetProtection(sheet, props.currentUserId ?? 'local-user')
    && canViewProtectedRanges(sheet, [range], props.currentUserId ?? 'local-user')
const sparklineSamples = useSheetSparklineSamples({
  workbook: () => sparklineWorkbookContext.value, sheet: () => props.sheet, service: () => props.sparklineSamplesService,
  documentId: () => props.workbookId ?? 'standalone-workbook', modelRevision: () => props.workbookRevision ?? 0,
  historyGeneration: () => props.workbookHistoryGeneration, permissionGeneration: () => props.sparklinePermissionGeneration,
  userId: () => props.currentUserId ?? 'local-user', assertCurrent: () => props.sparklineAssertCurrent?.(), canReadSource: canReadSparklineSource,
})
const sparklineRenderContext = computed<SparklineRenderContext>(() => ({ ...sparklineWorkbookContext.value,
  preparedSamples: sparklineSamples.prepared.value?.samples, preparedGroups: sparklineSamples.prepared.value?.groups,
  suppressUnprepared: true, suppressUnpreparedHeavy: true, canReadSource: canReadSparklineSource,
}))
const watermarkCanvas = useSheetWatermarkCanvas({
  workers: () => props.textWorkerFactories,
  model: () => props.watermark === undefined ? props.sheet.watermark : props.watermark,
  user: () => ({ name: props.currentUserId ?? 'local-user', uid: props.currentUserId ?? 'local-user', ...props.watermarkUser }),
  size: () => viewport.value,
})
const fillPreview = ref<GridRange>()
const fillHandleHovered = ref(false)
const filterHeaderPermissionRanges = computed(() => sheetFilterPermissionRanges({ mergedRanges: geometry.value.merges.map(range => ({
  startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn,
})) }, props.sheet.autoFilter?.range))
const worksheetFilterHeaderControls = computed(() => sheetFilterHeaderControls(geometry.value, viewport.value, props.sheet.autoFilter,
  () => !props.readOnly && !props.filterHeaderBlocked && !composing.value && canEditWorksheetProtection(props.sheet, props.currentUserId ?? '')
    && !!props.sheet.autoFilter && canEditProtectedRanges(props.sheet, filterHeaderPermissionRanges.value, props.currentUserId ?? '')))
const tableFilterHeaderControls = computed(() => sheetTableFilterHeaderControls(geometry.value, viewport.value, props.filterTables ?? [], table =>
  !props.readOnly && !props.filterHeaderBlocked && !composing.value && canEditWorksheetProtection(props.sheet, props.currentUserId ?? '')
  && canViewWorksheetProtection(props.sheet, props.currentUserId ?? '')
  && canViewProtectedRanges(props.sheet, [table.range], props.currentUserId ?? '')
  && canEditProtectedRanges(props.sheet, [table.range], props.currentUserId ?? '')))
const filterHeaderControls = computed(() => [...worksheetFilterHeaderControls.value.filter(control => !tableFilterHeaderControls.value
  .some(tableControl => tableControl.row === control.row && tableControl.column === control.column)), ...tableFilterHeaderControls.value])
registerSheetTableFilterAnchor(target => {
  const element = root.value
  if (!element || target.unitId !== props.workbookId || target.sheetId !== props.sheet.id) return
  const table = props.filterTables?.find(item => item.id === target.tableId && item.sheetId === target.sheetId)
  if (!table || table.range.startRow !== target.row || !sheetTableHeaderFilterVisible(table, target.column)) return
  return sheetTableHeaderAnchor(geometry.value, viewport.value, target.row, target.column, element.getBoundingClientRect())
}, () => root.value ?? undefined)
const pivotDirection = inject(OfficeDirectionKey, ref<'ltr' | 'rtl'>('ltr'))
const pivotTableControls = computed(() => sheetPivotTableCanvasControls(geometry.value, viewport.value, props.pivotTables ?? [], {
  direction: pivotDirection.value,
  canUse: (report, kind, row, col) => ({ visible: !props.readOnly && Boolean(props.pivotControlCanUse?.(report.id, row, col)),
    disabled: Boolean(props.pivotControlsBlocked || props.pivotControlDisabled?.(report.id, kind)
      || composing.value || props.editingKey || props.editSessionId || props.formatPainter) }),
}))
const pivotControlInsets = computed(() => {
  const insets = new Map<string, { left: number; right: number; align?: 'left' | 'right' }>()
  for (const control of pivotTableControls.value) {
    const key = `${control.row}:${control.col}`, value = insets.get(key) ?? { left: 0, right: 0 }
    const right = control.kind === 'filter' ? pivotDirection.value !== 'rtl' : pivotDirection.value === 'rtl'
    value[right ? 'right' : 'left'] = SHEET_PIVOT_TABLE_BUTTON_SIZE
    if (control.kind === 'filter' && pivotDirection.value === 'rtl') value.align = 'right'
    insets.set(key, value)
  }
  return insets
})
let pendingPivotFilter: ReturnType<typeof setTimeout> | undefined
function clearPivotFilter(): void { if (pendingPivotFilter !== undefined) clearTimeout(pendingPivotFilter); pendingPivotFilter = undefined }
function usePivotControl(control: SheetPivotTableCanvasControl): void {
  clearPivotFilter()
  const candidate = pivotTableControls.value.find(item => item.key === control.key && !item.disabled), unitId = props.pivotUnitId ?? props.workbookId
  if (!candidate || !unitId || !active || disposed || props.readOnly) return
  const sheet = props.sheet, view = viewport.value, key = props.selectedKey, selection = JSON.stringify(props.selectedRanges ?? [])
  const input: SheetPivotTableCanvasCommandInput = { unitId, subUnitId: sheet.id, hostSheetId: sheet.id, pivotTableId: candidate.pivotTableId,
    tableFieldId: candidate.tableFieldId, row: candidate.row, col: candidate.col, expectedRevision: props.workbookRevision,
    expectedHistoryGeneration: props.workbookHistoryGeneration, expectedUserId: props.currentUserId ?? 'local-user',
    ...(candidate.kind === 'collapse' ? { collapse: !candidate.collapsed } : {}) }
  const dispatch = () => {
    pendingPivotFilter = undefined
    if (!active || disposed || props.readOnly || props.sheet !== sheet || (props.pivotUnitId ?? props.workbookId) !== input.unitId || viewport.value !== view
      || props.workbookRevision !== input.expectedRevision || props.workbookHistoryGeneration !== input.expectedHistoryGeneration
      || (props.currentUserId ?? 'local-user') !== input.expectedUserId || props.selectedKey !== key
      || JSON.stringify(props.selectedRanges ?? []) !== selection
      || !pivotTableControls.value.some(item => item.key === candidate.key && item.kind === candidate.kind
        && item.tableFieldId === candidate.tableFieldId && item.collapsed === candidate.collapsed && !item.disabled)) return
    emit('pivot-command', candidate.kind === 'filter' ? SHEET_PIVOT_TABLE_UI_COMMANDS.openFilter : PIVOT_TABLE_COMMANDS.setCellCollapse, input)
  }
  if (candidate.kind === 'filter') pendingPivotFilter = setTimeout(dispatch, SHEET_PIVOT_TABLE_FILTER_DELAY_MS)
  else dispatch()
}
function pivotControlPointer(control: SheetPivotTableCanvasControl, event: PointerEvent): void {
  if (event.button !== 0 || !event.isPrimary) return
  event.preventDefault(); usePivotControl(control)
}
function pivotControlClick(control: SheetPivotTableCanvasControl, event: MouseEvent): void {
  if (event.detail === 0) usePivotControl(control)
}
function pivotControlLabel(control: SheetPivotTableCanvasControl): string {
  return control.kind === 'collapse' ? `${control.collapsed ? '展开' : '折叠'}${control.label}`
    : `${control.label}筛选${control.filtered ? '，已应用条件' : ''}${control.sort === 'ascending' ? '，升序' : control.sort === 'descending' ? '，降序' : ''}`
}
watch(() => [props.workbookId, props.pivotUnitId, props.sheet.id, props.readOnly, props.workbookRevision, props.workbookHistoryGeneration,
  props.currentUserId, props.pivotControlsBlocked, props.editingKey, props.editSessionId, pivotDirection.value,
  JSON.stringify(props.selectedRanges ?? [])] as const, clearPivotFilter, { flush: 'sync' })
onUnmounted(clearPivotFilter)
let pendingTableHeader: ReturnType<typeof setTimeout> | undefined
function cancelTableHeaderOpen(): void {
  if (pendingTableHeader !== undefined) clearTimeout(pendingTableHeader)
  pendingTableHeader = undefined
}
function pressFilterHeader(control: SheetFilterHeaderControl, event: PointerEvent): void {
  cancelTableHeaderOpen()
  if (!control.tableId || control.disabled || event.button === 2 || props.readOnly) return
  pendingTableHeader = setTimeout(() => {
    pendingTableHeader = undefined
    openFilterHeader(control)
  }, 200)
}
function clickFilterHeader(control: SheetFilterHeaderControl, event: MouseEvent): void {
  if (control.tableId && event.detail !== 0) return
  cancelTableHeaderOpen()
  openFilterHeader(control)
}
watch([() => props.workbookOwner, () => props.workbookId, () => props.sheet.id, () => props.workbookRevision,
  () => props.workbookHistoryGeneration, () => props.currentUserId, () => props.filterHeaderBlocked, () => props.readOnly],
  cancelTableHeaderOpen, { flush: 'sync' })
onDeactivated(cancelTableHeaderOpen)
onUnmounted(cancelTableHeaderOpen)
function openFilterHeader(control: SheetFilterHeaderControl): void {
  if (props.readOnly || control.disabled || !filterHeaderControls.value.some(item => item.key === control.key && item.tableId === control.tableId
    && item.tableColumnId === control.tableColumnId && item.row === control.row && item.column === control.column && !item.disabled)) return
  if (control.tableId) emit('open-table-filter-column', control.tableId, control.column, control.row)
  else emit('open-filter-column', control.column)
}
const headerDrag = ref<(SheetAxisHeaderMoveSource & { hit: GridHit; pointerStart: number; moved: boolean; copy: boolean; destination?: number; allowed: boolean; revision?: number })>()
const hoveredOutlineId = ref<string>()
const resizeHover = shallowRef<{ axis: SheetInteractionAxis; index: number }>()
const freezeHover = ref<SheetInteractionAxis>()
const resizeCoordinate = ref<number>()
const resizeDrag = shallowRef<SheetAxisResizeGesture & { context: ReturnType<typeof captureAxisGesture> }>()
const freezeDrag = shallowRef<{ axis: SheetInteractionAxis; origin: number; target: SheetFreezeDragTarget; moved: boolean;
  context: ReturnType<typeof captureAxisGesture> }>()
function freezeGuideAt(position: { x: number; y: number }) {
  const guide = hitSheetFreezeGuide(geometry.value, viewport.value, position)
  if (!guide || hitSelectionFillHandle(geometry.value, currentFillRanges(), viewport.value, position.x, position.y)) return undefined
  return guide
}
function canUseAxisGesture(): boolean {
  const user = props.currentUserId ?? 'local-user'
  return active && !disposed && !props.readOnly && !props.editingKey && !props.editSessionId && !composing.value && !props.formatPainter
    && !geometry.value.page && canViewWorksheetProtection(props.sheet, user) && canEditWorksheetProtection(props.sheet, user)
}
function captureAxisGesture() {
  return { sheet: props.sheet, viewport: { ...viewport.value }, owner: { unitId: props.workbookId, subUnitId: props.sheet.id,
    expectedRevision: props.workbookRevision, expectedHistoryGeneration: props.workbookHistoryGeneration,
    expectedUserId: props.currentUserId ?? 'local-user', host: 'workbench' as const },
  ranges: (props.selectedRanges ?? []).map(range => ({ ...range })) }
}
function axisGestureCurrent(context: ReturnType<typeof captureAxisGesture>): boolean {
  const owner = context.owner, view = context.viewport, now = viewport.value
  return canUseAxisGesture() && context.sheet === props.sheet && owner.unitId === props.workbookId && owner.subUnitId === props.sheet.id
    && owner.expectedRevision === props.workbookRevision && owner.expectedHistoryGeneration === props.workbookHistoryGeneration
    && owner.expectedUserId === (props.currentUserId ?? 'local-user') && view.zoom === now.zoom && view.width === now.width
    && view.height === now.height && view.scrollLeft === now.scrollLeft && view.scrollTop === now.scrollTop
}
const region = useOfficeRegion()
const slicerScrollPreviews = ref(new Map<string, number>())
const slicerLayouts = computed(() => slicerObjectLayouts(geometry.value, (props.slicers ?? []).filter(control => control.model.visible !== false && (!props.drawingScene || effectiveSheetDrawingProperties(props.drawingScene, {kind:control.model.type,id:control.model.id}).visible !== false)), props.sheet.date1904 ?? false,
  region.value, drawingCanvas.previewGeometry.value, slicerScrollPreviews.value))
const slicerControlPanes = computed(() => slicerControlPaneLayouts(geometry.value, viewport.value, slicerLayouts.value,
  props.drawingScene, drawingCanvas.previewGeometry.value, drawingVisible))
const slicerTheme = computed(() => ({ background: token.value.colorBgContainer, text: token.value.colorText,
  secondaryFill: token.value.colorFillSecondary, mutedText: token.value.colorTextTertiary }))
const slicerStyleProfiles = computed(() => new Map<string, SlicerRenderProfile>(slicerLayouts.value.map(layout => [`${layout.model.type}:${layout.id}`,
  resolveSlicerRenderProfile(layout.styleOwner ?? {}, layout.model.type, layout.model.style, slicerTheme.value)])))
function slicerProfile(layout: SlicerObjectLayout): SlicerRenderProfile {
  return slicerStyleProfiles.value.get(`${layout.model.type}:${layout.id}`)
    ?? resolveSlicerRenderProfile(layout.styleOwner ?? {}, layout.model.type, layout.model.style, slicerTheme.value)
}
const timelineMenuId = ref('')
const slicerMenuPaneKey = ref('')
const slicerMenuOwner = useId()
let slicerMenuDocument: Document | undefined
const slicerContentId = ref('')
const focusedSlicerItems = ref(new Map<string, number>())
const focusedTimelinePeriods = ref(new Map<string, number>())
const fontRevision = ref(0)
const formulaReferencePreview = shallowRef<GridRange>()
const formulaReferenceRanges = computed(() => {
  const pick = props.formulaReferencePick
  if (!pick) return undefined
  const preview = formulaReferencePreview.value
  const guides = pick.guides.filter(guide => !preview || guide.source !== pick.replacing).map(guide => guide.range)
  return preview ? [...guides, preview] : guides
})
const copyDashOffset = ref(0), reducedMotion = ref(false), caretVisible = ref(true)
let caretBlinkTimer: ReturnType<typeof setTimeout> | undefined
let reducedMotionQuery: MediaQueryList | undefined
function onMotionPreference(): void { reducedMotion.value = reducedMotionQuery?.matches ?? false; restartCaretBlink(); queueRender() }
function stopCaretBlink(): void { if (caretBlinkTimer !== undefined) clearTimeout(caretBlinkTimer); caretBlinkTimer = undefined }
function restartCaretBlink(): void {
  stopCaretBlink(); caretVisible.value = true
  if (!active || disposed || document.hidden || !useRichTextEditor.value || !editorFocused.value || composing.value
    || props.editSelection && props.editSelection.start !== props.editSelection.end || reducedMotion.value) return
  const tick = () => {
    caretBlinkTimer = undefined
    if (!active || disposed || document.hidden || !useRichTextEditor.value || !editorFocused.value || composing.value) return
    caretVisible.value = !caretVisible.value; queueRender()
    caretBlinkTimer = setTimeout(tick, caretVisible.value ? SHEET_CARET_BLINK_ON : SHEET_CARET_BLINK_OFF)
  }
  caretBlinkTimer = setTimeout(tick, SHEET_CARET_BLINK_ON)
}
function onCanvasVisibility(): void {
  restartCaretBlink()
  if (document.hidden) { dismissHyperlinkPopup(); resetDrawingHover(); if (frame) cancelAnimationFrame(frame); frame = 0 }
  else queueRender()
}
const cellPaintOptions = computed<Parameters<typeof createSpreadsheetCellPaint>[2]>(() => {
  const { imageSource, imageStatus, imageVisible, backgroundImageSource, backgroundImageVersion } = imageCanvas.sceneOptions.value
  return {
    interactionTheme: createSpreadsheetInteractionTheme({
      primary: token.value.colorPrimary, selectionFill: interactionTint(token.value.colorPrimary, 0.07),
      searchFill: interactionTint(token.value.colorWarning, 0.28),
      headerBackground: token.value.colorBgLayout, headerActiveBackground: interactionTint(token.value.colorPrimary, .07),
      headerText: token.value.colorText, headerBorder: token.value.colorBorder,
      headerCornerBackground: token.value.colorBgLayout, headerMarker: canvasThemeColors.value?.['gray.300'] ?? token.value.colorTextQuaternary,
      outline: canvasThemeColors.value?.['gray.300'] ?? token.value.colorBorder, frozen: canvasThemeColors.value?.['gray.300'] ?? token.value.colorTextQuaternary,
    }),
    region: region.value,
    cellControlInsets: (row, column) => pivotControlInsets.value.get(`${row}:${column}`),
    validationTagTheme: { fill: canvasThemeColors.value?.['gray.100'] ?? token.value.colorFillSecondary, text: SHEET_DEFAULT_TEXT_COLOR },
    validationTagOptions: (row, column) => validationTagOptionCells.value.get(cellAddress(row, column)),
    checkboxRenderable: (row, column) => checkboxControls.value.entries.has(cellAddress(row, column)),
    validationInvalid: (row, column) => !!validationFeedbackCells.value.get(cellAddress(row, column))?.issues.length,
    validationInvalidColor: token.value.colorError,
    cellNoteAt: (row, column) => !!props.sheet.cellNotes?.length && cellNotesByAddress.value.has(cellAddress(row, column)),
    cellThreadStateAt: (row, column) => {
      const threads = props.sheet.cellThreads?.length ? cellThreadsByAddress.value.get(cellAddress(row, column)) : undefined
      return threads?.length ? threads.some(thread => !thread.resolved) ? 'active' : 'resolved' : undefined
    },
    // Use the same whole-merge view permission for content, markers and popups.
    canViewCell: canViewCellNote,
    searchMatchAt: props.searchMatchAt, numberFormatPreview: props.numberFormatPreview, sparklineContext: sparklineRenderContext.value,
    imageSource, imageStatus, imageVisible, backgroundImageSource, backgroundImageVersion,
  }
})
const conditionalStatistics = useSheetConditionalStatistics({
  computeFactory: () => props.computeClientFactory,
  sheet: () => props.sheet, documentId: () => props.workbookId ?? props.sheet.id,
  modelRevision: () => props.workbookRevision ?? 0, historyGeneration: () => props.workbookHistoryGeneration,
  permissionGeneration: () => props.sparklinePermissionGeneration, userId: () => props.currentUserId ?? 'local-user',
  canViewCell: (row, column) => cellPaintOptions.value.canViewCell?.(row, column) !== false,
})
const conditionalExpressions = useSheetConditionalExpressions({
  workerFactory: () => props.formulaWorkerFactory?.() ?? new Worker(new URL('../../compute/formula-expression-source.worker.ts', import.meta.url), { type: 'module', name: 'office-formula-expressions' }),
  workbook: () => sparklineWorkbookContext.value, sheet: () => props.sheet, geometry: () => geometry.value, viewport: () => viewport.value,
  documentId: () => props.workbookId ?? props.sheet.id, modelRevision: () => props.workbookRevision ?? 0,
  historyGeneration: () => props.workbookHistoryGeneration, permissionGeneration: () => props.sparklinePermissionGeneration,
  userId: () => props.currentUserId ?? 'local-user', region: () => region.value, assertCurrent: () => props.sparklineAssertCurrent?.(),
  canViewCell: (row, column) => cellPaintOptions.value.canViewCell?.(row, column) !== false,
})
const cellPresentationAt = createSheetCellPresentationReader(() => props.sheet)
const preparedCellPaintOptions = computed(() => ({ ...cellPaintOptions.value, cellAt: cellPresentationAt, conditionalFormatScopes: conditionalStatistics.read.value,
  conditionalFormatFormulas: conditionalExpressions.read.value }))
const cellPaint = computed(() => {
  fontRevision.value
  if (!geometry.value.page) return createSpreadsheetCellPaint(geometry.value, viewport.value, preparedCellPaintOptions.value)
})
const arrayFormulaRange = computed(() => {
  if (geometry.value.page || props.selectedDrawingRefs?.length || props.selectedImageId || props.selectedSlicerId) return
  const user = props.currentUserId ?? 'local-user'
  if (!canViewWorksheetProtection(props.sheet, user)) return
  const range = activeArrayFormulaRange(props.sheet, props.selectedKey)
  if (range && canViewProtectedRanges(props.sheet, [range], user)) return sheetClipboardGridRange(range)
})
const sceneLayers = computed(() => {
  const result = createSpreadsheetSceneLayers(geometry.value, viewport.value, {
    ...preparedCellPaintOptions.value,
    chartPageTheme: { canvas: token.value.colorBgLayout, paper: token.value.colorBgContainer, border: token.value.colorBorder },
    activeCell: props.selectedKey, editing: !props.readOnly && Boolean(props.editingKey), selectedCells: props.selectedRange,
    selectedRanges: props.selectedRanges, activeRangeIndex: props.activeRangeIndex, fillPreviewRange: fillPreview.value,
    arrayFormulaRange: arrayFormulaRange.value,
    protectionPreviewRanges: !props.editingKey && props.protectionPreview?.length && canViewWorksheetProtection(props.sheet, props.currentUserId ?? 'local-user')
      && canViewProtectedRanges(props.sheet, props.protectionPreview, props.currentUserId ?? 'local-user')
      ? props.protectionPreview.map(sheetClipboardGridRange) : undefined,
    conditionalFormatPreviewRanges: !props.editingKey && canViewWorksheetProtection(props.sheet, props.currentUserId ?? 'local-user')
      && canViewProtectedRanges(props.sheet, props.conditionalFormatPreview ?? [], props.currentUserId ?? 'local-user')
      ? props.conditionalFormatPreview?.map(sheetClipboardGridRange) : undefined,
    conditionalFormatPreviewColor: token.value.colorPrimary, remotePresence: props.remotePresence,
    canViewPresenceRange: range => canViewWorksheetProtection(props.sheet, props.currentUserId ?? 'local-user')
      && canViewProtectedRanges(props.sheet, [range], props.currentUserId ?? 'local-user'),
    formatPainterColor: token.value.colorPrimary, suppressFillHandle: Boolean(props.readOnly || props.formatPainter || props.selectedImageId || props.selectedDrawingRefs?.length),
    hoveredOutlineId: hoveredOutlineId.value, crosshairHighlight: props.crosshairHighlight, formulaReferenceRanges: formulaReferenceRanges.value, formulaReferenceColor: token.value.colorInfo,
    ...watermarkCanvas.sceneOptions.value, suppressFreezeGuides: true,
  }, cellPaint.value)
  if (props.printPages?.length) {
    const grid = sheetPrintGridCommands(geometry.value, viewport.value, props.printPages, token.value.colorPrimary)
    const watermark = watermarkCanvas.sceneOptions.value.watermarkImageSource
    result.commands.splice(watermark ? result.commands.length - 1 : result.commands.length, 0, ...grid)
  }
  return result
})
const hiddenHeaderControls = computed(() => sheetHiddenHeaderControls(geometry.value, viewport.value).map(control => ({
  ...control, disabled: !!props.readOnly || !!props.editingKey || !canEditWorksheetProtection(props.sheet, props.currentUserId ?? 'local-user')
    || !canEditProtectedRanges(props.sheet, [control.range], props.currentUserId ?? 'local-user'),
})))
function showHiddenHeader(control: SheetHiddenHeaderControl): void {
  if (props.readOnly || props.editingKey || composing.value || !active || disposed
    || !canEditWorksheetProtection(props.sheet, props.currentUserId ?? 'local-user')
    || !canEditProtectedRanges(props.sheet, [control.range], props.currentUserId ?? 'local-user')) return
  emit('context-command', control.axis === SheetAxes.Row ? 'sheet.command.set-specific-rows-visible' : 'sheet.command.set-col-visible-on-cols', {
    unitId: props.workbookId, subUnitId: props.sheet.id, index: control.start, count: control.end - control.start + 1, expectedRevision: props.workbookRevision,
  })
  void nextTick(() => root.value?.focus({ preventScroll: true }))
}
// Drawing geometry and slicer contents do not depend on the copy-outline phase,
// hover guides or editor caret. Keep them out of those animation invalidations.
const objectScene = computed(() => {
  const selectionCommands: DrawCommand[] = []
  const selected = slicerLayouts.value.find(({ id }) => id === props.selectedSlicerId)
  if (selected && !drawingCanvas.sharedControls.value) selectionCommands.push({ kind: 'rect', ...selected.rect,
    matrix: selected.matrix, localClip: selected.rect, drawingRef: { kind: selected.model.type, id: selected.id },
    fill: 'transparent', stroke: token.value.colorPrimary, strokeWidth: 2 })
  const objectsByRef = new Map(props.drawingScene?.objects.map(object => [`${object.ref.kind}:${object.ref.id}`, object]))
  const overlays = (props.overlayCommands ?? []).flatMap(command => {
    if (!command.drawingRef) return [command]
    const object = objectsByRef.get(`${command.drawingRef.kind}:${command.drawingRef.id}`)
    if (object && !drawingVisible(object.ref, object.geometry)) return []
    const preview = drawingCanvas.previewGeometry.value.get(`${command.drawingRef.kind}:${command.drawingRef.id}`)
    return command.kind === 'image' && command.drawingRef.kind === 'chart' && preview ? [{ ...command, x: 0, y: 0,
      width: preview.width, height: preview.height, matrix: { ...preview.matrix, e: preview.matrix.e + GRID_HEADER_WIDTH, f: preview.matrix.f + GRID_HEADER_HEIGHT } }] : [command]
  })
  const result = composeSpreadsheetScene(sceneLayers.value, geometry.value, viewport.value, {
    drawingOrder: drawingOrder.value, imageCommands: imageCanvas.sceneOptions.value.imageCommands,
    overlayCommands: [...overlays, ...shapeCanvas.commands.value, ...slicerObjectDrawCommands(slicerLayouts.value.filter(layout =>
      drawingVisible({ kind: layout.model.type, id: layout.id }, layout.geometry)), { controlUI: 'antd', theme: slicerTheme.value,
      styleProfiles: slicerStyleProfiles.value, selectedSlicerId: props.selectedSlicerId, multiSelect: multiSelect.value,
      focusedItems: focusedSlicerItems.value, focusedPeriods: focusedTimelinePeriods.value }), ...selectionCommands],
  })
  result.retainedBackground = sceneLayers.value.cellBackground
  return result
})
const scene = computed(() => {
  const base = objectScene.value
  const result = { ...base, commands: [...base.commands] }
  if (props.threadPanelMark && !props.editingKey) {
    result.commands.push(...threadPanelMarkCommands(geometry.value, viewport.value, props.threadPanelMark))
  }
  if (props.freehandTool === undefined || props.freehandTool === 'select') {
    result.commands.push(...drawingCanvas.commands.value, ...shapeHandles.commands.value, ...smartArtCanvas.commands.value)
  }
  result.commands.push(...freehandCanvas.commands.value)
  result.commands.push(...sheetFreezeGuideCommands(geometry.value, viewport.value, {
    normal: canvasThemeColors.value?.['gray.300'] ?? token.value.colorTextQuaternary,
    hover: canvasThemeColors.value?.['gray.500'] ?? token.value.colorTextSecondary,
    active: canvasThemeColors.value?.['primary.600'] ?? token.value.colorPrimary,
  }, freezeHover.value, freezeDrag.value?.moved ? freezeDrag.value.target : undefined))
  result.commands.push(...sheetAxisResizeCommands(geometry.value, viewport.value, {
    guide: token.value.colorTextQuaternary, handle: token.value.colorTextSecondary,
  }, resizeHover.value, resizeDrag.value, resizeCoordinate.value))
  const drag = headerDrag.value
  result.commands.push(...sheetHeaderDragCommands(geometry.value, viewport.value, drag?.moved ? {
    axis: drag.axis, source: drag.interval, destination: drag.destination, allowed: drag.allowed,
  } : undefined, { source: 'rgba(0,0,0,0.10)', preview: 'rgba(0,0,0,0.10)',
    target: 'rgb(119,119,119)', invalid: token.value.colorError }))
  if (props.copyRange && !props.editingKey) result.commands.push(...sheetCopyOutlineCommands(
    geometry.value, sheetClipboardGridRange(props.copyRange), viewport.value, token.value.colorPrimary, copyDashOffset.value,
  ))
  if (props.formatPainter?.sourceSheetId === props.sheet.id) result.commands.push(...sheetCopyOutlineCommands(
    geometry.value, props.formatPainter.sourceRange, viewport.value, token.value.colorPrimary, copyDashOffset.value,
  ))
  const editor = richTextEditorScene.value
  result.commands.push(...(editor?.commands.filter(command => caretVisible.value || command !== editor.caret) ?? []))
  return result
})
const accessibilityOwner = useId()
const accessibleCell = computed(() => accessibleSheetCell(props.sheet, geometry.value, props.selectedKey, props.currentUserId ?? 'local-user'))
const accessibleCellId = computed(() => accessibleCell.value
  ? `${accessibilityOwner}-${encodeURIComponent(props.workbookId ?? '')}-${encodeURIComponent(props.sheet.id)}-${accessibleCell.value.key}` : undefined)
const accessibleRanges = computed(() => accessibleSheetRanges(props.selectedRanges, props.selectedRange))
const selectedCellText = computed(() => {
  const position = accessibleCell.value
  if (!position?.readable) return ''
  const preview = sheetNumberFormatPreviewPatternAt(props.numberFormatPreview, position.row, position.column)
  return displayCell(sheetViewCellAt(props.sheet, position.row, position.column), props.sheet.date1904, region.value, preview)
})
function outlineOwner(): SheetOutlineCommandInput {
  return { unitId: props.workbookId ?? 'standalone-workbook', subUnitId: props.sheet.id, host: 'workbench',
    expectedRevision: props.workbookRevision, expectedHistoryGeneration: props.workbookHistoryGeneration,
    expectedUserId: props.currentUserId ?? 'local-user' }
}
function outlineOwnerCurrent(owner: SheetOutlineCommandInput): boolean {
  return owner.unitId === (props.workbookId ?? 'standalone-workbook') && owner.subUnitId === props.sheet.id
    && owner.expectedRevision === props.workbookRevision && owner.expectedHistoryGeneration === props.workbookHistoryGeneration
    && owner.expectedUserId === (props.currentUserId ?? 'local-user')
}
function outlineEditable(): boolean {
  return !props.readOnly && active && !disposed && !props.editingKey && !composing.value && !props.imageInteractionBlocked
    && !props.formatPainter && canEditWorksheetProtection(props.sheet, props.currentUserId ?? 'local-user')
}
function outlineGroupEditable(group: { axis: SheetAxis; start: number; end: number }): boolean {
  return canEditProtectedRanges(props.sheet, [group.axis === SheetAxes.Row
    ? { startRow: group.start, endRow: group.end, startCol: 0, endCol: props.sheet.columnCount - 1 }
    : { startRow: 0, endRow: props.sheet.rowCount - 1, startCol: group.start, endCol: group.end }], props.currentUserId ?? 'local-user')
}
function canChangeOutline(axis: SheetAxis, groupId: string): boolean {
  const group = props.sheet.outline?.groups.find(group => group.axis === axis && group.id === groupId)
  return !!group && outlineEditable() && outlineGroupEditable(group)
}
function blockedOutlineDepth(axis: SheetAxis) {
  return props.sheet.outline && outlineEditable() ? sheetOutlineBlockedDepth(props.sheet.outline, axis, outlineGroupEditable) : Infinity
}
const outlineBlocked = computed(() => ({ row: blockedOutlineDepth('row'), column: blockedOutlineDepth('column') }))
const outlineToggleRects = computed(() => geometry.value.outlineToggleRects(viewport.value).map(control => ({
  ...control, owner: outlineOwner(), disabled: !canChangeOutline(control.axis, control.groupId),
  label: `${control.axis === SheetAxes.Row ? '行' : '列'}分组${control.collapsed ? '展开' : '折叠'}`,
})))
const outlineLevelButtons = computed(() => geometry.value.outlineLevelRects().map(control => ({
  ...control, owner: outlineOwner(), disabled: control.level <= outlineBlocked.value[control.axis],
  label: `${control.axis === SheetAxes.Row ? '行' : '列'}大纲级别 ${control.level}`,
})))
function changeOutlineControl(control: (typeof outlineToggleRects.value)[number]): void {
  if (control.disabled || !outlineOwnerCurrent(control.owner) || !canChangeOutline(control.axis, control.groupId)) return
  emit('context-command', 'sheet.command.set-dimension-outline-collapsed', {
    ...control.owner, outlineId: control.groupId, collapsed: !control.collapsed,
  })
}
function changeOutlineLevel(control: (typeof outlineLevelButtons.value)[number]): void {
  if (control.disabled || !outlineOwnerCurrent(control.owner) || control.level <= blockedOutlineDepth(control.axis)) return
  const level = props.sheet.outline && sheetOutlineCanvasCommandLevel(props.sheet.outline, control.axis, control.level)
  if (level) emit('context-command', 'sheet.command.set-outline-level', { ...control.owner, axis: control.axis, level })
}
const fullSize = computed(() => chartPage.value ? {
  width: `${Math.max(viewport.value.width, chartPage.value.width * props.zoom / 100)}px`,
  height: `${Math.max(viewport.value.height, chartPage.value.height * props.zoom / 100)}px`,
} : { width: `${geometry.value.headerWidth + (geometry.value.columns.offset(props.sheet.columnCount) - geometry.value.sheetOriginX) * props.zoom / 100}px`,
  height: `${geometry.value.headerHeight + (geometry.value.rows.offset(props.sheet.rowCount) - geometry.value.sheetOriginY) * props.zoom / 100}px` })
const editedCell = computed(() => {
  const position = props.editingKey ? parseAddress(props.editingKey) : undefined
  return position ? sheetViewCellAt(props.sheet, position.row, position.column) : undefined
})
const editorScroll = ref({ left: 0, top: 0 })
const editorFocused = ref(false)
const editorCaretAffinity = ref<SheetRichTextEditorCaretAffinity>('downstream')
const editorRichLayout = computed(() => {
  const cell = props.richTextEditorCell, position = props.editingKey ? parseAddress(props.editingKey) : undefined
  if (!cell || cell.value !== props.editValue || !position) return undefined
  const rect = geometry.value.cellRect(position.row, position.column, viewport.value)
  return layoutSheetCellRichText(cell, props.editValue, { width: Math.max(1, rect.width - 12 * viewport.value.zoom),
    height: Infinity, wrap: sheetCellWrapStrategy(cell) === 'wrap', zoom: viewport.value.zoom, measure: measureSpreadsheetText })
})
const useRichTextEditor = computed(() => Boolean(editorRichLayout.value))
const retainedMultiline = ref(false)
const useMultilineEditor = computed(() => useRichTextEditor.value || sheetCellNeedsMultilineEditor(editedCell.value, props.editValue, retainedMultiline.value))
const editFont = computed(() => sheetCellTextFont(editedCell.value, viewport.value.zoom))
const editLayout = computed(() => {
  fontRevision.value
  if (props.readOnly || !props.editingKey) return undefined
  const position = parseAddress(props.editingKey)
  if (!position) return undefined
  // ONLYOFFICE CellEditorView._draw/_adjustCanvas measures editable fragments before
  // sizing the host. A short imported row must not clip a larger editable font.
  if (!useMultilineEditor.value) return createCellEditorLayout(geometry.value, props.editingKey, viewport.value,
    { contentHeight: editFont.value.lineHeight + 6 * viewport.value.zoom })
  const rect = geometry.value.cellRect(position.row, position.column, viewport.value)
  const layout = editorRichLayout.value ?? layoutSheetCellText(props.editValue, { width: Math.max(1, rect.width - 12 * viewport.value.zoom),
    lineHeight: editFont.value.lineHeight, wrap: sheetCellWrapStrategy(editedCell.value) === 'wrap',
    measure: text => measureSpreadsheetText(text, editFont.value.font) })
  return createCellEditorLayout(geometry.value, props.editingKey, viewport.value, { contentHeight: layout.height + 6 * viewport.value.zoom })
})
const { token } = theme.useToken()
const canvasThemeColors = useWorkbenchThemeColorTokens()
function editorCaretColor(background: string): string {
  return sheetEditorCaretColor(background, canvasThemeColors.value?.['gray.1000'] ?? '#000000', canvasThemeColors.value?.['gray.0'] ?? '#ffffff')
}
const checkboxControls = computed(() => {
  const entries = new Map<string, SheetCheckboxCellEntry>()
  const positions = sheetCheckboxCellPositions(geometry.value, viewport.value, (row, column) => {
    const source = props.validationCheckboxAt?.(row, column)
    const entry: SheetCheckboxCellEntry | undefined = source && props.readOnly ? { ...source, disabled: true,
      activate: async () => ({ accepted: false, changed: false, issues: [], message: '历史预览为只读。' }) } : source
    if (entry) entries.set(entry.key, entry)
    return !!entry
  })
  return { entries, controls: positions.map(position => ({ position, entry: entries.get(position.key)! })) }
})
const visibleCellPositions = computed(() => {
  const positions = new Map<string, { row: number; column: number }>()
  for (const pane of geometry.value.panes(viewport.value)) for (const row of pane.rows) for (const column of pane.columns) {
    const merge = geometry.value.mergeAt(row, column), position = { row: merge?.startRow ?? row, column: merge?.startColumn ?? column }
    positions.set(cellAddress(position.row, position.column), position)
  }
  return positions
})
const validationCellPositions = computed(() => [...visibleCellPositions.value.values()])
function groupCellCommentAnchors<T extends SheetCellCommentPoint>(items?: readonly T[]): Map<string, T[]> {
  const result = new Map<string, T[]>()
  for (const item of items ?? []) {
    const merge = geometry.value.mergeAt(item.row, item.col), key = cellAddress(merge?.startRow ?? item.row, merge?.startColumn ?? item.col)
    const prior = result.get(key)
    if (prior) prior.push(item); else result.set(key, [item])
  }
  return result
}
const cellNotesByAddress = computed(() => groupCellCommentAnchors(props.sheet.cellNotes))
const cellThreadsByAddress = computed(() => groupCellCommentAnchors(props.sheet.cellThreads))
const composing = ref(false)
const hoveredNoteAddress = ref<string>()
function canViewCellNote(row: number, column: number): boolean {
  const merge = geometry.value.mergeAt(row, column), user = props.currentUserId ?? 'local-user'
  return canViewWorksheetProtection(props.sheet, user) && canViewProtectedRanges(props.sheet, [{
    startRow: merge?.startRow ?? row, endRow: merge?.endRow ?? row, startCol: merge?.startColumn ?? column, endCol: merge?.endColumn ?? column,
  }], user)
}
const notePreview = useSheetNotePreview(() => {
  if (geometry.value.page || props.selectedDrawingRefs?.length || props.selectedImageId || props.selectedSlicerId
    || !props.selectedRanges?.length && props.selectedRange.length > 1) return
  return sheetNoteSelectionKey(geometry.value, props.selectedKey, props.selectedRanges?.[props.activeRangeIndex ?? 0])
}, () => hoveredNoteAddress.value, key => {
  const cell = parseAddress(key)
  return !!cell && !!cellNotesByAddress.value.get(key)?.some(note => !note.visible) && canViewCellNote(cell.row, cell.column)
})
watch([() => props.sheet.id, () => props.workbookId, () => props.currentUserId, () => props.editingKey, composing], () => {
  hoveredNoteAddress.value = undefined
  notePreview.reset()
}, { flush: 'sync' })
watch([() => viewport.value.scrollTop, () => viewport.value.scrollLeft, () => viewport.value.zoom], () => {
  hoveredNoteAddress.value = undefined
}, { flush: 'sync' })
function cellNotePlacement(sheetId: string, key: string) {
  const host = root.value, point = parseAddress(key)
  if (!host || !point || sheetId !== props.sheet.id || geometry.value.page || props.editingKey || composing.value
    || !canViewCellNote(point.row, point.column)) return
  const layout = geometry.value, anchorKey = sheetNoteSelectionKey(layout, key)
  const note = anchorKey && cellNotesByAddress.value.get(anchorKey)?.find(item => item.row === point.row && item.col === point.column)
  const anchor = note ? note.anchor : undefined
  const rect = sheetNotePreviewRect(layout, viewport.value, key, sheetNoteSize(layout, anchor, props.defaultNoteSize), anchor, !!note && note.visible)
  if (rect) return { host, rect, resize: (width: number, height: number) => sheetNoteResizeAnchor(layout, key, { width, height }, anchor, rect) }
}
const editingNoteAnchor = computed(() => props.cellNoteEditorKey && sheetNoteSelectionKey(geometry.value, props.cellNoteEditorKey))
function activateNotePreview(row: number, col: number) {
  if (props.cellNoteLocks?.open || props.editingKey || composing.value || !canViewCellNote(row, col)) return
  const selection = root.value?.ownerDocument.getSelection()
  if (selection && !selection.isCollapsed && selection.anchorNode?.parentElement?.closest('.cell-note-preview')) return
  const area = root.value?.ownerDocument.activeElement
  if (area instanceof HTMLTextAreaElement && area.closest('.cell-note-preview') && area.selectionStart !== area.selectionEnd) return
  props.openNotePreview?.(cellAddress(row, col))
}
// Pinned VML popups have their own viewport position. Keep their addresses
// independent of the list of cells currently exposed by the grid panes.
const pinnedNoteAddresses = computed(() => {
  const addresses: string[] = []
  for (const [address, notes] of cellNotesByAddress.value) if (notes.some(note => note.visible && note.anchor)) addresses.push(address)
  return addresses
})
const notePreviews = computed(() => {
  if (!cellNotesByAddress.value.size || props.editingKey || composing.value || geometry.value.page) return []
  const activeKey = notePreview.temporary.value ?? notePreview.selected.value
  const visible = visibleCellPositions.value
  const addresses = [...visible.keys(), ...pinnedNoteAddresses.value.filter(key => !visible.has(key))]
  return addresses.flatMap(address => {
    const notes = cellNotesByAddress.value.get(address)
    if (!notes) return []
    const transient = activeKey === address && visible.has(address) ? notes.find(item => !item.visible) : undefined
    return notes.flatMap(note => {
      if (!note.visible && note !== transient || !visible.has(address) && !note.anchor) return []
      const key = cellAddress(note.row, note.col)
      if (editingNoteAnchor.value === address && key === props.cellNoteEditorKey) return []
      const pinned = note.visible && !!note.anchor
      const rect = sheetNotePreviewRect(geometry.value, viewport.value, key,
        sheetNoteSize(geometry.value, note.anchor, props.defaultNoteSize), note.anchor, pinned)
        ?? (pinned ? undefined : sheetNotePreviewRect(geometry.value, viewport.value, key))
      return rect && canViewCellNote(note.row, note.col)
        ? [{ key, note, style: { left: `${rect.x}px`, top: `${rect.y}px`, width: `${rect.width}px`, height: `${rect.height}px` } }] : []
    })
  })
})
const threadTooltip = computed(() => {
  const key = hoveredNoteAddress.value
  if (!key || props.editingKey || composing.value) return
  const threads = cellThreadsByAddress.value.get(key), cell = parseAddress(key)
  const thread = threads?.find(item => !item.resolved) ?? threads?.[0]
  if (!thread || !cell || !canViewCellNote(cell.row, cell.column)) return
  const rect = sheetValidationCellVisibleRect(geometry.value, viewport.value, key)
  if (rect) return { key, thread, style: { left: `${rect.x + rect.width - 4}px`, top: `${rect.y}px` } }
})
const validationFeedbackCells = computed(() => props.validationFeedback?.(validationCellPositions.value) ?? new Map())
const validationTagOptionCells = computed(() => props.validationTagOptions?.(validationCellPositions.value) ?? new Map())
const selectedValidationFeedback = computed(() => {
  const position = parseAddress(props.selectedKey)
  if (!position) return
  const merge = geometry.value.mergeAt(position.row, position.column)
  const row = merge?.startRow ?? position.row, column = merge?.startColumn ?? position.column, key = cellAddress(row, column)
  return visibleCellPositions.value.has(key) ? validationFeedbackCells.value.get(key)
    : props.validationFeedback?.([{ row, column }]).get(key)
})
const hoveredValidationKey = ref<string>(), dismissedValidationPrompt = ref<string>()
let validationHoverCandidate: string | undefined, validationHoverTimer: ReturnType<typeof setTimeout> | undefined
const hoveredValidationFeedback = computed(() => hoveredValidationKey.value ? validationFeedbackCells.value.get(hoveredValidationKey.value) : undefined)
const hoveredValidationPosition = computed(() => hoveredValidationFeedback.value?.issues.length
  ? sheetValidationCellVisibleRect(geometry.value, viewport.value, hoveredValidationFeedback.value.key) : undefined)
const validationPromptOwner = computed(() => selectedValidationFeedback.value?.prompt ? JSON.stringify([
  props.workbookId, props.sheet.id, props.currentUserId, selectedValidationFeedback.value.key, selectedValidationFeedback.value.prompt]) : undefined)
const validationPromptPosition = computed(() => validationPromptOwner.value && validationPromptOwner.value !== dismissedValidationPrompt.value
  && !(hoveredValidationPosition.value && hoveredValidationFeedback.value?.key === selectedValidationFeedback.value?.key)
  ? sheetValidationCellVisibleRect(geometry.value, viewport.value, selectedValidationFeedback.value?.key) : undefined)
const dismissValidationPrompt = computed(() => {
  const owner = validationPromptOwner.value
  return () => { if (owner && !composing.value && validationPromptOwner.value === owner) dismissedValidationPrompt.value = owner }
})
function clearValidationHover(): void {
  if (validationHoverTimer) clearTimeout(validationHoverTimer)
  validationHoverTimer = undefined; validationHoverCandidate = undefined; hoveredValidationKey.value = undefined
}
function scheduleValidationHover(key?: string): void {
  if (key === validationHoverCandidate) return
  clearValidationHover()
  validationHoverCandidate = key
  if (key) validationHoverTimer = setTimeout(() => {
    validationHoverTimer = undefined
    if (active && !disposed && validationHoverCandidate === key) hoveredValidationKey.value = key
  }, 100)
}
watch([() => props.workbookId, () => props.sheet.id, () => props.currentUserId, () => props.selectedKey], () => {
  dismissedValidationPrompt.value = undefined; clearValidationHover()
})
watch(() => [viewport.value.scrollLeft, viewport.value.scrollTop, viewport.value.zoom], clearValidationHover)
const validationCellControlPosition = computed(() => {
  const rect = sheetValidationCellControlRect(geometry.value, viewport.value, props.validationCellEntry?.key)
  return rect && !props.readOnly && !props.formatPainter && !props.selectedDrawingRefs?.length && !composing.value
    ? { left: `${rect.x}px`, top: `${rect.y}px`, width: `${rect.width}px`, height: `${rect.height}px` } : undefined
})
const richTextEditorScene = computed(() => {
  fontRevision.value
  const layout = editLayout.value, cell = props.richTextEditorCell
  if (!layout || !cell || !useRichTextEditor.value) return undefined
  const inset = SHEET_SELECTION_STROKE_WIDTH / 2
  const rect = { x: layout.rect.x + inset, y: layout.rect.y + inset,
    width: Math.max(0, layout.rect.width - 2 * inset), height: Math.max(0, layout.rect.height - 2 * inset) }
  return createSheetRichTextEditorScene(cell, rect, layout.clip, viewport.value.zoom, props.editSelection ?? { start: 0, end: 0 }, {
    background: cell.background ?? '#ffffff', color: SHEET_DEFAULT_TEXT_COLOR, accent: editorCaretColor(cell.background ?? '#ffffff'),
    selectionColor: interactionTint(canvasThemeColors.value?.['gray.1000'] ?? '#000000', .2), scrollLeft: editorScroll.value.left, scrollTop: editorScroll.value.top,
    composing: composing.value, focused: editorFocused.value, caretAffinity: editorCaretAffinity.value,
  })
})
const translate = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const pasteOptionsOpen = ref(false)
const pasteOptionsOwner = useId().replace(/:/g, '-')
const pasteOptionsPopupClass = `sheet-paste-options-popup-${pasteOptionsOwner}`
let pasteOptionsFocusRequest = 0, pasteOptionsFocusFrame = 0
let pasteFocusDocument: Document | undefined
const pasteOptionsPosition = computed(() => props.readOnly || props.editingKey ? undefined : sheetClipboardOverlayPosition(geometry.value, viewport.value, props.pasteOptions?.range))
const pasteOptionsStyle = computed(() => pasteOptionsPosition.value
  ? { left: `${pasteOptionsPosition.value.left}px`, top: `${pasteOptionsPosition.value.top}px` } : undefined)
const fillOptionsPosition = computed(() => props.readOnly || props.editingKey || props.formatPainter || props.fillOptions?.sheetId !== props.sheet.id
  ? undefined : sheetClipboardOverlayPosition(geometry.value, viewport.value, props.fillOptions?.range, 'fill'))
const fillOptionsStyle = computed(() => fillOptionsPosition.value
  ? { left: `${fillOptionsPosition.value.left}px`, top: `${fillOptionsPosition.value.top}px` } : undefined)
const pasteOptionsMenu = computed(() => {
  const options = props.pasteOptions, revision = props.workbookRevision, sheet = props.sheet
  const selection = JSON.stringify(props.selectedRanges)
  return { selectable: true, items: SHEET_CLIPBOARD_PASTE_OPTIONS.flatMap(option => {
    const entry = props.pasteOptionsCapabilities && sheetClipboardCommandCapability(props.pasteOptionsCapabilities, SHEET_CLIPBOARD_COMMANDS.optionalPaste, option.mode)
    if (entry?.hidden) return []
    const label = translate(option.translationKey, option.label)
    const reason = entry?.disabled ? entry.reason : undefined
    return [{ key: option.mode, disabled: entry?.disabled, label: reason
      ? h(Tooltip, { title: `${label}：${reason}` }, { default: () => h('span', { 'aria-description': reason }, label) }) : label }]
  }),
  selectedKeys: props.pasteOptions ? [props.pasteOptions.mode] : [],
  onClick: ({ key }: { key: string | number }) => {
    const option = SHEET_CLIPBOARD_PASTE_OPTIONS.find(candidate => candidate.mode === key)
    if (!option || !options || !pasteOptionsOpen.value || props.pasteOptions !== options || disposed || !active
      || props.readOnly || props.editingKey || props.workbookRevision !== revision || props.sheet !== sheet
      || JSON.stringify(props.selectedRanges) !== selection) return
    const entry = props.pasteOptionsCapabilities && sheetClipboardCommandCapability(props.pasteOptionsCapabilities, SHEET_CLIPBOARD_COMMANDS.optionalPaste, option.mode)
    if (entry?.hidden || entry?.disabled) return
    onPasteOptionsOpenChange(false)
    emit('context-command', SHEET_CLIPBOARD_COMMANDS.optionalPaste, { mode: option.mode, ...(options.clipboardId ? { clipboardId: options.clipboardId } : {}) })
  } }
})
function pasteFocusTarget(host: HTMLElement | null | undefined) {
  if (!host) return null
  let element = host.ownerDocument.activeElement
  while (element?.shadowRoot?.activeElement) element = element.shadowRoot.activeElement
  return element
}
function pasteOptionsMenuNode(host: HTMLElement | null | undefined) {
  if (!host) return
  const selector = `.${pasteOptionsPopupClass} [role="menu"]`
  const scope = host.getRootNode() as Document | ShadowRoot
  return scope.querySelector?.<HTMLElement>(selector) ?? host.ownerDocument.querySelector<HTMLElement>(selector)
}
function ownsPasteOptions(element: Element): boolean {
  return element.closest('.sheet-paste-options')?.getAttribute('data-sheet-paste-options-owner') === pasteOptionsOwner
    || !!element.closest(`.${pasteOptionsPopupClass}`)
}
function focusPasteOptions(): void {
  const request = ++pasteOptionsFocusRequest, sheet = props.sheet, revision = props.workbookRevision
  const options = props.pasteOptions, selection = JSON.stringify(props.selectedRanges), host = root.value
  cancelAnimationFrame(pasteOptionsFocusFrame)
  void nextTick(() => {
    if (request !== pasteOptionsFocusRequest || !pasteOptionsOpen.value) return
    const attempt = (remaining: number): void => {
      pasteOptionsFocusFrame = 0
      if (request !== pasteOptionsFocusRequest || !pasteOptionsOpen.value || disposed || !active || props.editingKey
        || root.value !== host || props.sheet !== sheet || props.workbookRevision !== revision
        || props.pasteOptions !== options || JSON.stringify(props.selectedRanges) !== selection) return
      const focused = pasteFocusTarget(host)
      if (focused !== host && (!focused || !ownsPasteOptions(focused))) return
      const menu = pasteOptionsMenuNode(host)
      if (menu && menu.getClientRects().length) menu.focus({ preventScroll: true })
      else if (remaining > 0) pasteOptionsFocusFrame = requestAnimationFrame(() => attempt(remaining - 1))
    }
    pasteOptionsFocusFrame = requestAnimationFrame(() => attempt(2))
  })
}
function onPasteOptionsKeydown(event: KeyboardEvent): void {
  if (event.isComposing || event.keyCode === 229 || event.defaultPrevented) return
  if (event.key === 'Escape' && pasteOptionsOpen.value) {
    event.preventDefault(); event.stopPropagation(); onPasteOptionsOpenChange(false)
  } else if (event.key.toLowerCase() === 'n' && pasteOptionsOpen.value && !event.altKey && !event.ctrlKey && !event.metaKey) {
    const entry = props.pasteOptionsCapabilities?.paste.link
    if (entry?.hidden || entry?.disabled || !props.pasteOptions) return
    event.preventDefault(); event.stopPropagation(); pasteOptionsMenu.value.onClick({ key: 'link' })
  } else if (event.key === 'ArrowDown' && !pasteOptionsOpen.value) {
    event.preventDefault(); event.stopPropagation(); onPasteOptionsOpenChange(true)
  }
}
const pasteOptionsPopup = (node: VNode) => h('div', { onKeydownCapture: onPasteOptionsKeydown }, [node])
function onPasteOptionsFocusIn(event: FocusEvent): void {
  const target = event.composedPath()[0] as Element | undefined
  if (pasteOptionsOpen.value && target?.nodeType === 1 && !ownsPasteOptions(target)) pasteOptionsOpen.value = false
}
function onPasteOptionsOpenChange(open: boolean): void {
  pasteOptionsOpen.value = open
  if (open) { focusPasteOptions(); return }
  const host = root.value, focused = pasteFocusTarget(host), sheet = props.sheet, revision = props.workbookRevision
  const options = props.pasteOptions, selection = JSON.stringify(props.selectedRanges), request = pasteOptionsFocusRequest
  if (!focused || !ownsPasteOptions(focused)) return
  void nextTick(() => {
    if (pasteOptionsOpen.value || request !== pasteOptionsFocusRequest || disposed || !active || props.editingKey
      || root.value !== host || props.sheet !== sheet || props.workbookRevision !== revision
      || props.pasteOptions !== options || JSON.stringify(props.selectedRanges) !== selection) return
    const actual = pasteFocusTarget(host)
    if (actual === host?.ownerDocument.body || actual && ownsPasteOptions(actual)) focus()
  })
}
watch(pasteOptionsOpen, open => {
  if (open) return
  pasteOptionsFocusRequest++; cancelAnimationFrame(pasteOptionsFocusFrame); pasteOptionsFocusFrame = 0
}, { flush: 'sync' })
const formatPainterCursor = computed(() => {
  const background = token.value.colorBgContainer, foreground = token.value.colorText
  const cursor = `<svg xmlns="http://www.w3.org/2000/svg" width="28" height="28" viewBox="0 0 28 28">
    <path d="M2 1v18l4-4 3 7 3-2-3-6h6z" fill="${background}" stroke="${foreground}"/>
    <path d="m17 13 8-10 2 2-8 10z" fill="${background}" stroke="${foreground}"/>
    <path d="M17 14c-4 0-2 5-6 6 5 2 10-1 8-5z" fill="${foreground}" stroke="${background}"/>
  </svg>`
  return `url("data:image/svg+xml,${encodeURIComponent(cursor)}") 2 1, crosshair`
})
const themeStyle = computed(() => ({
  '--sheet-canvas-background': token.value.colorBgContainer,
  '--sheet-canvas-text': token.value.colorText,
  '--sheet-outline-stroke': canvasThemeColors.value?.['gray.300'] ?? token.value.colorBorder,
  '--sheet-outline-text': canvasThemeColors.value?.['gray.500'] ?? token.value.colorTextSecondary,
  '--sheet-outline-hover': canvasThemeColors.value?.['primary.50'] ?? token.value.colorPrimaryBg,
  '--sheet-outline-pressed': canvasThemeColors.value?.['primary.700'] ?? token.value.colorPrimaryActive,
  '--sheet-outline-disabled': canvasThemeColors.value?.['gray.200'] ?? token.value.colorBorderSecondary,
  '--sheet-outline-muted': canvasThemeColors.value?.['gray.400'] ?? token.value.colorTextDisabled,
  '--sheet-canvas-primary': token.value.colorPrimary,
  '--sheet-canvas-border': token.value.colorBorder,
  '--sheet-canvas-control-hover': token.value.colorFillTertiary,
  '--sheet-canvas-primary-text': token.value.colorTextLightSolid,
  '--sheet-format-painter-cursor': formatPainterCursor.value,
}))
const editInputStyles = computed(() => ({
  root: {
    boxSizing: 'border-box' as const,
    height: '100%',
    minHeight: 0,
    border: `${SHEET_SELECTION_STROKE_WIDTH}px solid ${token.value.colorPrimary}`,
    borderRadius: 0,
    background: useRichTextEditor.value ? 'transparent' : editedCell.value?.background ?? '#ffffff',
    boxShadow: 'none',
    outline: 'none',
  },
  input: { boxSizing: 'border-box' as const, height: '100%', padding: 0, outline: 'none', boxShadow: 'none',
    color: useRichTextEditor.value && !composing.value ? 'transparent' : editedCell.value?.color ?? SHEET_DEFAULT_TEXT_COLOR,
    caretColor: useRichTextEditor.value && !composing.value ? 'transparent' : editorCaretColor(editedCell.value?.background ?? '#ffffff'),
    font: 'inherit', textAlign: sheetCellTextAlignment(editedCell.value),
    // Native input bridges do not inherit Canvas glyph decorations.
    textDecorationLine: [editedCell.value?.underline ? 'underline' : '', editedCell.value?.strike ? 'line-through' : ''].filter(Boolean).join(' ') || 'none' },
}))
const editTextAreaStyles = computed(() => ({
  root: { boxSizing: 'border-box' as const, height: '100%', minHeight: 0, border: 0, borderRadius: 0, background: 'transparent', boxShadow: 'none', outline: 'none' },
  textarea: { ...editInputStyles.value.input, minHeight: 0, border: 0, borderRadius: 0, resize: 'none' as const,
    lineHeight: `${editFont.value.lineHeight}px`, whiteSpace: sheetCellWrapStrategy(editedCell.value) === 'wrap' ? 'pre-wrap' as const : 'pre' as const,
    overflow: useRichTextEditor.value && !composing.value ? 'hidden' : 'auto', background: 'transparent', boxShadow: 'none',
    paddingTop: `${Math.max(0, 3 * viewport.value.zoom - SHEET_SELECTION_STROKE_WIDTH / 2)}px`,
    paddingBottom: `${Math.max(0, 3 * viewport.value.zoom - SHEET_SELECTION_STROKE_WIDTH / 2)}px` },
}))
const editStyle = computed(() => editLayout.value ? {
  left: `${editLayout.value.rect.x}px`, top: `${editLayout.value.rect.y}px`,
  width: `${editLayout.value.rect.width}px`, height: `${editLayout.value.rect.height}px`,
  clipPath: editLayout.value.clipPath,
  borderWidth: `${SHEET_SELECTION_STROKE_WIDTH}px`,
  paddingLeft: `${Math.max(0, 6 * viewport.value.zoom - SHEET_SELECTION_STROKE_WIDTH / 2)}px`,
  paddingRight: `${Math.max(0, 6 * viewport.value.zoom - SHEET_SELECTION_STROKE_WIDTH / 2)}px`,
  fontFamily: editedCell.value?.fontFamily ?? 'Aptos, "Microsoft YaHei", sans-serif',
  fontSize: `${editFont.value.fontSize}px`, lineHeight: `${editFont.value.lineHeight}px`,
  fontWeight: editedCell.value?.bold ? 600 : 400,
  fontStyle: editedCell.value?.italic ? 'italic' as const : 'normal' as const,
} : { clipPath: 'inset(50%)' })
const fillHandleStyle = computed(() => editLayout.value ? {
  left: `${editLayout.value.fillHandle.x}px`, top: `${editLayout.value.fillHandle.y}px`,
  width: `${editLayout.value.fillHandle.width}px`, height: `${editLayout.value.fillHandle.height}px`,
  clipPath: editLayout.value.fillHandleClipPath,
} : { clipPath: 'inset(50%)' })
const drawingOrder = computed(() => props.drawingScene ? drawingPaintOrder(props.drawingScene) : undefined)
function drawingVisible(ref: SheetDrawingLeafRef, frame: SheetDrawingAffineGeometry): boolean {
  if (ref.kind === 'shape' && freehandCanvas.erased.value?.has(ref.id)) return false
  if (props.drawingScene && effectiveSheetDrawingProperties(props.drawingScene, ref).visible === false) return false
  if (ref.kind === 'shape' && props.sheet.shapes?.find(shape => shape.id === ref.id)?.visible === false) return false
  return canViewWorksheetProtection(props.sheet, props.currentUserId ?? 'local-user')
    && canViewProtectedRanges(props.sheet, [sheetDrawingGeometryRange(geometry.value, frame)], props.currentUserId ?? 'local-user')
}
const drawingCanvas = useSheetDrawingCanvas({
  scene: () => props.drawingScene, geometry: () => geometry.value, viewport: () => viewport.value,
  unitId: () => props.workbookId, generation: () => props.workbookHistoryGeneration,
  selection: () => props.selectedDrawingRefs ?? [], revision: () => props.workbookRevision, userId: () => props.currentUserId ?? 'local-user',
  blocked: () => Boolean(props.readOnly || props.editingKey || composing.value || props.formatPainter || props.imageInteractionBlocked),
  contentEditing: () => props.selectedDrawingRefs?.length === 1 && ['slicer', 'timeline'].includes(props.selectedDrawingRefs[0]!.kind)
    && slicerContentId.value === props.selectedDrawingRefs[0]?.id,
  contentControlAt: (ref, position, pane) => {
    const layout = slicerLayouts.value.find(layout => layout.id === ref.id && layout.model.type === ref.kind)
    if (!layout) return false
    const content = drawingContentPoint(position, undefined, pane), hit = hitTestSlicerObjects([layout], content.x, content.y)
    return !!hit && !['move', 'resize', 'body', 'timelineMenu'].includes(hit.type)
  },
  shapeKeepRatio: () => sheetShapeKeepRatio(drawingMenuShape.value),
  keepRatio: () => props.selectedDrawingRefs?.length === 1 && !!props.slicers?.find(control => control.model.id === props.selectedDrawingRefs?.[0]?.id
    && control.model.type === props.selectedDrawingRefs?.[0]?.kind)?.model.drawing?.keepRatio,
  controlObstacles: () => [...shapeHandles.controlObstacles(), ...drawingToolbarObstacles.obstacles.value],
  color: () => token.value.colorPrimary, background: () => token.value.colorBgContainer, visible: drawingVisible,
  hit: (ref, point) => shapeCanvas.hit(ref, point),
  select: (ref, additive, preserve) => emit('select-drawing', ref, additive, preserve), command: (id, input) => emit('drawing-command', id, input),
  focus: () => root.value?.focus({ preventScroll: true }), capture: id => root.value?.setPointerCapture(id),
  release: id => { if (root.value?.hasPointerCapture(id)) root.value.releasePointerCapture(id) }, render: queueRender,
})
const smartArtChildMode = ref(false)
const shapeHandles = useSheetShapeHandles({ unitId: () => props.workbookId, sheetId: () => props.sheet.id, shapes: () => props.sheet.shapes ?? [], scene: () => props.drawingScene,
  geometryPreview: id => drawingCanvas.previewGeometry.value.get(`shape:${id}`),
  geometry: () => geometry.value, viewport: () => viewport.value, selection: () => props.selectedDrawingRefs ?? [], revision: () => props.workbookRevision, generation: () => props.workbookHistoryGeneration,
  userId: () => props.currentUserId ?? 'local-user', blocked: () => Boolean(props.readOnly || smartArtChildMode.value || props.editingKey || composing.value || props.formatPainter || props.imageInteractionBlocked),
  canEdit: shapeHandlesCanEdit, canBind: shape => drawingVisible({ kind: 'shape', id: shape.id }, shape.geometry),
  color: () => token.value.colorPrimary, background: () => token.value.colorBgContainer, adjustmentColor: () => token.value.colorWarning, connectedColor: () => token.value.colorSuccess,
  command: (id, input) => emit('context-command', id, input), focus: () => root.value?.focus({ preventScroll: true }),
  capture: id => root.value?.setPointerCapture(id), release: id => { if (root.value?.hasPointerCapture(id)) root.value.releasePointerCapture(id) }, render: queueRender,
})
function shapeHandlesCanEdit(shape: ShapeRenderInput, candidate: ShapeRenderInput, owners: readonly ShapeRenderInput[]): boolean {
  if (!drawingCanvas.editable.value || !canEditWorksheetProtection(props.sheet, props.currentUserId ?? 'local-user')) return false
  const after = owners.map(owner => owner.id === shape.id ? candidate : owner), ids = sheetShapeDependentIds(owners, [shape.id]), userId = props.currentUserId ?? 'local-user', ranges: CellRange[] = [], viewRanges: CellRange[] = []
  for (const id of sheetShapeDependentIds(after, [shape.id])) ids.add(id)
  for (const source of [owners, after]) {
    const referenced = sheetShapeReferencedIds(source, ids)
    for (const owner of source) if (ids.has(owner.id) || referenced.has(owner.id)) {
      const bounds = shapeEditWorldBounds(owner, { shapes: source }), range = sheetDrawingGeometryRange(geometry.value,
        { width: 1, height: 1, matrix: { a: bounds.width, b: 0, c: 0, d: bounds.height, e: bounds.left, f: bounds.top } })
      viewRanges.push(range); if (ids.has(owner.id)) ranges.push(range)
    }
  }
  return canViewProtectedRanges(props.sheet, viewRanges, userId) && canEditProtectedRanges(props.sheet, ranges, userId)
}
const smartArtCanvas = useSheetSmartArtCanvas({ unitId: () => props.workbookId, sheetId: () => props.sheet.id,
  parents: () => (props.sheet.shapes ?? []).map(shape => ({ ...shape, geometry: drawingCanvas.previewGeometry.value.get(`shape:${shape.id}`) ?? props.drawingScene?.objects.find(owner => owner.ref.kind === 'shape' && owner.ref.id === shape.id)?.geometry ?? shape.geometry })),
  selection: () => props.selectedDrawingRefs ?? [], geometry: () => geometry.value, viewport: () => viewport.value, revision: () => props.workbookRevision, generation: () => props.workbookHistoryGeneration,
  userId: () => props.currentUserId ?? 'local-user', blocked: () => Boolean(props.readOnly || props.editingKey || composing.value || props.formatPainter || props.imageInteractionBlocked),
  canEdit: shapeHandlesCanEdit, color: () => token.value.colorPrimary, background: () => token.value.colorBgContainer,
  select: id => emit('select-drawing', { kind: 'shape', id }), command: (id, input) => emit('context-command', id, input), focus: () => root.value?.focus({ preventScroll: true }),
  capture: id => root.value?.setPointerCapture(id), release: id => { if (root.value?.hasPointerCapture(id)) root.value.releasePointerCapture(id) }, render: queueRender,
})
watch(smartArtCanvas.parent, value => { smartArtChildMode.value = !!value }, { flush: 'sync' })
const shapeCanvas = useSheetShapeCanvas({ shapes: () => props.sheet.shapes ?? [], scene: () => props.drawingScene,
  computeFactory: () => props.computeClientFactory,
  preview: () => drawingCanvas.previewGeometry.value, contentPreview: id => smartArtCanvas.contentPreview(id) ?? shapeHandles.preview(id), visible: drawingVisible, render: queueRender,
  oleFiles: () => props.oleFiles ?? {} })
function freehandOwner(): string | undefined {
  const userId = props.currentUserId ?? 'local-user'
  if (!active || disposed || !props.freehandTool || props.freehandTool === 'select' || props.readOnly
    || props.editingKey || composing.value || chartPage.value || props.formatPainter || props.imageInteractionBlocked
    || nativeSheetRestriction(props.sheet.nativeProtection ?? undefined, 'objects')
    || !canViewWorksheetProtection(props.sheet, userId) || !canEditWorksheetProtection(props.sheet, userId)) return undefined
  const view = viewport.value, current = geometry.value
  const style = props.freehandTool === 'eraser' ? undefined : props.freehandStyles?.[props.freehandTool]
  return JSON.stringify([props.workbookId, props.sheet.id, props.workbookRevision, props.workbookHistoryGeneration, userId,
    props.freehandTool, style?.color, style?.width, view.width, view.height, view.zoom, view.scrollLeft, view.scrollTop,
    current.sheetOriginX, current.sheetOriginY, current.frozenWidth, current.frozenHeight])
}
const freehandShapes = computed(() => new Set((props.sheet.shapes ?? []).filter(shape => isFreehandGeometry(shape.source)).map(shape => shape.id)))
const freehandCanvas = useSheetFreehandCanvas({
  tool: () => props.freehandTool ?? 'select', style: tool => props.freehandStyles?.[tool],
  geometry: () => geometry.value, viewport: () => viewport.value, point: event => point(event), currentOwner: freehandOwner,
  pick: (position, erased) => {
    const scene = props.drawingScene
    if (!scene || !freehandShapes.value.size) return undefined
    const userId = props.currentUserId ?? 'local-user'
    const hit = pickSheetDrawing(scene, geometry.value, viewport.value, position, { visible: (ref, frame) =>
      ref.kind === 'shape' && freehandShapes.value.has(ref.id) && !erased.has(ref.id) && drawingVisible(ref, frame)
      && canEditProtectedRanges(props.sheet, [sheetDrawingGeometryRange(geometry.value, frame)], userId),
    hit: (ref, world) => shapeCanvas.hit(ref, world) })
    return hit?.leaf.id
  },
  render: queueRender,
})
const imagePopupSize = shallowRef({ width: 0, height: 0 })
watch(imageToolbarHost, (host, _old, onCleanup) => {
  if (!host) return
  const measure = () => {
    if (imageToolbarHost.value !== host || !host.classList.contains('sheet-image-popup')) return
    const width = host.offsetWidth, height = host.offsetHeight
    if (width !== imagePopupSize.value.width || height !== imagePopupSize.value.height) imagePopupSize.value = { width, height }
  }
  const observer = typeof ResizeObserver === 'undefined' ? undefined : new ResizeObserver(measure)
  observer?.observe(host); measure()
  onCleanup(() => observer?.disconnect())
}, { flush: 'post' })
const imageCanvas = useSheetImageCanvas({
  popupSize: () => imagePopupSize.value, rtl: () => pivotDirection.value === 'rtl',
  focus,
  visible: id => !props.drawingScene || effectiveSheetDrawingProperties(props.drawingScene, { kind: 'image', id }).visible !== false,
  geometry: () => geometry.value, viewport: () => viewport.value, sheet: () => props.sheet,
  unitId: () => props.workbookId, generation: () => props.workbookHistoryGeneration,
  selectedId: () => props.selectedImageId, revision: () => props.workbookRevision, userId: () => props.currentUserId ?? 'local-user',
  controlObstacles: () => drawingToolbarObstacles.obstacles.value,
  selectedIds: () => props.selectedImageIds ?? (props.selectedImageId ? [props.selectedImageId] : []),
  drawingOrder: () => drawingOrder.value?.filter(ref => ref.kind === 'image').map(ref => ref.id) ?? (props.sheet.images ?? []).map(image => image.id),
  drawingPreview: id => drawingCanvas.previewGeometry.value.get(`image:${id}`),
  selectionControls: () => !props.readOnly && !drawingCanvas.sharedControls.value,
  hitAllowed: (id, position) => {
    if (!props.drawingScene) return true
    const hit = drawingCanvas.pick(position)
    return hit?.target.kind === 'image' && hit.target.id === id
  },
  editing: () => Boolean(props.readOnly || props.editingKey || props.imageInteractionBlocked), composing: () => composing.value, painter: () => Boolean(props.formatPainter),
  color: () => token.value.colorPrimary, background: () => token.value.colorBgContainer,
  select: (id, additive, preserve) => emit('select-image', id, additive, preserve), edit: (id, row, column) => emit('edit-image', id, row, column),
  update: (id, image, expectedRevision) => emit('image-command', SHEET_IMAGE_COMMANDS.update, {
    sheetId: props.sheet.id, imageId: id, patch: { placement: sheetImagePlacement(image, geometry.value), crop: image.crop,
      rotation: image.rotation, flipX: image.flipX, flipY: image.flipY, drawingGeometry: image.drawingGeometry }, expectedRevision,
  }),
  remove: id => emit('image-command', SHEET_IMAGE_COMMANDS.remove, { sheetId: props.sheet.id, imageId: id, expectedRevision: props.workbookRevision }),
  removeMany: imageIds => emit('image-command', SHEET_IMAGE_COMMANDS.remove, { sheetId: props.sheet.id, imageIds, expectedRevision: props.workbookRevision }),
  updateBatch: (images, expectedRevision) => emit('image-command', SHEET_IMAGE_COMMANDS.updateBatch, { sheetId: props.sheet.id, images, expectedRevision }),
  nudge: (ids, direction, step, expectedRevision) => {
    if (!props.drawingScene) return false
    emit('drawing-command', SHEET_DRAWING_GROUP_COMMAND_IDS.move, { sheetId: props.sheet.id,
      selection: ids.map(id => ({ kind: 'image', id })), expectedSelection: props.selectedDrawingRefs ? [...props.selectedDrawingRefs] : undefined,
      expectedRevision, direction, step })
    return true
  },
  crop: (id, input) => emit('image-command', id, { ...input, sheetId: props.sheet.id, expectedRevision: props.workbookRevision }),
  render: queueRender,
})
const imageSelectionIds = computed(() => props.selectedImageIds ?? (props.selectedImageId ? [props.selectedImageId] : []))
const multipleImagesSelected = computed(() => imageSelectionIds.value.length > 1)
const drawingContextOpen = ref(false), drawingContextPosition = ref({ x: 0, y: 0 })
const drawingContextPopupClass = `sheet-drawing-context-popup-${pasteOptionsOwner}`
type DrawingFloatingMenu = 'image-popup' | 'group' | 'arrange' | 'align' | 'image-arrange' | 'image-crop' | 'image-align'
const drawingFloatingMenu = ref<DrawingFloatingMenu>(), drawingUiSession = shallowRef<SheetDrawingUiSession>()
const drawingPanel = shallowRef<SheetDrawingUiSession>()
const drawingPanelKey = ref(0)
let drawingUiLifetime = 0
const captureDrawingUi = () => captureSheetDrawingUiSession(() => ({ host: root.value, owner: props.workbookOwner, lifetime: drawingUiLifetime,
  unitId: props.workbookId, sheetId: props.sheet.id, sheet: props.sheet, userId: props.currentUserId ?? 'local-user',
  revision: props.workbookRevision, historyGeneration: props.workbookHistoryGeneration,
  selection: props.selectedDrawingRefs ?? [], imageIds: imageSelectionIds.value,
  active: active && !disposed, blocked: !!(props.readOnly || props.editingKey || composing.value || smartArtCanvas.composing.value || props.imageInteractionBlocked || props.formatPainter) }))
function closeDrawingPanel(origin = drawingPanel.value, restore = true): void {
  if (!origin || origin !== drawingPanel.value) return
  origin.retire(); drawingPanel.value = undefined
  if (restore) void nextTick(() => {
    if (!drawingPanel.value && origin.canRestoreFocus() && document.activeElement === document.body) focus()
  })
}
function showDrawingPanel(): void {
  const origin = captureDrawingUi()
  if (!origin.current() || !drawingCanvas.editable.value || !drawingCanvas.frame.value || drawingCanvas.hasGesture()) return
  closeDrawingPanel(undefined, false)
  drawingPanelKey.value++; drawingPanel.value = origin
}
function drawingPanelActive(origin: SheetDrawingUiSession) {
  return origin === drawingPanel.value && origin.current() && drawingCanvas.editable.value && !drawingCanvas.hasGesture()
}
function drawingPanelAction(origin: SheetDrawingUiSession, key: string) {
  if (drawingPanelActive(origin)) chooseDrawingMenu(key, origin)
}
function drawingPanelTransform(origin: SheetDrawingUiSession, frame: SheetDrawingAffineGeometry) {
  if (drawingPanelActive(origin)) drawingCanvas.run(SHEET_DRAWING_GROUP_COMMAND_IDS.transform, { frame })
}
function drawingPanelRatio(origin: SheetDrawingUiSession, value: boolean) {
  if (!drawingPanelActive(origin) || drawingCanvas.ratioRequired.value) return
  const shape = drawingMenuShape.value
  if (shape) shapeAction(SHEET_SHAPE_COMMANDS.update, { patch: sheetShapeRatioPatch(shape, value) }, origin)
  else drawingCanvas.panelRatio.value = value
}
function closeDrawingContextMenu(): void {
  const focused = document.activeElement, session = drawingUiSession.value
  drawingContextOpen.value = false
  void nextTick(() => { session?.retire() })
  if (!(focused instanceof Element) || !focused.closest('.' + drawingContextPopupClass)) return
  void nextTick(() => {
    if (drawingPanel.value || drawingContextOpen.value || drawingFloatingMenu.value || drawingUiSession.value !== session || !session?.canRestoreFocus()) return
    const current = document.activeElement
    if (current === document.body || current instanceof Element && current.closest('.' + drawingContextPopupClass)) focus()
  })
}
function openDrawingContextMenu(position: { x: number; y: number }): void {
  const session = captureDrawingUi()
  if (!session.current()) return
  drawingUiSession.value?.retire(); drawingUiSession.value = session
  drawingFloatingMenu.value = undefined; drawingContextPosition.value = position; drawingContextOpen.value = true
}
function openDrawingContextAfterSelection(position: { x: number; y: number }, origin: SheetDrawingUiSession, selection: readonly SheetDrawingRef[], imageIds?: readonly string[]): void {
  const expected = JSON.stringify(selection.map(ref => [ref.kind, ref.id]).sort())
  void nextTick(() => {
    if (origin.targetCurrent() && JSON.stringify((props.selectedDrawingRefs ?? []).map(ref => [ref.kind, ref.id]).sort()) === expected
      && (imageIds === undefined || JSON.stringify(imageSelectionIds.value) === JSON.stringify(imageIds)))
      openDrawingContextMenu(position)
  })
}
function onDrawingFloatingOpen(kind: DrawingFloatingMenu, open: boolean): void {
  if (open) {
    const session = captureDrawingUi()
    if (!session.current()) return
    drawingUiSession.value?.retire(); drawingUiSession.value = session
    drawingContextOpen.value = false; drawingFloatingMenu.value = kind
  } else if (drawingFloatingMenu.value === kind) {
    const session = drawingUiSession.value
    drawingFloatingMenu.value = undefined; void nextTick(() => { session?.retire() })
  }
}
function onDrawingContextOpenChange(open: boolean): void {
  if (open) openDrawingContextMenu(drawingContextPosition.value)
  else closeDrawingContextMenu()
}
function onDrawingContextKeydown(event: KeyboardEvent): void {
  if (!drawingContextOpen.value || event.defaultPrevented || event.key !== 'Escape' || event.isComposing || event.keyCode === 229) return
  event.preventDefault(); event.stopPropagation(); closeDrawingContextMenu()
}
const drawingContextPopup = (node: VNode) => h('div', { onKeydownCapture: onDrawingContextKeydown }, [node])
const drawingGroupMenu = computed(() => { const session = drawingUiSession.value; return { items: DRAWING_GROUP_MENU.items.map(item => ({ key: item.contentCommandId, label: item.label,
  disabled: item.action === 'group' ? !drawingCanvas.canGroup.value : !drawingCanvas.canUngroup.value })),
  onClick: ({ key }: { key: string | number }) => { if (session) chooseDrawingMenu(String(key), session) } } })
const drawingArrangeMenu = computed(() => { const session = drawingUiSession.value; return { items: DRAWING_ARRANGE_MENU.items.map(item => ({ key: item.action, label: item.label, disabled: !drawingCanvas.editable.value })),
  onClick: ({ key }: { key: string | number }) => { if (session) chooseDrawingMenu('arrange:' + key, session) } } })
const drawingAlignEnabled = computed(() => drawingCanvas.transformable.value && (props.selectedDrawingRefs?.length ?? 0) > 1)
const drawingAlignMenu = computed(() => { const session = drawingUiSession.value; return { items: DRAWING_ALIGN_MENU.items.map(item => ({ key: 'align:' + item.alignType, label: item.label, disabled: !drawingAlignEnabled.value })),
  onClick: ({ key }: { key: string | number }) => { if (session) chooseDrawingMenu(String(key), session) } } })
const drawingMenuSlicer = computed(() => {
  const refs = props.selectedDrawingRefs ?? [], ref = refs.length === 1 ? refs[0] : undefined
  if (!ref || (ref.kind !== 'slicer' && ref.kind !== 'timeline')) return undefined
  return props.slicers?.find(control => control.model.id === ref.id && control.model.type === ref.kind)?.model
})
const drawingMenuShape = computed(() => {
  const refs = props.selectedDrawingRefs ?? [], ref = refs.length === 1 ? refs[0] : undefined
  return ref?.kind === 'shape' ? props.sheet.shapes?.find(shape => shape.id === ref.id) : undefined
})
const drawingMenuImages = computed(() => imageSelectionIds.value.length > 0
  && (!props.selectedDrawingRefs?.length || props.selectedDrawingRefs.every(ref => ref.kind === 'image')))
function shapeAction(id: string, extra: Record<string, unknown> = {}, session = captureDrawingUi()): void {
  const shapeId = typeof extra.shapeId === 'string' ? extra.shapeId : drawingMenuShape.value?.id
  if (!session.current() || !shapeId || !canEditWorksheetProtection(props.sheet, session.userId)) return
  emit('context-command', id, { ...drawingSessionInput(session), shapeId,
    expectedSelection: typeof extra.shapeId === 'string' ? [{ kind: 'shape', id: shapeId }] : session.selection, ...extra })
}
function drawingSessionInput(session: SheetDrawingUiSession) {
  return { sheetId: session.sheetId, expectedRevision: session.revision, expectedHistoryGeneration: session.historyGeneration,
    ...(session.unitId ? { unitId: session.unitId, host: { unitId: session.unitId, sheetId: session.sheetId } } : {}) }
}
function imageAction(id: string, extra: Record<string, unknown> = {}, session = captureDrawingUi()): void {
  if (!session.current() || !session.imageIds.length || id !== SHEET_IMAGE_COMMANDS.save && !imageCanvas.selectedEditable.value) return
  const imageId = session.imageIds.at(-1)!, input = { ...drawingSessionInput(session), imageId, imageIds: session.imageIds, ...extra }
  if (id === SHEET_IMAGE_COMMANDS.edit) emit('edit-image', imageId, undefined, undefined, input)
  else if (id === SHEET_IMAGE_COMMANDS.save) emit('save-image', imageId, input)
  else if (id === SHEET_IMAGE_COMMANDS.cropAuto && imageCanvas.isCropping.value) emit('image-command', id, { ...input, isAuto: true })
  else emit('image-command', id, input)
}
const oleEditorLabel = (shapeId: string) => props.oleEditorLabel?.(shapeId) ?? (props.canEditOleWorkbook?.(shapeId) ? '编辑嵌入工作簿' : undefined)
const selectedOleEditorLabel = computed(() => drawingMenuShape.value ? oleEditorLabel(drawingMenuShape.value.id) : undefined)
function openOleEditor(shapeId: string): void {
  if (props.oleEditorLabel) emit('open-ole-attachment', shapeId)
  else emit('open-ole-workbook', shapeId)
}
const imageTransformMenuItems = computed(() => SHEET_IMAGE_POPUP_ACTIONS.slice(3).map(item => ({
  key: 'image:' + item.key, label: item.label, disabled: !imageCanvas.selectedEditable.value || imageCanvas.isCropping.value,
})))
const drawingContextMenu = computed(() => { const session = drawingUiSession.value; return { selectable: false, items: [
  ...(drawingMenuImages.value ? [
    { key: 'image:properties', label: translate('sheet.image.properties', '图片属性'), disabled: !imageCanvas.selectedEditable.value },
    ...(!multipleImagesSelected.value ? [...imageTransformMenuItems.value, { key: 'image:save', label: translate('sheet.image.save', '保存图片') },
      { key: 'image:crop', label: '裁剪', disabled: !imageCanvas.selectedEditable.value,
        children: SHEET_IMAGE_CROP_PRESETS.map(preset => ({ key: 'image:crop:' + preset.value, label: preset.label, disabled: !imageCanvas.selectedEditable.value })) }] : []),
  ] : []),
  ...(drawingMenuShape.value && readOfficeEmbeddedSheetDrawing(drawingMenuShape.value.metadata)
    ? [{ key: 'shape:open-embedding', label: '打开嵌入文档' }] : []),
  ...(selectedOleEditorLabel.value ? [{ key: 'shape:open-ole-attachment', label: selectedOleEditorLabel.value }] : []),
  ...(drawingMenuShape.value ? [{ key: 'shape:format', label: '设置形状格式', disabled: !drawingCanvas.editable.value },
    ...(!drawingMenuShape.value.shapeData?.connector && !drawingMenuShape.value.shapeData?.formulaBinding ? [{ key: 'shape:text', label: '编辑文字', disabled: !drawingCanvas.editable.value }] : []),
    { key: 'shape:flipH', label: '水平翻转', disabled: !drawingCanvas.editable.value }, { key: 'shape:flipV', label: '垂直翻转', disabled: !drawingCanvas.editable.value }] : []),
  ...(drawingMenuSlicer.value ? [{ key: 'slicer:settings', label: drawingMenuSlicer.value.type === 'timeline' ? '时间线设置' : '切片器设置', disabled: !drawingCanvas.editable.value },
    ...(!drawingMenuSlicer.value.tableId ? [{ key: 'slicer:connections', label: '报表连接', disabled: !drawingCanvas.editable.value }] : [])] : []),
  ...(drawingCanvas.sharedControls.value ? [{ key: 'drawing:properties', label: '绘图属性', disabled: !drawingCanvas.editable.value }] : []),
  { key: 'group', label: '组合', children: drawingGroupMenu.value.items },
  { key: 'arrange', label: '排列', children: DRAWING_ARRANGE_MENU.items.map(item => ({ key: `arrange:${item.action}`, label: item.label, disabled: !drawingCanvas.editable.value })) },
  { key: 'align', label: '对齐', children: drawingAlignMenu.value.items },
  { key: 'remove', label: '删除', danger: true, disabled: !drawingCanvas.editable.value },
], onClick: ({ key }: { key: string | number }) => { if (session) chooseDrawingMenu(String(key), session) } } })
function chooseDrawingMenu(key: string, session = captureDrawingUi()): void {
  if (!session.current()) return
  closeDrawingContextMenu()
  drawingFloatingMenu.value = undefined
  if (key === 'drawing:properties') showDrawingPanel()
  else if (key === 'image:properties' && session.imageIds.length > 0) imageAction(SHEET_IMAGE_COMMANDS.edit, {}, session)
  else if ((key === 'image:flipH' || key === 'image:flipV' || key === 'image:reset') && session.imageIds.length === 1) {
    imageCanvas.applyPopupTransform(session.imageIds[0]!, key === 'image:flipH' ? 'flipH' : key === 'image:flipV' ? 'flipV' : 'reset')
  }
  else if (key === 'image:save' && session.imageIds.length === 1) imageAction(SHEET_IMAGE_COMMANDS.save, {}, session)
  else if (key.startsWith('image:crop:') && session.imageIds.length === 1) {
    const preset = SHEET_IMAGE_CROP_PRESETS.find(preset => 'image:crop:' + preset.value === key)
    if (preset) imageAction(SHEET_IMAGE_COMMANDS.cropAuto, { cropType: preset.value }, session)
  }
  else if (key === 'shape:open-embedding' && drawingMenuShape.value) emit('open-embedding', drawingMenuShape.value.id)
  else if (key === 'shape:open-ole-attachment' && drawingMenuShape.value) openOleEditor(drawingMenuShape.value.id)
  else if (key === 'shape:format') shapeAction(SHEET_SHAPE_COMMANDS.format, {}, session)
  else if (key === 'shape:text') shapeAction(SHEET_SHAPE_COMMANDS.editText, {}, session)
  else if (key === 'shape:flipH') shapeAction(SHEET_SHAPE_COMMANDS.flip, { flipH: true }, session)
  else if (key === 'shape:flipV') shapeAction(SHEET_SHAPE_COMMANDS.flip, { flipV: true }, session)
  else if (key === 'slicer:settings' && drawingMenuSlicer.value && drawingCanvas.editable.value) emit('slicer-settings', drawingMenuSlicer.value.id)
  else if (key === 'slicer:connections' && drawingMenuSlicer.value && !drawingMenuSlicer.value.tableId && drawingCanvas.editable.value) emit('slicer-connections', drawingMenuSlicer.value.id)
  else if (key === 'remove') drawingCanvas.run('sheet.command.remove-sheet-drawings')
  else if (key === SHEET_DRAWING_GROUP_COMMAND_IDS.group && drawingCanvas.canGroup.value) drawingCanvas.run(key)
  else if (key === SHEET_DRAWING_GROUP_COMMAND_IDS.ungroup && drawingCanvas.canUngroup.value) drawingCanvas.run(key)
  else if (key.startsWith('arrange:')) {
    const item = DRAWING_ARRANGE_MENU.items.find(item => `arrange:${item.action}` === key)
    if (item) drawingCanvas.run(SHEET_DRAWING_GROUP_COMMAND_IDS.arrange, { arrangeType: item.action })
  } else if (key.startsWith('align:') && drawingAlignEnabled.value) {
    const item = DRAWING_ALIGN_MENU.items.find(item => `align:${item.alignType}` === key)
    if (item) drawingCanvas.run(SHEET_DRAWING_GROUP_COMMAND_IDS.align, { alignType: item.alignType })
  }
}
watch([() => props.workbookOwner, () => props.workbookId, () => props.sheet.id, () => props.currentUserId, () => props.workbookHistoryGeneration], () => {
  closeDrawingPanel(undefined, false); drawingCanvas.panelRatio.value = false
  drawingUiLifetime++; drawingUiSession.value?.retire(); drawingContextOpen.value = false; drawingFloatingMenu.value = undefined
}, { flush: 'sync' })
watch([() => props.sheet, () => props.workbookRevision, () => JSON.stringify(props.selectedDrawingRefs ?? []), () => JSON.stringify(imageSelectionIds.value),
  () => props.imageInteractionBlocked, () => props.formatPainter, () => props.editingKey, () => props.readOnly, composing, smartArtCanvas.composing, viewport], () => {
  drawingUiSession.value?.retire(); drawingContextOpen.value = false; drawingFloatingMenu.value = undefined
}, { flush: 'sync' })
watch([() => props.sheet, () => props.workbookRevision, () => JSON.stringify(props.selectedDrawingRefs ?? []),
  () => JSON.stringify(imageSelectionIds.value), drawingCanvas.editable, () => drawingCanvas.frame.value && JSON.stringify(drawingCanvas.frame.value),
  smartArtCanvas.composing], () => {
  const origin = drawingPanel.value
  if (!origin) return
  // One command can publish a new revision followed by the corresponding
  // view projection. Both transitions need a fresh session for the same selection.
  const retain = origin.canRestoreFocus() && drawingCanvas.editable.value && drawingCanvas.sharedControls.value
    && origin.revision !== undefined && (props.workbookRevision === origin.revision + 1
      || props.workbookRevision === origin.revision && !!props.workbookOwner)
  closeDrawingPanel(origin, false)
  if (retain) showDrawingPanel()
}, { flush: 'post' })
const imageArrangeMenu = computed(() => { const session = drawingUiSession.value; return { items: [{ key: '0', label: '上移一层' }, { key: '1', label: '下移一层' },
  { key: '2', label: '置于顶层' }, { key: '3', label: '置于底层' }], onClick: (info: { key: string | number }) => {
  const arrangeType = Number(info.key)
  if (!session?.current() || ![0, 1, 2, 3].includes(arrangeType)) return
  imageAction(SHEET_IMAGE_COMMANDS.arrange, { drawingIds: session.imageIds, arrangeType }, session)
  drawingFloatingMenu.value = undefined; session.retire()
} } })
const compactImagePopup = computed(() => drawingMenuImages.value && !multipleImagesSelected.value && !imageCanvas.isCropping.value)
const imagePopupMenu = computed(() => {
  const session = drawingUiSession.value, disabled = !imageCanvas.selectedEditable.value
  const items = SHEET_IMAGE_POPUP_ACTIONS.map(action => ({ ...action, disabled }))
  return { selectable: false, items: [...items, { type: 'divider' as const }, { key: 'save', label: translate('sheet.image.save', '保存图片') },
    { key: 'arrange', label: '排列', disabled, children: imageArrangeMenu.value.items.map(item => ({ ...item, key: 'layer:' + item.key })) }],
    onClick: ({ key }: { key: string | number }) => {
      if (!session?.current() || session.imageIds.length !== 1 || !compactImagePopup.value || imageCanvas.hasGesture()) return
      const id = session.imageIds[0]!
      if (key === 'edit') imageAction(SHEET_IMAGE_COMMANDS.edit, {}, session)
      else if (key === 'remove') imageAction(SHEET_IMAGE_COMMANDS.remove, {}, session)
      else if (key === 'crop') imageAction(SHEET_IMAGE_COMMANDS.cropOpen, {}, session)
      else if (key === 'save') imageAction(SHEET_IMAGE_COMMANDS.save, {}, session)
      else if (key === 'flipH' || key === 'flipV' || key === 'reset') imageCanvas.applyPopupTransform(id, key)
      else if (typeof key === 'string' && /^layer:[0-3]$/u.test(key)) {
        imageAction(SHEET_IMAGE_COMMANDS.arrange, { drawingIds: session.imageIds, arrangeType: Number(key.slice(6)) }, session)
      } else return
      drawingFloatingMenu.value = undefined; session.retire()
      if (key !== 'edit' && key !== 'save') void nextTick(() => {
        if (session.canRestoreFocus() && !drawingFloatingMenu.value && !drawingContextOpen.value) focus()
      })
    } }
})
watch(() => imageCanvas.menuPosition.value, position => {
  if (!position && drawingFloatingMenu.value === 'image-popup') {
    drawingUiSession.value?.retire(); drawingFloatingMenu.value = undefined
  }
})
const imageCropMenu = computed(() => { const session = drawingUiSession.value; return {
  selectable: true, selectedKeys: imageCanvas.cropPreset.value ? [imageCanvas.cropPreset.value.value] : [],
  items: SHEET_IMAGE_CROP_PRESETS.map(preset => ({ key: preset.value, label: preset.label })),
  onClick: (info: { key: string | number }) => {
    if (!session?.current() || session.imageIds.length !== 1) return
    const preset = SHEET_IMAGE_CROP_PRESETS.find(preset => preset.value === String(info.key))
    if (!preset) return
    imageAction(SHEET_IMAGE_COMMANDS.cropAuto, { cropType: preset.value }, session)
    drawingFloatingMenu.value = undefined; session.retire()
  } } })
const imageAlignMenu = computed(() => { const session = drawingUiSession.value; return { items: SHEET_IMAGE_ALIGN_PRESETS.map(preset => ({ key: preset.value, label: preset.label })),
  onClick: (info: { key: string | number }) => {
    const preset = SHEET_IMAGE_ALIGN_PRESETS.find(preset => preset.value === String(info.key))
    if (!preset || !session?.current() || session.imageIds.length < 2) return
    imageAction(SHEET_IMAGE_ALIGN_OPERATIONS.align, { alignType: preset.value }, session)
    drawingFloatingMenu.value = undefined; session.retire()
  } } })
const surfaceError = ref('')
const contextMenuOpen = ref(false)
const contextMenuHit = ref<GridHit | null>(null)
const contextMenuPosition = ref({ x: 0, y: 0 })
const contextMenuContext = computed(() => contextMenuOpen.value && contextMenuHit.value ? createSheetContextMenuContext(contextMenuHit.value) : undefined)
const contextSelection = computed(() => {
  const ranges = props.selectedRanges ?? []
  return ranges[props.activeRangeIndex ?? ranges.length - 1] ?? ranges.at(-1)
})
import { sheetRowHeight as menuRowHeight, sheetColumnWidth as menuColumnWidth } from '../../domain/sheet-axis.ts'
function createSheetContextMenuContext(hit: GridHit): SheetContextMenuContext {
  const userId = props.currentUserId ?? 'local-user'
  const selectedRanges = props.selectedRanges ?? []
  const selection = contextSelection.value
  const inside = selectedRanges.some(range => hit.kind === 'cell' ? hit.row >= range.startRow && hit.row <= range.endRow && hit.column >= range.startColumn && hit.column <= range.endColumn
    : hit.kind === SheetAxes.Row ? range.startColumn === 0 && range.endColumn === props.sheet.columnCount - 1 && hit.row >= range.startRow && hit.row <= range.endRow
      : hit.kind === SheetAxes.Column && range.startRow === 0 && range.endRow === props.sheet.rowCount - 1 && hit.column >= range.startColumn && hit.column <= range.endColumn)
  const ranges: CellRange[] = inside ? selectedRanges.map(range => ({ startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn }))
    : [hit.kind === 'cell' ? { startRow: hit.row, endRow: hit.row, startCol: hit.column, endCol: hit.column }
      : hit.kind === SheetAxes.Row ? { startRow: hit.row, endRow: hit.row, startCol: 0, endCol: props.sheet.columnCount - 1 }
        : hit.kind === SheetAxes.Column ? { startRow: 0, endRow: props.sheet.rowCount - 1, startCol: hit.column, endCol: hit.column }
          : { startRow: 0, endRow: props.sheet.rowCount - 1, startCol: 0, endCol: props.sheet.columnCount - 1 }]
  const merge = hit.kind === 'cell' ? geometry.value.mergeAt(hit.row, hit.column) : undefined
  const imagePosition = hit.kind === 'cell' ? { row: merge?.startRow ?? hit.row, column: merge?.startColumn ?? hit.column } : undefined
  const noteKey = imagePosition && cellAddress(imagePosition.row, imagePosition.column)
  // Inserting uses the selection start. Opening uses the actual cell under the pointer.
  const insertKey = inside && selection ? cellAddress(selection.startRow, selection.startColumn) : noteKey
  const linkAccess = insertKey && props.hyperlinkAccess?.(insertKey)
  const canReadLink = noteKey && (!props.hyperlinkAccess || (noteKey === insertKey ? !!linkAccess : !!props.hyperlinkAccess(noteKey)))
  const notes = noteKey ? cellNotesByAddress.value.get(noteKey) : undefined, threads = noteKey ? cellThreadsByAddress.value.get(noteKey) : undefined
  const anchorNote = notes?.find(item => item.row === imagePosition?.row && item.col === imagePosition?.column)
  const note = anchorNote ?? notes?.[0], thread = threads?.[0]
  const anchorHasThread = threads?.some(item => item.row === imagePosition?.row && item.col === imagePosition?.column)
  const commentsVisible = !!imagePosition && canViewCellNote(imagePosition.row, imagePosition.column)
  const noteEditable = commentsVisible && imagePosition && !props.readOnly && !props.editingKey && !composing.value && !nativeSheetRestriction(props.sheet.nativeProtection ?? undefined, 'objects')
    && canEditWorksheetProtection(props.sheet, userId) && canEditProtectedRanges(props.sheet, [{
      startRow: imagePosition.row, endRow: merge?.endRow ?? imagePosition.row, startCol: imagePosition.column, endCol: merge?.endColumn ?? imagePosition.column,
    }], userId)
  const imageCell = imagePosition ? props.sheet.cells[cellAddress(imagePosition.row, imagePosition.column)] : undefined
  const image = imagePosition ? effectiveFormulaImage(imageCell, formulaImageCellId(props.sheet.id, imagePosition.row, imagePosition.column)) : undefined
  const imageRanges = Object.entries(props.sheet.cells).flatMap(([key, cell]) => {
    const point = (cell.image || readFormulaPresentation(cell)?.kind === 'image') && parseAddress(key)
    return point && ranges.some(range => point.row >= range.startRow && point.row <= range.endRow && point.column >= range.startCol && point.column <= range.endCol)
      ? [{ startRow: point.row, endRow: point.row, startCol: point.column, endCol: point.column }] : []
  })
  const structure = { sheetId: props.sheet.id, rowCount: props.sheet.rowCount, columnCount: props.sheet.columnCount, selectedRanges }
  const rowRanges = sheetContextStructureTarget(hit, structure, 'row').params.ranges
  const columnRanges = sheetContextStructureTarget(hit, structure, 'column').params.ranges
  const canEditSheet = !props.readOnly && canEditWorksheetProtection(props.sheet, userId)
  const pivotSource = inside ? ranges.at(-1)! : merge ? { startRow: merge.startRow, endRow: merge.endRow,
    startCol: merge.startColumn, endCol: merge.endColumn } : ranges[0]!
  const pivotTableInsert = props.pivotTableSelectorAvailable === undefined || !props.workbookId || hit.kind !== 'cell' && hit.kind !== SheetAxes.Column ? undefined : {
    disabled: !props.pivotTableSelectorAvailable || !canEditSheet || !!props.editingKey || composing.value
      || !canViewWorksheetProtection(props.sheet, userId) || !canViewProtectedRanges(props.sheet, [pivotSource], userId),
    input: { unitId: props.workbookId, sheetId: props.sheet.id, expectedRevision: props.workbookRevision,
      expectedHistoryGeneration: props.workbookHistoryGeneration, expectedUserId: userId,
      ...(inside ? {} : { sourceRange: pivotSource }) },
  }
  const tableRange = ranges.length === 1 ? ranges[0] : undefined
  const table = hit.kind === 'cell' && tableRange && props.workbookId ? props.filterTables?.find(table => table.sheetId === props.sheet.id
    && tableRange.startRow >= table.range.startRow && tableRange.endRow <= table.range.endRow
    && tableRange.startCol >= table.range.startCol && tableRange.endCol <= table.range.endCol) : undefined
  const tableEditable = !!table && canEditSheet && !props.filterHeaderBlocked && !composing.value
    && canViewWorksheetProtection(props.sheet, userId) && canViewProtectedRanges(props.sheet, [table.range], userId) && canEditProtectedRanges(props.sheet, [table.range], userId)
  function canStructureAxis(axis: SheetAxis): boolean {
    const first = (axis === SheetAxes.Row ? rowRanges : columnRanges)[0]
    if (!first || !canEditSheet) return false
    return canEditProtectedRanges(props.sheet, [axis === SheetAxes.Row ? { ...first, endRow: MAX_SHEET_ROWS - 1 } : { ...first, endCol: MAX_SHEET_COLUMNS - 1 }], userId)
  }
  const primary = hit.kind === 'cell' ? hit.key : props.selectedKey
  const sparkline = hit.kind === 'cell' || hit.kind === SheetAxes.Row || hit.kind === SheetAxes.Column
    ? sparklineContextCapability(props.sheet, ranges, primary, userId, props.sparklineSheets) : undefined
  const canConvertText = Object.entries(props.sheet.cells).some(([key, cell]) => {
    const address = parseAddress(key)
    if (!address) return false
    const selected = selectedRanges.length ? selectedRanges.some(range => address.row >= range.startRow && address.row <= range.endRow
      && address.column >= range.startColumn && address.column <= range.endColumn) : key === props.selectedKey
    return selected && Boolean(convertTextToNumber(sheetViewCellAt(props.sheet, address.row, address.column) ?? cell,
      { region: region.value, date1904: props.sheet.date1904 }))
  })
  return { ...structure, readOnly: props.readOnly, canEditView: canEditWorksheetProtection(props.sheet, userId), clipboardCapabilities: props.clipboardCapabilities, canFormat: props.canFormat, canConvertText,
    sort: props.sort, pivotTableInsert,
    axisDimension: hit.kind === SheetAxes.Row || hit.kind === SheetAxes.Column ? {
      size: hit.kind === SheetAxes.Row ? menuRowHeight(props.sheet, inside ? parseAddress(props.selectedKey)?.row ?? hit.row : hit.row)
        : menuColumnWidth(props.sheet, inside ? parseAddress(props.selectedKey)?.column ?? hit.column : hit.column),
      disabled: !canEditSheet || !!props.editingKey || composing.value || !!props.sheet.chartSheet
        || !canEditProtectedRanges(props.sheet, hit.kind === SheetAxes.Row ? rowRanges : columnRanges, userId),
      params: { unitId: props.workbookId, expectedRevision: props.workbookRevision, expectedHistoryGeneration: props.workbookHistoryGeneration,
        expectedUserId: userId, host: 'workbench', ranges },
    } : undefined,
    canClearFormat: !props.readOnly && !props.sheet.chartSheet && !props.editingKey && !composing.value
      && !props.selectedDrawingRefs?.length && !nativeSheetRestriction(props.sheet.nativeProtection ?? undefined, 'formatCells')
      && canEditWorksheetProtection(props.sheet, userId) && canEditProtectedRanges(props.sheet, ranges, userId),
    table: table && props.workbookId ? { target: { unitId: props.workbookId, sheetId: props.sheet.id, tableId: table.id,
      expectedRevision: props.workbookRevision, expectedHistoryGeneration: props.workbookHistoryGeneration, expectedUserId: userId, host: 'workbench' },
      ...table.range, firstDataRow: table.range.startRow + Number(table.showHeaderRow), lastDataRow: table.range.endRow - Number(table.showTotalsRow), canEdit: tableEditable,
      canEditRows: tableEditable && canEditProtectedRanges(props.sheet, [{ ...table.range, startRow: tableRange!.startRow, endRow: MAX_SHEET_ROWS - 1 }], userId),
      canEditColumns: tableEditable && canEditProtectedRanges(props.sheet, [{ ...table.range, startCol: tableRange!.startCol, endCol: MAX_SHEET_COLUMNS - 1 }], userId) } : undefined,
    canDeleteRow: props.sheet.rowCount > 1, canDeleteColumn: props.sheet.columnCount > 1,
    frozen: Boolean(props.sheet.freeze?.rows || props.sheet.freeze?.columns),
    hasHiddenRows: sheetAxisVisibilityTargetHasHidden(props.sheet, 'row', rowRanges),
    hasHiddenColumns: sheetAxisVisibilityTargetHasHidden(props.sheet, 'column', columnRanges),
    hyperlink: noteKey && insertKey && props.hyperlinkLabels ? {
      params: hyperlinkRequest(insertKey), openParams: hyperlinkRequest(noteKey), disabled: !linkAccess || !linkAccess.insert || !!props.editingKey || composing.value,
      addLabel: props.hyperlinkLabels.add, openLabel: props.hyperlinkLabels.open,
    } : undefined,
    hasHyperlink: hit.kind === 'cell' && !!noteKey && !!canReadLink && canReadCellLink(hit) && cellHasUnambiguousLink(noteKey),
    cellNote: commentsVisible && noteKey && (note || noteEditable && !anchorHasThread) ? {
      present: !!note, visible: note?.visible, editable: !!noteEditable && !threads?.some(item => item.row === note?.row && item.col === note?.col),
      locked: props.cellNoteLocks, params: { key: noteKey, unitId: props.workbookId, sheetId: props.sheet.id, expectedRevision: props.workbookRevision,
        expectedHistoryGeneration: props.workbookHistoryGeneration, expectedUserId: userId },
    } : undefined,
    cellThread: commentsVisible && noteKey && (thread || noteEditable && !anchorNote) ? {
      present: !!thread, params: { key: noteKey, sheetId: props.sheet.id, expectedRevision: props.workbookRevision,
        expectedHistoryGeneration: props.workbookHistoryGeneration, expectedUserId: userId },
    } : undefined,
    hasCellImages: imageRanges.length > 0, canSaveCellImages: canViewProtectedRanges(props.sheet, imageRanges, userId),
    contextImage: imagePosition && isSheetCellImageVisible(image) && readFormulaPresentation(imageCell)?.kind !== 'image'
      && canReadCellLink(imagePosition) ? { id: image.id, ...imagePosition } : undefined,
    canShiftHorizontally: Boolean(selection && canEditProtectedRanges(props.sheet, [{ startRow: selection.startRow, endRow: selection.endRow,
      startCol: selection.startColumn, endCol: MAX_SHEET_COLUMNS - 1 }], userId)),
    canShiftVertically: Boolean(selection && ![...(props.sheet.autoFilter?.filteredRows ?? []), ...(props.filterTables ?? [])
      .flatMap(table => table.autoFilter?.filteredRows ?? [])].some(row => row >= selection.startRow && row < (props.sheet.rowCount ?? MAX_SHEET_ROWS))
      && canEditProtectedRanges(props.sheet, [{ startRow: selection.startRow, endRow: MAX_SHEET_ROWS - 1,
      startCol: selection.startColumn, endCol: selection.endColumn }], userId)),
    canStructureRows: canStructureAxis('row'), canStructureColumns: canStructureAxis('column'),
    canVisibilityRows: rowRanges.length > 0 && canEditSheet && canEditProtectedRanges(props.sheet, rowRanges, userId),
    canVisibilityColumns: columnRanges.length > 0 && canEditSheet && canEditProtectedRanges(props.sheet, columnRanges, userId),
    sparkline: sparkline?.visible ? { ranges: ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow,
      startColumn: range.startCol, endColumn: range.endCol, sheetId: props.sheet.id })), primary, canEdit: sparkline.canEdit,
      canDelete: sparkline.canDelete, canDeleteGroup: sparkline.canDeleteGroup, expectedRevision: props.workbookRevision } : undefined,
    outline: hit.kind === SheetAxes.Row || hit.kind === SheetAxes.Column ? { context: { unitId: props.workbookId ?? 'standalone-workbook',
      sheetId: props.sheet.id, sheet: props.sheet, userId, selections: (hit.kind === SheetAxes.Row ? rowRanges : columnRanges).map(range => ({
        ...range, rangeType: hit.kind === SheetAxes.Row ? 1 as const : 2 as const })) }, owner: outlineOwner() } : undefined,
  }
}
function openTableSettings(params: unknown): boolean {
  return !disposed && active && !props.readOnly && !!canvasTableControls.value?.openSettings(params)
}
function runCanvasContextCommand(commandId: string, params?: unknown) {
  if (commandId === OPEN_SHEET_TABLE_SETTINGS_OPERATION && canvasTableControls.value) {
    openTableSettings(params)
    return
  }
  emit('context-command', commandId, params)
}
function featureSearchContext(): RibbonGroup[] {
  if (!active || disposed) return []
  const position = parseAddress(props.selectedKey)
  if (!position) return []
  const hit = sheetContextMenuSelectionHit({ kind: 'cell', key: props.selectedKey, ...position }, contextSelection.value, props.sheet)
  return sheetContextMenuFeatureSearchContext(hit, createSheetContextMenuContext(hit), translate)
}
// Runtime only, matching the sheet scroll manager: keep a logical offset in
// sheet units, so zoom does not make the visible grid jump to the selection.
const sheetViews = new Map<string, { left: number; top: number }>()
const sheetViewKey = computed(() => JSON.stringify([props.workbookId, props.sheet.id]))
let viewportRestorePending = false, viewportRestoreRequest = 0
let viewportReveal: { view: string; address: string; range?: GridRange } | undefined
let pendingScroll: Pick<GridViewport, 'scrollLeft' | 'scrollTop'> | undefined
let wheelRemainderX = 0, wheelRemainderY = 0
let lastRenderedScene: ReturnType<typeof composeSpreadsheetScene> | undefined
let surface: RenderSurface | undefined, observer: ResizeObserver | undefined, frame = 0, disposed = false, active = true, dragging = false
let dprQuery: MediaQueryList | undefined
let fillDrag: { source: GridRange; context: SheetFillGestureContext; startPosition: { x: number; y: number }; moved: boolean; target?: { row: number; column: number } } | undefined
let pendingFillPress: { pointerId: number; source: GridRange; origin: SheetFillGestureContext; startPosition: { x: number; y: number }; position: { x: number; y: number } } | undefined
let selectionPress: { pointerId: number; sheetId: string; painter: boolean; picture?: CellGalleryTarget } | undefined
let dragScrollState: SheetDragScrollState | undefined
type FormulaReferenceHit = Extract<GridHit, { kind: 'row' | 'column' | 'cell' }>
let formulaReferencePress: { owner: string; start: FormulaReferenceHit; append: boolean } | undefined
let lastReferencePickAt = -Infinity
let headerSelectionDrag: { axis: SheetAxis } | undefined
let gesturePointerId: number | undefined
let richTextPress: { pointerId: number; sessionId?: string; sheetId: string; key: string; value: string; anchor: number } | undefined
let richTextPointer: { x: number; y: number } | undefined
let richTextScrollFrame = 0, richTextScrollTime: number | undefined
let editorAffinityOffset: number | undefined
let preferredEditorX: number | undefined
let painterDoubleClickUntil = 0
let slicerPress: { hit: SlicerCanvasHit; start: SlicerCanvasHit; gesture: SlicerCanvasGesture;
  pane?: { frozenX: boolean; frozenY: boolean } } | undefined
const slicerAnchor = new Map<string, number>()
const multiSelect = ref(new Set<string>())
let lastPointer: { x: number; y: number } | undefined
let lastSelectionDragKey: string | undefined
let swappingEditor = false, editorHasPendingFocus = false, editorFocusRequest = 0, editorSwapRequest = 0
function queueRender(): void {
  if (active && !disposed && !document.hidden && !frame) frame = requestAnimationFrame(drawFrame)
}
function drawFrame(): void {
  const scheduled = frame
  if (!applyPendingScroll()) { draw(); return }
  // Apply the viewport before Vue updates its overlays and paint after that
  // microtask in the same frame. Keep ownership until those updates settle.
  void nextTick(() => { if (frame === scheduled) draw() })
}
function onFontsChanged(): void { fontRevision.value++; queueRender() }
function currentFillRanges(): GridRange[] {
  const ranges = props.selectedRanges ?? [], current = ranges[resolveActiveSelectionIndex(ranges.length, props.activeRangeIndex)]
  return current ? [current] : []
}
function renderOverlayFrame(): void {
  if (pendingScroll) { queueRender(); return }
  if (frame) cancelAnimationFrame(frame)
  draw()
}
function draw() {
  frame = 0
  if (disposed || !active || document.hidden || !surface) return
  const copying = (!!props.copyRange && !props.editingKey || props.formatPainter?.sourceSheetId === props.sheet.id) && !reducedMotion.value && !document.hidden
  if (copying) copyDashOffset.value = nextSheetCopyDashOffset(copyDashOffset.value)
  const rendered = scene.value
  surface.render(rendered)
  lastRenderedScene = rendered
  if (viewport.value.width > 0 && viewport.value.height > 0) root.value?.dispatchEvent(new CustomEvent('office-canvas-rendered', { bubbles: true }))
  if ((dragging || fillDrag?.moved || headerDrag.value?.moved || headerSelectionDrag || formulaReferencePress) && lastPointer && scroller.value) {
    const referenceAxis = formulaReferencePress?.start.kind
    const fillAxis = fillPreview.value && fillDrag ? fillPreview.value.startRow !== fillDrag.source.startRow || fillPreview.value.endRow !== fillDrag.source.endRow
      ? SheetAxes.Row : SheetAxes.Column : undefined
    const axis = referenceAxis === SheetAxes.Row || referenceAxis === SheetAxes.Column ? referenceAxis : headerDrag.value?.axis ?? headerSelectionDrag?.axis ?? fillAxis
    const scroll = stepSheetDragScroll(geometry.value, viewport.value, lastPointer,
      dragScrollState ?? createSheetDragScrollState(geometry.value, viewport.value, lastPointer), {
        mode: headerDrag.value ? 'header-move' : headerSelectionDrag || referenceAxis === SheetAxes.Row || referenceAxis === SheetAxes.Column
          ? 'header-selection' : fillDrag ? 'fill' : 'selection', axis,
      })
    dragScrollState = scroll.state
    if (scroll.dx || scroll.dy || scroll.resetLeft || scroll.resetTop) {
      const oldLeft = scroller.value.scrollLeft, oldTop = scroller.value.scrollTop
      if (scroll.resetLeft) scroller.value.scrollLeft = 0
      if (scroll.resetTop) scroller.value.scrollTop = 0
      scroller.value.scrollBy(scroll.dx, scroll.dy)
      if (oldLeft !== scroller.value.scrollLeft || oldTop !== scroller.value.scrollTop) {
        syncScrollViewport()
        if (formulaReferencePress) updateFormulaReferenceDrag(lastPointer)
        else if (fillDrag) updateFillDragTarget(lastPointer)
        else if (axis) updateHeaderGesture(lastPointer)
        else {
          const hit = geometry.value.hitTest(Math.max(geometry.value.headerWidth + 1, Math.min(viewport.value.width - 1, lastPointer.x)), Math.max(geometry.value.headerHeight + 1, Math.min(viewport.value.height - 1, lastPointer.y)), viewport.value)
          if (hit?.kind === 'cell') extendPointerSelection(hit.key)
        }
        queueRender()
      }
    }
  }
  if (copying) queueRender()
}
function resize() {
  if (!active || !scroller.value || viewportRestorePending) return
  const width = scroller.value.clientWidth, height = scroller.value.clientHeight
  pendingScroll = undefined
  if (width !== viewport.value.width || height !== viewport.value.height
    || scroller.value.scrollLeft !== viewport.value.scrollLeft || scroller.value.scrollTop !== viewport.value.scrollTop) {
    viewport.value = { ...viewport.value, width, height, scrollLeft: scroller.value.scrollLeft, scrollTop: scroller.value.scrollTop }
  }
  surface?.resize(width, height, window.devicePixelRatio || 1)
  queueRender()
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
function onScroll() {
  // KeepAlive detaches the DOM and can reset its native scroll offsets. Those
  // inactive events must not replace the worksheet's last visible viewport.
  if (!active || !scroller.value || viewportRestorePending) return
  const { scrollLeft, scrollTop } = scroller.value
  const previous = pendingScroll ?? viewport.value
  if (scrollLeft === previous.scrollLeft && scrollTop === previous.scrollTop) return
  pendingScroll = { scrollLeft, scrollTop }
  rememberViewport(scrollLeft, scrollTop)
  queueRender()
}
function applyPendingScroll(): boolean {
  const scroll = pendingScroll
  if (!scroll) return false
  pendingScroll = undefined
  const view = viewport.value
  if (scroll.scrollLeft === view.scrollLeft && scroll.scrollTop === view.scrollTop) return false
  viewport.value = { ...view, ...scroll }
  return true
}
function syncScrollViewport(): void {
  onScroll()
  applyPendingScroll()
}
function restoreScrollPosition(left: number, top: number): boolean {
  const scroll = scroller.value, zoom = props.zoom / 100
  if (!active || disposed || !scroll?.isConnected || ![left, top, zoom].every(Number.isFinite) || zoom <= 0) return false
  // The restored view owns these offsets. A queued sheet/zoom restoration must
  // not reinterpret them using the preview sheet's previous zoom ratio.
  viewportRestoreRequest++; viewportRestorePending = false; viewportReveal = undefined
  pendingScroll = undefined; wheelRemainderX = wheelRemainderY = 0
  scroll.scrollLeft = Math.max(0, left); scroll.scrollTop = Math.max(0, top)
  viewport.value = { ...viewport.value, zoom, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop }
  rememberViewport(scroll.scrollLeft, scroll.scrollTop)
  resize()
  return true
}
function rememberViewport(left: number, top: number) {
  const zoom = viewport.value.zoom
  if (zoom > 0) sheetViews.set(sheetViewKey.value, { left: left / zoom, top: top / zoom })
}
function restoreViewport() {
  if (!active || !scroller.value) return
  const view = sheetViews.get(sheetViewKey.value), zoom = props.zoom / 100
  viewport.value = { ...viewport.value, zoom }
  scroller.value.scrollLeft = (view?.left ?? 0) * zoom
  scroller.value.scrollTop = (view?.top ?? 0) * zoom
  resize()
  rememberViewport(scroller.value.scrollLeft, scroller.value.scrollTop)
}
function scheduleViewportRestore() {
  const request = ++viewportRestoreRequest
  viewportRestorePending = true
  pendingScroll = undefined
  wheelRemainderX = wheelRemainderY = 0
  void nextTick(() => {
    if (request !== viewportRestoreRequest) return
    viewportRestorePending = false
    restoreViewport()
    const reveal = viewportReveal
    viewportReveal = undefined
    if (active && reveal?.view === sheetViewKey.value) ensureVisible(reveal.address, reveal.range)
  })
}
function point(event: MouseEvent) { return officeEmbedClientPoint(root.value!, event.clientX, event.clientY) }

function scrollEmbeddedHost(value: { deltaX: number; deltaY: number; deltaMode: number }): void {
  if (!active || disposed || !scroller.value) return
  const scaleX = value.deltaMode === 1 ? 24 : value.deltaMode === 2 ? viewport.value.width : 1
  const scaleY = value.deltaMode === 1 ? 24 : value.deltaMode === 2 ? viewport.value.height : 1
  scroller.value.scrollBy(value.deltaX * scaleX, value.deltaY * scaleY)
  onScroll()
}

interface CellLinkHit extends SheetHyperlinkHit { group: SheetHyperlinkHit[]; end?: number }
const hyperlinkEditorAnchor = computed(() => props.hyperlinkEditor && sheetHyperlinkAnchor(geometry.value, viewport.value,
  props.hyperlinkEditor.span ? scene.value.hyperlinkHits : [], props.hyperlinkEditor))
function captureLinkSelection(key: string, start: number, end: number) {
  const text = richTextEditorScene.value, point = parseAddress(key)
  if (!point || !text || props.editingKey !== key || composing.value) return
  return sheetLinkSelectionAnchor(text, start, end, geometry.value.cellRect(point.row, point.column, viewport.value), viewport.value.zoom)
}
function hyperlinkRequest(key: string): SheetHyperlinkRequest {
  return { key, unitId: props.workbookId, sheetId: props.sheet.id, expectedUserId: props.currentUserId ?? 'local-user',
    expectedRevision: props.workbookRevision, expectedHistoryGeneration: props.workbookHistoryGeneration }
}
const hyperlinkHover = shallowRef<(CellLinkHit & { request: SheetHyperlinkRequest })>()
const hyperlinkPreviewAnchor = computed(() => {
  const hit = hyperlinkHover.value
  if (!hit || props.hyperlinkEditor) return
  return sheetHyperlinkAnchor(geometry.value, viewport.value, scene.value.hyperlinkHits, { key: hit.key,
    span: hit.offset !== undefined && hit.end !== undefined ? { start: hit.offset, end: hit.end, linkId: hit.linkId } : undefined })
})
const hyperlinkPreviewItems = computed(() => {
  const hit = hyperlinkHover.value
  if (!hit || !hyperlinkPreviewAnchor.value) return []
  return hit.group.flatMap(link => {
    const access = props.hyperlinkAccess ? props.hyperlinkAccess(link.key, link.target)
      : { valid: true, open: true, copy: false, insert: false, remove: false }
    return access ? [{ link, access: props.readOnly || link.pictureId && props.pictureHyperlinkCommands !== 'edit' ? { ...access, insert: false, remove: false } : access }] : []
  })
})
let pendingHyperlink: CellLinkHit | undefined
let hyperlinkTimer: ReturnType<typeof setTimeout> | undefined
function keepHyperlinkPopup(): void {
  clearTimeout(hyperlinkTimer)
  hyperlinkTimer = undefined
  pendingHyperlink = undefined
}
function dismissHyperlinkPopup(): void {
  keepHyperlinkPopup()
  hyperlinkHover.value = undefined
}
function hideHyperlinkPopupSoon(): void {
  if (!pendingHyperlink && (!hyperlinkHover.value || hyperlinkTimer !== undefined)) return
  keepHyperlinkPopup()
  if (hyperlinkHover.value) hyperlinkTimer = setTimeout(dismissHyperlinkPopup, 200)
}
function scheduleHyperlinkPopup(hit: CellLinkHit): void {
  const same = (item?: CellLinkHit) => !!item && item.key === hit.key && item.offset === hit.offset && item.linkId === hit.linkId
    && item.pictureId === hit.pictureId && item.target === hit.target && item.tooltip === hit.tooltip && item.display === hit.display
  if (same(hyperlinkHover.value)) { keepHyperlinkPopup(); return }
  if (same(pendingHyperlink)) return
  dismissHyperlinkPopup()
  pendingHyperlink = hit
  const request = hyperlinkRequest(hit.key)
  hyperlinkTimer = setTimeout(() => {
    keepHyperlinkPopup()
    const point = parseAddress(hit.key)
    if (point && active && !disposed && !document.hidden && !props.hyperlinkEditor && !contextMenuOpen.value && !props.editingKey && !props.formatPainter
      && !composing.value && canReadCellLink(point)) hyperlinkHover.value = { ...hit, request }
  }, 200)
}
function hyperlinkAction(action: 'open' | 'copy' | 'edit' | 'remove' | 'dismiss', hit?: SheetHyperlinkHit): void {
  const request = hyperlinkHover.value?.request, access = hyperlinkPreviewItems.value.find(item => item.link === hit)?.access
  dismissHyperlinkPopup()
  if (!active || disposed || props.editingKey || props.hyperlinkEditor || composing.value) return
  if (action === 'dismiss') { focus(); return }
  if (!hit || !request || !access) return
  if (action === 'open' && access.open) emit('open-hyperlink', hit.key, hit.offset, hit, request)
  if (action === 'copy' && access.valid && access.copy) emit('copy-hyperlink', hit, request)
  if (action === 'edit' && access.insert) emit('edit-hyperlink', hit.key, hit.offset, hit, request)
  if (action === 'remove' && access.remove) emit('remove-hyperlink', hit, request)
  if (action === 'copy') root.value?.focus({ preventScroll: true })
}
watch(() => [props.sheet, props.workbookOwner, props.workbookId, props.workbookRevision, props.workbookHistoryGeneration,
  props.currentUserId, props.editingKey, props.formatPainter, props.readOnly, props.imageInteractionBlocked,
  props.sparklinePermissionGeneration, contextMenuOpen.value, props.hyperlinkEditor], dismissHyperlinkPopup)
watch(viewport, () => {
  if (pendingHyperlink || !hyperlinkPreviewAnchor.value) dismissHyperlinkPopup()
})

function canReadCellLink(hit: { row: number; column: number }): boolean {
  const merge = geometry.value.mergeAt(hit.row, hit.column), userId = props.currentUserId ?? 'local-user'
  const range = merge ? { startRow: merge.startRow, endRow: merge.endRow, startCol: merge.startColumn, endCol: merge.endColumn }
    : { startRow: hit.row, endRow: hit.row, startCol: hit.column, endCol: hit.column }
  return canViewWorksheetProtection(props.sheet, userId) && canViewProtectedRanges(props.sheet, [range], userId)
}

interface CellGalleryTarget { key: string; id: string; resource: SheetCellImageHit['resource'] }
const galleryImage = shallowRef<CellGalleryTarget>()
const gallerySource = imageCanvas.gallerySource
watch(galleryImage, target => { imageCanvas.galleryResource.value = target?.resource }, { flush: 'sync' })
watch(imageCanvas.galleryFailed, failed => { if (failed) clearGallery() })
watch(() => {
  const target = galleryImage.value
  if (!target) return true
  const address = parseAddress(target.key)
  if (!address || !canReadCellLink(address)) return false
  const cell = props.sheet.cells[target.key]
  if (!cell || cell.formula) return false
  const body = cellGalleryBody(cell)
  const picture = body ? body.images.find(image => image.id === target.id) : cell.image
  return picture?.id === target.id && picture.resource.id === target.resource.id && picture.resource.source === target.resource.source
    && (picture.metadata?.publicDrawing as { visible?: boolean } | undefined)?.visible !== false
}, current => { if (!current) clearGallery() }, { flush: 'sync' })
function dismissGallery() {
  const target = galleryImage.value
  galleryImage.value = undefined
  if (!target) return
  const owner = props.workbookOwner, sheet = props.sheet, user = props.currentUserId, generation = props.workbookHistoryGeneration, revision = props.workbookRevision
  void nextTick(() => {
    if (active && !disposed && !galleryImage.value && !props.editingKey && !props.imageInteractionBlocked
      && owner === props.workbookOwner && sheet === props.sheet && user === props.currentUserId
      && generation === props.workbookHistoryGeneration && revision === props.workbookRevision && props.selectedKey === target.key) focus()
  })
}
function clearGallery() {
  if (selectionPress) selectionPress.picture = undefined
  galleryImage.value = undefined
  if (root.value?.style.cursor === 'zoom-in') root.value.style.cursor = ''
}
watch([() => props.workbookOwner, () => props.workbookId, () => props.workbookHistoryGeneration, () => props.workbookRevision,
  () => props.sheet, () => props.sheet.id, () => props.currentUserId, () => props.sparklinePermissionGeneration,
  () => props.editingKey, () => props.imageInteractionBlocked, () => props.selectedKey], clearGallery, { flush: 'sync' })
onDeactivated(clearGallery)
onUnmounted(clearGallery)
function cellGalleryTarget(position: { x: number; y: number }, hit: GridHit | undefined, doubleClick = false): CellGalleryTarget | undefined {
  if (!active || disposed || galleryImage.value || hit?.kind !== 'cell' || props.editingKey || props.imageInteractionBlocked
    || props.formatPainter || props.formulaReferencePick || props.hyperlinkEditor || composing.value || contextMenuOpen.value
    || props.selectedImageId || props.selectedDrawingRefs?.length || props.selectedSlicerId) return
  const merge = geometry.value.mergeAt(hit.row, hit.column)
  const key = merge ? cellAddress(merge.startRow, merge.startColumn) : hit.key
  const cell = props.sheet.cells[key]
  if (!cell || cell.formula || !cell.image && !cell.metadata?.publicBody) return
  if (!doubleClick) {
    if (props.selectedRanges && props.selectedRanges.length !== 1) return
    const primary = parseAddress(props.selectedKey)
    if (!primary || !(merge ? primary.row >= merge.startRow && primary.row <= merge.endRow && primary.column >= merge.startColumn
      && primary.column <= merge.endColumn : key === props.selectedKey)) return
  }
  if (!canReadCellLink(hit)) return
  const hits = cellPaint.value?.cellImageHits.get(key)
  const picture = hits && hitSheetCellImage(hits, position)
  if (picture) return { key, id: picture.id, resource: picture.resource }
  if (doubleClick) {
    const body = cellGalleryBody(cell)
    if (body?.text.trim()) return
    const image = body?.images[0] ?? cell.image
    const drawing = image?.metadata?.publicDrawing as { visible?: boolean } | undefined
    if (image && drawing?.visible !== false) return { key, id: image.id, resource: image.resource }
  }
}
function showCellGallery(target: CellGalleryTarget) {
  dismissHyperlinkPopup(); clearValidationHover()
  if (root.value) root.value.style.cursor = ''
  galleryImage.value = target
  if (imageCanvas.galleryFailed.value) clearGallery()
}
function cellHasUnambiguousLink(key: string): boolean {
  const cell = props.sheet.cells[key]
  return Boolean(effectiveFormulaHyperlink(cell)) || sheetRichTextHyperlinks(cell?.richText, String(cell?.rawValue ?? cell?.value ?? '')).length === 1
}

function cellLinkAt(position: { x: number; y: number }, hit: GridHit, direct = false): CellLinkHit | undefined {
  if (hit.kind !== 'cell' || props.editingKey || props.hyperlinkEditor || props.formatPainter || props.imageInteractionBlocked) return
  const merge = geometry.value.mergeAt(hit.row, hit.column)
  const key = merge ? cellAddress(merge.startRow, merge.startColumn) : hit.key
  const images = cellPaint.value?.cellImageHits.get(key)
  const picture = images && hitSheetCellImage(images, position)
  if (picture) {
    if (!canReadCellLink(hit)) return
    const owner = props.sheet.cells[key], whole = effectiveFormulaHyperlink(owner)
    const link = sheetPictureLinkAt(owner, key, picture.id)
    if (link && props.pictureHyperlinkCommands) return { ...link, group: [link] }
    // Hosts supporting only cell/text targets must never navigate a different
    // rich link under the picture. Whole-cell links already have a command.
    if (!whole || link && link.target !== whole) return
    const item = { key, target: whole, display: link?.display ?? owner?.displayValue ?? '', tooltip: readSheetHyperlinkTooltip(owner) }
    return { ...item, group: [item] }
  }
  const group = sheetRichLinkHits(geometry.value, viewport.value, scene.value.hyperlinkHits, key, position, canReadCellLink, direct)
  if (group[0]) return { ...group[0], group }
  const cell = props.sheet.cells[key], target = effectiveFormulaHyperlink(cell)
  if (!target || !canReadCellLink(hit) || !sheetHyperlinkAnchor(geometry.value, viewport.value, [], { key })) return
  const link = { key, target, display: cell?.displayValue ?? cell?.value ?? '', tooltip: readSheetHyperlinkTooltip(cell) }
  return { ...link, group: [link] }
}

let routedHoverChart: string | undefined
function retireChartHover(next?: string): void {
  const previous = routedHoverChart
  routedHoverChart = next
  if (previous && previous !== next) emit('chart-hover-leave', previous)
}
function drawingHover(cursor?: string): void {
  hoveredOutlineId.value = undefined; clearValidationHover(); hoveredNoteAddress.value = undefined; dismissHyperlinkPopup(); fillHandleHovered.value = false
  if (cursor && root.value) root.value.style.cursor = cursor
}
function resetDrawingCursor(): void {
  if (root.value && gesturePointerId === undefined && !drawingCanvas.hasGesture() && !imageCanvas.hasGesture()
    && !shapeHandles.hasGesture() && !smartArtCanvas.hasGesture() && !props.chartGestureActive?.()) root.value.style.cursor = ''
}
function resetDrawingHover(): void {
  retireChartHover()
  drawingHover()
  resizeHover.value = undefined; freezeHover.value = undefined
  if (root.value) root.value.style.cursor = ''
}
function onDrawingWindowBlur(): void {
  if (drawingCanvas.hasGesture() || imageCanvas.hasGesture() || shapeHandles.hasGesture()
    || smartArtCanvas.hasGesture() || freehandCanvas.inProgress()) clearPointerGesture()
  resetDrawingHover()
}
function onCanvasPointerLeave(): void {
  retireChartHover()
  hideHyperlinkPopupSoon()
  hoveredOutlineId.value = undefined; clearValidationHover(); hoveredNoteAddress.value = undefined; fillHandleHovered.value = false
  resizeHover.value = undefined; freezeHover.value = undefined
  resetDrawingCursor()
}
watch([() => props.workbookId, () => props.sheet, () => props.workbookRevision, () => props.workbookHistoryGeneration,
  () => props.currentUserId, () => props.selectedDrawingRefs, () => props.selectedImageId, () => props.selectedImageIds,
  () => props.readOnly, () => props.editingKey, () => props.imageInteractionBlocked, () => props.formatPainter, composing, viewport], resetDrawingHover, { flush: 'sync' })
type DrawingHit = NonNullable<ReturnType<typeof drawingCanvas.pick>>
function drawingContentPoint(position: { x: number; y: number }, hit?: DrawingHit, capturedPane?: { frozenX: boolean; frozenY: boolean }): { x: number; y: number } {
  const pane = capturedPane ?? hit?.layout
  return slicerObjectContentPoint(position.x, position.y, { ...viewport.value,
    scrollLeft: geometry.value.sheetOriginX * viewport.value.zoom + (pane?.frozenX ? 0 : viewport.value.scrollLeft),
    scrollTop: geometry.value.sheetOriginY * viewport.value.zoom + (pane?.frozenY ? 0 : viewport.value.scrollTop) })
}
function slicerGestureContext(controlId = props.selectedSlicerId) {
  return { unitId: props.slicers?.find(control => control.model.id === controlId)?.model.unitId,
    sheetId: props.sheet.id, revision: props.workbookRevision, userId: props.currentUserId ?? 'local-user', viewport: viewport.value }
}
function currentSlicerGesture(press: NonNullable<typeof slicerPress>): boolean {
  return !props.readOnly && active && !disposed && !props.editingKey && !composing.value && !props.imageInteractionBlocked && !props.formatPainter
    && props.selectedSlicerId === press.start.id
    && (!props.drawingScene || props.selectedDrawingRefs?.length === 1 && props.selectedDrawingRefs[0]?.id === press.start.id
      && props.selectedDrawingRefs[0]?.kind === press.gesture.layout.model.type)
    && canResumeSlicerCanvasGesture(press.gesture, slicerLayouts.value.find(layout => layout.id === press.start.id), slicerGestureContext())
}
let slicerLevelPress: SlicerCanvasGesture | undefined
let slicerLevelPaneKey = ''
let slicerMenuGesture: SlicerCanvasGesture | undefined
let slicerAntScrollPress: { gesture: SlicerCanvasGesture; pane?: SlicerControlPaneLayout; pointerId?: number; part: 'track' | 'thumb' } | undefined
let pendingSlicerSliderFocus: { gesture: SlicerCanvasGesture; element: HTMLElement; paneKey?: string } | undefined
function restorePendingSlicerSliderFocus(): void {
  const pending = pendingSlicerSliderFocus
  if (!pending) return
  const gesture = pending.gesture, current = slicerGestureContext(gesture.layout.id)
  if (!active || disposed || props.readOnly || props.editingKey || props.imageInteractionBlocked || props.formatPainter
    || current.unitId !== gesture.unitId || current.sheetId !== gesture.sheetId || current.userId !== gesture.userId
    || props.selectedSlicerId !== gesture.layout.id || current.revision !== gesture.revision
      && (gesture.revision === undefined || current.revision !== gesture.revision + 1)) {
    pendingSlicerSliderFocus = undefined; return
  }
  const owner = pending.element.ownerDocument
  let focused = owner.activeElement
  while (focused?.shadowRoot?.activeElement) focused = focused.shadowRoot.activeElement
  if (focused !== owner.body && focused !== pending.element && focused !== null) { pendingSlicerSliderFocus = undefined; return }
  if (focused === pending.element) return
  const target = [...(root.value?.querySelectorAll<HTMLElement>('[data-slicer-id] [role="slider"]') ?? [])].find(element => {
    const pane = element.closest<HTMLElement>('[data-slicer-id]')
    return pane?.dataset.slicerId === gesture.layout.id && (!pending.paneKey || pane.dataset.slicerPane === pending.paneKey)
      && element.getAttribute('tabindex') !== '-1' && element.getClientRects().length > 0
  })
  if (target) { pendingSlicerSliderFocus = undefined; target.focus({ preventScroll: true }) }
}
function onSlicerSliderFocusIn(event: FocusEvent): void {
  if (pendingSlicerSliderFocus && !event.composedPath().includes(pendingSlicerSliderFocus.element)
    && event.target !== slicerMenuDocument?.body) pendingSlicerSliderFocus = undefined
  dismissExternalSlicerMenu(event)
}
function slicerControlEditable(layout: SlicerObjectLayout): boolean {
  const userId = props.currentUserId ?? 'local-user'
  return !props.readOnly && active && !disposed && !props.editingKey && !composing.value && !props.imageInteractionBlocked && !props.formatPainter
    && drawingVisible({ kind: layout.model.type, id: layout.id }, layout.geometry)
    && canEditWorksheetProtection(props.sheet, userId) && canEditProtectedRanges(props.sheet, [sheetDrawingGeometryRange(geometry.value, layout.geometry)], userId)
}
function activateSlicerControl(id: string): SlicerObjectLayout | undefined {
  const layout = slicerLayouts.value.find(layout => layout.id === id)
  if (!layout || !slicerControlEditable(layout)) return undefined
  if (props.selectedSlicerId !== id) emit('select-slicer', id)
  slicerContentId.value = id
  return layout
}
function currentSlicerControl(gesture: SlicerCanvasGesture): boolean {
  const layout = slicerLayouts.value.find(layout => layout.id === gesture.layout.id)
  return !!layout && slicerControlEditable(layout) && props.selectedSlicerId === layout.id
    && (!props.drawingScene || props.selectedDrawingRefs?.length === 1 && props.selectedDrawingRefs[0]?.kind === layout.model.type
      && props.selectedDrawingRefs[0]?.id === layout.id)
    && canResumeSlicerCanvasGesture(gesture, layout, slicerGestureContext(layout.id))
}
function restoreSlicerControlFocus(gesture: SlicerCanvasGesture): void {
  void nextTick(() => {
    const current = slicerGestureContext(gesture.layout.id)
    if (active && !disposed && !props.editingKey && !props.imageInteractionBlocked && !props.formatPainter
      && current.unitId === gesture.unitId && current.sheetId === gesture.sheetId && current.userId === gesture.userId
      && props.selectedSlicerId === gesture.layout.id && (current.revision === gesture.revision
        || gesture.revision !== undefined && current.revision === gesture.revision + 1)) root.value?.focus({ preventScroll: true })
  })
}
function beginSlicerAntControl(payload: { id: string; event: PointerEvent; pane: SlicerControlPaneLayout }): SlicerCanvasGesture | undefined {
  if (payload.event.button !== 0 || gesturePointerId !== undefined || drawingCanvas.hasGesture() || imageCanvas.hasGesture() || !root.value || !active || disposed) return undefined
  const position = point(payload.event)
  if (drawingCanvas.begin(position, payload.event)) return undefined
  const hit = drawingCanvas.pick(position)
  if (props.drawingScene && (!hit || hit.leaf.id !== payload.id || hit.leaf.kind !== payload.pane.layout.model.type)) return undefined
  const layout = activateSlicerControl(payload.id)
  if (!layout) return undefined
  return captureSlicerCanvasGesture(layout, drawingContentPoint(position, undefined, payload.pane.pane), slicerGestureContext(layout.id))
}
function beginSlicerLevel(payload: { id: string; event: PointerEvent; pane: SlicerControlPaneLayout }): void {
  if (timelineMenuId.value && timelineMenuId.value !== payload.id) closeSlicerLevel()
  slicerLevelPress = beginSlicerAntControl(payload)
  slicerLevelPaneKey = slicerLevelPress ? payload.pane.key : ''
}
function toggleSlicerLevel(payload: { id: string; event: MouseEvent }): void {
  const layout = slicerLayouts.value.find(layout => layout.id === payload.id), pointer = slicerLevelPress
  slicerLevelPress = undefined
  if (!layout || !slicerControlEditable(layout)) return
  const gesture = payload.event.detail === 0
    ? captureSlicerCanvasGesture(layout, { x: layout.bounds.x, y: layout.bounds.y }, slicerGestureContext(layout.id)) : pointer
  if (!gesture || !currentSlicerControl(gesture)) return
  if (timelineMenuId.value === layout.id) closeSlicerLevel(true)
  else {
    const pane = payload.event.detail === 0 ? slicerControlPanes.value.find(pane => pane.layout.id === layout.id
      && slicerControlTabIndex(slicerControlPanes.value, pane, layout.level) === 0) : slicerControlPanes.value.find(pane => pane.key === slicerLevelPaneKey)
    if (!pane) return
    slicerMenuGesture = gesture; slicerMenuPaneKey.value = pane.key; timelineMenuId.value = layout.id
  }
}
function closeSlicerLevel(restoreFocus = false): void {
  const gesture = slicerMenuGesture
  slicerMenuGesture = undefined; timelineMenuId.value = ''; slicerMenuPaneKey.value = ''
  if (restoreFocus && gesture) restoreSlicerControlFocus(gesture)
}
function onSlicerMenuOutsidePointer(event: PointerEvent): void {
  pendingSlicerSliderFocus = undefined
  dismissExternalSlicerMenu(event)
}
function dismissExternalSlicerMenu(event: PointerEvent | FocusEvent): void {
  if (!active || disposed || !timelineMenuId.value) return
  const path = event.composedPath()
  const elements = path.filter((node): node is Element => (node as Node).nodeType === 1)
  const trigger = elements.some(node => node.getAttribute('data-slicer-control') === 'level')
  const owned = elements.some(node => node.getAttribute('data-slicer-menu-owner') === slicerMenuOwner && (
    node.getAttribute('data-slicer-popup') === timelineMenuId.value && node.getAttribute('data-slicer-menu-pane') === slicerMenuPaneKey.value
    || trigger && path.includes(root.value!) && node.getAttribute('data-slicer-id') === timelineMenuId.value
      && node.getAttribute('data-slicer-pane') === slicerMenuPaneKey.value))
  if (!owned) closeSlicerLevel()
}
function onSlicerMenuEscape(event: KeyboardEvent): void {
  // The portaled Ant menu acquires focus after its opening transition. Escape
  // must also close the current menu while focus is still on the old input.
  if (!active || disposed || !timelineMenuId.value || !slicerMenuGesture
    || event.defaultPrevented || event.key !== 'Escape' || event.isComposing || event.keyCode === 229 || composing.value) return
  event.preventDefault(); event.stopPropagation()
  closeSlicerLevel(true)
}
function chooseSlicerLevel(payload: { id: string; level: TimelineLevel }): void {
  const gesture = slicerMenuGesture, current = gesture?.layout.id === payload.id && currentSlicerControl(gesture)
  closeSlicerLevel()
  if (!gesture || !current) return
  emit('slicer-level', { slicerId: payload.id, level: payload.level, expectedRevision: gesture.revision })
  restoreSlicerControlFocus(gesture)
}
function cancelSlicerAntScroll(): void {
  slicerAntScrollPress = undefined; slicerScrollPreviews.value = new Map()
}
function leaveSlicerAntScroll(id: string): void {
  const press = slicerAntScrollPress
  if (press?.gesture.layout.id === id && press.pointerId === undefined) cancelSlicerAntScroll()
}
function beginSlicerAntScroll(payload: { id: string; event: PointerEvent; pane: SlicerControlPaneLayout }): void {
  closeSlicerLevel()
  const gesture = beginSlicerAntControl(payload)
  if (!gesture || !root.value || !gesture.layout.scrollbar || gesture.layout.maxScrollOffset <= 0) return
  const local = gesture.localStartPoint, thumb = gesture.layout.scrollThumb,
    part = thumb && local.x >= thumb.x && local.x <= thumb.x + thumb.width && local.y >= thumb.y && local.y <= thumb.y + thumb.height ? 'thumb' : 'track'
  slicerAntScrollPress = { gesture, pane: payload.pane, pointerId: payload.event.pointerId, part }
  gesturePointerId = payload.event.pointerId
  root.value.focus({ preventScroll: true })
  root.value.setPointerCapture(payload.event.pointerId)
  slicerScrollPreviews.value = new Map(slicerScrollPreviews.value).set(`${gesture.layout.model.type}:${gesture.layout.id}`,
    slicerCanvasScrollOffset(gesture, gesture.startPoint, part))
}
function previewSlicerAntScroll(payload: { id: string; value: number }): void {
  if (!Number.isFinite(payload.value)) return
  let press = slicerAntScrollPress
  if (press?.gesture.layout.id !== payload.id) {
    const layout = activateSlicerControl(payload.id)
    if (!layout) return
    press = { gesture: captureSlicerCanvasGesture(layout, { x: layout.bounds.x, y: layout.bounds.y }, slicerGestureContext(layout.id)), part: 'track' }
    slicerAntScrollPress = press
  }
  if (!currentSlicerControl(press.gesture)) { clearPointerGesture(); return }
  const layout = press.gesture.layout, step = layout.model.type === 'timeline' ? 1 : Math.max(1, layout.model.columnCount ?? 1),
    offset = Math.min(layout.maxScrollOffset, Math.max(0, Math.round(payload.value / step) * step))
  slicerScrollPreviews.value = new Map(slicerScrollPreviews.value).set(`${layout.model.type}:${layout.id}`, offset)
}
function finishSlicerAntScroll(payload: { id: string; value: number }): void {
  const press = slicerAntScrollPress
  if (!press || press.gesture.layout.id !== payload.id) return
  const current = currentSlicerControl(press.gesture), layout = press.gesture.layout,
    step = layout.model.type === 'timeline' ? 1 : Math.max(1, layout.model.columnCount ?? 1),
    offset = Math.min(layout.maxScrollOffset, Math.max(0, Math.round(payload.value / step) * step))
  const focused = document.activeElement
  const slider = !press.pane && focused instanceof HTMLElement && focused.getAttribute('role') === 'slider'
    && focused.closest<HTMLElement>('[data-slicer-id]')?.dataset.slicerId === layout.id ? focused : undefined
  pendingSlicerSliderFocus = slider ? { gesture: press.gesture, element: slider,
    paneKey: slider.closest<HTMLElement>('[data-slicer-pane]')?.dataset.slicerPane } : undefined
  cancelSlicerAntScroll()
  if (!current || !Number.isFinite(offset)) return
  const items = props.slicers?.find(control => control.model.id === layout.id)?.items ?? [], position = layout.model.type === 'timeline'
    ? timelineSerialAtOffset(items, layout.model.level ?? 'month', props.sheet.date1904 ?? false, offset, layout.timeline) : offset
  if (position !== undefined) emit('slicer-scroll-to', { slicerId: layout.id, position, expectedRevision: press.gesture.revision })
  if (press.pane) restoreSlicerControlFocus(press.gesture)
}
function onSlicerAntScrollMove(event: PointerEvent): boolean {
  const press = slicerAntScrollPress
  if (!press || press.pointerId !== event.pointerId || !press.pane) return false
  if (!currentSlicerControl(press.gesture)) { clearPointerGesture(); return true }
  const content = drawingContentPoint(point(event), undefined, press.pane.pane), offset = slicerCanvasScrollOffset(press.gesture, content, press.part)
  slicerScrollPreviews.value = new Map(slicerScrollPreviews.value).set(`${press.gesture.layout.model.type}:${press.gesture.layout.id}`, offset)
  event.preventDefault(); return true
}
function onSlicerAntScrollUp(event: PointerEvent): boolean {
  const press = slicerAntScrollPress
  if (!press || press.pointerId !== event.pointerId) return false
  if (event.type === 'pointerup') onSlicerAntScrollMove(event)
  const offset = slicerScrollPreviews.value.get(`${press.gesture.layout.model.type}:${press.gesture.layout.id}`) ?? press.gesture.layout.scrollOffset
  gesturePointerId = undefined
  press.pointerId = undefined
  if (root.value?.hasPointerCapture(event.pointerId)) root.value.releasePointerCapture(event.pointerId)
  if (event.type === 'pointerup') finishSlicerAntScroll({ id: press.gesture.layout.id, value: offset })
  else cancelSlicerAntScroll()
  return true
}
function slicerKeyboardAction(payload: { id: string; action: 'clear' | 'multiSelect' | 'item' | 'period'; event: MouseEvent; value?: string; index?: number }): void {
  const layout = activateSlicerControl(payload.id)
  if (!layout) return
  if (payload.action === 'clear') emit('slicer-clear', layout.id, props.workbookRevision)
  else if (payload.action === 'multiSelect') {
    const next = new Set(multiSelect.value); next.has(layout.id) ? next.delete(layout.id) : next.add(layout.id); multiSelect.value = next
  } else if (payload.action === 'item' && payload.value !== undefined && payload.index !== undefined) {
    focusedSlicerItems.value = new Map(focusedSlicerItems.value).set(layout.id, payload.index)
    emit('slicer-item', { slicerId: layout.id, value: payload.value, index: payload.index, anchorIndex: slicerAnchor.get(layout.id),
      ctrlKey: payload.event.ctrlKey, metaKey: payload.event.metaKey, shiftKey: payload.event.shiftKey, multiSelect: multiSelect.value.has(layout.id), expectedRevision: props.workbookRevision })
    if (!payload.event.shiftKey) slicerAnchor.set(layout.id, payload.index)
  } else if (payload.action === 'period') {
    const period = layout.periods.find(period => period.period.key === payload.index)?.period
    if (period) {
      focusedTimelinePeriods.value = new Map(focusedTimelinePeriods.value).set(layout.id, period.key)
      emit('slicer-range', { slicerId: layout.id, range: timelineCanvasSelectionRange(layout.model, period, period, props.sheet.date1904 ?? false), expectedRevision: props.workbookRevision })
    }
  }
}
function cancelSlicerControl(id: string): void {
  const menuOnly = timelineMenuId.value === id
  const gesture = slicerMenuGesture ?? slicerAntScrollPress?.gesture
  closeSlicerLevel(); clearPointerGesture()
  if (!menuOnly && props.selectedSlicerId === id) slicerContentId.value = ''
  if (gesture) restoreSlicerControlFocus(gesture)
  else root.value?.focus({ preventScroll: true })
}
function resetSlicerInteraction() {
  pendingSlicerSliderFocus = undefined
  slicerLevelPress = undefined; slicerLevelPaneKey = ''; slicerMenuGesture = undefined; slicerMenuPaneKey.value = ''; cancelSlicerAntScroll()
  slicerContentId.value = ''; timelineMenuId.value = ''
  focusedSlicerItems.value = new Map(); focusedTimelinePeriods.value = new Map()
  slicerAnchor.clear(); multiSelect.value = new Set()
}
function chartPaneView(pane: Pick<SheetDrawingPaneLayout, 'frozenX' | 'frozenY'>): ChartCanvasView {
  return { scrollLeft: geometry.value.sheetOriginX * viewport.value.zoom + (pane.frozenX ? 0 : viewport.value.scrollLeft),
    scrollTop: geometry.value.sheetOriginY * viewport.value.zoom + (pane.frozenY ? 0 : viewport.value.scrollTop),
    headerWidth: geometry.value.headerWidth, headerHeight: geometry.value.headerHeight }
}
function hitChartResizeControl(position: { x: number; y: number }, pointerType?: string): { hit: DrawingHit; cursor: string } | undefined {
  if (props.readOnly || props.imageInteractionBlocked || !props.chartResizeControlAt || !active || disposed) return
  const selection = props.selectedDrawingRefs
  if (selection?.length !== 1 || selection[0]?.kind !== 'chart') return
  const ref = selection[0], object = props.drawingScene?.objects.find(object => object.ref.kind === 'chart' && object.ref.id === ref.id)
  if (!object || object.transformable === false || object.available === false || object.selectable === false || !drawingVisible(ref, object.geometry)) return
  // Outside-frame layouts are required: every outer canva handle extends past
  // the chart body, and each frozen pane owns only its half-open clip.
  for (const layout of sheetDrawingPaneLayouts(geometry.value, viewport.value, object.geometry, true).reverse()) {
    const clip = layout.clip
    if (position.x < clip.x || position.y < clip.y || position.x >= clip.x + clip.width || position.y >= clip.y + clip.height) continue
    const cursor = props.chartResizeControlAt(ref.id, position, chartPaneView(layout), pointerType)
    if (cursor) return { hit: { leaf: ref, target: ref, layout }, cursor }
  }
}
function emitChartEvent(event: MouseEvent, hit: DrawingHit): void {
  emit('chart-event', event, hit.leaf.id, chartPaneView(hit.layout), event.type === 'pointermove' ? drawingHover : undefined)
}
/** Native chart hitboxes are an input bridge. Common Canvas order decides which drawing receives the event. */
function routeDrawingEvent(event: MouseEvent, chartId: string): boolean {
  if (props.readOnly || !props.drawingScene || !root.value || !active || disposed) return false
  const position = point(event), pointerType = event instanceof PointerEvent ? event.pointerType : undefined, hit = drawingCanvas.pick(position),
    controls = !!hitChartResizeControl(position, pointerType) || drawingCanvas.hasControlAt(position, pointerType) || imageCanvas.hasControlAt(position, pointerType) || !!shapeHandles.hit(position)
      || canUseAxisGesture() && !!freezeGuideAt(position),
    sharedSelection = drawingCanvas.sharedControls.value && !!hit && props.selectedDrawingRefs?.some(ref => ref.kind === hit.target.kind && ref.id === hit.target.id),
    additive = event.type === 'pointerdown' && (event.ctrlKey || event.metaKey || event.shiftKey
      && !(props.selectedDrawingRefs?.length === 1 && props.selectedDrawingRefs[0]?.kind === 'chart' && props.selectedDrawingRefs[0].id === chartId))
  if (!controls && !additive && !sharedSelection && hit?.leaf.kind === 'chart' && hit.leaf.id === chartId && hit.target.kind === 'chart'
    && !hit.layout.frozenX && !hit.layout.frozenY) {
    if (event.type === 'pointermove') { retireChartHover(chartId); drawingHover() }
    return false
  }
  event.preventDefault(); event.stopPropagation()
  if (event.type === 'pointerdown' && event instanceof PointerEvent) onPointerDown(event)
  else if (event.type === 'pointermove' && event instanceof PointerEvent) {
    if (hit?.target.kind !== 'chart' || hit.target.id !== chartId || controls || sharedSelection) emit('chart-hover-leave', chartId)
    onPointerMove(event)
    // The chart input bridge, not the Canvas, is the DOM element under the pointer.
    const bridge = event.target instanceof Element && event.target.closest<HTMLElement>('.chart-hitbox, .chart-resize-handle')
    if (bridge) bridge.style.cursor = root.value.style.cursor
  }
  else if (event.type === 'dblclick') onDoubleClick(event)
  else if (event.type === 'contextmenu') onContextMenu(event)
  else if (event.type === 'wheel' && event instanceof WheelEvent) onWheel(event)
  return true
}
function editorElement(): HTMLInputElement | HTMLTextAreaElement | undefined {
  const element = [...(root.value?.querySelectorAll('.canvas-cell-input input, .canvas-cell-input textarea') ?? [])]
    .find(candidate => !officeEmbedHasInnerBoundary(root.value, candidate))
  return element instanceof HTMLInputElement || element instanceof HTMLTextAreaElement ? element : undefined
}
function selectEditorText(start: number, end = start, affinity: SheetRichTextEditorCaretAffinity = 'downstream'): void {
  const element = editorElement()
  if (!element || composing.value) return
  element.focus({ preventScroll: true })
  editorCaretAffinity.value = affinity; editorAffinityOffset = end
  element.setSelectionRange(Math.min(start, end), Math.max(start, end), start > end ? 'backward' : 'forward')
  // A library-owned input remains the authority for native offsets and the shared edit trace.
  element.dispatchEvent(new Event('select', { bubbles: true }))
}
function scrollRichEditor(left: number, top: number): void {
  const scene = richTextEditorScene.value, layout = editLayout.value
  if (!scene || !layout) return
  const next = clampSheetRichTextEditorScroll(scene, { left, top })
  if (next.left !== editorScroll.value.left || next.top !== editorScroll.value.top) editorScroll.value = next
}
function ensureRichEditorCaretVisible(): void {
  const scene = richTextEditorScene.value, layout = editLayout.value
  if (!scene || !layout || composing.value || richTextPress) return
  const element = editorElement()
  const selection = props.editSelection ?? { start: 0, end: 0 }
  const offset = element === document.activeElement && element?.selectionDirection === 'backward' ? selection.start : selection.end
  const caret = sheetRichTextEditorCaret(scene, offset)
  if (!caret) return
  const margin = 3 * viewport.value.zoom, clip = layout.clip
  const left = editorScroll.value.left + (caret.x < clip.x + margin ? caret.x - clip.x - margin
    : caret.x > clip.x + clip.width - margin ? caret.x - clip.x - clip.width + margin : 0)
  const top = editorScroll.value.top + (caret.top < clip.y + margin ? caret.top - clip.y - margin
    : caret.top + caret.height > clip.y + clip.height - margin ? caret.top + caret.height - clip.y - clip.height + margin : 0)
  scrollRichEditor(left, top)
}
function onEditorSelectionCapture(event: Event): void {
  if (event.target instanceof Element && event.target.closest('.cell-note-editor')) return
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  nativeInput.capture(event, 'selection')
  const target = event.target
  if (!(target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement) || !target.closest('.canvas-cell-input')) return
  editorFocused.value = target === document.activeElement
  const focus = target.selectionDirection === 'backward' ? target.selectionStart : target.selectionEnd
  const nativeMove = event.type === 'keyup' && !['ArrowUp', 'ArrowDown', 'Home', 'End'].includes((event as KeyboardEvent).key)
  if (focus !== editorAffinityOffset || nativeMove) { editorCaretAffinity.value = 'downstream'; editorAffinityOffset = undefined }
  if (event.type === 'keyup' && !['ArrowUp', 'ArrowDown'].includes((event as KeyboardEvent).key)) preferredEditorX = undefined
  void nextTick(ensureRichEditorCaretVisible)
}
function onEditorScrollCapture(event: Event): void {
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  const target = event.target
  if (!(target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement) || !target.closest('.canvas-cell-input')) return
  // Canvas owns rich-text scrolling because native uniform-font scroll extents can differ.
  if (!useRichTextEditor.value || composing.value) editorScroll.value = { left: target.scrollLeft, top: target.scrollTop }
}
function richPressIsCurrent(): boolean {
  return !!richTextPress && richTextPress.sessionId === inputSessionId() && richTextPress.sheetId === props.sheet.id
    && richTextPress.key === props.editingKey && richTextPress.value === props.editValue
}
function stopRichTextDragScroll(): void {
  cancelAnimationFrame(richTextScrollFrame)
  richTextScrollFrame = 0; richTextScrollTime = undefined
}
function continueRichTextDragScroll(time: number): void {
  richTextScrollFrame = 0
  if (!active || disposed || composing.value || !richPressIsCurrent()) { clearPointerGesture(); return }
  const scene = richTextEditorScene.value, position = richTextPointer
  if (!scene || !position || editorElement() !== document.activeElement) { stopRichTextDragScroll(); return }
  const elapsed = richTextScrollTime === undefined ? 1000 / 60 : time - richTextScrollTime
  richTextScrollTime = time
  const next = stepSheetRichTextEditorDragScroll(scene, editorScroll.value, position, elapsed)
  if (next.left === editorScroll.value.left && next.top === editorScroll.value.top) { stopRichTextDragScroll(); return }
  editorScroll.value = next
  const hit = hitSheetRichTextEditorPosition(richTextEditorScene.value ?? scene, position.x, position.y)
  if (hit && richTextPress) selectEditorText(richTextPress.anchor, hit.offset, hit.affinity)
  if (richPressIsCurrent()) richTextScrollFrame = requestAnimationFrame(continueRichTextDragScroll)
}
function updateRichTextPointer(position: { x: number; y: number }): void {
  if (!richPressIsCurrent() || composing.value) { clearPointerGesture(); return }
  const scene = richTextEditorScene.value, layout = editLayout.value
  if (!scene || !layout || !richTextPress) return
  richTextPointer = position
  const hit = hitSheetRichTextEditorPosition(scene, position.x, position.y)
  if (hit) selectEditorText(richTextPress.anchor, hit.offset, hit.affinity)
  const clip = layout.clip
  const outside = position.x < clip.x || position.x > clip.x + clip.width || position.y < clip.y || position.y > clip.y + clip.height
  if (outside && !richTextScrollFrame) richTextScrollFrame = requestAnimationFrame(continueRichTextDragScroll)
  else if (!outside) stopRichTextDragScroll()
}
function onEditorPointerDownCapture(event: PointerEvent): void {
  if (event.target instanceof Element && event.target.closest('.cell-note-editor')) return
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  if (event.target instanceof Element && event.target.closest('.sheet-filter-header')) return
  onEditorFillPointerDown(event)
  if (event.defaultPrevented || event.button !== 0 || !active || disposed || composing.value || gesturePointerId !== undefined) return
  const scene = richTextEditorScene.value, element = editorElement(), key = props.editingKey
  if (!scene || !element || !key) return
  const position = point(event), clip = scene.clip
  if (position.x < clip.x || position.x > clip.x + clip.width || position.y < clip.y || position.y > clip.y + clip.height) return
  const hit = hitSheetRichTextEditorPosition(scene, position.x, position.y)
  if (!hit) return
  const offset = hit.offset
  event.preventDefault(); event.stopPropagation()
  const anchor = event.shiftKey ? element.selectionDirection === 'backward' ? element.selectionEnd ?? offset : element.selectionStart ?? offset : offset
  preferredEditorX = undefined
  selectEditorText(anchor, offset, hit.affinity)
  richTextPress = { pointerId: event.pointerId, sessionId: inputSessionId(), sheetId: props.sheet.id, key, value: props.editValue, anchor }
  richTextPointer = position
  gesturePointerId = event.pointerId
  root.value?.setPointerCapture(event.pointerId)
}
function selectedAxisMoveSource(hit: GridHit): SheetAxisHeaderMoveSource | undefined {
  if (props.readOnly || props.editingKey || props.formatPainter || !canEditWorksheetProtection(props.sheet, props.currentUserId ?? 'local-user')) return undefined
  const axis = isSheetAxis(hit.kind) ? hit.kind : undefined
  if (!axis) return undefined
  const ranges = (props.selectedRanges ?? []).map(range => ({ startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn }))
  const source = sheetAxisHeaderMoveSource(props.sheet, ranges, axis, hit.kind === SheetAxes.Row ? hit.row : hit.kind === SheetAxes.Column ? hit.column : -1)
  return source && canEditProtectedRanges(props.sheet, [source.range], props.currentUserId ?? 'local-user') ? source : undefined
}
function updateHeaderGesture(position: { x: number; y: number }, copy?: boolean): void {
  const drag = headerDrag.value, axis = drag?.axis ?? headerSelectionDrag?.axis
  if (!axis) return
  const coordinate = axis === SheetAxes.Row ? position.y : position.x
  const index = sheetHeaderAxisIndexAt(geometry.value, viewport.value, axis, coordinate)
  if (drag) {
    const moved = drag.moved || Math.abs(coordinate - drag.pointerStart) >= 3
    const destination = index === undefined ? undefined : sheetAxisHeaderDestination(drag.interval, index)
    const copying = copy ?? drag.copy
    const allowed = destination !== undefined && canEditWorksheetProtection(props.sheet, props.currentUserId ?? 'local-user')
      && canEditProtectedRanges(props.sheet, [sheetAxisHeaderAffectedRange(props.sheet, drag, destination, copying)], props.currentUserId ?? 'local-user')
    headerDrag.value = { ...drag, moved, copy: copying, destination, allowed }
    if (root.value) root.value.style.cursor = !moved ? 'grab' : allowed || destination === undefined ? copying ? 'copy' : 'grabbing' : 'not-allowed'
  } else if (index !== undefined) emit('extend-header-selection', axis, index)
  queueRender()
}
function fillGestureContext(): SheetFillGestureContext {
  return { sheetId: props.sheet.id, workbookRevision: props.workbookRevision, selectedKey: props.selectedKey,
    workbookHistoryGeneration: props.workbookHistoryGeneration,
    selectedRanges: props.selectedRanges ?? [], editingKey: props.editingKey, editSessionId: inputSessionId() }
}
function updateFillDragTarget(position: { x: number; y: number }): void {
  if (!fillDrag) return
  if (!sheetFillGestureStillCurrent(fillDrag.context, fillGestureContext()) || props.formatPainter) {
    clearPointerGesture(); return
  }
  fillDrag.moved ||= Math.hypot(position.x - fillDrag.startPosition.x, position.y - fillDrag.startPosition.y) >= 3
  if (!fillDrag.moved) return
  const hit = geometry.value.hitTest(Math.max(geometry.value.headerWidth + 1, Math.min(viewport.value.width - 1, position.x)),
    Math.max(geometry.value.headerHeight + 1, Math.min(viewport.value.height - 1, position.y)), viewport.value)
  if (hit?.kind !== 'cell') return
  fillDrag.target = { row: hit.row, column: hit.column }
  fillPreview.value = fillPreviewRange(fillDrag.source, fillDrag.target)
  if (root.value) root.value.style.cursor = 'crosshair'
  queueRender()
}
function captureFillPointer(pointerId: number): boolean {
  const element = root.value
  if (!element?.isConnected) { clearPointerGesture(); return false }
  try {
    if (!element.hasPointerCapture(pointerId)) element.setPointerCapture(pointerId)
    return true
  } catch (error) {
    clearPointerGesture()
    const OwnerDOMException = element.ownerDocument.defaultView?.DOMException
    if (OwnerDOMException && error instanceof OwnerDOMException && (error.name === 'NotFoundError' || error.name === 'InvalidStateError')) return false
    throw error
  }
}
function onEditorFillPointerDown(event: PointerEvent): void {
  if (props.readOnly) return
  if (event.button !== 0 || !props.editingKey || props.formatPainter || !active || disposed) return
  const position = point(event)
  const handle = event.target instanceof Element ? event.target.closest('.canvas-cell-fill-handle') : null
  const edited = parseAddress(props.editingKey)
  // The visible handle owns its pointer hit, including its inner half over Ant Input.
  // Geometric hit testing also covers hosts forwarding the native input event.
  const source = handle && root.value?.contains(handle) && edited
    ? geometry.value.mergeAt(edited.row, edited.column)
      ?? { startRow: edited.row, endRow: edited.row, startColumn: edited.column, endColumn: edited.column }
    : hitCellEditorFillHandle(geometry.value, props.editingKey, viewport.value, position.x, position.y)
  if (!source) return
  // Capture before antdv-next's input handlers and before native blur can schedule another commit.
  event.preventDefault(); event.stopPropagation()
  if (composing.value || gesturePointerId !== undefined || !props.prepareFill) return
  const press = { pointerId: event.pointerId, source: { ...source }, origin: snapshotSheetFillGesture(fillGestureContext()), startPosition: position, position }
  dragScrollState = createSheetDragScrollState(geometry.value, viewport.value, position)
  pendingFillPress = press
  gesturePointerId = event.pointerId
  if (!captureFillPointer(event.pointerId)) return
  let committed: SheetFillCommitContext | undefined
  try { committed = props.prepareFill() }
  catch (error) { clearPointerGesture(); throw error }
  if (!committed) { clearPointerGesture(); return }
  const accepted = committed
  void nextTick(() => {
    if (pendingFillPress !== press || gesturePointerId !== press.pointerId) return
    pendingFillPress = undefined
    if (!active || disposed || props.readOnly || composing.value || props.formatPainter || !root.value
      || !canResumeSheetFillGesture(press.origin, accepted, fillGestureContext())) {
      clearPointerGesture(); return
    }
    // The input/handle can be removed by the accepted commit before the browser
    // applies pending capture. Keep ownership on the stable Canvas host.
    if (!captureFillPointer(press.pointerId)) return
    fillDrag = { source: press.source, context: snapshotSheetFillGesture(fillGestureContext()), startPosition: press.startPosition, moved: false }
    lastPointer = press.position
    root.value.focus({ preventScroll: true })
    updateFillDragTarget(press.position)
  })
}
function formulaReferenceHitAt(position: { x: number; y: number }): FormulaReferenceHit | undefined {
  const hit = geometry.value.hitTest(position.x, position.y, viewport.value)
  if (hit?.kind === 'cell' || hit?.kind === SheetAxes.Row || hit?.kind === SheetAxes.Column) return hit
  if (hit?.kind === 'resize-row') return { kind: 'row', row: hit.row }
  if (hit?.kind === 'resize-column') return { kind: 'column', column: hit.column }
  return undefined
}
function updateFormulaReferenceDrag(position: { x: number; y: number }): void {
  const press = formulaReferencePress, pick = props.formulaReferencePick
  if (!press || !pick || pick.owner !== press.owner) { formulaReferencePreview.value = undefined; return }
  const layout = geometry.value, view = viewport.value, start = press.start
  const x = Math.max(start.kind === SheetAxes.Row ? 1 : layout.headerWidth + 1, Math.min(view.width - 1, position.x))
  const y = Math.max(start.kind === SheetAxes.Column ? 1 : layout.headerHeight + 1, Math.min(view.height - 1, position.y))
  const end = formulaReferenceHitAt({ x, y })
  let range: GridRange | undefined
  if (start.kind === SheetAxes.Row && end && 'row' in end) {
    range = { startRow: Math.min(start.row, end.row), endRow: Math.max(start.row, end.row), startColumn: 0, endColumn: props.sheet.columnCount - 1, rangeType: 1 }
  } else if (start.kind === SheetAxes.Column && end && 'column' in end) {
    range = { startRow: 0, endRow: props.sheet.rowCount - 1, startColumn: Math.min(start.column, end.column), endColumn: Math.max(start.column, end.column), rangeType: 2 }
  } else if (start.kind === 'cell' && end?.kind === 'cell') {
    range = { startRow: Math.min(start.row, end.row), endRow: Math.max(start.row, end.row), startColumn: Math.min(start.column, end.column), endColumn: Math.max(start.column, end.column) }
  }
  const user = props.currentUserId ?? 'local-user'
  if (range && (!canViewWorksheetProtection(props.sheet, user) || !canViewProtectedRanges(props.sheet, [{
    startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn,
  }], user) || pick.canSelect?.(range) === false)) range = undefined
  const previous = formulaReferencePreview.value
  if (range?.startRow === previous?.startRow && range?.endRow === previous?.endRow && range?.startColumn === previous?.startColumn && range?.endColumn === previous?.endColumn) return
  formulaReferencePreview.value = range
  if (range) pick.onPreview?.({ ...range })
}
function onScrollTouchStart(event: TouchEvent) {
  // The inner scroll container can take a touch away from a captured
  // drawing after pointerdown. Only suppress panning for a claimed gesture.
  if (event.cancelable && (props.chartGestureActive?.() || imageCanvas.hasGesture() || drawingCanvas.hasGesture()
    || shapeHandles.hasGesture() || smartArtCanvas.hasGesture() || freehandCanvas.inProgress())) event.preventDefault()
}
function onPointerDown(event: PointerEvent) {
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  dismissHyperlinkPopup()
  if (active && !disposed) shapeHandles.preparePointer()
  if (gesturePointerId !== undefined || shapeHandles.hasGesture() || smartArtCanvas.hasGesture() || drawingCanvas.hasGesture() || imageCanvas.hasGesture() || props.chartGestureActive?.() || !active || disposed) return
  if ((event.target as HTMLElement).closest('input, textarea')) return
  retireChartHover()
  closeSlicerLevel()
  const position = point(event)
  if (event.button === 0 && props.freehandTool && props.freehandTool !== 'select') {
    if (freehandCanvas.begin(event)) {
      event.preventDefault(); event.stopPropagation()
      root.value?.focus({ preventScroll: true })
      gesturePointerId = event.pointerId
      root.value?.setPointerCapture(event.pointerId)
    }
    return
  }
  if (event.button === 0 && props.formulaReferencePick) {
    const start = formulaReferenceHitAt(position)
    if (start && root.value) {
      // Do not focus the canvas: the cell/formula input still owns the draft and caret.
      event.preventDefault()
      formulaReferencePress = { owner: props.formulaReferencePick.owner, start, append: event.ctrlKey || event.metaKey }
      dragScrollState = createSheetDragScrollState(geometry.value, viewport.value, position)
      gesturePointerId = event.pointerId; lastPointer = position
      try { root.value.setPointerCapture(event.pointerId) }
      catch { clearPointerGesture(); return }
      updateFormulaReferenceDrag(position)
      return
    }
  }
  const frozenAxis = event.button === 0 && canUseAxisGesture() ? freezeGuideAt(position) : undefined
  if (frozenAxis) {
    event.preventDefault(); root.value?.focus({ preventScroll: true })
    freezeDrag.value = { axis: frozenAxis, origin: frozenAxis === SheetAxes.Row ? position.y : position.x, moved: false,
      target: sheetFreezeDragTarget(geometry.value, viewport.value, frozenAxis, position), context: captureAxisGesture() }
    resizeHover.value = undefined; freezeHover.value = frozenAxis
    if (root.value) root.value.style.cursor = 'grabbing'
    gesturePointerId = event.pointerId; root.value?.setPointerCapture(event.pointerId)
    return
  }
  const chartControl = event.button === 0 ? hitChartResizeControl(position, event.pointerType) : undefined
  if (chartControl) {
    event.preventDefault(); event.stopPropagation(); root.value?.focus({ preventScroll: true })
    drawingHover(chartControl.cursor); emitChartEvent(event, chartControl.hit); return
  }
  const selectedControl = props.selectedDrawingRefs?.length === 1 ? props.selectedDrawingRefs[0] : undefined
  if (selectedControl && drawingCanvas.hasControlAt(position, event.pointerType)) { slicerContentId.value = ''; timelineMenuId.value = '' }
  if (!props.readOnly && shapeHandles.begin(position, event)) return
  if (!props.readOnly && smartArtCanvas.begin(position, event)) return
  if (!props.readOnly && !imageCanvas.hasControlAt(position, event.pointerType) && drawingCanvas.begin(position, event)) return
  if (!props.readOnly && imageCanvas.begin(position, event)) {
    event.preventDefault(); event.stopPropagation(); root.value?.focus({ preventScroll: true })
    if (imageCanvas.hasGesture()) { gesturePointerId = event.pointerId; root.value?.setPointerCapture(event.pointerId) }
    return
  }
  const drawingHit = props.readOnly ? undefined : drawingCanvas.pick(position)
  if (drawingHit?.leaf.kind === 'chart') {
    root.value?.focus({ preventScroll: true }); emitChartEvent(event, drawingHit); return
  }
  const content = drawingContentPoint(position, drawingHit)
  const slicerHit = props.readOnly ? undefined : hitTestSlicerObjects(drawingHit ? slicerLayouts.value.filter(layout => layout.id === drawingHit.leaf.id) : slicerLayouts.value, content.x, content.y)
  if (slicerHit) {
    if (event.button !== 0) return
    event.preventDefault()
    event.stopPropagation()
    root.value?.focus({ preventScroll: true })
    emit('select-slicer', slicerHit.id)
    const layout = slicerLayouts.value.find(layout => layout.id === slicerHit.id)
    if (!layout) return
    if (!slicerControlEditable(layout)) return
    slicerContentId.value = slicerHit.type === 'move' || slicerHit.type === 'resize' ? '' : slicerHit.id
    if (slicerHit.type === 'item') {
      const next = new Map(focusedSlicerItems.value)
      next.set(slicerHit.id, slicerHit.index)
      focusedSlicerItems.value = next
    }
    if (slicerHit.type === 'period') {
      const next = new Map(focusedTimelinePeriods.value)
      next.set(slicerHit.id, slicerHit.index)
      focusedTimelinePeriods.value = next
    }
    slicerPress = { hit: slicerHit, start: slicerHit, gesture: captureSlicerCanvasGesture(layout, content, slicerGestureContext(layout.id)), pane: drawingHit?.layout }
    gesturePointerId = event.pointerId
    root.value?.setPointerCapture(event.pointerId)
    return
  }
  let pressedPicture: CellGalleryTarget | undefined
  const fillRange = !props.readOnly && event.button === 0 && !props.editingKey && !props.formatPainter ? hitSelectionFillHandle(geometry.value, currentFillRanges(), viewport.value, position.x, position.y) : undefined
  let hit: GridHit | undefined = fillRange ? { kind: 'fill-handle', range: fillRange } : geometry.value.hitTest(position.x, position.y, viewport.value)
  if ((event.button === 2 || props.readOnly) && hit?.kind === 'resize-row') hit = { kind: 'row', row: hit.row }
  else if ((event.button === 2 || props.readOnly) && hit?.kind === 'resize-column') hit = { kind: 'column', column: hit.column }
  if (!hit) return
  if (event.button !== 0 && event.button !== 2) return
  event.preventDefault(); root.value?.focus({ preventScroll: true })
  const headerSource = event.button === 0 && !event.shiftKey ? selectedAxisMoveSource(hit) : undefined
  if (headerSource) {
    headerDrag.value = { ...headerSource, hit, pointerStart: headerSource.axis === SheetAxes.Row ? position.y : position.x,
      moved: false, copy: event.ctrlKey || event.metaKey, allowed: true, revision: props.workbookRevision }
    lastPointer = position
    dragScrollState = createSheetDragScrollState(geometry.value, viewport.value, position)
    gesturePointerId = event.pointerId
    root.value?.setPointerCapture(event.pointerId)
    if (root.value) root.value.style.cursor = 'grab'
    return
  }
  if (hit.kind === 'fill-handle') {
    fillDrag = { source: { ...hit.range }, context: snapshotSheetFillGesture(fillGestureContext()), startPosition: position, moved: false }
    fillPreview.value = undefined
    lastPointer = position
    if (root.value) root.value.style.cursor = 'crosshair'
  } else if (hit.kind === 'outline-line') {
    if (event.button === 0 && !props.formulaReferencePick && !props.formatPainter) emit('select-header', hit, event)
    return
  } else if (hit.kind === 'outline-toggle') {
    const control = outlineToggleRects.value.find(control => control.axis === hit.axis && control.groupId === hit.groupId)
    if (control) changeOutlineControl(control)
  } else if (hit.kind === 'outline-level') {
    const control = outlineLevelButtons.value.find(control => control.axis === hit.axis && control.level === hit.level)
    if (control) changeOutlineLevel(control)
  } else if (hit.kind === 'resize-column' || hit.kind === 'resize-row') {
    if (!canUseAxisGesture()) return
    const axis = hit.kind === 'resize-column' ? SheetAxes.Column : SheetAxes.Row, index = hit.kind === 'resize-column' ? hit.column : hit.row
    const rect = geometry.value.cellRect(axis === SheetAxes.Row ? index : 0, axis === SheetAxes.Column ? index : 0, viewport.value, false)
    const start = axis === SheetAxes.Row ? rect.y : rect.x, size = axis === SheetAxes.Row ? rect.height : rect.width
    const origin = axis === SheetAxes.Row ? position.y : position.x
    resizeDrag.value = { axis, index, size: hit.size, origin, start, boundary: start + size, context: captureAxisGesture() }
    resizeCoordinate.value = origin; freezeHover.value = undefined; resizeHover.value = { axis, index }
  } else if (hit.kind === 'cell') {
    if (event.button === 0 && (event.ctrlKey || event.metaKey)) {
      const link = cellLinkAt(position, hit, true)
      if (link) { emit('open-hyperlink', link.key, link.offset, link, hyperlinkRequest(link.key)); return }
    }
    if (event.button === 0 && !event.ctrlKey && !event.metaKey && !event.shiftKey && !event.altKey) {
      pressedPicture = cellGalleryTarget(position, hit)
    }
    dragging = event.button === 0; lastPointer = position; lastSelectionDragKey = hit.key
    emit('select-cell', hit.key, event)
  } else {
    if (event.button === 0 && (hit.kind === SheetAxes.Row || hit.kind === SheetAxes.Column)) {
      headerSelectionDrag = { axis: hit.kind }; lastPointer = position
    }
    emit('select-header', hit, event)
  }
  if (event.button === 0 && (hit.kind === 'cell' || hit.kind === SheetAxes.Row || hit.kind === SheetAxes.Column || hit.kind === 'all')) {
    selectionPress = { pointerId: event.pointerId, sheetId: props.sheet.id, painter: Boolean(props.formatPainter), picture: pressedPicture }
  }
  if (event.button === 0 && (hit.kind === 'cell' || hit.kind === SheetAxes.Row || hit.kind === SheetAxes.Column || hit.kind === 'fill-handle')) {
    dragScrollState = createSheetDragScrollState(geometry.value, viewport.value, position)
  }
  gesturePointerId = event.pointerId
  root.value?.setPointerCapture(event.pointerId)
}
function extendPointerSelection(key: string): void {
  // The primary cell stays at the press origin; compare the moving endpoint,
  // including return-to-origin, rather than comparing against selectedKey.
  if (key === lastSelectionDragKey) return
  if (selectionPress) selectionPress.picture = undefined
  lastSelectionDragKey = key
  emit('extend-selection', key)
}
function onPointerMove(event: PointerEvent) {
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  if (!active || disposed || props.chartGestureActive?.() || gesturePointerId !== undefined && gesturePointerId !== event.pointerId) return
  if (props.freehandTool && props.freehandTool !== 'select') {
    if (freehandCanvas.inProgress()) {
      if (!freehandCanvas.current()) clearPointerGesture()
      else freehandCanvas.sample(event)
    }
    if (root.value) root.value.style.cursor = 'crosshair'
    return
  }
  if (canvasTableControls.value) {
    if (gesturePointerId !== undefined || event.buttons || !root.value) canvasTableControls.value.leave()
    else { const p = point(event); canvasTableControls.value.hover(p.x, p.y) }
  }
  if (gesturePointerId !== undefined) clearValidationHover()
  const axisDrag = resizeDrag.value ?? freezeDrag.value
  if (axisDrag) {
    if (gesturePointerId !== event.pointerId) return
    if (!axisGestureCurrent(axisDrag.context)) { clearPointerGesture(); return }
    const position = point(event), coordinate = axisDrag.axis === SheetAxes.Row ? position.y : position.x
    if (resizeDrag.value) resizeCoordinate.value = coordinate
    else if (freezeDrag.value) freezeDrag.value = { ...freezeDrag.value, moved: Math.abs(coordinate - freezeDrag.value.origin) >= 2,
      target: sheetFreezeDragTarget(geometry.value, viewport.value, axisDrag.axis, position) }
    if (root.value) root.value.style.cursor = freezeDrag.value ? 'grabbing' : axisDrag.axis === SheetAxes.Row ? 'row-resize' : 'col-resize'
    return
  }
  resizeHover.value = undefined; freezeHover.value = undefined
  if (formulaReferencePress) {
    if (gesturePointerId === event.pointerId) { lastPointer = point(event); updateFormulaReferenceDrag(lastPointer); queueRender() }
    return
  }
  if (onSlicerAntScrollMove(event)) { clearValidationHover(); return }
  const position = point(event)
  if (dragging) {
    lastPointer = position
    const hit = geometry.value.hitTest(Math.max(geometry.value.headerWidth + 1, Math.min(viewport.value.width - 1, position.x)),
      Math.max(geometry.value.headerHeight + 1, Math.min(viewport.value.height - 1, position.y)), viewport.value)
    if (hit?.kind === 'cell') extendPointerSelection(hit.key)
    queueRender()
    return
  }
  const guide = gesturePointerId === undefined && !drawingCanvas.hasGesture() && !shapeHandles.hasGesture() && !smartArtCanvas.hasGesture() && canUseAxisGesture()
    ? freezeGuideAt(position) : undefined
  if (guide) {
    retireChartHover(); freezeHover.value = guide
    drawingHover('grab'); return
  }
  if (smartArtCanvas.move(position, event)) { retireChartHover(); drawingHover(); return }
  if (shapeHandles.move(position, event)) { retireChartHover(); drawingHover(); return }
  if (drawingCanvas.move(position, event)) { retireChartHover(); drawingHover(drawingCanvas.dragCursor()); return }
  if (imageCanvas.move(position, event)) { retireChartHover(); drawingHover(imageCanvas.cursorAt(position, event.pointerType)); return }
  if (richTextPress) { updateRichTextPointer(position); return }
  if (!props.readOnly && gesturePointerId === undefined) {
    const chartControl = hitChartResizeControl(position, event.pointerType)
    if (chartControl) { retireChartHover(); drawingHover(chartControl.cursor); return }
    const control = shapeHandles.hit(position) ? 'crosshair' : drawingCanvas.controlCursor(position, event.pointerType)
    if (control) { retireChartHover(); drawingHover(control); return }
    const drawingHit = drawingCanvas.pick(position)
    const sharedBody = drawingHit && drawingCanvas.sharedControls.value && props.selectedDrawingRefs?.some(ref =>
      ref.kind === drawingHit.target.kind && ref.id === drawingHit.target.id)
    if (sharedBody && drawingHit && !['slicer', 'timeline'].includes(drawingHit.target.kind)) {
      retireChartHover(); drawingHover(drawingCanvas.bodyCursor(drawingHit.target)); return
    }
    const imageCursor = (!props.drawingScene || drawingHit?.target.kind === 'image' || imageCanvas.hasControlAt(position, event.pointerType))
      && imageCanvas.cursorAt(position, event.pointerType)
    if (imageCursor) { retireChartHover(); drawingHover(imageCursor); return }
    if (drawingHit?.leaf.kind === 'chart' && drawingHit.target.kind === 'chart') {
      retireChartHover(drawingHit.leaf.id); drawingHover(); emitChartEvent(event, drawingHit); return
    }
    if (drawingHit?.target.kind === 'group' || drawingHit?.target.kind === 'shape') {
      retireChartHover(); drawingHover(drawingCanvas.bodyCursor(drawingHit.target)); return
    }
  }
  retireChartHover()
  lastPointer = position
  if (pendingFillPress) { pendingFillPress.position = position; return }
  if (headerDrag.value || headerSelectionDrag) { updateHeaderGesture(position, event.ctrlKey || event.metaKey); return }
  if (slicerPress && ['period', 'timelineStart', 'timelineEnd', 'scroll'].includes(slicerPress.start.type)) {
    if (!currentSlicerGesture(slicerPress)) { clearPointerGesture(); return }
    const content = drawingContentPoint(position, undefined, slicerPress.pane)
    const hit = hitTestSlicerObjects([slicerPress.gesture.layout], content.x, content.y)
    if (hit?.id === slicerPress.hit.id) slicerPress.hit = hit
    return
  }
  if (fillDrag) updateFillDragTarget(position)
  if (root.value && !fillDrag) {
    const hover = geometry.value.hitTest(position.x, position.y, viewport.value)
    hoveredOutlineId.value = (hover?.kind === 'outline-line' || hover?.kind === 'outline-toggle') && canChangeOutline(hover.axis, hover.groupId)
      ? hover.groupId : undefined
    if ((cellNotesByAddress.value.size || cellThreadsByAddress.value.size) && hover?.kind === 'cell' && !props.editingKey) {
      const merge = geometry.value.mergeAt(hover.row, hover.column)
      hoveredNoteAddress.value = cellAddress(merge?.startRow ?? hover.row, merge?.startColumn ?? hover.column)
    } else hoveredNoteAddress.value = undefined
    const axisAllowed = canUseAxisGesture()
    freezeHover.value = axisAllowed ? freezeGuideAt(position) : undefined
    if (!freezeHover.value && axisAllowed && (hover?.kind === 'resize-row' || hover?.kind === 'resize-column')) {
      resizeHover.value = hover.kind === 'resize-row' ? { axis: 'row', index: hover.row } : { axis: 'column', index: hover.column }
    }
    const fillHandle = !props.readOnly && !props.formatPainter && (props.editingKey
      ? hitCellEditorFillHandle(geometry.value, props.editingKey, viewport.value, position.x, position.y)
      : hitSelectionFillHandle(geometry.value, currentFillRanges(), viewport.value, position.x, position.y))
    fillHandleHovered.value = Boolean(fillHandle)
    scheduleValidationHover(!props.editingKey && !fillHandle && hover?.kind === 'cell' ? hover.key : undefined)
    const picture = !fillHandle && !freezeHover.value && !resizeHover.value && cellGalleryTarget(position, hover)
    const link = !fillHandle && hover ? cellLinkAt(position, hover) : undefined
    if (link && !contextMenuOpen.value) scheduleHyperlinkPopup(link)
    else hideHyperlinkPopupSoon()
    const hasHyperlink = Boolean(link)
    root.value.style.cursor = picture ? 'zoom-in' : props.readOnly ? hasHyperlink || hover?.kind === 'outline-line' ? 'pointer' : 'cell' : freezeHover.value ? 'grab' : fillHandle ? 'crosshair' : hasHyperlink || hover?.kind === 'outline-line' || hover?.kind === 'outline-toggle' || hover?.kind === 'outline-level' ? 'pointer' : resizeHover.value?.axis === SheetAxes.Column ? 'col-resize' : resizeHover.value?.axis === SheetAxes.Row ? 'row-resize' : hover && selectedAxisMoveSource(hover) ? 'grab' : 'cell'
  }
}
function onPointerUp(event: PointerEvent) {
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  // ChartOverlay owns capture and the matching window-level up/cancel event.
  if (props.chartGestureActive?.()) return
  // Child editors and Ant controls may release their own capture while the root
  // still owns the active fill. A bubbled child loss cannot end that gesture.
  if (event.type === 'lostpointercapture' && event.target !== root.value) return
  if (freehandCanvas.inProgress() && gesturePointerId === event.pointerId) {
    const result = freehandCanvas.finish(event)
    clearPointerGesture()
    if (result) emit('freehand-finish', result)
    return
  }
  if (formulaReferencePress && gesturePointerId === event.pointerId) {
    const { owner, append } = formulaReferencePress
    if (event.type === 'pointerup') updateFormulaReferenceDrag(point(event))
    const picked = event.type === 'pointerup' ? formulaReferencePreview.value : undefined
    clearPointerGesture()
    if (picked) { lastReferencePickAt = event.timeStamp; emit('formula-reference', owner, picked, append) }
    return
  }
  if (onSlicerAntScrollUp(event)) return
  if (smartArtCanvas.end(point(event), event)) { clearPointerGesture(); return }
  if (shapeHandles.end(point(event), event)) { clearPointerGesture(); return }
  if (drawingCanvas.end(point(event), event)) { clearPointerGesture(); return }
  if (imageCanvas.end(point(event), event)) { clearPointerGesture(); return }
  if (gesturePointerId !== event.pointerId) return
  if (resizeDrag.value || freezeDrag.value) {
    const resize = resizeDrag.value, freeze = freezeDrag.value, context = (resize ?? freeze)!.context
    const current = event.type === 'pointerup' && axisGestureCurrent(context), position = point(event)
    clearPointerGesture()
    if (!current) return
    if (resize) {
      const result = sheetAxisResizePreview(resize, context.viewport, resize.axis === SheetAxes.Row ? position.y : position.x)
      if (result.moved && result.size !== resize.size) emit('context-command', resize.axis === SheetAxes.Row
        ? SHEET_AXIS_DIMENSION_COMMANDS.deltaRowHeight : SHEET_AXIS_DIMENSION_COMMANDS.deltaColumnWidth,
      { ...context.owner, ranges: context.ranges, ...(resize.axis === SheetAxes.Row
        ? { anchorRow: resize.index, deltaY: result.size - resize.size } : { anchorCol: resize.index, deltaX: result.size - resize.size }) })
    } else if (freeze && Math.abs((freeze.axis === SheetAxes.Row ? position.y : position.x) - freeze.origin) >= 2) {
      const target = sheetFreezeDragTarget(geometry.value, context.viewport, freeze.axis, position)
      emit('context-command', SET_SHEET_FREEZE_COMMAND, { ...context.owner, ...toSheetFreeze(target.freeze) })
    }
    return
  }
  if (richTextPress) {
    if (event.type === 'pointerup') updateRichTextPointer(point(event))
    clearPointerGesture(); return
  }
  if (pendingFillPress) { clearPointerGesture(); return }
  gesturePointerId = undefined
  dragScrollState = undefined
  const canceled = event.type !== 'pointerup'
  if (headerDrag.value) {
    const drag = headerDrag.value
    headerDrag.value = undefined; lastPointer = undefined
    if (root.value) root.value.style.cursor = ''
    if (root.value?.hasPointerCapture(event.pointerId)) root.value.releasePointerCapture(event.pointerId)
    queueRender()
    if (!canceled && drag.moved && drag.allowed && drag.destination !== undefined && !props.editingKey) {
      emit('context-command', `sheet.command.${drag.copy ? 'copy' : 'move'}-${drag.axis === SheetAxes.Row ? 'rows' : 'cols'}`, {
        sheetId: props.sheet.id, fromRange: drag.range, destinationIndex: drag.destination, expectedRevision: drag.revision,
      })
    } else if (!canceled && !drag.moved && !props.editingKey) {
      emit('select-header', drag.hit, event)
    }
    return
  }
  if (slicerPress) {
    const press = slicerPress
    slicerPress = undefined
    if (!canceled && currentSlicerGesture(press)) {
      const position = point(event)
      const content = drawingContentPoint(position, undefined, press.pane)
      const localContent = slicerObjectLocalPoint(press.gesture.layout, content)
      const hit = hitTestSlicerObjects([press.gesture.layout], content.x, content.y)
      if (timelineMenuId.value && hit?.type !== 'timelineLevel') closeSlicerLevel()
      if (press.start.type === 'move' || press.start.type === 'resize') {
        const layout = press.gesture.layout
        const dx = content.x - press.gesture.startPoint.x
        const dy = content.y - press.gesture.startPoint.y
        if (layout && !layout.model.lockedPosition && (Math.abs(dx) >= 1 || Math.abs(dy) >= 1)) {
          const next = slicerCanvasGestureGeometry(press.gesture, content, press.start.type)
          if (props.drawingScene) emit('drawing-command', SHEET_DRAWING_GROUP_COMMAND_IDS.transform, { sheetId: props.sheet.id,
            selection: [{ kind: layout.model.type, id: layout.id }], expectedSelection: props.selectedDrawingRefs ? [...props.selectedDrawingRefs] : undefined,
            expectedRevision: press.gesture.revision, delta: slicerCanvasGestureDelta(layout.geometry, next) })
          else emit('slicer-geometry', { slicerId: layout.id, geometry: next, expectedRevision: press.gesture.revision })
        }
      } else if (press.start.type === 'scroll' && press.start.part === 'thumb') {
        const layout = slicerLayouts.value.find(({ id }) => id === press.start.id)
        if (layout && layout.scrollbar && layout.scrollThumb) {
          const delta = layout.model.type === 'timeline' ? localContent.x - press.gesture.localStartPoint.x : localContent.y - press.gesture.localStartPoint.y
          const trackLength = layout.model.type === 'timeline' ? layout.scrollbar.width - layout.scrollThumb.width : layout.scrollbar.height - layout.scrollThumb.height
          const position = trackLength > 0 ? clampOffset(layout.scrollOffset + delta / trackLength * layout.maxScrollOffset, layout.maxScrollOffset) : 0
          if (layout.model.type === 'timeline') {
            const items = props.slicers?.find(control => control.model.id === layout.id)?.items ?? []
            const serial = timelineSerialAtOffset(items, layout.model.level ?? 'month', props.sheet.date1904 ?? false, position, layout.timeline)
            if (serial !== undefined) emit('slicer-scroll-to', { slicerId: layout.id, position: serial, expectedRevision: press.gesture.revision })
          } else emit('slicer-scroll-to', { slicerId: layout.id, position, expectedRevision: press.gesture.revision })
        }
      } else if (hit?.id === press.start.id) {
        if (press.start.type === 'clear' && hit.type === 'clear') emit('slicer-clear', hit.id, press.gesture.revision)
        else if (press.start.type === 'multiSelect' && hit.type === 'multiSelect') {
          const next = new Set(multiSelect.value)
          next.has(hit.id) ? next.delete(hit.id) : next.add(hit.id)
          multiSelect.value = next
        } else if (press.start.type === 'item' && hit.type === 'item') {
          emit('slicer-item', { slicerId: hit.id, value: hit.value, index: hit.index, anchorIndex: slicerAnchor.get(hit.id), ctrlKey: event.ctrlKey, metaKey: event.metaKey, shiftKey: event.shiftKey, multiSelect: multiSelect.value.has(hit.id), expectedRevision: press.gesture.revision })
          if (!event.shiftKey) slicerAnchor.set(hit.id, hit.index)
        } else if (press.start.type === 'period' && hit.type === 'period') {
          const layout = slicerLayouts.value.find(({ id }) => id === hit.id)
          const first = Math.min(press.start.index, hit.index), last = Math.max(press.start.index, hit.index)
          const periods = layout?.periods.filter(({ period }) => period.key >= first && period.key <= last).sort((a, b) => a.period.key - b.period.key)
          if (periods?.length && layout) emit('slicer-range', { slicerId: hit.id,
            range: timelineCanvasSelectionRange(layout.model, periods[0]!.period, periods[periods.length - 1]!.period, props.sheet.date1904 ?? false), expectedRevision: press.gesture.revision })
        } else if ((press.start.type === 'timelineStart' || press.start.type === 'timelineEnd') && (hit.type === 'period' || hit.type === 'timelineStart' || hit.type === 'timelineEnd')) {
          const layout = slicerLayouts.value.find(({ id }) => id === press.start.id)
          const period = hit.type === 'period' ? hit.period : layout?.periods.find(({ rect }) => localContent.x >= rect.x && localContent.x < rect.x + rect.width)?.period
          if (layout && period && Math.abs(localContent.x - press.gesture.localStartPoint.x) >= 1) {
            const range = timelineCanvasHandleRange(layout.model, period, press.start.type === 'timelineStart' ? 'start' : 'end', props.sheet.date1904 ?? false)
            if (range) emit('slicer-range', { slicerId: layout.id, range, expectedRevision: press.gesture.revision })
          }
        } else if (press.start.type === 'timelineLevel' && hit.type === 'timelineLevel') {
          if (timelineMenuId.value === hit.id) closeSlicerLevel(true)
          else {
            const pane = slicerControlPanes.value.find(pane => pane.layout.id === hit.id
              && (!press.pane || pane.pane.frozenX === press.pane.frozenX && pane.pane.frozenY === press.pane.frozenY))
            if (pane) { slicerMenuGesture = press.gesture; slicerMenuPaneKey.value = pane.key; timelineMenuId.value = hit.id }
          }
          queueRender()
        } else if (press.start.type === 'scroll' && hit.type === 'scroll' && press.start.part === 'track') {
          const layout = slicerLayouts.value.find(({ id }) => id === hit.id)
          if (layout && layout.scrollbar) {
            const coordinate = layout.model.type === 'timeline' ? localContent.x - layout.scrollbar.x : localContent.y - layout.scrollbar.y
            const extent = layout.model.type === 'timeline' ? layout.scrollbar.width : layout.scrollbar.height
            const position = clampOffset(Math.round(coordinate / Math.max(1, extent) * layout.maxScrollOffset), layout.maxScrollOffset)
            if (layout.model.type === 'timeline') {
              const items = props.slicers?.find(control => control.model.id === layout.id)?.items ?? []
              const serial = timelineSerialAtOffset(items, layout.model.level ?? 'month', props.sheet.date1904 ?? false, position, layout.timeline)
              if (serial !== undefined) emit('slicer-scroll-to', { slicerId: layout.id, position: serial, expectedRevision: press.gesture.revision })
            } else emit('slicer-scroll-to', { slicerId: layout.id, position, expectedRevision: press.gesture.revision })
          }
        }
      }
    }
    if (root.value?.hasPointerCapture(event.pointerId)) root.value.releasePointerCapture(event.pointerId)
    return
  }
  if (fillDrag && !canceled) updateFillDragTarget(point(event))
  const completedFill = fillDrag
  fillDrag = undefined
  fillPreview.value = undefined
  if (completedFill?.moved && !canceled && completedFill.target) {
    const { source, target } = completedFill
    const range = { startRow: source.startRow, endRow: source.endRow, startCol: source.startColumn, endCol: source.endColumn }
    if (resolveSheetFillTarget(range, sheetFillPointerTarget(range, target.row, target.column))) emit('fill-selection', source, target)
  }
  headerSelectionDrag = undefined
  dragging = false; lastPointer = undefined; lastSelectionDragKey = undefined
  const press = selectionPress
  if (press?.pointerId === event.pointerId) {
    selectionPress = undefined
    if (press.picture && !canceled && press.sheetId === props.sheet.id) {
      const position = point(event), hit = geometry.value.hitTest(position.x, position.y, viewport.value)
      const target = cellGalleryTarget(position, hit)
      if (target && target.key === press.picture.key && target.id === press.picture.id && target.resource === press.picture.resource) showCellGallery(target)
    }
    if (press.painter && !canceled) painterDoubleClickUntil = event.timeStamp + 600
    // Parent selection handlers update props after the native pointer event; defer application until those updates arrive.
    void nextTick(() => {
      if (!active || disposed || props.sheet.id !== press.sheetId) return
      const cell = parseAddress(props.selectedKey)
      const ranges = props.selectedRanges?.length ? props.selectedRanges.map(range => ({ ...range }))
        : cell ? [{ startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column }] : []
      emit('selection-end', { canceled: canceled || Boolean(props.editingKey), ranges, key: props.selectedKey })
    })
  }
  if (root.value?.hasPointerCapture(event.pointerId)) root.value.releasePointerCapture(event.pointerId)
}
function clearPointerGesture() {
  if (selectionPress) emit('selection-cancel')
  dragScrollState = undefined
  slicerPress = undefined
  slicerLevelPress = undefined
  cancelSlicerAntScroll()
  freehandCanvas.cancel()
  shapeHandles.cancel()
  smartArtCanvas.cancel()
  drawingCanvas.cancel()
  imageCanvas.cancel()
  const pointerId = gesturePointerId
  gesturePointerId = undefined
  richTextPress = undefined
  richTextPointer = undefined; stopRichTextDragScroll()
  formulaReferencePress = undefined; formulaReferencePreview.value = undefined
  selectionPress = undefined; dragging = false; lastSelectionDragKey = undefined; fillDrag = undefined; pendingFillPress = undefined; fillPreview.value = undefined; fillHandleHovered.value = false; lastPointer = undefined; slicerPress = undefined
  resizeDrag.value = undefined; resizeCoordinate.value = undefined; resizeHover.value = undefined; freezeDrag.value = undefined; freezeHover.value = undefined
  headerDrag.value = undefined; headerSelectionDrag = undefined
  if (root.value) root.value.style.cursor = ''
  if (pointerId !== undefined && root.value?.hasPointerCapture(pointerId)) root.value.releasePointerCapture(pointerId)
  queueRender()
}
function onDoubleClick(event: MouseEvent) {
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  if (props.freehandTool && props.freehandTool !== 'select') { event.preventDefault(); return }
  if (galleryImage.value) { event.preventDefault(); return }
  if (props.readOnly) {
    const position = point(event)
    if (!drawingCanvas.pick(position) && !imageCanvas.hitIdAt(position)) {
      const image = cellGalleryTarget(position, geometry.value.hitTest(position.x, position.y, viewport.value), true)
      if (image) showCellGallery(image)
    }
    event.preventDefault(); return
  }
  if (richTextEditorScene.value && props.editingKey && !composing.value) {
    const position = point(event), scene = richTextEditorScene.value, clip = scene.clip
    if (position.x >= clip.x && position.x <= clip.x + clip.width && position.y >= clip.y && position.y <= clip.y + clip.height) {
      const offset = hitSheetRichTextEditor(scene, position.x, position.y)
      if (offset !== undefined) {
        const word = sheetRichTextEditorWord(props.editValue, Math.min(offset, Math.max(0, props.editValue.length - 1)))
        event.preventDefault(); event.stopPropagation(); preferredEditorX = undefined
        selectEditorText(word.start, word.end)
      }
      return
    }
  }
  if ((event.target as HTMLElement).closest('input, textarea')) return
  if (props.formulaReferencePick || props.formatPainter || event.timeStamp < painterDoubleClickUntil
    || event.timeStamp - lastReferencePickAt < 600) { event.preventDefault(); return }
  const p = point(event)
  const possibleEmbed = drawingCanvas.pick(p)?.leaf
  if (possibleEmbed?.kind === 'shape' && readOfficeEmbeddedSheetDrawing(props.sheet.shapes?.find(shape => shape.id === possibleEmbed.id)?.metadata)) {
    event.preventDefault()
    event.stopPropagation()
    emit('open-embedding', possibleEmbed.id)
    return
  }
  if (possibleEmbed?.kind === 'shape' && oleEditorLabel(possibleEmbed.id)) {
    event.preventDefault()
    event.stopPropagation()
    openOleEditor(possibleEmbed.id)
    return
  }
  if (drawingCanvas.enterGroup(p)) { event.preventDefault(); event.stopPropagation(); return }
  const drawingHit = drawingCanvas.pick(p)
  if (drawingHit?.leaf.kind === 'shape') { const wasInside = !!smartArtCanvas.parent.value; if (smartArtCanvas.enter(drawingHit.leaf.id, p)) { if (wasInside) smartArtCanvas.openText(); event.preventDefault(); event.stopPropagation(); return }; emit('select-drawing', drawingHit.leaf); shapeAction(SHEET_SHAPE_COMMANDS.editText, { shapeId: drawingHit.leaf.id }); event.preventDefault(); event.stopPropagation(); return }
  if (drawingHit?.leaf.kind === 'chart') { emitChartEvent(event, drawingHit); return }
  if (imageCanvas.editAt(p, true)) { event.preventDefault(); event.stopPropagation(); return }
  const content = drawingContentPoint(p, drawingHit)
  const slicerHit = hitTestSlicerObjects(slicerLayouts.value, content.x, content.y)
  if (slicerHit) { emit('slicer-settings', slicerHit.id); return }
  const source = hitSelectionFillHandle(geometry.value, currentFillRanges(), viewport.value, p.x, p.y)
  if (source) {
    const targetRow = detectSheetFillDownEndRow(source, props.sheet)
    if (targetRow !== undefined) emit('fill-selection', source, { row: targetRow, column: source.endColumn })
    return
  }
  const hit = geometry.value.hitTest(p.x, p.y, viewport.value)
  const picture = cellGalleryTarget(p, hit, true)
  if (picture) { event.preventDefault(); event.stopPropagation(); showCellGallery(picture); return }
  if (hit?.kind === 'cell') {
    const range = activeArrayFormulaRange(props.sheet, hit.key), user = props.currentUserId ?? 'local-user'
    if (range && (!canViewWorksheetProtection(props.sheet, user) || !canViewProtectedRanges(props.sheet, [range], user))) return
    emit('edit-cell', formulaSpillEditorKey(props.sheet, hit.key))
  }
  else if (hit?.kind === 'resize-row' || hit?.kind === 'resize-column') emit('context-command',
    hit.kind === 'resize-row' ? 'sheet.command.auto-fit-row' : 'sheet.command.auto-fit-column', {
      sheetId: props.sheet.id, index: hit.kind === 'resize-row' ? hit.row : hit.column,
    })
}

function onContextMenu(event: MouseEvent) {
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  const target = event.target as Element | null
  if (event.defaultPrevented || !active || disposed || composing.value || smartArtCanvas.composing.value || props.imageInteractionBlocked
    || target?.nodeType === 1 && target.closest('input,textarea,select,[contenteditable],[role="textbox"]')) return
  event.preventDefault()
  if (!root.value) return
  const { x: localX, y: localY } = point(event)
  const drawingHit = props.readOnly ? undefined : drawingCanvas.pick({ x: localX, y: localY })
  const origin = captureDrawingUi(), desired = drawingHit && (props.selectedDrawingRefs?.some(ref => ref.kind === drawingHit.target.kind && ref.id === drawingHit.target.id)
    ? props.selectedDrawingRefs : [drawingHit.target])
  if (!props.readOnly && drawingCanvas.selectAt({ x: localX, y: localY })) {
    contextMenuOpen.value = false; drawingContextPosition.value = { x: localX, y: localY }
    if (desired) openDrawingContextAfterSelection({ x: localX, y: localY }, origin, desired)
    return
  }
  if (drawingHit?.leaf.kind === 'chart') { emitChartEvent(event, drawingHit); return }
  const imageHitId = imageCanvas.hitIdAt({ x: localX, y: localY }), imageDesired = imageHitId
    ? imageSelectionIds.value.includes(imageHitId) ? [...imageSelectionIds.value] : [imageHitId] : undefined
  if (!props.readOnly && imageCanvas.selectAt({ x: localX, y: localY })) {
    contextMenuOpen.value = false
    if (desired) openDrawingContextAfterSelection({ x: localX, y: localY }, origin, desired)
    else if (imageDesired) openDrawingContextAfterSelection({ x: localX, y: localY }, origin, [], imageDesired)
    return
  }
  const content = drawingContentPoint({ x: localX, y: localY }, drawingHit)
  const slicerHit = props.readOnly ? undefined : hitTestSlicerObjects(slicerLayouts.value, content.x, content.y)
  if (slicerHit) { emit('select-slicer', slicerHit.id); emit('slicer-settings', slicerHit.id); return }
  const actual = geometry.value.hitTest(localX, localY, viewport.value)
  const hit = actual?.kind === 'resize-row' ? { kind: 'row' as const, row: actual.row }
    : actual?.kind === 'resize-column' ? { kind: 'column' as const, column: actual.column } : actual
  if (!hit) { contextMenuOpen.value = false; return }
  contextMenuHit.value = hit
  contextMenuPosition.value = { x: event.clientX, y: event.clientY }
  contextMenuOpen.value = true
}
function changeInputComposition(value: boolean): void {
  composing.value = value
  emit('composition-change', value)
}
function onInputKeydown(event: KeyboardEvent) {
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  if (!(event.target instanceof HTMLElement) || !root.value?.contains(event.target)) return
  if (!event.defaultPrevented && !composing.value && !event.isComposing && event.keyCode !== 229) emit('editor-keydown', event)
}
function openValidationFromKey(event: KeyboardEvent): boolean {
  if (props.readOnly || !active || disposed || composing.value || event.isComposing || event.keyCode === 229 || event.defaultPrevented
    || !event.altKey || event.ctrlKey || event.metaKey || event.key !== 'ArrowDown' || props.formatPainter
    || props.selectedDrawingRefs?.length || !props.validationCellEntry || props.validationCellEntry.disabled) return false
  if (!props.validationCellEntry.open()) return false
  event.preventDefault(); event.stopPropagation(); return true
}
function onEditorKeydownCapture(event: KeyboardEvent): void {
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  if (!(event.target as HTMLElement).closest('.canvas-cell-input')) return
  nativeInput.capture(event, 'selection')
  // Capture before AutoComplete's option list can interpret an IME Enter or Alt+Enter as a choice.
  if (composing.value || event.isComposing || event.keyCode === 229) {
    if (event.key === 'Enter' && !event.isComposing && event.keyCode !== 229) event.preventDefault()
    event.stopPropagation(); return
  }
  if (openValidationFromKey(event)) return
  const scene = richTextEditorScene.value, element = editorElement()
  if (scene && element && !event.ctrlKey && !event.metaKey && !event.altKey
    && ((!props.arrowEditCommits || event.shiftKey) && (event.key === 'ArrowUp' || event.key === 'ArrowDown') || event.key === 'Home' || event.key === 'End')) {
    const backward = element.selectionDirection === 'backward', start = element.selectionStart ?? 0, end = element.selectionEnd ?? start
    const current = backward ? start : end
    const next = moveSheetRichTextEditorCaret(scene, current, event.key, preferredEditorX === undefined ? undefined : preferredEditorX - editorScroll.value.left)
    if (next) {
      event.preventDefault(); event.stopPropagation()
      preferredEditorX = next.preferredX === undefined ? undefined : next.preferredX + editorScroll.value.left
      selectEditorText(event.shiftKey ? backward ? end : start : next.offset, next.offset, next.affinity)
    }
    return
  }
  preferredEditorX = undefined
  const action = sheetCellInputActionForKey(event)
  if (action === 'line-break' || action === 'commit-array') { event.stopPropagation(); emit('editor-keydown', event) }
}
function onEditValueChange(value: unknown): void {
  // Native events are captured before AutoComplete/Input emits change. Only the old isolated bridge uses value-only updates.
  if (inputSessionId()) return
  const draft = String(value ?? '')
  if (/[\r\n]/u.test(draft)) retainedMultiline.value = true
  emit('update:editValue', draft)
}
function onTextAreaChange(event: Event): void {
  if (event.target instanceof HTMLTextAreaElement) onEditValueChange(event.target.value)
}
function onNativeInputCapture(event: Event): void {
  if (event.target instanceof Element && event.target.closest('.cell-note-editor')) return
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  const target = event.target
  if (target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement) {
    if (target.closest('.canvas-cell-input') && /[\r\n]/u.test(target.value)) retainedMultiline.value = true
  }
  nativeInput.capture(event, 'input')
  editorCaretAffinity.value = 'downstream'; editorAffinityOffset = undefined
  preferredEditorX = undefined
  void nextTick(ensureRichEditorCaretVisible)
}
function onBeforeInputCapture(event: InputEvent): void {
  if (event.target instanceof Element && event.target.closest('.cell-note-editor')) return
  if (!officeEmbedHasInnerBoundary(root.value, event.target)) nativeInput.capture(event, 'beforeinput')
}
function onRootKeyup(event: KeyboardEvent): void {
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  if (!active || disposed || composing.value || !sheetDrawingKeyboardAllowed(event, { host: root.value })) {
    smartArtCanvas.cancelKeyboardPreview(); shapeHandles.cancelKeyboardPreview(); return
  }
  if (!smartArtCanvas.keyup(event)) shapeHandles.keyup(event)
}
function onCompositionCapture(event: CompositionEvent, value: boolean): void {
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  const target = event.target
  if (!(target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement) || !target.closest('.canvas-cell-input')) return
  nativeInput.capture(event, value ? 'compositionstart' : 'compositionend')
  if (value && richTextPress) clearPointerGesture()
  changeInputComposition(value)
  if (value) editorScroll.value = { left: target.scrollLeft, top: target.scrollTop }
  else {
    const sessionId = inputSessionId(), selection = { start: target.selectionStart ?? 0, end: target.selectionEnd ?? 0 }
    void nextTick(() => { nativeInput.reconcile(target, sessionId, selection); ensureRichEditorCaretVisible() })
  }
}
function onAutoCompleteSelect(value: unknown): void {
  if (!inputSessionId()) { onEditValueChange(value); return }
  const element = editorElement()
  if (element instanceof HTMLInputElement || element instanceof HTMLTextAreaElement) {
    nativeInput.replace(element, String(value ?? ''), undefined, 'insertReplacementText')
  }
}
function onEditorPasteCapture(event: ClipboardEvent): void {
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  const target = event.target
  if (!(target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement) || !target.closest('.canvas-cell-input')) return
  nativeInput.capture(event, 'selection')
  const text = event.clipboardData?.getData('text/plain')
  if (!text || !/[\r\n]/u.test(text) || composing.value) return
  event.preventDefault(); event.stopPropagation()
  const selection = { start: target.selectionStart ?? target.value.length, end: target.selectionEnd ?? target.value.length }
  const replacement = inputSessionId() ? nativeInput.replace(target, text, selection, 'insertFromPaste', target.value)
    : replaceSheetCellInputSelection(target.value, text, selection)
  if (!replacement) return
  if (!inputSessionId()) onEditValueChange(replacement.value)
  retainedMultiline.value = true
  focusEditor(replacement.selection)
}
function onEditorBlur(event: FocusEvent): void {
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  if (!(event.target instanceof HTMLElement) || !root.value?.contains(event.target)) return
  editorFocused.value = false
  if (richTextPress) clearPointerGesture()
  const next = event.relatedTarget
  if (next instanceof HTMLElement && next.closest('.canvas-cell-input, .formula-toolbar')) return
  if (props.keepEditFocus?.(next instanceof Element ? next : null)) return
  const key = props.editingKey, sessionId = inputSessionId()
  void nextTick(() => {
    if (!key || props.editingKey !== key || inputSessionId() !== sessionId || composing.value || swappingEditor) return
    const focused = document.activeElement
    if (focused instanceof HTMLElement && focused.closest('.canvas-cell-input, .formula-toolbar')) return
    if (props.keepEditFocus?.(focused)) return
    emit('finish-edit')
  })
}
// ONLYOFFICE sdkjs/common/clipboard_base.js installs native clipboard listeners
// on document. Chromium may target body when a non-editable Canvas host is focused.
// Route only that host's fallback event; ordinary inputs and other instances keep it.
function onDocumentClipboard(event: ClipboardEvent): void {
  const host = root.value, owner = host?.ownerDocument
  if (!host || !owner || !active || disposed || event.defaultPrevented || owner.activeElement !== host
    || event.target !== owner.body && event.target !== owner.documentElement && event.target !== owner) return
  onClipboard(event, event.type as 'copy' | 'cut' | 'paste')
}

function onClipboard(event: ClipboardEvent, kind: 'copy' | 'cut' | 'paste'): void {
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  if (props.readOnly && kind !== 'copy') { event.preventDefault(); return }
  if (event.defaultPrevented || !active || disposed || !(event.target instanceof Element)
    || event.target.closest('input, textarea, [contenteditable]:not([contenteditable="false"])')) return
  const ranges = (props.selectedRanges ?? []).map(range => ({ startRow: range.startRow, endRow: range.endRow,
    startCol: range.startColumn, endCol: range.endColumn }))
  const cell = parseAddress(props.selectedKey)
  if (!ranges.length && cell) ranges.push({ startRow: cell.row, endRow: cell.row, startCol: cell.column, endCol: cell.column })
  if (props.readOnly && (!canViewWorksheetProtection(props.sheet, props.currentUserId ?? 'local-user')
    || !canViewProtectedRanges(props.sheet, ranges, props.currentUserId ?? 'local-user'))) { event.preventDefault(); return }
  if (kind === 'copy') emit('copy', event)
  else if (kind === 'cut') emit('cut', event)
  else emit('paste', event)
}
function onShapeHandleFocusOut(event: FocusEvent): void {
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  if (!(event.relatedTarget instanceof Node) || !root.value?.contains(event.relatedTarget)) { shapeHandles.cancel(true); smartArtCanvas.focusOut() }
}
function onWheel(event: WheelEvent) {
  if (!active || event.defaultPrevented || officeEmbedHasInnerBoundary(root.value, event.target)) return
  const target = event.target instanceof Element ? event.target : undefined
  // Pinned and hover notes own their scroll area even before the textarea receives focus.
  if (target?.closest('.cell-note-preview, .cell-note-editor')) return
  if (active && event.ctrlKey && !props.editingKey && root.value?.contains(document.activeElement)
    && !target?.closest('input, textarea, [role="slider"]')) {
    event.preventDefault()
    const next = sheetZoomPercent(sheetWheelZoomRatio(props.zoom / 100, event))
    if (next !== props.zoom) emit('zoom', next)
    return
  }
  if (!props.readOnly && target?.closest('.canvas-cell-input') && !composing.value && richTextEditorScene.value) {
    event.preventDefault()
    const scale = event.deltaMode === 1 ? editFont.value.lineHeight : event.deltaMode === 2 ? editLayout.value?.clip.height ?? 1 : 1
    scrollRichEditor(editorScroll.value.left + (event.deltaX || (event.shiftKey ? event.deltaY : 0)) * scale,
      editorScroll.value.top + (event.shiftKey ? 0 : event.deltaY * scale))
    return
  }
  if (target?.closest('input, textarea')) return
  if (!props.readOnly && (props.drawingScene?.objects.length || props.slicers?.length)) {
    const position = point(event), drawingHit = drawingCanvas.pick(position)
    if (drawingHit?.leaf.kind === 'chart') emitChartEvent(event, drawingHit)
    else if (props.slicers?.length) {
      const content = drawingContentPoint(position, drawingHit)
      const hit = hitTestSlicerObjects(drawingHit ? slicerLayouts.value.filter(layout => layout.id === drawingHit.leaf.id) : slicerLayouts.value, content.x, content.y)
      if (hit) { scrollSlicerWheel(event, hit.id); return }
    }
  }
  const scroll = scroller.value
  if (!scroll || viewportRestorePending || !event.cancelable || event.defaultPrevented || event.ctrlKey || event.metaKey || !target || !root.value?.contains(target)
    || target.closest('.ant-dropdown, .ant-popover, [role="dialog"], .sheet-filter-menu, .sheet-pivot-filter')) return
  // Scroll in DOM viewport pixels; native scrollbar drags still reach onScroll.
  const mode = event.deltaMode
  const scaleX = mode === 1 ? 24 : mode === 2 ? viewport.value.width : 1
  const scaleY = mode === 1 ? 24 : mode === 2 ? viewport.value.height : 1
  const left = wheelRemainderX + (event.shiftKey ? sheetShiftWheelDistance(event.deltaX, event.deltaY) : event.deltaX) * scaleX
  const top = wheelRemainderY + (event.shiftKey ? 0 : event.deltaY * scaleY)
  if (!Number.isFinite(left) || !Number.isFinite(top)) return
  event.preventDefault()
  // A reverse gesture can consume the entire remainder without moving.
  wheelRemainderX = 0; wheelRemainderY = 0
  if (left || top) {
    // Native offsets may be quantized to physical pixels at fractional DPR.
    // Retain the unapplied distance, including native rounding, across events.
    // Clamp the intended offset first so movement past an edge cannot build up
    // a backlog that delays scrolling in the opposite direction.
    const targetLeft = Math.max(0, Math.min(scroll.scrollWidth - scroll.clientWidth, scroll.scrollLeft + left))
    const targetTop = Math.max(0, Math.min(scroll.scrollHeight - scroll.clientHeight, scroll.scrollTop + top))
    scroll.scrollBy({ left: targetLeft - scroll.scrollLeft, top: targetTop - scroll.scrollTop, behavior: 'instant' })
    wheelRemainderX = targetLeft - scroll.scrollLeft; wheelRemainderY = targetTop - scroll.scrollTop
    onScroll()
  }
}
function scrollSlicerWheel(event: WheelEvent, id: string): void {
  event.preventDefault()
  const layout = slicerLayouts.value.find(item => item.id === id)
  if (!layout || !event.deltaY) return
  if (layout.model.type === 'timeline') {
    const step = Math.max(1, Math.round(Math.abs(event.deltaY) / 100))
    const items = props.slicers?.find(control => control.model.id === layout.id)?.items ?? []
    const position = timelineSerialAtOffset(items, layout.model.level ?? 'month', props.sheet.date1904 ?? false, layout.scrollOffset + Math.sign(event.deltaY) * step, layout.timeline)
    if (position !== undefined) emit('slicer-scroll-to', { slicerId: layout.id, position, expectedRevision: props.workbookRevision })
  } else {
    const columns = Math.max(1, layout.model.columnCount ?? 1)
    const step = Math.max(1, Math.round(Math.abs(event.deltaY) / Math.max(1, layout.model.rowHeight ?? 24))) * columns
    emit('slicer-scroll-to', { slicerId: layout.id, position: clampOffset(layout.scrollOffset + Math.sign(event.deltaY) * step, layout.maxScrollOffset), expectedRevision: props.workbookRevision })
  }
}
function clampOffset(value: number, max: number): number { return Math.min(max, Math.max(0, Math.round(value))) }
const selectAllCells = useSheetSelectAll()
function onKeydown(event: KeyboardEvent) {
  if (officeEmbedHasInnerBoundary(root.value, event.target)) return
  if (!active || disposed || composing.value || !sheetDrawingKeyboardAllowed(event, { host: root.value })) return
  if (!event.defaultPrevented && (event.ctrlKey || event.metaKey) && !event.shiftKey && !event.altKey && event.key.toLowerCase() === 'a'
    && !event.isComposing && event.keyCode !== 229 && event.target === root.value && !props.editingKey && !props.formulaReferencePick
    && !props.formatPainter && !props.selectedDrawingRefs?.length && !imageSelectionIds.value.length && !props.selectedSlicerId && !chartPage.value
    && !props.chartGestureActive?.() && gesturePointerId === undefined && !smartArtCanvas.composing.value
    && selectAllCells?.({ expandToGapFirst: true, loop: true })) {
    event.preventDefault(); event.stopPropagation(); return
  }
  if (event.key === 'Escape' && !event.isComposing && event.keyCode !== 229) dismissHyperlinkPopup()
  if ((event.key === 'ContextMenu' || event.key === 'F10' && event.shiftKey) && !event.ctrlKey && !event.metaKey && !event.altKey
    && event.target === root.value && root.value && !props.editingKey && !props.formatPainter && !props.imageInteractionBlocked
    && !props.selectedDrawingRefs?.length && !imageSelectionIds.value.length && !props.selectedSlicerId && !chartPage.value
    && !props.chartGestureActive?.() && gesturePointerId === undefined && !smartArtCanvas.composing.value) {
    const point = parseAddress(props.selectedKey)
    if (!point) return
    event.preventDefault(); event.stopPropagation()
    const bounds = root.value.getBoundingClientRect()
    const cell = geometry.value.cellRect(point.row, point.column, viewport.value)
    const scaleX = bounds.width / (root.value.offsetWidth || bounds.width || 1)
    const scaleY = bounds.height / (root.value.offsetHeight || bounds.height || 1)
    contextMenuHit.value = sheetContextMenuSelectionHit({ kind: 'cell', key: props.selectedKey, ...point }, contextSelection.value, props.sheet)
    contextMenuPosition.value = { x: bounds.left + Math.min(bounds.width, Math.max(0, cell.x * scaleX)),
      y: bounds.top + Math.min(bounds.height, Math.max(0, (cell.y + cell.height) * scaleY)) }
    contextMenuOpen.value = true
    return
  }
  if (props.chartGestureActive?.()) {
    const chart = props.selectedDrawingRefs?.length === 1 && props.selectedDrawingRefs[0]?.kind === 'chart' ? props.selectedDrawingRefs[0] : undefined
    if (chart) emit('chart-event', event, chart.id, { scrollLeft: viewport.value.scrollLeft, scrollTop: viewport.value.scrollTop,
      headerWidth: geometry.value.headerWidth, headerHeight: geometry.value.headerHeight })
    event.preventDefault(); event.stopPropagation()
    return
  }
  if (props.freehandTool && props.freehandTool !== 'select' && event.key === 'Escape' && !event.isComposing) {
    event.preventDefault(); event.stopPropagation()
    clearPointerGesture()
    emit('freehand-exit')
    return
  }
  if (chartPage.value && event.target === root.value && !props.selectedDrawingRefs?.length
    && !(event.ctrlKey || event.metaKey) && event.key !== 'Escape') {
    event.preventDefault(); event.stopPropagation(); return
  }
  if (props.readOnly) {
    if (event.key === 'Escape') {
      clearPointerGesture(); contextMenuOpen.value = false
      if (props.selectedDrawingRefs?.length) emit('select-drawing')
      else if (props.selectedImageId) emit('select-image')
      event.preventDefault(); event.stopPropagation()
    }
    if (event.key === 'Delete' || event.key === 'Backspace' || event.key === 'F2'
      || (event.ctrlKey || event.metaKey) && /^(?:x|v|z|y)$/iu.test(event.key)) {
      event.preventDefault(); event.stopPropagation()
    }
    return
  }
  if (!props.editingKey && event.target === root.value && event.key === ' ' && !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey
    && !composing.value && !event.isComposing && event.keyCode !== 229 && !props.formatPainter && !props.selectedDrawingRefs?.length) {
    const checkbox = checkboxControls.value.entries.get(props.selectedKey)
    if (checkbox && !checkbox.disabled) { event.preventDefault(); event.stopPropagation(); checkbox.activate(); return }
  }
  if (imageCanvas.isCropping.value && event.target === root.value && imageCanvas.keydown(event)) {
    if (event.key === 'Escape' || event.key === 'Enter') clearPointerGesture()
    return
  }
  if (!props.editingKey && openValidationFromKey(event)) return
  if (event.key === 'Escape' && !event.isComposing && event.keyCode !== 229 && (slicerAntScrollPress || slicerMenuGesture || slicerLevelPress)) {
    event.preventDefault(); event.stopPropagation(); cancelSlicerControl(props.selectedSlicerId ?? ''); return
  }
  if (event.key === 'Escape' && !event.isComposing && event.keyCode !== 229 && slicerPress) {
    slicerContentId.value = ''; timelineMenuId.value = ''
    event.preventDefault(); event.stopPropagation(); clearPointerGesture(); return
  }
  const selectedControl = props.selectedDrawingRefs?.length === 1 && ['slicer', 'timeline'].includes(props.selectedDrawingRefs[0]!.kind)
    ? props.selectedDrawingRefs[0] : undefined
  if (selectedControl && !props.editingKey && !event.isComposing && event.keyCode !== 229 && !event.ctrlKey && !event.metaKey && !event.altKey) {
    if ((event.key === 'Enter' || event.key === ' ') && slicerContentId.value !== selectedControl.id) {
      slicerContentId.value = selectedControl.id
      event.preventDefault(); event.stopPropagation(); queueRender(); return
    }
    if (event.key === 'Escape' && slicerContentId.value === selectedControl.id && timelineMenuId.value !== selectedControl.id) {
      slicerContentId.value = ''; event.preventDefault(); event.stopPropagation(); queueRender(); return
    }
  }
  if ((event.key === 'ContextMenu' || event.key === 'F10' && event.shiftKey) && !event.ctrlKey && !event.metaKey && !event.altKey
    && (drawingCanvas.sharedControls.value || imageSelectionIds.value.length) && !event.isComposing && event.keyCode !== 229) {
    const menu = drawingCanvas.menuPosition.value ?? imageCanvas.menuPosition.value
    if (menu) { event.preventDefault(); event.stopPropagation(); openDrawingContextMenu({ x: menu.left, y: menu.top + 34 }); return }
  }
  if (smartArtCanvas.keydown(event) || shapeHandles.keydown(event) || drawingCanvas.keydown(event) || imageCanvas.keydown(event)) {
    if (event.key === 'Escape') clearPointerGesture()
    return
  }
  const selectedChart = props.selectedDrawingRefs?.length === 1 && props.selectedDrawingRefs[0]?.kind === 'chart' ? props.selectedDrawingRefs[0] : undefined
  if (selectedChart && !props.editingKey && !props.imageInteractionBlocked) {
    emit('chart-event', event, selectedChart.id, {
      scrollLeft: geometry.value.sheetOriginX * viewport.value.zoom + viewport.value.scrollLeft,
      scrollTop: geometry.value.sheetOriginY * viewport.value.zoom + viewport.value.scrollTop,
      headerWidth: geometry.value.headerWidth, headerHeight: geometry.value.headerHeight })
    if (event.defaultPrevented) return
  }
  if (event.key === 'Escape' && !event.isComposing && event.keyCode !== 229 && (resizeDrag.value || freezeDrag.value || fillDrag || pendingFillPress || headerDrag.value || headerSelectionDrag)) {
    event.preventDefault(); event.stopPropagation(); clearPointerGesture(); return
  }
  if (!props.selectedSlicerId || props.editingKey || event.isComposing || event.keyCode === 229) return
  const layout = slicerLayouts.value.find(({ id }) => id === props.selectedSlicerId)
  if (!layout) return
  if (layout.model.type === 'slicer') {
    const visible = layout.items.map(item => item.index)
    if (!visible.length) return
    const current = focusedSlicerItems.value.get(layout.id) ?? visible[0]!
    const columns = Math.max(1, layout.model.columnCount ?? 1)
    let next = current
    if (event.key === 'ArrowDown') next += columns
    else if (event.key === 'ArrowUp') next -= columns
    else if (event.key === 'ArrowRight') next += 1
    else if (event.key === 'ArrowLeft') next -= 1
    else if (event.key === 'Home') next = 0
    else if (event.key === 'End') next = layout.totalItemCount - 1
    else if (event.key === 'Enter' || event.key === ' ') {
      const item = layout.items.find(candidate => candidate.index === current)
      if (item) {
        emit('slicer-item', { slicerId: layout.id, value: item.value, index: item.index, anchorIndex: slicerAnchor.get(layout.id), ctrlKey: event.ctrlKey, metaKey: event.metaKey, shiftKey: event.shiftKey, multiSelect: multiSelect.value.has(layout.id), expectedRevision: props.workbookRevision })
        if (!event.shiftKey) slicerAnchor.set(layout.id, item.index)
      }
      event.preventDefault(); event.stopPropagation(); return
    } else if (event.key === 'Escape') { multiSelect.value.delete(layout.id); event.preventDefault(); event.stopPropagation(); queueRender(); return }
    else return
    const bounded = Math.min(layout.totalItemCount - 1, Math.max(0, next))
    if (bounded < visible[0]! || bounded > visible.at(-1)!) {
      const startItem = bounded > visible.at(-1)! ? Math.max(0, bounded - layout.visibleCount + columns) : Math.floor(bounded / columns) * columns
      emit('slicer-scroll-to', { slicerId: layout.id, position: startItem, expectedRevision: props.workbookRevision })
    }
    focusedSlicerItems.value = new Map(focusedSlicerItems.value).set(layout.id, bounded)
  } else {
    const periods = layout.periods
    if (event.key === 'Escape' && timelineMenuId.value === layout.id) { closeSlicerLevel(true); event.preventDefault(); queueRender(); return }
    if (!periods.length) return
    const current = focusedTimelinePeriods.value.get(layout.id) ?? periods[0]!.period.key
    if (timelineMenuId.value === layout.id) {
      const levels: TimelineLevel[] = ['year', 'quarter', 'month', 'day']
      const index = levels.indexOf(layout.model.level ?? 'month')
      if (event.key === 'Enter' || event.key === ' ') chooseSlicerLevel({ id: layout.id, level: levels[index]! })
      else if (event.key === 'ArrowDown' || event.key === 'ArrowRight') chooseSlicerLevel({ id: layout.id, level: levels[Math.min(3, index + 1)]! })
      else if (event.key === 'ArrowUp' || event.key === 'ArrowLeft') chooseSlicerLevel({ id: layout.id, level: levels[Math.max(0, index - 1)]! })
      else return
      closeSlicerLevel(); event.preventDefault(); event.stopPropagation(); queueRender(); return
    }
    if (event.key === 'ArrowRight' || event.key === 'ArrowLeft') {
      const delta = event.key === 'ArrowRight' ? 1 : -1
      const period = periods.find(item => item.period.key === current + delta) ?? periods[delta > 0 ? periods.length - 1 : 0]!
      focusedTimelinePeriods.value = new Map(focusedTimelinePeriods.value).set(layout.id, period.period.key)
    } else if (event.key === 'Home' || event.key === 'End') {
      const period = event.key === 'Home' ? periods[0]!.period : periods.at(-1)!.period
      focusedTimelinePeriods.value = new Map(focusedTimelinePeriods.value).set(layout.id, period.key)
    } else if (event.key === 'Enter' || event.key === ' ') {
      const period = periods.find(item => item.period.key === current)?.period
      if (period) emit('slicer-range', { slicerId: layout.id, range: timelineCanvasSelectionRange(layout.model, period, period, props.sheet.date1904 ?? false), expectedRevision: props.workbookRevision })
    } else return
  }
  event.preventDefault(); event.stopPropagation(); queueRender()
}
function focusEditor(selection?: { start: number; end: number }) {
  if (props.readOnly) { focus(); return }
  const key = props.editingKey, sessionId = inputSessionId(), request = ++editorFocusRequest
  editorHasPendingFocus = true
  void nextTick(() => {
    if (!key || props.editingKey !== key || inputSessionId() !== sessionId || request !== editorFocusRequest || !active || disposed) return
    editorHasPendingFocus = false
    input.value?.focus()
    // AutoComplete exposes focus but no selection API. Both native elements are owned by antdv-next.
    const element = editorElement()
    if (element instanceof HTMLInputElement || element instanceof HTMLTextAreaElement) {
      element.focus({ preventScroll: true })
      if (selection && !composing.value) element.setSelectionRange(selection.start, selection.end)
      element.dispatchEvent(new Event('select', { bubbles: true }))
    }
  })
}
function insertEditorText(text: string): void {
  if (props.readOnly) return
  const element = editorElement()
  if (!(element instanceof HTMLInputElement || element instanceof HTMLTextAreaElement)) return
  const selection = { start: element.selectionStart ?? element.value.length, end: element.selectionEnd ?? element.value.length }
  const replacement = inputSessionId() ? nativeInput.replace(element, text, selection, 'insertLineBreak', element.value)
    : replaceSheetCellInputSelection(element.value, text, selection)
  if (!replacement) return
  if (!inputSessionId()) onEditValueChange(replacement.value)
  if (/[\r\n]/u.test(replacement.value)) retainedMultiline.value = true
  focusEditor(replacement.selection)
}
function ensureVisible(address: string, range?: GridRange) {
  if (viewportRestorePending) { viewportReveal = { view: sheetViewKey.value, address, range }; return }
  if (range) address = sheetLinkRevealAddress(geometry.value, viewport.value, range)
  const cell = parseAddress(address), scroll = scroller.value
  if (!cell || !scroll) return
  const next = geometry.value.scrollForCell(cell.row, cell.column, viewport.value)
  scroll.scrollLeft = next.scrollLeft; scroll.scrollTop = next.scrollTop
  syncScrollViewport()
}
function focus() { root.value?.focus({ preventScroll: true }) }
const screenshotError = ref('')
function getScreenshot(raw: CellRange, includeHeaders = false, presentationType?: 'image/png' | 'image/jpeg' | 'image/webp'): string | false {
  if (!active || disposed || !root.value?.isConnected || !surface) return false
  const shapeCanvases: HTMLCanvasElement[] = []; let shapeBytes = 0
  try {
    const unitId = props.workbookId, sheetId = props.sheet.id, revision = props.workbookRevision, historyGeneration = props.workbookHistoryGeneration,
      userId = props.currentUserId
    const assertCurrent = () => {
      if (!active || disposed || !root.value?.isConnected || props.workbookId !== unitId || props.sheet.id !== sheetId
        || props.workbookRevision !== revision || props.workbookHistoryGeneration !== historyGeneration || props.currentUserId !== userId) {
        throw new Error('截图内容、用户或宿主已经更改。')
      }
    }
    if (document.fonts?.status === 'loading') throw new Error('截图字体仍在加载，请等待字体准备完成。')
    const range = normalizeSheetPrintRange(raw), canRead = (source: typeof props.sheet, target: CellRange) => {
      const merges = geometry.value.merges.filter(merge => target.startRow <= merge.endRow && target.endRow >= merge.startRow && target.startCol <= merge.endColumn && target.endCol >= merge.startColumn)
      return canViewWorksheetProtection(source, props.currentUserId ?? 'local-user') && canViewProtectedRanges(source, [target, ...merges.map(merge => ({ startRow: merge.startRow, endRow: merge.endRow, startCol: merge.startColumn, endCol: merge.endColumn }))], props.currentUserId ?? 'local-user')
    }
    if (!canRead(props.sheet, range)) throw new Error('没有读取完整截图区域的权限。')
    sparklineSamples.assertReady(range)
    conditionalStatistics.assertReady()
    conditionalExpressions.assertReady(range)
    const intersects = (target: CellRange) => target.startRow <= range.endRow && target.endRow >= range.startRow && target.startCol <= range.endCol && target.endCol >= range.startCol
    let overlays = [...props.overlayCommands ?? []]
    const chartIds: string[] = []
    for (const object of props.drawingScene?.objects ?? []) {
      if (!intersects(sheetDrawingGeometryRange(geometry.value, object.geometry))) continue
      if (!drawingVisible(object.ref, object.geometry)) throw new Error('没有读取截图图形完整范围的权限。')
      if (object.ref.kind === 'chart') chartIds.push(object.ref.id)
    }
    if (chartIds.length && props.chartScreenshotCommands) {
      const prepared = props.chartScreenshotCommands(chartIds), ids = new Set(chartIds)
      overlays = overlays.filter(command => command.drawingRef?.kind !== 'chart' || !ids.has(command.drawingRef.id))
      overlays.push(...prepared)
    }
    if (chartIds.some(id => !overlays.some(command => command.kind === 'image' && command.drawingRef?.kind === 'chart' && command.drawingRef.id === id))) {
      throw new Error('截图图表尚未加载，请先查看目标区域。')
    }
    assertCurrent()
    for (const shape of props.sheet.shapes ?? []) {
      const frame = props.drawingScene?.objects.find(object => object.ref.kind === 'shape' && object.ref.id === shape.id)?.geometry ?? shape.geometry
      if (shape.visible === false || !intersects(sheetDrawingGeometryRange(geometry.value, frame))) continue
      const ole = readOfficeOleOccurrence(shape.metadata)
      if (ole) {
        overlays.push(...officeOleCanvasCommands(ole, frame.width, frame.height,
          ole.attachmentId ? props.oleFiles?.[ole.attachmentId] : undefined).map(command => ({ ...command,
            matrix: frame.matrix, drawingRef: { kind: 'shape' as const, id: shape.id } })))
        continue
      }
      const shapes = (props.sheet.shapes ?? []).map(shape => ({ ...shape, geometry: props.drawingScene?.objects.find(object => object.ref.kind === 'shape' && object.ref.id === shape.id)?.geometry ?? shape.geometry }))
      const borrowed = shapeCanvas.borrowRaster({ ...shape, geometry: frame })
      const prepared = borrowed ?? prepareSheetPrintShape({ ...shape, geometry: frame }, 64 * 1024 * 1024 - shapeBytes, { imageSource: shapeCanvas.imageSource, connectors: { shapes } }); shapeBytes += prepared.bytes
      if (!borrowed) shapeCanvases.push(prepared.canvas)
      overlays.push(prepared.command)
    }
    const slicers = slicerObjectLayouts(geometry.value, props.slicers ?? [], props.sheet.date1904 ?? false, region.value).filter(layout => intersects(sheetDrawingGeometryRange(geometry.value, layout.geometry)))
    if (slicers.some(layout => layout.dataStatus?.pending || layout.dataStatus?.error)) throw new Error('截图切片器数据尚未准备完成。')
    overlays.push(...slicerObjectDrawCommands(slicers, { theme: slicerTheme.value, styleProfiles: slicerStyleProfiles.value }))
    assertCurrent()
    const result = captureSheetScreenshot({ sheet: props.sheet, range, includeHeaders, presentationType, locale: region.value, imageSource: imageCanvas.sceneOptions.value.imageSource,
      overlayCommands: overlays, drawingOrder: drawingOrder.value, conditionalFormatScopes: conditionalStatistics.read.value,
      conditionalFormatFormulas: conditionalExpressions.read.value,
      canViewCell: (row, column) => canRead(props.sheet, { startRow: row, endRow: row, startCol: column, endCol: column }),
      checkboxState: (row, column) => { const value = props.validationCheckboxAt?.(row, column); return value ? { checked: value.checked } : undefined },
      sparklineContext: { ...sparklineRenderContext.value, canReadSource: (sheet, target, unitId) => {
        if (!canReadSparklineSource(sheet, target, unitId)) throw new Error('没有读取截图迷你图来源的权限。')
        return true
      } }, watermark: !!props.watermark, captureWatermark: (width, height) => watermarkCanvas.capture(width, height, 1.5) })
    assertCurrent()
    screenshotError.value = ''; return result
  } catch (error) { screenshotError.value = error instanceof Error ? error.message : '无法生成选区截图。'; return false }
  finally { for (const canvas of shapeCanvases) canvas.width = canvas.height = 1 }
}
function beginEmbeddingHostGesture(event: PointerEvent): void {
  if (!active || disposed || props.readOnly || props.editingKey || composing.value || props.imageInteractionBlocked || props.formatPainter) return
  clearPointerGesture(); drawingCanvas.begin(point(event), event)
}
defineSlots<{ hyperlink?(props: { anchor: ReturnType<typeof sheetHyperlinkAnchor> }): unknown; overlay(props: { geometry: SpreadsheetGeometry; viewport: GridViewport; scrollHost: typeof scrollEmbeddedHost;
  cancelGesture: typeof clearPointerGesture; focusGrid: typeof focus; hostPointer: typeof beginEmbeddingHostGesture }): unknown }>()
async function prepareScreenshot(range?: CellRange): Promise<void> {
  await Promise.all([sparklineSamples.ensurePrepared(range), conditionalStatistics.ensurePrepared(), conditionalExpressions.ensurePrepared(range)])
}
defineExpose({ cellNotePlacement, openTableSettings, captureLinkSelection, focusEditor, insertEditorText, ensureVisible, focus, featureSearchContext, getScreenshot, prepareScreenshot, renderOverlayFrame, getBackend: () => surface?.backend,
  getViewport: () => { syncScrollViewport(); return { ...viewport.value } },
  restoreScrollPosition,
  operateImageCrop: (...args: Parameters<typeof imageCanvas.operateImageCrop>) => props.readOnly
    ? { handled: false } : imageCanvas.operateImageCrop(...args),
  routeDrawingEvent, firstVisibleCell: () => geometry.value.firstVisibleCell(viewport.value), isShapeTextEditing:()=>!props.readOnly && !!smartArtCanvas.textEdit.value })
watch(() => props.readOnly, value => {
  if (!value) return
  clearPointerGesture(); resetSlicerInteraction(); imageCanvas.cancel(); drawingCanvas.cancel(); shapeHandles.cancel(); smartArtCanvas.cancel()
  contextMenuOpen.value = false; drawingContextOpen.value = false; pasteOptionsOpen.value = false
  editorFocusRequest++; editorHasPendingFocus = false; composing.value = false
}, { flush: 'sync' })
watch(scene, current => { if (current !== lastRenderedScene) queueRender() })
watch([() => props.workbookId, () => props.sheet.id, () => props.workbookRevision, () => props.workbookHistoryGeneration, () => props.currentUserId], () => { contextMenuOpen.value = false })
watch(() => [geometry.value.headerWidth, geometry.value.headerHeight] as const, ([headerWidth, headerHeight]) => {
  if (viewport.value.headerWidth !== headerWidth || viewport.value.headerHeight !== headerHeight) {
    viewport.value = { ...viewport.value, headerWidth, headerHeight }
  }
  forwardEvent('viewport-headers', { width: headerWidth, height: headerHeight })
  void nextTick(resize)
}, { immediate: true, flush: 'sync' })
watch([() => props.primaryChart, () => props.sheet.id, () => props.sheet.zoomToFit,
  () => props.sheet.chartSheet?.zoomToFit, () => viewport.value.width, () => viewport.value.height, () => props.zoom], () => {
  if (!active || disposed || !chartPage.value || !props.primaryChart
    || (props.sheet.zoomToFit ?? props.sheet.chartSheet?.zoomToFit) === false) return
  const zoomRatio = chartSheetFitRatio(props.primaryChart, viewport.value.width, viewport.value.height)
  if (zoomRatio === undefined || Math.abs(zoomRatio - props.zoom / 100) < 1e-8) return
  const element = scroller.value, sheetKey = sheetViewKey.value, primary = props.primaryChart
  const left = element?.scrollLeft, top = element?.scrollTop
  forwardEvent('chart-page-fit', { zoomRatio, accepted() {
    if (!active || disposed || !element || scroller.value !== element || sheetViewKey.value !== sheetKey
      || primary !== props.primaryChart || element.scrollLeft !== left || element.scrollTop !== top) return
    element.scrollLeft = element.scrollTop = 0
  } })
}, { flush: 'post' })
watch([() => geometry.value.sheetOriginX, () => geometry.value.sheetOriginY], ([x, y]) => {
  forwardEvent('viewport-origin', { x, y })
}, { immediate: true, flush: 'sync' })
watch([sheetViewKey, () => geometry.value.frozenRows, () => geometry.value.frozenColumns,
  () => geometry.value.frozenFirstRow, () => geometry.value.frozenFirstColumn],
([id, rows, columns, firstRow, firstColumn], [previousId, previousRows, previousColumns, previousFirstRow, previousFirstColumn]) => {
  if (id !== previousId || !active || !scroller.value) return
  if (columns !== previousColumns || firstColumn !== previousFirstColumn) scroller.value.scrollLeft = 0
  if (rows !== previousRows || firstRow !== previousFirstRow) scroller.value.scrollTop = 0
  syncScrollViewport()
})
watch(fullSize, () => { void nextTick(resize) })
watch([sheetViewKey, () => props.zoom], ([key], [previousKey]) => {
  if (key === previousKey && active && scroller.value && !viewportRestorePending) rememberViewport(scroller.value.scrollLeft, scroller.value.scrollTop)
  scheduleViewportRestore()
})
watch([() => props.editingKey, () => props.editSessionId], ([key]) => {
  changeInputComposition(false); retainedMultiline.value = false; editorHasPendingFocus = false; editorFocusRequest++
  editorScroll.value = { left: 0, top: 0 }; editorFocused.value = false; preferredEditorX = undefined
  editorCaretAffinity.value = 'downstream'; editorAffinityOffset = undefined
  if (richTextPress) clearPointerGesture()
  if (key) ensureVisible(key)
}, { flush: 'sync' })
watch(freehandOwner, () => {
  if (freehandCanvas.inProgress() && !freehandCanvas.current()) clearPointerGesture()
}, { flush: 'sync' })
watch(() => props.editValue, draft => {
  if (props.editingKey && /[\r\n]/u.test(draft)) retainedMultiline.value = true
  if (richTextPress && !richPressIsCurrent()) clearPointerGesture()
}, { flush: 'sync' })
watch([() => props.richTextEditorCell, () => props.editSelection, () => props.zoom], () => {
  void nextTick(ensureRichEditorCaretVisible)
})
watch(useMultilineEditor, () => {
  if (!props.editingKey) return
  const element = editorElement()
  const focused = element === document.activeElement
  const selection = element instanceof HTMLInputElement || element instanceof HTMLTextAreaElement
    ? { start: element.selectionStart ?? element.value.length, end: element.selectionEnd ?? element.value.length } : undefined
  const key = props.editingKey, sessionId = inputSessionId(), request = ++editorSwapRequest
  const focusRequest = editorFocusRequest, preserveSelection = !editorHasPendingFocus
  swappingEditor = true
  void nextTick(() => {
    if (key === props.editingKey && sessionId === inputSessionId() && focused && preserveSelection && focusRequest === editorFocusRequest) focusEditor(selection)
    void nextTick(() => { if (request === editorSwapRequest) swappingEditor = false })
  })
})
watch(sheetViewKey, () => {
  pasteOptionsOpen.value = false
  resetSlicerInteraction()
  clearPointerGesture()
}, { flush: 'sync' })
watch(() => [props.workbookId, props.sheet.id, props.sheet.freeze?.rows ?? 0, props.sheet.freeze?.columns ?? 0,
  props.sheet.freeze?.firstRow ?? 0, props.sheet.freeze?.firstColumn ?? 0] as const, (next, previous) => {
  if (!active || disposed || !scroller.value || next[0] !== previous[0] || next[1] !== previous[1]) return
  // Only the committed split resets its scrolling axis.
  if (next[2] !== previous[2] || next[4] !== previous[4]) scroller.value.scrollTop = 0
  if (next[3] !== previous[3] || next[5] !== previous[5]) scroller.value.scrollLeft = 0
  syncScrollViewport()
}, { flush: 'post' })
watch([() => props.slicers?.[0]?.model.unitId, () => props.currentUserId], () => {
  resetSlicerInteraction()
  clearPointerGesture()
}, { flush: 'sync' })
watch(() => slicerLayouts.value.filter(layout => layout.model.type === 'slicer' && !layout.dataStatus?.error
  && layout.items.length < Math.min(layout.visibleCount, Math.max(0, layout.totalItemCount - layout.scrollOffset)))
  .map(layout => ({ slicerId: layout.id, start: layout.scrollOffset, count: layout.visibleCount, expectedRevision: props.workbookRevision })),
  requests => { for (const request of requests) emit('slicer-window', request) }, { immediate: true, flush: 'post' })
watch([() => props.selectedSlicerId, () => props.selectedDrawingRefs?.map(ref => `${ref.kind}:${ref.id}`).join('|'),
  () => props.editingKey, () => props.imageInteractionBlocked, () => props.formatPainter], () => {
  const ref = props.selectedDrawingRefs?.length === 1 ? props.selectedDrawingRefs[0] : undefined
  if (props.editingKey || props.imageInteractionBlocked || props.formatPainter || slicerContentId.value !== props.selectedSlicerId
    || props.selectedDrawingRefs && (!ref || !['slicer', 'timeline'].includes(ref.kind) || ref.id !== slicerContentId.value)) {
    slicerContentId.value = ''; closeSlicerLevel()
  }
  if (slicerPress && !currentSlicerGesture(slicerPress)) clearPointerGesture()
  if (slicerAntScrollPress && !currentSlicerControl(slicerAntScrollPress.gesture)) clearPointerGesture()
  if (slicerMenuGesture && !currentSlicerControl(slicerMenuGesture)) closeSlicerLevel()
  // The selected owner and its drawing refs are separate props from the same
  // parent render. Validate them together after Vue has published both.
}, { flush: 'post' })
watch(viewport, () => {
  clearPivotFilter()
  if (resizeDrag.value || freezeDrag.value) clearPointerGesture()
  if (slicerPress && !currentSlicerGesture(slicerPress) || slicerAntScrollPress && !currentSlicerControl(slicerAntScrollPress.gesture)) clearPointerGesture()
  if (slicerMenuGesture && !currentSlicerControl(slicerMenuGesture)) closeSlicerLevel()
  if (slicerLevelPress && !currentSlicerControl(slicerLevelPress)) slicerLevelPress = undefined
}, { flush: 'sync' })
watch([() => props.sheet, () => props.workbookRevision, () => props.workbookHistoryGeneration, () => props.readOnly, () => props.editingKey, () => props.editSessionId], () => {
  // The commit acknowledgement is checked after Vue publishes the edit props.
  // The resulting workbook view can be published again at the same revision.
  if (pendingFillPress && pendingFillPress.origin.sheetId === props.sheet.id) return
  if (fillDrag && props.workbookRevision !== undefined && !props.readOnly
    && sheetFillGestureStillCurrent(fillDrag.context, fillGestureContext())) return
  clearPointerGesture()
  if (slicerMenuGesture && !currentSlicerControl(slicerMenuGesture)) closeSlicerLevel()
}, { flush: 'sync' })
watch([() => props.selectedKey, () => props.selectedRanges], () => {
  if (resizeDrag.value || freezeDrag.value) clearPointerGesture()
  const current = fillGestureContext()
  if (pendingFillPress && !sheetFillGestureSelectionMatches(pendingFillPress.origin, current)
    || fillDrag && !sheetFillGestureStillCurrent(fillDrag.context, current)) clearPointerGesture()
}, { flush: 'sync' })
watch([slicerControlPanes, () => props.workbookRevision, () => props.selectedSlicerId,
  () => props.sheet.id, () => props.currentUserId], restorePendingSlicerSliderFocus, { flush: 'post' })
watch(() => props.formulaReferencePick?.owner, owner => {
  if (formulaReferencePress && formulaReferencePress.owner !== owner) clearPointerGesture()
})
watch([() => props.zoom, () => props.formatPainter], () => {
  if (fillDrag || pendingFillPress || richTextPress || formulaReferencePress || resizeDrag.value || freezeDrag.value) clearPointerGesture()
}, { flush: 'sync' })
watch([pasteOptionsPosition, () => props.pasteOptions, () => props.workbookRevision, () => props.sheet,
  () => JSON.stringify(props.selectedRanges)], () => { pasteOptionsOpen.value = false }, { flush: 'sync' })
watch([() => props.sheet.id, () => props.currentUserId, () => props.copyRange, () => props.editingKey], () => {
  copyDashOffset.value = 0; queueRender()
})
watch(() => props.formatPainter, () => { copyDashOffset.value = 0; queueRender() })
watch([useRichTextEditor, editorFocused, composing, reducedMotion, () => props.editingKey, () => props.editSessionId,
  () => props.editSelection?.start, () => props.editSelection?.end, () => props.editValue, editorCaretAffinity], restartCaretBlink)
watch(hoveredOutlineId, queueRender)
watch([() => props.sheet, () => props.readOnly, () => props.currentUserId, () => viewport.value.scrollTop, () => viewport.value.scrollLeft], () => { hoveredOutlineId.value = undefined })
watch(canvasThemeColors, queueRender)
watch([() => smartArtCanvas.menuPosition.value, () => drawingCanvas.menuPosition.value, () => imageCanvas.menuPosition.value,
  () => props.shapeToolbarVisible, viewport, token], drawingToolbarObstacles.schedule, { flush: 'post' })
onMounted(async () => {
  if (!canvasHost.value) return
  reducedMotionQuery = window.matchMedia('(prefers-reduced-motion: reduce)')
  reducedMotion.value = reducedMotionQuery.matches
  reducedMotionQuery.addEventListener('change', onMotionPreference)
  document.addEventListener('visibilitychange', onCanvasVisibility)
  for (const kind of ['copy', 'cut', 'paste'] as const) document.addEventListener(kind, onDocumentClipboard)
  pasteFocusDocument = root.value?.ownerDocument ?? document
  pasteFocusDocument.addEventListener('focusin', onPasteOptionsFocusIn, true)
  slicerMenuDocument = root.value?.ownerDocument ?? document
  slicerMenuDocument.addEventListener('pointerdown', onSlicerMenuOutsidePointer, true)
  slicerMenuDocument.addEventListener('keydown', onSlicerMenuEscape, true)
  slicerMenuDocument.addEventListener('focusin', onSlicerSliderFocusIn, true)
  // Layout and navigation must be ready while the GPU adapter/pipeline is
  // still loading. Otherwise early name-box/keyboard navigation uses a 1px
  // viewport and silently fails to scroll to the selected cell.
  observer = new ResizeObserver(resize); observer.observe(root.value!); watchDevicePixelRatio(); window.addEventListener('resize', resize); window.visualViewport?.addEventListener('resize', resize); document.fonts?.addEventListener('loadingdone', onFontsChanged); resize()
  try {
    const created = await createRenderSurface(canvasHost.value, { onBackendChange: (backend, reason) => emit('backend-change', backend, reason) })
    if (disposed) { created.dispose(); return }
    surface = created
    if (active) resize()
    else surface.resize(0, 0, window.devicePixelRatio || 1)
  } catch (reason) {
    surfaceError.value = reason instanceof Error ? reason.message : String(reason)
  }
})
onActivated(() => { active = true; restartCaretBlink(); scheduleViewportRestore() })
onMounted(() => window.addEventListener('blur', onDrawingWindowBlur))
onUnmounted(() => window.removeEventListener('blur', onDrawingWindowBlur))
onUnmounted(resetDrawingHover)
onDeactivated(() => {
  clearPivotFilter()
  closeDrawingPanel(undefined, false); drawingCanvas.panelRatio.value = false
  drawingUiLifetime++; drawingUiSession.value?.retire(); drawingFloatingMenu.value = undefined
  resetDrawingHover()
  stopCaretBlink()
  keepHyperlinkPopup()
  hyperlinkHover.value = undefined
  clearValidationHover()
  pasteOptionsOpen.value = false
  drawingContextOpen.value = false
  resetSlicerInteraction()
  const scroll = pendingScroll ?? viewport.value
  if (!viewportRestorePending) rememberViewport(scroll.scrollLeft, scroll.scrollTop)
  pendingScroll = undefined
  lastRenderedScene = undefined
  active = false
  cancelAnimationFrame(frame); frame = 0
  clearPointerGesture()
  surface?.resize(0, 0, window.devicePixelRatio || 1)
})
onUnmounted(() => { disposed = true; for (const kind of ['copy', 'cut', 'paste'] as const) document.removeEventListener(kind, onDocumentClipboard); stopCaretBlink(); reducedMotionQuery?.removeEventListener('change', onMotionPreference); document.removeEventListener('visibilitychange', onCanvasVisibility); keepHyperlinkPopup(); clearValidationHover(); pasteOptionsOpen.value = false; drawingContextOpen.value = false; resetSlicerInteraction(); pasteFocusDocument?.removeEventListener('focusin', onPasteOptionsFocusIn, true); slicerMenuDocument?.removeEventListener('pointerdown', onSlicerMenuOutsidePointer, true); slicerMenuDocument?.removeEventListener('keydown', onSlicerMenuEscape, true); slicerMenuDocument?.removeEventListener('focusin', onSlicerSliderFocusIn, true); clearPointerGesture(); cancelAnimationFrame(frame); observer?.disconnect(); dprQuery?.removeEventListener('change', onDevicePixelRatioChange); window.removeEventListener('resize', resize); window.visualViewport?.removeEventListener('resize', resize); document.fonts?.removeEventListener('loadingdone', onFontsChanged); surface?.dispose() })
</script>

<template>
  <div ref="root" class="spreadsheet-canvas"
    :class="{ 'format-painter-active': Boolean(formatPainter), 'fill-handle-hovered': fillHandleHovered, 'rich-text-editor-active': useRichTextEditor && !composing }"
    :style="themeStyle" :role="sheet.chartSheet ? 'group' : 'grid'" :aria-label="translate('sheet.canvas', '工作表画布')"
    :aria-rowcount="sheet.chartSheet ? undefined : sheet.rowCount" :aria-colcount="sheet.chartSheet ? undefined : sheet.columnCount"
    :aria-readonly="sheet.chartSheet ? undefined : Boolean(readOnly)" :aria-multiselectable="sheet.chartSheet ? undefined : true"
    :aria-activedescendant="editingKey ? undefined : accessibleCellId" :aria-describedby="accessibleCell ? `${accessibilityOwner}-selection` : undefined"
    :aria-busy="sparklineSamples.pending.value || conditionalStatistics.pending.value || conditionalExpressions.pending.value" tabindex="0"
    @keydown.capture="onEditorKeydownCapture" @keydown="onKeydown" @keyup.capture="onEditorSelectionCapture" @keyup="onRootKeyup"
    @beforeinput.capture="onBeforeInputCapture" @input.capture="onNativeInputCapture"
    @compositionstart.capture="onCompositionCapture($event, true)" @compositionend.capture="onCompositionCapture($event, false)"
    @focusin.capture="onEditorSelectionCapture" @focusout="onShapeHandleFocusOut" @select.capture="onEditorSelectionCapture" @scroll.capture="onEditorScrollCapture"
    @pointerdown.capture="onEditorPointerDownCapture" @pointerdown="onPointerDown" @pointermove="onPointerMove" @pointerup="onPointerUp"
    @pointercancel="onPointerUp" @lostpointercapture="onPointerUp" @dblclick="onDoubleClick" @contextmenu="onContextMenu"
    @pointerleave="onCanvasPointerLeave(); canvasTableControls?.leave()"
    @copy="event => onClipboard(event, 'copy')" @cut="event => onClipboard(event, 'cut')"
    @paste.capture="onEditorPasteCapture" @paste="event => onClipboard(event, 'paste')" @wheel="onWheel">
    <SheetCellImageGallery v-if="galleryImage && gallerySource" :resource="galleryImage.resource" :source="gallerySource" @close="dismissGallery" />
    <div ref="scroller" class="canvas-scroll" @scroll="onScroll" @touchstart="onScrollTouchStart"><div :style="fullSize" /></div>
    <div ref="canvasHost" class="canvas-surface" aria-hidden="true" :style="{ width: `${viewport.width}px`, height: `${viewport.height}px` }" />
    <slot name="overlay" :geometry="geometry" :viewport="viewport" :scrollHost="scrollEmbeddedHost" :cancelGesture="clearPointerGesture" :focusGrid="focus" :hostPointer="beginEmbeddingHostGesture" />
    <slot name="hyperlink" :anchor="hyperlinkEditorAnchor" />
    <SheetHyperlinkPopup v-if="hyperlinkPreviewAnchor && hyperlinkPreviewItems.length" :anchor="hyperlinkPreviewAnchor" :items="hyperlinkPreviewItems"
      :labels="hyperlinkLabels ?? sheetHyperlinkLocales['zh-CN']!"
      @enter="keepHyperlinkPopup" @leave="hideHyperlinkPopupSoon" @action="hyperlinkAction" @close="dismissHyperlinkPopup" @dismiss="hyperlinkAction('dismiss')" />
    <span v-if="shapeHandles.focusedLabel.value" class="shape-handle-announcement" role="status" aria-live="polite">{{ shapeHandles.focusedLabel.value }}；方向键调整，Shift 加快，Escape 取消；Tab 切换调整点。</span>
    <SlicerControlOverlay v-for="pane in slicerControlPanes" :key="pane.key" :pane="pane" :panes="slicerControlPanes"
      :profile="slicerProfile(pane.layout)" :colors="slicerProfile(pane.layout).palette" :disabled="!slicerControlEditable(pane.layout)"
      :menu-owner="slicerMenuOwner" :menu-open="timelineMenuId === pane.layout.id && slicerMenuPaneKey === pane.key" :multi-selected="multiSelect.has(pane.layout.id)"
      :focused-item="focusedSlicerItems.get(pane.layout.id)" :focused-period="focusedTimelinePeriods.get(pane.layout.id)"
      @native-pointer="onPointerDown" @activate="activateSlicerControl" @keyboard-action="slicerKeyboardAction"
      @level-pointer="beginSlicerLevel" @level-toggle="toggleSlicerLevel" @level-change="payload => { if (slicerMenuPaneKey === pane.key) chooseSlicerLevel(payload) }"
      @level-close="id => { if (timelineMenuId === id && slicerMenuPaneKey === pane.key) closeSlicerLevel(true) }"
      @scroll-pointer="beginSlicerAntScroll" @scroll-change="previewSlicerAntScroll" @scroll-complete="finishSlicerAntScroll"
      @scroll-leave="leaveSlicerAntScroll" @cancel="cancelSlicerControl" @retry="id => emit('slicer-retry', id)" />
    <div v-if="!readOnly&&smartArtCanvas.menuPosition.value&&shapeToolbarVisible!==false" ref="smartArtToolbarHost" class="sheet-drawing-float-menu" role="toolbar" aria-label="SmartArt 对象工具" :style="{left:`${smartArtCanvas.menuPosition.value.left}px`,top:`${smartArtCanvas.menuPosition.value.top}px`,background:token.colorBgElevated,borderColor:token.colorBorder}" @pointerenter="resetDrawingHover" @pointermove.stop @pointerdown.stop @dblclick.stop @keydown.stop>
      <Form layout="inline" :disabled="!smartArtCanvas.editable.value"><FormItem><SheetShapeColor :color="smartArtCanvas.presentation.value?.data.fill?.color" :disabled="!smartArtCanvas.editable.value" @select="color=>smartArtCanvas.patch({fill:{kind:'solid',color:String(color)}})" /></FormItem><FormItem><Button size="small" :disabled="!smartArtCanvas.editable.value||smartArtCanvas.presentation.value?.role==='image'||smartArtCanvas.presentation.value?.role==='connector'" @click="smartArtCanvas.openText">编辑文字</Button></FormItem><FormItem><Button size="small" @click="shapeAction(SHEET_SHAPE_COMMANDS.editText)">SmartArt 设计</Button></FormItem><FormItem><Button size="small" @click="smartArtCanvas.cancel(true)">完成</Button></FormItem></Form>
    </div>
    <div v-if="!readOnly&&smartArtCanvas.textEdit.value" class="sheet-smart-art-text-clip" :style="smartArtCanvas.textClip.value" @pointerdown.stop @dblclick.stop @keydown.stop="smartArtCanvas.keydown">
      <Form class="sheet-smart-art-text-editor" :style="smartArtCanvas.textStyle.value" layout="vertical" :disabled="!smartArtCanvas.editable.value"><FormItem><Input.TextArea :ref="smartArtCanvas.setTextInput" v-model:value="smartArtCanvas.draft.value" :style="{width:'100%',height:'100%',resize:'none'}" @compositionstart="smartArtCanvas.composition(true)" @compositionend="smartArtCanvas.composition(false)" @blur="smartArtCanvas.blurText" /></FormItem></Form>
    </div>
    <SheetDrawingCommonPanel v-if="drawingPanel && drawingCanvas.frame.value && drawingCanvas.editable.value" :key="drawingPanelKey"
      :session="drawingPanel" :frame="drawingCanvas.frame.value" :transformable="drawingCanvas.transformable.value"
      :can-group="drawingCanvas.canGroup.value" :can-ungroup="drawingCanvas.canUngroup.value" :error="drawingCanvas.error.value"
      :resize-width="drawingCanvas.allowedHandle('e')" :resize-height="drawingCanvas.allowedHandle('s')"
      :ratio-required="drawingCanvas.ratioRequired.value" :keep-ratio="drawingCanvas.keepRatio.value"
      @action="drawingPanelAction" @close="closeDrawingPanel" @transform="drawingPanelTransform" @ratio="drawingPanelRatio" />
    <div v-if="!readOnly&&!smartArtChildMode&&drawingCanvas.menuPosition.value && (!drawingMenuShape || shapeToolbarVisible !== false)" ref="drawingToolbarHost" class="sheet-drawing-float-menu" role="toolbar" aria-label="绘图组合工具"
      :style="{ left: `${drawingCanvas.menuPosition.value.left}px`, top: `${drawingCanvas.menuPosition.value.top}px`, background: token.colorBgElevated, borderColor: token.colorBorder }"
      @pointerenter="resetDrawingHover" @pointermove.stop @pointerdown.stop @dblclick.stop @contextmenu.prevent.stop @keydown.stop>
      <Button size="small" :disabled="!drawingCanvas.editable.value" aria-label="绘图属性" @click="showDrawingPanel">属性</Button>
      <Button v-if="drawingMenuShape" size="small" :disabled="!drawingCanvas.editable.value" @click="shapeAction(SHEET_SHAPE_COMMANDS.format)">形状格式</Button>
      <Button v-if="drawingMenuShape && !drawingMenuShape.shapeData?.connector && !drawingMenuShape.shapeData?.formulaBinding" size="small" :disabled="!drawingCanvas.editable.value" @click="shapeAction(SHEET_SHAPE_COMMANDS.editText)">编辑文字</Button>
      <Tooltip v-if="drawingMenuSlicer" :title="drawingMenuSlicer.type === 'timeline' ? '时间线设置' : '切片器设置'"><Button size="small" :disabled="!drawingCanvas.editable.value" @click="chooseDrawingMenu('slicer:settings')">设置</Button></Tooltip>
      <Tooltip v-if="drawingMenuSlicer && !drawingMenuSlicer.tableId" title="报表连接"><Button size="small" :disabled="!drawingCanvas.editable.value" @click="chooseDrawingMenu('slicer:connections')">报表连接</Button></Tooltip>
      <Dropdown :trigger="['click']" :open="drawingFloatingMenu === 'group'" :menu="drawingGroupMenu" :classes="{ root: 'office-command-menu' }" :auto-focus="false" destroy-on-hidden @update:open="open => onDrawingFloatingOpen('group', open)">
        <Button size="small" :disabled="!drawingCanvas.canGroup.value && !drawingCanvas.canUngroup.value" aria-label="组合或取消组合">组合</Button>
      </Dropdown>
      <Dropdown :trigger="['click']" :open="drawingFloatingMenu === 'arrange'" :menu="drawingArrangeMenu" :classes="{ root: 'office-command-menu' }" :auto-focus="false" destroy-on-hidden @update:open="open => onDrawingFloatingOpen('arrange', open)">
        <Button size="small" :disabled="!drawingCanvas.editable.value" aria-label="排列绘图对象">排列</Button>
      </Dropdown>
      <Dropdown :trigger="['click']" :open="drawingFloatingMenu === 'align'" :menu="drawingAlignMenu" :classes="{ root: 'office-command-menu' }" :auto-focus="false" destroy-on-hidden @update:open="open => onDrawingFloatingOpen('align', open)">
        <Button size="small" :disabled="!drawingAlignEnabled" aria-label="对齐绘图对象">对齐</Button>
      </Dropdown>
      <Tooltip title="删除当前选择的绘图对象"><Button size="small" danger :disabled="!drawingCanvas.editable.value" @click="chooseDrawingMenu('remove')">删除</Button></Tooltip>
    </div>
    <div v-if="!readOnly&&drawingContextOpen" class="sheet-drawing-context-anchor" :style="{ left: `${drawingContextPosition.x}px`, top: `${drawingContextPosition.y}px` }">
      <Dropdown :trigger="[]" :open="drawingContextOpen" :menu="drawingContextMenu" :classes="{ root: `office-command-menu ${drawingContextPopupClass}` }"
        :popup-render="drawingContextPopup" auto-focus destroy-on-hidden @update:open="onDrawingContextOpenChange">
        <span aria-hidden="true" />
      </Dropdown>
    </div>
    <Alert v-if="drawingCanvas.error.value" class="sheet-drawing-error" type="error" :title="drawingCanvas.error.value" show-icon closable @close="drawingCanvas.error.value = ''" @pointerdown.stop />
    <Alert v-if="shapeCanvas.errors.value.length" class="sheet-drawing-error" type="error" :title="shapeCanvas.errors.value.join('；')" show-icon @pointerdown.stop />
    <Alert v-if="shapeHandles.error.value" class="sheet-drawing-error" type="error" :title="shapeHandles.error.value" show-icon closable @close="shapeHandles.error.value = ''" @pointerdown.stop />
    <Alert v-if="smartArtCanvas.error.value" class="sheet-drawing-error" type="error" :title="smartArtCanvas.error.value" show-icon closable @close="smartArtCanvas.error.value=''" @pointerdown.stop />
    <Alert v-else-if="shapeHandles.siteWarning.value" class="sheet-drawing-error" type="warning" :title="shapeHandles.siteWarning.value" show-icon @pointerdown.stop />
    <div v-if="!readOnly&&imageCanvas.menuPosition.value && selectedImageId" ref="imageToolbarHost" class="sheet-image-float-menu" :class="{ 'sheet-image-popup': compactImagePopup }" role="toolbar" aria-label="图片工具"
      :style="{ left: `${imageCanvas.menuPosition.value.left}px`, top: `${imageCanvas.menuPosition.value.top}px`, background: token.colorBgElevated, borderColor: token.colorBorder }"
      @pointerenter="resetDrawingHover" @pointermove.stop @pointerdown.stop @dblclick.stop @contextmenu.prevent.stop @keydown.stop>
      <Dropdown v-if="compactImagePopup" :trigger="['click']" :open="drawingFloatingMenu === 'image-popup'" :menu="imagePopupMenu"
        :classes="{ root: 'office-command-menu' }" :destroy-on-hidden="true" @update:open="open => onDrawingFloatingOpen('image-popup', open)">
        <Button type="text" size="small" class="sheet-image-popup-button" aria-label="图片操作" aria-haspopup="menu" :aria-expanded="drawingFloatingMenu === 'image-popup'">
          <ImagePopupIcon :size="16" :color="token.colorPrimary" aria-hidden="true" />
          <ChevronDown class="sheet-image-popup-arrow" :size="14" aria-hidden="true" />
        </Button>
      </Dropdown>
      <template v-else>
        <Tooltip v-if="!imageCanvas.isCropping.value && drawingMenuImages" :title="translate('sheet.image.properties', '图片属性')"><Button size="small" :disabled="!imageCanvas.selectedEditable.value" @click="imageAction(SHEET_IMAGE_COMMANDS.edit)">{{ translate('sheet.image.properties', '图片属性') }}</Button></Tooltip>
        <Dropdown v-if="!multipleImagesSelected" :trigger="['click']" :open="drawingFloatingMenu === 'image-crop'" :menu="imageCropMenu" :classes="{ root: 'office-command-menu' }" :disabled="!imageCanvas.selectedEditable.value" :auto-focus="false" :destroy-on-hidden="true" @update:open="open => onDrawingFloatingOpen('image-crop', open)">
          <Button size="small" :disabled="!imageCanvas.selectedEditable.value" aria-label="裁剪图片">{{ imageCanvas.cropPreset.value?.label ?? '裁剪' }}</Button>
        </Dropdown>
        <Button v-if="imageCanvas.isCropping.value" size="small" type="primary" @click="imageAction(SHEET_IMAGE_COMMANDS.cropClose)">完成裁剪</Button>
        <Button v-if="imageCanvas.isCropping.value" size="small" @click="imageAction(SHEET_IMAGE_COMMANDS.cropClose, { isCancel: true })">取消</Button>
        <Dropdown v-if="!imageCanvas.isCropping.value" :trigger="['click']" :open="drawingFloatingMenu === 'image-arrange'" :menu="imageArrangeMenu" :classes="{ root: 'office-command-menu' }" :disabled="!imageCanvas.selectedEditable.value" :auto-focus="false" :destroy-on-hidden="true" @update:open="open => onDrawingFloatingOpen('image-arrange', open)">
          <Button size="small" :disabled="!imageCanvas.selectedEditable.value" aria-label="排列图片">排列</Button>
        </Dropdown>
        <Dropdown v-if="!imageCanvas.isCropping.value && multipleImagesSelected" :trigger="['click']" :open="drawingFloatingMenu === 'image-align'" :menu="imageAlignMenu" :classes="{ root: 'office-command-menu' }" :disabled="!imageCanvas.selectedEditable.value" :auto-focus="false" :destroy-on-hidden="true" @update:open="open => onDrawingFloatingOpen('image-align', open)">
          <Button size="small" :disabled="!imageCanvas.selectedEditable.value" aria-label="对齐图片">对齐</Button>
        </Dropdown>
        <Tooltip v-if="!imageCanvas.isCropping.value" :title="translate('sheet.image.delete', '删除图片')"><Button size="small" danger :disabled="!imageCanvas.selectedEditable.value" @click="imageAction(SHEET_IMAGE_COMMANDS.remove)">{{ translate('sheet.image.delete', '删除图片') }}</Button></Tooltip>
      </template>
    </div>
    <Alert v-if="imageCanvas.imageError.value" class="sheet-image-error" type="error" :title="imageCanvas.imageError.value" show-icon closable @close="imageCanvas.imageError.value = ''" @pointerdown.stop>
      <template #action><Button size="small" @click="imageCanvas.retryImages()">重试图片</Button></template>
    </Alert>
    <Alert v-if="watermarkCanvas.error.value" class="sheet-watermark-error" type="error" :title="watermarkCanvas.error.value" show-icon closable @close="watermarkCanvas.error.value = ''" @pointerdown.stop />
    <Alert v-if="screenshotError" class="sheet-watermark-error" type="error" :title="screenshotError" show-icon closable @close="screenshotError = ''" @pointerdown.stop />
    <Alert v-if="conditionalStatistics.error.value || conditionalExpressions.error.value" class="sheet-conditional-error" type="error" :title="conditionalStatistics.error.value || conditionalExpressions.error.value" show-icon @pointerdown.stop>
      <template #action><Button size="small" @click="conditionalStatistics.retry(); conditionalExpressions.retry()">重新计算</Button></template>
    </Alert>
    <Alert v-else-if="conditionalStatistics.pending.value || conditionalExpressions.pending.value" class="sheet-conditional-error" type="info" title="正在计算条件格式" show-icon @pointerdown.stop />
    <Alert v-if="sparklineSamples.error.value" class="sheet-watermark-error" type="error" :title="sparklineSamples.error.value" show-icon @pointerdown.stop>
      <template #action><Button size="small" @click="sparklineSamples.retry">重新计算</Button></template>
    </Alert>
    <Alert v-else-if="sparklineSamples.pending.value" class="sheet-watermark-error" type="info" title="正在准备迷你图来源" show-icon @pointerdown.stop />
    <SheetFillOptions v-if="fillOptionsStyle && fillOptions" :options="fillOptions" :position="fillOptionsStyle"
      :revision="workbookRevision" :selection-key="JSON.stringify(selectedRanges)" :label="translate('sheet.fill-options', '自动填充选项')"
      :labels="{ COPY: translate('sheet.fill.copy', '复制单元格'), SERIES: translate('sheet.fill.series', '填充序列'),
        ONLY_FORMAT: translate('sheet.fill.only-format', '仅填充格式'), NO_FORMAT: translate('sheet.fill.no-format', '不带格式填充') }"
      @refill="emit('refill-selection', $event)" @restore-focus="root?.focus({ preventScroll: true })" />
    <Dropdown v-if="pasteOptionsPosition && pasteOptions" :open="pasteOptionsOpen" :trigger="['click']" :menu="pasteOptionsMenu" :popup-render="pasteOptionsPopup" :classes="{ root: `sheet-paste-options-popup office-command-menu ${pasteOptionsPopupClass}` }" :auto-focus="false" :auto-adjust-overflow="true" :destroy-on-hidden="true" placement="bottomLeft" @open-change="onPasteOptionsOpenChange">
      <Tooltip :title="translate('sheet.paste-options', '粘贴选项')" :open="pasteOptionsOpen ? false : undefined">
        <Button class="sheet-paste-options" :data-sheet-paste-options-owner="pasteOptionsOwner" :style="pasteOptionsStyle" size="small" :aria-label="translate('sheet.paste-options', '粘贴选项')" :aria-expanded="pasteOptionsOpen" aria-haspopup="menu" @pointerdown.stop @keydown.stop="onPasteOptionsKeydown" @dblclick.stop @contextmenu.stop>
          <ClipboardPaste :size="14" aria-hidden="true" /><ChevronDown :size="10" aria-hidden="true" />
        </Button>
      </Tooltip>
    </Dropdown>
    <Tooltip v-for="control in outlineToggleRects" :key="`outline-${control.axis}-${control.groupId}`" :title="control.label">
      <Button class="outline-control outline-toggle" :style="{ left: `${control.x}px`, top: `${control.y}px` }"
        type="default" size="small" :aria-label="control.label" :aria-expanded="!control.collapsed"
        :class="{ 'outline-hover': hoveredOutlineId === control.groupId }" @pointerenter="hoveredOutlineId = control.disabled ? undefined : control.groupId" @pointerleave="hoveredOutlineId = undefined" :disabled="control.disabled"
        @pointerdown.stop @keydown.stop @dblclick.stop @click.stop="changeOutlineControl(control)">
        <component :is="control.collapsed ? Plus : Minus" :size="10" aria-hidden="true" />
      </Button>
    </Tooltip>
    <Tooltip v-for="control in hiddenHeaderControls" :key="`unhide-${control.axis}-${control.start}-${control.end}`"
      :title="control.axis === SheetAxes.Row ? '显示隐藏行' : '显示隐藏列'">
      <Button class="sheet-header-unhide" type="text" size="small" :disabled="control.disabled"
        :aria-label="control.axis === SheetAxes.Row ? `显示第 ${control.start + 1} 到 ${control.end + 1} 行` : `显示第 ${control.start + 1} 到 ${control.end + 1} 列`"
        :style="{ left: `${control.x}px`, top: `${control.y}px`, width: `${control.width}px`, height: `${control.height}px`, clipPath: control.clipPath }"
        @pointerdown.stop @keydown.stop @dblclick.stop @click.stop="showHiddenHeader(control)">
        <component :is="control.axis === SheetAxes.Row ? ChevronsUpDown : ChevronsLeftRight" :size="10" aria-hidden="true" />
      </Button>
    </Tooltip>
    <Tooltip v-for="control in pivotTableControls" :key="`pivot-${control.key}`" :title="pivotControlLabel(control)">
      <Button class="sheet-pivot-control" type="text" size="small" :data-pivot-control="control.kind"
        :data-pivot-table="control.pivotTableId" :data-pivot-field="control.tableFieldId" :data-pivot-row="control.row" :data-pivot-col="control.col"
        :disabled="control.disabled" :aria-label="pivotControlLabel(control)" :aria-pressed="control.kind === 'filter' ? control.filtered : control.collapsed"
        :aria-expanded="control.kind === 'collapse' ? !control.collapsed : undefined" :aria-haspopup="control.kind === 'filter' ? 'dialog' : undefined"
        :style="{ left: `${control.rect.x}px`, top: `${control.rect.y}px`, width: `${control.rect.width}px`, height: `${control.rect.height}px`, clipPath: control.clipPath }"
        @pointerdown.stop="pivotControlPointer(control, $event)" @click.stop="pivotControlClick(control, $event)" @dblclick.stop.prevent @contextmenu.stop.prevent @keydown.stop>
        <component v-if="control.kind === 'collapse'" :is="control.collapsed ? Plus : Minus" :size="Math.max(8, 12 * viewport.zoom)" aria-hidden="true" />
        <span v-else class="sheet-pivot-filter-icon">
          <Filter v-if="control.filtered" :size="Math.max(8, (control.sort ? 9 : 12) * viewport.zoom)" aria-hidden="true" />
          <component v-if="control.sort" :is="control.sort === 'ascending' ? ArrowDownAZ : ArrowUpAZ" :size="Math.max(8, (control.filtered ? 9 : 12) * viewport.zoom)" aria-hidden="true" />
          <ListFilter v-if="!control.filtered && !control.sort" :size="Math.max(8, 12 * viewport.zoom)" aria-hidden="true" />
        </span>
      </Button>
    </Tooltip>
    <SheetTableCanvasControls v-if="workbookId && canvasTables.length" ref="canvasTableControls" :geometry="geometry" :viewport="viewport"
      :unit-id="workbookId" :sheet-id="sheet.id" :tables="canvasTables" :revision="workbookRevision" :history="workbookHistoryGeneration"
      :user-id="currentUserId ?? ''" :blocked="!!filterHeaderBlocked || !!editingKey || composing || !!formatPainter || !!formulaReferencePick || !!freehandTool && freehandTool !== 'select'"
      @command="(id, params) => emit('context-command', id, params)" />
    <Tooltip v-for="control in filterHeaderControls" :key="`filter-${control.key}`" :title="control.active ? '筛选条件已应用' : '筛选'">
      <Button class="sheet-filter-header" type="default" size="small" :data-filter-column="control.column" :data-filter-table="control.tableId"
        :class="{ 'sheet-table-header-trigger': !!control.tableId }"
        :style="{ left: `${control.rect.x}px`, top: `${control.rect.y}px`, width: `${control.rect.width}px`, height: `${control.rect.height}px`, clipPath: control.clipPath,
          '--table-filter-ink': control.tableIconColor, '--table-filter-rollover': control.tableHoverColor, '--table-filter-radius': `${4 * viewport.zoom}px` }"
        :aria-label="control.tableId ? `表格筛选第 ${control.column + 1} 列` : `筛选第 ${control.column + 1} 列`" :aria-pressed="control.active" :disabled="control.disabled"
        @pointerdown.stop.prevent="pressFilterHeader(control, $event)" @pointercancel="cancelTableHeaderOpen" @keydown.stop @dblclick.stop
        @contextmenu.prevent.stop @click.stop="clickFilterHeader(control, $event)">
        <component :is="control.active ? Filter : control.tableId ? ChevronDown : ListFilter" :size="control.tableId ? control.rect.width : Math.max(8, 12 * viewport.zoom)" aria-hidden="true" />
      </Button>
    </Tooltip>
    <Tooltip v-for="control in outlineLevelButtons" :key="`outline-${control.axis}-level-${control.level}`" :title="control.label">
      <Button class="outline-control outline-level" :style="{ left: `${control.x}px`, top: `${control.y}px` }"
        type="default" size="small" :aria-label="control.label" :aria-pressed="control.active" :disabled="control.disabled"
        @pointerdown.stop @keydown.stop @dblclick.stop @click.stop="changeOutlineLevel(control)">{{ control.level }}</Button>
    </Tooltip>
    <SheetValidationCellControl v-if="!readOnly && validationCellEntry && validationCellControlPosition" :key="validationCellEntry.hostKey"
      :entry="validationCellEntry" :popup="validationCellPopup" :position="validationCellControlPosition" :region="region"
      :current-year="validationCurrentYear ?? new Date().getFullYear()" :dropdown-ui="validationDropdownUi" />
    <SheetCheckboxValidationOverlay v-for="control in checkboxControls.controls" :key="control.entry.hostKey"
      :entry="control.entry" :position="control.position" :selected-key="selectedKey" />
    <Alert v-if="validationCheckboxError" class="sheet-validation-checkbox-error" type="warning" :title="validationCheckboxError"
      show-icon closable @pointerdown.stop @close="emit('clear-checkbox-error')" />
    <SheetValidationFeedbackPopup v-if="validationPromptPosition && selectedValidationFeedback" :key="validationPromptOwner"
      :feedback="selectedValidationFeedback" :position="validationPromptPosition" mode="prompt" :input-owner="validationInputOwner ?? ''"
      :composing="composing" :dismiss="dismissValidationPrompt" />
    <SheetValidationFeedbackPopup v-if="hoveredValidationPosition && hoveredValidationFeedback" :key="`invalid:${hoveredValidationFeedback.key}`"
      :feedback="hoveredValidationFeedback" :position="hoveredValidationPosition" mode="invalid" :input-owner="validationInputOwner ?? ''" :composing="composing" />
    <div v-for="{ key, note, style } in notePreviews" :key="`note:${sheet.id}:${key}`" class="cell-note-preview" :style="style"
      :data-sheet-note="key" :data-pinned="note.visible" @click.stop="activateNotePreview(note.row, note.col)"
      @keydown.enter.prevent="!$event.isComposing && $event.keyCode !== 229 && activateNotePreview(note.row, note.col)" @pointerdown.stop @pointermove.stop @pointerup.stop @dblclick.stop @contextmenu.stop
      @keydown.stop @keyup.stop @copy.stop @cut.stop @paste.stop>
      <Input.TextArea :aria-label="`批注 ${key}`" :title="note.author || undefined" :value="note.text" readonly />
    </div>
    <Tooltip v-if="threadTooltip" :key="`thread:${threadTooltip.key}`" :open="true" placement="rightTop">
      <template #title><div class="cell-note-tooltip">
        <strong>{{ threadTooltip.thread.root.author.displayName }}{{ threadTooltip.thread.resolved ? ' · 已解决' : '' }}</strong>
        <div>{{ threadTooltip.thread.root.text.slice(0, 320) }}{{ threadTooltip.thread.root.text.length > 320 ? '…' : '' }}</div>
      </div></template>
      <span class="cell-note-anchor" :style="threadTooltip.style" aria-hidden="true" />
    </Tooltip>
    <AutoComplete v-if="!readOnly && editingKey" :key="editSessionId ?? editingKey" ref="input" class="canvas-cell-input" :style="editStyle" :styles="editInputStyles" variant="borderless" :value="editValue" :options="(validationOptions ?? []).map(value => ({ value, label: value }))" aria-label="单元格编辑" @change="onEditValueChange" @select="onAutoCompleteSelect" @blur="onEditorBlur" @pointerdown.capture="forwardEvent('editor-cursor-change')" @keydown.stop="onInputKeydown">
      <Input.TextArea v-if="useMultilineEditor" :rows="1" :auto-size="false" :change-on-composing="true" :styles="editTextAreaStyles" :wrap="sheetCellWrapStrategy(editedCell) === 'wrap' ? 'soft' : 'off'" variant="borderless" spellcheck="false" aria-label="单元格编辑" @change="onTextAreaChange" />
    </AutoComplete>
    <span v-if="!readOnly && editingKey && editLayout && !formatPainter" class="canvas-cell-fill-handle" :style="fillHandleStyle" aria-hidden="true" @pointerdown="onEditorFillPointerDown" />
    <div v-if="accessibleCell" :key="accessibleCellId" class="a11y-cell" role="row" :aria-rowindex="accessibleCell.row + 1">
      <span :id="accessibleCellId" role="gridcell" aria-selected="true" :aria-colindex="accessibleCell.column + 1"
        :aria-rowspan="accessibleCell.rowSpan > 1 ? accessibleCell.rowSpan : undefined" :aria-colspan="accessibleCell.columnSpan > 1 ? accessibleCell.columnSpan : undefined"
        :aria-invalid="accessibleCell.readable && selectedValidationFeedback?.issues.length ? 'true' : undefined"
        :aria-readonly="readOnly || !accessibleCell.readable ? true : undefined">{{ accessibleCell.key }} {{ accessibleCell.readable ? selectedCellText || translate('sheet.empty-cell', '空白') : translate('sheet.cell-unavailable', '无权查看') }}</span>
    </div>
    <span v-if="accessibleCell" :id="`${accessibilityOwner}-selection`" class="a11y-cell">
      {{ sheet.name }}；{{ translate('sheet.selected-ranges', '选区') }} {{ accessibleRanges.addresses.join('；') || accessibleCell.key }}<template v-if="accessibleRanges.omitted">；{{ accessibleRanges.omitted }} {{ translate('sheet.more-selected-ranges', '个其他选区') }}</template>
    </span>
    <Alert v-if="surfaceError" class="canvas-surface-error" type="error" :title="`画布初始化失败：${surfaceError}`" show-icon />
    <SheetContextMenu
      v-if="contextMenuContext"
      v-bind="contextMenuContext"
      v-model:open="contextMenuOpen"
      :hit="contextMenuHit"
      :x="contextMenuPosition.x"
      :y="contextMenuPosition.y"
      @restore-focus="focus"
      @command="runCanvasContextCommand"
    />
  </div>
</template>

<style scoped>
.spreadsheet-canvas { position: relative; min-width: 0; min-height: 0; flex: 1; overflow: hidden; outline: none; color: var(--sheet-canvas-text); background: var(--sheet-canvas-background); touch-action: none; user-select: none; }
.spreadsheet-canvas:focus-visible { box-shadow: inset 0 0 0 1px var(--sheet-canvas-primary); }
.spreadsheet-canvas.format-painter-active { cursor: var(--sheet-format-painter-cursor) !important; }
.canvas-scroll { position: absolute; inset: 0; overflow: auto; overscroll-behavior: contain; direction: ltr; }
.canvas-surface { position: absolute; inset: 0; pointer-events: none; overflow: hidden; }
.canvas-hyperlink-tip-anchor { position: absolute; width: 1px; height: 1px; pointer-events: none; }
.sheet-paste-options { position: absolute; z-index: 4; display: inline-flex; align-items: center; justify-content: center; gap: 8px; width: 24px; height: 24px; padding: 0 4px; color: var(--sheet-canvas-text); background: var(--sheet-canvas-background); border-color: var(--sheet-canvas-border); }
.sheet-paste-options:not(:hover):not([aria-expanded="true"]) :deep(svg:last-child) { display: none; }
.sheet-paste-options:hover, .sheet-paste-options[aria-expanded="true"] { width: 44px; }
.sheet-paste-options:focus-visible { outline: 2px solid var(--sheet-canvas-primary); outline-offset: 1px; }
.outline-control { position: absolute; z-index: 3; box-sizing: border-box; width: 14px; height: 14px; min-width: 14px; min-height: 14px; margin: 0; padding: 0; border: 1px solid var(--sheet-outline-stroke); border-radius: 3px; color: var(--sheet-outline-text); background: var(--sheet-canvas-background); box-shadow: none; line-height: 10px; }
.sheet-header-unhide { position: absolute; z-index: 4; min-width: 0; min-height: 0; margin: 0; padding: 0; border-radius: 0; color: var(--sheet-canvas-text); background: var(--sheet-canvas-background); line-height: 1; }
.sheet-filter-header { position: absolute; z-index: 4; min-width: 0; min-height: 0; padding: 0; border-radius: 1px; box-shadow: none; }
.sheet-filter-header:not(:disabled) { color: var(--sheet-canvas-text); background: var(--sheet-canvas-background); border-color: var(--sheet-canvas-border); }
.sheet-filter-header[aria-pressed="true"]:not(:disabled) { color: var(--sheet-canvas-primary); }
.sheet-filter-header.sheet-table-header-trigger, .sheet-filter-header.sheet-table-header-trigger[aria-pressed]:not(:disabled) {
  color: var(--table-filter-ink); background: transparent; border: none; border-radius: var(--table-filter-radius);
}
.sheet-filter-header.sheet-table-header-trigger[aria-pressed]:not(:disabled):is(:hover, :focus-visible) {
  color: var(--table-filter-rollover); background: var(--table-filter-ink);
}
.sheet-filter-header :deep(.ant-btn-icon) { display: inline-flex; align-items: center; justify-content: center; }
.sheet-pivot-control { position: absolute; z-index: 4; min-width: 0; min-height: 0; padding: 0; border-radius: 1px; box-shadow: none; }
.sheet-pivot-control:not(:disabled) { color: var(--sheet-canvas-primary); background: var(--sheet-canvas-background); }
.sheet-pivot-control:not(:disabled):hover { background: var(--sheet-canvas-control-hover); }
.sheet-pivot-filter-icon { display: inline-flex; align-items: center; justify-content: center; }
.outline-control :deep(.ant-btn-icon) { display: inline-flex; align-items: center; justify-content: center; }
.outline-level { font-size: 12px; }
.outline-control:not(:disabled):is(:hover, .outline-hover) { color: var(--sheet-canvas-primary); background: var(--sheet-outline-hover); border-color: var(--sheet-canvas-primary); }
.outline-toggle[aria-expanded="false"]:not(:disabled) { color: var(--sheet-canvas-primary-text); background: var(--sheet-canvas-primary); border-color: var(--sheet-canvas-primary); }
.outline-toggle[aria-expanded="false"]:not(:disabled):hover { background: var(--sheet-outline-pressed); border-color: var(--sheet-outline-pressed); }
.outline-control:disabled { color: var(--sheet-outline-muted); border-color: var(--sheet-outline-disabled); background: var(--sheet-canvas-background); }
.outline-toggle[aria-expanded="false"]:disabled { background: var(--sheet-outline-disabled); }
.canvas-cell-input { position: absolute; z-index: 3; display: block; box-sizing: border-box; margin: 0; padding: 0; border-radius: 0; background: transparent; user-select: text; touch-action: auto; }
.canvas-cell-input :deep(.ant-select-input) { height: 100%; }
.canvas-cell-input :deep(.ant-select-content) { height: 100%; min-height: 0; }
.rich-text-editor-active :deep(.canvas-cell-input .ant-select-content),
.rich-text-editor-active :deep(.canvas-cell-input .ant-select-selector) { background: transparent; }
.rich-text-editor-active :deep(.canvas-cell-input input), .rich-text-editor-active :deep(.canvas-cell-input textarea) { -webkit-text-fill-color: transparent; }
.rich-text-editor-active :deep(.canvas-cell-input input::selection), .rich-text-editor-active :deep(.canvas-cell-input textarea::selection) { color: transparent; background: transparent; }
.canvas-cell-fill-handle { position: absolute; z-index: 4; box-sizing: border-box; border: 1px solid var(--sheet-canvas-background); background: var(--sheet-canvas-primary); pointer-events: auto; cursor: crosshair; touch-action: none; }
.sheet-validation-checkbox-error { position: absolute; z-index: 6; left: 12px; right: 12px; bottom: 12px; }
.cell-note-preview { position: absolute; z-index: 3; box-sizing: border-box; user-select: text; touch-action: auto; }
.cell-note-preview :deep(textarea) { display: block; width: 100%; height: 100%; resize: none; overflow: auto; overscroll-behavior: contain;
  background: v-bind('token.colorBgContainer'); color: v-bind('token.colorText'); box-shadow: v-bind('token.boxShadowSecondary'); }
.cell-note-anchor { position: absolute; width: 4px; height: 4px; pointer-events: none; }
.cell-note-tooltip { max-width: 260px; max-height: 220px; overflow: hidden; white-space: pre-wrap; overflow-wrap: anywhere; }
.fill-handle-hovered :deep(.canvas-cell-input input), .fill-handle-hovered :deep(.canvas-cell-input textarea) { cursor: crosshair; }
.a11y-cell { position: absolute; width: 1px; height: 1px; padding: 0; margin: -1px; overflow: hidden; clip-path: inset(50%); white-space: nowrap; pointer-events: none; }
.shape-handle-announcement { position: absolute; width: 1px; height: 1px; padding: 0; margin: -1px; overflow: hidden; clip-path: inset(50%); white-space: nowrap; pointer-events: none; }
.canvas-surface-error { position: absolute; z-index: 4; top: 12px; inset-inline-start: 12px; max-width: calc(100% - 24px); }
.sheet-image-float-menu.sheet-image-popup { padding: 0; }
.sheet-image-popup-button { display: inline-flex; align-items: center; gap: 8px; height: auto; padding: 4px; }
.sheet-image-popup-arrow { display: none; }
.sheet-image-popup-button:is(:hover, :focus-visible, [aria-expanded="true"]) .sheet-image-popup-arrow { display: inline-block; }
.sheet-image-float-menu { position: absolute; z-index: 5; display: flex; gap: 4px; padding: 3px; border: 1px solid; border-radius: 4px; cursor: default; }
.sheet-drawing-float-menu { position: absolute; z-index: 6; display: flex; gap: 4px; padding: 3px; border: 1px solid; border-radius: 4px; cursor: default; }
.sheet-smart-art-text-clip { position: absolute; z-index: 7; overflow: hidden; pointer-events: none; }
.sheet-smart-art-text-editor { position: absolute; pointer-events: auto; }
.sheet-smart-art-text-editor :deep(.ant-form-item), .sheet-smart-art-text-editor :deep(.ant-form-item-control), .sheet-smart-art-text-editor :deep(.ant-form-item-control-input), .sheet-smart-art-text-editor :deep(.ant-form-item-control-input-content) { height:100%; margin:0; }
.sheet-drawing-context-anchor { position: absolute; width: 1px; height: 1px; pointer-events: none; }
.sheet-drawing-context-anchor > span { display: block; width: 1px; height: 1px; }
.sheet-drawing-error { position: absolute; z-index: 7; top: 32px; left: 48px; max-width: calc(100% - 70px); }
.sheet-image-error { position: absolute; z-index: 6; top: 32px; left: 48px; max-width: calc(100% - 70px); }
.sheet-watermark-error { position: absolute; z-index: 6; bottom: 48px; inset-inline-start: 48px; max-width: calc(100% - 70px); }
.sheet-conditional-error { position: absolute; z-index: 6; top: 48px; inset-inline-end: 24px; max-width: calc(100% - 70px); }
</style>
