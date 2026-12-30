<script setup lang="ts">
import { SheetAxes, isSheetAxis, type SheetAxis } from '../domain/sheet-axis-structure.ts'
import { nativeSheetRestriction } from '../domain/sheet-native-protection.ts'
import { NATIVE_EDITABLE_RANGE_COMMANDS } from '../api/native-editable-range-commands.ts'
import { hasEditableRangePassword } from '../domain/sheet-native-editable-ranges.ts'
import { assertNativeWorkbookChanges, canNativeCellEdit, canNativeRangeSelect } from '../features/sheet-protection/sheet-native-capabilities.ts'
import { NativeEditableRangeSessions, nativeEditableRangeCandidates } from '../features/sheet-protection/sheet-native-editable-range-access.ts'
import SheetNativeEditableRangesDialog from './spreadsheet/SheetNativeEditableRangesDialog.vue'

import SheetNativeProtectionDialog from './spreadsheet/SheetNativeProtectionDialog.vue'
import SheetWorkbookWindowsDialog from './spreadsheet/SheetWorkbookWindowsDialog.vue'
import SheetWorkbookWindowView from './spreadsheet/SheetWorkbookWindowView.vue'
import { WORKBOOK_WINDOW_COMMANDS } from '../api/workbook-native-protection-commands.ts'
import { applyWorkbookRevision, listWorkbookRevisionRows, WORKBOOK_REVISION_COMMANDS } from '../api/workbook-revision-commands.ts'
import { hasWorkbookReview, workbookReviewRows, workbookRevisionLocation, type WorkbookRevisionAction, type WorkbookRevisionRow } from '../features/sheet-protection/workbook-revision-review.ts'
import { sheetProtectionList, type SheetProtectionListItem } from '../features/sheet-protection/sheet-protection-list.ts'
import WorkbookRevisionDialog from './spreadsheet/WorkbookRevisionDialog.vue'
import { bindSheetInputCommandLocks } from '../features/sheet-workbench/sheet-input-command-locks.ts'

import { computed, defineAsyncComponent, inject, nextTick, onActivated, onDeactivated, onMounted, onUnmounted, provide, ref, shallowRef, toRaw, useId, watch } from 'vue'
import type { CSSProperties } from 'vue'
import { OfficeFontListKey } from '../platform/ribbon/ribbon-fonts'
import WorkbenchUIPart from '../platform/ribbon/WorkbenchUIPart.vue'
import WorkbenchExtensionHost from '../platform/ribbon/WorkbenchExtensionHost.vue'
import { workbenchMenuRegistryFor, WorkbenchMenuRegistryKey, INVOKE_WORKBENCH_MENU } from '../platform/ribbon/workbench-menu-registry'
import { RibbonEditorFocusScopeKey } from '../platform/ribbon/ribbon-popup-scope'
import { WORKBENCH_CONTROL_THEME } from '../platform/workbench-theme.ts'
import { WorkbenchThemeKey, workbenchThemeColorTokens } from '../platform/workbench-theme-colors'
import { Alert, Button, Checkbox, ConfigProvider, Form, FormItem, Input, Modal, Progress, Select, Spin, Splitter, SplitterPanel, Tooltip, Upload, theme } from 'antdv-next'
import { FOffice, type ChartComputationReadOptions, type FChart } from '../api/facade'
import type { OfficeStudio } from '../api/office-studio'
import { executeSheetWorkbenchCommand } from '../features/sheet-workbench/sheet-workbench-command.ts'
import { useSheetTextToColumns } from './spreadsheet/use-sheet-text-to-columns.ts'
import SheetTextToColumnsDialog from './spreadsheet/SheetTextToColumnsDialog.vue'
import { useSheetTextImport } from './spreadsheet/use-sheet-text-import.ts'
import { WORKBOOK_EXTERNAL_LINK_COMMANDS } from '../api/sheet-external-link-commands.ts'
import { bindSheetExternalFormulaPicks, sheetExternalFormulaSources } from '../api/sheet-formula-external-references.ts'
import { useSheetExternalLinks } from './spreadsheet/use-sheet-external-links.ts'
import SheetCellNoteDialog from './spreadsheet/SheetCellNoteDialog.vue'
import SheetCellThreadDialog from './spreadsheet/SheetCellThreadDialog.vue'
import { bindSheetCellNoteEditor, changeSheetCellNote, executeSheetCellNoteEdit, readSheetCellNoteForEditor, SHEET_CELL_NOTE_COMMANDS, sheetCellNoteRange, toggleSheetCellNoteVisibility,
  type SheetCellNoteChange, type SheetCellNoteTarget } from '../api/sheet-cell-note-commands'
import SheetThreadPanel from './spreadsheet/SheetThreadPanel.vue'
import { sheetThreadPanelMark } from '../features/sheet-workbench/sheet-thread-panel.ts'
import { equivalentModelData } from '../platform/commands/model-equivalence'
import { bindSheetCellThreadEditor, executeSheetCellThreadEdit, readSheetCellThreadForEditor, SHEET_CELL_THREAD_COMMANDS } from '../api/sheet-cell-thread-commands'
import type { SheetCellNote } from '../domain/sheet-cell-notes'
import { sheetCellCommentAt, sheetCellCommentsInRange, sheetThreadMessages, type SheetCellThread, type SheetCellThreadPerson } from '../domain/sheet-cell-threads'
import { applySheetCellThreadChange, type SheetCellThreadChange } from '../features/sheet-workbench/sheet-cell-thread-edit'
import SheetExternalLinksDialog from './spreadsheet/SheetExternalLinksDialog.vue'
import { useSheetXmlImport } from './spreadsheet/use-sheet-xml-import.ts'
import SheetXmlImportDialog from './spreadsheet/SheetXmlImportDialog.vue'
import { SHEET_XML_IMPORT_COMMANDS } from '../api/sheet-xml-import-commands.ts'
import { OPEN_SHEET_LEGACY_QUERY_OPERATION } from '../api/sheet-legacy-query-commands.ts'
import SheetLegacyQueryDialog from './spreadsheet/SheetLegacyQueryDialog.vue'
import { useSheetLegacyQueries } from './spreadsheet/use-sheet-legacy-queries.ts'
import { useSheetDataToolDialogs } from './spreadsheet/use-sheet-data-tool-dialogs.ts'
import SheetTextImportDialog from './spreadsheet/SheetTextImportDialog.vue'
import { SHEET_TEXT_IMPORT_COMMANDS } from '../api/sheet-text-import-commands.ts'
import { useSheetGoalSeek } from './spreadsheet/use-sheet-goal-seek.ts'
import SheetGoalSeekDialog from './spreadsheet/SheetGoalSeekDialog.vue'
import { useSheetSolver } from './spreadsheet/use-sheet-solver.ts'
import SheetSolverDialog from './spreadsheet/SheetSolverDialog.vue'
import { OPEN_SHEET_SOLVER_OPERATION } from '../api/sheet-solver-editors.ts'
import { OPEN_SHEET_GOAL_SEEK_OPERATION } from '../api/sheet-goal-seek-editors.ts'
import { useSheetRemoveDuplicates } from './spreadsheet/use-sheet-remove-duplicates.ts'
import SheetRemoveDuplicatesDialog from './spreadsheet/SheetRemoveDuplicatesDialog.vue'
import { OPEN_SHEET_REMOVE_DUPLICATES_OPERATION } from '../api/sheet-remove-duplicates-editors.ts'
import { OPEN_SHEET_TEXT_TO_COLUMNS_OPERATION } from '../api/sheet-text-to-columns-editors.ts'
import type { OfficePresenceMember } from '../features/collaboration/office-presence-value'
import { readOfficeEmbeddedSheetDrawing, readOfficeEmbeddedSheetTab } from '../features/collaboration/office-server-embedding'
import OfficeEmbeddedSheetTab from '../features/collaboration/views/OfficeEmbeddedSheetTab.vue'
import SpreadsheetEmbeddingOverlay from './spreadsheet/SpreadsheetEmbeddingOverlay.vue'
import OfficeOleSheetOverlay from '../features/attachments/OfficeOleSheetOverlay.vue'
import { OFFICE_OLE_COMMANDS } from '../features/attachments/office-ole-commands'
import { readOfficeOleResource } from '../features/attachments/office-ole-resource'
import { officeOleFor } from '../features/attachments/office-ole-runtime'
import { officeEmbedHasInnerBoundary } from '../features/embedding/office-embed-client-point'
import { sheetEmbeddingSceneWithContentHeights } from '../features/sheet-workbench/sheet-embedding-layout'
import type { ApiSheetSelection } from '../api/events.ts'
import { SPARKLINE_PUBLIC_COMMANDS } from '../api/sparkline-public-commands.ts'
import { bindSheetSparklineUiHost, sheetSparklineUiInput, sparklinePrimaryAddress, SHEET_SPARKLINE_OPEN_PANEL,
  SHEET_SPARKLINE_OPEN_SELECTOR, type SheetSparklineUiInput, type SheetSparklineUiCommand } from '../api/sheet-sparkline-ui-commands.ts'
import { canEditSparklinePanelRanges, readSparklinePanelState, resolveSparklinePanelAnchor, type SparklinePanelAnchor } from '../features/sparkline/sparkline-panel-state.ts'
import { sparklineApiRangeReference } from '../api/sparklines.ts'
import { createSparklineSamplesHostReader } from '../api/sparkline-samples-context.ts'
import { sparklinePanelOwnerCurrent, type SparklinePanelOwner } from '../features/sparkline/sparkline-panel-state.ts'
import { MOVE_SHEET_SELECTION_ENTER_TAB_COMMAND } from '../api/sheet-selection-commands.ts'
import { COPY_WORKSHEET_COMMAND, planWorksheetCopy, type CopyWorksheetCommandInput } from '../features/sheet-workbench/sheet-worksheet-copy.ts'
import { WORKSHEET_LIFECYCLE_COMMANDS, planWorksheetLifecycle, type WorksheetLifecycleCommandId, type WorksheetLifecycleCommandInput } from '../features/sheet-workbench/sheet-worksheet-lifecycle.ts'
import { COMMIT_SHEET_CELL_INPUT_COMMAND, sheetCellInputConflictMessage, type SheetCellInputCommandInput,
  type SheetCellInputCommandResult } from '../features/sheet-workbench/sheet-cell-input-command.ts'
import { planSheetCellInputTransaction, resolveSheetCellInputNavigationSelection } from '../features/sheet-workbench/sheet-cell-input-transaction.ts'
import { scanFormulaReferenceAreas } from '../features/formula/formula-reference-areas.ts'
import { sheetFormulaPickedAddress, sheetFormulaReferenceGuides, sheetFormulaReferenceSlot, sheetFunctionPickedReference, sheetFunctionReferenceSlot,
  type SheetFormulaReferenceCanvasState, type SheetFunctionReferenceRequest, type SheetFunctionReferenceResult } from '../features/sheet-workbench/sheet-formula-reference-pick.ts'
import { bindWorkbookCommandGuard, workbookCommandGuard, workbookCommandParamsSignature } from '../api/workbook-command-guards.ts'
import type { ExcelCellView, ExcelWorkbookView as DomainExcelWorkbookView } from '../services/excelViewAdapter'
import { applyExcelWorkbookView, parseCellKey, sheetViewCellAt, toExcelCellView, toExcelWorkbookView, toExcelWorkbookViewAsync } from '../services/excelViewAdapter'
import { createWorkbookWorkbenchViewSource } from '../services/workbook-workbench-view-source.ts'
import { retainSheetViewCellValueSources } from '../features/sheet-workbench/sheet-drawing-view-projection.ts'
import { createBlankWorkbook } from '../domain/model'
import { cloneModel } from '../domain/serialization.ts'
import type { CellRange, ChartModel, SlicerModel, WorkbookModel } from '../domain/model'
import { randomId } from '../api/model-utils.ts'
import { createChartDefinition, type ChartConfig } from '../features/charts/chart-engine.ts'
import { prepareChartReadPermissionGuard, ChartStatisticsService } from '../features/charts/services/chart-statistics-service.ts'
import { useSheetChartPanels } from '../features/charts/views/use-sheet-chart-panels'
import SpreadsheetCanvas from './spreadsheet/SpreadsheetCanvas.vue'
import ChartOverlay from './ChartOverlay.vue'
import { CHART_OBJECT_COMMANDS, chartObjectCapabilities, type ChartObjectTarget } from '../features/charts/chart-object-commands'
import type { ChartObjectChange } from '../features/charts/views/use-chart-object-actions'
import type { ChartEditPanelRoute } from '../features/charts/chart-edit-panel-route'
import { chartPositionForRange, chartSourceFromGridRange, type ChartLayoutChange, type ExcelWorkbookChartView } from './chart-overlay-model'
import type { DrawCommand } from '../rendering/contracts'
import { SpreadsheetGeometry, cellAddress, parseAddress, type GridHit, type GridRange, type SpreadsheetRenderSheet } from '../rendering/spreadsheet/layout'
import { addRange, containsCell, selectionBounds, selectionCount, subtractRange } from '../rendering/spreadsheet/selection'
import { ArrowDown, ArrowUp, Download, FileSpreadsheet, FolderOpen, ListRestart, Replace, Save, Search, X } from 'lucide-vue-next'
import WorkbenchRibbon from '../platform/ribbon/WorkbenchRibbon.vue'
import type { RibbonVariant } from '../platform/ribbon/ribbon-schema'
import { useWorkbenchDisplay, workbenchVisibility } from '../platform/workbench-display'
import { normalizeSheetZoomRatio, SHEET_ZOOM_COMMANDS, sheetZoomPercent } from '../domain/sheet-zoom.ts'
import SheetFormulaBar from './spreadsheet/SheetFormulaBar.vue'
import SheetExternalFormulaReferencePicker from './spreadsheet/SheetExternalFormulaReferencePicker.vue'
import type { SheetExternalFormulaRange } from '../features/sheet-workbench/sheet-formula-external-reference.ts'
import { WORKBOOK_EXTERNAL_CACHE_CELLS, WORKBOOK_EXTERNAL_LINK_LIMIT } from '../domain/sheet-external-links.ts'
import SheetFooter from './spreadsheet/SheetFooter.vue'
import { SHEET_TAB_MENU_IDS } from './spreadsheet/sheet-tab-menu.ts'
import { SHEET_PERMISSION_OPEN_PANEL, sheetPermissionPanelInput, type SheetPermissionPanelRequest, bindSheetTabUiHost, isSheetTabUiCommand, sheetTabUiContentCommand, sheetTabUiInput, SHEET_TAB_UI_COMMANDS,
  type SheetTabUiCommandId, type SheetTabUiInput, type SheetTabUiRequest } from '../api/sheet-tab-ui-commands.ts'
import { bindSheetSlicerUiHost, captureSheetSlicerUiInput, sheetSlicerUiInput, SHEET_SLICER_INSERT_DIALOG, type SheetSlicerUiInput } from '../api/sheet-slicer-ui-commands.ts'
import { bindSheetHyperlinkUiHost, captureSheetHyperlinkUiCommandTarget, type SheetHyperlinkUiCommand, type SheetHyperlinkUiInput } from '../api/sheet-hyperlink-ui-commands.ts'
import { isSheetPivotChartUiCommand, SHEET_PIVOT_CHART_UI_COMMANDS, type SheetPivotChartUiRequest } from '../api/sheet-pivot-chart-ui-commands.ts'
import { readPivotChartMenuSource } from '../features/pivot/services/pivot-chart-menu-source.ts'
import { useSheetPivotChartUi, type SheetPivotTableRangePreview } from './spreadsheet/use-sheet-pivot-chart-ui.ts'
import { isSheetPivotTableUiCommand, sheetPivotTableUiInput, SHEET_PIVOT_TABLE_UI_COMMANDS,
  type SheetPivotTableFilterUiRequest } from '../api/sheet-pivot-table-ui-commands.ts'
import { useSheetPivotTableUi } from './spreadsheet/use-sheet-pivot-table-ui.ts'
import { useSheetPivotTableSourcePick } from './spreadsheet/use-sheet-pivot-table-source-pick.ts'
import SheetPivotTableSourcePicker from './spreadsheet/SheetPivotTableSourcePicker.vue'
import SheetPivotTableInsertDialog from './spreadsheet/SheetPivotTableInsertDialog.vue'
import SheetPivotTableFilterDialog from './spreadsheet/SheetPivotTableFilterDialog.vue'
import { pivotTableFilterAtCell, pivotTableFilterCellAvailable } from '../features/pivot/services/pivot-table-report-layout.ts'
import { assertPivotReportEditPermission } from '../features/pivot/services/pivot-report-permissions.ts'
import { PIVOT_TABLE_COMMANDS } from '../features/pivot/services/pivot-report-api-types.ts'
import type { SheetPivotTableCanvasCommandInput } from '../features/pivot/services/sheet-pivot-table-canvas-controls.ts'
import { createSheetRibbon, type SlicerRibbonControlState } from './spreadsheet/sheet-ribbon'
import { defaultFreehandStyles, freehandRibbonCommands, freehandStyleFromInput, freehandToolFromInput } from '../platform/ribbon/freehand-ribbon.ts'
import type { FreehandTool } from '../features/drawing-groups/freehand-stroke.ts'
import type { useSheetFreehandCanvas } from './spreadsheet/use-sheet-freehand-canvas.ts'
import { canConfigurePanelSlicer, readSlicerPanelSourceFields } from '../features/slicer/slicer-panel-state'
import { OFFICE_HISTORY_COMMANDS } from '../features/history/office-history-ui.ts'
import { SHEET_ACTIVATION_OPERATION, SHEET_ACTIVATION_COMMAND_IDS, SET_WORKSHEET_ACTIVATE_COMMAND } from '../api/sheet-activation-commands.ts'
import { createSheetZoomOwner, sameSheetTabOwner, sameSheetTabContext, snapshotSheetTabContext, type SheetTabContext } from '../features/sheet-workbench/sheet-tab-navigation.ts'
import { canInsertSlicerDrawing, slicerDialogPlacement, resolveExplicitSlicerSource, resolveSheetSlicerInsertSource, sameSheetSlicerInsertSource, type SheetSlicerInsertSource } from '../features/sheet-workbench/sheet-slicer-insert-context.ts'
import { slicerPanelOwnerCurrent, type SlicerPanelOwner } from '../features/slicer/slicer-panel-owner'
import { applySheetCrosshairOperation, DEFAULT_SHEET_CROSSHAIR_STATE, SHEET_CROSSHAIR_OPERATIONS, sheetCrosshairPalette,
  type SheetCrosshairOperation } from '../features/sheet-crosshair/crosshair-highlight.ts'
import { fromSheetFreeze, selectionSheetFreeze, type SheetFreezeMode } from '../domain/sheet-freeze.ts'
import { SET_SHEET_FREEZE_COMMAND, SHEET_FREEZE_UI_COMMANDS } from '../api/sheet-freeze-commands.ts'
import { assertSheetAxisCommandOwner, sheetAxisCommandOwner } from '../features/sheet-workbench/sheet-axis-gesture.ts'
import { calculateSelectionStatistics, normalizeSheetViewState, parseSheetAddress, validateSheetName, type SheetViewState } from '../features/sheet-workbench/sheet-workbench'
import { normalizeSheetSelection, type SheetSelectionState } from '../features/sheet-workbench/sheet-selection.ts'
import { nextSheetSelectAll, type SheetSelectAllCycle } from '../features/sheet-workbench/sheet-select-all.ts'
import { planSheetArrowSelection, planSheetSelectionShortcut, SheetSelectionDirections, type SheetSelectionDirection, type SheetSelectionShortcutKey } from '../features/sheet-workbench/sheet-selection-navigation.ts'
import { prepareSheetViewFormulaModels, projectSheetViewFormulaResult } from '../features/sheet-workbench/sheet-view-formulas'
import { FormulaRecalculationService } from '../features/formula/formula-recalculation-service.ts'
import type { WorkbookFormulaTaskState } from '../features/formula/formula-task-store.ts'
import { SheetViewFormulaCoordinator } from '../features/sheet-workbench/sheet-view-formula-coordinator.ts'
import { formulaSpillEditorKey } from '../features/sheet-workbench/sheet-formula-spill-protection.ts'
import { fixedFormulaRange, isNativeArrayFormula } from '../features/formula/formula-fixed-array.ts'
import { effectiveFormulaHyperlink } from '../features/formula/formula-presentation.ts'
import { type SheetBorderOptions } from '../features/sheet-workbench/sheet-toolbar-format'
import { classifySheetNumberFormat } from '../features/sheet-workbench/sheet-number-format'
import { applySheetViewNumberFormatCommand, numberFormatActionForCommand, SHEET_NUMBER_FORMAT_COMMANDS, type SheetNumberFormatCommandInput } from '../features/sheet-workbench/sheet-number-format-command.ts'
import { applySheetViewFontFormatCommand, fontFormatActionForCommand, sheetFontFormatCommandForShortcut, SHEET_FONT_FORMAT_COMMAND_IDS, type SheetFontFormatCommandInput } from '../features/sheet-workbench/sheet-font-format-command.ts'
import { sheetHistoryDirection } from '../features/sheet-workbench/sheet-history-shortcut.ts'
import { sheetStyleSelectionProbes } from '../features/sheet-workbench/sheet-style-selection.ts'
import { applySheetViewBorderFormatCommand, borderFormatActionForCommand, createSheetBorderFormatState, SHEET_BORDER_FORMAT_COMMAND_IDS, SHEET_BORDER_FORMAT_COMMANDS, sheetBorderFormatCommandInput, sheetBorderFormatOptions, type SheetBorderFormatCommandInput, type SheetBorderFormatState } from '../features/sheet-workbench/sheet-border-format-command.ts'
import { rememberSheetColor, sheetBorderColor, sheetOpaqueColorHex, type SheetColorField, type SheetColorMemory } from '../features/sheet-workbench/sheet-colors.ts'
import { presentSheetCellNumber, sheetCellNumberPattern, sheetCellNumberValue } from '../features/sheet-workbench/sheet-number-presentation.ts'
import { createSheetCellEditorStart, editSheetCellInlineText, sheetCellContentKey, sheetCellInputText } from '../features/sheet-workbench/sheet-cell-edit.ts'
import { sheetCellInputActionForKey } from '../features/sheet-workbench/sheet-cell-edit-input.ts'
import { createSheetCellEditSession, getSheetCellEditConflict, resolveSheetDate1904, type SheetCellEditSession } from '../features/sheet-workbench/sheet-cell-edit-session.ts'
import { SheetCellInputEditRecorder, type SheetCellInputEditTrace, type SheetCellNativeInputEvent } from '../features/sheet-workbench/sheet-cell-input-trace.ts'
import { sheetCellFontValues, type SheetRichTextFontField } from '../features/sheet-workbench/sheet-cell-rich-text-style.ts'
import { previewSheetCellPlainInput, SheetCellInlineFormatDraft, SheetCellInlinePreviewOwner, type SheetCellInlineFormatEdit } from '../features/sheet-workbench/sheet-cell-inline-format.ts'
import { FORMAT_SHEET_CELL_INPUT_OPERATION, planSheetCellInlineFontFormat,
  type SheetCellInlineFontFormatInput, type SheetCellInlineFontFormatResult } from '../features/sheet-workbench/sheet-cell-inline-format-command.ts'
import { applySheetViewLayoutFormatCommand, getSheetViewLayoutFormatState, layoutFormatActionForCommand, SHEET_LAYOUT_FORMAT_COMMAND_IDS, type SheetLayoutFormatCommandInput } from '../features/sheet-workbench/sheet-layout-format-command.ts'
import { clearModeForCommand, SHEET_CLEAR_COMMAND_IDS, SHEET_CLEAR_COMMANDS } from '../features/sheet-workbench/sheet-clear-command.ts'
import { SHEET_MERGE_COMMAND_IDS } from '../features/sheet-workbench/sheet-merge-command.ts'
import { useSheetRangeEditor } from './spreadsheet/use-sheet-range-editor.ts'
import { useSheetSortFilterWorkbench } from './spreadsheet/use-sheet-sort-filter.ts'
import SheetMergeConfirmationDialog from './spreadsheet/SheetMergeConfirmationDialog.vue'
import { SHEET_AXIS_DIMENSION_COMMAND_IDS, refreshWorkbookAutoRowHeights, refreshWorkbookViewAutoRowHeights, sheetAxisDimensionActionForCommand, sheetAxisDimensionCommandInput } from '../features/sheet-workbench/sheet-axis-dimensions.ts'
import { useSheetAxisDimensions } from './spreadsheet/use-sheet-axis-dimensions.ts'
import { SHEET_AXIS_STRUCTURE_COMMAND_IDS } from '../features/sheet-workbench/sheet-axis-structure-command.ts'
import { SHEET_AXIS_VISIBILITY_COMMAND_IDS, SheetAxisVisibilityError } from '../features/sheet-workbench/sheet-axis-visibility.ts'
import { useSheetAxisVisibility } from './spreadsheet/use-sheet-axis-visibility.ts'
import { useSheetAxisStructure } from './spreadsheet/use-sheet-axis-structure.ts'
import { useSheetCellShift } from './spreadsheet/use-sheet-cell-shift.ts'
import { SHEET_CELL_SHIFT_COMMAND_IDS } from '../features/sheet-workbench/sheet-cell-shift-command.ts'
import SheetCellShiftConfirmationDialog from './spreadsheet/SheetCellShiftConfirmationDialog.vue'
import { sheetAxisHeaderRange } from '../features/sheet-workbench/sheet-axis-header-gesture.ts'
import SheetAxisSizeDialog from './spreadsheet/SheetAxisSizeDialog.vue'
import SheetFunctionDialog from './spreadsheet/SheetFunctionDialog.vue'
import { useSheetFunctionPreview, type SheetFunctionPanelTarget } from './spreadsheet/use-sheet-function-preview.ts'
import type { SheetFunctionPreviewRequest } from '../features/sheet-workbench/sheet-function-preview.ts'
import SheetCalculationOptionsDialog from './spreadsheet/SheetCalculationOptionsDialog.vue'
import { useSheetCalculationOptions } from './spreadsheet/use-sheet-calculation-options.ts'
import SheetRangeThemeDialog from './spreadsheet/SheetRangeThemeDialog.vue'
import { useSheetRangeTheme } from './spreadsheet/use-sheet-range-theme.ts'
import { parseChartSourceRange } from '../features/charts/chart-settings-draft'
import { useSheetHyperlinkRange, useSheetSingleRangePreview } from './spreadsheet/use-sheet-hyperlink-range.ts'
import { sheetChartSourceLocked } from '../features/sheet-workbench/sheet-chart-source.ts'
import SheetSingleRangeDialog from './spreadsheet/SheetSingleRangeDialog.vue'
import { useSheetTableWorkbench } from './spreadsheet/use-sheet-table-workbench.ts'
import SheetTableSelectorDialog from './spreadsheet/SheetTableSelectorDialog.vue'
import SheetTableRowDialog from './spreadsheet/SheetTableRowDialog.vue'
import { useSheetTableRowActions, SHEET_TABLE_STRUCTURE_UI_COMMANDS } from './spreadsheet/use-sheet-table-row-actions.ts'
import { useSheetTableInputConfirmation } from './spreadsheet/use-sheet-table-input-confirmation.ts'
import { planSheetTableTabNavigation } from '../features/sheet-tables/sheet-table-auto-expand.ts'
import { OPEN_SHEET_TABLE_SETTINGS_OPERATION } from '../features/sheet-tables/sheet-table-config.ts'
import { SHEET_TABLE_COMMANDS } from '../features/sheet-tables/sheet-table-create.ts'
import { OPEN_SHEET_RANGE_THEME_OPERATION, SHEET_RANGE_THEME_COMMANDS } from '../features/sheet-workbench/sheet-range-theme-command.ts'
import { useSheetImages } from './spreadsheet/use-sheet-images.ts'
import { useSheetDrawings } from './spreadsheet/use-sheet-drawings.ts'
import { useSheetDrawingSelection } from './spreadsheet/use-sheet-drawing-selection.ts'
import { reconcileWorkbookDrawingStates } from '../features/sheet-drawings/sheet-drawing-model-lifecycle.ts'
import type { SheetDrawingAffineGeometry, SheetDrawingRef } from '../domain/sheet-drawings.ts'
import { createSheetDrawingScene } from '../features/sheet-drawings/sheet-drawing-host.ts'
import { drawingPaintOrder, SHEET_DRAWING_GROUP_COMMAND_IDS } from '../features/drawing-groups/index.ts'
import { drawingAffineBounds, type DrawingAffineGeometry } from '../domain/drawing-affine.ts'
import { sheetClipboardObjectRange } from '../features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH, sheetOutlineHeaderExtents } from '../rendering/spreadsheet/layout.ts'
import SheetImagePickerDialog from './spreadsheet/SheetImagePickerDialog.vue'
import SheetImageEditorDialog from './spreadsheet/SheetImageEditorDialog.vue'
import SheetImageSaveDialog from './spreadsheet/SheetImageSaveDialog.vue'
import SheetWatermarkDialog from './spreadsheet/SheetWatermarkDialog.vue'
import { useSheetWatermark } from './spreadsheet/use-sheet-watermark.ts'
import { useSheetPrint } from './spreadsheet/use-sheet-print.ts'
import { useSheetShapes } from './spreadsheet/use-sheet-shapes.ts'
import SheetShapeFormatPanel from './spreadsheet/SheetShapeFormatPanel.vue'
import SheetSmartArtPanel from './spreadsheet/SheetSmartArtPanel.vue'
import { effectiveSheetDrawingProperties } from '../features/sheet-drawings/sheet-drawing-properties.ts'
import SheetShapeObjectList from './spreadsheet/SheetShapeObjectList.vue'
import SheetShapeTextDialog from './spreadsheet/SheetShapeTextDialog.vue'
import { SHEET_SHAPE_COMMANDS } from '../api/sheet-shape-commands.ts'
import { sheetShapeCatalogEntry } from '../features/sheet-shapes/sheet-shape-catalog.ts'
import SheetPrintDialog from './spreadsheet/SheetPrintDialog.vue'
import SheetPrintGridPanel from './spreadsheet/SheetPrintGridPanel.vue'
import { SHEET_PRINT_COMMANDS, SHEET_PRINT_COMMAND_IDS } from '../features/sheet-print/sheet-print-commands.ts'
import { sheetClipboardCapabilities as evaluateSheetClipboardCapabilities } from '../features/sheet-workbench/sheet-clipboard-capabilities.ts'
import type { SheetWatermarkUser } from '../domain/sheet-watermark.ts'
import { SHEET_WATERMARK_COMMAND_IDS } from '../features/sheet-watermark/sheet-watermark-commands.ts'
import { SHEET_INSTANCE_WATERMARK_COMMANDS } from '../features/sheet-watermark/sheet-watermark-instance.ts'
import { isVisibleSheetGrid } from '../features/sheet-workbench/sheet-worksheet-visibility.ts'
import { SHEET_IMAGE_COMMANDS, SHEET_IMAGE_COMMAND_IDS } from '../features/sheet-images/sheet-image-commands.ts'
import { measureSpreadsheetText } from '../rendering/spreadsheet/text-metrics.ts'
import type { SheetNumberFormatPreview } from '../rendering/spreadsheet/scene.ts'
import { buildSheetFunctionFormula, SHEET_COMMON_FUNCTION_CATALOG, SHEET_FUNCTION_CATALOG } from '../features/sheet-workbench/sheet-function-catalog'
import { findVisibleSheetRow, findVisibleSheetColumn } from '../features/sheet-workbench/sheet-row-visibility'
import { validateSheetDataValidationChanges } from '../features/sheet-validation/validation-engine.ts'
import { useSheetQuickValidationWorkbench } from './spreadsheet/use-sheet-quick-validation-workbench.ts'
import { sheetValidationSourceReader } from '../features/sheet-validation/validation-value-read.ts'
import { copyWorkbookFormulaClock, workbookFormulaClockOptions } from '../features/formula/workbook-formula-clock.ts'
import { capturePivotTablePanelOwner, readPivotTablePanelWorkbook, type PivotTablePanelHostContext,
  type PivotTablePanelOwner, type PivotTablePanelPreparation, type PivotTablePanelStandaloneContext } from '../features/pivot/services/pivot-table-panel-host.ts'
import { getPivotChartConfiguredField } from '../features/pivot/services/pivot-chart-engine.ts'
import { preparePivotTablePanelDependencies } from '../features/pivot/services/pivot-table-panel-dependencies.ts'
import { workbookTaskLifecycle } from '../platform/commands/workbook-task-lifecycle.ts'
import { formatValidationRange } from '../features/sheet-validation/validation-panel-state.ts'
import { resolveSheetClipboardCommand } from '../features/sheet-workbench/sheet-clipboard.ts'
import { useSheetClipboard } from './spreadsheet/use-sheet-clipboard.ts'
import { chartObjectClipboardIdFromContent } from '../features/charts/chart-object-clipboard.ts'
import { isChartType } from '../features/charts/chart-catalog.ts'
import { chartObjectClipboardStore } from '../features/charts/chart-object-clipboard-store.ts'
import type { SheetClipboardCapabilitiesInput, SheetClipboardPermissionEvaluator } from '../features/sheet-workbench/sheet-clipboard-capabilities.ts'
import { SHEET_FILL_COMMAND_IDS } from '../features/sheet-workbench/sheet-auto-fill.ts'
import { useSheetAutoFill } from './spreadsheet/use-sheet-auto-fill.ts'
import { useSheetRangeTask, sheetRangeArea, SHEET_RANGE_WORKER_THRESHOLD } from './spreadsheet/use-sheet-range-task.ts'
import { captureSheetClipboardHost } from './spreadsheet/sheet-clipboard-ui-host.ts'
import { sheetFormatTaskLabel, sheetFormatTaskWork, type SheetFormatTaskRequest } from '../features/sheet-workbench/sheet-format-task.ts'
import { planSheetRangeInWorker } from '../features/sheet-workbench/sheet-range-worker-plan.ts'
import { expandSheetBorderRanges } from '../features/sheet-workbench/sheet-cell-border.ts'
import { ComputeError } from '../compute/errors.ts'
import { assertProtectionRangesAvailable, canEditProtectedRanges as rangeEditAllowed, canEditWorksheetProtection as worksheetEditAllowed, canViewProtectedRanges, canViewWorksheetProtection,
  formatProtectionRange, parseProtectionRanges } from '../features/sheet-protection/range-protection.ts'
import { captureSheetProtectionUiHost, type SheetProtectionStandaloneContext } from './spreadsheet/sheet-protection-ui-host.ts'
import { SHEET_FORMAT_PAINTER_COMMAND_IDS } from '../features/sheet-workbench/sheet-format-painter-session.ts'
import { useSheetFormatPainter } from './spreadsheet/use-sheet-format-painter.ts'
import { observeSheetViewSnapshot, rawSheetViewSnapshot, sheetViewSnapshotRevision } from './spreadsheet/sheet-view-snapshot.ts'
import { createSheetViewModelReader } from './spreadsheet/sheet-view-model-reader.ts'
import { applySheetConditionalFormatsCommand } from '../features/conditional-formatting/conditional-format-command.ts'
import { useSheetConditionalFormattingWorkbench } from './spreadsheet/use-sheet-conditional-formatting-workbench.ts'
import { useSheetValidationCell } from './spreadsheet/use-sheet-validation-cell.ts'
import type { SheetValidationDropdownUiOptions } from '../features/sheet-validation/validation-dropdown-ui.ts'
import { useSheetValidationCheckbox } from './spreadsheet/use-sheet-validation-checkbox.ts'
import { useSheetValidationFeedback } from './spreadsheet/use-sheet-validation-feedback.ts'
import { useSheetDataValidationWorkbench } from './spreadsheet/use-sheet-data-validation-workbench.ts'
import {
  CONDITIONAL_FORMAT_EDITOR_TYPES, QUICK_CONDITIONAL_FORMAT_COMMANDS, quickConditionalFormatRules, quickConditionalFormatSelection,
  type ConditionalFormatPanelInitialType, type QuickConditionalFormatCommandId, type QuickConditionalFormatInput,
} from '../features/conditional-formatting/quick-conditional-formatting.ts'
import { CHANGE_SHEET_OUTLINE_COMMAND, getSheetOutlineHiddenSpans, getSheetOutlineUpdate, type ChangeSheetOutlineInput, type SheetOutlineAction, type SheetOutlineOperation } from '../features/sheet-outline/sheet-outline.ts'
import { SHEET_OUTLINE_COMMAND_IDS, sheetOutlineCommandInput } from '../features/sheet-outline/sheet-outline-command.ts'
import SheetOutlineActionDialog from '../features/sheet-outline/SheetOutlineActionDialog.vue'
import SheetOutlineSettingsDialog from '../features/sheet-outline/SheetOutlineSettingsDialog.vue'
import { useSheetOutlineWorkbench, sheetOutlineCommandForShortcut, OPEN_SHEET_OUTLINE_SETTINGS_OPERATION } from './spreadsheet/use-sheet-outline-workbench.ts'
import { createOfficeTranslator, createRibbonTranslator, provideWorkbenchRegionalSettings } from '../i18n/office-i18n.ts'
import { nextSheetMatchIndex, sheetFindIndexReader, type SheetFindBy, type SheetFindDirection, type SheetFindMatch, type SheetFindScope } from '../features/sheet-find-replace/sheet-find-replace.ts'
import { prepareSheetFindReplacements } from '../features/sheet-find-replace/sheet-find-query.ts'
import { useSheetFindResults, type SheetFindHostRequest } from './spreadsheet/use-sheet-find-results.ts'
import SheetFindResults from './spreadsheet/SheetFindResults.vue'
import { convertTextToNumber } from '../features/sheet-workbench/text-to-number.ts'
import { resolveSlicerBounds } from '../features/slicer/slicer-drawing.ts'
import { slicerControlItemStates } from '../features/slicer/slicer-control-selection.ts'
import { useSlicerCanvasData } from '../features/slicer/use-slicer-canvas-data.ts'
import { SlicerMemberQueryService } from '../features/slicer/slicer-member-query.ts'
import { getSlicerItems, readSlicerItemState } from '../features/slicer/slicer-engine.ts'
import { assertSlicerSourceReadPermission, assertSlicerViewPermission } from '../features/slicer/slicer-permissions.ts'
import { SLICER_PUBLIC_COMMANDS } from '../features/slicer/slicer-public-info.ts'
import type { SlicerPanelCommand } from '../features/slicer/slicer-panel-commands.ts'
import type { SheetFillCommitContext } from '../features/sheet-workbench/sheet-fill-gesture.ts'
import { registerSheetFilterPanelEditor, SHEET_FILTER_PANEL_COMMANDS } from '../api/sheet-filter-panel-commands.ts'
import { registerSheetFunctionEditor, SHEET_CALCULATION_OPTIONS_OPERATION, SHEET_INSERT_FUNCTION_OPERATION, SHEET_MORE_FUNCTIONS_OPERATION } from '../api/sheet-function-commands.ts'
import { isSheetQuickSumShortcut } from './spreadsheet/sheet-function-shortcuts.ts'
import { sheetHyperlinkFormLocales, sheetHyperlinkLocales } from '../i18n/sheets/locales/hyperlink.ts'
import SheetHyperlinkEditor from './spreadsheet/SheetHyperlinkEditor.vue'
import { hyperlinkEditorOptions } from '../features/sheet-workbench/sheet-hyperlink-editor.ts'
import { expandSheetMergedCommandRange } from '../features/sheet-workbench/sheet-range-command.ts'
import { absoluteSheetNameReference, applySheetDefinedName, listSheetDefinedNames, SHEET_DEFINED_NAME_COMMANDS, SHEET_NAME_WORKBOOK_SCOPE,
  type SheetDefinedName, type SheetNameAction, type SheetNameAccess } from '../features/sheet-workbench/sheet-defined-names.ts'
import { sheetNameDestinations, type SheetNameDestination } from '../features/sheet-workbench/sheet-name-destinations.ts'
import { sheetLinkDestination, type SheetLinkAnchor } from '../rendering/spreadsheet/hyperlink-anchor.ts'
import { SHEET_HYPERLINK_OPERATIONS, sheetPictureLinkAt, type SheetPictureLinkSelection, sheetHyperlinkHitSpan, sheetHyperlinkCopyText,
  type SheetHyperlinkRequest, type SheetHyperlinkHit, type SheetHyperlinkAccess, canSetSheetHyperlink, isSheetHyperlinkShortcut, normalizeExternalSheetHyperlink, parseSheetHyperlinkTarget, sheetHyperlinkTargetIncludesSelection, readSheetHyperlinkTooltip, SET_SHEET_HYPERLINK_COMMAND, REMOVE_SHEET_HYPERLINK_COMMAND } from '../features/sheet-workbench/sheet-hyperlink.ts'
import { sheetRichTextHyperlinks, type SheetHyperlinkSpan, type SheetRichTextHyperlink } from '../features/sheet-workbench/sheet-cell-rich-text-hyperlinks.ts'

defineOptions({ inheritAttrs: false })

// Splitter recreates its DOM inside ResizeObserver; pass sizing through its semantic styles.
const sheetSplitterStyles = computed<{ root: CSSProperties; panel: CSSProperties }>(() => ({
  root: { flex: '1 1 0', height: 'auto', minWidth: 0, minHeight: 0, overflow: 'hidden', alignItems: 'stretch',
    display: menuExtensions.value?.isUIVisible('content') === false ? 'none' : undefined },
  // The Canvas and its sibling drawing overlay must have the same origin.
  panel: { position: 'relative', display: 'flex', height: 'auto', minWidth: 0, minHeight: 0, overflow: 'hidden', padding: 0 },
}))

const PivotTablePanel = defineAsyncComponent(() => import('./spreadsheet/PivotTablePanel.vue'))
const PivotChartPanel = defineAsyncComponent(() => import('./spreadsheet/PivotChartPanel.vue'))
const ChartEditorPanel = defineAsyncComponent(() => import('./spreadsheet/ChartEditorPanel.vue'))
const ChartInsertDialog = defineAsyncComponent(() => import('../features/charts/views/ChartInsertDialog.vue'))
const SparklinePanel = defineAsyncComponent(() => import('./spreadsheet/SparklinePanel.vue'))
const SlicerPanel = defineAsyncComponent(() => import('./spreadsheet/SlicerPanel.vue'))
const SheetDataPanel = defineAsyncComponent(() => import('./spreadsheet/SheetDataPanel.vue'))
const SheetQuickSortRangeDialog = defineAsyncComponent(() => import('./spreadsheet/SheetQuickSortRangeDialog.vue'))
const SheetDataValidationPanel = defineAsyncComponent(() => import('./spreadsheet/SheetDataValidationPanel.vue'))
const SheetRangeProtectionPanel = defineAsyncComponent(() => import('./spreadsheet/SheetRangeProtectionPanel.vue'))
const SheetProtectionPanel = defineAsyncComponent(() => import('./spreadsheet/SheetProtectionPanel.vue'))
const CustomNumberFormatPanel = defineAsyncComponent(() => import('./spreadsheet/CustomNumberFormatPanel.vue'))
const ConditionalFormattingPanel = defineAsyncComponent(() => import('./spreadsheet/ConditionalFormattingPanel.vue'))
const SheetDefinedNameSidebar = defineAsyncComponent(() => import('./spreadsheet/SheetDefinedNameSidebar.vue'))
const SheetFunctionCatalogSidebar = defineAsyncComponent(() => import('./spreadsheet/SheetFunctionCatalogSidebar.vue'))

export type ExcelCell = ExcelCellView
export type ExcelSheet = SpreadsheetRenderSheet
export type ExcelWorkbook = Omit<DomainExcelWorkbookView, 'sheets'> & { sheets: ExcelSheet[]; charts?: ChartModel[] }

const props = withDefaults(defineProps<{ remotePresence?: readonly OfficePresenceMember[]; modelValue?: ExcelWorkbook; model?: ExcelWorkbook; studioWorkbookModel?: WorkbookModel; canUndo?: boolean; canRedo?: boolean; showHeader?: boolean; studio?: OfficeStudio; ribbonVariant?: RibbonVariant;
  windowView?: boolean;
  hidePasteOptions?: boolean; clipboardPermission?: SheetClipboardPermissionEvaluator; validationDropdownUi?: SheetValidationDropdownUiOptions; watermarkUser?: SheetWatermarkUser;
  clipboardContext?: Pick<SheetClipboardCapabilitiesInput, 'exclusiveRange' | 'shapeTextEditing'> }>(), {
  modelValue: undefined,
  model: undefined,
  studioWorkbookModel: undefined,
  canUndo: undefined,
  canRedo: undefined,
  showHeader: false,
  studio: undefined,
  ribbonVariant: 'classic',
  hidePasteOptions: false,
})
const { locale: officeLocale, region: officeRegion, direction: officeDirection, componentLocale } = provideWorkbenchRegionalSettings(() => props.studio?.regionalSettings)
const inheritedWorkbenchTheme = inject(WorkbenchThemeKey, undefined)
const sheetWorkbenchTheme = computed(() => props.studio?.workbenchTheme.currentTheme.value ?? inheritedWorkbenchTheme?.value)
provide(WorkbenchThemeKey, sheetWorkbenchTheme)
const componentTheme = computed(() => props.studio?.workbenchTheme.config.value ?? WORKBENCH_CONTROL_THEME)
const menuExtensions = computed(() => props.studio && !props.studio.isDisposed ? workbenchMenuRegistryFor(props.studio) : undefined)
provide(WorkbenchMenuRegistryKey, menuExtensions)

const emit = defineEmits<{
  (event: 'update:modelValue', value: ExcelWorkbook): void
  (event: 'update:model', value: ExcelWorkbook): void
  (event: 'change', value: ExcelWorkbook): void
  (event: 'calculation-state', value: WorkbookFormulaTaskState): void
  (event: 'edit-cell', payload: { sheetId: string; key: string; cell: ExcelCell }): void
  (event: 'import', file: File): void
  (event: 'save', value: ExcelWorkbook): void
  (event: 'export', value: ExcelWorkbook): void
  (event: 'undo', source?: { workbookId: string }): void
  (event: 'redo', source?: { workbookId: string }): void
  (event: 'notify', payload: { type: 'info' | 'success' | 'warning' | 'error'; message: string }): void
}>()

const columnCount = 12

function columnName(index: number) {
  let result = ''
  let value = index
  while (value >= 0) {
    result = String.fromCharCode((value % 26) + 65) + result
    value = Math.floor(value / 26) - 1
  }
  return result
}

function createDefaultWorkbook(): ExcelWorkbook {
  const cells: Record<string, ExcelCell> = {
    A1: { value: '季度销售汇总', bold: true },
    A2: { value: '产品 / 月份', bold: true, background: '#f3f6fa' },
    B2: { value: '一月', bold: true, background: '#f3f6fa', align: 'center' },
    C2: { value: '二月', bold: true, background: '#f3f6fa', align: 'center' },
    D2: { value: '三月', bold: true, background: '#f3f6fa', align: 'center' },
    E2: { value: '第一季度', bold: true, background: '#f3f6fa', align: 'center' },
    A3: { value: '云服务器' },
    B3: { value: '120' },
    C3: { value: '132' },
    D3: { value: '145' },
    E3: { value: '', cachedValue: '397', formula: '=SUM(B3:D3)', bold: true },
    A4: { value: '数据服务' },
    B4: { value: '98' },
    C4: { value: '106' },
    D4: { value: '118' },
    E4: { value: '', cachedValue: '322', formula: '=SUM(B4:D4)', bold: true },
    A5: { value: '安全产品' },
    B5: { value: '76' },
    C5: { value: '89' },
    D5: { value: '94' },
    E5: { value: '', cachedValue: '259', formula: '=SUM(B5:D5)', bold: true },
    A6: { value: '合计', bold: true, background: '#eaf3ff' },
    B6: { value: '', cachedValue: '294', formula: '=SUM(B3:B5)', bold: true, background: '#eaf3ff' },
    C6: { value: '', cachedValue: '327', formula: '=SUM(C3:C5)', bold: true, background: '#eaf3ff' },
    D6: { value: '', cachedValue: '357', formula: '=SUM(D3:D5)', bold: true, background: '#eaf3ff' },
    E6: { value: '', cachedValue: '978', formula: '=SUM(E3:E5)', bold: true, background: '#eaf3ff' },
    A8: { value: '说明', bold: true },
    A9: { value: '数据更新时间：2025-03-31' },
    B9: { value: '单位：万元', italic: true },
  }
  return {
    name: '季度销售汇总.xlsx',
    sheets: [
      { id: 'sheet-1', name: '销售汇总', cells, rowCount: 100, columnCount: columnCount },
      { id: 'sheet-2', name: '产品明细', cells: {}, rowCount: 100, columnCount: columnCount },
      { id: 'sheet-3', name: '数据透视', cells: {}, rowCount: 100, columnCount: columnCount },
    ],
  }
}

const workbookViewSource = createWorkbookWorkbenchViewSource()
const workbook = ref<ExcelWorkbook>(createInitialWorkbookView())
const canvasComputeClientFactory = computed(() => {
  const owner = props.studio
  return owner ? (options?: import('../compute/client.ts').ComputeClientOptions) => owner.createComputeClient(options) : undefined
})
const canvasTextWorkerFactories = computed(() => {
  const owner = props.studio, unitId = workbook.value.id
  return owner ? { computeClientFactory: canvasComputeClientFactory.value,
    mathWorkerFactory: () => owner.createAuxiliaryWorker('documentMath', unitId),
    paginationWorkerFactory: () => owner.createAuxiliaryWorker('documentPagination', unitId) } : undefined
})
function createInitialWorkbookView(): ExcelWorkbook {
  const author = props.studioWorkbookModel
  if (author && !workbookViewSource.context(author, props.studio)) throw new TypeError('studioWorkbookModel 必须是指定 Studio 当前持有的工作簿作者模型。')
  const view = author ? readStudioWorkbookView(author) : props.modelValue ?? props.model ?? createDefaultWorkbook()
  const copy = cloneWorkbook(view)
  workbookViewSource.copyContext(copy, view)
  return copy
}
function readStudioWorkbookView(model: WorkbookModel, studio = props.studio): ExcelWorkbook {
  return workbookViewSource.read(model, studio)
}
let autoHeightBaseline = cloneWorkbook(workbook.value)
const userId = computed(() => props.studio?.currentUserId ?? 'local-user')
const contextReadOnly = computed(() => props.studio?.isReadOnly === true)
const workbookStructureEditable = computed(() => !contextReadOnly.value && workbook.value.nativeProtection?.flags.structure !== true)
const standaloneNativeEditableRangeSessions = new NativeEditableRangeSessions()
const nativeRangeUnitId = () => workbook.value.id ?? 'standalone-workbook'
function nativeRangeAccess() {
  const studio = props.studio
  return studio ? studio.nativeEditableRangeAccess(nativeRangeUnitId())
    : standaloneNativeEditableRangeSessions.access(nativeRangeUnitId(), userId.value)
}
function canEditWorksheetProtection(...args: Parameters<typeof worksheetEditAllowed>): boolean { return !contextReadOnly.value && worksheetEditAllowed(...args) }
function canEditProtectedRanges(...args: Parameters<typeof rangeEditAllowed>): boolean { return !contextReadOnly.value && rangeEditAllowed(...args) }
const detachedFormulaService = new FormulaRecalculationService()
const detachedFormulaDocumentId = `sheet-formulas-${useId()}`
let detachedFormulaRevision = 0
const standalonePivotHost = shallowRef<PivotTablePanelStandaloneContext>()
let standaloneFormulaOwner: object = {}
let publishingStandaloneDerived = false
onUnmounted(() => { cancelReplacement(); detachedFormulaService.dispose(); standaloneFormulas.dispose() })
const watermarkUser = computed(() => ({ name: userId.value, uid: userId.value, ...props.watermarkUser }))
const availableSheets = computed(() => workbook.value.sheets.filter(sheet => canViewWorksheetProtection(sheet, userId.value)))
const activeSheetId = ref(availableSheets.value.find(sheet => sheet.id === workbook.value.activeSheetId && sheet.visible !== false)?.id ?? availableSheets.value.find(sheet => sheet.visible !== false)?.id ?? '')
const pivotRangePreviewActive = ref(false)
let pivotRangePreviewOwner: object | undefined, pivotRangePreviewGeneration = 0
const selectedKey = ref('A1')
const selectionAnchor = ref('A1')
let headerSelectionAnchor: { axis: SheetAxis; index: number } | undefined
let headerSelectionBase: GridRange[] = []
let applyingHeaderSelection = false
let applyingApiSelection = false
let syncingUiSelection = false
let applyingShortcutSelection = false
let standaloneSelectionTabStart: SheetSelectionState | undefined
let standaloneInputGeneration = 0
const selectedRanges = ref<GridRange[]>([{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }])
const activeSelectionIndex = ref(-1)
const emptyCellSelection: string[] = []
const editingKey = ref<string | null>(null)
const editValue = ref('')
const cellEditArrowCommits = ref(false)
let standaloneSelectAllCycle: SheetSelectAllCycle | undefined
const editSession = shallowRef<SheetCellEditSession | null>(null)
let editRecorder: SheetCellInputEditRecorder | undefined
let editInlineDraft: SheetCellInlineFormatDraft | undefined
const editInlinePreview = new SheetCellInlinePreviewOwner()
const editFontRevision = ref(0)
const editTextSelection = ref<{ start: number; end: number; host: 'cell' | 'formula' }>({ start: 0, end: 0, host: 'cell' })
const ribbonEditorOwner = useId()
provide(RibbonEditorFocusScopeKey, { ownerId: ribbonEditorOwner })
let editSessionStudio: OfficeStudio | undefined
const cellInputContext = () => ({ sessionId: editSession.value?.sessionId, value: editRecorder?.value ?? editValue.value })
const cellEditorComposing = ref(false), formulaEditorComposing = ref(false)
const editComposing = computed(() => cellEditorComposing.value || formulaEditorComposing.value)
watch(() => props.studio, () => { cancelEdit() }, { flush: 'sync' })
const selecting = ref(false)
let cellSelectionBase: GridRange[] | undefined
const formulaInput = ref<InstanceType<typeof SheetFormulaBar> | null>(null)
const spreadsheetCanvas = ref<InstanceType<typeof SpreadsheetCanvas> | null>(null)
const sheetViewportOrigin = ref({ x: 0, y: 0 })
const sheetViewportHeaderSize = ref<{ width: number; height: number }>()
const printPending = ref(false)
const workbookSnapshotPending = ref(false)
const shapeUiOpen = ref(false)
const chartOverlay = ref<InstanceType<typeof ChartOverlay> | null>(null)
const displayPreference = useWorkbenchDisplay()
const chrome = computed(() => {
  const chrome = workbenchVisibility(displayPreference?.value.chrome ?? 'full'), extensions = menuExtensions.value
  return { ...chrome, header: chrome.header && extensions?.isUIVisible('header') !== false && extensions?.isUIVisible('header-menu') !== false,
    toolbar: chrome.toolbar && extensions?.isUIVisible('toolbar') !== false, footer: chrome.footer && extensions?.isUIVisible('footer') !== false }
})
const standaloneZoom = ref<number>(displayPreference?.value.zoom ?? 100)
const standaloneCrosshair = shallowRef(DEFAULT_SHEET_CROSSHAIR_STATE)
const crosshair = computed(() => props.studio && !props.studio.isDisposed ? props.studio.getSheetCrosshairState() : standaloneCrosshair.value)
const searchText = ref('')
const replaceText = ref('')
const findBy = ref<SheetFindBy>('value')
const findDirection = ref<SheetFindDirection>('row')
const findScope = ref<SheetFindScope>('sheet')
const findCaseSensitive = ref(false)
const findWholeCell = ref(false)
const findSelectionOnly = ref(false)
const findSelectionRanges = ref<GridRange[]>([])
const activeTab = ref('home')
const nameError = ref('')
const searchOpen = ref(false)
const findReplaceOpen = ref(false)
const findComposing = ref(false)
const showFindResults = ref(false)
const findWorkbookRevision = ref(0)
const readStandaloneModel = createSheetViewModelReader(() => workbook.value, () => findWorkbookRevision.value, () => officeRegion.value)
function readWorkbookModel(): WorkbookModel | undefined {
  const studio = props.studio, unitId = workbook.value.id
  return studio && unitId ? studio.getWorkbookModel(unitId) : readStandaloneModel()
}
const findResults = ref<InstanceType<typeof SheetFindResults>>()
const replacePending = ref(false), replaceExamined = ref(0)
let replacementController: AbortController | undefined
function cancelReplacement(): void { replacementController?.abort(); replacementController = undefined; replacePending.value = false }
const searchInput = ref<{ focus: () => void } | null>(null)
const renameSheetId = ref<string | null>(null)
const renameValue = ref('')
const renameError = ref('')
const viewSessions = new Map<string, SheetViewState>()
watch(() => displayPreference?.value.zoom, value => {
  if (value === undefined) return
  for (const [id, session] of viewSessions) viewSessions.set(id, { ...session, zoom: value })
  setActiveSheetZoom(value)
})
const chartCommands = shallowRef<DrawCommand[]>([])
function publishChartCommands(commands: DrawCommand[], frameReady = false): void {
  chartCommands.value = commands
  if (!frameReady) return
  const canvas = spreadsheetCanvas.value, sheetId = activeSheet.value?.id
  // ChartOverlay has already coalesced this preview in requestAnimationFrame.
  // Flush Vue's prop update, then paint in that frame instead of queuing another.
  void nextTick(() => {
    if (canvas && canvas === spreadsheetCanvas.value && chartCommands.value === commands && activeSheet.value?.id === sheetId) canvas.renderOverlayFrame()
  })
}
const focusedChartId = ref<string | null>(null)
const hyperlinkDialogOpen = ref(false)
const hyperlinkForm = computed(() => sheetHyperlinkFormLocales[officeLocale.value] ?? sheetHyperlinkFormLocales['en-US']!)
const hyperlinkSelection = shallowRef<SheetLinkAnchor['selection']>()
const hyperlinkShowLabel = ref(true)
let restoreHyperlinkFocus = true
function dismissHyperlinkEditor(restore: boolean) {
  linkPicker.finish()
  restoreHyperlinkFocus = restore
  hyperlinkDialogOpen.value = false
}
const hyperlinkOptions = computed(() => {
  const target = hyperlinkCell.value
  const empty = { worksheet: [], definedName: [] }
  if (!target || !hyperlinkDialogCurrent(target) || !canReadSheetContentOwner()) return empty
  const model = target.studio.getWorkbookModel(target.unitId)
  if (!model) return empty
  const allowed = new Set(model.sheets.filter(sheet => sheet.visible !== false && canViewWorksheetProtection(sheet, userId.value)).map(sheet => sheet.id))
  return hyperlinkEditorOptions(model, id => allowed.has(id))
})
const hyperlinkEditor = computed<SheetLinkAnchor | undefined>(() => hyperlinkDialogOpen.value && hyperlinkCell.value
  ? { key: hyperlinkCell.value.key, span: hyperlinkSpan.value, selection: hyperlinkSelection.value } : undefined)
const hyperlinkTarget = ref('')
const hyperlinkDisplay = ref('')
const hyperlinkTooltip = ref('')
const hyperlinkError = ref('')
const hyperlinkLabels = computed(() => sheetHyperlinkLocales[officeLocale.value] ?? sheetHyperlinkLocales['en-US']!)
const hyperlinkCell = shallowRef<(SheetHyperlinkRequest & { unitId: string; studio: OfficeStudio }) | null>(null)
const hyperlinkSpan = ref<SheetHyperlinkSpan>()
const hyperlinkPicture = shallowRef<SheetPictureLinkSelection>()
const hyperlinkLinks = shallowRef<SheetRichTextHyperlink[]>([])
const editingHyperlink = ref<string>()
const workbenchRef = ref<HTMLElement | null>(null)
type SheetTabWorkbenchRequest = Pick<SheetTabUiRequest, 'commandId' | 'sheetId' | 'assertCurrent'>
const sheetFooter = ref<{ requestUi(request: SheetTabWorkbenchRequest): boolean } | null>(null)
const isFullscreen = ref(false)
const pivotPanelOpen = ref(false)
const pivotPanelReportId = ref<string>()
const pivotSource = ref('')
const slicerPanelOpen = ref(false)
const slicerKind = ref<'slicer' | 'timeline'>('slicer')
const slicerInsertionOptions = shallowRef<Readonly<SheetSlicerUiInput>>()
const slicerInsertionTarget = shallowRef<SheetSlicerInsertSource>()
const slicerPanelSection = ref<'settings' | 'styles' | 'connections'>('settings')
const selectedSlicerId = ref('')
const dataPanelOpen = ref(false)
const dataToolDialogs = useSheetDataToolDialogs()
const dataPanelMode = ref<'filter' | 'sort'>('filter')
const dataPanelRange = ref('A1')
const dataPanelPrimary = ref<{ row: number; column: number }>()
const dataPanelColumn = ref<number>()
const dataPanelTableId = ref<string>()
const functionPanelOpen = ref(false)
const definedNamesOpen = ref(false), definedNamesWidth = ref(333)
const functionCatalogOpen = ref(false)
const functionCategory = ref<string | null>(null)
const functionName = ref('SUM')
const functionArguments = ref('')
const functionError = ref('')
const functionPanelTarget = shallowRef<SheetFunctionPanelTarget>()
const functionPreviewRequest = shallowRef<SheetFunctionPreviewRequest>()
const functionReferenceRequest = shallowRef<SheetFunctionReferenceRequest>()
const functionReferenceResult = shallowRef<SheetFunctionReferenceResult>()
let functionReferenceSequence = 0
const validationPanelOpen = ref(false)
const validationPanelComposing = ref(false)
const validationPanelRange = ref('A1')
const validationPanelRuleId = ref<string>()
const validationPanelInitialType = ref<'checkbox' | 'list' | 'date' | 'time' | undefined>()
const nativeProtectionOpen = ref(false)
const nativeProtectionScope = ref<'sheet' | 'workbook'>('sheet')
const workbookWindowsOpen = ref(false)
const workbookReviewOpen = ref(false)
const workbookReviewError = ref('')
const workbookReviewPermissionGeneration = ref(0)
const workbookWindowViewIndex = ref<number>()
interface NativeRangeEditRequest {
  key: string; unitId: string; sheetId: string; user: string; studio?: OfficeStudio
  initialValue?: string; target: 'cell' | 'formula'; focus: boolean
}
const nativeEditableDialog = shallowRef<{ mode: 'manage' | 'unlock'; names?: string[]; request?: NativeRangeEditRequest }>()
let resumeNativeRangeEdit: NativeRangeEditRequest | undefined
function afterNativeEditableRangeDialogClose() {
  const request = resumeNativeRangeEdit
  resumeNativeRangeEdit = undefined
  if (request && request.unitId === nativeRangeUnitId() && request.sheetId === activeSheetId.value && request.user === userId.value
    && request.studio === props.studio && workbenchActive.value) {
    beginEdit(request.key, request.initialValue, request.target, request.focus)
    if (editingKey.value) return
  }
  restoreProtectionFocus()
}
const protectionPanelOpen = ref(false)
const protectionPanelRuleId = ref<string>()
const protectionPreview = ref<CellRange[]>([])
watch(protectionPanelOpen, open => {
  if (!open) { protectionPanelRuleId.value = undefined; protectionPreview.value = [] }
}, { flush: 'sync' })
const protectionPanelRange = ref('A1')
const protectionPanelRanges = ref<ReturnType<typeof selectedModelRanges>>([])
const worksheetProtectionSheetId = ref<string | null>(null)
const protectionStartNew = ref(false)
const sparklinePanelOpen = ref(false)
const sparklineTargetRange = ref('A1')
interface SparklineWorkbenchContext {
  anchor?: SparklinePanelAnchor
  presentation?: 'settings' | 'selector'
  key: number; studio: OfficeStudio; workbookId: string; sheetId: string; targetRange: string; targetRanges: string[]
  setOpen(open: boolean): void; applied(): void; closed(owner?: SparklinePanelOwner): void
}
let sparklineContextSequence = 0
const sparklineContext = shallowRef<SparklineWorkbenchContext>()
const customNumberFormatOpen = ref(false)
const numberFormatPreview = ref<SheetNumberFormatPreview>()
const sheetSidebarWidth = ref(384)
const conditionalFormattingSidebarWidth = ref(384)
const validationSidebarWidth = ref(312)
const functionCatalogSidebarWidth = ref(384)
const workbenchActive = ref(true)
const sheetInputLocks = bindSheetInputCommandLocks(() => ({ studio: props.studio, unitId: workbook.value.id,
  input: workbenchActive.value && editingKey.value ? editValue.value.startsWith('=') ? 'formula' : editValue.value ? 'text' : 'empty' : undefined,
  composing: workbenchActive.value && editComposing.value }))
onUnmounted(() => sheetInputLocks.dispose())
// Editing a cell replaces the workbook snapshot while the window owner stays the same.
watch([() => props.studio, () => workbook.value.id, workbenchActive], () => {
  workbookWindowViewIndex.value = undefined
})
function openWorkbookWindowView(index: number): void {
  if (!props.studio || !workbenchActive.value || props.windowView || !finishEdit()) return
  workbookWindowsOpen.value = false
  workbookWindowViewIndex.value = index
}
function closeWorkbookWindowView(): void {
  workbookWindowViewIndex.value = undefined
  restoreProtectionFocus()
}
const standaloneFormulas = new SheetViewFormulaCoordinator(`${detachedFormulaDocumentId}-live`, {
  read: () => ({ view: workbook.value, owner: standaloneFormulaOwner, revision: standaloneInputGeneration,
    userId: userId.value, region: officeRegion.value, active: workbenchActive.value
      && (!props.studio || !props.studio.isDisposed && (!workbook.value.id || !props.studio.getWorkbookModel(workbook.value.id))) }),
  publish: (view, current) => {
    if (!current() || view === workbook.value) return
    refreshWorkbookViewAutoRowHeights(view, autoHeightBaseline, { measure: props.studio?.sheetTextMeasure ?? measureSpreadsheetText, region: officeRegion.value })
    if (!current()) return
    publishingStandaloneDerived = true
    try {
      workbook.value = view
      const rawSnapshot = cloneWorkbook(workbook.value)
      const snapshot = props.studio ? rawSnapshot : observeSheetViewSnapshot(rawSnapshot)
      autoHeightBaseline = rawSnapshot
      emit('update:modelValue', snapshot)
      if (current()) emit('update:model', snapshot)
    } finally { publishingStandaloneDerived = false }
  },
  state: state => emit('calculation-state', state),
})
watch([() => props.studio, () => toRaw(workbook.value), workbenchActive, userId, officeRegion], () => {
  if (publishingStandaloneDerived) return
  standaloneFormulaOwner = {}
  standaloneFormulas.cancel()
}, { flush: 'sync' })
watch([() => props.studio, () => toRaw(workbook.value), workbenchActive, userId, officeRegion, activeSheetId], () => {
  detachedFormulaRevision++
  detachedFormulaService.cancel()
}, { flush: 'sync' })
const conditionalFormattingOpen = ref(false)
const conditionalFormattingPanel = ref<InstanceType<typeof ConditionalFormattingPanel>>()
const sparklinePanel = shallowRef<{ rangeCanvas?: SheetFormulaReferenceCanvasState
  pickRange(owner: string, range: GridRange, append?: boolean): void; cancelRangePick(): void }>()
const sparklineRangeCanvas = computed(() => {
  const context = sparklineContext.value
  if (sparklinePanelOpen.value && context && workbenchActive.value && props.studio === context.studio
    && workbook.value.id === context.workbookId && activeSheetId.value === context.sheetId && !embeddedTab.value) return sparklinePanel.value?.rangeCanvas
})
const conditionalRangePickerActive = computed(() => conditionalFormattingOpen.value && conditionalFormattingPanel.value?.rangePickerOpen === true)
const conditionalRangeCanvas = computed(() => conditionalRangePickerActive.value ? conditionalFormattingPanel.value?.rangeCanvas : undefined)
const validationCellOpen = ref(false)
const functionEntries = computed(() => functionCategory.value === '常用与统计' ? SHEET_COMMON_FUNCTION_CATALOG
  : SHEET_FUNCTION_CATALOG.filter(entry => functionCategory.value === null || entry.category === functionCategory.value))
const sortBusy = ref(false)
const sortProgress = ref('')
const chartWorkbook = computed(() => workbook.value as ExcelWorkbookChartView)
const sheetCharts = computed(() => (workbook.value.charts ?? []).filter(chart => chart.sheetId === activeSheetId.value))
const focusedChart = computed(() => sheetCharts.value.find(chart => chart.id === focusedChartId.value) ?? null)
const activeSheet = computed(() => availableSheets.value.find((sheet) => sheet.id === activeSheetId.value && sheet.visible !== false) ?? availableSheets.value.find(sheet => sheet.visible !== false))
const canOpenFindPanel = computed(() => workbenchActive.value && !!activeSheet.value && !activeSheet.value.chartSheet
  && !embeddedTab.value && !editingKey.value && !editComposing.value && !conditionalRangePickerActive.value)
// Selection/comment expansion uses only merges and axes. Building the text
// overflow index here would subscribe this second geometry to every cell.
const selectionMergeGeometry = computed(() => activeSheet.value ? new SpreadsheetGeometry({ ...activeSheet.value, cells: {} }) : undefined)
type CellNoteSession = { id: number; studio?: OfficeStudio; target: SheetCellNoteTarget; note?: SheetCellNote; key: string; anchors: string[] }
const cellNoteSession = shallowRef<CellNoteSession>()
let cellNoteEpoch = 0, publishingCellNote: CellNoteSession | undefined
const cellNotePlacement = computed(() => {
  const owner = cellNoteSession.value
  if (owner && owner.anchors.length <= 1) return spreadsheetCanvas.value?.cellNotePlacement(owner.target.sheetId, owner.key)
})
const cellNoteError = ref('')
const cellNoteAccess = computed(() => selectedNoteAccess(selectedKey.value))
const cellNoteLocks = computed(() => {
  const studio = props.studio, unitId = workbook.value.id
  if (!studio || studio.isDisposed || !unitId) return undefined
  return {
    open: !!studio.getCommandDisabledReasons(SHEET_CELL_NOTE_COMMANDS.open, unitId).length,
    set: !!studio.getCommandDisabledReasons(SHEET_CELL_NOTE_COMMANDS.set, unitId).length,
    remove: !!studio.getCommandDisabledReasons(SHEET_CELL_NOTE_COMMANDS.remove, unitId).length,
    toggleVisibility: !!studio.getCommandDisabledReasons(SHEET_CELL_NOTE_COMMANDS.toggleVisibility, unitId).length,
  }
})
type CellThreadSession = { id: number; studio?: OfficeStudio; book?: object; target: SheetCellNoteTarget; thread?: SheetCellThread; key: string; anchors: string[] }
const cellThreadSession = shallowRef<CellThreadSession>()
const cellThreadError = ref('')
const cellThreadAccess = computed(() => selectedThreadAccess(selectedKey.value))
let cellThreadEpoch = 0, publishingCellThread: CellThreadSession | undefined
const cellThreadPeople = computed(() => {
  const session = cellThreadSession.value, sheet = activeSheet.value
  if (!session || !sheet || !selectedThreadAccess(session.key)?.editable) return []
  const people = new Map<string, SheetCellThreadPerson>(), user = userId.value
  for (const thread of sheet.cellThreads ?? []) {
    const merge = selectionMergeGeometry.value?.mergeAt(thread.row, thread.col)
    if (!canViewProtectedRanges(sheet, [{ startRow: merge?.startRow ?? thread.row, endRow: merge?.endRow ?? thread.row,
      startCol: merge?.startColumn ?? thread.col, endCol: merge?.endColumn ?? thread.col }], user)) continue
    for (const message of sheetThreadMessages(thread)) {
      people.set(message.author.id, message.author)
      for (const mention of message.mentions ?? []) people.set(mention.person.id, mention.person)
    }
  }
  return [...people.values()]
})
const activeChartPage = computed(() => activeSheet.value?.chartSheet
  ? sheetCharts.value.find(chart => chart.id === activeSheet.value!.chartSheet!.primaryChartId) : undefined)
const editOwnerSheet = computed(() => editSession.value && workbook.value.sheets.find(sheet => sheet.id === editSession.value!.sheetId))
function formulaEditOwnerCurrent(): boolean {
  const session = editSession.value, sheet = editOwnerSheet.value, studio = props.studio
  const position = session && parseCellKey(session.key)
  return !!session && !!sheet && !!position && studio === editSessionStudio && workbook.value.id === session.documentId
    && editingKey.value === session.key && workbenchActive.value && editValue.value.startsWith('=')
    && canViewWorksheetProtection(sheet, userId.value) && canEditWorksheetProtection(sheet, userId.value)
    && canViewProtectedRanges(sheet, [{ startRow: position.row, endRow: position.row, startCol: position.col, endCol: position.col }], userId.value)
    && canEditProtectedRanges(sheet, [{ startRow: position.row, endRow: position.row, startCol: position.col, endCol: position.col }], userId.value)
    && (!studio || !session.documentId || studio.activeWorkbookId === session.documentId && studio.editor.state.activeKind === 'workbook')
}
function keepFormulaEditOnSheet(sheetId: string): boolean {
  const sheet = availableSheets.value.find(candidate => candidate.id === sheetId && candidate.visible !== false)
  const unitId = workbook.value.id
  const domainSheet = unitId ? props.studio?.getWorkbookModel(unitId)?.sheets.find(candidate => candidate.id === sheetId) : undefined
  return !!sheet && formulaEditOwnerCurrent() && !sheet.chartSheet && !readOfficeEmbeddedSheetTab(domainSheet?.metadata)
}
const zoom = computed(() => {
  const studio = props.studio, unitId = workbook.value.id, sheet = activeSheet.value
  if (pivotRangePreviewActive.value || !studio || studio.isDisposed || !unitId || !sheet || !studio.getWorkbookModel(unitId)) return standaloneZoom.value
  return sheetZoomPercent(studio.getWorksheetZoomRatio(unitId, sheet.id, (displayPreference?.value.zoom ?? 100) / 100))
})
watch([() => props.studio, () => workbook.value.id], ([studio, unitId], _previous, onCleanup) => {
  if (!studio || studio.isDisposed || !unitId) return
  const guard = studio.registerWorksheetZoomGuard(unitId, () => props.studio === studio && workbook.value.id === unitId && workbenchActive.value && Boolean(editingKey.value))
  onCleanup(() => guard.dispose())
}, { immediate: true })
const getSheetZoomOwner = createSheetZoomOwner(() => {
  const studio = props.studio, unitId = workbook.value.id
  const live = studio && !studio.isDisposed && unitId ? studio.getWorkbookModel(unitId) : undefined
  return [studio, unitId, activeSheetId.value, userId.value, workbenchActive.value, studio?.isDisposed,
    studio?.currentUserId, studio?.activeWorkbookId, studio?.editor.state.activeKind, live, live?.activeSheetId,
    studio?.workbenchNavigationGeneration, unitId ? studio?.editor.history.units[unitId] : undefined]
})
function getSheetTabContext(): SheetTabContext {
  const studio = props.studio, unitId = workbook.value.id
  const live = studio && !studio.isDisposed && unitId ? studio.getWorkbookModel(unitId) : undefined
  return {
    owner: [studio, unitId, activeSheetId.value, userId.value, workbenchActive.value, studio?.isDisposed,
      studio?.currentUserId, studio?.activeWorkbookId, studio?.editor.state.activeKind, studio?.workbenchNavigationGeneration,
      live && unitId ? studio?.editor.history.units[unitId] : undefined],
    source: live ?? workbook.value, workbookId: unitId, activeSheetId: activeSheetId.value,
    revision: live && studio && unitId ? studio.getWorkbookRevision(unitId) : standaloneInputGeneration,
    historyGeneration: live && studio && unitId ? studio.editor.history.captureSavepoint(unitId).generation : standaloneInputGeneration,
  }
}
function sheetTabCommandDisabled(commandId: string, sheetId: string): boolean {
  const studio = props.studio, unitId = workbook.value.id, sheet = availableSheets.value.find(candidate => candidate.id === sheetId)
  const viewing = commandId === SHEET_TAB_UI_COMMANDS.showMenu || commandId === SHEET_TAB_MENU_IDS.viewProtection || commandId === 'sheet.operation.open-range-protection'
  if (!workbenchActive.value || !sheet || studio?.isDisposed || studio && !unitId || !viewing && contextReadOnly.value) return true
  const contentCommand = isSheetTabUiCommand(commandId) ? sheetTabUiContentCommand(commandId) : undefined
  if ([commandId, ...(contentCommand ? [contentCommand] : [])].some(id => studio?.getCommandDisabledReasons(id, unitId).length)) return true
  if (viewing) return !canViewWorksheetProtection(sheet, userId.value)
  if (([...Object.values(WORKSHEET_LIFECYCLE_COMMANDS).filter(id => id !== WORKSHEET_LIFECYCLE_COMMANDS.tabColor),
    COPY_WORKSHEET_COMMAND, SHEET_TAB_MENU_IDS.remove, SHEET_TAB_MENU_IDS.rename, SHEET_TAB_MENU_IDS.hide, SHEET_TAB_MENU_IDS.show] as readonly string[]).includes(commandId)
    && !workbookStructureEditable.value) return true
  if (commandId === 'sheet.command.add-worksheet-protection' || commandId === SHEET_TAB_MENU_IDS.protect || commandId === SHEET_TAB_MENU_IDS.changeProtection) {
    return !(sheet.worksheetProtection ? workbookProtectionPermissions.value.manageProtect : workbookProtectionPermissions.value.createProtect)
      || Boolean(sheet.worksheetProtection && sheet.worksheetProtection.ownerUserId !== userId.value)
  }
  if (commandId === 'sheet.command.delete-worksheet-protection' || commandId === SHEET_TAB_MENU_IDS.unprotect) {
    return !sheet.worksheetProtection || !workbookProtectionPermissions.value.manageProtect || sheet.worksheetProtection.ownerUserId !== userId.value
  }
  return !canEditWorksheetProtection(sheet, userId.value)
}
function runSheetTabUiRequest(request: SheetTabWorkbenchRequest): boolean {
  request.assertCurrent()
  if (request.sheetId !== activeSheetId.value || sheetTabCommandDisabled(request.commandId, request.sheetId)
    || request.commandId !== SHEET_TAB_UI_COMMANDS.showMenu && Boolean(editingKey.value || renameSheetId.value)) return false
  if ([SHEET_TAB_UI_COMMANDS.rename, SHEET_TAB_UI_COMMANDS.removeConfirm, SHEET_TAB_UI_COMMANDS.showMenu].some(id => id === request.commandId)) {
    return sheetFooter.value?.requestUi(request) ?? false
  }
  if (request.commandId === SHEET_TAB_UI_COMMANDS.protect || request.commandId === SHEET_TAB_UI_COMMANDS.changeProtection) {
    request.assertCurrent()
    openWorksheetProtection(request.sheetId)
    return worksheetProtectionSheetId.value === request.sheetId
  }
  if (request.commandId === SHEET_TAB_UI_COMMANDS.unprotect) return removeWorksheetProtection(request.sheetId, request.assertCurrent)
  if (request.commandId === SHEET_TAB_UI_COMMANDS.viewProtection) {
    if (props.studio) return dispatchPermissionPanel({ sheetId: request.sheetId, showDetail: false, fromSheetBar: true })
    const ranges = selectedModelRanges()
    request.assertCurrent()
    protectionPanelRanges.value = ranges
    protectionPanelRange.value = ranges.map(formatProtectionRange).join(', ')
    protectionStartNew.value = false
    protectionPanelOpen.value = true
    return true
  }
  return false
}
watch(() => {
  const studio = props.studio, unitId = workbook.value.id
  return [studio, unitId, studio && !studio.isDisposed && unitId ? studio.getWorkbookModel(unitId) : undefined, workbenchActive.value] as const
}, ([studio, unitId, source, active], _previous, onCleanup) => {
  if (!studio || studio.isDisposed || !unitId || !source || !active) return
  const current = () => props.studio === studio && workbook.value.id === unitId && workbenchActive.value && !studio.isDisposed
    && studio.getWorkbookModel(unitId) === source && studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook'
    && Boolean(workbenchRef.value?.isConnected)
  const focused = () => {
    const root = workbenchRef.value, element = root?.ownerDocument.activeElement
    if (!root || !element) return false
    const owner = element.closest('[data-ribbon-editor-owner]')?.getAttribute('data-ribbon-editor-owner')
    return owner ? owner === ribbonEditorOwner : root.contains(element)
  }
  const binding = bindSheetTabUiHost(studio, unitId, { id: ribbonEditorOwner, active: current, focused,
    permissionSelectionKey: () => workbookCommandParamsSignature([activeSheetId.value, selectedModelRanges(), editingKey.value,
      editComposing.value, protectionPanelOpen.value, worksheetProtectionSheetId.value]),
    openPermissionPanel: request => current() && openPermissionPanel(request),
    run: request => { if (!current()) return false; request.assertCurrent(); return runSheetTabUiRequest(request) },
  })
  onCleanup(() => binding.dispose())
  const links = bindSheetHyperlinkUiHost(studio, unitId, { id: ribbonEditorOwner, active: current, focused,
    selectionKey: hyperlinkSelectionKey, run: runHyperlinkUiCommand })
  onCleanup(() => links.dispose())
  const slicers = bindSheetSlicerUiHost(studio, unitId, { id: ribbonEditorOwner, active: current, focused,
    selectionKey: () => workbookCommandParamsSignature([slicerInsertionSource.value, selectedModelRanges(), selectedDrawingRefs.value]),
    canOpen: canOpenSlicerInsertion, open: kind => openSlicerPanel({ control: kind }), openOptions: openSlicerPanel })
  onCleanup(() => slicers.dispose())
  const sparklines = bindSheetSparklineUiHost(studio, unitId, { id: ribbonEditorOwner, active: current, focused,
    selectionKey: () => workbookCommandParamsSignature([activeSheetId.value, selectedKey.value, selectedModelRanges(),
      sparklineContext.value?.key, sparklinePanelOpen.value, editingKey.value, editComposing.value]),
    canOpen: () => current() && canQuickFormatSelection.value && !activeSheet.value?.chartSheet && !sparklinePanelOpen.value,
    open: (command, input) => current() && openSparklinePanel(input, command === SHEET_SPARKLINE_OPEN_SELECTOR ? 'selector' : 'settings') })
  onCleanup(() => sparklines.dispose())
}, { immediate: true })
function executeTabUiCommand(commandId: SheetTabUiCommandId, raw: SheetTabUiInput): boolean {
  try {
    const input = sheetTabUiInput(raw), unitId = workbook.value.id, studio = props.studio, owner = getSheetTabContext(), guard = workbookCommandGuard(raw)
    if (input.unitId !== undefined && input.unitId !== unitId || input.hostId !== undefined && input.hostId !== ribbonEditorOwner) return false
    const request = bindWorkbookCommandGuard({ ...input, unitId, hostId: ribbonEditorOwner }, () => {
      guard?.()
      if (!sameSheetTabContext(owner, getSheetTabContext()) || !workbenchActive.value) throw new Error('页签入口的工作台、用户或内容已更改。')
    })
    if (studio?.isDisposed) return false
    if (studio && unitId && studio.getWorkbookModel(unitId)) return studio.executeCommandSync<SheetTabUiInput, boolean>(commandId, request)
    return runSheetTabUiRequest({ commandId, sheetId: input.subUnitId ?? input.sheetId ?? activeSheetId.value, assertCurrent: workbookCommandGuard(request)! })
  } catch (reason) {
    emit('notify', { type: 'error', message: reason instanceof Error ? reason.message : '工作表界面入口未能打开。' })
    return false
  }
}
const sheetZoomBlocked = computed(() => {
  const studio = props.studio, unitId = workbook.value.id
  return !!editingKey.value || !activeSheet.value || !workbenchActive.value || !!studio && (studio.isDisposed ||
    [SHEET_ZOOM_COMMANDS.set, SHEET_ZOOM_COMMANDS.operation].some(id => studio.getCommandDisabledReasons(id, unitId).length > 0))
})
const sheetActivationBlocked = computed(() => {
  const studio = props.studio, unitId = workbook.value.id
  return !workbenchActive.value || !!sparklineRangeCanvas.value || conditionalRangePickerActive.value || !!studio && (studio.isDisposed ||
    SHEET_ACTIVATION_COMMAND_IDS.some(id => studio.getCommandDisabledReasons(id, unitId).length > 0))
})
const toolbarZoomBlocked = computed(() => sheetZoomBlocked.value ||
  !!props.studio?.getCommandDisabledReasons(SHEET_ZOOM_COMMANDS.fromToolbar, workbook.value.id).length)
function setActiveSheetZoom(percent: number, fromToolbar = false): boolean {
  const studio = props.studio, unitId = workbook.value.id, sheet = activeSheet.value
  if (!Number.isFinite(percent) || !sheet || (fromToolbar ? toolbarZoomBlocked.value : sheetZoomBlocked.value)) return false
  if (pivotRangePreviewActive.value) {
    standaloneZoom.value = sheetZoomPercent(normalizeSheetZoomRatio(percent / 100))
    return true
  }
  if (studio && !studio.isDisposed && unitId && studio.getWorkbookModel(unitId)) {
    try {
      return fromToolbar ? studio.executeCommandSync(SHEET_ZOOM_COMMANDS.fromToolbar, { unitId, subUnitId: sheet.id, value: percent })
        : studio.executeCommandSync(SHEET_ZOOM_COMMANDS.set, { unitId, subUnitId: sheet.id, zoomRatio: percent / 100 })
    } catch (error) {
      emit('notify', { type: 'error', message: error instanceof Error ? error.message : '工作表缩放未应用。' })
      return false
    }
  }
  const ratio = normalizeSheetZoomRatio(percent / 100)
  sheet.zoom = ratio
  sheet.zoomToFit = false
  standaloneZoom.value = sheetZoomPercent(ratio)
  return true
}
function applyChartPageFit({ zoomRatio, accepted }: { zoomRatio: number; accepted(): void }): void {
  const sheet = activeSheet.value, studio = props.studio, unitId = workbook.value.id
  if (!activeChartPage.value || !sheet || !workbenchActive.value || editingKey.value || !Number.isFinite(zoomRatio) || zoomRatio <= 0) return
  if (studio && unitId && studio.getWorkbookModel(unitId)) {
    if (sheetZoomBlocked.value) return
    try {
      if (!studio.executeCommandSync(SHEET_ZOOM_COMMANDS.set, { unitId, subUnitId: sheet.id, zoomRatio, zoomToFit: true })
        || props.studio !== studio || workbook.value.id !== unitId || activeSheet.value?.id !== sheet.id
        || studio.getWorksheetZoomRatio(unitId, sheet.id) !== zoomRatio || !studio.getWorksheetZoomToFit(unitId, sheet.id)) return
    } catch (error) {
      emit('notify', { type: 'error', message: error instanceof Error ? error.message : '图表页缩放未应用。' })
      return
    }
  } else { sheet.zoom = zoomRatio; sheet.zoomToFit = true; standaloneZoom.value = sheetZoomPercent(zoomRatio) }
  accepted()
}
const formulaReferencePick = computed(() => {
  const request = functionReferenceRequest.value, target = functionPanelTarget.value, displayed = activeSheet.value
  if (request && target && displayed && !displayed.chartSheet && functionPanelCurrent() && !request.composing) {
    const slot = sheetFunctionReferenceSlot(request)
    if (!slot) return undefined
    const author = workbook.value.sheets.find(sheet => sheet.id === target.sheetId)
    const guides = sheetFormulaReferenceGuides(scanFormulaReferenceAreas(`=${request.text}`), displayed, author?.name)
      .filter(({ range }) => canViewProtectedRanges(displayed, [{ startRow: range.startRow, endRow: range.endRow,
        startCol: range.startColumn, endCol: range.endColumn }], userId.value))
    const canvas: SheetFormulaReferenceCanvasState = { owner: JSON.stringify(['function', request, displayed.id]), guides,
      replacing: slot.previous ? slot.start + 1 : -1 }
    return { kind: 'function' as const, canvas, functionRequest: request }
  }
  const session = editSession.value, sheet = activeSheet.value, formula = editValue.value, selection = editTextSelection.value
  if (!session || !sheet || !formulaEditOwnerCurrent() || editComposing.value) return undefined
  const refs = scanFormulaReferenceAreas(formula), slot = sheetFormulaReferenceSlot(formula, selection, refs)
  if (!slot) return undefined
  const revision = editRecorder?.revision
  const owner = JSON.stringify([session.sessionId, sheet.id, revision, selection.host, selection.start, selection.end])
  const guides = sheetFormulaReferenceGuides(refs, sheet, editOwnerSheet.value?.name).filter(({ range }) => canViewProtectedRanges(sheet, [{
    startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn,
  }], userId.value))
  const canvas: SheetFormulaReferenceCanvasState = { owner, guides, replacing: slot.previous ? slot.start : -1 }
  return { kind: 'cell' as const, canvas, session, revision, formula, slot, host: selection.host }
})
function pickFormulaReference(owner: string, range: GridRange): void {
  const pick = formulaReferencePick.value, recorder = editRecorder, sheet = activeSheet.value, studio = props.studio
  if (pick?.kind === 'function') {
    const request = pick.functionRequest, target = functionPanelTarget.value
    if (!request || !target || !sheet || !functionPanelCurrent() || pick.canvas.owner !== owner
      || !canViewProtectedRanges(sheet, [{ startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn }], userId.value)) return
    const result = sheetFunctionPickedReference(request, range, sheet.id === target.sheetId ? undefined : sheet.name)
    if (result) functionReferenceResult.value = { ...result, sequence: ++functionReferenceSequence }
    return
  }
  if (!pick || pick.canvas.owner !== owner || !sheet || !recorder || recorder.revision !== pick.revision || recorder.value !== pick.formula
    || studio !== editSessionStudio || studio && (studio.activeWorkbookId !== pick.session.documentId || studio.editor.state.activeKind !== 'workbook')
    || !canViewProtectedRanges(sheet, [{ startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn }], userId.value)) return
  replaceFormulaPick(pick, sheetFormulaPickedAddress(range, pick.slot.previous,
    sheet.id === pick.session.sheetId ? undefined : sheet.name))
  restoreCellInputFocus(pick.session)
}

type CellFormulaPick = Extract<NonNullable<typeof formulaReferencePick.value>, { kind: 'cell' }>
type FormulaPick = NonNullable<typeof formulaReferencePick.value>
function replaceFormulaPick(pick: CellFormulaPick, text: string): void {
  const { session, slot, formula, host } = pick, recorder = editRecorder
  const event = { sessionId: session.sessionId!, hostId: `reference-${host}-${session.sessionId}`, host, value: formula, start: slot.start, end: slot.end }
  if (!recorder?.handle({ ...event, phase: 'bind' })) return
  handleCellNativeInput({ ...event, phase: 'replace', text, inputType: 'insertReplacementText' })
}
const embeddedTab = computed(() => {
  const { id } = workbook.value
  const sheet = id && activeSheet.value && props.studio?.getWorkbookModel(id)?.sheets.find(item => item.id === activeSheet.value?.id)
  return sheet ? readOfficeEmbeddedSheetTab(sheet.metadata) : undefined
})
const openEmbeddingShapeId = ref<string>()
function openDrawingEmbedding(shapeId: string): void {
  if (!workbenchActive.value || !props.studio || !readOfficeEmbeddedSheetDrawing(activeSheet.value?.shapes?.find(shape => shape.id === shapeId)?.metadata)) return
  openEmbeddingShapeId.value = shapeId
}
function oleEditorCommand(shapeId: string) {
  const studio = props.studio, unitId = workbook.value.id
  if (!workbenchActive.value || !studio || !unitId) return undefined
  const capabilities = officeOleFor(studio).capabilities({ unitId, carrierId: shapeId })
  return capabilities.editDocument ? OFFICE_OLE_COMMANDS.editDocument : capabilities.editWorkbook ? OFFICE_OLE_COMMANDS.editWorkbook : undefined
}
function openOleAttachment(shapeId: string): void {
  const studio = props.studio, unitId = workbook.value.id
  const command = oleEditorCommand(shapeId)
  if (!studio || !unitId || !command) return
  void studio.executeCommand(command, { unitId, carrierId: shapeId }).catch(error => {
    if (!(error instanceof DOMException && error.name === 'AbortError'))
      emit('notify', { type: 'error', message: error instanceof Error ? error.message : '嵌入附件打开失败。' })
  })
}
function oleEditorLabel(shapeId: string): string | undefined {
  const command = oleEditorCommand(shapeId)
  return command === OFFICE_OLE_COMMANDS.editDocument ? '编辑嵌入文档'
    : command === OFFICE_OLE_COMMANDS.editWorkbook ? '编辑嵌入工作簿' : undefined
}
function closeDrawingEmbedding(): void {
  openEmbeddingShapeId.value = undefined
  if (workbenchActive.value) void nextTick(() => spreadsheetCanvas.value?.focus())
}
watch(activeSheetId, () => { openEmbeddingShapeId.value = undefined })
onDeactivated(() => { cancelReplacement(); openEmbeddingShapeId.value = undefined })
const { context: outlineContext, actionRequest: outlineActionRequest, settingsRequest: outlineSettingsRequest,
  actionOpen: outlineActionOpen, settingsOpen: outlineSettingsOpen, uiOpen: outlineUiOpen, openSettings: openOutlineSettings, run: runOutlineAlias } = useSheetOutlineWorkbench({
  state: () => ({ studio: props.studio, unitId: workbook.value.id ?? 'standalone-workbook', sheetId: activeSheetId.value, sheet: activeSheet.value,
    ranges: selectedRanges.value.map(range => ({ startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn,
      ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) })), userId: userId.value, active: workbenchActive.value }),
  apply: input => runOutlineCommand(input.action, input),
  refresh: () => { const model = workbook.value.id && props.studio?.getWorkbookModel(workbook.value.id); if (model) { workbook.value = readStudioWorkbookView(model); commitHistory() } },
  focus: () => { if (!editingKey.value) spreadsheetCanvas.value?.focus() },
})
// A preview switches the local Canvas only. The chart editor still belongs to the original sheet.
const chartRangeOwner = shallowRef<{ sheetId: string; unitId: string; userId: string; model(): WorkbookModel | undefined }>()
const { chartModalOpen, chartEditorOpen, pivotChartPanelOpen, chartInsertBusy, chartEditorBusy, chartError, chartEditorError,
  chartInsertContext, chartEditorContext, chartEditorRoute, chartEditorRouteKey, pivotChartContext, chartEditorChart, chartSourceRevision, chartEditorSheet, chartEditorSheets, chartInsertSheets,
  openInsertChart, openChartEditor, openPivotChart } = useSheetChartPanels({
  studio: () => props.studio, standalone: () => standalonePivotHost.value,
  unitId: () => workbook.value.id ?? detachedFormulaDocumentId, sheetId: () => chartRangeOwner.value?.sheetId ?? activeSheet.value?.id,
  sheets: () => availableSheets.value, active: () => workbenchActive.value,
  canRestoreFocus: () => !editingKey.value && !editComposing.value && !rangeThemePending.value && !cellShiftPending.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value
    && (!props.studio || props.studio.activeWorkbookId === workbook.value.id && props.studio.editor.state.activeKind === 'workbook'),
  refresh: (studio, unitId) => {
    const model = studio.getWorkbookModel(unitId)
    if (model && props.studio === studio && workbook.value.id === unitId) applyExternalWorkbook(readStudioWorkbookView(model))
  },
  focus: () => spreadsheetCanvas.value?.focus(), notify: message => emit('notify', { type: 'error', message }),
})
const pivotChartUi = useSheetPivotChartUi({ studio: () => props.studio, unitId: () => workbook.value.id,
  sheetId: () => activeSheetId.value, active: () => workbenchActive.value, root: () => workbenchRef.value, hostId: ribbonEditorOwner,
  blocked: commandId => sheetPivotChartUiBlocked(commandId === SHEET_PIVOT_CHART_UI_COMMANDS.openPanel),
  refresh: (studio, unitId) => {
    const model = studio.getWorkbookModel(unitId)
    if (model && props.studio === studio && workbook.value.id === unitId) applyExternalWorkbook(readStudioWorkbookView(model))
  },
  activateSheet, viewport: sheetId => activeSheetId.value === sheetId ? spreadsheetCanvas.value?.getViewport() : undefined,
  openSettings: request => {
    request.assertCurrent()
    const opened = openPivotChartPanel({ unitId: request.unitId, subUnitId: request.sheetId, pivotChartId: request.pivotChartId, fieldId: request.fieldId, sidebar: true })
    if (opened) { sheetSidebarWidth.value = 360; selectChart(request.pivotChartId ?? null) }
    return opened
  },
  newSheetName: () => translate.value('sheet.pivot-table.sheet', '工作表'), focus: () => spreadsheetCanvas.value?.focus(),
  rangePreview: beginPivotTableRangePreview,
})
const { dialog: pivotTableInsertRequest, open: pivotTableInsertOpen, publishing: pivotTableInsertBusy, error: pivotTableInsertError,
  rangeDialog: pivotRangeDialog, picking: pivotTableRangePicking, picked: pivotTablePickedRange, rangeCanvas: pivotTableRangeCanvas,
  beginPick: beginPivotTableRangePick, stopPick: stopPivotTableRangePick, updateDraft: updatePivotTableInsertDraft,
  confirm: confirmPivotTableInsert, cancel: cancelPivotTableInsert, closed: afterPivotTableInsertClose } = pivotChartUi
interface CanvasPivotFilterSession { key: number; owner: PivotTablePanelOwner; pivotTableId: string; tableFieldId: string; selection: string }
const pivotFilterSession = shallowRef<CanvasPivotFilterSession>(), pivotFilterBusy = ref(false), pivotCollapseBusy = ref(false)
let pivotFilterSequence = 0
const pivotCanvasModel = computed(() => readWorkbookModel())
const pivotTableUi = useSheetPivotTableUi({ studio: () => props.studio, unitId: () => workbook.value.id,
  sheetId: () => activeSheetId.value, active: () => workbenchActive.value, root: () => workbenchRef.value, hostId: ribbonEditorOwner,
  selectionIdle: () => !selecting.value && !editingKey.value && !editComposing.value,
  rangeSelecting: () => pivotRangePreviewActive.value, blocked: () => sheetPivotChartUiBlocked(),
  shown: () => { sheetSidebarWidth.value = 346 }, focus: () => spreadsheetCanvas.value?.focus(),
  notify: message => emit('notify', { type: 'error', message }),
  openFilter: showCanvasPivotFilter,
})
const { context: pivotTableSidebarContext, open: pivotTableSidebarOpen } = pivotTableUi
const pivotTableSourceUi = useSheetPivotTableSourcePick({ context: () => pivotTableSidebarContext.value,
  active: () => workbenchActive.value,
  preview: (request, lifecycle) => beginPivotTableRangePreview(request, lifecycle),
})
const { request: pivotTableSourceRequest, error: pivotTableSourceError, canvas: pivotTableSourceCanvas } = pivotTableSourceUi
function openPivotTableSettings(pivotTableId: string): void {
  const context = pivotTableSidebarContext.value
  if (!context || !context.current() || context.pivotTableId !== pivotTableId || pivotTableUi.busy.value) return
  pivotTableUi.close(false, true)
  pivotPanelReportId.value = pivotTableId
  openPivotPanel(pivotTableId)
}
function canvasPivotCanUse(pivotTableId: string, row: number, col: number): boolean {
  const model = pivotCanvasModel.value, report = model?.pivotTables?.find(item => item.id === pivotTableId)
  if (!model || !report || contextReadOnly.value || report.anchor.subUnitId !== activeSheetId.value || !workbenchActive.value) return false
  try {
    assertPivotReportEditPermission(model, report, userId.value)
    const sheet = model.sheets.find(item => item.id === activeSheetId.value)!, range = { startRow: row, endRow: row, startCol: col, endCol: col }
    return canViewProtectedRanges(sheet, [range], userId.value) && canEditProtectedRanges(sheet, [range], userId.value)
  } catch { return false }
}
function canvasPivotDisabled(_pivotTableId: string, kind: 'filter' | 'collapse'): boolean {
  const studio = props.studio, commandId = kind === 'filter' ? SHEET_PIVOT_TABLE_UI_COMMANDS.openFilter : PIVOT_TABLE_COMMANDS.setCellCollapse
  return Boolean(studio?.getCommandDisabledReasons(commandId, workbook.value.id).length)
}
function setCanvasPivotFilter(owner: PivotTablePanelOwner, pivotTableId: string, tableFieldId: string): boolean {
  if (pivotFilterBusy.value || pivotCollapseBusy.value || sheetPivotChartUiBlocked() || !owner.current()) { owner.revoke(); return false }
  const previous = pivotFilterSession.value
  previous?.owner.revoke()
  pivotFilterSession.value = { key: ++pivotFilterSequence, owner, pivotTableId, tableFieldId,
    selection: JSON.stringify([selectedKey.value, selectedRanges.value, activeSelectionIndex.value]) }; pivotFilterBusy.value = false
  return true
}
function showCanvasPivotFilter(request: SheetPivotTableFilterUiRequest): boolean {
  request.assertCurrent()
  const owner = capturePivotTablePanelOwner(pivotPanelHost)
  if (owner.unitId !== request.unitId || owner.sheetId !== request.sheetId || owner.userId !== request.userId
    || owner.revision !== request.revision || owner.historyGeneration !== request.historyGeneration) { owner.revoke(); return false }
  try { request.assertCurrent(); return setCanvasPivotFilter(owner, request.pivotTableId, request.tableFieldId) }
  catch (reason) { owner.revoke(); throw reason }
}
function closeCanvasPivotFilter(key: number, restoreFocus = false, published = false): void {
  const session = pivotFilterSession.value
  if (!session || session.key !== key) return
  const current = restoreFocus && session.owner.current(published)
  session.owner.cancelPending(); pivotFilterSession.value = undefined; pivotFilterBusy.value = false
  if (!current) { session.owner.revoke(); return }
  void nextTick(() => {
    if (!pivotFilterSession.value && workbenchActive.value && session.owner.current(published)
      && session.selection === JSON.stringify([selectedKey.value, selectedRanges.value, activeSelectionIndex.value])
      && !sheetPivotChartUiBlocked() && !contextReadOnly.value && !pivotRangePreviewActive.value) spreadsheetCanvas.value?.focus()
    session.owner.revoke()
  })
}
async function executeCanvasPivotCommand(commandId: string, raw: SheetPivotTableCanvasCommandInput): Promise<boolean> {
  let owner: PivotTablePanelOwner | undefined, ownsCollapse = false
  try {
    const input = sheetPivotTableUiInput(raw), studio = props.studio
    if (!workbenchActive.value || contextReadOnly.value || sheetPivotChartUiBlocked() || pivotFilterBusy.value || pivotCollapseBusy.value
      || input.unitId !== (workbook.value.id ?? detachedFormulaDocumentId) || input.subUnitId !== activeSheetId.value || raw.hostSheetId !== activeSheetId.value
      || input.row === undefined || input.col === undefined || !input.pivotTableId || !input.tableFieldId) return false
    if (commandId === SHEET_PIVOT_TABLE_UI_COMMANDS.openFilter && studio) return await pivotTableUi.execute(raw, commandId)
    if (commandId !== SHEET_PIVOT_TABLE_UI_COMMANDS.openFilter && commandId !== PIVOT_TABLE_COMMANDS.setCellCollapse) return false
    owner = capturePivotTablePanelOwner(pivotPanelHost)
    if (input.expectedRevision !== owner.revision || input.expectedHistoryGeneration !== owner.historyGeneration
      || input.expectedUserId !== owner.userId || !canvasPivotCanUse(input.pivotTableId, input.row, input.col)) return false
    if (commandId === SHEET_PIVOT_TABLE_UI_COMMANDS.openFilter) {
      const model = owner.getWorkbook(), report = model.pivotTables?.find(item => item.id === input.pivotTableId)
      const target = report && pivotTableFilterAtCell(report, input.row, input.col, input.tableFieldId)
      if (!target || !pivotTableFilterCellAvailable(target,
        model.sheets.find(sheet => sheet.id === owner!.sheetId)?.cells[`${target.row}:${target.col}`]?.metadata, report!.id)) return false
      const accepted = setCanvasPivotFilter(owner, report!.id, target.field.id)
      if (accepted) owner = undefined
      return accepted
    }
    if (typeof raw.collapse !== 'boolean') throw new TypeError('透视成员展开折叠状态无效。')
    pivotCollapseBusy.value = true; ownsCollapse = true
    return await owner.execute({ id: PIVOT_TABLE_COMMANDS.setCellCollapse, input: { ...raw, ...owner.context(),
      unitId: owner.unitId, hostSheetId: owner.sheetId, pivotTableId: input.pivotTableId, row: input.row, col: input.col, collapse: raw.collapse } })
  } catch (reason) { emit('notify', { type: 'error', message: reason instanceof Error ? reason.message : '透视表画布操作未能完成。' }); return false }
  finally { if (owner) owner.revoke(); if (ownsCollapse) pivotCollapseBusy.value = false }
}
watch(() => [workbenchActive.value, props.studio, workbook.value, activeSheetId.value, userId.value, findWorkbookRevision.value,
  contextReadOnly.value, pivotRangePreviewActive.value,
  JSON.stringify([selectedKey.value, selectedRanges.value, activeSelectionIndex.value])] as const, () => {
  const session = pivotFilterSession.value
  if (session && (!workbenchActive.value || contextReadOnly.value || pivotRangePreviewActive.value || !session.owner.current(true)
    || session.selection !== JSON.stringify([selectedKey.value, selectedRanges.value, activeSelectionIndex.value]))) {
    closeCanvasPivotFilter(session.key)
  }
}, { flush: 'sync' })
onUnmounted(() => { const session = pivotFilterSession.value; if (session) closeCanvasPivotFilter(session.key) })
function beginPivotTableRangePreview(request: Pick<SheetPivotChartUiRequest, 'unitId' | 'sheetId' | 'userId' | 'assertCurrent'>,
  lifecycle?: { stop(): void; cancel(): void; busy(): boolean; restore?(): void }): SheetPivotTableRangePreview | undefined {
  const studio = props.studio, unitId = workbook.value.id, root = workbenchRef.value
  if (!studio || unitId !== request.unitId || !root?.isConnected || !workbenchActive.value || pivotRangePreviewOwner) return
  request.assertCurrent()
  const owner = {}, generation = ++pivotRangePreviewGeneration, initial = captureViewSession(),
    viewport = spreadsheetCanvas.value?.getViewport()
  let displayed = activeSheetId.value, alive = true
  const currentHost = () => props.studio === studio && !studio.isDisposed && workbook.value.id === unitId
    && workbenchActive.value && workbenchRef.value === root && root.isConnected && studio.activeWorkbookId === unitId
    && studio.editor.state.activeKind === 'workbook'
  const applyView = (sheetId: string, view: SheetViewState) => {
    applyingApiSelection = true
    try {
      activeSheetId.value = sheetId
      selectedKey.value = view.key; selectedRanges.value = view.ranges.map(range => ({ ...range }))
      selectionAnchor.value = view.anchor; activeSelectionIndex.value = view.activeRangeIndex ?? -1
      standaloneZoom.value = view.zoom
    } finally { applyingApiSelection = false }
  }
  const document = root.ownerDocument
  const stopPreview = () => {
    if (pivotRangePreviewOwner === owner && lifecycle) { lifecycle.stop(); return }
    const session = pivotChartUi.dialog.value
    if (pivotRangePreviewOwner === owner && session) pivotChartUi.stopPick(session.id)
  }
  const visibility = () => { if (document.hidden) stopPreview() }
  const key = (event: KeyboardEvent) => {
    if (event.defaultPrevented) return
    if (lifecycle) {
      if (event.key === 'Escape' && !event.isComposing && event.keyCode !== 229 && pivotRangePreviewOwner === owner && !lifecycle.busy()) {
        event.preventDefault(); lifecycle.cancel()
      }
      return
    }
    const session = pivotChartUi.dialog.value
    if (event.key !== 'Escape' || event.isComposing || event.keyCode === 229 || pivotRangePreviewOwner !== owner
      || !session || pivotChartUi.publishing.value) return
    if (pivotRangeDialog.value) {
      if (!pivotRangeDialog.value.composing) { event.preventDefault(); pivotChartUi.finishRangeDialog(pivotRangeDialog.value.id) }
      return
    }
    event.preventDefault()
    pivotChartUi.cancel(session.id, session.draft)
  }
  document.defaultView?.addEventListener('blur', stopPreview)
  document.addEventListener('visibilitychange', visibility); document.addEventListener('keydown', key)
  standaloneZoom.value = initial.zoom
  pivotRangePreviewOwner = owner; pivotRangePreviewActive.value = true
  return {
    sheetId: () => activeSheetId.value,
    display(sheetId) {
      if (!alive || pivotRangePreviewOwner !== owner || !currentHost() || activeSheetId.value !== displayed) return false
      try { request.assertCurrent() } catch { return false }
      const sheet = availableSheets.value.find(item => item.id === sheetId && item.visible !== false && !item.chartSheet)
      if (!sheet) return false
      if (sheetId === displayed) return true
      const selection = studio.getSelectionState(unitId!, sheetId), saved = viewSessions.get(sheetId),
        native = selection ? sheetSelectionViewState(selection) : undefined
      const view = restoreNativeSheetViewState(sheet, native ? { ...saved, ...native, anchor: saved?.anchor ?? native.key } : saved)
      displayed = sheetId
      applyView(sheetId, { ...view, zoom: sheetZoomPercent(studio.getWorksheetZoomRatio(unitId!, sheetId)) })
      return currentHost() && activeSheetId.value === sheetId
    },
    close() {
      if (!alive) return
      alive = false
      document.defaultView?.removeEventListener('blur', stopPreview)
      document.removeEventListener('visibilitychange', visibility); document.removeEventListener('keydown', key)
      if (pivotRangePreviewOwner !== owner) return
      let restore = false
      try {
        if (currentHost()) {
          try { request.assertCurrent(); restore = userId.value === request.userId } catch { /* Use the current authoritative view below. */ }
          if (restore) applyView(request.sheetId, initial)
          else { const model = studio.getWorkbookModel(unitId!); if (model) applyExternalWorkbook(readStudioWorkbookView(model)) }
        }
      } finally { pivotRangePreviewOwner = undefined; pivotRangePreviewActive.value = false }
      if (restore && viewport) void nextTick(() => {
        if (generation !== pivotRangePreviewGeneration || pivotRangePreviewOwner || !currentHost() || activeSheetId.value !== request.sheetId) return
        try { if (lifecycle?.restore) lifecycle.restore(); else request.assertCurrent() } catch { return }
        spreadsheetCanvas.value?.restoreScrollPosition(viewport.scrollLeft, viewport.scrollTop)
      })
    },
  }
}
function linkPickerModel() {
  const target = hyperlinkCell.value, studio = props.studio
  if (!target || !studio || studio !== target.studio || studio.isDisposed || !hyperlinkDialogOpen.value
    || !workbenchActive.value || !canReadSheetContentOwner() || contextReadOnly.value || editingKey.value
    || target.unitId !== workbook.value.id || target.unitId !== studio.activeWorkbookId || studio.editor.state.activeKind !== 'workbook'
    || target.expectedUserId !== userId.value || target.expectedUserId !== studio.currentUserId
    || target.expectedRevision !== studio.getWorkbookRevision(target.unitId)
    || target.expectedHistoryGeneration !== studio.editor.history.captureSavepoint(target.unitId).generation
    || studio.getCommandDisabledReasons(SET_SHEET_HYPERLINK_COMMAND, target.unitId).length
    || studio.getCommandDisabledReasons(SHEET_HYPERLINK_OPERATIONS.insert, target.unitId).length) return
  const model = studio.getWorkbookModel(target.unitId), point = parseCellKey(target.key)
  if (!model || model.activeSheetId !== target.sheetId || !point) return
  const sheet = model.sheets.find(item => item.id === target.sheetId)
  if (!sheet || sheet.visible === false) return
  const range = sheet.mergedRanges.find(item => item.startRow === point.row && item.startCol === point.col)
    ?? { startRow: point.row, endRow: point.row, startCol: point.col, endCol: point.col }
  try {
    studio.assertContentEditAllowed(target.unitId)
    studio.assertCanViewRange(target.unitId, target.sheetId, range)
    studio.assertCanEditRange(target.unitId, target.sheetId, range)
  } catch { return }
  return model
}
function singleRangeReadable(model: WorkbookModel | undefined, id: string, range?: GridRange): boolean {
  const studio = props.studio, sheet = model?.sheets.find(sheet => sheet.id === id && isVisibleSheetGrid(sheet))
  if (!model?.id || !studio || !sheet || !canViewWorksheetProtection(sheet, userId.value)) return false
  try {
    studio.assertCanViewWorksheet(model.id, id)
    if (range) studio.assertCanViewRange(model.id, id, expandSheetMergedCommandRange(sheet, range))
    return true
  } catch { return false }
}
const linkPicker = useSheetHyperlinkRange({
  workbook: linkPickerModel,
  displayed: () => activeSheetId.value,
  readable: (id, range) => singleRangeReadable(linkPickerModel(), id, range),
  preview(lifecycle) {
    const target = hyperlinkCell.value
    if (!target || !hyperlinkDialogCurrent(target) || !hyperlinkAccess(target.key)?.insert) return
    return beginPivotTableRangePreview({ unitId: target.unitId, sheetId: target.sheetId, userId: target.expectedUserId,
      assertCurrent() { if (hyperlinkCell.value !== target || !linkPickerModel()) throw new Error('超链接目标已更改。') } }, lifecycle)
  },
})
const { open: linkPicking, draft: linkPickDraft, error: linkPickError, canvas: linkPickCanvas } = linkPicker
const chartPicker = useSheetSingleRangePreview({
  workbook: () => chartRangeOwner.value?.model(),
  displayed: () => activeSheetId.value,
  readable: (id, range) => singleRangeReadable(chartRangeOwner.value?.model(), id, range),
  preview(lifecycle) {
    const owner = chartRangeOwner.value
    if (!owner?.model()) return
    return beginPivotTableRangePreview({ unitId: owner.unitId, sheetId: owner.sheetId, userId: owner.userId,
      assertCurrent() { if (!owner.model()) throw new Error('图表来源已更改。') } }, lifecycle)
  },
}, 'chart-source')
const { open: chartPicking, draft: chartPickDraft, error: chartPickError, canvas: chartPickCanvas } = chartPicker
function pickChartSource(sourceId: string, text: string, accept: (sheetId: string, range: CellRange) => void): void {
  const session = chartEditorContext.value, chart = chartEditorChart.value
  if (!session || !chart || sheetChartSourceLocked(chart) || pivotRangePreviewActive.value || chartRangeOwner.value
    || session.sheetId !== activeSheetId.value || session.studio.isDisposed || !session.navigationCurrent()) return
  const { unitId, sheetId, studio } = session, user = studio.currentUserId
  const revision = studio.getWorkbookRevision(unitId), history = studio.editor.history.captureSavepoint(unitId).generation
  const routeKey = chartEditorRouteKey.value
  function currentModel() {
    if (studio !== props.studio || studio.isDisposed || !workbenchActive.value || !canReadSheetContentOwner() || contextReadOnly.value
      || !session?.navigationCurrent() || chartEditorBusy.value || chartEditorRouteKey.value !== routeKey
      || studio.activeWorkbookId !== unitId || studio.editor.state.activeKind !== 'workbook' || studio.currentUserId !== user || userId.value !== user
      || studio.getWorkbookRevision(unitId) !== revision || studio.editor.history.captureSavepoint(unitId).generation !== history
      || studio.getCommandDisabledReasons('sheet.command.update-chart', unitId).length) return
    const model = studio.getWorkbookModel(unitId)
    const live = model?.charts?.find(item => item.sheetId === sheetId && item.id === session.chartId)
    if (!model || model.activeSheetId !== sheetId || !live || sheetChartSourceLocked(live) || live.revision !== chart?.revision) return
    try { studio.assertContentEditAllowed(unitId); studio.assertCanViewWorksheet(unitId, sheetId) } catch { return }
    return model
  }
  const model = currentModel()
  if (!model) return
  const source = model.sheets.find(sheet => sheet.id === sourceId), range = parseChartSourceRange(text)
  const initial = source && range && singleRangeReadable(model, sourceId) ? sheetFormulaPickedAddress({ startRow: range.startRow,
    startColumn: range.startCol, endRow: range.endRow, endColumn: range.endCol }, undefined, source.name) : ''
  chartRangeOwner.value = { unitId, sheetId, userId: user, model: currentModel }
  try {
    if (chartPicker.begin(initial, (_label, id, picked) => {
      if (activeSheetId.value !== sheetId || !currentModel()) return
      accept(id, { startRow: picked.startRow, startCol: picked.startColumn, endRow: picked.endRow, endCol: picked.endColumn })
    }) && initial && sourceId !== sheetId) chartPicker.display(sourceId)
  } finally { if (!chartPicking.value) chartRangeOwner.value = undefined }
}
watch(chartPicking, open => { if (!open) chartRangeOwner.value = undefined }, { flush: 'sync' })
watch([chartPicking, chartSourceRevision, () => chartRangeOwner.value?.model()], () => {
  if (chartPicking.value && !chartRangeOwner.value?.model()) chartPicker.finish()
}, { flush: 'sync' })
const activeDate1904 = computed(() => resolveSheetDate1904(activeSheet.value, workbook.value))
const activeRenderSheet = computed(() => activeSheet.value
  ? { ...activeSheet.value, date1904: activeDate1904.value,
    cellNotes: canReadSheetContentOwner() ? activeSheet.value.cellNotes : undefined,
    cellThreads: canReadSheetContentOwner() ? activeSheet.value.cellThreads : undefined,
    ...(props.studio && workbook.value.id && props.studio.getWorkbookModel(workbook.value.id)
      ? { zoomToFit: props.studio.getWorksheetZoomToFit(workbook.value.id, activeSheet.value.id) } : {}) } : undefined)
const sparklineSourceEpoch = ref(0)
const readSparklineSourceHost = createSparklineSamplesHostReader()
watch(() => props.studio, (studio, _previous, onCleanup) => {
  if (!studio) return
  const changed = () => { sparklineSourceEpoch.value++ }
  const listeners = [studio.events.addEvent('ContentChanged', event => { if (event.kind === 'workbook') changed() }),
    studio.events.addEvent('ContentReadPermissionChanged', changed), studio.events.addEvent('WorkbookCreated', changed),
    studio.events.addEvent('WorkbookDisposed', changed), studio.events.addEvent('LifeCycleChanged', changed),
    studio.events.addEvent('WorkbookOutputPermissionsChanged', changed),
    studio.getFormulaCustomFunctions().onInvalidated(changed)]
  onCleanup(() => { for (const listener of listeners) listener.dispose() })
}, { immediate: true, flush: 'sync' })
const externalFormulaDialog = shallowRef<FormulaPick>()
const externalFormulaReturn = shallowRef<FormulaPick>()
let externalFormulaPicks: SheetExternalFormulaRange[] = []
const functionExternalFormulaPicks = shallowRef<SheetExternalFormulaRange[]>([])
let functionReferenceExternalPicks: { id: number; picks: SheetExternalFormulaRange[] } | undefined
const canPickExternalFormula = computed(() => Boolean(props.studio && !props.studio.isDisposed && workbook.value.id
  && workbenchActive.value && workbookStructureEditable.value && formulaReferencePick.value))
const functionReferenceSuspended = computed(() => (externalFormulaDialog.value ?? externalFormulaReturn.value)?.kind === 'function')
const externalFormulaSources = computed(() => {
  const studio = props.studio, unitId = workbook.value.id
  if (!studio || !unitId || !externalFormulaDialog.value || !canPickExternalFormula.value) return []
  // Source workbook properties can change while its workbook is inactive.
  void sparklineSourceEpoch.value
  return sheetExternalFormulaSources(studio, unitId)
})
function openExternalFormulaPicker(kind: FormulaPick['kind']): void {
  const pick = formulaReferencePick.value
  if (pick?.kind !== kind || !canPickExternalFormula.value || externalFormulaReturn.value) return
  const studio = props.studio, unitId = workbook.value.id
  if (!studio || !unitId) return
  try { studio.assertContentReadAllowed(unitId); studio.assertContentEditAllowed(unitId) }
  catch (reason) { emit('notify', { type: 'error', message: reason instanceof Error ? reason.message : '当前工作簿不可编辑。' }); return }
  externalFormulaDialog.value = pick
}
function closeExternalFormulaPicker(): void {
  if (!externalFormulaDialog.value) return
  externalFormulaReturn.value = externalFormulaDialog.value
  externalFormulaDialog.value = undefined
}
function finishExternalFormulaPicker(): void {
  const request = externalFormulaReturn.value
  externalFormulaReturn.value = undefined
  if (request?.kind === 'cell') restoreCellInputFocus(request.session)
}
function retainExternalFormulaPick(picks: readonly SheetExternalFormulaRange[], receipt: SheetExternalFormulaRange) {
  const previous = picks.filter(entry => entry.filename !== receipt.filename || entry.sheetName !== receipt.sheetName
    || entry.range.startRow !== receipt.range.startRow || entry.range.endRow !== receipt.range.endRow
    || entry.range.startCol !== receipt.range.startCol || entry.range.endCol !== receipt.range.endCol)
  if (previous.length >= WORKBOOK_EXTERNAL_LINK_LIMIT
    || previous.reduce((cells, entry) => cells + entry.cells.length, receipt.cells.length) > WORKBOOK_EXTERNAL_CACHE_CELLS
    || previous.reduce((text, entry) => text + entry.textUnits, receipt.textUnits) > 64 * 1024 * 1024) {
    emit('notify', { type: 'error', message: '公式中的外部选区超过缓存容量。' })
    return
  }
  return [...previous, receipt]
}
function acceptExternalFormulaPick(receipt: SheetExternalFormulaRange, range: GridRange): void {
  const opened = externalFormulaDialog.value, pick = formulaReferencePick.value
  if (!opened || !pick || pick.canvas.owner !== opened.canvas.owner) return
  const qualifier = `[${receipt.filename}]${receipt.sheetName}`
  if (pick.kind === 'function') {
    const { functionRequest } = pick
    const result = sheetFunctionPickedReference(functionRequest, range, qualifier, true)
    const retained = result && retainExternalFormulaPick(functionReferenceExternalPicks?.id === functionRequest.id
      ? functionReferenceExternalPicks.picks : functionExternalFormulaPicks.value, receipt)
    if (!result || !retained || !functionPanelCurrent()) return
    functionReferenceExternalPicks = { id: functionRequest.id, picks: retained }
    closeExternalFormulaPicker()
    functionReferenceResult.value = { ...result, sequence: ++functionReferenceSequence }
    return
  }
  if (editRecorder?.revision !== pick.revision) return
  const retained = retainExternalFormulaPick(externalFormulaPicks, receipt)
  if (!retained) return
  externalFormulaPicks = retained
  closeExternalFormulaPicker()
  replaceFormulaPick(pick, sheetFormulaPickedAddress(range, pick.slot.previous, qualifier, true))
}
watch([formulaReferencePick, canPickExternalFormula], ([pick, canPick]) => {
  const opened = externalFormulaDialog.value
  if (opened && (!canPick || pick?.canvas.owner !== opened.canvas.owner)) closeExternalFormulaPicker()
}, { flush: 'sync' })
const sparklineSourceHost = computed(() => {
  const studio = props.studio, view = toRaw(workbook.value), sheetId = activeSheetId.value, user = userId.value,
    epoch = sparklineSourceEpoch.value, revision = standaloneInputGeneration, viewRevision = findWorkbookRevision.value
  if (!workbenchActive.value || studio?.isDisposed || studio && (!view.id || !studio.getWorkbookModel(view.id))) return undefined
  return readSparklineSourceHost({ studio, view, userId: user, modelRevision: revision, readStandaloneModel, current: () => props.studio === studio
    && toRaw(workbook.value) === view && activeSheetId.value === sheetId && userId.value === user && workbenchActive.value
    && sparklineSourceEpoch.value === epoch && findWorkbookRevision.value === viewRevision
    && (studio !== undefined || standaloneInputGeneration === revision) })
})
const sheetViewportHeaders = computed(() => activeChartPage.value && sheetViewportHeaderSize.value
  ? sheetViewportHeaderSize.value : sheetOutlineHeaderExtents(activeRenderSheet.value?.outline))
const slicerCanvasData = useSlicerCanvasData({ studio: () => props.studio, standalone: () => standalonePivotHost.value,
  unitId: () => workbook.value.id ?? detachedFormulaDocumentId,
  sheetId: () => activeSheetId.value, sheet: () => activeRenderSheet.value, view: () => workbook.value,
  active: () => workbenchActive.value && (!props.studio || props.studio.activeWorkbookId === workbook.value.id && props.studio.editor.state.activeKind === 'workbook') })
const slicerControls = computed(() => slicerCanvasData.controls.value.map(control => ({ ...control, styleOwner: toRaw(workbook.value) })))
const translate = computed(() => createOfficeTranslator(officeLocale.value))
function t(key: string, fallback: string) { return translate.value(`sheet.${key}`, fallback) }
const activeCell = computed<ExcelCell>(() => {
  const sheet = activeSheet.value
  const position = sheet ? parseCellKey(sheetCellContentKey(sheet, selectedKey.value)) : undefined
  return sheet && position ? sheetViewCellAt(sheet, position.row, position.col) : { value: '' }
})
const numberFormatSource = computed(() => {
  const range = selectedRanges.value[0]
  const key = range ? `${columnName(range.startColumn)}${range.startRow + 1}` : selectedKey.value
  const position = parseCellKey(key), sheet = activeSheet.value
  const cell = sheet && position ? sheetViewCellAt(sheet, position.row, position.col) : undefined
  return { key, pattern: sheetCellNumberPattern(cell), sample: sheetCellNumberValue(cell) }
})
const numberFormatSelectionKey = computed(() => JSON.stringify([workbook.value.id, activeSheet.value?.id,
  selectedRanges.value.map(range => [range.startRow, range.endRow, range.startColumn, range.endColumn, range.rangeType ?? 0])]))
const existingSheetSidebarOpen = computed(() => Boolean(activeSheet.value && (customNumberFormatOpen.value
  || validationPanelOpen.value && props.studio && workbook.value.id || conditionalFormattingOpen.value
  || pivotChartContext.value?.sidebar && pivotChartPanelOpen.value || pivotTableSidebarOpen.value)))
const sheetSidebarOpen = computed(() => existingSheetSidebarOpen.value || !!activeSheet.value && (functionCatalogOpen.value || definedNamesOpen.value))
const currentSheetSidebarWidth = computed(() => {
  if (!sheetSidebarOpen.value) return 0
  if (conditionalFormattingOpen.value) return conditionalFormattingSidebarWidth.value
  if (validationPanelOpen.value) return validationSidebarWidth.value
  if (definedNamesOpen.value) return definedNamesWidth.value
  if (functionCatalogOpen.value) return functionCatalogSidebarWidth.value
  return sheetSidebarWidth.value
})
watch(existingSheetSidebarOpen, open => { if (open) functionCatalogOpen.value = false }, { flush: 'sync' })
watch([() => props.studio, () => workbook.value.id, workbenchActive, userId], () => { functionCatalogOpen.value = false }, { flush: 'sync' })
watch(() => customNumberFormatOpen.value || validationPanelOpen.value || conditionalFormattingOpen.value || pivotChartPanelOpen.value && !!pivotChartContext.value?.sidebar,
  open => { if (open) pivotTableUi.close(false, true) }, { flush: 'sync' })
function readNameBoxCatalog(sourceId: string) {
  if (!workbenchActive.value || !canReadSheetContentOwner()) return
  const model = readWorkbookModel(), studio = props.studio, unitId = workbook.value.id, user = userId.value
  if (!model || !model.sheets.some(sheet => sheet.id === sourceId)) return
  const sheets = new Map(model.sheets.map(sheet => [sheet.id, sheet]))
  const geometries = new Map<string, SpreadsheetGeometry>()
  try {
    return sheetNameDestinations(model, sourceId, (id, range) => {
      const sheet = sheets.get(id)
      if (!sheet || !canViewWorksheetProtection(sheet, user)) return false
      try {
        if (studio && unitId) studio.assertCanViewWorksheet(unitId, id)
        if (!range) return true
        const view = workbook.value.sheets.find(item => item.id === id)
        if (!view || view.chartSheet) return false
        let geometry = geometries.get(id)
        if (!geometry) {
          geometry = new SpreadsheetGeometry({ ...view, cells: {} })
          geometries.set(id, geometry)
        }
        const { permissionRange } = sheetLinkDestination(geometry, range)
        if (!canViewProtectedRanges(sheet, [permissionRange], user) || !canNativeRangeSelect(model, sheet, permissionRange)) return false
        if (studio && unitId) studio.assertCanViewRange(unitId, id, permissionRange)
        return true
      } catch { return false }
    })
  } catch { return undefined }
}
const nameBoxCatalog = computed(() => readNameBoxCatalog(activeSheetId.value))
const nameBoxEntries = computed(() => nameBoxCatalog.value?.list() ?? [])
const nameBoxOwner = computed(() => JSON.stringify([workbook.value.id, activeSheetId.value, userId.value, workbenchActive.value]))
watch([nameBoxOwner, () => props.studio, existingSheetSidebarOpen, functionCatalogOpen, embeddedTab], () => {
  definedNamesOpen.value = false
}, { flush: 'sync' })
function showDefinedNames(open: boolean) {
  if (open && (!workbenchActive.value || !canReadSheetContentOwner() || !activeSheet.value || embeddedTab.value
    || existingSheetSidebarOpen.value || editingKey.value || dataToolDialogs.blocked() || dataPanelOpen.value || sortBusy.value)) return false
  if (open) functionCatalogOpen.value = false
  definedNamesOpen.value = open
  return true
}
function requestDefinedNames(open: boolean) {
  const studio = props.studio, unitId = workbook.value.id
  if (!studio || !unitId) return showDefinedNames(open)
  try { return studio.executeCommandSync(SHEET_DEFINED_NAME_COMMANDS.sidebar, { unitId, value: open ? 'open' : 'close' }) }
  catch (reason) { nameError.value = reason instanceof Error ? reason.message : '无法打开名称管理。'; return false }
}
function currentNameSession() {
  const studio = props.studio, id = workbook.value.id
  return JSON.stringify([nameBoxOwner.value, findWorkbookRevision.value, selectedModelRanges(), studio?.getFormulaCustomFunctions().generation, studio && id && studio.getWorkbookModel(id)
    ? [studio.getWorkbookRevision(id), studio.editor.history.captureSavepoint(id).generation] : standaloneInputGeneration])
}
function standaloneNameAccess(model: WorkbookModel): SheetNameAccess {
  const user = userId.value
  function check(id: string, range?: CellRange, write = false) {
    const sheet = model.sheets.find(sheet => sheet.id === id)
    if (!sheet || !canViewWorksheetProtection(sheet, user) || write && !canEditWorksheetProtection(sheet, user)) throw new Error('工作表受保护。')
    if (!range) return
    const areas = [range, ...sheet.mergedRanges.filter(item => item.startRow <= range.endRow && item.endRow >= range.startRow
      && item.startCol <= range.endCol && item.endCol >= range.startCol)]
    if (!canViewProtectedRanges(sheet, areas, user) || write && !canEditProtectedRanges(sheet, areas, user)) throw new Error('引用区域受保护。')
  }
  return { view: check, editSheet: id => check(id, undefined, true), editCell: (id, range) => check(id, range, true) }
}
const managedNames = computed(() => {
  if (!definedNamesOpen.value || !canReadSheetContentOwner()) return []
  const model = readWorkbookModel()
  if (!model) return []
  try { return listSheetDefinedNames(model, workbook.value.id ?? 'standalone-workbook', standaloneNameAccess(model).view).filter(item => !item.hidden) }
  catch { return [] }
})
function locateManagedName(entry: SheetDefinedName) {
  const target = nameBoxEntries.value.find(item => item.name === entry.name && (item.scope ?? SHEET_NAME_WORKBOOK_SCOPE) === entry.localSheetId
    && entry.formulaOrRefString === item.expression)
  if (!target || !navigateToName(target)) nameError.value = '该名称没有可定位的区域。'
}
function submitDefinedName(action: SheetNameAction, entry: SheetDefinedName, session: string) {
  const studio = props.studio, unitId = workbook.value.id, model = readWorkbookModel()
  const assertCurrent = () => {
    if (!model || studio !== props.studio || !workbenchActive.value || !canReadSheetContentOwner() || contextReadOnly.value
      || session !== currentNameSession() || editingKey.value || embeddedTab.value || !activeSheet.value || activeSheet.value.chartSheet) {
      throw new Error('名称编辑目标已更改，请重新选择。')
    }
  }
  assertCurrent()
  if (studio && unitId) {
    const changed = studio.executeCommandSync(SHEET_DEFINED_NAME_COMMANDS[action], bindWorkbookCommandGuard({ ...entry, unitId }, assertCurrent))
    if (!changed) throw new Error('未能修改定义名称。')
    const live = studio.getWorkbookModel(unitId)
    if (studio !== props.studio || !live || unitId !== workbook.value.id || !workbenchActive.value) return
    applyCommandWorkbook(readStudioWorkbookView(live))
    commitHistory({ prepared: true, syncSelection: false })
  } else if (model) {
    const candidate = cloneModel(model)
    applySheetDefinedName(candidate, action, { ...entry, unitId: candidate.id ?? 'standalone-workbook' }, standaloneNameAccess(model))
    const view = toExcelWorkbookView(candidate)
    if (unitId === undefined) delete view.id
    assertCurrent()
    applyCommandWorkbook(view)
    commitHistory()
  }
  nameError.value = ''
}
function navigateToName(entry: SheetNameDestination): boolean {
  const source = activeSheetId.value, studio = props.studio, unitId = workbook.value.id, user = userId.value
  const current = () => studio === props.studio && unitId === workbook.value.id && user === userId.value
    && !editingKey.value && workbenchActive.value && !embeddedTab.value && !chartPicking.value && !linkPicking.value
    && !pivotTableSourceRequest.value && !pivotChartUi.picking.value && !sparklineRangeCanvas.value
    && !!readNameBoxCatalog(source)?.byIdentity(entry.key)
  if (!finishEdit() || source !== activeSheetId.value || !current()) return false
  const target = workbook.value.sheets.find(sheet => sheet.id === entry.sheetId)
  if (!target) return false
  if (target.visible === false) {
    const input = bindWorkbookCommandGuard({ subUnitId: entry.sheetId }, () => {
      if (!current()) throw new Error('定义名称或当前工作簿已变更。')
    })
    if (!runWorksheetLifecycle(WORKSHEET_LIFECYCLE_COMMANDS.show, input) || !current()) return false
  }
  if (!revealWorkbookRange(entry.sheetId, entry.range, current, false, entry.ranges.slice(1))) return false
  nameError.value = ''
  drawingSelection.set([])
  void nextTick(() => { if (activeSheetId.value === entry.sheetId && current()) spreadsheetCanvas.value?.focus() })
  return true
}
const selectedAddress = computed(() => {
  if (editingKey.value) return editingKey.value
  const range = selectedRanges.value[0]
  if (range) {
    const match = nameBoxEntries.value.find(item => item.sheetId === activeSheetId.value
      && item.ranges.length === selectedRanges.value.length && item.ranges.every((area, index) => {
        const selected = selectedRanges.value[index]
        return selected && area.startRow === selected.startRow && area.startCol === selected.startColumn
          && area.endRow === selected.endRow && area.endCol === selected.endColumn
      })
      && nameBoxCatalog.value?.typed(item.name)?.key === item.key)
    if (match) return match.name
  }
  return selectedRanges.value.length === 1 && range && (range.startRow !== range.endRow || range.startColumn !== range.endColumn) ? rangeNotation(range) : selectedKey.value
})
const slicerSourceRange = computed(() => {
  if (selectedRanges.value.length !== 1) return undefined
  const range = selectedRanges.value[0]
  return range ? {
    startRow: range.startRow,
    endRow: range.endRow,
    startCol: range.startColumn,
    endCol: range.endColumn,
  } : undefined
})
const selectedCount = computed(() => selectionCount(selectedRanges.value))
const sheetCells = computed(() => activeSheet.value?.cells ?? {})
const totalRows = computed(() => activeSheet.value?.rowCount ?? 100)
const freezeRows = computed(() => activeSheet.value?.freeze?.rows ?? 0)
const freezeColumnsCount = computed(() => activeSheet.value?.freeze?.columns ?? 0)
const isFrozen = computed(() => freezeRows.value > 0 || freezeColumnsCount.value > 0)
type SheetHistoryDirection = 'undo' | 'redo'
function sheetHistoryLocked(direction: SheetHistoryDirection): boolean {
  const studio = props.studio, unitId = workbook.value.id
  return !workbenchActive.value || contextReadOnly.value || !!studio && (studio.isDisposed
    || studio.editor.state.activeKind !== 'workbook' || !unitId || studio.focusedWorkbenchUnitId !== unitId || studio.editor.history.activeUnit !== unitId
    || studio.getCommandDisabledReasons(`sheet.command.${direction}`, unitId).length > 0)
}
function sheetHistoryAvailable(direction: SheetHistoryDirection, fromGrid = false): boolean {
  void editFontRevision.value
  if (sheetHistoryLocked(direction)) return false
  if (editingKey.value) {
    if (editComposing.value || !editRecorder) return false
    return direction === 'undo' ? editRecorder.canUndoDraft || editInlineDraft?.hasFormatting === true && editInlineDraft.canUndoRecorder(editRecorder)
      : editRecorder.canRedoDraft || editInlineDraft?.hasFormatting === true && editInlineDraft.canRedoRecorder(editRecorder)
  }
  const reported = direction === 'undo' ? props.canUndo : props.canRedo
  if (reported === false) return false
  const id = workbook.value.id
  return props.studio ? !!(id && props.studio.editor.history.units[id]?.[direction].length) : reported ?? fromGrid
}
const canUndo = computed(() => sheetHistoryAvailable('undo'))
const canRedo = computed(() => sheetHistoryAvailable('redo'))
const selectedStatistics = computed<ReturnType<typeof calculateSelectionStatistics>>(previous => selecting.value && previous ? previous
  : calculateSelectionStatistics(activeSheet.value ?? { id: '', name: '', cells: {}, rowCount: 0, columnCount: 0 }, selectedRanges.value))
const inlineSourceCell = computed(() => {
  const session = editSession.value
  return session ? getCell(session.key) : undefined
})
const inlineDraftReplay = computed(() => {
  editFontRevision.value
  const session = editSession.value, recorder = editRecorder, draft = editInlineDraft
  if (!session || !recorder || !draft || editingKey.value !== session.key || session.sheetId !== activeSheetId.value) return undefined
  const studio = props.studio, unitId = workbook.value.id
  const source = inlineSourceCell.value, options = { numberFormat: session.source.numberFormat, overwrite: session.mode === 'overwrite',
    sourceRevision: studio && !studio.isDisposed && unitId && studio.getWorkbookModel(unitId) ? studio.getWorkbookRevision(unitId) : undefined }
  if (!draft.hasFormatting) {
    const plain = previewSheetCellPlainInput(source, recorder.value, options)
    if (plain) return plain
  }
  return editInlinePreview.preview(source, recorder, draft, options)
})
const inlineFontEditable = computed(() => {
  const session = editSession.value
  if (!session || !inlineDraftReplay.value || !activeSheet.value) return false
  const cell = editSheetCellInlineText(getCell(session.key), editValue.value, session.date1904, session.region, session.currentYear)
  return !cell.formula && (typeof cell.rawValue === 'string' || cell.rawValue === null)
})
const richTextEditorCell = computed<ExcelCellView | undefined>(() => {
  const replay = inlineFontEditable.value ? inlineDraftReplay.value : undefined
  if (!replay?.cell.richText?.length) return undefined
  const cell = replay.cell, raw = String(cell.rawValue ?? '')
  const prefix = editValue.value.length - raw.length
  if (prefix !== 0 && !(prefix === 1 && editValue.value === "'" + raw)) return undefined
  // The editor escape is a view-only run; it never becomes a stored run or acquires a source ID.
  return { ...cell, value: editValue.value, rawValue: editValue.value,
    richText: prefix ? [{ text: "'" }, ...(cell.richText ?? [])] : cell.richText }
})
const selectionFormat = computed(() => {
  const probes = activeSheet.value ? sheetStyleSelectionProbes(activeSheet.value, selectedRanges.value.map(range => ({
    startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn,
  }))) : { cells: [], complete: true }
  function common<K extends keyof ExcelCell>(property: K, fallback: ExcelCell[K]): ExcelCell[K] | undefined {
    if (!probes.complete) return undefined
    const values = probes.cells.map(cell => cell[property] ?? fallback)
    if (!values.length) values.push(fallback)
    return values.every(value => value === values[0]) ? values[0] : undefined
  }
  function commonFont<K extends SheetRichTextFontField>(field: K, fallback: import('../domain/model.ts').FontStyle[K]) {
    const replay = inlineFontEditable.value ? inlineDraftReplay.value : undefined
    if (!replay && !probes.complete) return undefined
    const prefix = replay ? editValue.value.length - String(replay.cell.rawValue ?? '').length : 0
    const selection = { start: Math.max(0, editTextSelection.value.start - prefix), end: Math.max(0, editTextSelection.value.end - prefix) }
    const typing = replay?.typing && selection.start === selection.end && replay.typing.position === selection.start ? replay.typing.font[field] : undefined
    const values = replay ? typing === undefined ? sheetCellFontValues(replay.cell, field, selection) : [typing]
      : probes.cells.flatMap(cell => sheetCellFontValues(cell, field))
    if (!values.length) values.push(fallback)
    return values.every(value => value === values[0]) ? values[0] : undefined
  }
  const primaryMark = (field: 'bold' | 'italic' | 'underline' | 'strike') => inlineFontEditable.value
    ? commonFont(field, false) : sheetCellFontValues(activeCell.value, field).every(value => value === true)
  const numberFormatPattern = sheetCellNumberPattern(activeCell.value)
  const numberFormatKind = classifySheetNumberFormat(numberFormatPattern)
  const borderColors = probes.cells.map(cell => sheetBorderColor(cell.border))
  if (!borderColors.length) borderColors.push(null)
  const borderColor = probes.complete && borderColors.every(color => color === borderColors[0]) ? borderColors[0] : undefined
  return {
    // Univer reads the composed style at the primary cell outside the text editor.
    // Only a live inline selection should expose a mixed font family or size.
    fontFamily: inlineFontEditable.value ? commonFont('family', 'Aptos') ?? null : activeCell.value.fontFamily ?? 'Aptos',
    fontSize: inlineFontEditable.value ? commonFont('size', 11) ?? null : activeCell.value.fontSize ?? 11,
    fontScript: commonFont('script', 'baseline') ?? null,
    numberFormat: numberFormatKind === 'custom' ? null : numberFormatKind,
    numberFormatPattern,
    bold: primaryMark('bold'), italic: primaryMark('italic'), underline: primaryMark('underline'), strike: primaryMark('strike'),
    ...getSheetViewLayoutFormatState(activeSheet.value, selectedModelRanges(), parseCellKey(selectedKey.value)!),
    color: commonFont('color', null), background: common('background', null),
    borderColor,
  }
})
const validationOptions = computed(() => {
  if (validationCellEntry.value) return []
  const workbookId = workbook.value.id
  const sheetId = activeSheet.value?.id
  if (!props.studio || !workbookId || !sheetId) return []
  const [column, row] = splitKey(editingKey.value ?? selectedKey.value)
  const model = props.studio.isDisposed ? undefined : props.studio.getWorkbookModel(workbookId)
  const sheet = model && model.sheets.find(sheet => sheet.id === sheetId)
  const range = sheet?.mergedRanges.find(range => row - 1 >= range.startRow && row - 1 <= range.endRow && column >= range.startCol && column <= range.endCol)
    ?? { startRow: row - 1, endRow: row - 1, startCol: column, endCol: column }
  if (!sheet || !canViewWorksheetProtection(sheet, userId.value) || !canViewProtectedRanges(sheet, [range], userId.value)) return []
  return FOffice.newAPI(props.studio).getWorkbook(workbookId)?.getSheetBySheetId(sheetId)?.getCellValidationOptions(row - 1, column) ?? []
})
const { canMerge, canUnmerge, mergeActive, mergeRequest, mergeError, runClear, runMerge, confirmMerge, cancelMerge, afterMergeClose } = useSheetRangeEditor({
  studio: () => props.studio, workbook: () => workbook.value, sheetId: () => activeSheetId.value,
  ranges: selectedModelRanges, userId: () => userId.value, region: () => officeRegion.value,
  primary: () => {
    const [column, row] = splitKey(selectedKey.value)
    return { row: row - 1, col: column }
  },
  resetPrimary: () => {
    const range = selectedRanges.value[activeSelectionIndex.value] ?? selectedRanges.value.at(-1)!
    selectedKey.value = `${columnName(range.startColumn)}${range.startRow + 1}`
    selectionAnchor.value = selectedKey.value
  },
  active: () => workbenchActive.value, prepareView: prepareAxisWorkbookView, applyView: applyCommandWorkbook,
  changed: (_recalculate, options) => { commitHistory({ ...options, prepared: true }) },
  focus: () => { if (!editingKey.value && !painterRequest.value && !axisSizePending.value && !rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus() },
})
const { pending: axisSizePending, axisSizeError, openAxisSizeDialog, runAxisDimensionCommand,
  confirmAxisSize, cancelAxisSize, afterAxisSizeClose } = useSheetAxisDimensions({
  studio: () => props.studio, workbook: () => workbook.value, sheetId: () => activeSheetId.value,
  ranges: selectedModelRanges, userId: () => userId.value, region: () => officeRegion.value,
  active: () => workbenchActive.value, finishEdit, commandOwner: currentAxisCommandOwner,
  prepareView: prepareAxisWorkbookView, applyView: applyCommandWorkbook,
  changed: options => { clearPainterSession(); commitHistory({ ...options, prepared: true }) },
  focus: () => { if (!editingKey.value && !mergeRequest.value && !painterRequest.value && !rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus() },
})
const axisSizeRequest = computed(() => axisSizePending.value?.request ?? null)
const { pending: rangeThemePending, request: rangeThemeRequest, rangeThemeError, openRangeThemeDialog, runRangeThemeCommand,
  confirmRangeTheme, cancelRangeTheme, afterRangeThemeClose } = useSheetRangeTheme({
  studio: () => props.studio, workbook: () => workbook.value, sheetId: () => activeSheetId.value,
  ranges: selectedModelRanges, userId: () => userId.value, active: () => workbenchActive.value, finishEdit,
  prepareView: (view, previous) => {
    refreshWorkbookViewAutoRowHeights(view, previous, { measure: props.studio?.sheetTextMeasure ?? measureSpreadsheetText, region: officeRegion.value })
    return view
  },
  applyView: applyCommandWorkbook,
  changed: options => {
    if (options?.current && !options.current()) return
    clearPainterSession()
    if (!options?.current || options.current()) commitHistory({ ...options, prepared: true })
  },
  focus: () => { if (!editingKey.value && !mergeRequest.value && !painterRequest.value && !axisSizePending.value && !rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus() },
})
const { runAxisStructureCommand } = useSheetAxisStructure({
  studio: () => props.studio, workbook: () => workbook.value, sheetId: () => activeSheetId.value,
  ranges: selectedModelRanges, userId: () => userId.value, region: () => officeRegion.value,
  active: () => workbenchActive.value, finishEdit,
  prepareView: prepareAxisWorkbookView,
  applyView: applyCommandWorkbook, publishAuthorizedAxisView: applyExternalWorkbook,
  selection: range => {
    selectedRanges.value = [{ startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol }]
    selectedKey.value = `${columnName(range.startCol)}${range.startRow + 1}`
    selectionAnchor.value = selectedKey.value
    syncApiSelection()
  },
  changed: options => { clearPainterSession(); commitHistory({ ...options, prepared: true }) },
})
const { pending: cellShiftPending, request: cellShiftRequest, cellShiftError, runCellShiftCommand,
  confirmCellShift, cancelCellShift, afterCellShiftClose } = useSheetCellShift({
  studio: () => props.studio, workbook: () => workbook.value, sheetId: () => activeSheetId.value,
  ranges: selectedModelRanges, activeRangeIndex: () => activeSelectionIndex.value,
  userId: () => userId.value, region: () => officeRegion.value,
  active: () => workbenchActive.value, finishEdit,
  prepareView: prepareAxisWorkbookView, applyView: applyCommandWorkbook,
  selection: range => {
    selectedRanges.value = [{ startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol }]
    selectedKey.value = `${columnName(range.startCol)}${range.startRow + 1}`
    selectionAnchor.value = selectedKey.value
    activeSelectionIndex.value = 0
    syncApiSelection()
  },
  changed: options => {
    if (options?.current && !options.current()) return
    clearPainterSession()
    if (!options?.current || options.current()) commitHistory({ ...options, prepared: true })
  },
  focus: () => {
    if (!editingKey.value && !editComposing.value && !mergeRequest.value && !painterRequest.value
      && !axisSizePending.value && !rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus()
  },
})
const { pending: imagePickerPending, editor: imageEditorPending, saving: imageSavePending, pickerRequest: imagePickerRequest,
  editorRequest: imageEditorRequest, saveRequest: imageSaveRequest, selectedImageId, selectedImageIds, imageError, busy: imageBusy, progress: imageProgress,
  runImageCommand, confirmPicker: confirmImagePicker, cancelPicker: cancelImagePicker, confirmEditor: confirmImageEditor,
  cancelEditor: cancelImageEditor, confirmSave: confirmImageSave, cancelSave: cancelImageSave, afterClose: afterImageClose } = useSheetImages({
  studio: () => props.studio, workbook: () => workbook.value, sheetId: () => activeSheetId.value, selectedKey: () => selectedKey.value,
  ranges: selectedModelRanges, userId: () => userId.value, region: () => officeRegion.value, active: () => workbenchActive.value,
  revision: () => standaloneInputGeneration, historyGeneration: () => standaloneInputGeneration + 1,
  finishEdit: () => !editComposing.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !mergeRequest.value && !painterRequest.value && !axisSizePending.value && !rangeThemePending.value && !cellShiftPending.value && finishEdit(),
  prepareView: prepareAxisWorkbookView, applyView: applyCommandWorkbook,
  changed: options => { if (options?.current && !options.current()) return; clearPainterSession(); if (!options?.current || options.current()) commitHistory({ ...options, prepared: true }) },
  notify: message => emit('notify', { type: 'error', message }),
  focus: () => { if (!editingKey.value && !editComposing.value && !mergeRequest.value && !painterRequest.value && !axisSizePending.value && !rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus() },
  crop: (id, input) => spreadsheetCanvas.value?.operateImageCrop(id, input) ?? { handled: false },
})
const imageUiOpen = computed(() => Boolean(imagePickerPending.value || imageEditorPending.value || imageSavePending.value))
const watermarkUi = useSheetWatermark({
  studio: () => props.studio, workbook: () => workbook.value, sheetId: () => activeSheetId.value, userId: () => userId.value,
  user: () => watermarkUser.value,
  active: () => workbenchActive.value,
  finishEdit: () => !watermarkHostBlocked.value && finishEdit(),
  applyView: applyCommandWorkbook,
  changed: options => { if (options?.current && !options.current()) return; clearPainterSession(); commitHistory({ ...options, prepared: true }) },
  notify: message => emit('notify', { type: 'error', message }),
  focus: () => { if (!editingKey.value && !watermarkHostBlocked.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value) spreadsheetCanvas.value?.focus() },
})
const watermarkInstanceOverride = computed(() => props.studio && !props.studio.isDisposed ? props.studio.getInstanceSheetWatermark() : undefined)
const effectiveWatermark = computed(() => watermarkInstanceOverride.value === undefined ? workbook.value.watermark ?? null : watermarkInstanceOverride.value)
const watermarkHostBlocked = computed(() => editComposing.value || imageUiOpen.value || printPending.value || !!mergeRequest.value || !!painterRequest.value
  || !!axisSizePending.value || !!rangeThemePending.value || !!cellShiftPending.value || chartModalOpen.value || chartEditorOpen.value
  || tableSelectorOpen.value || functionPanelOpen.value || hyperlinkDialogOpen.value || !!renameSheetId.value || customNumberFormatOpen.value
  || validationPanelOpen.value || conditionalFormattingOpen.value || validationCellOpen.value || nativeProtectionOpen.value || !!nativeEditableDialog.value || protectionPanelOpen.value
  || !!worksheetProtectionSheetId.value || sparklinePanelOpen.value || pivotPanelOpen.value || pivotChartPanelOpen.value || pivotTableInsertOpen.value
  || slicerPanelOpen.value || dataPanelOpen.value || outlineUiOpen.value)
const watermarkEditable = computed(() => workbenchActive.value && !watermarkHostBlocked.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value
  && workbook.value.sheets.every(sheet => canViewWorksheetProtection(sheet, userId.value) && canEditWorksheetProtection(sheet, userId.value)))
const drawingWorkbook = computed(() => {
  const studio = props.studio, unitId = workbook.value.id
  const current = studio && !studio.isDisposed && unitId && workbenchActive.value
    && studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook'
    ? studio.getWorkbookModel(unitId) : undefined
  if (current && current.activeSheetId === activeSheetId.value) return current
  // Local edits and received views both advance this revision. Normalizing the
  // detached snapshot must not subscribe drawing selection to every cell field.
  return readStandaloneModel()
})
function drawingPermissionRange(frame: DrawingAffineGeometry) {
  const bounds = drawingAffineBounds(frame)
  return sheetClipboardObjectRange(drawingWorkbook.value, activeSheetId.value,
    { ...bounds, left: bounds.left + GRID_HEADER_WIDTH, top: bounds.top + GRID_HEADER_HEIGHT })
}
function canViewDrawing(ref: SheetDrawingRef): boolean {
  const object = drawingScene.value?.objects.find(object => object.ref.kind === ref.kind && object.ref.id === ref.id), sheet = activeSheet.value
  return !!object && object.available !== false && !!sheet && !!drawingScene.value && effectiveSheetDrawingProperties(drawingScene.value, ref).visible !== false && canViewWorksheetProtection(sheet, userId.value)
    && canViewProtectedRanges(sheet, [drawingPermissionRange(object.geometry)], userId.value)
}
const drawingSelection = useSheetDrawingSelection({
  studio: () => props.studio, unitId: () => workbook.value.id, sheetId: () => activeSheetId.value, active: () => workbenchActive.value,
  scene: () => activeSheet.value && drawingWorkbook.value.sheets.some(sheet => sheet.id === activeSheetId.value) ? createSheetDrawingScene(drawingWorkbook.value, activeSheetId.value, {
    canEdit: (_ref, frame) => canEditWorksheetProtection(activeSheet.value!, userId.value)
      && canViewProtectedRanges(activeSheet.value!, [drawingPermissionRange(frame)], userId.value)
      && canEditProtectedRanges(activeSheet.value!, [drawingPermissionRange(frame)], userId.value),
  }) : undefined,
  selectionScene: () => {
    const studio = props.studio, unitId = workbook.value.id, sheetId = activeSheetId.value
    if (!studio || studio.isDisposed || !unitId) return undefined
    const model = studio.getWorkbookModel(unitId), sheet = model?.sheets.find(sheet => sheet.id === sheetId)
    if (!model || !sheet) return undefined
    return createSheetDrawingScene(model, sheetId, {
      canEdit: (_ref, frame) => canEditWorksheetProtection(sheet, userId.value)
        && canViewProtectedRanges(sheet, [drawingPermissionRange(frame)], userId.value)
        && canEditProtectedRanges(sheet, [drawingPermissionRange(frame)], userId.value),
    })
  },
  nativeSelection: () => [...selectedImageIds.value.map(id => ({ kind: 'image' as const, id })),
    ...(focusedChartId.value ? [{ kind: 'chart' as const, id: focusedChartId.value }] : []),
    ...(selectedSlicerId.value ? [{ kind: workbook.value.slicers?.find(slicer => slicer.id === selectedSlicerId.value)?.type ?? 'slicer', id: selectedSlicerId.value }] : [])],
  applyNative: refs => {
    selectedImageIds.value = refs.every(ref => ref.kind === 'image') ? refs.map(ref => ref.id) : []
    focusedChartId.value = refs.length === 1 && refs[0]?.kind === 'chart' ? refs[0].id : null
    selectedSlicerId.value = refs.length === 1 && (refs[0]?.kind === 'slicer' || refs[0]?.kind === 'timeline') ? refs[0].id : ''
  },
})
const selectedDrawingRefs = drawingSelection.refs
const drawingEmbeddingHeights = shallowRef<ReadonlyMap<string, number>>(new Map())
const drawingScene = computed(() => {
  const scene = drawingSelection.scene.value, sheet = drawingWorkbook.value.sheets.find(sheet => sheet.id === activeSheetId.value)
  return scene && sheet ? sheetEmbeddingSceneWithContentHeights(sheet, scene, drawingEmbeddingHeights.value) : scene
})
function setEmbeddingContentHeight(shapeId: string, height: number | undefined): void {
  const current = drawingEmbeddingHeights.value.get(shapeId)
  if (height === undefined ? current === undefined : current !== undefined && Math.abs(current - height) < 0.5) return
  const next = new Map(drawingEmbeddingHeights.value)
  if (height === undefined) next.delete(shapeId)
  else if (Number.isFinite(height) && height > 0) next.set(shapeId, Math.min(100_000, height))
  drawingEmbeddingHeights.value = next
}
watch([() => workbook.value.id, activeSheetId], () => { drawingEmbeddingHeights.value = new Map() })
const shapeUi = useSheetShapes({
  layerAccess(frame) {
    const sheet = activeSheet.value, studio = props.studio, unit = workbook.value.id
    if (!sheet || !workbenchActive.value || !canViewWorksheetProtection(sheet, userId.value)) return 'hidden'
    const range = drawingPermissionRange(frame)
    if (!canViewProtectedRanges(sheet, [range], userId.value)) return 'hidden'
    try { if (studio && unit) studio.assertCanViewRange(unit, sheet.id, range) } catch { return 'hidden' }
    if (!canEditProtectedRanges(sheet, [range], userId.value)) return 'view'
    try { if (studio && unit) studio.assertCanEditRange(unit, sheet.id, range) } catch { return 'view' }
    return 'edit'
  },
  studio: () => props.studio, workbook: () => workbook.value, readModel: readStandaloneModel, sheetId: () => activeSheetId.value,
  revision: () => standaloneInputGeneration, historyGeneration: () => standaloneInputGeneration + 1,
  userId: () => userId.value, active: () => workbenchActive.value, selected: () => selectedDrawingRefs.value, select: refs => drawingSelection.set(refs),
  finishEdit: () => !editComposing.value && !imageUiOpen.value && !printPending.value && !watermarkUi.pending.value && finishEdit(),
  applyView: applyCommandWorkbook, changed: () => { clearPainterSession(); commitHistory({ prepared: true, syncSelection: false }) },
  focus: () => { if (!editingKey.value && !editComposing.value && !shapeUiOpen.value && !printPending.value && !watermarkUi.pending.value) spreadsheetCanvas.value?.focus() },
})
watch(shapeUi.modalOpen, value => { shapeUiOpen.value = value }, { immediate: true, flush: 'sync' })
const drawingOrder = computed(() => drawingScene.value ? drawingPaintOrder(drawingScene.value) : undefined)
const embeddedDrawingSheet = computed(() => drawingWorkbook.value.sheets.find(sheet => sheet.id === activeSheetId.value))
const oleFiles = computed(() => readOfficeOleResource(drawingWorkbook.value).files)
const embeddingInteractionBlocked = computed(() => Boolean(editingKey.value || editComposing.value || imageUiOpen.value
  || watermarkUi.pending.value || printPending.value || shapeUiOpen.value || outlineUiOpen.value || validationCellOpen.value
  || rangeThemePending.value || cellShiftPending.value || axisSizePending.value || mergeRequest.value || painterRequest.value || painterActive.value))
const freehandCommands = freehandRibbonCommands('sheet')
const freehandTool = ref<FreehandTool>('select'), freehandStyles = ref(defaultFreehandStyles())
const freehandEditable = computed(() => {
  const sheet = activeSheet.value
  return !!sheet && !sheet.chartSheet && workbenchActive.value && !contextReadOnly.value && !embeddingInteractionBlocked.value
    && canViewWorksheetProtection(sheet, userId.value) && canEditWorksheetProtection(sheet, userId.value)
    && !nativeSheetRestriction(sheet.nativeProtection ?? undefined, 'objects')
})
function setFreehandTool(tool: FreehandTool): void {
  if (tool !== 'select' && !freehandEditable.value) return
  freehandTool.value = freehandTool.value === tool ? 'select' : tool
  if (freehandTool.value !== 'select') {
    drawingSelection.set([])
    closeDrawingEmbedding()
    spreadsheetCanvas.value?.focus()
  }
}
function finishFreehand(result: NonNullable<ReturnType<ReturnType<typeof useSheetFreehandCanvas>['finish']>>): void {
  if (!freehandEditable.value || freehandTool.value === 'select') return
  if ('erased' in result) {
    if (freehandTool.value === 'eraser') void runDrawingCommand(SHEET_DRAWING_GROUP_COMMAND_IDS.remove, {
      selection: result.erased.map(id => ({ kind: 'shape', id })),
    })
    return
  }
  if (freehandTool.value !== result.tool) return
  const name = result.tool === 'highlighter' ? '荧光笔迹' : '手绘笔迹'
  shapeUi.run(SHEET_SHAPE_COMMANDS.insert, { create: { ...result.stroke, name } })
}
function enterDrawingEmbedding(shapeId: string): void {
  if (!workbenchActive.value || embeddingInteractionBlocked.value) return
  selectDrawing({ kind: 'shape', id: shapeId })
}
function selectDrawing(ref?: SheetDrawingRef, additive = false, preserve = false): void { drawingSelection.select(ref, additive, preserve) }
function routeChartDrawingEvent(event: MouseEvent, chartId: string): boolean { return spreadsheetCanvas.value?.routeDrawingEvent(event, chartId) ?? false }
function chartResizeControlAt(chartId: string, point: { x: number; y: number }, pane: { scrollLeft: number; scrollTop: number; headerWidth?: number; headerHeight?: number }, pointerType?: string): string | undefined {
  return chartOverlay.value?.resizeControlAt(chartId, point, pane, pointerType)
}
function chartGestureActive(): boolean { return chartOverlay.value?.hasPointerGesture() ?? false }
function chartScreenshotCommands(chartIds: readonly string[]): readonly DrawCommand[] {
  if (!chartOverlay.value) throw new Error('截图图表宿主尚未准备完成。')
  return chartOverlay.value.prepareScreenshotCommands(chartIds)
}
function routeCanvasChartEvent(event: MouseEvent | KeyboardEvent, chartId: string, pane: { scrollLeft: number; scrollTop: number; headerWidth?: number; headerHeight?: number }, setCursor?: (value: string) => void): void {
  if (event instanceof KeyboardEvent) chartOverlay.value?.routeCanvasKeydown(event, chartId)
  else { const cursor = chartOverlay.value?.routeCanvasEvent(event, chartId, pane); if (cursor) setCursor?.(cursor) }
}
const { runDrawingCommand, error: drawingError } = useSheetDrawings({
  studio: () => props.studio, workbook: () => workbook.value, sheetId: () => activeSheetId.value,
  revision: () => standaloneInputGeneration, historyGeneration: () => standaloneInputGeneration + 1,
  selection: () => selectedDrawingRefs.value, select: refs => drawingSelection.set(refs), userId: () => userId.value,
  active: () => workbenchActive.value, finishEdit,
  blocked: () => Boolean(editComposing.value || imageUiOpen.value || (!!watermarkUi.pending.value || printPending.value || shapeUiOpen.value) || outlineUiOpen.value || rangeThemePending.value || cellShiftPending.value || axisSizePending.value || mergeRequest.value || painterRequest.value),
  prepareView: prepareAxisWorkbookView, applyView: applyCommandWorkbook,
  changed: options => { if (options?.current && !options.current()) return; clearPainterSession(); if (!options?.current || options.current()) commitHistory({ ...options, prepared: true }) },
  notify: message => emit('notify', { type: 'error', message }), focus: () => spreadsheetCanvas.value?.focus(),
})
function selectImage(id?: string, additive = false, preserve = false): void {
  selectDrawing(id ? { kind: 'image', id } : undefined, additive, preserve)
}
function selectSlicer(id: string): void { selectDrawing(id ? { kind: workbook.value.slicers?.find(slicer => slicer.id === id)?.type ?? 'slicer', id } : undefined) }
function selectChart(id: string | null): void { selectDrawing(id ? { kind: 'chart', id } : undefined) }
async function prepareFormulaWorkbookView(view: DomainExcelWorkbookView, force = false, guard?: () => void, signal?: AbortSignal): Promise<DomainExcelWorkbookView> {
  const studio = props.studio, source = workbook.value, region: string = officeRegion.value, user = userId.value,
    sheetId = activeSheetId.value, state = inputNavigationState(), generation = standaloneInputGeneration
  const assertCurrent = () => {
    signal?.throwIfAborted()
    guard?.()
    if (props.studio !== studio || workbook.value !== source || userId.value !== user || officeRegion.value !== region
      || activeSheetId.value !== sheetId || !workbenchActive.value || inputNavigationState() !== state
      || standaloneInputGeneration !== generation) throw new Error('公式候选的工作簿、输入或选区已更改。')
  }
  assertCurrent()
  if (view.calculationMode === 'manual' && !force) return view
  const original = source.id ? studio?.getWorkbookModel(source.id) : undefined
  const models = prepareSheetViewFormulaModels(view, original, region)
  if (studio && source.id && original) {
    const prepared = await studio.prepareWorkbookCandidate(models.workbook, { previous: models.baseline, assertCurrent, signal, ...(force ? { recalculate: true } : {}) })
    prepared.assertCurrent(); assertCurrent()
    return projectSheetViewFormulaResult(view, { workbook: prepared.workbook, diagnostics: prepared.calculation?.diagnostics ?? [] }).workbook
  }
  const revision = ++detachedFormulaRevision, documentId = source.id ?? detachedFormulaDocumentId
  const result = await detachedFormulaService.recalculate({ ...models.workbook, id: documentId }, { documentId, modelRevision: revision,
    userId: user, numberFormatLocale: region, previous: { ...models.baseline, id: documentId }, signal })
  assertCurrent()
  if (revision !== detachedFormulaRevision) throw new Error('公式候选已被新的计算请求替代。')
  return projectSheetViewFormulaResult(view, result).workbook
}
async function prepareAxisWorkbookView(view: DomainExcelWorkbookView, previous: DomainExcelWorkbookView): Promise<DomainExcelWorkbookView> {
  const next = await prepareFormulaWorkbookView(view)
  return prepareObjectWorkbookView(next, previous)
}
function prepareObjectWorkbookView(next: DomainExcelWorkbookView, previous: DomainExcelWorkbookView): DomainExcelWorkbookView {
  refreshWorkbookViewAutoRowHeights(next, previous, { measure: props.studio?.sheetTextMeasure ?? measureSpreadsheetText, region: officeRegion.value })
  const baseline = applyExcelWorkbookView(createBlankWorkbook(), previous),
    candidate = applyExcelWorkbookView(createBlankWorkbook(), next)
  reconcileWorkbookDrawingStates(baseline, candidate)
  const projected = toExcelWorkbookView(candidate)
  retainSheetViewCellValueSources(projected, next, previous)
  if (next.id === undefined) delete projected.id
  else projected.id = next.id
  return projected
}
const { runAxisVisibilityCommand } = useSheetAxisVisibility({
  studio: () => props.studio, workbook: () => workbook.value, sheetId: () => activeSheetId.value,
  ranges: selectedModelRanges, userId: () => userId.value, region: () => officeRegion.value,
  active: () => workbenchActive.value, finishEdit, prepareView: prepareAxisWorkbookView,
  applyView: applyCommandWorkbook,
  selection: (ranges, primary) => {
    const key = primary ? `${columnName(primary.column)}${primary.row + 1}` : selectedKey.value
    const next = normalizeSheetViewState(activeSheet.value ?? { rowCount: 0, columnCount: 0 }, { key, anchor: key,
      ranges: ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol })), zoom: zoom.value })
    selectedRanges.value = next.ranges; selectedKey.value = next.key; selectionAnchor.value = next.anchor
    syncApiSelection()
  },
  changed: options => { clearPainterSession(); commitHistory({ ...options, prepared: true }) },
})
const sheetRangeTask = useSheetRangeTask(() => [props.studio, workbook.value.id, activeSheetId.value, workbenchActive.value,
  userId.value, officeRegion.value, props.studio?.workbenchNavigationGeneration,
  JSON.stringify(selectedRanges.value), selectedKey.value, activeSelectionIndex.value])
const sheetRangeTaskState = sheetRangeTask.state
const standaloneChartStatistics = new ChartStatisticsService(sheetRangeTask.compute)
const standaloneSlicerMembers = new SlicerMemberQueryService({ computeClient: sheetRangeTask.compute })
onUnmounted(() => { standaloneChartStatistics.dispose(); standaloneSlicerMembers.dispose() })
const pivotPanelHost: PivotTablePanelHostContext = { studio: () => props.studio,
  workbookId: () => workbook.value.id ?? detachedFormulaDocumentId, sheetId: () => activeSheetId.value,
  active: () => workbenchActive.value, standalone: () => standalonePivotHost.value }
async function standaloneChartReadContext(model: WorkbookModel, sheetId: string, config: ChartConfig,
  options: ChartComputationReadOptions, preparation: PivotTablePanelPreparation) {
  preparation.assertCurrent()
  const chart = createChartDefinition(model, sheetId, config, randomId('chart-source-read')),
    revision = preparation.baseRevision ?? standaloneInputGeneration, user = userId.value
  const guard = await prepareChartReadPermissionGuard(model, chart, user, { ...options,
    signal: preparation.signal, assertCurrent: () => preparation.assertCurrent() })
  const assertCurrent = guard.assertAllowed
  assertCurrent(); standaloneChartStatistics.setDocumentRevision(model.id!, revision)
  return { chart, context: { ...options, documentId: model.id!, modelRevision: revision, userId: user,
    signal: preparation.signal, timeoutMs: preparation.remainingTimeoutMs(), priority: options.priority ?? 'interactive' as const,
    assertCurrent, nativeSourceTrace: guard.nativeSourceTrace } }
}
function cancelSheetRangeTask(): void {
  sheetRangeTask.cancel()
  void nextTick(() => { if (workbenchActive.value && !editingKey.value) spreadsheetCanvas.value?.focus() })
}
const standalonePivotContext: PivotTablePanelStandaloneContext = {
  read: () => ({ view: workbook.value, unitId: workbook.value.id ?? detachedFormulaDocumentId, sheetId: activeSheetId.value,
    userId: userId.value, region: officeRegion.value, revision: standaloneInputGeneration,
    navigationKey: JSON.stringify([workbook.value.id ?? detachedFormulaDocumentId, activeSheetId.value, workbenchActive.value,
      selectedKey.value, selectedRanges.value, activeSelectionIndex.value]),
    active: workbenchActive.value && !props.studio }),
  prepare: async (candidate, before, preparation) => {
    if (contextReadOnly.value) throw new Error('此工作簿为只读。')
    const requestGeneration = ++detachedFormulaRevision, revision = preparation.baseRevision ?? standaloneInputGeneration,
      user = userId.value, region = officeRegion.value
    return sheetRangeTask.run('计算数据透视表', async ui => {
      const task = workbookTaskLifecycle({ signal: preparation.signal, timeoutMs: preparation.remainingTimeoutMs() }, () => {
        preparation.assertCurrent()
        if (ui.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '透视表工作台任务已取消')
        if (requestGeneration !== detachedFormulaRevision) throw new ComputeError('COMPUTE_STALE_RESULT', '透视表的公式准备已被替代')
      })
      const abort = () => task.cancel(new ComputeError('COMPUTE_CANCELLED', '透视表工作台任务已取消'))
      ui.signal?.addEventListener('abort', abort, { once: true })
      try {
        task.check()
        sheetRangeTask.compute.setDocumentRevision(candidate.id!, revision)
        const result = await preparePivotTablePanelDependencies(candidate, before, sheetRangeTask.compute, {
          documentId: candidate.id!, modelRevision: revision, userId: user, signal: task.signal, assertCurrent: task.check,
          remainingTimeoutMs: task.remainingTimeoutMs, onProgress: ui.onProgress,
          recalculate: async (model, previous, timeoutMs) => {
            const calculated = await detachedFormulaService.recalculate(model, { ...workbookFormulaClockOptions(model),
              documentId: model.id!, modelRevision: revision, previous, userId: user, numberFormatLocale: region,
              signal: task.signal, timeoutMs, onProgress: ui.onProgress })
            task.check()
            if (!detachedFormulaService.isCurrent(calculated)) throw new ComputeError('COMPUTE_STALE_RESULT', '透视表的公式结果已过期')
            return calculated.workbook
          },
        })
        task.check()
        if (preparation.chartAuthoring) {
          const effect = preparation.chartAuthoring, chart = result.charts?.find(chart => chart.id === effect.chartId)
          if (!chart) throw new Error('透视图候选在准备期间已删除。')
          standaloneChartStatistics.setDocumentRevision(result.id!, revision)
          const authored = await standaloneChartStatistics.requestAuthoredCandidate(result, chart, {
            documentId: result.id!, modelRevision: revision, userId: user, signal: task.signal,
            timeoutMs: task.remainingTimeoutMs(), assertCurrent: task.check, onProgress: ui.onProgress,
          }, effect.authoring).promise
          task.check()
          result.charts = result.charts!.map(chart => chart.id === effect.chartId ? authored : chart)
        }
        refreshWorkbookAutoRowHeights(result, before, { measure: measureSpreadsheetText, region })
        task.check()
        return result
      } finally { ui.signal?.removeEventListener('abort', abort); task.dispose() }
    })
  },
  publish: (candidate, owner) => {
    if (props.studio || contextReadOnly.value || !owner.current()) return false
    const result = toExcelWorkbookView(candidate), next = cloneWorkbook(result)
    retainSheetViewCellValueSources(next, result, workbook.value)
    next.activeSheetId = activeSheetId.value
    owner.accept(next)
    applyCommandWorkbook(next)
    const published = workbook.value
    const current = () => !props.studio && owner.sameTarget() && workbook.value === published
    if (!current()) return false
    clearPainterSession()
    commitHistory({ prepared: true, formulasPrepared: true, syncSelection: false, current })
    return current()
  },
  history: () => ({ canUndo: canUndo.value, canRedo: canRedo.value }),
  navigateHistory: async direction => {
    if (props.studio || !workbenchActive.value || contextReadOnly.value || (direction === 'undo' ? !canUndo.value : !canRedo.value)) return
    if (direction === 'undo') emit('undo')
    else emit('redo')
    await nextTick()
  },
  readChartData: async (model, sheetId, config, options, preparation) => {
    const { chart, context } = await standaloneChartReadContext(model, sheetId, config, options, preparation)
    const data = await standaloneChartStatistics.requestSourceData(model, chart, context).promise
    context.assertCurrent(); return data
  },
  readChartStatistics: async (model, sheetId, config, options, preparation) => {
    const { chart, context } = await standaloneChartReadContext(model, sheetId, config, options, preparation)
    const result = await standaloneChartStatistics.requestSettingsStatistics(model, chart, context).promise
    context.assertCurrent(); return result.statistics
  },
  readSlicerMembers: async (model, view, options, preparation) => {
    const revision = preparation.baseRevision ?? standaloneInputGeneration, user = userId.value
    const assertCurrent = () => { preparation.assertCurrent(); assertSlicerSourceReadPermission(model, view, user) }
    assertCurrent(); sheetRangeTask.compute.setDocumentRevision(model.id!, revision)
    const result = await standaloneSlicerMembers.getDisplayMemberWindow(model, view, { ...options, signal: preparation.signal },
      { unitId: model.id!, baseRevision: revision, locale: officeRegion.value, assertCurrent })
    assertCurrent(); return result
  },
  readSlicerMetadata: async (model, view, preparation) => {
    const revision = preparation.baseRevision ?? standaloneInputGeneration, user = userId.value
    const assertCurrent = () => { preparation.assertCurrent(); assertSlicerSourceReadPermission(model, view, user) }
    assertCurrent(); sheetRangeTask.compute.setDocumentRevision(model.id!, revision)
    const result = await standaloneSlicerMembers.getSourceMetadata(model, view,
      { unitId: model.id!, baseRevision: revision, locale: officeRegion.value, assertCurrent }, preparation.signal)
    assertCurrent(); return result
  },
}
standalonePivotHost.value = standalonePivotContext
const { capabilities: cellClipboardCapabilities, copyRange: clipboardCopyRange, pasteOptions: clipboardPasteOptions,
  pasteOptionsCapabilities: clipboardPasteOptionsCapabilities, runClipboardCommand,
  handleCopy: handleCellClipboardCopy, handlePaste: handleSheetPaste, handleClipboardKeydown } = useSheetClipboard({
  rangeTask: sheetRangeTask,
  studio: () => props.studio, workbook: () => workbook.value, sheetId: () => activeSheetId.value,
  range: () => {
    const range = selectedRanges.value[activeSelectionIndex.value] ?? selectedRanges.value.at(-1)
    return range ? { startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn } : undefined
  },
  userId: () => userId.value, region: () => officeRegion.value,
  capabilitySelection: () => ({ ranges: selectedModelRanges(), activeRangeIndex: activeSelectionIndex.value }),
  selectedImageIds: () => [...selectedImageIds.value],
  selectImageIds: ids => { selectedImageIds.value = [...ids]; if (ids.length) { focusedChartId.value = null; selectedSlicerId.value = '' } },
  pasteImageFiles: (files, input) => runImageCommand('sheet.command.insert-float-image', { ...input, files, row: input.range?.startRow,
    column: input.range && ('startCol' in input.range ? input.range.startCol : input.range.startColumn) }),
  hidePasteOptions: () => props.hidePasteOptions,
  exclusiveRange: () => props.clipboardContext?.exclusiveRange ?? false,
  shapeTextEditing: () => Boolean(props.clipboardContext?.shapeTextEditing || shapeUi.textOpen.value || shapeUi.smartArtOpen.value || spreadsheetCanvas.value?.isShapeTextEditing()),
  cellClipboardEnabled: () => !activeSheet.value?.chartSheet,
  pasteDrawingContent: async content => {
    const studio = props.studio
    if (!studio || !chartOverlay.value) return undefined
    const clipboard = chartObjectClipboardStore(studio.pinia).clipboard
    const token = content ? chartObjectClipboardIdFromContent(content) : undefined
    if (!clipboard || (content ? token !== clipboard.id : !activeSheet.value?.chartSheet || !!studio.sheetClipboard.imageClipboard)) return undefined
    return chartOverlay.value.pasteDrawingClipboard(content)
  },
  permission: request => contextReadOnly.value && request.point !== 'copy' && request.point !== 'view'
    ? { allowed: false, reason: '此嵌入视图为只读。' } : props.clipboardPermission?.(request) ?? true,
  active: () => workbenchActive.value && !printPending.value, editing: () => Boolean(editingKey.value), finishEdit,
  prepareView: prepareAxisWorkbookView, prepareObjectView: prepareObjectWorkbookView,
  applyView: applyCommandWorkbook,
  selection: ranges => {
    const range = ranges.at(-1)
    if (!range) return
    selectedRanges.value = ranges.map(item => ({ startRow: item.startRow, endRow: item.endRow, startColumn: item.startCol, endColumn: item.endCol }))
    selectedKey.value = `${columnName(range.startCol)}${range.startRow + 1}`
    selectionAnchor.value = selectedKey.value
    syncApiSelection()
  },
  changed: options => {
    if (!options.current()) return
    clearPainterSession()
    if (options.current()) commitHistory({ ...options, prepared: true })
  },
  focus: () => { if (!editingKey.value && !mergeRequest.value && !painterRequest.value && !axisSizePending.value && !rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus() },
  notify: value => emit('notify', value),
})
const clipboardCapabilities = computed(() => {
  const base = cellClipboardCapabilities.value, primary = activeChartPage.value, studio = props.studio
  if (!primary || !studio) return base
  const model = workbook.value.id && studio.getWorkbookModel(workbook.value.id)
  const object = model && chartObjectCapabilities(model, focusedChart.value ?? primary, userId.value)
  const copy = object && !contextReadOnly.value ? { ...object.copy, hidden: false } : base.copy
  const cached = chartObjectClipboardStore(studio.pinia).clipboard
  const paste = cached && !contextReadOnly.value && canEditWorksheetProtection(activeSheet.value!, userId.value)
    ? { hidden: false, disabled: false } : base.paste.all
  return { ...base, copy: selectedImageIds.value.length ? base.copy : copy, paste: { ...base.paste, all: paste }, ribbonPaste: paste }
})
function handleSheetCopy(event: ClipboardEvent, cut = false): void {
  if (event.defaultPrevented || event.target instanceof Element && event.target.closest('input, textarea, [contenteditable="true"]')) return
  if (activeSheet.value?.chartSheet && !selectedImageIds.value.length && chartOverlay.value?.routeClipboardCommand(cut ? 'cut' : 'copy')) {
    event.preventDefault(); event.stopPropagation(); return
  }
  handleCellClipboardCopy(event, cut)
}
const { fillOptions: sheetFillOptions, fillSelection, refill: refillSelection, runFillCommand, handleFillKeydown } = useSheetAutoFill({ zoom: () => zoom.value,
  rangeTask: sheetRangeTask,
  studio: () => props.studio, workbook: () => workbook.value, sheetId: () => activeSheetId.value,
  range: () => selectedModelRanges()[activeSelectionIndex.value] ?? selectedModelRanges().at(-1),
  userId: () => userId.value, region: () => officeRegion.value,
  active: () => workbenchActive.value && !printPending.value, editing: () => Boolean(editingKey.value), finishEdit,
  prepareView: prepareAxisWorkbookView, applyView: applyCommandWorkbook,
  selection: range => {
    selectedRanges.value = [{ startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol }]
    selectedKey.value = `${columnName(range.startCol)}${range.startRow + 1}`
    selectionAnchor.value = selectedKey.value
    activeSelectionIndex.value = 0
    syncApiSelection()
  },
  changed: options => {
    if (!options.current()) return
    clearPainterSession()
    if (options.current()) commitHistory({ ...options, prepared: true })
  },
  focus: () => { if (!editingKey.value && !mergeRequest.value && !painterRequest.value && !axisSizePending.value && !rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus() },
  notify: value => emit('notify', value),
})
const canEditValidationSelection = computed(() => Boolean(props.studio && workbook.value.id && activeSheet.value && selectedRanges.value.length
  && workbenchActive.value && !activeSheet.value.chartSheet && !embeddedTab.value && !selectedDrawingRefs.value.length
  && !nativeSheetRestriction(activeSheet.value.nativeProtection ?? undefined, 'formatCells')
  && !editComposing.value && !validationCellOpen.value && !validationPanelComposing.value && canViewWorksheetProtection(activeSheet.value, userId.value)
  && canViewProtectedRanges(activeSheet.value, selectedModelRanges(), userId.value)
  && canEditWorksheetProtection(activeSheet.value, userId.value) && canEditProtectedRanges(activeSheet.value, selectedModelRanges(), userId.value)))
const borderFormatState = ref<SheetBorderFormatState>(createSheetBorderFormatState())
const borderOptions = computed(() => sheetBorderFormatOptions(borderFormatState.value))
const borderPreset = computed(() => borderFormatState.value.type)
const standaloneBorderStates = ref(new Map<string, SheetBorderFormatState>())
const colorMemory = ref(new Map<string, SheetColorMemory>())
const colorMemoryId = computed(() => workbook.value.id ?? 'standalone:' + workbook.value.name)
const activeColorMemory = computed(() => colorMemory.value.get(colorMemoryId.value) ?? {})
const { token: inheritedSheetThemeToken } = theme.useToken()
const sheetThemeToken = computed(() => props.studio
  ? theme.getDesignToken(componentTheme.value) : inheritedSheetThemeToken.value)
const crosshairPalette = computed(() => sheetCrosshairPalette(sheetThemeToken.value,
  sheetWorkbenchTheme.value && workbenchThemeColorTokens(sheetWorkbenchTheme.value)))
const crosshairColor = computed(() => crosshairPalette.value.find(swatch => swatch.token === crosshair.value.token)?.color ?? crosshairPalette.value[0]?.color)
function rememberColor(field: SheetColorField, value: unknown, unitId = colorMemoryId.value): void {
  const previous = colorMemory.value.get(unitId) ?? {}
  const next = rememberSheetColor(previous, field, value)
  if (next !== previous) colorMemory.value.set(unitId, next)
}
watch(() => props.studio, (studio, _previous, onCleanup) => {
  if (!studio) return
  const listener = studio.events.addEvent('CommandExecuted', event => {
    if (!SHEET_FONT_FORMAT_COMMAND_IDS.includes(event.id)) return
    const action = fontFormatActionForCommand(event.id, event.params)
    const unitId = event.unitId ?? studio.activeWorkbookId
    if (action?.kind === 'color' && action.value !== null && studio.getWorkbookModel(unitId)) rememberColor(action.field, action.value, unitId)
  })
  const disposedListener = studio.events.addEvent('WorkbookDisposed', event => { colorMemory.value.delete(event.workbookId) })
  onCleanup(() => { listener.dispose(); disposedListener.dispose() })
}, { immediate: true, flush: 'sync' })
function syncBorderFormatState(): void {
  const sheet = activeSheet.value, unitId = workbook.value.id, studio = props.studio
  if (studio && !studio.isDisposed && unitId && sheet && studio.getWorkbookModel(unitId)?.sheets.some(modelSheet => modelSheet.id === sheet.id)
    && canViewWorksheetProtection(sheet, userId.value)) {
    borderFormatState.value = studio.getSheetBorderFormatState(unitId, sheet.id)
  } else borderFormatState.value = { ...(standaloneBorderStates.value.get(`${colorMemoryId.value}\0${sheet?.id ?? ''}`) ?? createSheetBorderFormatState()) }
}
watch([() => props.studio, colorMemoryId, activeSheetId], syncBorderFormatState, { immediate: true, flush: 'sync' })
watch(() => props.studio, (studio, _previous, onCleanup) => {
  if (!studio) return
  const listener = studio.events.addEvent('SheetBorderFormatStateChanged', event => {
    if (event.workbookId === workbook.value.id && event.sheetId === activeSheetId.value) borderFormatState.value = { ...event.state }
  })
  const disposed = studio.events.addEvent('WorkbookDisposed', event => {
    for (const key of standaloneBorderStates.value.keys()) if (key.startsWith(event.workbookId + '\0')) standaloneBorderStates.value.delete(key)
  })
  onCleanup(() => { listener.dispose(); disposed.dispose() })
}, { immediate: true, flush: 'sync' })
const officeFonts = inject(OfficeFontListKey, undefined)
const canFormatSelection = computed(() => !!activeSheet.value && !activeSheet.value.chartSheet && !!selectedRanges.value.length
  && canEditWorksheetProtection(activeSheet.value, userId.value) && canEditProtectedRanges(activeSheet.value, selectedModelRanges(), userId.value))
// Native XLSX protects formatting independently from entering values or formulas.
const canStyleSelection = computed(() => canFormatSelection.value
  && !nativeSheetRestriction(activeSheet.value?.nativeProtection ?? undefined, 'formatCells'))
const canInsertFormula = computed(() => workbenchActive.value && canFormatSelection.value
  && !activeSheet.value?.chartSheet && !editComposing.value && selectedDrawingRefs.value.length === 0)
const canUseFunctionCatalog = computed(() => canInsertFormula.value && !contextReadOnly.value && !embeddedTab.value && !editingKey.value
  && !existingSheetSidebarOpen.value && !functionPanelOpen.value && !validationCellOpen.value
  && !dataToolDialogs.blocked() && !dataPanelHostBlocked.value && !dataPanelOpen.value && !sortBusy.value)
const canQuickFormatSelection = computed(() => workbenchActive.value && canFormatSelection.value
  && !editingKey.value && !editComposing.value && !selectedDrawingRefs.value.length)
const workbookProtectionPermissions = computed(() => {
  const studio = props.studio, unitId = workbook.value.id
  return studio && !studio.isDisposed && unitId && studio.getWorkbookModel(unitId)
    ? studio.getWorkbookProtectionPermissions(unitId) : { createProtect: !studio, manageProtect: !studio }
})
const standaloneProtectionContext: SheetProtectionStandaloneContext = {
  workbook: () => workbook.value, userId: () => userId.value, region: () => officeRegion.value,
  nativeEditableRangeSessions: standaloneNativeEditableRangeSessions,
  commit: (candidate, owner) => {
    if (props.studio || !owner.current()) return false
    applyExternalWorkbook(toExcelWorkbookView(candidate))
    const published = workbook.value
    const current = () => !props.studio && owner.sameTarget() && workbook.value === published
    if (!current()) return false
    clearPainterSession()
    commitHistory({ prepared: true, syncSelection: false, current })
    return current()
  },
}
const workbookRevisions = computed<WorkbookRevisionRow[]>(() => {
  workbookReviewPermissionGeneration.value
  findWorkbookRevision.value
  if (!workbookReviewOpen.value || !workbenchActive.value) return []
  const studio = props.studio, unitId = workbook.value.id
  if (studio && unitId) {
    try { return listWorkbookRevisionRows(studio, unitId) } catch { return [] }
  }
  const model = applyExcelWorkbookView(createBlankWorkbook(), workbook.value, officeRegion.value)
  const broad = { startRow: 0, startCol: 0, endRow: 1_048_575, endCol: 16_383 }
  return workbookReviewRows(model, {
    canView: (sheet, range) => canViewWorksheetProtection(sheet, userId.value) && canViewProtectedRanges(sheet, [range ?? broad], userId.value),
    canEdit: (sheet, range) => canEditWorksheetProtection(sheet, userId.value) && canEditProtectedRanges(sheet, [range ?? broad], userId.value),
  })
})
watch(() => [props.studio, workbook.value.id, userId.value, workbenchActive.value], () => {
  workbookReviewOpen.value = false
  workbookReviewError.value = ''
})
watch(() => props.studio, (studio, _previous, onCleanup) => {
  if (!studio) return
  const listener = studio.events.addEvent('CommandExecuted', event => {
    if (event.id !== WORKBOOK_REVISION_COMMANDS.open || !event.unitId || event.unitId !== workbook.value.id
      || !workbenchActive.value || studio.activeWorkbookId !== event.unitId || editComposing.value || !finishEdit()) return
    try { workbookReviewOpen.value = listWorkbookRevisionRows(studio, event.unitId).length > 0 }
    catch { workbookReviewOpen.value = false }
  })
  const permission = studio.events.addEvent('ContentReadPermissionChanged', ({ unitId }) => {
    if (unitId === workbook.value.id) workbookReviewPermissionGeneration.value++
  })
  onCleanup(() => { listener.dispose(); permission.dispose() })
}, { immediate: true, flush: 'sync' })
function locateWorkbookRevision(row: WorkbookRevisionRow, side: 'destination' | 'source') {
  if (!workbenchActive.value || !workbookReviewOpen.value || editingKey.value || editComposing.value
    || sparklineRangeCanvas.value || chartPicking.value || linkPicking.value || pivotRangePreviewActive.value) return
  const studio = props.studio, unitId = workbook.value.id, actor = userId.value
  const permission = workbookReviewPermissionGeneration.value
  const lookup = () => {
    if (!workbookReviewOpen.value || !workbenchActive.value || studio !== props.studio || unitId !== workbook.value.id
      || userId.value !== actor || permission !== workbookReviewPermissionGeneration.value) return
    const current = workbookRevisions.value.find(entry => entry.logId === row.logId && entry.revisionId === row.revisionId)
    return current && workbookRevisionLocation(current, side)
  }
  const location = workbookRevisionLocation(row, side)
  if (!location) return
  const { sheetId, range } = location
  const current = () => {
    const next = lookup()
    return next?.sheetId === sheetId && next.range.startRow === range.startRow && next.range.startCol === range.startCol
      && next.range.endRow === range.endRow && next.range.endCol === range.endCol
  }
  workbookReviewError.value = ''
  if (current() && revealWorkbookRange(sheetId, range, current, !!row.rowColumn)) workbookReviewOpen.value = false
  else if (workbookReviewOpen.value) workbookReviewError.value = '无法定位此修订，请确认工作表、区域和查看权限。'
}
watch(workbookReviewOpen, () => { workbookReviewError.value = '' })
function reviewWorkbookRevision(row: WorkbookRevisionRow, action: WorkbookRevisionAction) {
  workbookReviewError.value = ''
  const studio = props.studio, unitId = workbook.value.id
  try {
    if (!workbenchActive.value || !workbookReviewOpen.value) return
    if (studio && unitId) {
      studio.executeCommandSync(WORKBOOK_REVISION_COMMANDS.decide, { unitId, logId: row.logId,
        revisionId: row.revisionId, action, expectedRevision: studio.getWorkbookRevision(unitId) })
      return
    }
    const original = workbook.value
    const actor = userId.value
    const model = applyExcelWorkbookView(createBlankWorkbook(), original, officeRegion.value)
    const entry = workbookRevisions.value.find(item => item.logId === row.logId && item.revisionId === row.revisionId)
    if (!entry) return
    const candidate = cloneModel(model)
    applyWorkbookRevision(candidate, model, entry, action, actor, officeRegion.value)
    assertNativeWorkbookChanges(model, candidate, false, nativeRangeAccess())
    const sameTarget = () => !props.studio && workbookReviewOpen.value && workbenchActive.value && userId.value === actor
    const committed = standaloneProtectionContext.commit(candidate, { current: () => sameTarget() && workbook.value === original, sameTarget })
    if (committed && action === 'reject' && workbook.value.calculationMode !== 'manual') {
      standaloneFormulas.invalidate(standaloneInputGeneration)
      void nextTick().then(() => standaloneFormulas.request()).catch(error => {
        if (sameTarget()) workbookReviewError.value = error instanceof Error ? error.message : '公式计算未能完成。'
      })
    }
  } catch (error) { workbookReviewError.value = error instanceof Error ? error.message : '修订裁决失败。' }
}
const canCreateRangeProtection = computed(() => {
  const sheet = activeSheet.value
  if (props.studio && !workbook.value.id || !sheet || !canQuickFormatSelection.value || !workbookProtectionPermissions.value.createProtect) return false
  try { if (props.studio) props.studio.assertCanCreateProtection(workbook.value.id!, sheet.id); assertProtectionRangesAvailable(sheet, selectedModelRanges()); return true } catch { return false }
})
const canOpenNativeProtection = computed(() => !!activeSheet.value && workbenchActive.value && !contextReadOnly.value && !editComposing.value && !printPending.value)
const canOpenNativeEditableRanges = computed(() => canOpenNativeProtection.value && !activeSheet.value?.chartSheet
  && (workbookProtectionPermissions.value.createProtect || workbookProtectionPermissions.value.manageProtect))
const canStartRangeTheme = computed(() => canQuickFormatSelection.value && !rangeThemePending.value
  && !cellShiftPending.value)
const canQuickFormatWorksheet = computed(() => workbenchActive.value && !!activeSheet.value
  && canEditWorksheetProtection(activeSheet.value, userId.value)
  && !editingKey.value && !editComposing.value && !selectedDrawingRefs.value.length)
// Table host watchers read blocked state synchronously during setup; initialize its painter dependency first.
const { painterActive, painterUnavailable, formatPainterCanvas, painterRequest, painterError,
  runFormatPainterCommand, cancelFormatPainter, clearPainterSession, finishFormatPainterSelection,
  confirmPainter, cancelPainterConfirmation, afterPainterClose } = useSheetFormatPainter({
  rangeTask: sheetRangeTask,
  studio: () => props.studio, workbook: () => workbook.value, sheetId: () => activeSheetId.value,
  ranges: selectedModelRanges, userId: () => userId.value, region: () => officeRegion.value,
  active: () => workbenchActive.value,
  editing: () => Boolean(editingKey.value) || editComposing.value,
  canStart: () => {
    const sheet = activeSheet.value, source = selectedModelRanges().at(-1)
    return !contextReadOnly.value && (!props.studio || props.studio.focusedWorkbenchUnitId === workbook.value.id)
      && !!sheet && !sheet.chartSheet && !nativeSheetRestriction(sheet.nativeProtection ?? undefined, 'formatCells')
      && !!source && canEditWorksheetProtection(sheet, userId.value) && canEditProtectedRanges(sheet, [source], userId.value)
  },
  hasObjectSelection: () => selectedDrawingRefs.value.length > 0 || Boolean(focusedChart.value || selectedImageId.value || slicerControls.value.some(({ model }) => model.id === selectedSlicerId.value)),
  prepareView: prepareAxisWorkbookView, readWorkbookView: readStudioWorkbookView, applyView: applyCommandWorkbook,
  prepareManualWorkerView: (candidate, previous, check) => {
    // The Worker already returned author cells. Keep them as the source while
    // preparing row and drawing geometry, then project the detached view once.
    refreshWorkbookAutoRowHeights(candidate, previous, { measure: measureSpreadsheetText, region: officeRegion.value, userId: userId.value })
    reconcileWorkbookDrawingStates(previous, candidate)
    return toExcelWorkbookViewAsync(candidate, { check })
  },
  selection: ranges => {
    const next = ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol }))
    selectedRanges.value = next
    const anchor = activeSheet.value ? parseSheetAddress(selectedKey.value, activeSheet.value)?.anchor : undefined
    const [column, row] = splitKey(anchor ?? '')
    if (!anchor || !containsCell(next, row - 1, column)) {
      const last = next.at(-1)
      if (last) selectedKey.value = `${columnName(last.startColumn)}${last.startRow + 1}`
    }
    selectionAnchor.value = selectedKey.value
    syncApiSelection()
  },
  changed: (_recalculate, options) => { commitHistory({ ...options, prepared: true }) },
  focus: () => { if (!editingKey.value && !mergeRequest.value && !axisSizePending.value && !rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus() },
  notify: message => emit('notify', { type: 'error', message }),
})
watch([() => props.studio, () => workbook.value.id, activeSheetId, userId, freehandEditable], () => {
  freehandTool.value = 'select'
}, { flush: 'sync' })
const tableHostBlocked = computed(() => editComposing.value || !!selectedDrawingRefs.value.length
  || !!mergeRequest.value || !!painterRequest.value || !!axisSizePending.value || !!rangeThemePending.value
  || !!cellShiftPending.value || imageUiOpen.value || (!!watermarkUi.pending.value || printPending.value || shapeUiOpen.value) || chartModalOpen.value || chartEditorOpen.value
  || functionPanelOpen.value || hyperlinkDialogOpen.value || !!renameSheetId.value
  || customNumberFormatOpen.value || validationPanelOpen.value || conditionalFormattingOpen.value || validationCellOpen.value
  || nativeProtectionOpen.value || !!nativeEditableDialog.value || protectionPanelOpen.value || !!worksheetProtectionSheetId.value || sparklinePanelOpen.value
  || pivotPanelOpen.value || pivotChartPanelOpen.value || pivotTableInsertOpen.value || slicerPanelOpen.value || dataPanelOpen.value || outlineUiOpen.value)
const { open: tableSelectorOpen, error: tableSelectorError, draft: tableSelectorDraft, validation: tableSelectorValidation,
  auxiliary: tableAuxiliary, auxiliaryError: tableAuxiliaryError, openAuxiliary: openTableAuxiliary, closeAuxiliary: closeTableAuxiliary,
  picking: tableSelectorPicking, rangeCanvas: tableSelectorRangeCanvas, pickRange: pickTableRange, updateDraft: updateTableDraft,
  beginPick: beginTableRangePick, stopPick: stopTableRangePick,
  canSubmit: canSubmitTable, openSelector: openTableSelector, confirm: confirmTableSelector,
  cancel: cancelTableSelector, afterClose: afterTableSelectorClose } = useSheetTableWorkbench({
  state: () => ({ studio: props.studio, unitId: workbook.value.id, sheetId: activeSheetId.value,
    active: workbenchActive.value, blocked: tableHostBlocked.value || !!editingKey.value, userId: userId.value, ranges: selectedModelRanges() }),
  refresh: (studio, unitId) => {
    const model = studio.getWorkbookModel(unitId)
    if (model && props.studio === studio && workbook.value.id === unitId) applyExternalWorkbook(readStudioWorkbookView(model))
  },
  canRestoreFocus: () => !tableHostBlocked.value && !editingKey.value,
  focus: () => spreadsheetCanvas.value?.focus(),
})
function pickWorkbenchRange(owner: string, range: GridRange, append = false): void {
  if (chartPicking.value) chartPicker.pick(owner, range)
  else if (linkPicking.value) linkPicker.pick(owner, range)
  else if (pivotTableSourceRequest.value) pivotTableSourceUi.pick(owner, range)
  else if (pivotTableRangePicking.value) pivotChartUi.pickRange(owner, range)
  else if (tableSelectorOpen.value) pickTableRange(owner, range)
  else if (sparklineRangeCanvas.value) sparklinePanel.value?.pickRange(owner, range, append)
  else if (conditionalRangePickerActive.value) conditionalFormattingPanel.value?.pickRange(owner, range, append)
  else pickFormulaReference(owner, range)
}
const canCreateTable = computed(() => !!props.studio && !!workbook.value.id && workbenchActive.value
  && canFormatSelection.value && !tableHostBlocked.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value)
const conditionalFormattingSelectionRanges = computed(selectedModelRanges)
const quickConditionalSelection = computed(() => {
  const sheet = activeSheet.value
  return sheet && quickConditionalFormatSelection(sheet.conditionalFormats ?? [], conditionalFormattingSelectionRanges.value, parseCellKey(selectedKey.value),
    ranges => canViewProtectedRanges(sheet, ranges, userId.value) && canEditProtectedRanges(sheet, ranges, userId.value))
})
const conditionalFormattingHostBlocked = computed(() => !!editingKey.value || editComposing.value || !!selectedDrawingRefs.value.length
  || !!mergeRequest.value || !!painterRequest.value || !!axisSizePending.value || !!rangeThemePending.value || !!cellShiftPending.value
  || imageUiOpen.value || (!!watermarkUi.pending.value || printPending.value || shapeUiOpen.value) || chartModalOpen.value || chartEditorOpen.value || tableSelectorOpen.value || functionPanelOpen.value
  || hyperlinkDialogOpen.value || !!renameSheetId.value || customNumberFormatOpen.value || validationPanelOpen.value
  || nativeProtectionOpen.value || !!nativeEditableDialog.value || protectionPanelOpen.value || !!worksheetProtectionSheetId.value || sparklinePanelOpen.value || pivotPanelOpen.value
  || pivotChartPanelOpen.value || pivotTableInsertOpen.value || slicerPanelOpen.value || dataPanelOpen.value || outlineUiOpen.value || validationCellOpen.value)
const canUseConditionalFormattingSelection = computed(() => {
  const sheet = activeSheet.value
  return !!sheet && !embeddedTab.value && !conditionalRangePickerActive.value && canQuickFormatSelection.value && canStyleSelection.value && !conditionalFormattingHostBlocked.value
    && canViewWorksheetProtection(sheet, userId.value) && canViewProtectedRanges(sheet, conditionalFormattingSelectionRanges.value, userId.value)
})
const { context: conditionalFormattingContext, disabled: conditionalFormattingDisabled, canCreate: canCreateConditionalFormat,
  previewRanges: conditionalFormattingPreview, openPanel: openConditionalFormattingOwner,
  receiveView: receiveConditionalFormattingView } = useSheetConditionalFormattingWorkbench({
  open: conditionalFormattingOpen,
  state: () => ({ studio: props.studio, model: workbook.value, sheet: activeSheet.value, sheetId: activeSheetId.value,
    userId: userId.value, active: workbenchActive.value, blocked: conditionalFormattingHostBlocked.value,
    inputSessionId: editSession.value?.sessionId, ranges: conditionalFormattingSelectionRanges.value,
    defaultRange: conditionalFormattingSelectionRanges.value.map(range => formatValidationRange(range)).join(';') || selectedKey.value }),
  refresh: (studio, unitId, current) => {
    const model = studio.getWorkbookModel(unitId)
    if (!model || !current()) return
    applyExternalWorkbook(readStudioWorkbookView(model))
    if (current()) commitHistory({ prepared: true, syncSelection: false, current })
  },
  applyStandalone: (rules, current, expectEcho) => {
    const candidate = cloneWorkbook(workbook.value), sheet = candidate.sheets.find(item => item.id === activeSheetId.value)
    if (!sheet || !current()) throw new Error('条件格式目标已切换，请重新打开面板后编辑。')
    const changed = applySheetConditionalFormatsCommand(sheet, rules, userId.value).changed
    if (!current()) throw new Error('条件格式目标已切换，请重新打开面板后编辑。')
    if (changed) {
      workbook.value = candidate
      const published = workbook.value
      commitHistory({ current: () => current() && workbook.value === published, onSnapshot: expectEcho })
    }
    return changed
  },
  canRestoreFocus: () => !conditionalFormattingHostBlocked.value,
  focus: () => spreadsheetCanvas.value?.focus(),
})
const validationFeedbackHostBlocked = computed(() => !!selectedDrawingRefs.value.length
  || !!mergeRequest.value || !!painterRequest.value || !!axisSizePending.value || !!rangeThemePending.value || !!cellShiftPending.value
  || imageUiOpen.value || (!!watermarkUi.pending.value || printPending.value || shapeUiOpen.value) || chartModalOpen.value || chartEditorOpen.value || tableSelectorOpen.value || functionPanelOpen.value
  || hyperlinkDialogOpen.value || !!renameSheetId.value || customNumberFormatOpen.value || validationPanelOpen.value || conditionalFormattingOpen.value
  || nativeProtectionOpen.value || !!nativeEditableDialog.value || protectionPanelOpen.value || !!worksheetProtectionSheetId.value || sparklinePanelOpen.value || pivotPanelOpen.value
  || pivotChartPanelOpen.value || pivotTableInsertOpen.value || slicerPanelOpen.value || dataPanelOpen.value || outlineUiOpen.value)
const validationCellHostBlocked = computed(() => editComposing.value || validationFeedbackHostBlocked.value)
const { read: validationFeedback, readTagOptions: validationTagOptions } = useSheetValidationFeedback(() => ({ studio: props.studio, model: workbook.value,
  sheetId: activeSheetId.value, userId: userId.value, region: officeRegion.value, active: workbenchActive.value,
  blocked: validationFeedbackHostBlocked.value || validationCellOpen.value }), readWorkbookModel)
const { entry: validationCellEntry, popup: validationCellPopup, open: validationCellOwnerOpen,
  receiveView: receiveValidationCellView } = useSheetValidationCell({
  readModel: readWorkbookModel,
  state: () => ({ studio: props.studio, model: workbook.value, sheetId: activeSheetId.value, key: editingKey.value ?? selectedKey.value,
    userId: userId.value, active: workbenchActive.value, blocked: validationCellHostBlocked.value, inputSession: editSession.value,
    region: officeRegion.value, currentYear: new Date().getFullYear(), inputOwner: ribbonEditorOwner }),
  refresh: (studio, unitId, current) => {
    const model = studio.getWorkbookModel(unitId)
    if (!model || !current()) return
    applyExternalWorkbook(readStudioWorkbookView(model))
    if (current()) commitHistory({ prepared: true, syncSelection: false, current })
  },
  applyStandalone: async (plan, _model, current, expectEcho) => {
    if (!plan.result.accepted || !plan.result.changed || !plan.cell) return cloneModel(plan.result)
    if (!current()) throw new Error('选择控件的目标已切换，请重新打开。')
    const previous = workbook.value, candidate = cloneWorkbook(previous), target = candidate.sheets.find(sheet => sheet.id === activeSheetId.value)
    if (!target) throw new Error('选择控件的目标工作表已关闭。')
    const key = `${columnName(plan.position.column)}${plan.position.row + 1}`
    target.cells[key] = toExcelCellView(plan.cell)
    const next = await prepareAxisWorkbookView(candidate, previous)
    if (!current()) throw new Error('选择控件的目标已切换，请重新打开。')
    applyCommandWorkbook(next)
    const published = workbook.value
    commitHistory({ prepared: true, current: () => current() && workbook.value === published, onSnapshot: expectEcho })
    return cloneModel(plan.result)
  },
  endEditing: sessionId => { if (editSession.value?.sessionId === sessionId) cancelEdit() },
  reveal: key => { if (!spreadsheetCanvas.value) return false; spreadsheetCanvas.value.ensureVisible(key); return true },
  openRule: ruleId => openDataValidationPanel(undefined, ruleId),
  canRestoreFocus: () => !validationCellHostBlocked.value && (typeof document === 'undefined' || document.activeElement === document.body
    || spreadsheetCanvas.value?.$el instanceof HTMLElement && spreadsheetCanvas.value.$el.contains(document.activeElement)),
  focus: session => { if (session) restoreCellInputFocus(session); else spreadsheetCanvas.value?.focus() },
})
watch(validationCellOwnerOpen, value => { validationCellOpen.value = value }, { immediate: true, flush: 'sync' })
const { entryAt: validationCheckboxAt, error: validationCheckboxError, clearError: clearValidationCheckboxError } = useSheetValidationCheckbox({
  readModel: readWorkbookModel,
  state: () => ({ studio: props.studio, model: workbook.value, sheetId: activeSheetId.value, userId: userId.value,
    active: workbenchActive.value, blocked: validationCellHostBlocked.value || validationCellOpen.value || !!editingKey.value,
    inputSession: editSession.value, region: officeRegion.value, currentYear: new Date().getFullYear(), inputOwner: ribbonEditorOwner }),
  refresh: (studio, unitId, current) => {
    const model = studio.getWorkbookModel(unitId)
    if (!model || !current()) return
    applyExternalWorkbook(readStudioWorkbookView(model))
    if (current()) commitHistory({ prepared: true, syncSelection: false, current })
  },
  applyStandalone: async (plan, _model, current, published) => {
    if (!plan.result.accepted || !plan.result.changed || !plan.cell) return cloneModel(plan.result)
    if (!current()) throw new Error('复选框目标已切换，请重新操作。')
    const studio = props.studio, unitId = workbook.value.id, sheetId = activeSheetId.value, user = userId.value
    const previous = workbook.value, candidate = cloneWorkbook(previous), target = candidate.sheets.find(sheet => sheet.id === sheetId)
    if (!target) throw new Error('复选框目标工作表已关闭。')
    target.cells[`${columnName(plan.position.column)}${plan.position.row + 1}`] = toExcelCellView(plan.cell)
    const next = await prepareAxisWorkbookView(candidate, previous)
    if (!current()) throw new Error('复选框目标已切换，请重新操作。')
    applyCommandWorkbook(next)
    const snapshot = workbook.value
    published(snapshot)
    commitHistory({ prepared: true, syncSelection: false, current: () => props.studio === studio && workbook.value === snapshot
      && workbook.value.id === unitId && activeSheetId.value === sheetId && userId.value === user && workbenchActive.value })
    return cloneModel(plan.result)
  },
  canRestoreFocus: () => !validationCellHostBlocked.value && !validationCellOpen.value && !editingKey.value,
  focus: () => spreadsheetCanvas.value?.focus(),
})
const dataValidationPanelHostBlocked = computed(() => dataToolDialogs.blocked() || editComposing.value || !!selectedDrawingRefs.value.length
  || !!mergeRequest.value || !!painterRequest.value || !!axisSizePending.value || !!rangeThemePending.value || !!cellShiftPending.value
  || imageUiOpen.value || (!!watermarkUi.pending.value || printPending.value || shapeUiOpen.value) || chartModalOpen.value || chartEditorOpen.value || tableSelectorOpen.value || functionPanelOpen.value
  || hyperlinkDialogOpen.value || !!renameSheetId.value || customNumberFormatOpen.value || conditionalFormattingOpen.value || validationCellOpen.value
  || nativeProtectionOpen.value || !!nativeEditableDialog.value || protectionPanelOpen.value || !!worksheetProtectionSheetId.value || sparklinePanelOpen.value || pivotPanelOpen.value
  || pivotChartPanelOpen.value || pivotTableInsertOpen.value || slicerPanelOpen.value || dataPanelOpen.value || outlineUiOpen.value)
const { context: dataValidationPanelContext, openPanel: openDataValidationOwner } = useSheetDataValidationWorkbench({
  open: validationPanelOpen,
  state: () => ({ studio: props.studio, model: workbook.value, sheetId: activeSheetId.value, userId: userId.value,
    active: workbenchActive.value, blocked: dataValidationPanelHostBlocked.value, inputSessionId: editSession.value?.sessionId,
    inputOwner: ribbonEditorOwner, ranges: selectedModelRanges(), defaultRange: validationPanelRange.value }),
  refresh: (studio, unitId, current) => {
    const model = studio.getWorkbookModel(unitId)
    if (!model || !current()) return
    applyExternalWorkbook(readStudioWorkbookView(model))
    if (current()) commitHistory({ prepared: true, syncSelection: false, current })
  },
  canRestoreFocus: () => !dataValidationPanelHostBlocked.value && !editingKey.value,
  focus: () => spreadsheetCanvas.value?.focus(),
})
watch(() => dataValidationPanelContext.value?.composing, value => { validationPanelComposing.value = value === true }, { immediate: true, flush: 'sync' })
const { apply: submitQuickDataValidation, busy: quickDataValidationBusy, progress: quickDataValidationProgress, cancel: cancelQuickDataValidation } = useSheetQuickValidationWorkbench({
  state: () => ({ studio: props.studio, unitId: workbook.value.id, sheetId: activeSheetId.value, userId: userId.value,
    active: workbenchActive.value, blocked: dataValidationPanelHostBlocked.value, ranges: selectedModelRanges() }),
  translator: () => createRibbonTranslator(officeLocale.value, 'sheet'),
  owner: () => validationPanelOpen.value ? dataValidationPanelContext.value : undefined,
  refresh: refreshValidationView, openRule: ruleId => openDataValidationPanel(undefined, ruleId),
  notify: message => emit('notify', { type: 'error', message }),
})
const sortFilterHostBlocked = computed(() => !workbenchActive.value || !activeSheet.value || editComposing.value
  || selectedDrawingRefs.value.length > 0 || !!mergeRequest.value || !!painterRequest.value
  || !!axisSizePending.value || !!rangeThemePending.value || !!cellShiftPending.value
  || imageUiOpen.value || (!!watermarkUi.pending.value || printPending.value || shapeUiOpen.value) || chartModalOpen.value || chartEditorOpen.value || tableSelectorOpen.value || functionPanelOpen.value
  || hyperlinkDialogOpen.value || !!renameSheetId.value || customNumberFormatOpen.value || validationPanelOpen.value
  || conditionalFormattingOpen.value || validationCellOpen.value || nativeProtectionOpen.value || !!nativeEditableDialog.value || protectionPanelOpen.value || !!worksheetProtectionSheetId.value
  || sparklinePanelOpen.value || pivotPanelOpen.value || pivotChartPanelOpen.value || pivotTableInsertOpen.value || slicerPanelOpen.value || outlineUiOpen.value)
const dataPanelHostBlocked = computed(() => sortFilterHostBlocked.value || !!editingKey.value)
const { canUseDataRange, canSort: canSortDataRange, filterToolbar, panelEditable: dataPanelEditable, openDataPanel,
  quickSortRequest, quickSortEditable, chooseQuickSortRange,
  selectDataPanelSortRange, assertDataPanelCurrent, receiveDataPanelChange, sortSelection, runAutoFilterCommand, cancelSort } = useSheetSortFilterWorkbench({
  selectAllStandalone: options => {
    const sheet = activeSheet.value
    if (!sheet || sheet.chartSheet || !selectedRanges.value.length) return false
    const primary = parseCellKey(selectedKey.value)
    if (!primary) return false
    const activeIndex = Math.max(0, Math.min(selectedRanges.value.length - 1, activeSelectionIndex.value < 0 ? selectedRanges.value.length - 1 : activeSelectionIndex.value))
    const source = selectedRanges.value[activeIndex]!
    const current = {
      range: { startRow: source.startRow, endRow: source.endRow, startCol: source.startColumn, endCol: source.endColumn,
        ...(source.rangeType === undefined ? {} : { rangeType: source.rangeType }) },
      primary: { row: primary.row, column: primary.col },
    }
    const mergedRanges = (sheet.merges ?? []).flatMap(value => {
      const parsed = parseSheetAddress(value, sheet)?.range
      return parsed ? [{ startRow: parsed.startRow, endRow: parsed.endRow, startCol: parsed.startColumn, endCol: parsed.endColumn }] : []
    })
    const cells: Record<string, { row: number; col: number; value: ExcelCell['value']; richText?: ExcelCell['richText'] }> = {}
    for (const [key, cell] of Object.entries(sheet.cells ?? {})) {
      const pos = parseCellKey(key)
      if (pos) cells[`${pos.row}:${pos.col}`] = { row: pos.row, col: pos.col, value: cell.value ?? null, ...(cell.richText ? { richText: cell.richText } : {}) }
    }
    const adapter = { id: sheet.id, rowCount: sheet.rowCount, columnCount: sheet.columnCount, cells, mergedRanges } as unknown as Parameters<typeof nextSheetSelectAll>[0]
    const next = nextSheetSelectAll(adapter, workbook.value.tables ?? [], current, selectedRanges.value.length === 1 ? standaloneSelectAllCycle : undefined, options)
    if (!next) return true
    const target = next.last.range
    if (!nativeSelectionAllowed([{ startRow: target.startRow, endRow: target.endRow, startColumn: target.startCol, endColumn: target.endCol }])) return true
    standaloneSelectAllCycle = { initial: next.initial, last: { range: target, primary: { ...next.last.primary } } }
    selectedRanges.value = [{ startRow: target.startRow, endRow: target.endRow, startColumn: target.startCol, endColumn: target.endCol,
      ...(target.rangeType === undefined ? {} : { rangeType: target.rangeType }) }]
    selectedKey.value = `${columnName(next.last.primary.column)}${next.last.primary.row + 1}`
    selectionAnchor.value = selectedKey.value
    activeSelectionIndex.value = 0
    return true
  },
  state: () => {
    const primary = parseCellKey(selectedKey.value)
    return { studio: props.studio, unitId: workbook.value.id, sheetId: activeSheetId.value, userId: userId.value,
      active: workbenchActive.value, blocked: dataToolDialogs.blocked() || dataPanelHostBlocked.value, ranges: selectedModelRanges(),
      primary: primary ? { row: primary.row, column: primary.col } : undefined }
  },
  open: dataPanelOpen, mode: dataPanelMode, sourceRange: dataPanelRange, sourcePrimary: dataPanelPrimary, tableId: dataPanelTableId,
  busy: sortBusy, progress: sortProgress,
  refresh: (studio, unitId, current) => {
    const model = studio.getWorkbookModel(unitId)
    if (model && current()) applyExternalWorkbook(readStudioWorkbookView(model))
    if (current()) commitHistory({ prepared: true, syncSelection: false, current })
  },
  focus: () => spreadsheetCanvas.value?.focus(), notify: (type, message) => emit('notify', { type, message }),
})
const sheetContextSort = computed(() => {
  const studio = props.studio, unitId = workbook.value.id
  if (!studio || !unitId || activeSheet.value?.chartSheet) return undefined
  return { disabled: !canUseDataRange.value, currentDisabled: !canSortDataRange.value,
    ascendingLocked: studio.getCommandDisabledReasons('sheet.command.sort-ascending', unitId).length > 0,
    descendingLocked: studio.getCommandDisabledReasons('sheet.command.sort-descending', unitId).length > 0,
    customLocked: studio.getCommandDisabledReasons('sheet.operation.open-data-panel', unitId).length > 0 }
})
const textImportUi = useSheetTextImport({
  state: () => ({ studio: props.studio, unitId: workbook.value.id, sheetId: activeSheetId.value, userId: userId.value,
    active: workbenchActive.value, blocked: dataToolDialogs.blocked('textImport') || dataPanelHostBlocked.value || dataPanelOpen.value || !!quickSortRequest.value,
    ranges: selectedModelRanges() }),
  refresh: (studio, unitId, current) => {
    const model = studio.getWorkbookModel(unitId)
    if (model && current()) applyExternalWorkbook(readStudioWorkbookView(model))
    if (current()) commitHistory({ prepared: true, syncSelection: false, current })
  },
  focus: () => spreadsheetCanvas.value?.focus(), notify: message => emit('notify', { type: 'error', message }),
})
const xmlImportUi = useSheetXmlImport({
  state: () => ({ studio: props.studio, unitId: workbook.value.id, sheetId: activeSheetId.value, userId: userId.value,
    active: workbenchActive.value, blocked: dataToolDialogs.blocked('xmlImport') || dataPanelHostBlocked.value || dataPanelOpen.value || !!quickSortRequest.value,
    ranges: selectedModelRanges() }),
  refresh: (studio, unitId, current) => {
    const model = studio.getWorkbookModel(unitId)
    if (model && current()) applyExternalWorkbook(readStudioWorkbookView(model))
    if (current()) commitHistory({ prepared: true, syncSelection: false, current })
  },
  focus: () => spreadsheetCanvas.value?.focus(), notify: message => emit('notify', { type: 'error', message }),
})
const externalLinksUi = useSheetExternalLinks({
  studio: () => props.studio, view: () => workbook.value, userId: () => userId.value, region: () => officeRegion.value,
  sheetId: () => activeSheetId.value, active: () => workbenchActive.value,
  startupReady: () => !editingKey.value,
  allowed: () => !props.studio?.isReadOnly && !!activeSheet.value && canEditWorksheetProtection(activeSheet.value, userId.value) && workbookStructureEditable.value
    && !editComposing.value && !dataToolDialogs.blocked('externalLinks') && !dataPanelHostBlocked.value && !dataPanelOpen.value && !quickSortRequest.value,
  finishEdit,
  refresh: (model, owner) => {
    applyExternalWorkbook(readStudioWorkbookView(model, owner))
    commitHistory({ prepared: true, syncSelection: false })
  },
  publishStandalone: async (model, recalculate, current, signal) => {
    const next = toExcelWorkbookView(model)
    next.id = workbook.value.id
    const candidate = recalculate ? await prepareFormulaWorkbookView(next, true, current, signal) : next
    current()
    applyCommandWorkbook(candidate)
    commitHistory({ formulasPrepared: true, syncSelection: false })
  },
})
const textToColumnsUi = useSheetTextToColumns({
  state: () => ({ studio: props.studio, unitId: workbook.value.id, sheetId: activeSheetId.value, userId: userId.value,
    active: workbenchActive.value, blocked: dataToolDialogs.blocked('textToColumns') || dataPanelHostBlocked.value || dataPanelOpen.value || !!quickSortRequest.value,
    ranges: selectedModelRanges() }),
  refresh: (studio, unitId, current) => {
    const model = studio.getWorkbookModel(unitId)
    if (model && current()) applyExternalWorkbook(readStudioWorkbookView(model))
    if (current()) commitHistory({ prepared: true, syncSelection: false, current })
  },
  focus: () => spreadsheetCanvas.value?.focus(), notify: message => emit('notify', { type: 'error', message }),
})
let filterPanelEditor: ReturnType<typeof registerSheetFilterPanelEditor> | undefined
const removeDuplicatesUi = useSheetRemoveDuplicates({
  state: () => ({ studio: props.studio, unitId: workbook.value.id, sheetId: activeSheetId.value, userId: userId.value,
    active: workbenchActive.value, blocked: dataToolDialogs.blocked('removeDuplicates') || dataPanelHostBlocked.value || dataPanelOpen.value || !!quickSortRequest.value,
    ranges: selectedModelRanges() }),
  refresh: (studio, unitId, current) => {
    const model = studio.getWorkbookModel(unitId)
    if (model && current()) applyExternalWorkbook(readStudioWorkbookView(model))
    if (current()) commitHistory({ prepared: true, syncSelection: false, current })
  },
  focus: () => spreadsheetCanvas.value?.focus(), notify: (message, success) => emit('notify', { type: success ? 'success' : 'error', message }),
})
const goalSeekUi = useSheetGoalSeek({
  state: () => ({ studio: props.studio, unitId: workbook.value.id, sheetId: activeSheetId.value, userId: userId.value,
    active: workbenchActive.value, blocked: dataToolDialogs.blocked('goalSeek') || dataPanelHostBlocked.value || dataPanelOpen.value || !!quickSortRequest.value,
    ranges: selectedModelRanges() }),
  refresh: (studio, unitId, current) => {
    const model = studio.getWorkbookModel(unitId)
    if (model && current()) applyExternalWorkbook(readStudioWorkbookView(model))
    if (current()) commitHistory({ prepared: true, syncSelection: false, current })
  },
  focus: () => spreadsheetCanvas.value?.focus(), notify: (message, success) => emit('notify', { type: success ? 'success' : 'error', message }),
})
const solverUi = useSheetSolver({
  state: () => ({ studio: props.studio, unitId: workbook.value.id, sheetId: activeSheetId.value, userId: userId.value,
    active: workbenchActive.value, blocked: dataToolDialogs.blocked('solver') || dataPanelHostBlocked.value || dataPanelOpen.value || !!quickSortRequest.value,
    ranges: selectedModelRanges() }),
  refresh: (studio, unitId, current) => {
    const model = studio.getWorkbookModel(unitId)
    if (model && current()) applyExternalWorkbook(readStudioWorkbookView(model))
    if (current()) commitHistory({ prepared: true, syncSelection: false, current })
  },
  focus: () => spreadsheetCanvas.value?.focus(), notify: (message, success) => emit('notify', { type: success ? 'success' : 'error', message }),
})
const legacyQueryUi = useSheetLegacyQueries({
  state: () => ({ studio: props.studio, unitId: workbook.value.id, sheetId: activeSheetId.value, userId: userId.value }),
  allowed: () => !dataPanelHostBlocked.value && !dataPanelOpen.value && !quickSortRequest.value && !dataToolDialogs.blocked('legacyQuery'),
  refresh: (studio, unitId) => {
    const model = studio.getWorkbookModel(unitId)
    if (model) { applyExternalWorkbook(readStudioWorkbookView(model)); commitHistory({ prepared: true, syncSelection: false }) }
  },
})
dataToolDialogs.bind('legacyQuery', legacyQueryUi.request)
dataToolDialogs.bind('textImport', textImportUi.request)
dataToolDialogs.bind('xmlImport', xmlImportUi.request)
dataToolDialogs.bind('externalLinks', externalLinksUi.open)
dataToolDialogs.bind('textToColumns', textToColumnsUi.request)
dataToolDialogs.bind('removeDuplicates', removeDuplicatesUi.request)
dataToolDialogs.bind('goalSeek', goalSeekUi.request)
dataToolDialogs.bind('solver', solverUi.request)
watch([() => props.studio, () => workbook.value.id], ([studio, unitId], _previous, onCleanup) => {
  filterPanelEditor = undefined
  if (!studio || !unitId || !studio.getWorkbookModel(unitId)) return
  const editor = registerSheetFilterPanelEditor(studio, unitId, {
    open: target => {
      if (dataToolDialogs.blocked() || target.unitId !== workbook.value.id || target.sheetId !== activeSheetId.value || sortFilterHostBlocked.value || !finishEdit()) return false
      if (dataToolDialogs.blocked() || props.studio !== studio || target.unitId !== workbook.value.id || target.sheetId !== activeSheetId.value || dataPanelHostBlocked.value
        || studio.currentUserId !== target.userId || studio.editor.history.captureSavepoint(unitId).generation !== target.historyGeneration) return false
      dataPanelColumn.value = target.column
      return openDataPanel('filter', target.column, target.tableId)
    },
    close: () => { if (!dataPanelOpen.value || dataPanelMode.value !== 'filter') return false; dataPanelOpen.value = false; return true },
    release: () => { dataPanelOpen.value = false; dataPanelColumn.value = undefined; dataPanelTableId.value = undefined },
  })
  filterPanelEditor = editor
  onCleanup(() => { editor.dispose(); if (filterPanelEditor === editor) filterPanelEditor = undefined })
}, { immediate: true, flush: 'sync' })
function openColumnFilter(column: number): void {
  try {
    if (!finishEdit() || !filterPanelEditor) return
    filterPanelEditor.execute(SHEET_FILTER_PANEL_COMMANDS.open, { sheetId: activeSheetId.value, col: column })
  } catch (error) { emit('notify', { type: 'error', message: error instanceof Error ? error.message : '无法打开筛选面板。' }) }
}
function openTableColumnFilter(tableId: string, column: number, row: number): void {
  try {
    if (!finishEdit() || !filterPanelEditor) return
    filterPanelEditor.execute(SHEET_FILTER_PANEL_COMMANDS.openTable, { sheetId: activeSheetId.value, tableId, row, col: column })
  } catch (error) { emit('notify', { type: 'error', message: error instanceof Error ? error.message : '无法打开表格筛选面板。' }) }
}
const calculationOptions = useSheetCalculationOptions({
  studio: () => props.studio, workbook: () => workbook.value, viewGeneration: () => standaloneInputGeneration,
  active: () => workbenchActive.value && !embeddedTab.value, userId: () => userId.value,
  finishEdit: () => !editComposing.value && !printPending.value && finishEdit(),
  changed: (view, published) => {
    if (published) applyExternalWorkbook(view)
    else workbook.value = view
    commitHistory({ prepared: true, formulasPrepared: published, syncSelection: false })
  },
  focus: () => spreadsheetCanvas.value?.focus(),
})
let functionEditor: ReturnType<typeof registerSheetFunctionEditor> | undefined
watch([() => props.studio, () => workbook.value.id], ([studio, unitId], _previous, onCleanup) => {
  functionEditor = undefined
  if (!studio || !unitId || !studio.getWorkbookModel(unitId)) return
  let insertedSessionId: string | undefined
  const editor = registerSheetFunctionEditor(studio, unitId, {
    canInsert: () => !dataToolDialogs.blocked() && !dataPanelHostBlocked.value && !dataPanelOpen.value && !sortBusy.value && canInsertFormula.value,
    open: target => {
      if (functionEditor !== editor || target.unitId !== workbook.value.id || target.sheetId !== activeSheetId.value
        || dataToolDialogs.blocked() || dataPanelHostBlocked.value || dataPanelOpen.value || sortBusy.value || !canInsertFormula.value) return false
      const revision = studio.getWorkbookRevision(unitId), generation = studio.editor.history.captureSavepoint(unitId).generation,
        userId = studio.currentUserId, model = studio.getWorkbookModel(unitId)
      studio.setSelections(unitId, target.sheetId, [{ startRow: target.range.startRow, endRow: target.range.endRow,
        startColumn: target.range.startCol, endColumn: target.range.endCol }], { primary: target.primary, activeRangeIndex: 0 })
      const selection = studio.getSelectionState(unitId, target.sheetId), selected = selection?.ranges[0]
      if (functionEditor !== editor || props.studio !== studio || studio.getWorkbookModel(unitId) !== model
        || studio.getWorkbookRevision(unitId) !== revision || studio.editor.history.captureSavepoint(unitId).generation !== generation
        || studio.currentUserId !== userId || !workbenchActive.value || activeSheetId.value !== target.sheetId
        || selection?.ranges.length !== 1 || !selected || selected.startRow !== target.range.startRow || selected.endRow !== target.range.endRow
        || selected.startColumn !== target.range.startCol || selected.endColumn !== target.range.endCol
        || selection.primary?.row !== target.primary.row || selection.primary?.column !== target.primary.column) return false
      const primaryKey = `${columnName(target.primary.column)}${target.primary.row + 1}`
      const key = activeSheet.value ? sheetCellContentKey(activeSheet.value, primaryKey) : primaryKey
      beginEdit(key, target.formula, 'formula')
      if (editingKey.value !== key || editValue.value !== target.formula || editSession.value?.documentId !== unitId
        || editSession.value.sheetId !== target.sheetId) return false
      insertedSessionId = editSession.value.sessionId
      return true
    },
    showDefinedNames,
    openCatalog: openFunctionCatalog,
    openCalculationOptions: calculationOptions.open,
    release: () => {
      definedNamesOpen.value = false
      functionCatalogOpen.value = false
      calculationOptions.close(false)
      if (insertedSessionId && editSession.value?.sessionId === insertedSessionId) cancelEdit()
    },
  })
  functionEditor = editor
  onCleanup(() => { editor.dispose(); if (functionEditor === editor) functionEditor = undefined })
}, { immediate: true, flush: 'sync' })
function runInsertedFunction(name: string): boolean {
  if (!functionEditor || !finishEdit()) return false
  const inserted = functionEditor.execute(name)
  if (inserted && props.studio && workbook.value.id) {
    const model = props.studio.getWorkbookModel(workbook.value.id)
    if (model) applyExternalWorkbook(readStudioWorkbookView(model))
    commitHistory({ prepared: true, syncSelection: false })
    if (!editingKey.value) spreadsheetCanvas.value?.focus()
  }
  return inserted
}
const slicerRibbonControl = computed<SlicerRibbonControlState | undefined>(() => {
  const refs = selectedDrawingRefs.value, studio = props.studio, unitId = workbook.value.id ?? detachedFormulaDocumentId, sheetId = activeSheetId.value
  const ref = refs.length === 1 ? refs[0] : undefined
  if (!ref || (ref.kind !== 'slicer' && ref.kind !== 'timeline') || !workbenchActive.value) return undefined
  const control = workbook.value.slicers?.find(control => control.id === ref.id && control.type === ref.kind && control.hostSheetId === sheetId)
  if (!control) return undefined
  return { id: control.id, type: control.type, style: control.style, styleOwner: toRaw(workbook.value), supportsConnections: !control.tableId,
    revision: studio ? studio.getWorkbookRevision(unitId) : standaloneInputGeneration,
    canConfigure: !contextReadOnly.value && canConfigurePanelSlicer(pivotPanelHost, { workbookId: unitId, sheetId }, control.id) }
})
let previousSlicerRibbonTab = 'home'
const printUi = useSheetPrint({
  studio: () => props.studio, workbook: () => workbook.value, sheetId: () => activeSheetId.value, userId: () => userId.value,
  user: () => watermarkUser.value, locale: () => officeRegion.value, active: () => workbenchActive.value,
  ranges: selectedModelRanges,
  finishEdit: () => !watermarkHostBlocked.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && finishEdit(),
  canCopy: (sheetId, range) => !evaluateSheetClipboardCapabilities({ workbook: workbook.value, sheetId, selection: { ranges: [range] },
    userId: userId.value, systemClipboardAvailable: !!navigator.clipboard?.write, active: workbenchActive.value, permission: props.clipboardPermission }).copy.disabled,
  captureScreenshot: (range, includeHeaders, presentationType) => spreadsheetCanvas.value?.getScreenshot(range, includeHeaders, presentationType) ?? false,
  prepareScreenshot: range => spreadsheetCanvas.value?.prepareScreenshot(range) ?? Promise.resolve(),
  applyView: applyCommandWorkbook, changed: options => { clearPainterSession(); commitHistory({ ...options, prepared: true }) },
  focus: () => { if (workbenchActive.value && !editingKey.value && !watermarkHostBlocked.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value) spreadsheetCanvas.value?.focus() },
  notify: message => emit('notify', { type: 'error', message }),
})
watch(printUi.pending, value => { printPending.value = value }, { immediate: true, flush: 'sync' })
const printAvailable = computed(() => !!activeSheet.value && workbenchActive.value && !editComposing.value && !watermarkHostBlocked.value
  && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && (!props.studio || !props.studio.isDisposed
    && (!workbook.value.id || props.studio.getWorkbookModel(workbook.value.id) && props.studio.getWorkbookOutputPermissions(workbook.value.id).print)))
const printSettingsEditable = computed(() => workbook.value.sheets.every(sheet => canViewWorksheetProtection(sheet, userId.value) && canEditWorksheetProtection(sheet, userId.value)))
watch(() => slicerRibbonControl.value?.id, (id, previous) => {
  if (id && !previous) { if (activeTab.value !== 'slicer-format') previousSlicerRibbonTab = activeTab.value; activeTab.value = 'slicer-format' }
  if (!id && activeTab.value === 'slicer-format') activeTab.value = previousSlicerRibbonTab
})
watch(activeTab, id => { if (id !== 'slicer-format') previousSlicerRibbonTab = id })
const canInsertMediaChart = computed(() => !!props.studio && !!workbook.value.id && canQuickFormatSelection.value
  && !chartInsertBusy.value && !chartEditorBusy.value && !imageUiOpen.value && !printPending.value
  && !nativeSheetRestriction(activeSheet.value?.nativeProtection ?? undefined, 'objects'))
const slicerInsertionSource = computed<SheetSlicerInsertSource | undefined>(previous => {
  findWorkbookRevision.value
  sparklineSourceEpoch.value
  const model = readWorkbookModel()
  const source = model && workbenchActive.value
    ? resolveSheetSlicerInsertSource(toRaw(model), activeSheetId.value, selectedModelRanges(), selectedDrawingRefs.value, userId.value)
    : undefined
  return sameSheetSlicerInsertSource(previous, source) ? previous : source
})
const slicerInsertionFields = computed(() => {
  findWorkbookRevision.value
  sparklineSourceEpoch.value
  const model = readWorkbookModel(), source = slicerInsertionSource.value
  if (!model || !source) return []
  try { return readSlicerPanelSourceFields(toRaw(model), source) } catch { return [] }
})
function slicerDialogSource(input?: Readonly<SheetSlicerUiInput>) {
  if (!input?.target) return slicerInsertionSource.value
  const model = readWorkbookModel()
  return model && resolveExplicitSlicerSource(toRaw(model), input.target, userId.value)
}
function canOpenSlicerInsertion(kind: 'slicer' | 'timeline', input?: Readonly<SheetSlicerUiInput>): boolean {
  const source = slicerDialogSource(input)
  const studio = props.studio, unitId = workbook.value.id, sheet = activeSheet.value
  if (!sheet || !workbenchActive.value || contextReadOnly.value || !source || watermarkHostBlocked.value
    || watermarkUi.pending.value || printPending.value || shapeUiOpen.value || dataToolDialogs.blocked()
    || !canEditWorksheetProtection(sheet, userId.value) || nativeSheetRestriction(sheet.nativeProtection ?? undefined, 'objects')) return false
  if (studio && (studio.isDisposed || !unitId || studio.activeWorkbookId !== unitId || studio.editor.state.activeKind !== 'workbook'
    || studio.getWorkbookModel(unitId)?.activeSheetId !== sheet.id
    || ['sheet.operation.open-slicer-insert-dialog', `sheet.operation.open-${kind}`, kind === 'slicer' ? SLICER_PUBLIC_COMMANDS.insert : SLICER_PUBLIC_COMMANDS.insertTimeline]
      .some(command => studio.getCommandDisabledReasons(command, unitId).length))) return false
  if (kind === 'timeline' && source.kind === 'table') return false
  if (input?.target || source.sheetId !== sheet.id) {
    const model = readWorkbookModel()
    if (!model || !canInsertSlicerDrawing(model, source.sheetId, userId.value)) return false
    try { return readSlicerPanelSourceFields(toRaw(model), source).some(field => field.available && field.controls.includes(kind)) }
    catch { return false }
  }
  return slicerInsertionFields.value.some(field => field.available && field.controls.includes(kind))
}
const slicerInsertionAvailable = computed(() => canOpenSlicerInsertion('slicer'))
const timelineInsertionAvailable = computed(() => canOpenSlicerInsertion('timeline'))
const persistentHistoryState = computed(() => {
  const studio = props.studio, unitId = workbook.value.id, sheet = activeSheet.value
  const api = studio && !studio.isDisposed && unitId ? FOffice.newAPI(studio).getWorkbook(unitId) : undefined
  const available = api?.hasHistory() === true
  const disabled = !available || !api?.canOpenHistory() || !workbenchActive.value || !sheet || !canViewWorksheetProtection(sheet, userId.value)
    || editComposing.value || watermarkHostBlocked.value || !!watermarkUi.pending.value || printPending.value || shapeUiOpen.value || dataToolDialogs.blocked()
  return { available, disabled, unitId }
})
const shortcutPanelOpen = ref(false)
const threadPanelOpen = ref(false)
const canOpenThreadPanel = computed(() => !!activeSheet.value && workbenchActive.value && !editComposing.value
  && canReadSheetContentOwner() && canViewWorksheetProtection(activeSheet.value, userId.value))
function toggleThreadPanel(): boolean {
  if (!canOpenThreadPanel.value || !finishEdit()) return false
  threadPanelOpen.value = !threadPanelOpen.value
  return true
}
watch([() => props.studio, () => workbook.value.id, workbenchActive, userId], () => { threadPanelOpen.value = false }, { flush: 'sync' })
watch(canOpenThreadPanel, allowed => { if (!allowed) threadPanelOpen.value = false })
const threadPanelRows = computed(() => {
  if (!threadPanelOpen.value || !canOpenThreadPanel.value) return []
  sparklineSourceEpoch.value // Range visibility can change without replacing the workbook.
  const rows = workbook.value.sheets.flatMap((sheet, index) => {
    if (!sheet.cellThreads?.length || sheet.chartSheet || sheet.visible === false || !canViewWorksheetProtection(sheet, userId.value)) return []
    const geometry = sheet.merges?.length ? new SpreadsheetGeometry({ ...sheet, cells: {} }) : undefined
    return sheet.cellThreads.flatMap(thread => {
      const merge = geometry?.mergeAt(thread.row, thread.col)
      const range = { startRow: merge?.startRow ?? thread.row, endRow: merge?.endRow ?? thread.row,
        startCol: merge?.startColumn ?? thread.col, endCol: merge?.endColumn ?? thread.col }
      if (!canViewProtectedRanges(sheet, [range], userId.value)) return []
      const api = props.studio, id = workbook.value.id
      if (api && id) try { api.assertCanViewRange(id, sheet.id, range) } catch { return [] }
      return [{ sheetId: sheet.id, sheetName: sheet.name, index, thread, key: cellAddress(thread.row, thread.col) }]
    })
  })
  return rows.sort((a, b) => Number(a.thread.resolved) - Number(b.thread.resolved) || a.index - b.index
    || a.thread.row - b.thread.row || a.thread.col - b.thread.col)
})
const panelThreadSession = shallowRef<typeof cellThreadSession.value>()
const activePanelThread = computed(() => {
  const session = cellThreadSession.value
  if (!threadPanelOpen.value || !canOpenThreadPanel.value || !session?.thread || session.thread.resolved
    || session.studio !== props.studio || !cellNoteCurrent(session.target)) return
  const { sheetId } = session.target, rootId = session.thread.root.id
  const visible = threadPanelRows.value.some(row => row.sheetId === sheetId && row.thread.root.id === rootId
    && !row.thread.resolved && row.thread.row === session.target.row && row.thread.col === session.target.col)
  return visible ? { sheetId, rootId, fromPanel: session === panelThreadSession.value } : undefined
})
watch([cellThreadSession, threadPanelOpen], () => { panelThreadSession.value = undefined }, { flush: 'sync' })
const hoveredThread = shallowRef<{ sheetId: string; rootId: string }>()
const threadMark = computed(() => hoveredThread.value && !editingKey.value && !cellNoteSession.value
  ? sheetThreadPanelMark(threadPanelRows.value, activeSheetId.value, hoveredThread.value, cellThreadSession.value?.thread?.root.id) : undefined)
watch([threadPanelOpen, activeSheetId, userId, workbenchActive], () => { hoveredThread.value = undefined }, { flush: 'sync' })
function openThreadPanelRow(sheetId: string, rootId: string): void {
  const row = threadPanelRows.value.find(item => item.sheetId === sheetId && item.thread.root.id === rootId)
  hoveredThread.value = undefined
  const studio = props.studio, unitId = workbook.value.id, user = userId.value
  if (!row || !finishEdit() || !activateSheet(sheetId)) return
  const current = () => workbenchActive.value && threadPanelOpen.value && canOpenThreadPanel.value && studio === props.studio
    && workbook.value.id === unitId && user === userId.value && activeSheetId.value === sheetId
    && selectedThreadAccess(row.key)?.thread?.root.id === rootId
  if (!current()) return
  selectCell(row.key, false, true)
  if (!current()) return
  void nextTick(() => { if (current() && cellThreadSession.value?.thread?.root.id === rootId) spreadsheetCanvas.value?.ensureVisible(row.key) })
  const prior = cellThreadSession.value
  showCellComment(SHEET_CELL_THREAD_COMMANDS.open, { sheetId, key: row.key })
  const session = cellThreadSession.value
  if (session && session !== prior && session.thread?.root.id === rootId && session.target.sheetId === sheetId
    && current() && cellNoteCurrent(session.target)) panelThreadSession.value = session
}
const workbenchUiHost = computed(() => props.studio && !props.studio.isDisposed && workbook.value.id && props.studio.getWorkbookModel(workbook.value.id)
  ? props.studio.workbenchUiHost(workbook.value.id) : undefined)
const ribbonShortcuts = computed(() => [
  { title: translate.value('items.sheet.command.redo', '重做'), shortcut: 'Ctrl+Shift+Z' },
  { title: translate.value('sheet.context-menu.copy', '复制'), shortcut: 'Ctrl+C' },
  { title: translate.value('sheet.context-menu.cut', '剪切'), shortcut: 'Ctrl+X' },
  { title: translate.value('sheet.context-menu.paste-values', '仅粘贴值'), shortcut: 'Ctrl+Shift+V' },
  { title: translate.value('shortcut-panel.fill-down', '向下填充'), shortcut: 'Ctrl+D' },
  { title: translate.value('shortcut-panel.fill-right', '向右填充'), shortcut: 'Ctrl+R' },
  { title: translate.value('sheet.items.sheet.operation.show-comment-modal', '添加评论'), shortcut: 'Ctrl+Alt+M' },
  { title: translate.value('shortcut-panel.quick-sum', '快速求和'), shortcut: typeof navigator !== 'undefined' && /Mac|iPhone|iPad/u.test(navigator.platform) ? 'Cmd+Alt+=' : 'Alt+=' },
  { title: translate.value('shortcut-panel.group-selection', '组合选区'), shortcut: 'Alt+Shift+→' },
  { title: translate.value('shortcut-panel.ungroup-selection', '取消选区组合'), shortcut: 'Alt+Shift+←' },
  ...((typeof navigator !== 'undefined' && /Mac|iPhone|iPad/u.test(navigator.platform)) ? [
    { title: translate.value('shortcut-panel.group-selection', '组合选区'), shortcut: 'Ctrl+K' },
    { title: translate.value('shortcut-panel.ungroup-selection', '取消选区组合'), shortcut: 'Ctrl+J' },
  ] : [{ title: translate.value('items.sheet.operation.insert-hyperlink', '插入超链接'), shortcut: 'Ctrl+K' }]),
  { title: translate.value('shortcut-panel.edit-cell', '编辑单元格'), shortcut: 'F2' },
  { title: translate.value('shortcut-panel.confirm-edit', '确认编辑'), shortcut: 'Ctrl+Enter' },
  { title: translate.value('shortcut-panel.line-break', '插入换行'), shortcut: 'Alt+Enter' },
  { title: translate.value('shortcut-panel.cancel-edit', '取消编辑'), shortcut: 'Escape' },
  { title: translate.value('shortcut-panel.next-row', '移到下一行'), shortcut: 'Enter' },
  { title: translate.value('shortcut-panel.previous-row', '移到上一行'), shortcut: 'Shift+Enter' },
  { title: translate.value('shortcut-panel.next-cell', '移到下一个单元格'), shortcut: 'Tab' },
  { title: translate.value('shortcut-panel.previous-cell', '移到上一个单元格'), shortcut: 'Shift+Tab' },
  { title: translate.value('items.sheet.command.clear-content', '清除内容'), shortcut: 'Delete / Backspace' },
  { title: translate.value('shortcut-panel.next-sheet', '切换到下一张工作表'), shortcut: 'Control+PageDown' },
  { title: translate.value('items.sheet.operation.find-replace', '查找并替换'), shortcut: 'Ctrl+H' },
  { title: translate.value('workspace.save', '保存'), shortcut: 'Ctrl+S' },
])
const chartSheetTypeTarget = computed(() => {
  const primary = activeChartPage.value, studio = props.studio, unitId = workbook.value.id
  if (!primary || !studio || !unitId || studio.isDisposed || !workbenchActive.value) return undefined
  const refs = selectedDrawingRefs.value
  const chart = refs.length ? refs.length === 1 && refs[0]?.kind === 'chart'
    ? sheetCharts.value.find(chart => chart.id === refs[0]!.id) : undefined : primary
  const model = studio.getWorkbookModel(unitId)
  if (!chart || !model) return undefined
  const capability = chartObjectCapabilities(model, chart, userId.value,
    { busy: Boolean(editingKey.value || chartEditorBusy.value || chartInsertBusy.value || imageUiOpen.value || printPending.value) }).edit
  return { unitId, chartId: chart.id, type: chart.type, revision: studio.getWorkbookRevision(unitId),
    disabled: contextReadOnly.value || capability.disabled }
})
const ribbonTranslator = computed(() => createRibbonTranslator(officeLocale.value, 'sheet'))
// ONLYOFFICE SDK WorksheetView updates its selection overlay during the
// pointer gesture and publishes the selection details when that gesture ends.
const freezeBoundary = computed(() => {
  const primary = parseAddress(selectedKey.value), last = selectedRanges.value.at(-1)
  return { row: Math.max(1, primary?.row ?? last?.startRow ?? 0),
    column: columnName(Math.max(0, (primary?.column ?? last?.startColumn ?? 0) - 1)) }
})
const ribbonTabs = computed<ReturnType<typeof createSheetRibbon>>(previous => selecting.value && previous ? previous : createSheetRibbon({
  workbookReviewAvailable: hasWorkbookReview(workbook.value),
  freehand: { tool: freehandTool.value, editable: freehandEditable.value, styles: freehandStyles.value },
  cellNote: cellNoteAccess.value,
  cellThread: cellThreadAccess.value,
  commentPanel: { available: canOpenThreadPanel.value, open: threadPanelOpen.value },
  sparklineAvailable: !!props.studio && !!workbook.value.id && canQuickFormatSelection.value,
  chartSheet: !!activeSheet.value?.chartSheet,
  chartTypeTarget: chartSheetTypeTarget.value,
  shapeControl: { editable: shapeUi.editable.value && !shapeUiOpen.value, shape: shapeUi.selectedShape.value, toolbarVisible: shapeUi.toolbarVisible.value },
  clipboardCapabilities: clipboardCapabilities.value,
  direction: officeDirection.value,
  region: officeRegion.value,
  fontList: menuExtensions.value?.fonts(officeFonts?.value) ?? officeFonts?.value, fontEditable: canStyleSelection.value && !editComposing.value,
  clearFormatEditable: canQuickFormatSelection.value && !nativeSheetRestriction(activeSheet.value?.nativeProtection ?? undefined, 'formatCells'),
  clearContentEditable: canQuickFormatSelection.value,
  mergeEditable: canQuickFormatSelection.value,
  numberFormatEditable: canQuickFormatSelection.value,
  borderEditable: canQuickFormatSelection.value,
  layoutEditable: canQuickFormatSelection.value,
  formulaEditable: canInsertFormula.value,
  rangeProtectionEditable: canCreateRangeProtection.value,
  nativeProtectionAvailable: canOpenNativeProtection.value,
  nativeEditableRangesAvailable: canOpenNativeEditableRanges.value,
  rangeThemeEditable: canStartRangeTheme.value,
  imageEditable: workbenchActive.value && (activeSheet.value?.chartSheet ? canEditWorksheetProtection(activeSheet.value, userId.value) : canFormatSelection.value)
    && !nativeSheetRestriction(activeSheet.value?.nativeProtection ?? undefined, 'objects') && !editComposing.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value,
  backgroundImageEditable: Boolean(activeSheet.value && canEditWorksheetProtection(activeSheet.value, userId.value) && !editComposing.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value),
  hasBackgroundImage: Boolean(activeSheet.value?.backgroundImage),
  watermarkEditable: watermarkEditable.value, hasWatermark: Boolean(workbook.value.watermark), instanceWatermarkOverride: watermarkInstanceOverride.value !== undefined,
  printAvailable: printAvailable.value, printGridVisible: printUi.gridOpen.value,
  instanceWatermarkResettable: Boolean(props.studio && watermarkInstanceOverride.value !== undefined && workbenchActive.value && !watermarkHostBlocked.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value),
  painterActive: painterActive.value, painterUnavailable: painterUnavailable.value,
  borderOptions: borderOptions.value, borderPreset: borderPreset.value, onBorderOptions: changeBorderOptions,
  lastTextColor: activeColorMemory.value.color, lastBackgroundColor: activeColorMemory.value.background,
  defaultTextColor: sheetOpaqueColorHex(sheetThemeToken.value.colorText), defaultBackgroundColor: sheetOpaqueColorHex(sheetThemeToken.value.colorPrimary),
  ...selectionFormat.value, canUndo: canUndo.value, canRedo: canRedo.value, persistentHistory: persistentHistoryState.value, hasSheet: Boolean(activeSheet.value),
  canMerge: canMerge.value, canUnmerge: canUnmerge.value, mergeActive: mergeActive.value,
  drawingFocused: selectedDrawingRefs.value.length > 0,
  canDeleteRow: totalRows.value > 1, canDeleteColumn: (activeSheet.value?.columnCount ?? 0) > 1,
  chartInsertAvailable: canInsertMediaChart.value, chartAvailable: Boolean(props.studio && workbook.value.id), gridlines: activeSheet.value?.showGridlines !== false,
  canEditView: Boolean(activeSheet.value && canEditWorksheetProtection(activeSheet.value, userId.value)),
  pivotChartAvailable: pivotChartUi.canInsert.value, pivotChartHasSource: pivotChartUi.hasPivotTableSource.value,
  pivotTableInsertAvailable: pivotChartUi.canInsertPivotTable.value,
  pivotChartWithTableAvailable: pivotChartUi.withPivotTableAvailable.value,
  slicerAvailable: slicerInsertionAvailable.value, timelineAvailable: timelineInsertionAvailable.value,
  tableAvailable: Boolean(props.studio && workbook.value.id), tableEditable: canCreateTable.value,
  dataValidationAvailable: Boolean(props.studio && workbook.value.id),
  findPanelAvailable: canOpenFindPanel.value,
  functionCatalogAvailable: canUseFunctionCatalog.value,
  calculationOptionsAvailable: calculationOptions.ribbonAvailable.value,
  validationPanelOpen: validationPanelOpen.value,
  quickValidationEditable: canEditValidationSelection.value && !quickDataValidationBusy.value,
  quickConditional: quickConditionalSelection.value,
  quickConditionalEditable: canUseConditionalFormattingSelection.value,
  quickConditionalWorksheetEditable: canQuickFormatWorksheet.value,
  shortcutPanelOpen: shortcutPanelOpen.value,
  hyperlinkAvailable: canOpenHyperlinkDialog(),
  canSort: canSortDataRange.value,
  textImportCanOpen: textImportUi.canOpen.value,
  xmlImportCanOpen: xmlImportUi.canOpen.value,
  externalLinksCanOpen: externalLinksUi.canOpen.value,
  legacyQueryVisible: legacyQueryUi.visible.value, legacyQueryCanOpen: legacyQueryUi.canOpen.value,
  textToColumnsCanOpen: textToColumnsUi.canOpen.value,
  removeDuplicatesCanOpen: removeDuplicatesUi.canOpen.value,
  goalSeekCanOpen: goalSeekUi.canOpen.value,
  solverCanOpen: solverUi.canOpen.value,
  dataRangeEditable: canUseDataRange.value,
  filterEnabled: props.studio ? filterToolbar.value.enabled : Boolean(activeSheet.value?.autoFilter),
  filterHasCriteria: props.studio ? filterToolbar.value.hasCriteria : Object.keys(activeSheet.value?.autoFilter?.columns ?? {}).length > 0,
  filterCanToggle: filterToolbar.value.canToggle,
  filterCriteriaEditable: filterToolbar.value.canEditCriteria,
  filterPanelEditable: filterToolbar.value.rangeEditable,
  frozen: isFrozen.value, freezeBoundary: freezeBoundary.value, zoom: zoom.value, zoomBlocked: toolbarZoomBlocked.value, fullscreen: isFullscreen.value,
  crosshairEnabled: crosshair.value.enabled, crosshairToken: crosshair.value.token, crosshairPalette: crosshairPalette.value,
  calculationMode: workbook.value.calculationMode ?? 'automatic',
  wrapStrategy: selectionFormat.value.wrapStrategy ?? null,
  outlineSummaryAbove: activeSheet.value?.outline?.summaryAbove ?? false,
  outlineSummaryLeft: activeSheet.value?.outline?.summaryLeft ?? false,
  outlineContext: outlineContext.value,
  outlineSettingsAvailable: Boolean(props.studio && workbook.value.id && outlineContext.value
    && canEditWorksheetProtection(outlineContext.value.sheet, outlineContext.value.userId)),
  slicerControl: slicerRibbonControl.value,
}, ribbonTranslator.value))
const formulaValue = computed(() => {
  if (editingKey.value) return editValue.value
  if (!selectedRanges.value.length) return ''
  const sheet = activeSheet.value
  const key = sheet && formulaSpillEditorKey(sheet, sheetCellContentKey(sheet, selectedKey.value))
  if (key && !nativeCellAllowed(key, 'showFormula')) return ''
  return sheetCellInputText(sheet && key ? sheet.cells[key] ?? activeCell.value : activeCell.value, activeDate1904.value, officeRegion.value)
})
const findRequest = computed<SheetFindHostRequest | undefined>(() => {
  if (!searchOpen.value || !workbenchActive.value || embeddedTab.value || !searchText.value) return undefined
  const scope = findScope.value
  return { sheets: availableSheets.value, activeSheetId: scope === 'sheet' ? activeSheetId.value : '',
    unitId: workbook.value.id ?? `sheet-find-${ribbonEditorOwner}`, baseRevision: findWorkbookRevision.value,
    query: { text: searchText.value, replacement: '', findBy: findBy.value, direction: findDirection.value, scope,
      caseSensitive: findCaseSensitive.value, wholeCell: findWholeCell.value },
    searchInSelection: scope === 'sheet' && findSelectionOnly.value, ranges: findSelectionRanges.value,
    presentation: { date1904: workbook.value.date1904 ?? (scope === 'sheet' ? activeDate1904.value : false),
      region: officeRegion.value, userId: userId.value } }
})
const { matches: searchMatches, status: searchStatus, progress: searchProgress, errorCode: searchErrorCode,
  cancel: cancelFind, refresh: refreshFind } = useSheetFindResults(() => findRequest.value)
const hasReplaceableFindMatch = computed(() => searchMatches.value.some(match => match.replaceable))
const findSheetsById = computed(() => new Map(availableSheets.value.map(sheet => [sheet.id, sheet])))
const findSheetOrder = computed(() => workbook.value.sheets.map(sheet => sheet.id))
const activeFindIndex = computed(() => sheetFindIndexReader(searchMatches.value, activeSheetId.value, findDirection.value, findSheetOrder.value))
const searchMatchAt = computed(() => {
  const index = activeFindIndex.value
  return index ? (key: string) => index(key) >= 0 : undefined
})
const findCount = computed(() => {
  if (!searchText.value) return t('find.enter-query', 'Enter search text')
  if (searchStatus.value === 'searching') return searchProgress.value?.phase === 'ordering'
    ? t('find.ordering', 'Ordering matches')
    : t('find.scanning', 'Scanned {count} cells').replace('{count}', String(searchProgress.value?.examined ?? 0))
  if (searchStatus.value === 'cancelled') return t('find.cancelled', 'Find cancelled')
  if (searchStatus.value !== 'ready') return ''
  return t('find.match-count', '{count} matches').replace('{count}', String(searchMatches.value.length))
})

const externalWorkbookManaged = computed(() => {
  const value = props.modelValue ?? props.model, studio = props.studio
  return !!value?.id && !!studio && !studio.isDisposed && !!studio.getWorkbookModel(value.id)
})
watch(() => [props.studioWorkbookModel ? undefined : props.modelValue ?? props.model, externalWorkbookManaged.value] as const, ([value]) => {
  if (value) receiveConditionalFormattingView(value, () => receiveValidationCellView(value, () => applyExternalWorkbook(value)))
})
// Standalone parents may mutate their reactive DTO in place. Track those
// mutations directly; complete equality and copies use raw JSON at publication.
// Replacement DTOs are handled once by the identity watcher above.
watch(() => {
  const value = props.studioWorkbookModel || externalWorkbookManaged.value ? undefined : props.modelValue ?? props.model
  return sheetViewSnapshotRevision(value) === undefined ? value : undefined
},
  (value, previous) => {
    if (value && value === previous) receiveConditionalFormattingView(value,
      () => receiveValidationCellView(value, () => applyExternalWorkbook(value)))
  }, { deep: true })
watch(() => {
  const value = props.studioWorkbookModel || externalWorkbookManaged.value ? undefined : props.modelValue ?? props.model
  return [value, sheetViewSnapshotRevision(value)] as const
}, ([value, revision], [previous, previousRevision]) => {
  if (value && value === previous && revision !== previousRevision) receiveConditionalFormattingView(value,
    () => receiveValidationCellView(value, () => applyExternalWorkbook(value)))
})
watch(() => {
  const model = props.studioWorkbookModel, studio = props.studio, unitId = model?.id
  return [model, studio, unitId ? studio?.editor.history.units[unitId] : undefined, officeRegion.value, userId.value, workbenchActive.value] as const
}, ([model, studio, _historyOwner, _region, _userId, active]) => {
  if (!active || !model || !workbookViewSource.context(model, studio)) return
  if (workbookViewSource.isDisplayed(workbook.value, model, studio)) { applyStudioWorkbookViewState(model); return }
  const view = readStudioWorkbookView(model, studio)
  receiveConditionalFormattingView(view, () => receiveValidationCellView(view, () => applyExternalWorkbook(view)))
}, { immediate: true })

function cloneWorkbook(value: ExcelWorkbook): ExcelWorkbook {
  return JSON.parse(JSON.stringify(rawSheetViewSnapshot(value))) as ExcelWorkbook
}

function applyExternalWorkbook(value: ExcelWorkbook, fingerprint?: string) {
  const current = toRaw(workbook.value), source = rawSheetViewSnapshot(value)
  // An acknowledged emitted projection needs no new publication. Serialize
  // raw DTOs here so equality and snapshot copies do not walk Vue proxies.
  if (workbookViewSource.retainsSession(current, source)
    && (current === source || JSON.stringify(current) === (fingerprint ?? JSON.stringify(source)))) {
    workbookViewSource.copyContext(current, source)
    return
  }
  standaloneInputGeneration++
  const previousSheetId = activeSheetId.value
  const sameDocument = (value.id !== undefined || workbook.value.id !== undefined ? value.id === workbook.value.id : value.sheets.some(sheet => sheet.id === previousSheetId))
    && workbookViewSource.retainsSession(current, source)
  const viewableSheets = value.sheets.filter(sheet => canViewWorksheetProtection(sheet, userId.value))
  const requested = viewableSheets.find(sheet => sheet.id === value.activeSheetId && sheet.visible !== false)
  const nextSheetId = requested?.id ?? viewableSheets.find(sheet => sheet.id === previousSheetId && sheet.visible !== false)?.id ?? viewableSheets.find(sheet => sheet.visible !== false)?.id ?? ''
  if (sameDocument) saveViewSession()
  else { viewSessions.clear(); standaloneNativeEditableRangeSessions.clear(); cancelSort(); cancelEdit(); closeNumberFormatPanel() }
  const session = sameDocument ? viewSessions.get(nextSheetId) : undefined
  workbook.value = cloneWorkbook(source)
  if (!props.studio) standaloneNativeEditableRangeSessions.reconcile(nativeRangeUnitId(), value)
  workbookViewSource.copyContext(workbook.value, source)
  findWorkbookRevision.value++
  autoHeightBaseline = cloneWorkbook(source)
  activeSheetId.value = nextSheetId
  for (const id of viewSessions.keys()) if (!value.sheets.some(sheet => sheet.id === id)) viewSessions.delete(id)
  const sheet = activeSheet.value
  const apiSelection = value.id ? props.studio?.getSelectionState(value.id, nextSheetId) : undefined
  const next = restoreNativeSheetViewState(sheet, apiSelection
    ? { ...session, ...sheetSelectionViewState(apiSelection), anchor: session?.anchor ?? sheetSelectionViewState(apiSelection).key }
    : session)
  selectedKey.value = next.key
  selectedRanges.value = next.ranges
  selectionAnchor.value = next.anchor
  activeSelectionIndex.value = next.activeRangeIndex ?? -1
  standaloneZoom.value = session?.zoom ?? (activeSheet.value?.zoom === undefined ? undefined : activeSheet.value.zoom * 100) ?? displayPreference?.value.zoom ?? next.zoom
  if ((nextSheetId !== previousSheetId && !keepFormulaEditOnSheet(nextSheetId))
    || (editingKey.value && !parseSheetAddress(editingKey.value, editOwnerSheet.value ?? sheet ?? { rowCount: 0, columnCount: 0 }))) cancelEdit()
}

function applyStudioWorkbookViewState(model: WorkbookModel): void {
  const previousSheetId = activeSheetId.value
  const viewable = workbook.value.sheets.filter(sheet => sheet.visible !== false && canViewWorksheetProtection(sheet, userId.value))
  const nextSheetId = viewable.find(sheet => sheet.id === model.activeSheetId)?.id
    ?? viewable.find(sheet => sheet.id === previousSheetId)?.id ?? viewable[0]?.id ?? ''
  const sameSheet = nextSheetId === previousSheetId
  if (!sameSheet) saveViewSession()
  const session = sameSheet ? { key: selectedKey.value, ranges: selectedRanges.value, anchor: selectionAnchor.value,
    activeRangeIndex: activeSelectionIndex.value, zoom: zoom.value } : viewSessions.get(nextSheetId)
  activeSheetId.value = nextSheetId
  workbook.value.activeSheetId = nextSheetId
  const apiSelection = model.id ? props.studio?.getSelectionState(model.id, nextSheetId) : undefined
  const next = restoreNativeSheetViewState(activeSheet.value, apiSelection
    ? { ...session, ...sheetSelectionViewState(apiSelection), anchor: session?.anchor ?? sheetSelectionViewState(apiSelection).key } : session)
  selectedKey.value = next.key; selectedRanges.value = next.ranges; selectionAnchor.value = next.anchor
  activeSelectionIndex.value = next.activeRangeIndex ?? -1
  standaloneZoom.value = session?.zoom ?? (activeSheet.value?.zoom === undefined ? undefined : activeSheet.value.zoom * 100) ?? displayPreference?.value.zoom ?? next.zoom
}

// Validate candidates before replacing the view or its history/measurement
// baseline. Host inputs and verified password changes use the trusted load path.
function applyCommandWorkbook(value: ExcelWorkbook): void {
  assertStandaloneNativeProtection(autoHeightBaseline, value)
  applyExternalWorkbook(value)
}

function assertStandaloneNativeProtection(before: ExcelWorkbook, after: ExcelWorkbook): void {
  if ((before.id && props.studio?.getWorkbookModel(before.id)) || ![before, after].some(model => model.nativeProtection?.flags.structure || model.sheets.some(sheet => sheet.nativeProtection || sheet.nativeEditableRanges?.length))) return
  const region = officeRegion.value
  assertNativeWorkbookChanges(applyExcelWorkbookView(createBlankWorkbook(), before, region),
    applyExcelWorkbookView(createBlankWorkbook(), after, region), false, nativeRangeAccess())
}

function commitHistory(options: { prepared?: boolean; formulasPrepared?: boolean; syncSelection?: boolean; current?: () => boolean; onSnapshot?: (snapshot: ExcelWorkbook) => void } = {}) {
  if (options.current && !options.current()) return
  try { assertStandaloneNativeProtection(autoHeightBaseline, workbook.value) }
  catch (reason) {
    applyExternalWorkbook(autoHeightBaseline)
    emit('notify', { type: 'error', message: reason instanceof Error ? reason.message : '操作违反了工作表保护。' })
    return
  }
  standaloneInputGeneration++
  workbook.value.activeSheetId = activeSheetId.value
  if (!options.prepared) refreshWorkbookViewAutoRowHeights(workbook.value, autoHeightBaseline, {
    measure: props.studio?.sheetTextMeasure ?? measureSpreadsheetText, region: officeRegion.value,
  })
  findWorkbookRevision.value++
  const rawSnapshot = cloneWorkbook(workbook.value)
  const snapshot = props.studio ? rawSnapshot : observeSheetViewSnapshot(rawSnapshot)
  // The emitted snapshot is separate from the mutable view and doubles as the next measurement baseline.
  autoHeightBaseline = rawSnapshot
  options.onSnapshot?.(snapshot)
  emit('update:modelValue', snapshot)
  if (options.current && !options.current()) return
  emit('update:model', snapshot)
  if (options.current && !options.current()) return
  emit('change', snapshot)
  if ((!options.current || options.current()) && options.syncSelection !== false) syncApiSelection(true)
  if ((!props.studio || !workbook.value.id || !props.studio.getWorkbookModel(workbook.value.id))
    && !(options.formulasPrepared ?? options.prepared) && workbook.value.calculationMode !== 'manual') {
    standaloneFormulas.invalidate(standaloneInputGeneration)
    void nextTick().then(() => standaloneFormulas.request()).catch(error => {
      if (workbenchActive.value) emit('notify', { type: 'error', message: error instanceof Error ? error.message : '公式计算未能完成。' })
    })
  }
}



function syncApiSelection(preserveTabStart = false) {
  const studio = props.studio
  const id = workbook.value.id
  if (pivotRangePreviewActive.value || applyingApiSelection || !studio || !id || !studio.getWorkbookModel(id)?.sheets.some(sheet => sheet.id === activeSheetId.value)) return
  const sheet = activeSheet.value, [column, row] = splitKey(selectedKey.value)
  const primary = containsCell(selectedRanges.value, row - 1, column) ? { row: row - 1, column } : undefined
  const active = selectedRanges.value[activeSelectionIndex.value]
  const activeRangeIndex = active && primary && containsCell([active], primary.row, primary.column) ? activeSelectionIndex.value : undefined
  const ranges: ApiSheetSelection['ranges'] = selectedRanges.value.map(range => ({ ...range,
    rangeType: range.rangeType ?? (range.startRow === 0 && range.endRow === (sheet?.rowCount ?? 0) - 1 && range.startColumn === 0 && range.endColumn === (sheet?.columnCount ?? 0) - 1 ? 3
      : range.startColumn === 0 && range.endColumn === (sheet?.columnCount ?? 0) - 1 ? 1
        : range.startRow === 0 && range.endRow === (sheet?.rowCount ?? 0) - 1 ? 2 : 0),
  }))
  syncingUiSelection = true
  try {
    const requested = normalizeSheetSelection(ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow,
      startCol: range.startColumn, endCol: range.endColumn, ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) })),
      sheet ?? {}, { primary, activeRangeIndex })
    const saved = studio.getSelectionState(id, activeSheetId.value)
    const same = saved && requested.activeRangeIndex === saved.activeRangeIndex
      && requested.primary?.row === saved.primary?.row && requested.primary?.column === saved.primary?.column
      && saved.ranges.length === ranges.length && saved.ranges.every((range, index) => {
        const next = ranges[index]!
        return range.startRow === next.startRow && range.endRow === next.endRow && range.startColumn === next.startColumn
          && range.endColumn === next.endColumn && range.rangeType === next.rangeType
      })
    if (preserveTabStart && saved && same && studio.activeWorkbookId === id && studio.editor.state.activeKind === 'workbook'
      && studio.getWorkbookModel(id)?.activeSheetId === activeSheetId.value) {
      activeSelectionIndex.value = saved.activeRangeIndex
      return
    }
    studio.setSelections(id, activeSheetId.value, ranges, { primary, activeRangeIndex: requested.activeRangeIndex })
  }
  catch (error) {
    const saved = studio.getSelectionState(id, activeSheetId.value)
    if (saved) {
      const previous = sheetSelectionViewState(saved)
      applyingApiSelection = true
      try {
        selectedRanges.value = previous.ranges; selectedKey.value = previous.key; selectionAnchor.value = previous.key
        activeSelectionIndex.value = previous.activeRangeIndex ?? -1
      } finally { applyingApiSelection = false }
    }
    selecting.value = false; resetHeaderSelection()
    emit('notify', { type: 'error', message: error instanceof Error ? error.message : '无法设置选区。' })
  } finally { syncingUiSelection = false }
  activeSelectionIndex.value = studio.getSelectionState(id, activeSheetId.value)?.activeRangeIndex ?? -1
}

function sheetSelectionViewState(selection: ApiSheetSelection): Pick<SheetViewState, 'key' | 'ranges' | 'activeRangeIndex'> {
  const primary = selection.primary
  return { key: primary ? `${columnName(primary.column)}${primary.row + 1}` : 'A1', activeRangeIndex: selection.activeRangeIndex,
    ranges: selection.ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn,
      endColumn: range.endColumn, ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) })) }
}

watch(() => props.studio, (studio, _previous, onCleanup) => {
  if (!studio) return
  const apply = (unitId: string, sheetId: string, selection: ApiSheetSelection) => {
    if (props.studio !== studio || !workbenchActive.value || unitId !== workbook.value.id) return
    const model = studio.getWorkbookModel(unitId)
    // Window projections share observer events with their authority. Consume
    // only the active sheet and selection belonging to this host's view.
    if (!model || model.activeSheetId !== sheetId
      || JSON.stringify(studio.getSelectionState(unitId, sheetId)) !== JSON.stringify(selection)) return
    const { key, ranges, activeRangeIndex } = sheetSelectionViewState(selection)
    const sameCoordinates = ranges.length === selectedRanges.value.length && ranges.every((range, index) => {
      const current = selectedRanges.value[index]!
      return range.startRow === current.startRow && range.endRow === current.endRow && range.startColumn === current.startColumn && range.endColumn === current.endColumn
    })
    // Acknowledging the current header gesture must keep its drag/Shift anchor alive.
    if (syncingUiSelection && sheetId === activeSheetId.value && sameCoordinates) {
      if (selectedKey.value !== key) { selectedKey.value = key; selectionAnchor.value = key }
      activeSelectionIndex.value = activeRangeIndex ?? -1
      return
    }
    if (sheetId === activeSheetId.value && activeSelectionIndex.value === activeRangeIndex && selectedKey.value === key
      && JSON.stringify(ranges) === JSON.stringify(selectedRanges.value)) return
    applyingApiSelection = true
    try {
      if (workbookViewSource.isDisplayed(workbook.value, model, studio)) applyStudioWorkbookViewState(model)
      else applyExternalWorkbook(readStudioWorkbookView(model))
      activeSheetId.value = sheetId
      selectedRanges.value = ranges; selectedKey.value = key; selectionAnchor.value = key
      activeSelectionIndex.value = activeRangeIndex ?? -1
      saveViewSession()
    } finally { applyingApiSelection = false }
  }
  const listener = studio.events.addEvent('SelectionsChanged', event => apply(event.workbookId, event.sheetId, event.selection))
  onCleanup(() => listener.dispose())
  const current = workbook.value.id ? studio.getSelectionState(workbook.value.id) : undefined
  const sheetId = workbook.value.id ? studio.getWorkbookModel(workbook.value.id)?.activeSheetId : undefined
  if (current && sheetId && workbook.value.id) apply(workbook.value.id, sheetId, current)
}, { immediate: true, flush: 'sync' })

function rangeNotation(range: GridRange): string {
  return `${columnName(range.startColumn)}${range.startRow + 1}:${columnName(range.endColumn)}${range.endRow + 1}`
}

function openChartDialog(type?: unknown) {
  if (!canInsertMediaChart.value || type !== undefined && !isChartType(type)) return
  const sheet = activeSheet.value, studio = props.studio, unitId = workbook.value.id
  if (!sheet || !studio || !unitId) {
    emit('notify', { type: 'error', message: '图表命令上下文尚未绑定到活动工作簿。' })
    return
  }
  const bounds = selectionBounds(selectedRanges.value) ?? { startRow: 0, endRow: 3, startColumn: 0, endColumn: 2 }
  openInsertChart({ type: type ?? 'bar', source: { range: chartSourceFromGridRange(bounds), orientation: 'columns', sheetId: sheet.id },
    position: chartPositionForRange(bounds, sheet), size: { width: 480, height: 300 }, categoryField: 0, valueFields: [] })
}

function hyperlinkRequest(key: string): SheetHyperlinkRequest {
  const studio = props.studio, unitId = workbook.value.id
  const identity = { key, unitId, sheetId: activeSheetId.value, expectedUserId: userId.value }
  if (studio && !studio.isDisposed && unitId && studio.getWorkbookModel(unitId)) return { ...identity,
    expectedRevision: studio.getWorkbookRevision(unitId), expectedHistoryGeneration: studio.editor.history.captureSavepoint(unitId).generation }
  return { ...identity, expectedRevision: standaloneInputGeneration, expectedHistoryGeneration: standaloneInputGeneration + 1 }
}
function hyperlinkRequestCurrent(request: SheetHyperlinkRequest): boolean {
  if (!workbenchActive.value || props.studio?.isDisposed || editComposing.value) return false
  const current = hyperlinkRequest(request.key)
  return request.unitId === current.unitId && request.sheetId === current.sheetId && request.expectedUserId === current.expectedUserId
    && request.expectedRevision === current.expectedRevision && request.expectedHistoryGeneration === current.expectedHistoryGeneration
}
function hyperlinkAccess(key: string, target?: string): SheetHyperlinkAccess | undefined {
  const studio = props.studio, unitId = workbook.value.id, sheet = activeSheet.value, position = parseCellKey(key)
  if (!sheet || !position || !workbenchActive.value || sheet.chartSheet || editComposing.value || !canReadSheetContentOwner()) return undefined
  const { row, col } = position, merge = selectionMergeGeometry.value?.mergeAt(row, col)
  if (row < 0 || col < 0 || row >= sheet.rowCount || col >= sheet.columnCount) return undefined
  if (merge && (row !== merge.startRow || col !== merge.startColumn)) return undefined
  const range = { startRow: row, startCol: col, endRow: merge?.endRow ?? row, endCol: merge?.endColumn ?? col }
  const user = userId.value
  if (!canViewWorksheetProtection(sheet, user) || !canViewProtectedRanges(sheet, [range], user)) return undefined
  const model = studio && unitId ? studio.getWorkbookModel(unitId) : undefined
  if (studio && unitId) {
    try { studio.assertCanViewRange(unitId, sheet.id, range) } catch { return undefined }
  }
  const locked = (command: string) => !!studio?.getCommandDisabledReasons(command, unitId).length
  const resolved = target ? parseSheetHyperlinkTarget(target, model ?? workbook.value, id => studio?.getWorkbookModel(id)) : undefined
  const valid = !!resolved
  let editable = !!model && !contextReadOnly.value && !pivotRangePreviewActive.value && !conditionalRangePickerActive.value
    && nativeCellAllowed(key, 'edit') && !nativeSheetRestriction(sheet.nativeProtection ?? undefined, 'insertHyperlinks')
    && canSetSheetHyperlink(sheet, row, col, sheet.cells[key]?.formula)
    && canEditWorksheetProtection(sheet, user) && canEditProtectedRanges(sheet, [range], user)
  if (editable && studio && unitId) {
    try { studio.assertContentEditAllowed(unitId); studio.assertCanEditRange(unitId, sheet.id, range) } catch { editable = false }
  }
  const insert = editable && !locked(SHEET_HYPERLINK_OPERATIONS.insert) && !locked(SET_SHEET_HYPERLINK_COMMAND)
  const remove = editable && !locked(REMOVE_SHEET_HYPERLINK_COMMAND)
  let copy = false
  if (valid && typeof navigator !== 'undefined' && typeof navigator.clipboard?.writeText === 'function'
    && !locked('sheet.command.copy') && !locked(SHEET_HYPERLINK_OPERATIONS.copy)) {
    const capability = evaluateSheetClipboardCapabilities({ workbook: workbook.value, sheetId: sheet.id, selection: { ranges: [range] },
      userId: user, systemClipboardAvailable: true, active: workbenchActive.value, editing: !!editingKey.value,
      permission: props.clipboardPermission }).copy
    copy = !capability.disabled && !capability.hidden
  }
  return { insert, remove, valid, copy, open: valid && !locked(SHEET_HYPERLINK_OPERATIONS.open) }
}
function openHyperlinkDialog(): void {
  const studio = props.studio, sheet = activeSheet.value, unitId = workbook.value.id
  const key = hyperlinkSelectionKey()
  if (!studio || !sheet || !unitId || !canOpenHyperlinkDialog() || hyperlinkDialogOpen.value) return
  const session = editSession.value, draft = editValue.value, selection = editTextSelection.value
  const element = document.activeElement
  const fromInput = element instanceof HTMLTextAreaElement && element.closest('.canvas-cell-input, .formula-toolbar')
  const start = fromInput ? element.selectionStart : selection.start, end = fromInput ? element.selectionEnd : selection.end
  const textAnchor = session?.key === key ? spreadsheetCanvas.value?.captureLinkSelection(key, start, end) : undefined
  const user = studio.currentUserId
  if (!finishEdit() || !workbenchActive.value || studio !== props.studio || sheet.id !== activeSheetId.value || unitId !== workbook.value.id
    || studio.currentUserId !== user || editingKey.value || hyperlinkSelectionKey() !== key || !hyperlinkAccess(key)?.insert) return
  const cell = activeSheet.value?.cells[key], raw = cell?.rawValue ?? cell?.value, text = String(raw ?? '')
  hyperlinkCell.value = { ...hyperlinkRequest(key), unitId, studio }
  hyperlinkSelection.value = textAnchor
  restoreHyperlinkFocus = true
  hyperlinkShowLabel.value = !text
  const links = sheetRichTextHyperlinks(cell?.richText, text)
  hyperlinkLinks.value = links
  hyperlinkPicture.value = undefined
  hyperlinkSpan.value = undefined
  editingHyperlink.value = cell?.hyperlink ?? undefined
  hyperlinkTarget.value = editingHyperlink.value ?? ''
  hyperlinkDisplay.value = cell?.displayValue ?? cell?.value ?? ''
  hyperlinkTooltip.value = readSheetHyperlinkTooltip(cell) ?? ''
  if (session?.key === key && typeof raw === 'string') {
    const prefix = draft === "'" + text ? 1 : 0
    const first = Math.max(0, start - prefix), last = Math.min(text.length, end - prefix)
    const link = links.find(item => item.start <= first && item.end >= last && (item.end > first || first === text.length))
    if (link) loadRichHyperlink(link, text)
    else if (first < last && draft.slice(prefix) === text) {
      hyperlinkSpan.value = { start: first, end: last, expectedText: text }
      editingHyperlink.value = undefined
      hyperlinkTarget.value = ''
      hyperlinkDisplay.value = text.slice(first, last)
      hyperlinkTooltip.value = ''
    } else if (links[0]) loadRichHyperlink(links[0], text)
  } else if (links[0]) loadRichHyperlink(links[0], text)
  hyperlinkShowLabel.value = !!editingHyperlink.value || !text
  hyperlinkError.value = ''
  spreadsheetCanvas.value?.ensureVisible(key)
  hyperlinkDialogOpen.value = true
}

function loadRichHyperlink(link: SheetRichTextHyperlink, text: string): void {
  hyperlinkSpan.value = { start: link.start, end: link.end, linkId: link.id, expectedText: text }
  editingHyperlink.value = link.target
  hyperlinkTarget.value = link.target
  hyperlinkDisplay.value = link.display
  hyperlinkTooltip.value = link.tooltip ?? ''
  hyperlinkError.value = ''
}

function selectRichHyperlink(value: unknown): void {
  const target = hyperlinkCell.value, link = hyperlinkLinks.value.find(item => item.start === value)
  const cell = target && activeSheet.value?.id === target.sheetId ? activeSheet.value.cells[target.key] : undefined
  if (link && cell && target && hyperlinkDialogCurrent(target) && hyperlinkAccess(target.key)?.insert) {
    hyperlinkSelection.value = undefined
    hyperlinkShowLabel.value = true
    loadRichHyperlink(link, String(cell.rawValue ?? cell.value))
  }
}

function confirmHyperlinkDialog(): void {
  runHyperlinkCommand(SET_SHEET_HYPERLINK_COMMAND)
}

function deleteSelectedHyperlink(): void {
  runHyperlinkCommand(REMOVE_SHEET_HYPERLINK_COMMAND)
}

function openSelectedHyperlink(): void {
  const target = hyperlinkCell.value
  if (!target || !hyperlinkDialogCurrent(target)) return
  void dispatchHyperlinkUi(SHEET_HYPERLINK_OPERATIONS.open, target, hyperlinkSpan.value?.start, undefined, hyperlinkPicture.value?.pictureId).then(opened => {
    if (opened && hyperlinkCell.value === target) dismissHyperlinkEditor(true)
  })
}

function linkAtAddress(key: string, offset?: number, pictureId?: string): SheetHyperlinkHit | undefined {
  const sheet = activeSheet.value
  if (!sheet || !hyperlinkAccess(key)) return
  const cell = sheet.cells[key], text = String(cell?.rawValue ?? cell?.value ?? '')
  if (pictureId !== undefined) return sheetPictureLinkAt(cell, key, pictureId)
  const target = effectiveFormulaHyperlink(cell)
  if (offset === undefined && target) return { key, target, display: text }
  const links = sheetRichTextHyperlinks(cell?.richText, text)
  const link = offset === undefined ? links.length === 1 ? links[0] : undefined
    : links.find(item => item.start <= offset && offset < item.end)
  if (link) return { key, target: link.target, offset: link.start, linkId: link.id, display: link.display, tooltip: link.tooltip }
}
function runHyperlinkUiCommand(command: SheetHyperlinkUiCommand, request: SheetHyperlinkRequest & SheetHyperlinkUiInput): boolean | Promise<boolean> {
  if (!hyperlinkRequestCurrent(request)) return false
  const { key, offset } = request
  if (command === SHEET_HYPERLINK_OPERATIONS.insert && !request.preview && offset === undefined && request.pictureId === undefined) {
    if (hyperlinkDialogOpen.value || hyperlinkSelectionKey() !== key || !canOpenHyperlinkDialog()) return false
    openHyperlinkDialog()
    return hyperlinkDialogOpen.value
  }
  const hit = linkAtAddress(key, offset, request.pictureId)
  if (!hit || !hyperlinkRequestCurrent(request)) return false
  if (command === SHEET_HYPERLINK_OPERATIONS.copy) return writeHyperlinkClipboard(hit, request)
  if (command === SHEET_HYPERLINK_OPERATIONS.insert) {
    if (hyperlinkDialogOpen.value) return false
    editLinkAtHit(hit, request)
    return hyperlinkDialogOpen.value
  }
  if (request.preview && !currentHoverLink(hit, request)?.access.open) return false
  if (!hyperlinkAccess(key) || props.studio?.getCommandDisabledReasons(SHEET_HYPERLINK_OPERATIONS.open, request.unitId).length) return false
  if (!hyperlinkRequestCurrent(request)) return false
  return navigateSheetHyperlink(hit.target)
}
async function dispatchHyperlinkUi(command: SheetHyperlinkUiCommand, request: SheetHyperlinkRequest, offset?: number, hit?: SheetHyperlinkHit, pictureId = hit?.pictureId): Promise<boolean> {
  try {
    if (!hyperlinkRequestCurrent(request)) return false
    const studio = props.studio
    const { key, unitId, sheetId, expectedUserId, expectedRevision, expectedHistoryGeneration } = request
    const input = Object.freeze({ key, unitId, sheetId, expectedUserId, expectedRevision, expectedHistoryGeneration,
      hostId: ribbonEditorOwner, offset, ...(pictureId && { pictureId }), preview: !!hit })
    if (hit && (hit.key !== request.key || hit.offset !== offset || !currentHoverLink(hit, request))) return false
    if (!studio) return await runHyperlinkUiCommand(command, input)
    const target = captureSheetHyperlinkUiCommandTarget(studio, command, input)
    if (!target) return false
    bindWorkbookCommandGuard(input, target.assertCurrent)
    return command === SHEET_HYPERLINK_OPERATIONS.copy
      ? await studio.executeCommand<SheetHyperlinkUiInput, boolean>(command, input)
      : studio.executeCommandSync<SheetHyperlinkUiInput, boolean>(command, input)
  } catch (error) {
    if (hyperlinkRequestCurrent(request)) emit('notify', { type: 'warning', message: error instanceof Error ? error.message : '无法执行超链接操作。' })
    return false
  }
}
function openCellHyperlink(key: string, offset?: number, hit?: SheetHyperlinkHit, request?: SheetHyperlinkRequest): void {
  if (hit && !request || request && request.key !== key || !activeSheet.value) return
  void dispatchHyperlinkUi(SHEET_HYPERLINK_OPERATIONS.open, request ?? hyperlinkRequest(sheetCellContentKey(activeSheet.value, key)), offset, hit)
}
function editHoveredHyperlink(key: string, offset: number | undefined, hit: SheetHyperlinkHit, request: SheetHyperlinkRequest): void {
  if (request.key === key) void dispatchHyperlinkUi(SHEET_HYPERLINK_OPERATIONS.insert, request, offset, hit)
}
function copyHoveredHyperlink(hit: SheetHyperlinkHit, request: SheetHyperlinkRequest): void {
  void dispatchHyperlinkUi(SHEET_HYPERLINK_OPERATIONS.copy, request, hit.offset, hit)
}

function executeSheetContextCommand(commandId: string, params?: unknown): void {
  if (commandId === SHEET_CELL_NOTE_COMMANDS.open || commandId === SHEET_CELL_THREAD_COMMANDS.open) { showCellComment(commandId, params); return }
  if (SHEET_TABLE_STRUCTURE_UI_COMMANDS.includes(commandId)) { tableRowActions.run(commandId, params); return }
  if (commandId === OPEN_SHEET_TABLE_SETTINGS_OPERATION) { spreadsheetCanvas.value?.openTableSettings(params); return }
  if (commandId === 'sheet.operation.open-table-calculated-column') {
    if (typeof params === 'object' && params !== null && 'tableId' in params && typeof params.tableId === 'string'
      && 'unitId' in params && params.unitId === workbook.value.id && 'sheetId' in params && params.sheetId === activeSheetId.value
      && props.studio && 'expectedRevision' in params && params.expectedRevision === props.studio.getWorkbookRevision(workbook.value.id!)
      && 'expectedUserId' in params && params.expectedUserId === props.studio.currentUserId
      && 'expectedHistoryGeneration' in params && params.expectedHistoryGeneration === props.studio.editor.history.captureSavepoint(workbook.value.id!).generation) openDataPanel('filter', undefined, params.tableId)
    return
  }
  void executeRibbon(commandId, params)
}
const tableRowActions = useSheetTableRowActions({
  state: () => ({ studio: props.studio, unitId: workbook.value.id, sheetId: activeSheetId.value, userId: userId.value,
    active: workbenchActive.value, blocked: tableHostBlocked.value || !!tableSelectorOpen.value || dataPanelOpen.value }),
  finishEdit: () => !editComposing.value && finishEdit(),
  refresh: (studio, unitId, current) => {
    const model = studio.getWorkbookModel(unitId)
    if (!model || !current()) return
    applyExternalWorkbook(readStudioWorkbookView(model))
    if (current()) commitHistory({ prepared: true, syncSelection: false, current })
  },
  focus: () => { if (!editingKey.value && !editComposing.value) spreadsheetCanvas.value?.focus() },
  notify: message => emit('notify', { type: 'error', message }),
})
const tableInputConfirmation = useSheetTableInputConfirmation({
  state: () => {
    return { studio: props.studio, unitId: workbook.value.id, sheetId: activeSheetId.value, userId: userId.value,
      active: workbenchActive.value, blocked: tableHostBlocked.value || !!tableSelectorOpen.value,
      contentOwner: toRaw(workbook.value), contentVersion: standaloneInputGeneration, selectionSignature: inputNavigationState(),
      // Identity watchers do not need the draft journal. Capture it only for a
      // confirmation/retry guard, keeping native input off the full-trace path.
      get draftSignature() {
        const trace = editRecorder?.trace
        return JSON.stringify({ key: editingKey.value, sessionId: editSession.value?.sessionId, value: editValue.value,
          trace, inlineFormats: trace ? editInlineDraft?.formats(trace) : undefined })
      } }
  },
  restoreFocus: () => { if (editSession.value) restoreCellInputFocus(editSession.value); else spreadsheetCanvas.value?.focus() },
  notify: message => emit('notify', { type: 'error', message }),
})

function navigateSheetHyperlink(target: string): boolean {
  const studio = props.studio
  const source = studio?.getWorkbookModel(workbook.value.id ?? '') ?? workbook.value
  const resolved = parseSheetHyperlinkTarget(target, source, id => studio?.getWorkbookModel(id))
  if (!resolved) {
    emit('notify', { type: 'warning', message: '此超链接目标不存在或无效。' })
    return false
  }
  if (resolved.type === 'external') {
    const safeUrl = normalizeExternalSheetHyperlink(resolved.url)
    if (!safeUrl) return false
    window.open(safeUrl, '_blank', 'noopener,noreferrer')
    return true
  }
  if (resolved.unitId && resolved.unitId !== workbook.value.id) {
    try { return !!studio && !!source.id && !!FOffice.newAPI(studio).getWorkbook(source.id)?.navigateToSheetHyperlink(target) }
    catch (error) { emit('notify', { type: 'warning', message: error instanceof Error ? error.message : '无法打开目标工作簿。' }) }
    return false
  }
  return revealWorkbookRange(resolved.sheetId, sheetHyperlinkTargetIncludesSelection(target) ? resolved.range : undefined)
}

/** Recheck the expanded merge extent on both sides of the sheet activation. For axis
 * revisions reveal the primary rather than scrolling to the last column or row. */
function revealWorkbookRange(sheetId: string, range?: CellRange, guard?: () => boolean, wholeAxis = false, additional: readonly CellRange[] = []): boolean {
  const studio = props.studio
  const sheet = workbook.value.sheets.find(candidate => candidate.id === sheetId)
  if (!sheet || sheet.visible === false) {
    if (!guard) emit('notify', { type: 'warning', message: '超链接目标工作表当前不可用。' })
    return false
  }
  const user = userId.value, unitId = workbook.value.id
  if (range && sheet.chartSheet) return false
  const geometry = range && (sheet.id === activeSheetId.value && selectionMergeGeometry.value
    ? selectionMergeGeometry.value : new SpreadsheetGeometry({ ...sheet, cells: {} }))
  const destinations = geometry && range ? [range, ...additional].map(area => sheetLinkDestination(geometry, area)) : []
  const destination = destinations[0]
  const allowed = () => {
    if (studio !== props.studio || user !== userId.value || unitId !== workbook.value.id || !workbenchActive.value) return false
    const current = workbook.value.sheets.find(item => item.id === sheet.id)
    if (!current || current.visible === false || !canViewWorksheetProtection(current, user)) return false
    try {
      if (studio && unitId) studio.assertCanViewWorksheet(unitId, sheet.id)
      if (!destinations.length) return true
      const scopes = destinations.map(item => item.permissionRange)
      if (!canViewProtectedRanges(current, scopes, user)) return false
      if (current.nativeProtection?.flags.sheet) {
        const model = readWorkbookModel(), target = model?.sheets.find(item => item.id === sheet.id)
        if (!model || !target || scopes.some(scope => !canNativeRangeSelect(model, target, scope))) return false
      }
      if (studio && unitId) for (const scope of scopes) studio.assertCanViewRange(unitId, sheet.id, scope)
    }
    catch { return false }
    return true
  }
  if (!allowed() || guard && !guard()) {
    if (!guard) emit('notify', { type: 'warning', message: '当前用户没有查看目标工作表或区域的权限。' })
    return false
  }
  if (!activateSheet(sheet.id) || activeSheetId.value !== sheet.id || !allowed() || guard && !guard()) return false
  if (!destination) return true
  const { key, selection } = destination
  selectedKey.value = key
  selectionAnchor.value = key
  activeSelectionIndex.value = 0
  selectedRanges.value = destinations.map(item => item.selection)
  syncApiSelection()
  const current = () => activeSheetId.value === sheet.id && selectedKey.value === key
    && selectedRanges.value.length === destinations.length && destinations.every(({ selection: area }, index) => {
      const selected = selectedRanges.value[index]
      return selected && selected.startRow === area.startRow && selected.startColumn === area.startColumn
        && selected.endRow === area.endRow && selected.endColumn === area.endColumn
    }) && allowed()
  if (!current() || guard && !guard()) return false
  void nextTick(() => { if (current() && !editingKey.value) spreadsheetCanvas.value?.ensureVisible(key, wholeAxis ? undefined : selection) })
  return true
}

function currentHoverLink(hit: SheetHyperlinkHit, request: SheetHyperlinkRequest) {
  if (editingKey.value || hyperlinkDialogOpen.value || request.key !== hit.key || !hyperlinkRequestCurrent(request)) return undefined
  const cell = activeSheet.value?.cells[hit.key]
  if (!cell) return undefined
  const text = String(cell.rawValue ?? cell.value ?? '')
  let span: SheetHyperlinkSpan | SheetPictureLinkSelection | undefined
  if (hit.pictureId !== undefined) {
    const picture = sheetPictureLinkAt(cell, hit.key, hit.pictureId)
    if (!picture || hit.offset !== undefined || picture.target !== hit.target || picture.linkId !== hit.linkId
      || picture.tooltip !== hit.tooltip || picture.display !== hit.display) return undefined
    span = { pictureId: hit.pictureId, expectedTarget: hit.target, linkId: hit.linkId }
  } else {
    span = sheetHyperlinkHitSpan(hit, text, cell.richText)
    if (hit.offset === undefined ? effectiveFormulaHyperlink(cell) !== hit.target : !span) return undefined
  }
  const access = hyperlinkAccess(hit.key, hit.target)
  if (!access || !hyperlinkRequestCurrent(request)) return undefined
  return { access, span }
}
function editLinkAtHit(hit: SheetHyperlinkHit, request: SheetHyperlinkRequest): void {
  const { key, offset } = hit
  if (!currentHoverLink(hit, request)?.access.insert) return
  selectCell(key)
  if (!hyperlinkRequestCurrent(request) || hyperlinkSelectionKey() !== key) return
  openHyperlinkDialog()
  if (!hyperlinkDialogOpen.value) return
  if (hit.pictureId !== undefined) {
    const image = sheetPictureLinkAt(activeSheet.value?.cells[key], key, hit.pictureId)
    if (!image || !hyperlinkRequestCurrent(request) || image.target !== hit.target || image.linkId !== hit.linkId) {
      dismissHyperlinkEditor(false)
      return
    }
    hyperlinkPicture.value = { pictureId: hit.pictureId, expectedTarget: image.target, linkId: image.linkId }
    hyperlinkSpan.value = undefined
    hyperlinkLinks.value = []
    hyperlinkShowLabel.value = false
    editingHyperlink.value = hyperlinkTarget.value = image.target
    hyperlinkTooltip.value = image.tooltip ?? ''
    hyperlinkDisplay.value = ''
    return
  }
  if (offset === undefined) return
  const link = hyperlinkLinks.value.find(item => item.start === offset && item.id === hit.linkId && item.target === hit.target)
  if (!link) { hyperlinkDialogOpen.value = false; return }
  const cell = activeSheet.value?.cells[key]
  loadRichHyperlink(link, String(cell?.rawValue ?? cell?.value ?? ''))
}
async function writeHyperlinkClipboard(hit: SheetHyperlinkHit, request: SheetHyperlinkRequest): Promise<boolean> {
  const studio = props.studio
  if (!currentHoverLink(hit, request)?.access.copy || studio !== props.studio) return false
  const text = sheetHyperlinkCopyText(hit.target, window.location.href)
  if (!text) return false
  try {
    if (studio && request.unitId) studio.assertCanCopyContent(request.unitId)
    if (studio !== props.studio || !currentHoverLink(hit, request)?.access.copy) return false
    await navigator.clipboard.writeText(text)
    if (studio === props.studio && hyperlinkRequestCurrent(request)) emit('notify', { type: 'info', message: hyperlinkLabels.value.copied })
    return true
  } catch (error) {
    if (studio === props.studio && hyperlinkRequestCurrent(request)) emit('notify', { type: 'error', message: error instanceof Error ? error.message : '无法复制链接。' })
    return false
  }
}
function removeHoveredHyperlink(hit: SheetHyperlinkHit, request: SheetHyperlinkRequest): void {
  const studio = props.studio, unitId = request.unitId
  if (!studio || !unitId) return
  const current = currentHoverLink(hit, request)
  if (!current?.access.remove || props.studio !== studio) return
  try {
    if (publishHyperlink({ ...request, studio, unitId }, REMOVE_SHEET_HYPERLINK_COMMAND, current.span)
      && !editingKey.value && !editComposing.value) spreadsheetCanvas.value?.focus()
  } catch (error) { emit('notify', { type: 'error', message: error instanceof Error ? error.message : '无法移除链接。' }) }
}

function hyperlinkSelectionKey(): string {
  const range = selectedRanges.value[activeSelectionIndex.value] ?? selectedRanges.value.at(-1)
  const key = editingKey.value ?? (range ? `${columnName(range.startColumn)}${range.startRow + 1}` : selectedKey.value)
  return activeSheet.value ? sheetCellContentKey(activeSheet.value, key) : key
}

function canOpenHyperlinkDialog(): boolean {
  const sheet = activeSheet.value
  if (!props.studio || !workbook.value.id || !sheet || !workbenchActive.value || editComposing.value) return false
  if (sheet.chartSheet || editingKey.value && editTextSelection.value.host === 'formula') return false
  return !!hyperlinkAccess(hyperlinkSelectionKey())?.insert
}

type HyperlinkEditorTarget = NonNullable<typeof hyperlinkCell.value>
type HyperlinkMutation = typeof SET_SHEET_HYPERLINK_COMMAND | typeof REMOVE_SHEET_HYPERLINK_COMMAND
function hyperlinkDialogCurrent(target: HyperlinkEditorTarget): boolean {
  return target.studio === props.studio && hyperlinkRequestCurrent(target) && !editingKey.value
}
function publishHyperlink(target: HyperlinkEditorTarget, commandId: HyperlinkMutation, span?: SheetHyperlinkSpan | SheetPictureLinkSelection): boolean {
  const { studio, unitId, sheetId, key } = target, position = parseCellKey(key)
  if (!position || !hyperlinkDialogCurrent(target)) return false
  const access = hyperlinkAccess(key)
  if (!(commandId === SET_SHEET_HYPERLINK_COMMAND ? access?.insert : access?.remove) || !hyperlinkDialogCurrent(target)) return false
  const frozenSpan = span && Object.freeze({ ...span })
  const navigation = studio.workbenchNavigationGeneration
  const params = Object.freeze({ unitId, sheetId, row: position.row, col: position.col,
    ...(commandId === SET_SHEET_HYPERLINK_COMMAND ? { draft: Object.freeze({ target: hyperlinkTarget.value,
      display: hyperlinkDisplay.value, tooltip: hyperlinkTooltip.value, span: frozenSpan }) } : { span: frozenSpan }),
  })
  const updated = studio.executeCommandSync(commandId, bindWorkbookCommandGuard(params, () => {
    const allowed = hyperlinkDialogCurrent(target) && hyperlinkAccess(key)
    if (!allowed || !(commandId === SET_SHEET_HYPERLINK_COMMAND ? allowed.insert : allowed.remove)
      || studio.workbenchNavigationGeneration !== navigation || studio.activeWorkbookId !== unitId
      || studio.editor.state.activeKind !== 'workbook' || studio.getWorkbookModel(unitId)?.activeSheetId !== sheetId
      || !hyperlinkDialogCurrent(target)) throw new Error('超链接的工作表、用户、权限或内容已更改。')
  }))
  const current = () => workbenchActive.value && !studio.isDisposed && props.studio === studio && unitId === workbook.value.id
    && studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook' && studio.workbenchNavigationGeneration === navigation
    && sheetId === activeSheetId.value && studio.currentUserId === target.expectedUserId
  if (!updated || !current()) return false
  const model = studio.getWorkbookModel(unitId)
  if (!model) return false
  applyExternalWorkbook(readStudioWorkbookView(model, studio))
  commitHistory({ prepared: commandId === REMOVE_SHEET_HYPERLINK_COMMAND, syncSelection: false, current })
  return current()
}
function runHyperlinkCommand(commandId: HyperlinkMutation): void {
  const target = hyperlinkCell.value
  if (!target) return
  try {
    if (!publishHyperlink(target, commandId, hyperlinkPicture.value ?? hyperlinkSpan.value)) {
      hyperlinkError.value = '单元格或权限已更改，请重新打开超链接。'
      return
    }
    hyperlinkDialogOpen.value = false
  } catch (error) {
    hyperlinkError.value = error instanceof Error ? error.message : '无法修改超链接。'
  }
}

function getSlicer(id: string): SlicerModel | undefined {
  const model = readPivotTablePanelWorkbook(pivotPanelHost), view = model?.slicers?.find(view => view.id === id && view.hostSheetId === activeSheetId.value)
  if (!model || !view) return undefined
  assertSlicerViewPermission(model, view, userId.value, false)
  return view
}

async function refreshSlicerView() {
  if (!props.studio || !workbook.value.id) return
  const model = props.studio.getWorkbookModel(workbook.value.id)
  if (model) {
    workbook.value = readStudioWorkbookView(model)
    commitHistory({ prepared: true })
  }
}

function slicerCanvasCommandInput(owner: PivotTablePanelOwner, id: string) {
  return { ...owner.context(), unitId: owner.unitId, hostSheetId: owner.sheetId, slicerId: id }
}
async function runSlicerCanvasCommand(id: string,
  build: (owner: PivotTablePanelOwner, view: SlicerModel, model: WorkbookModel) => SlicerPanelCommand,
  expectedRevision?: number, readsSource = false): Promise<void> {
  if (!activeSheet.value || !workbenchActive.value || contextReadOnly.value) return
  let owner: PivotTablePanelOwner | undefined
  try {
    owner = capturePivotTablePanelOwner(pivotPanelHost)
    if (expectedRevision !== undefined && expectedRevision !== owner.revision) throw new Error('切片器的成员窗口或绘图版本已更改。')
    const model = owner.getWorkbook(), view = model.slicers?.find(view => view.id === id && view.hostSheetId === owner!.sheetId)
    if (!view) throw new Error('切片器所属的工作簿、工作表或对象已被删除。')
    assertSlicerViewPermission(model, view, owner.userId, true)
    if (readsSource) assertSlicerSourceReadPermission(model, view, owner.userId)
    const accepted = await owner.execute(build(owner, view, model))
    if (!accepted || !owner.current(true)) return
    if (owner.studio) {
      const studio = owner.studio, unitId = owner.unitId, captured = owner
      const current = () => captured.sameTarget() && props.studio === studio && workbook.value.id === unitId
      const published = studio.getWorkbookModel(unitId)
      if (published && current()) {
        applyExternalWorkbook(readStudioWorkbookView(published))
        if (current()) commitHistory({ prepared: true, current, syncSelection: false })
      }
    }
  } catch (error) {
    if (workbenchActive.value && (!owner || owner.sameTarget())) emit('notify', { type: 'error', message: error instanceof Error ? error.message : '切片器更新失败' })
  } finally { owner?.revoke() }
}
async function updateSlicerPresentation(id: string, patch: import('../features/slicer/slicer-engine').SlicerPresentationPatch, expectedRevision?: number) {
  await runSlicerCanvasCommand(id, owner => ({ id: 'sheet.command.update-slicer-presentation', input: { ...slicerCanvasCommandInput(owner, id), patch } }), expectedRevision)
}

async function handleSlicerItem(payload: { slicerId: string; value: string; index: number; anchorIndex?: number; ctrlKey: boolean; metaKey: boolean; shiftKey: boolean; multiSelect: boolean; expectedRevision?: number }) {
  await runSlicerCanvasCommand(payload.slicerId, (owner, view, model) => {
    const state = slicerControlItemStates(getSlicerItems(model, view, officeRegion.value), readSlicerItemState(model, view), payload)
    return { id: 'sheet.command.set-slicer-item-states', input: { ...slicerCanvasCommandInput(owner, view.id), ...state } }
  }, payload.expectedRevision, true)
}

async function clearSlicer(id: string, expectedRevision?: number) {
  await runSlicerCanvasCommand(id, owner => ({ id: 'sheet.command.clear-slicer-filter', input: slicerCanvasCommandInput(owner, id) }), expectedRevision)
}

function requestSlicerWindow(payload: { slicerId: string; start: number; count: number; expectedRevision?: number }): void {
  if (!workbenchActive.value || !activeSheet.value) return
  const studio = props.studio, unitId = workbook.value.id
  if (studio && (!unitId || studio.isDisposed || studio.activeWorkbookId !== unitId || studio.editor.state.activeKind !== 'workbook'
    || studio.getWorkbookModel(unitId)?.activeSheetId !== activeSheetId.value)) return
  const revision = studio ? studio.getWorkbookRevision(unitId!) : standaloneInputGeneration
  if (payload.expectedRevision !== undefined && payload.expectedRevision !== revision) return
  slicerCanvasData.request(payload.slicerId, payload.start, payload.count)
}

async function setSlicerTimelineRange(payload: { slicerId: string; range: import('../domain/timeline-filters.ts').ITimelineRange; expectedRevision?: number }) {
  await runSlicerCanvasCommand(payload.slicerId, owner => ({ id: SLICER_PUBLIC_COMMANDS.dateRange,
    input: { ...slicerCanvasCommandInput(owner, payload.slicerId), range: payload.range } }), payload.expectedRevision)
}

function openSlicerSettings(id: string) { selectSlicer(id); slicerInsertionTarget.value = undefined; slicerPanelSection.value = 'settings'; slicerPanelOpen.value = true }
function openSlicerConnections(id: string) {
  const control = getSlicer(id)
  if (!control || control.tableId) return
  selectSlicer(id); slicerInsertionTarget.value = undefined; slicerPanelSection.value = 'connections'; slicerPanelOpen.value = true
}
function dispatchSlicerDialog(raw: unknown): boolean {
  try {
    const input = sheetSlicerUiInput(raw), studio = props.studio, unitId = workbook.value.id
    if (input.hostId !== undefined && input.hostId !== ribbonEditorOwner || input.unitId !== undefined && input.unitId !== unitId
      || input.sheetId !== undefined && input.sheetId !== activeSheet.value?.id) return false
    if (!studio) return input.expectedHistoryGeneration === undefined && input.expectedRevision === undefined
      && (input.expectedUserId === undefined || input.expectedUserId === userId.value) && openSlicerPanel(input)
    if (studio.isDisposed || !unitId) return false
    const assertInput = captureSheetSlicerUiInput(raw), guard = workbookCommandGuard(raw)
    const request = bindWorkbookCommandGuard({ ...input, unitId, hostId: ribbonEditorOwner }, () => {
      guard?.()
      assertInput()
    })
    return studio.executeCommandSync<SheetSlicerUiInput, boolean>(SHEET_SLICER_INSERT_DIALOG, request)
  } catch { return false }
}
function openSlicerPanel(input: Readonly<SheetSlicerUiInput>): boolean {
  const permitted = () => !slicerPanelOpen.value && (input.control ? canOpenSlicerInsertion(input.control, input)
    : canOpenSlicerInsertion('slicer', input) || canOpenSlicerInsertion('timeline', input))
  if (!permitted()) return false
  const source = slicerDialogSource(input), studio = props.studio, unitId = workbook.value.id, sheetId = activeSheetId.value, user = userId.value
  if (!source || !finishEdit() || studio !== props.studio || unitId !== workbook.value.id || sheetId !== activeSheetId.value
    || user !== userId.value || !permitted() || !sameSheetSlicerInsertSource(source, slicerDialogSource(input))) return false
  selectedSlicerId.value = ''
  slicerInsertionTarget.value = { ...source }
  slicerInsertionOptions.value = input
  slicerPanelSection.value = 'settings'
  slicerKind.value = input.control ?? 'slicer'
  slicerPanelOpen.value = true
  return true
}
watch(slicerPanelOpen, open => { if (!open) slicerInsertionOptions.value = undefined }, { flush: 'sync' })
function slicerRibbonIntentId(params: unknown): string | undefined {
  if (typeof params !== 'object' || !params || !('slicerId' in params) || typeof params.slicerId !== 'string') return undefined
  return slicerRibbonControl.value?.id === params.slicerId ? params.slicerId : undefined
}
function slicerInsertionPlacement(kind: 'slicer' | 'timeline') {
  return slicerDialogPlacement(kind, spreadsheetCanvas.value?.getViewport(), selectionMergeGeometry.value)
}
async function handleSlicerPanelChanged(id: string) {
  const insertion = slicerInsertionOptions.value, unitId = workbook.value.id, sheetId = activeSheetId.value, studio = props.studio
  if (!insertion) selectedSlicerId.value = id
  await refreshSlicerView()
  if (!insertion || studio !== props.studio || studio?.isDisposed || !workbenchActive.value || unitId !== workbook.value.id
    || sheetId !== activeSheetId.value || !workbook.value.slicers?.some(view => view.id === id && view.hostSheetId === sheetId)) return
  selectSlicer(id)
}
function handleSlicerPanelClosed(owner?: SlicerPanelOwner): void {
  if (!owner) return
  void nextTick(() => {
    if (props.studio !== owner.studio || (workbook.value.id ?? detachedFormulaDocumentId) !== owner.target.workbookId || activeSheetId.value !== owner.target.sheetId
      || !slicerPanelOwnerCurrent(owner, true) || !workbenchActive.value || slicerPanelOpen.value || editingKey.value || editComposing.value
      || imageUiOpen.value || (!!watermarkUi.pending.value || printPending.value || shapeUiOpen.value) || rangeThemePending.value || cellShiftPending.value || mergeRequest.value || painterRequest.value) return
    spreadsheetCanvas.value?.focus()
  })
}
function moveSlicer(payload: { slicerId: string; left: number; top: number }) {
  const info = getSlicer(payload.slicerId)
  if (!info || info.lockedPosition || !activeSheet.value) return
  const bounds = resolveSlicerBounds(info, new SpreadsheetGeometry(activeSheet.value))
  void updateSlicerPresentation(payload.slicerId, { layout: { ...bounds, left: payload.left, top: payload.top } })
}
function resizeSlicer(payload: { slicerId: string; width: number; height: number }) {
  const info = getSlicer(payload.slicerId)
  if (!info || info.lockedPosition || !activeSheet.value) return
  const bounds = resolveSlicerBounds(info, new SpreadsheetGeometry(activeSheet.value))
  const height = info.drawing?.keepRatio ? payload.width * bounds.height / bounds.width : payload.height
  void updateSlicerPresentation(payload.slicerId, { layout: { ...bounds, width: payload.width, height } })
}
function transformSlicer(payload: { slicerId: string; geometry: SheetDrawingAffineGeometry; expectedRevision?: number }) {
  const control = getSlicer(payload.slicerId)
  if (!control || control.lockedPosition) return
  void updateSlicerPresentation(payload.slicerId, { drawingGeometry: payload.geometry }, payload.expectedRevision)
}
function scrollSlicerTo(payload: { slicerId: string; position: number; expectedRevision?: number }) {
  const info = getSlicer(payload.slicerId)
  if (!info) return
  void updateSlicerPresentation(payload.slicerId, info.type === 'timeline' ? { scrollPosition: payload.position } : { startItem: payload.position }, payload.expectedRevision)
}

async function updateChartLayout(payload: ChartLayoutChange): Promise<void> {
  const studio = props.studio, unitId = workbook.value.id
  if (!studio || !unitId) return
  await applyChartChange(payload.chartId, () => studio.executeCommand('sheet.command.update-chart', {
    unitId, chartId: payload.chartId, patch: payload.patch, expectedRevision: payload.expectedRevision,
  }))
}

async function applyChartChange(chartId: string, change: (chart: FChart) => Promise<boolean>, applied?: () => void): Promise<void> {
  const studio = props.studio, unitId = workbook.value.id, sheetId = activeSheet.value?.id
  if (!studio || !unitId || !sheetId || !workbenchActive.value) return
  const current = (): boolean => props.studio === studio && workbook.value.id === unitId && activeSheet.value?.id === sheetId
    && workbenchActive.value && studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook'
    && studio.getWorkbookModel(unitId)?.activeSheetId === sheetId
  try {
    const chart = FOffice.newAPI(studio).getWorkbook(unitId)?.getSheetBySheetId(sheetId)?.getChartById(chartId)
    if (!chart) throw new Error('图表所属的工作簿、工作表或图表已被删除。')
    if (!await change(chart)) throw new Error('图表操作未能提交。')
    if (!current()) return
    const model = studio.getWorkbookModel(unitId)
    if (model) applyExternalWorkbook(readStudioWorkbookView(model))
    if (current()) applied?.()
  } catch (reason) {
    if (current()) emit('notify', { type: 'error', message: reason instanceof Error ? reason.message : String(reason) })
  }
}

function openFocusedChartPanel(target: ChartObjectTarget, route?: ChartEditPanelRoute): boolean {
  const studio = props.studio
  if (!studio || !workbenchActive.value || workbook.value.id !== target.unitId || activeSheet.value?.id !== target.sheetId
    || studio.activeWorkbookId !== target.unitId || studio.editor.state.activeKind !== 'workbook'
    || studio.getWorkbookRevision(target.unitId) !== target.expectedRevision) return false
  const chart = studio.getWorkbookModel(target.unitId)?.charts?.find(chart => chart.id === target.chartId && chart.sheetId === target.sheetId)
  if (!chart || JSON.stringify(chart) !== target.snapshot) return false
  selectChart(target.chartId)
  return openChartEditor(chart, route) && chartEditorOpen.value && chartEditorContext.value?.chartId === target.chartId
}
function handleChartObjectChange(change: ChartObjectChange): void {
  const studio = props.studio
  if (!studio || !workbenchActive.value || workbook.value.id !== change.unitId || activeSheet.value?.id !== change.sheetId) return
  const model = studio.getWorkbookModel(change.unitId)
  if (model) applyExternalWorkbook(readStudioWorkbookView(model))
  if (change.action === 'paste') selectChart(change.chartId)
  if (change.action === 'delete') {
    if (focusedChartId.value === change.chartId) focusedChartId.value = null
    if (chartEditorContext.value?.chartId === change.chartId) chartEditorContext.value.setOpen(false)
  }
}

async function removeChart(chartId: string) {
  const studio = props.studio, unitId = workbook.value.id, sheetId = activeSheet.value?.id
  if (!studio || !unitId || !sheetId) return
  try {
    if (await studio.executeCommand(CHART_OBJECT_COMMANDS.delete, { unitId, sheetId, chartId, expectedRevision: studio.getWorkbookRevision(unitId) })) {
      handleChartObjectChange({ unitId, sheetId, chartId, action: 'delete' })
    }
  } catch (reason) { emit('notify', { type: 'error', message: reason instanceof Error ? reason.message : String(reason) }) }
}

function setCellValue(key: string, value: string, region: string = officeRegion.value, date1904 = activeDate1904.value,
  currentYear = new Date().getFullYear(), session?: SheetCellEditSession, editTrace?: SheetCellInputEditTrace, inlineFormats?: SheetCellInlineFormatEdit[],
  navigation?: 'tab' | 'shift-tab', commandInput?: SheetCellInputCommandInput,
  retry?: (input: SheetCellInputCommandInput) => void, arrayRange?: SheetCellInputCommandInput['arrayRange']): SheetCellInputCommandResult | undefined {
  const sheet = activeSheet.value
  if (!sheet || sheet.chartSheet) return undefined
  const unitId = workbook.value.id, [column, row] = splitKey(key)
  const input: SheetCellInputCommandInput = commandInput ?? { unitId: unitId ?? 'standalone-input', sheetId: sheet.id,
    row: row - 1, column, input: value, region, date1904, currentYear, ...(session ? { session } : {}), ...(editTrace ? { editTrace } : {}),
    ...(inlineFormats?.length ? { inlineFormats } : {}), ...(navigation ? { navigation } : {}), ...(arrayRange ? { arrayRange } : {}) }
  const studio = props.studio
  const sameTarget = () => props.studio === studio && workbook.value.id === unitId && activeSheetId.value === sheet.id
    && workbenchActive.value && (!studio || !unitId || studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook'
      && studio.getWorkbookModel(unitId)?.activeSheetId === sheet.id)
  try {
    let result: SheetCellInputCommandResult
    if (studio && unitId) {
      result = studio.executeCommandSync(COMMIT_SHEET_CELL_INPUT_COMMAND,
        session && session === editSession.value ? bindSheetExternalFormulaPicks(input, externalFormulaPicks) : input)
      if (!result.accepted) {
        emit('notify', { type: result.reason === 'conflict' ? 'warning' : 'error', message: result.message ?? '单元格编辑未能提交。' })
        return undefined
      }
      // Observers may have switched units or started another edit after the committed transaction.
      if (!sameTarget()) return result
      const model = studio.getWorkbookModel(unitId)
      if (!model) return undefined
      applyExternalWorkbook(readStudioWorkbookView(model))
    } else {
      const before = applyExcelWorkbookView(createBlankWorkbook(), workbook.value, region)
      before.id = input.unitId
      const standaloneView = workbook.value, draftState = inputNavigationState(), guard = workbookCommandGuard(input)
      const currentStandalone = () => {
        guard?.()
        if (!sameTarget() || workbook.value !== standaloneView || inputNavigationState() !== draftState) throw new Error('输入宿主、选区或内容已更改。')
      }
      currentStandalone()
      const [primaryColumn, primaryRow] = splitKey(selectedKey.value)
      const transactionInput = !unitId && input.session ? { ...input, session: { ...input.session, documentId: input.unitId } } : input
      const plan = planSheetCellInputTransaction({ ...before, date1904 }, transactionInput, { region, currentYear, userId: userId.value, nativeEditableRangeAccess: nativeRangeAccess() },
        { ranges: selectedModelRanges(), primary: { row: primaryRow - 1, column: primaryColumn } })
      assertNativeWorkbookChanges(before, plan.workbook, false, nativeRangeAccess())
      result = plan.result
      if (!result.accepted) {
        emit('notify', { type: result.reason === 'conflict' ? 'warning' : 'error', message: result.message ?? '单元格编辑未能提交。' })
        return undefined
      }
      currentStandalone()
      if (result.changed) {
        const next = toExcelWorkbookView(plan.workbook)
        next.id = unitId
        currentStandalone()
        refreshWorkbookViewAutoRowHeights(next, autoHeightBaseline, { measure: props.studio?.sheetTextMeasure ?? measureSpreadsheetText, region })
        applyCommandWorkbook(next)
      }
      if (plan.navigation) {
        const finalModel = result.changed ? applyExcelWorkbookView(plan.workbook, workbook.value, region) : plan.workbook
        const selection = resolveSheetCellInputNavigationSelection(finalModel, sheet.id, plan.navigation)
        if (selection.primary) {
          applyingShortcutSelection = true
          try {
            selectedRanges.value = selection.ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow,
              startColumn: range.startCol, endColumn: range.endCol, rangeType: range.rangeType }))
            selectedKey.value = `${columnName(selection.primary.column)}${selection.primary.row + 1}`; selectionAnchor.value = selectedKey.value
            activeSelectionIndex.value = selection.activeRangeIndex; standaloneSelectionTabStart = undefined
          } finally { applyingShortcutSelection = false }
          result = { ...result, selection: { ...selection.primary } }
        }
      }
    }
    const publishedView = workbook.value, revision = studio && unitId ? studio.getWorkbookRevision(unitId) : undefined
    const current = () => sameTarget() && workbook.value === publishedView
      && (!studio || !unitId || studio.getWorkbookRevision(unitId) === revision)
    if (result.issues.length) {
      const issue = result.issues[0]!
      emit('notify', { type: issue.severity === 'warning' ? 'warning' : 'info', message: `${issue.title}：${issue.message}` })
    }
    if (result.changed && current() && activeSheet.value) {
      const contentKey = sheetCellContentKey(activeSheet.value, key), cell = activeSheet.value.cells[contentKey]
      if (cell) emit('edit-cell', { sheetId: sheet.id, key: contentKey, cell: structuredClone(toRaw(cell)) })
      commitHistory({ prepared: true, formulasPrepared: !!studio && !!unitId, syncSelection: !studio || !unitId, current })
    }
    if (result.selection && current() && inputNavigationApplied(result)) spreadsheetCanvas.value?.ensureVisible(`${columnName(result.selection.column)}${result.selection.row + 1}`)
    return result
  } catch (error) {
    if (retry && tableInputConfirmation.request(error, input, retry)) return undefined
    emit('notify', { type: 'error', message: error instanceof Error ? error.message : '单元格编辑未能提交' })
    return undefined
  }
}

function inputNavigationApplied(result: SheetCellInputCommandResult): boolean {
  const studio = props.studio, unitId = workbook.value.id, selection = result.selection
  if (!selection) return false
  if (!studio || !unitId) {
    const range = selectedRanges.value[0]
    return selectedRanges.value.length === 1 && range?.startRow === selection.row && range.endRow === selection.row
      && range.startColumn === selection.column && range.endColumn === selection.column
      && selectedKey.value === `${columnName(selection.column)}${selection.row + 1}`
  }
  const actual = studio.getSelectionState(unitId, activeSheetId.value)
  const range = actual?.ranges[0]
  return actual?.primary?.row === selection.row && actual.primary.column === selection.column
    && actual.ranges.length === 1 && range?.startRow === selection.row && range.endRow === selection.row
    && range.startColumn === selection.column && range.endColumn === selection.column
}

async function recalculateWorkbook() {
  const workbookId = workbook.value.id, studio = props.studio, sheetId = activeSheetId.value, user = userId.value, region: string = officeRegion.value
  if (!workbookId || !studio) {
    await standaloneFormulas.request(true)
    return
  }
  const book = FOffice.newAPI(studio).getWorkbook(workbookId), revision = studio.getWorkbookRevision(workbookId)
  if (book) {
    book.recalculate()
    await book.waitForCalculation()
    if (props.studio !== studio || workbook.value.id !== workbookId || activeSheetId.value !== sheetId || userId.value !== user
      || officeRegion.value !== region || !workbenchActive.value || studio.getWorkbookRevision(workbookId) !== revision) return
    const model = studio.getWorkbookModel(workbookId)
    if (model) applyExternalWorkbook(readStudioWorkbookView(model))
  }
}

function splitKey(key: string): [number, number] {
  const match = key.match(/^([A-Z]+)(\d+)$/i)
  if (!match) return [0, 1]
  let column = 0
  for (const character of match[1].toUpperCase()) column = column * 26 + character.charCodeAt(0) - 64
  return [column - 1, Number(match[2])]
}

function nativeCellAllowed(key: string, action: 'edit' | 'showFormula'): boolean {
  const sheet = activeSheet.value, position = parseCellKey(key)
  if (!sheet?.nativeProtection?.flags.sheet || !position) return true
  const cell = sheetViewCellAt(sheet, position.row, position.col), protection = cell.protection
  if (action === 'showFormula') return protection?.hidden !== true || !cell.formula
  if (action === 'edit') {
    if (protection?.locked === false) return true
    const model = drawingWorkbook.value, target = model.sheets.find(item => item.id === sheet.id)
    return !!target && canNativeCellEdit(model, target, position.row, position.col, nativeRangeAccess())
  }
  return false
}

function nativeSelectionAllowed(ranges: readonly GridRange[]): boolean {
  const sheet = activeSheet.value
  if (!sheet || !nativeSheetRestriction(sheet.nativeProtection ?? undefined, 'selectLockedCells')
    && !nativeSheetRestriction(sheet.nativeProtection ?? undefined, 'selectUnlockedCells')) return true
  const model = drawingWorkbook.value, target = model.sheets.find(item => item.id === sheet.id)
  return !!target && ranges.every(range => canNativeRangeSelect(model, target, { startRow: range.startRow, endRow: range.endRow,
    startCol: range.startColumn, endCol: range.endColumn }))
}

function restoreNativeSheetViewState(sheet: ExcelWorkbook['sheets'][number] | undefined, state?: Partial<SheetViewState>): SheetViewState {
  const bounds = sheet ?? { rowCount: 0, columnCount: 0 }
  const next = normalizeSheetViewState(bounds, state)
  if (!sheet || !next.ranges.length || nativeSelectionAllowed(next.ranges)) return next
  const ranges = next.ranges.filter(range => nativeSelectionAllowed([range]))
  if (ranges.length) return normalizeSheetViewState(bounds, { ...next, ranges, activeRangeIndex: undefined })
  const position = parseCellKey(next.key)
  if (position) {
    const point = { startRow: position.row, endRow: position.row, startColumn: position.col, endColumn: position.col }
    if (nativeSelectionAllowed([point])) return normalizeSheetViewState(bounds, { ...next, ranges: [point], activeRangeIndex: 0 })
  }
  return normalizeSheetViewState(bounds, { ...next, ranges: [], activeRangeIndex: -1 })
}

function getCell(key: string): ExcelCell {
  const sheet = activeSheet.value, position = parseCellKey(key)
  return sheet && position ? sheetViewCellAt(sheet, position.row, position.col) : { value: '' }
}

function selectCell(key: string, extend = false, keepHidden = false, primary: 'target' | 'anchor' = 'target') {
  standaloneSelectionTabStart = undefined
  const [requestedColumn, requestedRow] = splitKey(key)
  const visibleRow = keepHidden ? requestedRow - 1 : activeSheet.value ? findVisibleSheetRow(activeSheet.value, requestedRow - 1, 1) : undefined
  const column = keepHidden ? requestedColumn : activeSheet.value ? findVisibleSheetColumn(activeSheet.value, requestedColumn, 1) : undefined
  if (visibleRow === undefined || column === undefined) return
  const row = visibleRow + 1
  key = `${columnName(column)}${row}`
  let range: GridRange
  if (extend) {
    const [anchorColumn, anchorRow] = splitKey(selectionAnchor.value)
    range = { startRow: Math.min(anchorRow, row) - 1, endRow: Math.max(anchorRow, row) - 1, startColumn: Math.min(anchorColumn, column), endColumn: Math.max(anchorColumn, column) }
  } else {
    range = { startRow: row - 1, endRow: row - 1, startColumn: column, endColumn: column }
  }
  range = selectionMergeGeometry.value?.expandMergedRange(range) ?? range
  const requested = extend && cellSelectionBase ? addRange(cellSelectionBase, range) : [range]
  if (!nativeSelectionAllowed(requested)) return
  if (!extend) { cellSelectionBase = undefined; selectionAnchor.value = key }
  selectedRanges.value = requested
  // Pointer extension moves the range edge, while the cell initially pressed
  // remains primary (formula bar, typing target, API and untinted active cell).
  selectedKey.value = extend && primary === 'anchor' ? selectionAnchor.value : key
  syncApiSelection()
}

function beginEdit(key = selectedKey.value, initialValue?: string, target: 'cell' | 'formula' = 'cell', focusEditor = true) {
  if (contextReadOnly.value || activeSheet.value?.chartSheet || imageUiOpen.value || watermarkUi.pending.value || printPending.value || shapeUiOpen.value) return
  drawingSelection.set([])
  const sheet = activeSheet.value
  const unitId = workbook.value.id
  const address = sheet ? parseSheetAddress(key, sheet) : undefined
  if (!sheet || !address) return
  key = formulaSpillEditorKey(sheet, sheetCellContentKey(sheet, address.anchor))
  if (editingKey.value === key && editSession.value && editSession.value.documentId === unitId && editSession.value.sheetId === sheet.id && initialValue === undefined) {
    const session = editSession.value
    if (focusEditor) nextTick(() => {
      if (editSession.value !== session || !workbenchActive.value) return
      target === 'cell' ? spreadsheetCanvas.value?.focusEditor() : formulaInput.value?.focus()
    })
    return
  }
  if (editingKey.value && !finishEdit()) return
  const currentSheet = activeSheet.value
  if (!currentSheet || currentSheet.id !== sheet.id || workbook.value.id !== unitId || !workbenchActive.value
    || props.studio && unitId && (props.studio.activeWorkbookId !== unitId || props.studio.editor.state.activeKind !== 'workbook')) return
  key = formulaSpillEditorKey(currentSheet, sheetCellContentKey(currentSheet, key))
  if (!nativeCellAllowed(key, 'edit')) {
    if (nativeEditableDialog.value || !canEditWorksheetProtection(currentSheet, userId.value)) return
    const cell = parseCellKey(key)
    if (!cell || !canEditProtectedRanges(currentSheet, [{ startRow: cell.row, endRow: cell.row, startCol: cell.col, endCol: cell.col }], userId.value)) return
    const names = nativeEditableRangeCandidates(currentSheet, cell.row, cell.col).filter(hasEditableRangePassword).map(rule => rule.name)
    if (names.length) nativeEditableDialog.value = { mode: 'unlock', names, request: { key, initialValue, target, focus: focusEditor,
      studio: props.studio, unitId: nativeRangeUnitId(), sheetId: currentSheet.id, user: userId.value } }
    return
  }
  if (!nativeCellAllowed(key, 'showFormula')) {
    // F2/formula-bar activation must not reveal the hidden formula; typed input
    // can still replace an unlocked cell's formula as an ordinary overwrite.
    if (initialValue === undefined) return
  }
  const sourceCell = getCell(key)
  const session = createSheetCellEditSession({ documentId: workbook.value.id, sheetId: currentSheet.id, key, date1904: activeDate1904.value, cell: sourceCell },
    { region: officeRegion.value, currentYear: new Date().getFullYear(), mode: initialValue === undefined ? 'edit' : 'overwrite' })
  const start = createSheetCellEditorStart(sourceCell, initialValue, session.date1904, session.region)
  const source = sheetCellInputText(sourceCell, session.date1904, session.region)
  editRecorder = new SheetCellInputEditRecorder(session.sessionId!, source)
  editInlineDraft = new SheetCellInlineFormatDraft()
  editInlinePreview.reset()
  editTextSelection.value = { ...start.selection, host: target }
  editFontRevision.value++
  if (initialValue !== undefined) {
    const event = { sessionId: session.sessionId!, hostId: `initial-${session.sessionId}`, host: 'cell' as const,
      value: source, start: 0, end: source.length }
    editRecorder.handle({ ...event, phase: 'bind' })
    editRecorder.handle({ ...event, phase: 'replace', text: start.value, inputType: 'insertText' })
  }
  editSessionStudio = props.studio
  cellEditorComposing.value = false
  formulaEditorComposing.value = false
  cellEditArrowCommits.value = initialValue !== undefined && target === 'cell'
  editSession.value = session
  editingKey.value = key
  editValue.value = start.value
  if (focusEditor) nextTick(() => {
    if (editSession.value !== session || editingKey.value !== key || !workbenchActive.value) return
    if (target === 'cell') spreadsheetCanvas.value?.focusEditor(start.selection)
    else formulaInput.value?.focus(start.selection)
  })
}

function beginFormulaEdit() {
  // A pointer focus already has a caret chosen by the user; keep it when the formula bar starts its shared session.
  cellEditArrowCommits.value = false
  if (!editingKey.value) beginEdit(selectedKey.value, undefined, 'formula', false)
}

function handleCellNativeInput(event: SheetCellNativeInputEvent): void {
  const session = editSession.value, recorder = editRecorder
  if (!session || !recorder || event.sessionId !== session.sessionId || props.studio !== editSessionStudio
    || editingKey.value !== session.key || workbook.value.id !== session.documentId
    || activeSheetId.value !== session.sheetId && (event.host === 'cell' || !formulaEditOwnerCurrent())
    || !workbenchActive.value || props.studio && session.documentId && (props.studio.activeWorkbookId !== session.documentId
      || props.studio.editor.state.activeKind !== 'workbook')) return
  const revision = recorder.revision
  if (!recorder.handle(event)) return
  if (recorder.revision !== revision) {
    if (editInlineDraft?.hasFormatting) editInlineDraft.reconcileRecorder(recorder)
    editFontRevision.value++
  }
  const caret = event.phase === 'replace' ? event.start + (event.text?.length ?? 0) : undefined
  const start = caret ?? event.start, end = caret ?? event.end, selection = editTextSelection.value
  if (selection.start !== start || selection.end !== end || selection.host !== event.host) editTextSelection.value = { start, end, host: event.host }
  editValue.value = recorder.value
  cellEditorComposing.value = recorder.compositionHost === 'cell'
  formulaEditorComposing.value = recorder.compositionHost === 'formula'
}

function finishFormulaEdit(navigation?: { key: 'Enter' | 'Tab'; shift: boolean }, array = false) {
  let handled = false
  if (!finishEdit(navigation?.key === 'Tab' ? navigation.shift ? 'shift-tab' : 'tab' : undefined, undefined, (_result, applied) => { handled = applied }, array)) return
  if (navigation && !handled) moveSelectionForShortcut(navigation.key, navigation.shift, navigation.key === 'Tab')
  if (workbenchActive.value && (!props.studio || props.studio.activeWorkbookId === workbook.value.id
    && props.studio.editor.state.activeKind === 'workbook')) spreadsheetCanvas.value?.focus()
}

function cancelFormulaEdit() { cancelEdit(true); spreadsheetCanvas.value?.focus() }

function navigateToAddress(input: string, choice?: SheetNameDestination) {
  const sheet = activeSheet.value
  if (!sheet) return
  const named = choice ?? readNameBoxCatalog(sheet.id)?.typed(input)
  if (named) {
    if (!navigateToName(named)) nameError.value = '此定义名称已更改或目标区域不可用。'
    return
  }
  const parsed = parseSheetAddress(input, sheet)
  if (!parsed) {
    if (!finishEdit() || activeSheetId.value !== sheet.id) return
    try {
      submitDefinedName('insert', { unitId: workbook.value.id ?? 'standalone-workbook', id: crypto.randomUUID(), name: input.trim(),
        localSheetId: SHEET_NAME_WORKBOOK_SCOPE, formulaOrRefString: absoluteSheetNameReference(sheet.name, selectedModelRanges()) }, currentNameSession())
      spreadsheetCanvas.value?.focus()
    } catch (reason) { nameError.value = reason instanceof Error ? reason.message : '请输入有效名称或地址。' }
    return
  }
  if (!finishEdit()) return
  nameError.value = ''
  const next = normalizeSheetViewState(sheet, { key: parsed.anchor, anchor: parsed.anchor, ranges: [parsed.range], zoom: zoom.value })
  drawingSelection.set([])
  selectedKey.value = next.key
  selectionAnchor.value = next.anchor
  selectedRanges.value = next.ranges
  syncApiSelection()
  spreadsheetCanvas.value?.ensureVisible(next.key)
  spreadsheetCanvas.value?.focus()
}

function inputNavigationState(): string {
  const studio = props.studio, unitId = workbook.value.id, sheetId = activeSheetId.value
  return JSON.stringify({ unitId, sheetId, active: workbenchActive.value,
    activeUnit: studio?.activeWorkbookId, activeKind: studio?.editor.state.activeKind,
    selection: studio && unitId ? studio.getSelectionState(unitId, sheetId)
      : { key: selectedKey.value, ranges: selectedRanges.value, activeRangeIndex: activeSelectionIndex.value } })
}

function finishEdit(navigation?: 'tab' | 'shift-tab', commandInput?: SheetCellInputCommandInput,
  applied?: (result: SheetCellInputCommandResult, handled: boolean) => void, array = false): boolean {
  if (!editingKey.value) return true
  if (tableInputConfirmation.pending.value && !commandInput) return false
  if (editComposing.value || externalFormulaDialog.value) return false
  if (editSession.value && activeSheetId.value !== editSession.value.sheetId) {
    if (!formulaEditOwnerCurrent()) return false
    switchDisplayedSheet(editSession.value.sheetId)
    if (activeSheetId.value !== editSession.value?.sheetId) return false
  }
  const session = editSession.value
  const sheet = activeSheet.value
  const conflict = session && sheet ? getSheetCellEditConflict(session, { documentId: workbook.value.id, sheetId: sheet.id,
    key: editingKey.value, date1904: activeDate1904.value, cell: getCell(editingKey.value) }) : 'cell'
  if (conflict) {
    emit('notify', { type: 'warning', message: sheetCellInputConflictMessage(conflict) })
    return false
  }
  const navigationState = inputNavigationState()
  const tableNavigation = navigation ? hasTableTabNavigation(navigation === 'shift-tab') : false
  const trace = editRecorder?.trace
  if (!session) return false
  let arrayRange: SheetCellInputCommandInput['arrayRange']
  if (array) {
    const draft = editValue.value.trim(), source = getCell(editingKey.value)
    if (draft.startsWith('=') || !draft && isNativeArrayFormula(source)) {
      const ranges = selectedModelRanges()
      if (ranges.length !== 1) { emit('notify', { type: 'warning', message: '请选择一个连续的固定数组结果区域。' }); return false }
      arrayRange = ranges[0]!
      if (arrayRange.startRow === arrayRange.endRow && arrayRange.startCol === arrayRange.endCol) {
        const [column, row] = splitKey(editingKey.value)
        arrayRange = fixedFormulaRange(source, row - 1, column) ?? arrayRange
      }
    }
  }
  const result = setCellValue(editingKey.value, editValue.value, session.region, session.date1904, session.currentYear, session, trace,
    trace ? editInlineDraft?.formats(trace) : undefined, navigation, commandInput, confirmed => {
      let handled = false
      if (!finishEdit(navigation, confirmed, (_result, applied) => { handled = applied })) return
      if (navigation && !handled) moveSelectionForShortcut('Tab', navigation === 'shift-tab', true)
      spreadsheetCanvas.value?.focus()
    }, arrayRange)
  if (!result) return false
  if (editSession.value !== session || workbook.value.id !== session.documentId || activeSheetId.value !== session.sheetId) return false
  applied?.(result, inputNavigationApplied(result) || tableNavigation)
  const continueAction = inputNavigationApplied(result) || navigationState === inputNavigationState()
  cancelEdit()
  if (!continueAction) void nextTick(() => {
    if (editSession.value || rangeThemePending.value || cellShiftPending.value || !workbenchActive.value || workbook.value.id !== session.documentId || activeSheetId.value !== session.sheetId
      || props.studio && (props.studio.activeWorkbookId !== session.documentId || props.studio.editor.state.activeKind !== 'workbook')) return
    if (document.activeElement === document.body) spreadsheetCanvas.value?.focus()
  })
  return continueAction
}

function prepareCanvasFillGesture(): SheetFillCommitContext | undefined {
  const studio = props.studio, unitId = workbook.value.id, sheetId = activeSheetId.value
  if (!finishEdit() || !workbenchActive.value || props.studio !== studio
    || workbook.value.id !== unitId || activeSheetId.value !== sheetId || !activeSheet.value
    || studio && unitId && (studio.activeWorkbookId !== unitId || studio.editor.state.activeKind !== 'workbook')) return undefined
  const { expectedRevision, expectedHistoryGeneration } = currentAxisCommandOwner()
  return { sheetId, workbookRevision: expectedRevision, workbookHistoryGeneration: expectedHistoryGeneration }
}

function cancelEdit(restoreOwner = false) {
  const owner = restoreOwner && formulaEditOwnerCurrent() ? editSession.value?.sheetId : undefined
  if (externalFormulaDialog.value?.kind === 'cell') externalFormulaDialog.value = undefined
  if (externalFormulaReturn.value?.kind === 'cell') externalFormulaReturn.value = undefined
  externalFormulaPicks = []
  editingKey.value = null
  editSession.value = null
  editRecorder = undefined
  editInlineDraft = undefined
  editInlinePreview.reset()
  editFontRevision.value++
  editSessionStudio = undefined
  cellEditorComposing.value = false
  formulaEditorComposing.value = false
  cellEditArrowCommits.value = false
  if (owner && activeSheetId.value !== owner) switchDisplayedSheet(owner)
}

function moveArrowSelection(direction: SheetSelectionDirection, extend = false, jumpGap = false) {
  const sheet = activeSheet.value
  if (!sheet || !selectedRanges.value.length) return
  const primary = parseCellKey(selectedKey.value)
  if (!primary) return
  const activeIndex = activeSelectionIndex.value >= 0 && activeSelectionIndex.value < selectedRanges.value.length
    ? activeSelectionIndex.value : selectedRanges.value.length - 1
  const state = normalizeSheetSelection(selectedModelRanges().map((range, index) => ({ ...range,
    ...(selectedRanges.value[index]!.rangeType === undefined ? {} : { rangeType: selectedRanges.value[index]!.rangeType }) })), sheet,
    { activeRangeIndex: activeIndex, primary: { row: primary.row, column: primary.col } })
  const mergedRanges = (sheet.merges ?? []).flatMap(value => {
    const parsed = parseSheetAddress(value, sheet)?.range
    return parsed ? [{ startRow: parsed.startRow, endRow: parsed.endRow, startCol: parsed.startColumn, endCol: parsed.endColumn }] : []
  })
  const next = planSheetArrowSelection(state, direction, {
    extend, jumpGap, minRow: sheet.freeze?.firstRow ?? 0, minColumn: sheet.freeze?.firstColumn ?? 0,
  }, {
    ...sheet, mergedRanges,
    hasCellValue: (row, column) => {
      const cell = sheetViewCellAt(sheet, row, column)
      return (cell.value !== '' && cell.value !== null && cell.value !== undefined) || Boolean(cell.formula) || Boolean(cell.richText)
    },
  })
  if (!next?.primary) return
  const nextRanges = next.ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow,
    startColumn: range.startCol, endColumn: range.endCol, ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) }))
  if (!nativeSelectionAllowed(nextRanges)) return
  standaloneSelectionTabStart = undefined
  standaloneSelectAllCycle = undefined
  cellSelectionBase = undefined
  const targetKey = `${columnName(next.primary.column)}${next.primary.row + 1}`
  selectedRanges.value = nextRanges
  selectedKey.value = targetKey
  activeSelectionIndex.value = next.activeRangeIndex
  if (!extend) selectionAnchor.value = targetKey
  syncApiSelection()
  const activeRange = nextRanges[next.activeRangeIndex]!
  const revealRow = !extend ? next.primary.row
    : (direction === SheetSelectionDirections.UP || direction === SheetSelectionDirections.DOWN)
      ? (activeRange.startRow < next.primary.row ? activeRange.startRow : activeRange.endRow) : next.primary.row
  const revealColumn = !extend ? next.primary.column
    : (direction === SheetSelectionDirections.LEFT || direction === SheetSelectionDirections.RIGHT)
      ? (activeRange.startColumn < next.primary.column ? activeRange.startColumn : activeRange.endColumn) : next.primary.column
  spreadsheetCanvas.value?.ensureVisible(`${columnName(revealColumn)}${revealRow + 1}`)
}

function moveSelection(rowOffset: number, columnOffset: number, extend = false) {
  const direction = rowOffset > 0 ? SheetSelectionDirections.DOWN : rowOffset < 0 ? SheetSelectionDirections.UP
    : columnOffset > 0 ? SheetSelectionDirections.RIGHT : SheetSelectionDirections.LEFT
  moveArrowSelection(direction, extend, false)
}

function moveSelectionForShortcut(key: SheetSelectionShortcutKey, shift = false, skipTableInput = false): void {
  const sheet = activeSheet.value
  if (!sheet || !selectedRanges.value.length) return
  const direction = key === 'Tab' ? shift ? SheetSelectionDirections.LEFT : SheetSelectionDirections.RIGHT
    : shift ? SheetSelectionDirections.UP : SheetSelectionDirections.DOWN
  try {
    const studio = props.studio, unitId = workbook.value.id
    if (key === 'Tab' && !skipTableInput && commitTableTabNavigation(shift)) return
    if (studio && unitId) {
      studio.executeCommandSync(MOVE_SHEET_SELECTION_ENTER_TAB_COMMAND, { unitId, sheetId: sheet.id, direction, key })
      return
    }
    const [column, row] = splitKey(selectedKey.value)
    const state = normalizeSheetSelection(selectedModelRanges().map((range, index) => ({ ...range,
      ...(selectedRanges.value[index]!.rangeType === undefined ? {} : { rangeType: selectedRanges.value[index]!.rangeType }) })), sheet,
      { primary: { row: row - 1, column }, ...(activeSelectionIndex.value < 0 ? {} : { activeRangeIndex: activeSelectionIndex.value }) })
    const mergedRanges = (sheet.merges ?? []).flatMap(value => {
      const parsed = parseSheetAddress(value, sheet)?.range
      return parsed ? [{ startRow: parsed.startRow, endRow: parsed.endRow, startCol: parsed.startColumn, endCol: parsed.endColumn }] : []
    })
    const plan = planSheetSelectionShortcut(state, direction, key, { ...sheet, mergedRanges }, standaloneSelectionTabStart)
    if (!plan?.selection.primary) return
    applyingShortcutSelection = true
    try {
      selectedRanges.value = plan.selection.ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow,
        startColumn: range.startCol, endColumn: range.endCol, ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) }))
      selectedKey.value = `${columnName(plan.selection.primary.column)}${plan.selection.primary.row + 1}`
      selectionAnchor.value = selectedKey.value
      activeSelectionIndex.value = plan.selection.activeRangeIndex
      standaloneSelectionTabStart = plan.tabStart
    } finally { applyingShortcutSelection = false }
  } catch (error) {
    emit('notify', { type: 'error', message: error instanceof Error ? error.message : '无法移动选区。' })
  }
}

function hasTableTabNavigation(shift: boolean): boolean {
  const studio = props.studio, unitId = workbook.value.id, sheetId = activeSheetId.value
  const model = studio && unitId ? studio.getWorkbookModel(unitId) : applyExcelWorkbookView(createBlankWorkbook(), workbook.value, officeRegion.value)
  const [column, row] = splitKey(selectedKey.value)
  const selection = studio && unitId ? studio.getSelectionState(unitId, sheetId) : { ranges: selectedModelRanges(), primary: { row: row - 1, column } }
  if (!model || !selection?.primary) return false
  try { return !!planSheetTableTabNavigation(model, sheetId, selection, { shift }) } catch { return true }
}

function commitTableTabNavigation(shift: boolean, commandInput?: SheetCellInputCommandInput): boolean {
  const unitId = workbook.value.id ?? 'standalone-input', sheetId = activeSheetId.value
  if (tableHostBlocked.value || tableSelectorOpen.value || editingKey.value || !hasTableTabNavigation(shift)) return false
  const key = selectedKey.value, cell = getCell(key), input = sheetCellInputText(cell, activeDate1904.value, officeRegion.value)
  const session = commandInput?.session ?? createSheetCellEditSession({ documentId: unitId, sheetId, key, cell, date1904: activeDate1904.value },
    { region: officeRegion.value, currentYear: new Date().getFullYear(), mode: 'edit' })
  setCellValue(key, input, session.region, session.date1904, session.currentYear, session, undefined, undefined,
    shift ? 'shift-tab' : 'tab', commandInput, confirmed => { commitTableTabNavigation(shift, confirmed) })
  return true
}

function handleGridKeydown(event: KeyboardEvent) {
  if (officeEmbedHasInnerBoundary(workbenchRef.value, event.target)) return
  if (embeddedTab.value || pivotTableInsertOpen.value) return
  if (imageUiOpen.value || (!!watermarkUi.pending.value || printPending.value || shapeUiOpen.value) || outlineUiOpen.value) return
  if (event.defaultPrevented || event.isComposing || event.keyCode === 229) return
  const target = event.target as HTMLElement | null
  if (!target?.closest('.spreadsheet-canvas')) return
  if (target?.matches('input, textarea, select')
    && !target.closest('.canvas-cell-input, .formula-input')) return
  if (sparklineRangeCanvas.value) {
    if (event.key === 'Tab') return
    event.preventDefault(); event.stopPropagation()
    if (event.key === 'Escape') sparklinePanel.value?.cancelRangePick()
    return
  }
  if (conditionalRangePickerActive.value) {
    if (event.key === 'Tab') return
    event.preventDefault()
    event.stopPropagation()
    if (event.key === 'Escape') conditionalFormattingPanel.value?.cancelRangePick()
    return
  }
  if (!editingKey.value && event.altKey && !event.shiftKey && (event.ctrlKey || event.metaKey) && event.code === 'KeyM'
    && !event.getModifierState('AltGraph') && cellThreadAccess.value?.editable) {
    event.preventDefault(); event.stopPropagation(); void executeRibbon(SHEET_CELL_THREAD_COMMANDS.add); return
  }
  // Retain the existing alternate shortcut.
  if (!editingKey.value && !event.ctrlKey && !event.shiftKey && event.altKey && !event.getModifierState('AltGraph')
    && (event.metaKey ? event.code === 'KeyA' : event.code === 'KeyH') && cellThreadAccess.value?.open) {
    event.preventDefault(); event.stopPropagation(); showCellComment(SHEET_CELL_THREAD_COMMANDS.open); return
  }
  if (event.ctrlKey && (event.key === 'PageDown' || event.key === 'PageUp')) {
    event.preventDefault()
    if (event.key === 'PageDown') switchNextSheet()
    else switchPreviousSheet()
    return
  }
  const historyDirection = sheetHistoryDirection(event)
  if (!editingKey.value && historyDirection) {
    const grid = target.closest('.spreadsheet-canvas'), focused = target.ownerDocument.activeElement
    if (!workbenchActive.value || menuExtensions.value?.shortcuts.isEnabled() === false
      || !grid?.contains(focused) || focused?.closest('input,textarea,select,[contenteditable="true"],[role="combobox"]')) return
    event.preventDefault()
    requestSheetHistory(historyDirection < 0 ? 'undo' : 'redo', true)
    return
  }
  if (activeSheet.value?.chartSheet) {
    if (!selectedImageIds.value.length && (event.ctrlKey || event.metaKey) && ['c', 'x'].includes(event.key.toLowerCase())
      && chartOverlay.value?.routeClipboardCommand(event.key.toLowerCase() === 'x' ? 'cut' : 'copy')) {
      event.preventDefault(); event.stopPropagation()
    } else if (!event.ctrlKey && !event.metaKey && !event.altKey && ['Enter', 'F2'].includes(event.key)
      && chartOverlay.value?.routeClipboardCommand('edit')) { event.preventDefault(); event.stopPropagation() }
    return
  }
  if (handleInlineFormatHistoryKey(event)) return
  const fontCommand = sheetFontFormatCommandForShortcut(event)
  if (fontCommand) {
    event.preventDefault(); void executeRibbon(fontCommand); return
  }
  if (!editComposing.value && isSheetHyperlinkShortcut(event)) {
    event.preventDefault()
    void executeRibbon('sheet.operation.insert-hyperlink')
    return
  }
  if (editingKey.value) {
    if ((event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey && event.key.toLowerCase() === 's') {
      event.preventDefault(); event.stopPropagation(); void saveWorkbook(); return
    }
    if (event.key === 'F2' && !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey) {
      event.preventDefault(); cellEditArrowCommits.value = false; return
    }
    const arrowCommits = cellEditArrowCommits.value && !editValue.value.trimStart().startsWith('=')
    const action = sheetCellInputActionForKey(event, editComposing.value, arrowCommits)
    if (action === 'line-break') {
      event.preventDefault()
      spreadsheetCanvas.value?.insertEditorText('\n')
    } else if (action === 'cancel') {
      event.preventDefault(); cancelEdit(true); spreadsheetCanvas.value?.focus()
    } else if (action !== 'native') {
      event.preventDefault()
      if (event.key.startsWith('Arrow')) {
        if (!finishEdit()) return
        const direction = action === 'next-row' ? SheetSelectionDirections.DOWN : action === 'previous-row' ? SheetSelectionDirections.UP
          : action === 'next-column' ? SheetSelectionDirections.RIGHT : SheetSelectionDirections.LEFT
        moveArrowSelection(direction, false, false)
        spreadsheetCanvas.value?.focus()
        return
      }
      let handled = false
      if (!finishEdit(action === 'next-column' ? 'tab' : action === 'previous-column' ? 'shift-tab' : undefined,
        undefined, (_result, applied) => { handled = applied }, action === 'commit-array')) return
      if (action !== 'commit' && action !== 'commit-array' && !handled) moveSelectionForShortcut(action === 'next-column' || action === 'previous-column' ? 'Tab' : 'Enter',
        action === 'previous-column' || action === 'previous-row', action === 'next-column' || action === 'previous-column')
      spreadsheetCanvas.value?.focus()
    }
    return
  }
  if ((event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey && target.classList.contains('spreadsheet-canvas')) {
    if (event.key === '=' || event.key === '+') { event.preventDefault(); setActiveSheetZoom(Math.min(400, zoom.value + 20)); return }
    if (event.key === '-') { event.preventDefault(); setActiveSheetZoom(Math.max(10, zoom.value - 20)); return }
    if (event.key === '0') { event.preventDefault(); setActiveSheetZoom(100); return }
  }
  if (handleClipboardKeydown(event)) return
  if (handleFillKeydown(event)) return
  if (isSheetQuickSumShortcut(event, typeof navigator !== 'undefined' && /Mac|iPhone|iPad/u.test(navigator.platform))) {
    event.preventDefault()
    try { runInsertedFunction('SUM') } catch (error) { emit('notify', { type: 'error', message: error instanceof Error ? error.message : '无法插入求和公式。' }) }
    return
  }
  const outlineShortcut = sheetOutlineCommandForShortcut(event, typeof navigator !== 'undefined' && /Mac|iPhone|iPad/u.test(navigator.platform))
  if (outlineShortcut) { event.preventDefault(); void executeRibbon(outlineShortcut); return }
  if (event.key === 'Enter' && !event.shiftKey && !event.altKey && !event.ctrlKey && !event.metaKey && effectiveFormulaHyperlink(activeCell.value)) {
    event.preventDefault()
    openCellHyperlink(selectedKey.value)
    return
  }
  if (event.key === 'F2') {
    event.preventDefault()
    beginEdit()
    return
  }
  if ((event.key === 'Enter' || event.key === 'Tab') && !event.altKey && !event.ctrlKey && !event.metaKey) {
    event.preventDefault()
    moveSelectionForShortcut(event.key, event.shiftKey)
    return
  }
  if (event.key === 'ArrowDown' && !event.altKey) {
    event.preventDefault()
    moveArrowSelection(SheetSelectionDirections.DOWN, event.shiftKey, event.ctrlKey || event.metaKey)
  } else if (event.key === 'ArrowUp' && !event.altKey) {
    event.preventDefault()
    moveArrowSelection(SheetSelectionDirections.UP, event.shiftKey, event.ctrlKey || event.metaKey)
  } else if (event.key === 'ArrowLeft' && !event.altKey) {
    event.preventDefault()
    moveArrowSelection(SheetSelectionDirections.LEFT, event.shiftKey, event.ctrlKey || event.metaKey)
  } else if (event.key === 'ArrowRight' && !event.altKey) {
    event.preventDefault()
    moveArrowSelection(SheetSelectionDirections.RIGHT, event.shiftKey, event.ctrlKey || event.metaKey)
  } else if (event.key === 'Delete' || event.key === 'Backspace') {
    event.preventDefault()
    void executeRibbon(SHEET_CLEAR_COMMANDS.content)
  } else if (event.key.length === 1 && !event.ctrlKey && !event.metaKey && !event.altKey) {
    event.preventDefault()
    beginEdit(selectedKey.value, event.key)
  }
}

function selectedExistingKeys(): string[] {
  return Object.keys(sheetCells.value).filter(key => { const [column, row] = splitKey(key); return containsCell(selectedRanges.value, row - 1, column) })
}
function requestSheetHistory(direction: SheetHistoryDirection, fromGrid = false) {
  if (!sheetHistoryAvailable(direction, fromGrid)) return
  if (editingKey.value) { runCellDraftHistory(direction === 'undo' ? -1 : 1, true); return }
  const source = workbook.value.id ? { workbookId: workbook.value.id } : undefined
  if (direction === 'undo') emit('undo', source)
  else emit('redo', source)
}

function keepCellEditFocus(target: Element | null): boolean {
  const session = editSession.value
  if (!session || !workbenchActive.value || workbook.value.id !== session.documentId) return false
  if (externalFormulaDialog.value || externalFormulaReturn.value) return true
  if (!target) return false
  if (target.closest('.sheet-tabs [data-sheet-id]') && formulaEditOwnerCurrent()
    && !editComposing.value && sheetFormulaReferenceSlot(editValue.value, editTextSelection.value)) return true
  if (target.closest('[data-ribbon-editor-owner]')?.getAttribute('data-ribbon-editor-owner') === ribbonEditorOwner) return true
  const popup = target.closest('.ant-select-dropdown, .ant-popover, .ant-dropdown, .ant-color-picker, .ant-picker-dropdown')
  return [...(popup?.querySelectorAll('[data-ribbon-editor-owner]') ?? [])]
    .some(element => element.getAttribute('data-ribbon-editor-owner') === ribbonEditorOwner)
}

function restoreCellInputFocus(session: SheetCellEditSession, selection = { ...editTextSelection.value }): void {
  const studio = props.studio
  // Popup controls restore their trigger after closing; restore the input after that flush.
  void nextTick(() => nextTick(() => {
    if (editSession.value !== session || props.studio !== studio || !workbenchActive.value || editComposing.value
      || editingKey.value !== session.key || workbook.value.id !== session.documentId
      || activeSheetId.value !== session.sheetId && !formulaEditOwnerCurrent()
      || studio && session.documentId && (studio.activeWorkbookId !== session.documentId || studio.editor.state.activeKind !== 'workbook')) return
    const focused = document.activeElement
    if (focused instanceof Element && focused !== document.body && !keepCellEditFocus(focused)
      && !focused.closest('.canvas-cell-input, .formula-toolbar')) return
    if (selection.host === 'formula' || activeSheetId.value !== session.sheetId) formulaInput.value?.focus(selection)
    else spreadsheetCanvas.value?.focusEditor(selection)
  }))
}

function runCellDraftHistory(direction: -1 | 1, includeText = false): boolean {
  const session = editSession.value, recorder = editRecorder, draft = editInlineDraft
  if (!session || !recorder || !draft || editComposing.value || !workbenchActive.value) return false
  const formatted = draft.hasFormatting && (direction < 0 ? draft.undo(recorder.trace) : draft.redo(recorder.trace))
  if (!formatted) {
    if (!includeText) return false
    const restored = recorder.moveDraftHistory(direction)
    if (!restored) return false
    editValue.value = restored.value
    editTextSelection.value = { ...restored.selection, host: editTextSelection.value.host }
    draft.reconcileRecorder(recorder)
  }
  editFontRevision.value++
  restoreCellInputFocus(session)
  return true
}

function handleInlineFormatHistoryKey(event: KeyboardEvent): boolean {
  if (!editingKey.value || editComposing.value) return false
  const direction = sheetHistoryDirection(event)
  if (!direction) return false
  if (menuExtensions.value?.shortcuts.isEnabled() === false || sheetHistoryLocked(direction < 0 ? 'undo' : 'redo')) {
    event.preventDefault(); event.stopPropagation(); return true
  }
  if (!runCellDraftHistory(direction, true)) return false
  event.preventDefault(); event.stopPropagation(); return true
}

function runInlineFontFormatCommand(commandId: string, params?: unknown): boolean {
  const session = editSession.value, recorder = editRecorder, draft = editInlineDraft, sheet = activeSheet.value
  if (!editingKey.value || !session || !recorder || !draft || !sheet) return false
  try {
    const action = fontFormatActionForCommand(commandId, params)
    if (!action || action.kind === 'color' && action.field !== 'color') return false
    const trace = recorder.trace
    if (!inlineFontEditable.value) {
      if (!draft.formats(trace).length) return false
      emit('notify', { type: 'warning', message: '当前草稿包含局部文字格式，请保持文本类型后继续；草稿已保留。' })
      return true
    }
    if (editComposing.value || !canStyleSelection.value || !workbenchActive.value) return true
    const unitId = workbook.value.id, studio = props.studio, [column, row] = splitKey(session.key)
    const input: SheetCellInlineFontFormatInput = { unitId: unitId ?? 'standalone-input', sheetId: session.sheetId,
      row: row - 1, column, input: recorder.value, session, editTrace: trace, inlineFormats: draft.formats(trace),
      commandId, params, selection: { start: editTextSelection.value.start, end: editTextSelection.value.end } }
    const result = studio && unitId ? studio.executeCommandSync<SheetCellInlineFontFormatInput, SheetCellInlineFontFormatResult>(FORMAT_SHEET_CELL_INPUT_OPERATION, input)
      : planSheetCellInlineFontFormat({ ...applyExcelWorkbookView(createBlankWorkbook(), workbook.value, session.region), date1904: session.date1904 }, input,
        { region: session.region, currentYear: session.currentYear, userId: userId.value })
    if (editSession.value !== session || editInlineDraft !== draft || props.studio !== studio || workbook.value.id !== unitId
      || activeSheetId.value !== session.sheetId || !workbenchActive.value) return true
    if (!result.accepted || !result.edit) {
      if (result.message) emit('notify', { type: 'warning', message: result.message })
      return true
    }
    const currentCell = getCell(session.key)
    if (getSheetCellEditConflict(session, { documentId: workbook.value.id, sheetId: session.sheetId, key: session.key, date1904: activeDate1904.value, cell: currentCell })) return true
    draft.append(trace, result.edit)
    editFontRevision.value++
    if (action.kind === 'color' && action.value !== null) rememberColor(action.field, action.value)
    restoreCellInputFocus(session)
    return true
  } catch (error) {
    emit('notify', { type: 'error', message: error instanceof Error ? error.message : '无法应用局部文字格式。' })
    return true
  }
}

async function runLargeFormatCommand(commandId: string, input: SheetFontFormatCommandInput | SheetLayoutFormatCommandInput | SheetNumberFormatCommandInput,
  request: SheetFormatTaskRequest): Promise<boolean> {
  const host = captureSheetClipboardHost({ studio: () => props.studio, workbook: () => workbook.value, sheetId: () => activeSheetId.value,
    range: () => request.ranges[0], region: () => officeRegion.value, active: () => workbenchActive.value, editing: () => Boolean(editingKey.value) }, `sheet-format-${ribbonEditorOwner}`)
  if (!host) return false
  const initialUser = userId.value, initialRegion = officeRegion.value, navigation = inputNavigationState(), generation = standaloneInputGeneration
  const sameTarget = () => host.sameTarget() && initialUser === userId.value && initialRegion === officeRegion.value
    && inputNavigationState() === navigation
  const assertCurrent = () => { if (!sameTarget() || generation !== standaloneInputGeneration || !host.current()) throw new ComputeError('COMPUTE_STALE_RESULT', '格式选区、内容或权限已更改') }
  const label = sheetFormatTaskLabel(request)
  try {
    if (host.studio) {
      const changed = await sheetRangeTask.run(label, options => host.studio!.executeCommand<typeof input, boolean>(`${commandId}-async`,
        { ...input, ...host.request, ...options, ranges: request.ranges }))
      if (!sameTarget()) return false
      if (!changed) return true
      const model = host.studio.getWorkbookModel(host.unitId), revision = host.studio.getWorkbookRevision(host.unitId)
      if (!model || revision !== host.revision! + 1) return false
      const current = () => sameTarget() && host.studio!.getWorkbookModel(host.unitId) === model && host.studio!.getWorkbookRevision(host.unitId) === revision
      if (!current()) return false
      applyExternalWorkbook(readStudioWorkbookView(model))
      if (current()) commitHistory({ prepared: true, formulasPrepared: true, syncSelection: false, current })
      return true
    }
    let preparedView: DomainExcelWorkbookView | undefined
    const outcome = await sheetRangeTask.run(label, async options => {
      const outcome = await planSheetRangeInWorker(host.model, request, { ...options, compute: sheetRangeTask.compute, revision: 0,
        userId: initialUser, region: initialRegion, assertCurrent, ...sheetFormatTaskWork(request, Object.keys(host.sheet.cells).length) })
      if (outcome.details[request.operation]?.changed) {
        const view = toExcelWorkbookView(outcome.workbook), previous = cloneModel(host.view)
        preparedView = request.operation === 'numberFormat' || request.operation === 'textToNumber' ? await prepareAxisWorkbookView(view, previous) : prepareObjectWorkbookView(view, previous)
        if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '格式操作已取消')
        assertCurrent()
      }
      return outcome
    })
    assertCurrent()
    if (outcome.details[request.operation]?.changed) {
      const next = preparedView!
      if (!host.view.id) delete next.id
      applyCommandWorkbook(next)
      const published = workbook.value, signature = JSON.stringify(published)
      const current = () => host.sameTarget() && initialUser === userId.value && initialRegion === officeRegion.value
        && workbook.value === published && JSON.stringify(published) === signature
      if (current()) commitHistory({ prepared: true, current })
    }
    return true
  } catch (error) { if (error instanceof ComputeError && error.code === 'COMPUTE_CANCELLED') return false; throw error }
}

async function runFontFormatCommand(commandId: string, params?: unknown): Promise<boolean> {
  const sheet = activeSheet.value
  if (!sheet || !canStyleSelection.value) return false
  const action = fontFormatActionForCommand(commandId, params)
  if (!action) return false
  const ranges = selectedModelRanges()
  const [column, row] = splitKey(selectedKey.value)
  const primary = { row: row - 1, col: column }
  const value = params && typeof params === 'object' ? 'value' in params ? params.value : undefined : params
  const input: SheetFontFormatCommandInput = { unitId: workbook.value.id, sheetId: sheet.id, ranges,
    ...(action.kind === 'size-step' || action.kind === 'mark' && action.value === undefined ? { primary } : {}), ...(value !== undefined ? { value } : {}) }
  if (ranges.reduce((cells, range) => cells + sheetRangeArea(range), 0) > SHEET_RANGE_WORKER_THRESHOLD) {
    const memoryId = colorMemoryId.value
    const accepted = await runLargeFormatCommand(commandId, input, { operation: 'font', sheetId: sheet.id, ranges, action, primary })
    if (accepted && activeSheetId.value === sheet.id && colorMemoryId.value === memoryId && action.kind === 'color' && action.value !== null) rememberColor(action.field, action.value)
    return accepted
  }
  let changed: boolean
  if (props.studio && workbook.value.id) {
    // Preserve enum values for font-weight/style commands; the action uses booleans internally.
    changed = props.studio.executeCommandSync<SheetFontFormatCommandInput, boolean>(commandId, input)
    if (changed) {
      const model = props.studio.getWorkbookModel(workbook.value.id)
      if (model) workbook.value = readStudioWorkbookView(model)
    }
  } else {
    changed = applySheetViewFontFormatCommand(sheet, ranges, action, userId.value, primary)
    if (action.kind === 'color' && action.value !== null) rememberColor(action.field, action.value)
  }
  if (changed) commitHistory()
  return true
}

async function runLayoutFormatCommand(commandId: string, params?: unknown): Promise<boolean> {
  const sheet = activeSheet.value
  if (!sheet || !canStyleSelection.value) return false
  const action = layoutFormatActionForCommand(commandId, params)
  if (!action) return false
  const ranges = selectedModelRanges()
  const [column, row] = splitKey(selectedKey.value)
  const primary = { row: row - 1, col: column }
  const input: SheetLayoutFormatCommandInput = { unitId: workbook.value.id, sheetId: sheet.id, ranges,
    ...(action.kind === 'shrink' ? { primary } : {}),
    ...('value' in action ? { value: commandId === 'sheet.command.set-wrap' && action.kind === 'wrap' ? action.value === 'wrap' : action.value } : {}) }
  if (ranges.reduce((cells, range) => cells + sheetRangeArea(range), 0) > SHEET_RANGE_WORKER_THRESHOLD) {
    return runLargeFormatCommand(commandId, input, { operation: 'layout', sheetId: sheet.id, ranges, action, primary })
  }
  if (props.studio && workbook.value.id) {
    const changed = props.studio.executeCommandSync<SheetLayoutFormatCommandInput, boolean>(commandId, input)
    if (changed) {
      const model = props.studio.getWorkbookModel(workbook.value.id)
      if (model) workbook.value = readStudioWorkbookView(model)
    }
    if (changed) commitHistory()
    return true
  }
  const changed = applySheetViewLayoutFormatCommand(sheet, ranges, action, userId.value, primary)
  if (changed) commitHistory()
  return true
}
async function runNumberFormatCommand(commandId: string, params?: unknown, ranges = selectedModelRanges()): Promise<boolean> {
  const sheet = activeSheet.value
  if (!sheet || !canStyleSelection.value) return false
  const action = numberFormatActionForCommand(commandId, params, officeRegion.value)
  if (!action) return false
  const input: SheetNumberFormatCommandInput = { unitId: workbook.value.id, sheetId: sheet.id, ranges,
    ...(action.kind === 'set' ? { pattern: action.pattern } : action.kind === 'cells' ? { values: action.values } : {}) }
  const count = action.kind === 'cells' ? action.values.length : ranges.reduce((cells, range) => cells + sheetRangeArea(range), 0)
  if (count > SHEET_RANGE_WORKER_THRESHOLD) return runLargeFormatCommand(commandId, input, { operation: 'numberFormat', sheetId: sheet.id, ranges, action })
  if (props.studio && workbook.value.id) {
    const changed = executeSheetWorkbenchCommand<SheetNumberFormatCommandInput, boolean>(props.studio, commandId, input)
    if (changed) {
      const model = props.studio.getWorkbookModel(workbook.value.id)
      if (model) workbook.value = readStudioWorkbookView(model)
    }
    if (changed) commitHistory()
    return true
  }
  const changed = applySheetViewNumberFormatCommand(sheet, ranges, action, officeRegion.value, userId.value)
  if (changed) commitHistory()
  return true
}
function openNumberFormatPanel(): void {
  if (!canStyleSelection.value) return
  numberFormatPreview.value = undefined
  validationPanelOpen.value = false
  customNumberFormatOpen.value = true
}
function closeNumberFormatPanel(): void {
  numberFormatPreview.value = undefined
  customNumberFormatOpen.value = false
}
function previewNumberFormat(pattern: string | undefined): void {
  numberFormatPreview.value = customNumberFormatOpen.value && canStyleSelection.value && pattern !== undefined
    ? { pattern, ranges: selectedRanges.value.map(range => ({ ...range })) } : undefined
}
async function applyCustomNumberFormat(pattern: string, complete: (applied: boolean) => void): Promise<void> {
  try { complete(finishEdit() && await runNumberFormatCommand(SHEET_NUMBER_FORMAT_COMMANDS.set, { pattern })) }
  catch (error: unknown) {
    emit('notify', { type: 'error', message: error instanceof Error ? error.message : '数字格式操作失败。' })
    complete(false)
  }
}
function resizeSheetSidebar(sizes: number[]): void {
  const size = sizes[1]
  if (!sheetSidebarOpen.value || size === undefined || !Number.isFinite(size)) return
  const width = conditionalFormattingOpen.value ? conditionalFormattingSidebarWidth
    : validationPanelOpen.value ? validationSidebarWidth : definedNamesOpen.value ? definedNamesWidth : functionCatalogOpen.value ? functionCatalogSidebarWidth : sheetSidebarWidth
  width.value = Math.max(280, Math.min(800, size))
}
async function runBorderFormatCommand(commandId: string, params?: unknown): Promise<boolean> {
  const sheet = activeSheet.value
  if (!sheet || !canStyleSelection.value) return false
  const ranges = selectedModelRanges()
  const input: SheetBorderFormatCommandInput = { ...sheetBorderFormatCommandInput(params), ranges,
    ...(commandId === SHEET_BORDER_FORMAT_COMMANDS.color || commandId === SHEET_BORDER_FORMAT_COMMANDS.style ? { activate: true } : {}) }
  const action = borderFormatActionForCommand(commandId, input, borderFormatState.value)
  if (!action) return false
  const host = captureSheetClipboardHost({ studio: () => props.studio, workbook: () => workbook.value, sheetId: () => activeSheetId.value,
    range: () => ranges[0], region: () => officeRegion.value, active: () => workbenchActive.value, editing: () => Boolean(editingKey.value) }, `sheet-border-${ribbonEditorOwner}`)
  const expanded = host ? expandSheetBorderRanges(ranges, host.sheet.mergedRanges) : ranges
  if (action.apply && expanded.reduce((cells, range) => cells + sheetRangeArea(range), 0) > SHEET_RANGE_WORKER_THRESHOLD) {
    if (!host) return false
    const initialUser = userId.value, initialRegion = officeRegion.value, memoryId = colorMemoryId.value
    const assertCurrent = () => { if (!host.current() || initialUser !== userId.value || initialRegion !== officeRegion.value) throw new ComputeError('COMPUTE_STALE_RESULT', '边框宿主或权限已更改') }
    try {
      if (host.studio) {
        const accepted = await sheetRangeTask.run('设置边框', options => host.studio!.executeCommand<SheetBorderFormatCommandInput, boolean>(`${commandId}-async`,
          { ...input, ...host.request, ...options, ranges }))
        if (!host.sameTarget() || userId.value !== initialUser || officeRegion.value !== initialRegion) return accepted
        const model = host.studio.getWorkbookModel(host.unitId), revision = host.studio.getWorkbookRevision(host.unitId)
        borderFormatState.value = host.studio.getSheetBorderFormatState(host.unitId, host.sheetId)
        if (model && revision === host.revision! + 1) {
          const current = () => host.sameTarget() && host.studio!.getWorkbookModel(host.unitId) === model
            && host.studio!.getWorkbookRevision(host.unitId) === revision && userId.value === initialUser && officeRegion.value === initialRegion
          applyExternalWorkbook(readStudioWorkbookView(model))
          if (current()) commitHistory({ prepared: true, syncSelection: false, current })
        }
        return accepted
      }
      const projected = expanded.reduce((cells, range) => cells + (Math.min(1_048_575, range.endRow + 1) - Math.max(0, range.startRow - 1) + 1)
        * (Math.min(16_383, range.endCol + 1) - Math.max(0, range.startCol - 1) + 1), 0)
      let preparedView: DomainExcelWorkbookView | undefined
      const outcome = await sheetRangeTask.run('设置边框', async options => {
        const outcome = await planSheetRangeInWorker(host.model, { operation: 'border', sheetId: host.sheetId, ranges, action },
          { ...options, compute: sheetRangeTask.compute, revision: 0, userId: initialUser, region: initialRegion, assertCurrent,
            visitedCells: projected * 2, maxNewCells: projected })
        if (outcome.details.border?.changed) {
          preparedView = await prepareAxisWorkbookView(toExcelWorkbookView(outcome.workbook), cloneModel(host.view))
          if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '边框操作已取消')
          assertCurrent()
        }
        return outcome
      })
      assertCurrent()
      if (outcome.details.border!.changed) {
        const next = preparedView!
        assertCurrent()
        if (!host.view.id) delete next.id
        applyCommandWorkbook(next)
        const published = workbook.value, signature = JSON.stringify(published)
        const current = () => host.sameTarget() && workbook.value === published && JSON.stringify(published) === signature
        if (current()) commitHistory({ prepared: true, current })
      }
      if (host.sameTarget()) {
        borderFormatState.value = { ...action.state }; standaloneBorderStates.value.set(`${memoryId}\0${host.sheetId}`, { ...action.state })
      }
      return action.apply
    } catch (error) { if (error instanceof ComputeError && error.code === 'COMPUTE_CANCELLED') return false; throw error }
  }
  let changed = false, accepted = action.apply
  if (props.studio && workbook.value.id) {
    input.unitId = workbook.value.id
    input.sheetId = sheet.id
    const beforeRevision = props.studio.getWorkbookRevision(input.unitId)
    accepted = props.studio.executeCommandSync<SheetBorderFormatCommandInput, boolean>(commandId, input)
    changed = props.studio.getWorkbookRevision(input.unitId) !== beforeRevision
    borderFormatState.value = props.studio.getSheetBorderFormatState(input.unitId, sheet.id)
    if (changed) {
      const model = props.studio.getWorkbookModel(input.unitId)
      if (model) workbook.value = readStudioWorkbookView(model)
    }
  } else {
    changed = applySheetViewBorderFormatCommand(sheet, ranges, action, userId.value)
    borderFormatState.value = { ...action.state }
    standaloneBorderStates.value.set(`${colorMemoryId.value}\0${sheet.id}`, { ...action.state })
  }
  if (changed) commitHistory()
  return accepted
}

function changeBorderOptions(value: SheetBorderOptions): void {
  if (!canFormatSelection.value) return
  void executeRibbon(SHEET_BORDER_FORMAT_COMMANDS.basic, { value: { type: borderPreset.value, style: value.style, color: value.color } })
}

async function convertSelectedTextCells(): Promise<void> {
  if (!activeSheet.value || !canFormatSelection.value) return
  const ranges = selectedModelRanges()
  if (props.studio || selectedCount.value > SHEET_RANGE_WORKER_THRESHOLD) {
    await runLargeFormatCommand('sheet.command.text-to-number', { unitId: workbook.value.id, sheetId: activeSheetId.value, ranges },
      { operation: 'textToNumber', sheetId: activeSheetId.value, ranges })
    return
  }
  const previous = workbook.value, candidate = cloneWorkbook(previous), sheet = candidate.sheets.find(sheet => sheet.id === activeSheetId.value)!,
    generation = standaloneInputGeneration, navigation = inputNavigationState()
  const keys = selectedExistingKeys()
  const targets = keys.map(key => {
    const [column, row] = splitKey(key)
    return { startRow: row - 1, endRow: row - 1, startCol: column, endCol: column }
  })
  if (!canEditProtectedRanges(sheet, targets, userId.value)) {
    emit('notify', { type: 'warning', message: '选区包含受保护的单元格，未转换数据。' })
    return
  }
  let changed = false
  for (const key of keys) {
    const cell = sheet.cells[key]
    if (!cell) continue
    const converted = convertTextToNumber(cell, { date1904: sheet.date1904, region: officeRegion.value })
    if (!converted) continue
    sheet.cells[key] = converted
    changed = true
  }
  if (changed) {
    const next = await prepareAxisWorkbookView(candidate, previous)
    if (workbook.value !== previous || standaloneInputGeneration !== generation || inputNavigationState() !== navigation) return
    applyCommandWorkbook(next)
    const published = workbook.value
    commitHistory({ prepared: true, current: () => workbenchActive.value && workbook.value === published })
  }
}

function captureViewSession(): SheetViewState {
  return { key: selectedKey.value, anchor: selectionAnchor.value,
    ranges: selectedRanges.value.map(range => ({ ...range })), zoom: zoom.value,
    ...(activeSelectionIndex.value < 0 && selectedRanges.value.length ? {} : { activeRangeIndex: activeSelectionIndex.value }) }
}
function saveViewSession() {
  if (activeSheetId.value) viewSessions.set(activeSheetId.value, captureViewSession())
}

function activateSheet(id: string, fromList = false): boolean {
  if (sparklineRangeCanvas.value) return false
  if (chartPicking.value) return chartPicker.display(id)
  if (linkPicking.value) return linkPicker.display(id)
  if (pivotTableSourceRequest.value) return pivotTableSourceUi.display(id)
  if (pivotChartUi.picking.value) return pivotChartUi.displayPickSheet(id)
  const studio = props.studio, unitId = workbook.value.id, user = userId.value
  const sheet = workbook.value.sheets.find(candidate => candidate.id === id && candidate.visible !== false)
  if (!sheet || !workbenchActive.value) return false
  if (!canViewWorksheetProtection(sheet, userId.value)) {
    emit('notify', { type: 'warning', message: '此工作表受保护，当前用户没有查看权限。' })
    return false
  }
  if (studio) {
    if (studio.isDisposed || !unitId || studio.activeWorkbookId !== unitId || studio.editor.state.activeKind !== 'workbook'
      || SHEET_ACTIVATION_COMMAND_IDS.some(command => studio.getCommandDisabledReasons(command, unitId).length)) return false
    const owner = getSheetZoomOwner()
    try { studio.assertCanViewWorksheet(unitId, id) }
    catch (error) { emit('notify', { type: 'warning', message: error instanceof Error ? error.message : '工作表不可查看。' }); return false }
    if (!sameSheetTabOwner(owner, getSheetZoomOwner())) return false
  }
  if (id === activeSheetId.value) return true
  const session = editSession.value, textSelection = editTextSelection.value
  const retainEdit = keepFormulaEditOnSheet(id) && !editComposing.value && !!sheetFormulaReferenceSlot(editValue.value, textSelection)
  if (editComposing.value || !retainEdit && !finishEdit() || studio !== props.studio || unitId !== workbook.value.id
    || user !== userId.value) return false
  if (fromList && studio && unitId && !retainEdit) {
    if (sheetActivationBlocked.value || studio.activeWorkbookId !== unitId || studio.editor.state.activeKind !== 'workbook') return false
    const owner = snapshotSheetTabContext(getSheetTabContext())
    const current = () => sameSheetTabContext(owner, getSheetTabContext()) && !editSession.value && !editingKey.value && !editComposing.value
      && !pivotTableSourceRequest.value && !pivotChartUi.picking.value
    const request = bindWorkbookCommandGuard({ unitId, subUnitId: id, host: 'workbench' as const }, () => {
      if (!current()) throw new DOMException('切换工作表前，页签或编辑状态已更改。', 'AbortError')
    })
    void studio.executeCommand(SET_WORKSHEET_ACTIVATE_COMMAND, request).catch(error => {
      if (current()) emit('notify', { type: 'warning', message: error instanceof Error ? error.message : '工作表激活未接受。' })
    })
    return true
  }
  if (!switchDisplayedSheet(id)) return false
  if (retainEdit && session && editSession.value === session && editTextSelection.value === textSelection && activeSheetId.value === id) {
    editTextSelection.value = { ...textSelection, host: 'formula' }
    restoreCellInputFocus(session)
  }
  return true
}

let cancelTabFocus: (() => void) | undefined
onUnmounted(() => cancelTabFocus?.())
function activateSheetFromTab(id: string, focusOrigin?: HTMLElement): boolean {
  cancelTabFocus?.()
  cancelTabFocus = undefined
  const previousId = activeSheetId.value
  if (!activateSheet(id)) return false
  if (id === previousId || activeSheetId.value !== id || editingKey.value || chartPicking.value || linkPicking.value || pivotTableSourceRequest.value || pivotChartUi.picking.value) return true
  const root = workbenchRef.value, document = root?.ownerDocument, window = document?.defaultView
  if (!root?.isConnected || !focusOrigin || !root.contains(focusOrigin) || !document || !window) return true
  const owner = snapshotSheetTabContext(getSheetTabContext())
  const frame = window.requestAnimationFrame(() => {
    cancelTabFocus = undefined
    if (workbenchRef.value !== root || !root.isConnected || !root.contains(focusOrigin) || !sameSheetTabContext(owner, getSheetTabContext())
      || sheetActivationBlocked.value || editingKey.value || chartPicking.value || linkPicking.value || pivotTableSourceRequest.value || pivotChartUi.picking.value) return
    const focused = document.activeElement
    if (focused === focusOrigin || focused === document.body || focused === document.documentElement) spreadsheetCanvas.value?.focus()
  })
  cancelTabFocus = () => window.cancelAnimationFrame(frame)
  return true
}

function switchDisplayedSheet(id: string): boolean {
  const studio = props.studio, unitId = workbook.value.id, user = userId.value, previousId = activeSheetId.value
  const sheet = availableSheets.value.find(candidate => candidate.id === id && candidate.visible !== false)
  if (!sheet || !workbenchActive.value || !canViewWorksheetProtection(sheet, user)) return false
  if (id === previousId) return true
  const previous = captureViewSession()
  if (studio) {
    if (studio.isDisposed || !unitId || !studio.getWorkbookModel(unitId)) return false
    let accepted = false
    try {
      accepted = studio.executeCommandSync(SHEET_ACTIVATION_OPERATION, { unitId, subUnitId: id, activateUnit: true, host: 'workbench',
        expectedRevision: studio.getWorkbookRevision(unitId), expectedHistoryGeneration: studio.editor.history.captureSavepoint(unitId).generation,
        expectedNavigationGeneration: studio.workbenchNavigationGeneration, expectedUserId: studio.currentUserId })
    } catch (error) { emit('notify', { type: 'warning', message: error instanceof Error ? error.message : '工作表激活未接受。' }); return false }
    if (!accepted || props.studio !== studio || workbook.value.id !== unitId || userId.value !== user || !workbenchActive.value
      || studio.isDisposed || studio.activeWorkbookId !== unitId || studio.editor.state.activeKind !== 'workbook'
      || studio.getWorkbookModel(unitId)?.activeSheetId !== id) return false
    // Selection publication already restored this sheet, including any newer
    // selection accepted by observers. Do not replay the older local snapshot.
    if (activeSheetId.value === id) return true
  }
  const currentSheet = availableSheets.value.find(candidate => candidate.id === id && candidate.visible !== false)
  if (!currentSheet || !canViewWorksheetProtection(currentSheet, user)) return false
  if (previousId) viewSessions.set(previousId, previous)
  activeSheetId.value = id
  workbook.value.activeSheetId = id
  nameError.value = ''
  const session = viewSessions.get(id)
  const apiSelection = studio && unitId ? studio.getSelectionState(unitId, id) : undefined
  const selection = apiSelection ? sheetSelectionViewState(apiSelection) : undefined
  const next = restoreNativeSheetViewState(currentSheet, selection
    ? { ...session, ...selection, anchor: session?.anchor ?? selection.key } : session)
  selectedKey.value = next.key
  selectionAnchor.value = next.anchor
  selectedRanges.value = next.ranges
  activeSelectionIndex.value = next.activeRangeIndex ?? -1
  standaloneZoom.value = session?.zoom ?? (activeSheet.value?.zoom === undefined ? undefined : activeSheet.value.zoom * 100) ?? displayPreference?.value.zoom ?? next.zoom
  return true
}

function runWorksheetLifecycle(command: WorksheetLifecycleCommandId, input: WorksheetLifecycleCommandInput): boolean {
  if (!workbenchActive.value || props.studio?.isDisposed) return false
  if (contextReadOnly.value || command !== WORKSHEET_LIFECYCLE_COMMANDS.tabColor && !workbookStructureEditable.value || !finishEdit()) return false
  const studio = props.studio, unitId = workbook.value.id, hostSheetId = activeSheetId.value
  try {
    workbookCommandGuard(input)?.()
    if (studio && unitId) {
      const owner = snapshotSheetTabContext(getSheetTabContext())
      const request: WorksheetLifecycleCommandInput = {
        ...input, unitId, expectedRevision: input.expectedRevision ?? studio.getWorkbookRevision(unitId),
        expectedHistoryGeneration: input.expectedHistoryGeneration ?? studio.editor.history.captureSavepoint(unitId).generation,
        host: input.host ?? { unitId, sheetId: hostSheetId },
      }
      const signature = workbookCommandParamsSignature(request), originalGuard = workbookCommandGuard(input)
      const changed = studio.executeCommandSync<WorksheetLifecycleCommandInput, boolean>(command, bindWorkbookCommandGuard(request, () => {
        originalGuard?.()
        if (!workbenchActive.value || studio.isDisposed || !sameSheetTabContext(owner, getSheetTabContext())
          || workbookCommandParamsSignature(request) !== signature) throw new Error('工作表操作的宿主、用户、内容或参数已更改。')
      }))
      const latest = studio.getWorkbookModel(unitId)
      if (!changed || !latest || props.studio !== studio || workbook.value.id !== unitId
        || studio.activeWorkbookId !== unitId || studio.editor.state.activeKind !== 'workbook') return false
      const revision = studio.getWorkbookRevision(unitId)
      applyExternalWorkbook(readStudioWorkbookView(latest))
      commitHistory({ prepared: true, syncSelection: false, current: () => props.studio === studio && workbook.value.id === unitId
        && studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook' && studio.getWorkbookRevision(unitId) === revision })
    } else {
      const model = applyExcelWorkbookView(createBlankWorkbook(), workbook.value, officeRegion.value)
      const plan = planWorksheetLifecycle(model, command, input, userId.value)
      if (!plan.changed) return false
      applyCommandWorkbook(toExcelWorkbookView(plan.workbook))
      commitHistory()
    }
    // The inline editor owns Enter focus restoration and must also respect a blur to another control.
    const focusOrigin = typeof document === 'undefined' ? null : document.activeElement
    if (command === WORKSHEET_LIFECYCLE_COMMANDS.rename && focusOrigin?.closest('.sheet-tab-rename')) return true
    const active = activeSheetId.value, owner = snapshotSheetTabContext(getSheetTabContext())
    nextTick(() => {
      const currentFocus = typeof document === 'undefined' ? null : document.activeElement
      if (typeof Element !== 'undefined' && focusOrigin instanceof Element && focusOrigin.closest('[role="dialog"]')?.isConnected
        || currentFocus && currentFocus !== focusOrigin && currentFocus !== document.body && currentFocus !== document.documentElement) return
      if (workbenchActive.value && props.studio === studio && workbook.value.id === unitId && activeSheetId.value === active
        && sameSheetTabContext(owner, getSheetTabContext()) && !editingKey.value && !rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus()
    })
    return true
  } catch (reason) {
    emit('notify', { type: 'error', message: reason instanceof Error ? reason.message : '工作表操作未能提交。' })
    return false
  }
}

function addSheet() {
  runWorksheetLifecycle(WORKSHEET_LIFECYCLE_COMMANDS.insert, { sheet: { id: `sheet-${crypto.randomUUID()}`, rowCount: 100, columnCount } })
}

function copySheet(id: string, context: WorksheetLifecycleCommandInput = {}) {
  if (context.unitId !== undefined && context.unitId !== workbook.value.id || !workbookStructureEditable.value || !finishEdit()) return
  const studio = props.studio, unitId = workbook.value.id, targetSheetId = context.targetSheetId ?? `sheet-${crypto.randomUUID()}`
  const hostSheetId = activeSheetId.value
  try {
    const guard = workbookCommandGuard(context)
    guard?.()
    if (studio && unitId) {
      const request = { ...context, unitId, subUnitId: id, targetSheetId, expectedRevision: context.expectedRevision ?? studio.getWorkbookRevision(unitId),
        expectedHistoryGeneration: context.expectedHistoryGeneration ?? studio.editor.history.captureSavepoint(unitId).generation,
        host: context.host ?? { unitId, sheetId: hostSheetId } }
      if (guard) bindWorkbookCommandGuard(request, guard)
      const changed = studio.executeCommandSync<CopyWorksheetCommandInput, boolean>(COPY_WORKSHEET_COMMAND, request)
      const latest = studio.getWorkbookModel(unitId)
      if (!changed || !latest || props.studio !== studio || workbook.value.id !== unitId
        || studio.activeWorkbookId !== unitId || studio.editor.state.activeKind !== 'workbook') return
      applyExternalWorkbook(readStudioWorkbookView(latest))
      const revision = studio.getWorkbookRevision(unitId)
      commitHistory({ prepared: true, syncSelection: false, current: () => props.studio === studio && workbook.value.id === unitId
        && studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook' && studio.getWorkbookRevision(unitId) === revision })
    } else {
      const model = applyExcelWorkbookView(createBlankWorkbook(), workbook.value, officeRegion.value)
      const plan = planWorksheetCopy(model, id, { userId: userId.value, targetSheetId, targetSheetName: context.targetSheetName })
      guard?.()
      applyCommandWorkbook(toExcelWorkbookView(plan.workbook))
      commitHistory()
    }
    nextTick(() => {
      if (workbook.value.id === unitId && activeSheetId.value === targetSheetId && !editingKey.value && !rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus()
    })
  } catch (reason) {
    emit('notify', { type: 'error', message: reason instanceof Error ? reason.message : '无法复制工作表。' })
  }
}

function openPermissionPanel(request: SheetPermissionPanelRequest): boolean {
  const { sheetId, mode, ruleId } = request
  if (sheetId !== activeSheetId.value || !workbenchActive.value || editComposing.value || editingKey.value || renameSheetId.value
    || protectionPanelOpen.value || worksheetProtectionSheetId.value || printPending.value || pivotRangePreviewActive.value
    || sparklineRangeCanvas.value || linkPicking.value || chartPicking.value || sheetTabCommandDisabled('sheet.operation.open-range-protection', sheetId)) return false
  if (mode === 'worksheet') {
    if (activeSheet.value?.worksheetProtection?.id !== ruleId) return false
    request.assertCurrent()
    worksheetProtectionSheetId.value = sheetId
    return true
  }
  const startNew = mode === 'range' && !ruleId
  if (startNew && !canCreateRangeProtection.value) return false
  const ranges = selectedModelRanges()
  if (startNew && !ranges.length) return false
  request.assertCurrent()
  protectionPanelRanges.value = ranges
  protectionPanelRange.value = ranges.map(formatProtectionRange).join(', ')
  protectionPanelRuleId.value = ruleId
  protectionStartNew.value = startNew
  protectionPanelOpen.value = true
  return true
}
function dispatchPermissionPanel(raw: unknown): boolean {
  const studio = props.studio, unitId = workbook.value.id, input = sheetPermissionPanelInput(raw)
  if (!studio || !unitId || studio.isDisposed || input.unitId !== undefined && input.unitId !== unitId
    || input.hostId !== undefined && input.hostId !== ribbonEditorOwner) return false
  const signature = workbookCommandParamsSignature(input), guard = workbookCommandGuard(raw)
  const request = bindWorkbookCommandGuard({ ...input, unitId, hostId: ribbonEditorOwner }, () => {
    guard?.()
    if (props.studio !== studio || workbook.value.id !== unitId || workbookCommandParamsSignature(sheetPermissionPanelInput(raw)) !== signature) {
      throw new RangeError('保护侧栏的工作台或参数已更改。')
    }
  })
  return studio.executeCommandSync(SHEET_PERMISSION_OPEN_PANEL, request)
}
function previewProtectionRule(item?: SheetProtectionListItem) {
  protectionPreview.value = []
  const geometry = selectionMergeGeometry.value
  if (!item || !geometry || !protectionPanelOpen.value || !workbenchActive.value || item.sheetId !== activeSheetId.value) return
  const ranges = item.ranges.map(range => sheetLinkDestination(geometry, range).permissionRange)
  const studio = props.studio, unitId = workbook.value.id
  try {
    if (studio && unitId) for (const range of ranges) studio.assertCanViewRange(unitId, item.sheetId, range)
    protectionPreview.value = ranges
  } catch { /* The expanded merge may cross a protected region. */ }
}
function navigateProtectionRule(item: SheetProtectionListItem) {
  const studio = props.studio, unitId = workbook.value.id, actor = userId.value
  if (!protectionPanelOpen.value || !workbenchActive.value || editComposing.value || editingKey.value
    || pivotRangePreviewActive.value || sparklineRangeCanvas.value || linkPicking.value || chartPicking.value) return
  const read = () => {
    if (studio !== props.studio || unitId !== workbook.value.id || actor !== userId.value || !workbenchActive.value) return
    const sheet = readWorkbookModel()?.sheets.find(sheet => sheet.id === item.sheetId)
    if (!sheet) return
    return sheetProtectionList([sheet], item.sheetId, false, actor, (id, ranges) => {
      try {
        if (studio && unitId) {
          studio.assertCanViewWorksheet(unitId, id)
          for (const range of ranges) studio.assertCanViewRange(unitId, id, range)
        }
        return true
      } catch { return false }
    }).find(entry => entry.ruleId === item.ruleId && entry.permissionId === item.permissionId && entry.kind === item.kind)
  }
  if (!read() || !activateSheet(item.sheetId) || activeSheetId.value !== item.sheetId) return
  const current = read()
  if (!current) return
  protectionPanelOpen.value = false
  if (current.kind === 'worksheet') { worksheetProtectionSheetId.value = current.sheetId; return }
  void nextTick(() => {
    if (protectionPanelOpen.value || activeSheetId.value !== current.sheetId || editingKey.value || !read()) return
    protectionPanelRanges.value = selectedModelRanges()
    protectionPanelRange.value = protectionPanelRanges.value.map(formatProtectionRange).join(', ')
    protectionStartNew.value = false
    protectionPanelRuleId.value = current.ruleId
    protectionPanelOpen.value = true
  })
}
function openWorksheetProtection(id: string) {
  if (!workbook.value.sheets.some(sheet => sheet.id === id)) return
  if (!activateSheet(id)) return
  worksheetProtectionSheetId.value = id
}

function restoreProtectionFocus() {
  const studio = props.studio, view = workbook.value, sheetId = activeSheetId.value, user = userId.value
  const model = studio && view.id ? studio.getWorkbookModel(view.id) : undefined
  void nextTick(() => {
    if (workbenchActive.value && props.studio === studio && workbook.value === view && activeSheetId.value === sheetId
      && userId.value === user && (!studio || view.id && !studio.isDisposed && studio.getWorkbookModel(view.id) === model)
      && !editingKey.value && !watermarkHostBlocked.value && !watermarkUi.pending.value && !shapeUiOpen.value) spreadsheetCanvas.value?.focus()
  })
}

function removeWorksheetProtection(id: string, assertUiCurrent?: () => void): boolean {
  try {
    assertUiCurrent?.()
    const target = captureSheetProtectionUiHost({ studio: () => props.studio, workbookId: () => workbook.value.id ?? 'standalone-workbook',
      sheetId: () => id, active: () => workbenchActive.value }, props.studio ? undefined : standaloneProtectionContext)
    if (!target) return false
    assertUiCurrent?.()
    const input = target.request({})
    if (assertUiCurrent) {
      const guard = workbookCommandGuard(input)!
      bindWorkbookCommandGuard(input, () => { guard(); assertUiCurrent() })
    }
    const applied = target.studio ? target.studio.executeCommandSync('sheet.command.delete-worksheet-protection', input)
      : target.execute('sheet.command.delete-worksheet-protection', {})
    if (!applied) return false
    refreshWorksheetProtection()
    if (target.sameTarget()) restoreProtectionFocus()
    return true
  } catch (reason) {
    emit('notify', { type: 'error', message: reason instanceof Error ? reason.message : '无法移除工作表保护。' })
    return false
  }
}

function refreshWorksheetProtection() {
  const id = workbook.value.id
  if (!id || !props.studio) return
  const model = props.studio.getWorkbookModel(id)
  if (!model) return
  applyExternalWorkbook(readStudioWorkbookView(model))
  commitHistory({ prepared: true, syncSelection: false })
}

function setSheetTabColor(id: string, color: string, context: WorksheetLifecycleCommandInput = {}, complete?: (applied: boolean) => void) {
  if (context.unitId !== undefined && context.unitId !== workbook.value.id) { complete?.(false); return }
  const input = { ...context, subUnitId: id, value: color }, guard = workbookCommandGuard(context)
  if (guard) bindWorkbookCommandGuard(input, guard)
  const changed = runWorksheetLifecycle(WORKSHEET_LIFECYCLE_COMMANDS.tabColor, input)
  complete?.(changed)
}

function moveSheet(id: string, order: number, context: WorksheetLifecycleCommandInput = {}) {
  if (context.unitId !== undefined && context.unitId !== workbook.value.id) return
  const input = { ...context, subUnitId: id, order }, guard = workbookCommandGuard(context)
  if (guard) bindWorkbookCommandGuard(input, guard)
  runWorksheetLifecycle(WORKSHEET_LIFECYCLE_COMMANDS.order, input)
}

function switchNextSheet() {
  const sheets = availableSheets.value.filter(sheet => sheet.visible !== false)
  const index = sheets.findIndex(sheet => sheet.id === activeSheetId.value)
  const next = sheets[(index + 1) % sheets.length]
  if (next) activateSheet(next.id)
}

function switchPreviousSheet() {
  const sheets = availableSheets.value.filter(sheet => sheet.visible !== false)
  const index = sheets.findIndex(sheet => sheet.id === activeSheetId.value)
  const prev = sheets[(index - 1 + sheets.length) % sheets.length]
  if (prev) activateSheet(prev.id)
}

function renameSheet(id: string, name?: string, context: WorksheetLifecycleCommandInput = {}, complete?: (applied: boolean) => void) {
  if (context.unitId !== undefined && context.unitId !== workbook.value.id || !workbookStructureEditable.value) { complete?.(false); return }
  const sheet = workbook.value.sheets.find(candidate => candidate.id === id)
  if (!sheet) { complete?.(false); return }
  if (name !== undefined) {
    const input = { ...context, subUnitId: id, name }, guard = workbookCommandGuard(context)
    if (guard) bindWorkbookCommandGuard(input, guard)
    const applied = runWorksheetLifecycle(WORKSHEET_LIFECYCLE_COMMANDS.rename, input)
    complete?.(applied)
    return
  }
  renameSheetId.value = id
  renameValue.value = sheet.name
  renameError.value = ''
}

function confirmRenameSheet() {
  const id = renameSheetId.value
  if (!id) return
  const validation = validateSheetName(renameValue.value, workbook.value.sheets, id)
  if (!validation.valid) { renameError.value = validation.message; return }
  const sheet = workbook.value.sheets.find(candidate => candidate.id === id)
  if (!sheet) return
  const name = renameValue.value.trim()
  if (name === sheet.name || runWorksheetLifecycle(WORKSHEET_LIFECYCLE_COMMANDS.rename, { subUnitId: id, name })) renameSheetId.value = null
}

function deleteSheet(id: string, context: WorksheetLifecycleCommandInput = {}, complete?: (applied: boolean) => void) {
  if (context.unitId !== undefined && context.unitId !== workbook.value.id) { complete?.(false); return }
  const input = { ...context, subUnitId: id }, guard = workbookCommandGuard(context)
  if (guard) bindWorkbookCommandGuard(input, guard)
  const applied = runWorksheetLifecycle(WORKSHEET_LIFECYCLE_COMMANDS.remove, input)
  if (applied) viewSessions.delete(id)
  complete?.(applied)
}

function hideSheet(id: string, context: WorksheetLifecycleCommandInput = {}) {
  if (context.unitId !== undefined && context.unitId !== workbook.value.id) return
  const input = { ...context, subUnitId: id }, guard = workbookCommandGuard(context)
  if (guard) bindWorkbookCommandGuard(input, guard)
  runWorksheetLifecycle(WORKSHEET_LIFECYCLE_COMMANDS.hidden, input)
}

function showSheet(id: string, context: WorksheetLifecycleCommandInput = {}) {
  if (context.unitId !== undefined && context.unitId !== workbook.value.id) return
  const input = { ...context, subUnitId: id }, guard = workbookCommandGuard(context)
  if (guard) bindWorkbookCommandGuard(input, guard)
  runWorksheetLifecycle(WORKSHEET_LIFECYCLE_COMMANDS.show, input)
}

async function executeSheetTabCommand(commandId: string, params?: unknown) {
  try {
    workbookCommandGuard(params)?.()
    if (isSheetTabUiCommand(commandId)) return executeTabUiCommand(commandId, sheetTabUiInput(params))
    if (commandId === INVOKE_WORKBENCH_MENU || commandId === 'sheet.operation.open-range-protection') return await executeRibbon(commandId, params)
    if (!params || typeof params !== 'object' || Array.isArray(params)) return
    const input = params as WorksheetLifecycleCommandInput
    if (input.unitId !== undefined && input.unitId !== workbook.value.id || !workbenchActive.value) return
    if ((Object.values(WORKSHEET_LIFECYCLE_COMMANDS) as readonly string[]).includes(commandId)) return runWorksheetLifecycle(commandId as WorksheetLifecycleCommandId, input)
    if (commandId === COPY_WORKSHEET_COMMAND) return copySheet(input.subUnitId ?? input.sheetId ?? activeSheetId.value, input)
    const studio = props.studio
    if (studio && !studio.isDisposed) return await studio.executeCommand(commandId, params)
    return await executeRibbon(commandId, params)
  } catch (reason) { emit('notify', { type: 'error', message: reason instanceof Error ? reason.message : '工作表菜单操作未能提交。' }) }
}

function importWorkbook(file: File): false {
  emit('import', file)
  return false
}

async function emitWorkbookSnapshot(kind: 'save' | 'export'): Promise<void> {
  if (workbookSnapshotPending.value || !finishEdit() || !canReadEntireWorkbook()) return
  const studio = props.studio, id = workbook.value.id, user = userId.value, region: string = officeRegion.value
  const registered = studio && id && studio.getWorkbookModel(id) ? { studio, id,
    owner: studio.editor.history.units[id], generation: studio.editor.history.captureSavepoint(id).generation } : undefined
  const owner = standaloneFormulaOwner
  const current = () => props.studio === studio && workbook.value.id === id && userId.value === user
    && officeRegion.value === region && workbenchActive.value
    && (registered ? !registered.studio.isDisposed && registered.studio.editor.history.units[registered.id] === registered.owner
      && registered.studio.editor.history.captureSavepoint(registered.id).generation === registered.generation : standaloneFormulaOwner === owner)
  workbookSnapshotPending.value = true
  try {
    await nextTick()
    if (!current()) return
    if (registered) await registered.studio.waitForWorkbookFormulas(registered.id)
    else await standaloneFormulas.wait()
    if (!current() || !canReadEntireWorkbook()) return
    const snapshot = cloneWorkbook(workbook.value)
    if (kind === 'save') emit('save', snapshot)
    else emit('export', snapshot)
  } catch (error) {
    if (current()) emit('notify', { type: 'error', message: error instanceof Error ? error.message : '工作簿公式尚未完成，无法保存或导出。' })
  } finally { workbookSnapshotPending.value = false }
}

async function saveWorkbook(): Promise<void> { await emitWorkbookSnapshot('save') }
async function exportWorkbook(): Promise<void> { await emitWorkbookSnapshot('export') }

function canReadEntireWorkbook(): boolean {
  if (availableSheets.value.length === workbook.value.sheets.length) return true
  emit('notify', { type: 'warning', message: '工作簿包含当前用户无权查看的工作表，无法保存或导出完整内容。' })
  return false
}



function scrollToSelected() {
  spreadsheetCanvas.value?.ensureVisible(selectedKey.value)
}

function startCellSelection(key: string, event: MouseEvent) {
  if (imageUiOpen.value || watermarkUi.pending.value || printPending.value || shapeUiOpen.value) return
  drawingSelection.set([])
  if (!finishEdit()) return
  resetHeaderSelection()
  const [column, row] = splitKey(key)
  const base = selectedRanges.value.map(range => selectionMergeGeometry.value?.expandMergedRange(range) ?? { ...range })
  if (event.button === 2 && containsCell(base, row - 1, column)) { selectedRanges.value = base; syncApiSelection(); return }
  focusedChartId.value = null
  selectedSlicerId.value = ''
  cellSelectionBase = undefined
  selecting.value = event.button === 0
  if (event.ctrlKey || event.metaKey) {
    const previousKey = selectedKey.value
    const point = selectionMergeGeometry.value?.expandMergedRange({ startRow: row - 1, endRow: row - 1, startColumn: column, endColumn: column })
      ?? { startRow: row - 1, endRow: row - 1, startColumn: column, endColumn: column }
    const remove = containsCell(base, row - 1, column)
    const next = remove ? base.flatMap(range => subtractRange(range, point)) : addRange(base, point)
    if (!nativeSelectionAllowed(next.length ? next : [point])) { selecting.value = false; return }
    selectionAnchor.value = key
    selectedKey.value = key
    if (!remove) cellSelectionBase = base
    selectedRanges.value = next.length ? next : [point]
    if (remove && next.length) {
      // A removed merge must not be reintroduced by a tiny pointer move after Ctrl+click.
      selecting.value = false
      const [previousColumn, previousRow] = splitKey(previousKey)
      if (containsCell(selectedRanges.value, previousRow - 1, previousColumn)) selectedKey.value = previousKey
      else {
        const last = selectedRanges.value.at(-1)!, sheet = activeSheet.value
        const visibleRow = sheet && findVisibleSheetRow(sheet, last.startRow, 1), visibleColumn = sheet && findVisibleSheetColumn(sheet, last.startColumn, 1)
        selectedKey.value = `${columnName(visibleColumn !== undefined && visibleColumn <= last.endColumn ? visibleColumn : last.startColumn)}${(visibleRow !== undefined && visibleRow <= last.endRow ? visibleRow : last.startRow) + 1}`
      }
      selectionAnchor.value = selectedKey.value
    }
  } else selectCell(key, event.shiftKey, false, 'anchor')
  syncApiSelection()
}

function selectHeader(hit: GridHit, event: PointerEvent) {
  if (imageUiOpen.value || watermarkUi.pending.value || printPending.value || shapeUiOpen.value) return
  drawingSelection.set([])
  if (!finishEdit()) return
  const sheet = activeSheet.value
  if (!sheet) return
  if (hit.kind === 'outline-line') {
    const group = sheet.outline?.groups.find(item => item.axis === hit.axis && item.id === hit.groupId)
    if (!group || group.collapsed || event.button !== 0 || pivotRangePreviewActive.value || sparklineRangeCanvas.value || conditionalRangePickerActive.value) return
    const target = sheetAxisHeaderRange(sheet, group.axis, group.start, group.end)
    const range: GridRange = { startRow: target.startRow, endRow: target.endRow, startColumn: target.startCol, endColumn: target.endCol,
      rangeType: group.axis === SheetAxes.Row ? 1 : 2 }
    if (!nativeSelectionAllowed([range])) return
    focusedChartId.value = null; selectedSlicerId.value = ''; selecting.value = false
    resetHeaderSelection(); setHeaderSelectionRanges([range])
    selectedKey.value = `${columnName(range.startColumn)}${range.startRow + 1}`
    selectionAnchor.value = selectedKey.value; syncApiSelection()
    return
  }
  const axis = isSheetAxis(hit.kind) ? hit.kind : undefined
  const index = hit.kind === SheetAxes.Row ? hit.row : hit.kind === SheetAxes.Column ? hit.column : undefined
  if (event.button === 2 && index !== undefined && selectedRanges.value.some(range => axis === SheetAxes.Row
    ? range.startColumn === 0 && range.endColumn === sheet.columnCount - 1 && index >= range.startRow && index <= range.endRow
    : range.startRow === 0 && range.endRow === sheet.rowCount - 1 && index >= range.startColumn && index <= range.endColumn)) return
  const anchor = axis && event.shiftKey && headerSelectionAnchor?.axis === axis ? headerSelectionAnchor.index : index
  const target = axis && index !== undefined && anchor !== undefined ? sheetAxisHeaderRange(sheet, axis, anchor, index) : undefined
  const range = hit.kind === 'all' ? { startRow: 0, endRow: sheet.rowCount - 1, startColumn: 0, endColumn: sheet.columnCount - 1 }
    : target ? { startRow: target.startRow, endRow: target.endRow, startColumn: target.startCol, endColumn: target.endCol } : undefined
  if (!range) return
  const base = event.ctrlKey || event.metaKey ? selectedRanges.value.map(item => ({ ...item })) : []
  const next = base.length ? addRange(base, range) : [range]
  if (!nativeSelectionAllowed(next)) return
  focusedChartId.value = null
  selectedSlicerId.value = ''
  selecting.value = event.button === 0
  headerSelectionBase = base
  headerSelectionAnchor = axis && anchor !== undefined ? { axis, index: anchor } : undefined
  setHeaderSelectionRanges(next)
  selectedKey.value = `${columnName(range.startColumn)}${range.startRow + 1}`
  selectionAnchor.value = selectedKey.value
  syncApiSelection()
}

function extendHeaderSelection(axis: SheetAxis, index: number): void {
  const sheet = activeSheet.value, anchor = headerSelectionAnchor
  if (!sheet || !selecting.value || !anchor || anchor.axis !== axis) return
  const target = sheetAxisHeaderRange(sheet, axis, anchor.index, index)
  const range = { startRow: target.startRow, endRow: target.endRow, startColumn: target.startCol, endColumn: target.endCol }
  const next = headerSelectionBase.length ? addRange(headerSelectionBase, range) : [range]
  if (!nativeSelectionAllowed(next)) return
  setHeaderSelectionRanges(next)
  syncApiSelection()
}

function resetHeaderSelection(): void { headerSelectionAnchor = undefined; headerSelectionBase = [] }
function setHeaderSelectionRanges(ranges: GridRange[]): void {
  applyingHeaderSelection = true
  try { selectedRanges.value = ranges } finally { applyingHeaderSelection = false }
}

function currentAxisCommandOwner() {
  const studio = props.studio, unitId = workbook.value.id
  return { expectedUserId: userId.value,
    expectedRevision: studio && unitId && !studio.isDisposed && studio.getWorkbookModel(unitId) ? studio.getWorkbookRevision(unitId) : standaloneInputGeneration,
    expectedHistoryGeneration: studio && unitId && !studio.isDisposed && studio.getWorkbookModel(unitId)
      ? studio.editor.history.captureSavepoint(unitId).generation : standaloneInputGeneration + 1 }
}
function setFrozenFromCommand(params: unknown): boolean {
  if (!params || typeof params !== 'object' || Array.isArray(params)) return false
  const input = params as Record<string, unknown>, owner = sheetAxisCommandOwner(input), sheet = activeSheet.value
  if (!sheet || !workbenchActive.value || editingKey.value || editComposing.value || input.unitId !== workbook.value.id
    || input.subUnitId !== sheet.id || !canViewWorksheetProtection(sheet, userId.value) || !canEditWorksheetProtection(sheet, userId.value)) return false
  assertSheetAxisCommandOwner(owner, currentAxisCommandOwner())
  const next = fromSheetFreeze({ startRow: typeof input.startRow === 'number' ? input.startRow : undefined,
    startColumn: typeof input.startColumn === 'number' ? input.startColumn : undefined,
    ySplit: typeof input.ySplit === 'number' ? input.ySplit : undefined, xSplit: typeof input.xSplit === 'number' ? input.xSplit : undefined }, sheet.rowCount, sheet.columnCount)
  if (!next) return false
  if (props.studio) return props.studio.executeCommandSync(SET_SHEET_FREEZE_COMMAND, input)
  const current = sheet.freeze
  if ((current?.rows ?? 0) === next.rows && (current?.columns ?? 0) === next.columns
    && (current?.firstRow ?? 0) === (next.firstRow ?? 0) && (current?.firstColumn ?? 0) === (next.firstColumn ?? 0)) return false
  sheet.freeze = next
  commitHistory()
  return true
}

function extendCellSelection(key: string) {
  if (selecting.value) selectCell(key, true, false, 'anchor')
}

function stopSelecting() {
  selecting.value = false
  cellSelectionBase = undefined
}
function finishCanvasSelection(event: { canceled: boolean; ranges: GridRange[]; key: string }): void {
  selecting.value = false
  cellSelectionBase = undefined
  finishFormatPainterSelection(event)
  if (!event.canceled) void pivotTableUi.syncSelection(true)
}

function freeze(mode: SheetFreezeMode, anchor?: unknown) {
  const sheet = activeSheet.value
  if (!sheet || !canEditWorksheetProtection(sheet, userId.value)) return
  const range = selectedRanges.value.at(-1), position = parseAddress(selectedKey.value)
  const firstVisible = spreadsheetCanvas.value?.firstVisibleCell() ?? { row: 0, column: 0 }
  const row = anchor && typeof anchor === 'object' && 'row' in anchor && typeof anchor.row === 'number' ? anchor.row : undefined
  const column = anchor && typeof anchor === 'object' && 'column' in anchor && typeof anchor.column === 'number' ? anchor.column : undefined
  const primary = range ? { row: row ?? position?.row ?? range.startRow, column: column ?? position?.column ?? range.startColumn,
    rangeType: mode === 'selection' && row !== undefined && column !== undefined ? 0 : range.rangeType } : undefined
  if (props.studio) {
    props.studio.executeCommandSync(SHEET_FREEZE_UI_COMMANDS[mode], { unitId: workbook.value.id, subUnitId: sheet.id, primary, visibleStart: firstVisible })
    return
  }
  const next = selectionSheetFreeze(mode, primary, firstVisible, sheet.rowCount, sheet.columnCount)
  if (!next) return
  const current = sheet.freeze
  if (current?.rows === next.rows && current?.columns === next.columns && current?.firstRow === next.firstRow && current?.firstColumn === next.firstColumn) return
  sheet.freeze = next
  commitHistory()
}

function openSearch(revealReplacement = false) {
  if (!canOpenFindPanel.value || findComposing.value) return
  if (!searchOpen.value) {
    findSelectionRanges.value = selectedRanges.value.map(range => ({ ...range }))
    findSelectionOnly.value = selectedRanges.value.some(range => range.startRow !== range.endRow || range.startColumn !== range.endColumn)
  }
  if (revealReplacement) findReplaceOpen.value = true
  searchOpen.value = true
  const studio = props.studio, unitId = workbook.value.id
  void nextTick(() => {
    if (searchOpen.value && canOpenFindPanel.value && studio === props.studio && unitId === workbook.value.id) searchInput.value?.focus()
  })
}
function focusFindMatch(index: number) {
  const match = searchMatches.value[index], request = findRequest.value
  if (!match || !request || !finishEdit() || findRequest.value !== request || searchMatches.value[index] !== match) return
  const sheet = findSheetsById.value.get(match.sheetId), location = parseCellKey(match.key)
  if (!sheet || !location || sheet.visible === false || !canViewProtectedRanges(sheet, [{ startRow: location.row, endRow: location.row,
    startCol: location.col, endCol: location.col }], userId.value)) return
  activeSheetId.value = match.sheetId
  selectCell(match.key, false, true)
  void nextTick(() => { if (activeSheetId.value === match.sheetId && selectedKey.value === match.key) spreadsheetCanvas.value?.ensureVisible(match.key) })
}
function describeFindMatch(match: SheetFindMatch) {
  const sheet = findSheetsById.value.get(match.sheetId), cell = sheet?.cells[match.key]
  return { address: sheet ? `${sheet.name}!${match.key}` : match.key,
    text: findBy.value === 'formula' ? cell?.formula ?? ''
      : presentSheetCellNumber(cell, sheet?.date1904 ?? workbook.value.date1904, officeRegion.value).text }
}
function browseFindResults(): void {
  showFindResults.value = true
  if (searchStatus.value === 'failed' || searchStatus.value === 'cancelled') refreshFind()
  void nextTick(() => findResults.value?.focus())
}
function locateFindResult(index: number, match: SheetFindMatch): void {
  if (searchMatches.value[index] === match) focusFindMatch(index)
}
function findInputComposing(event: KeyboardEvent): boolean {
  return findComposing.value || event.isComposing || event.keyCode === 229
}
function onFindPanelKeydown(event: KeyboardEvent): void {
  if (findInputComposing(event) || event.defaultPrevented) return
  if (event.key === 'Escape') {
    event.preventDefault()
    if (canOpenFindPanel.value) spreadsheetCanvas.value?.focus()
  } else if ((event.ctrlKey || event.metaKey) && !event.altKey && event.key.toLowerCase() === 'h') {
    event.preventDefault()
    openSearch(true)
  }
}
function onFindInputEnter(event: KeyboardEvent, replacement = false): void {
  if (findInputComposing(event)) return
  event.preventDefault()
  void executeRibbon(replacement ? 'sheet.operation.replace' : event.shiftKey ? 'sheet.operation.find-previous' : 'sheet.operation.find-next')
}
function moveFindMatch(direction: 1 | -1) {
  const sheetId = activeSheetId.value
  const index = nextSheetMatchIndex(searchMatches.value, sheetId, selectedKey.value, direction, findDirection.value, findSheetOrder.value)
  focusFindMatch(index)
}
function findNext() { moveFindMatch(1) }
function findPrevious() { moveFindMatch(-1) }
async function applyFindReplace(replaceAll: boolean): Promise<void> {
  const request = findRequest.value, replacement = replaceText.value
  if (!request || searchStatus.value !== 'ready' || replacePending.value) return
  const source = workbook.value, generation = standaloneInputGeneration, navigation = inputNavigationState()
  const matches = searchMatches.value
  const controller = new AbortController()
  replacementController = controller
  replacePending.value = true
  replaceExamined.value = 0
  const current = (): boolean => !controller.signal.aborted && replacementController === controller && workbenchActive.value
    && workbook.value === source && standaloneInputGeneration === generation && inputNavigationState() === navigation
    && findRequest.value === request && replaceText.value === replacement && searchMatches.value === matches
  const assertCurrent = (): void => { if (!current()) throw new Error('替换目标已更改，请重新执行。') }
  try {
    const selectedIndex = activeFindIndex.value?.(selectedKey.value) ?? -1
    const targetIndex = replaceAll ? -1 : selectedIndex >= 0 ? selectedIndex
      : nextSheetMatchIndex(matches, activeSheetId.value, selectedKey.value, 1, request.query.direction, findSheetOrder.value)
    const patches = await prepareSheetFindReplacements({ ...request, query: { ...request.query, replacement } }, matches, replaceAll, targetIndex,
      { signal: controller.signal, assertCurrent, onProgress: examined => { if (current()) replaceExamined.value = examined } })
    if (!patches.length) return

    try {
      for (const patch of patches) {
        const [column, row] = splitKey(patch.key), sheet = findSheetsById.value.get(patch.sheetId)
        const range = { startRow: row - 1, endRow: row - 1, startCol: column, endCol: column }
        if (props.studio && source.id) props.studio.assertCanEditRange(source.id, patch.sheetId, range)
        else if (!sheet || !canEditWorksheetProtection(sheet, userId.value)
          || !canEditProtectedRanges(sheet, [range], userId.value)) throw new Error(t('find.replace-error', 'Replace failed'))
      }
    } catch (error) {
      emit('notify', { type: 'error', message: error instanceof Error ? error.message : t('find.replace-error', 'Replace failed') })
      return
    }

    const candidate = cloneWorkbook(workbook.value)
    const grouped = new Map<string, typeof patches>()
    let prepared = 0
    for (const patch of patches) {
      const sheet = candidate.sheets.find(item => item.id === patch.sheetId)
      if (!sheet) continue
      sheet.cells[patch.key] = patch.cell
      const entries = grouped.get(patch.sheetId) ?? []
      entries.push(patch)
      grouped.set(patch.sheetId, entries)
      if (++prepared % 512 === 0) { await new Promise<void>(resolve => setTimeout(resolve, 0)); assertCurrent() }
    }

    const liveModel = props.studio?.getWorkbookModel(workbook.value.id ?? '')
    const candidateModel = copyWorkbookFormulaClock(liveModel ?? toRaw(workbook.value),
      applyExcelWorkbookView(liveModel ?? createBlankWorkbook(), candidate, officeRegion.value))
    for (const [sheetId, entries] of grouped) {
      const positions = entries.map(({ key }) => {
        const [column, row] = splitKey(key)
        return { row: row - 1, column }
      })
      const result = validateSheetDataValidationChanges(candidateModel, sheetId, positions, sheetValidationSourceReader(userId.value), officeRegion.value)
      const issue = result.issues.find(item => item.severity === 'stop')
      if (issue) {
        emit('notify', { type: 'error', message: `${issue.title}: ${issue.message}` })
        return
      }
      if (result.issues.length) {
        const warning = result.issues[0]!
        emit('notify', { type: warning.severity === 'warning' ? 'warning' : 'info', message: `${warning.title}: ${warning.message}` })
      }
    }

    const previous = source
    try {
      const next = await prepareAxisWorkbookView(candidate, previous)
      if (!current()) return
      applyCommandWorkbook(next)
    } catch (error) {
      emit('notify', { type: 'error', message: error instanceof Error ? error.message : t('find.replace-error', 'Replace failed') })
      return
    }
    const published = workbook.value
    commitHistory({ prepared: true, current: () => workbenchActive.value && workbook.value === published })
    if (workbook.value !== published) return
    const replaced = patches.length
    emit('notify', { type: 'success', message: replaceAll
      ? t('find.replaced-all', `Replaced ${replaced} matches`).replace('{count}', String(replaced))
      : t('find.replaced-one', 'Replaced 1 match') })
    if (replaceAll) moveFindMatch(1)
  } catch (error) {
    if (!controller.signal.aborted) emit('notify', { type: 'error', message: error instanceof Error ? error.message : '无法替换。' })
  } finally {
    if (replacementController === controller) { replacementController = undefined; replacePending.value = false }
  }
}
function closeSearch() { cancelReplacement(); searchOpen.value = false; findReplaceOpen.value = false; findComposing.value = false; showFindResults.value = false; searchText.value = ''; replaceText.value = ''; findSelectionOnly.value = false; findSelectionRanges.value = []; if (!rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus() }
function syncFullscreen() { isFullscreen.value = document.fullscreenElement === workbenchRef.value }
async function toggleFullscreen() {
  const workbench = workbenchRef.value
  if (!workbench) return
  try {
    if (document.fullscreenElement === workbench) await document.exitFullscreen()
    else await workbench.requestFullscreen()
  } catch (error) {
    emit('notify', { type: 'error', message: error instanceof Error ? error.message : '无法切换全屏' })
  }
}

function openPivotPanel(pivotTableId?: string) {
  pivotPanelReportId.value = pivotTableId
  const bounds = selectionBounds(selectedRanges.value)
  pivotSource.value = bounds ? rangeNotation(bounds) : 'A1:C4'
  pivotPanelOpen.value = true
}

function sheetPivotChartUiBlocked(settings = false): boolean {
  return Boolean(editingKey.value || editComposing.value || imageUiOpen.value || printPending.value || watermarkUi.pending.value
    || mergeRequest.value || painterRequest.value || axisSizePending.value || rangeThemePending.value || cellShiftPending.value
    || chartModalOpen.value || chartEditorOpen.value || tableSelectorOpen.value || functionPanelOpen.value || hyperlinkDialogOpen.value
    || renameSheetId.value || customNumberFormatOpen.value || validationPanelOpen.value || conditionalFormattingOpen.value
    || validationCellOpen.value || nativeProtectionOpen.value || nativeEditableDialog.value || protectionPanelOpen.value
    || worksheetProtectionSheetId.value || sparklinePanelOpen.value || pivotPanelOpen.value || !settings && pivotChartPanelOpen.value
    || slicerPanelOpen.value || dataPanelOpen.value || outlineUiOpen.value || shapeUiOpen.value || dataToolDialogs.blocked())
}

function openPivotChartPanel(params?: Record<string, unknown>): boolean {
  const sheetId = activeSheet.value?.id, unitId = workbook.value.id ?? detachedFormulaDocumentId
  if (!sheetId || params?.unitId && params.unitId !== unitId
    || params?.subUnitId && params.subUnitId !== sheetId || params?.sheetId && params.sheetId !== sheetId) return false
  const model = readPivotTablePanelWorkbook(pivotPanelHost)
  if (!model) return false
  const requestedChartId = typeof params?.pivotChartId === 'string' ? params.pivotChartId : typeof params?.chartId === 'string' ? params.chartId : undefined
  const ref = selectedDrawingRefs.value.length === 1 ? selectedDrawingRefs.value[0] : undefined
  const selectedChart = model.charts?.find(chart => chart.id === (requestedChartId ?? (ref?.kind === 'chart' ? ref.id : undefined)) && chart.sheetId === sheetId && (chart.pivotTableId || chart.ownedPivot))
  if (requestedChartId && !selectedChart) return false
  const initialFieldId = typeof params?.fieldId === 'string' ? params.fieldId : undefined
  if (initialFieldId && (!selectedChart || !getPivotChartConfiguredField(model, selectedChart, initialFieldId))) return false
  if (params?.mode !== undefined && params.mode !== 'withPivotTable' && params.mode !== 'chartOnly') return false
  const primary = parseCellKey(selectedKey.value), menuSource = readPivotChartMenuSource(model, sheetId, {
    ranges: selectedModelRanges(), primary: primary ? { row: primary.row, column: primary.col } : undefined,
  })
  const sourceRange = menuSource?.range
  const pivotTableId = typeof params?.pivotTableId === 'string' ? params.pivotTableId : selectedChart?.pivotTableId ?? menuSource?.pivotTable?.id
  if (pivotTableId && !model.pivotTables?.some(pivot => pivot.id === pivotTableId)) return false
  return openPivotChart({ chartId: selectedChart?.id, pivotTableId, initialFieldId,
    sourceKind: selectedChart?.ownedPivot ? 'range' : pivotTableId ? 'pivotTable' : 'range', sourceSheetId: sheetId, sourceRange,
    createMode: params?.mode as 'withPivotTable' | 'chartOnly' | undefined, sidebar: params?.sidebar === true })
}

function openPivotChartFieldSettings(chartId: string, fieldId: string): boolean {
  return openPivotChartPanel({ pivotChartId: chartId, fieldId })
}

function openDataValidationPanel(initialType?: 'checkbox' | 'list' | 'date' | 'time', ruleId?: string): void {
  if (!finishEdit()) return
  closeNumberFormatPanel()
  validationPanelRuleId.value = ruleId
  validationPanelRange.value = selectedModelRanges().map(range => formatValidationRange(range)).join(', ') || selectedKey.value
  validationPanelInitialType.value = initialType
  const owner = dataValidationPanelContext.value
  if (validationPanelOpen.value && owner) { if (ruleId) owner.showRule(ruleId); else owner.showRules() }
  else openDataValidationOwner(initialType, ruleId)
}

function selectedModelRanges() {
  return selectedRanges.value.map(range => ({
    startRow: range.startRow,
    endRow: range.endRow,
    startCol: range.startColumn,
    endCol: range.endColumn,
  }))
}

function refreshValidationView(studio: OfficeStudio, unitId: string, current: () => boolean): void {
  const model = studio.getWorkbookModel(unitId)
  if (!model || !current()) return
  applyExternalWorkbook(readStudioWorkbookView(model))
  if (current()) commitHistory({ prepared: true, syncSelection: false, current })
}

function applyQuickDataValidation(action: unknown): void {
  if (!props.studio || !workbook.value.id || !activeSheet.value || !canEditValidationSelection.value || !finishEdit()) return
  void submitQuickDataValidation(action)
}
function conditionalFormattingHostCurrent(studio: OfficeStudio | undefined, unitId: string | undefined, sheetId: string): boolean {
  return workbenchActive.value && props.studio === studio && workbook.value.id === unitId && activeSheetId.value === sheetId
    && (!studio || unitId !== undefined && studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook'
      && studio.getWorkbookModel(unitId)?.activeSheetId === sheetId)
}
function openConditionalFormattingPanel(initialType?: ConditionalFormatPanelInitialType): void {
  if (!canUseConditionalFormattingSelection.value) return
  openConditionalFormattingOwner(initialType)
}
function runQuickConditionalFormatting(id: QuickConditionalFormatCommandId, params?: unknown): void {
  const sheet = activeSheet.value
  if (!sheet || !canUseConditionalFormattingSelection.value) return
  if (id === QUICK_CONDITIONAL_FORMAT_COMMANDS.clearWorksheet && !canQuickFormatWorksheet.value) return
  const studio = props.studio, unitId = workbook.value.id, sheetId = sheet.id, ranges = selectedModelRanges()
  const current = () => conditionalFormattingHostCurrent(studio, unitId, sheetId)
  if (!current()) return
  const options = params as Pick<QuickConditionalFormatInput, 'types' | 'iconSet'> | undefined
  if (studio) {
    const expectedRevision = unitId ? studio.getWorkbookRevision(unitId) : undefined
    const expectedHistoryGeneration = unitId ? studio.editor.history.captureSavepoint(unitId).generation : undefined
    const expectedUserId = studio.currentUserId
    if (!unitId || !studio.executeCommandSync<QuickConditionalFormatInput, boolean>(id, {
      ...options, unitId, sheetId, ranges, host: 'workbench', expectedRevision, expectedHistoryGeneration, expectedUserId,
    })) return
    const model = studio.getWorkbookModel(unitId)
    if (!model || !current() || studio.getWorkbookRevision(unitId) !== (expectedRevision ?? 0) + 1
      || studio.editor.history.captureSavepoint(unitId).generation !== expectedHistoryGeneration || studio.currentUserId !== expectedUserId) return
    workbook.value = readStudioWorkbookView(model)
    commitHistory({ prepared: true, syncSelection: false, current })
    return
  }
  const candidate = cloneWorkbook(workbook.value), candidateSheet = candidate.sheets.find(item => item.id === sheetId)
  if (!candidateSheet) return
  const rules = quickConditionalFormatRules(candidateSheet.conditionalFormats ?? [], ranges, id, options ?? {})
  if (!applySheetConditionalFormatsCommand(candidateSheet, rules, userId.value).changed || !current()) return
  workbook.value = candidate
  commitHistory()
}
watch([workbenchActive, () => props.studio, () => workbook.value.id, activeSheetId], () => sparklinePanel.value?.cancelRangePick(), { flush: 'sync' })
function dispatchSparklineUi(command: SheetSparklineUiCommand, raw?: unknown): boolean {
  const studio = props.studio, unitId = workbook.value.id
  if (!studio || !unitId || studio.isDisposed) return false
  const input = sheetSparklineUiInput(raw), guard = workbookCommandGuard(raw)
  if (input.unitId !== undefined && input.unitId !== unitId || input.hostId !== undefined && input.hostId !== ribbonEditorOwner) return false
  const signature = workbookCommandParamsSignature(input)
  const request = bindWorkbookCommandGuard({ ...input, hostId: ribbonEditorOwner, unitId }, () => {
    guard?.()
    if (workbookCommandParamsSignature(sheetSparklineUiInput(raw)) !== signature) throw new Error('迷你图面板目标已更改。')
  })
  return studio.executeCommandSync<SheetSparklineUiInput, boolean>(command, request)
}
function openSparklinePanel(params?: unknown, presentation?: SparklineWorkbenchContext['presentation']): boolean {
  const studio = props.studio, sheet = activeSheet.value, unitId = workbook.value.id
  if (!studio || !sheet || !unitId || !canQuickFormatSelection.value || sheet.chartSheet || sparklinePanelOpen.value) return false
  const input = sheetSparklineUiInput(params)
  if ((input.subUnitId ?? input.sheetId ?? sheet.id) !== sheet.id || (input.unitId ?? unitId) !== unitId
    || input.expectedRevision !== undefined && input.expectedRevision !== studio.getWorkbookRevision(unitId)) return false
  const primary = input.primary
  if (typeof primary === 'object' && ((primary.unitId ?? unitId) !== unitId || (primary.sheetId ?? sheet.id) !== sheet.id)) return false
  if (presentation === 'selector' && (primary !== undefined || input.groupId !== undefined)) return false
  const entries = input.range ? [input.range] : input.ranges
  const ranges = entries ? entries.map(range => sparklineApiRangeReference(studio, unitId, sheet.id, range, true)) : selectedRanges.value.map(rangeNotation)
  const targets = ranges.length ? ranges : [selectedKey.value]
  const snapshot = readSparklinePanelState(studio, { workbookId: unitId, sheetId: sheet.id }, targets)
  let anchor: SparklinePanelAnchor | undefined
  if (presentation === 'settings' || primary !== undefined || input.groupId !== undefined) {
    const address = primary !== undefined ? sparklinePrimaryAddress(primary) : input.groupId === undefined ? selectedKey.value : undefined
    anchor = resolveSparklinePanelAnchor(snapshot, address, input.groupId)
    if (!anchor) return false
  }
  const targetRanges = anchor ? snapshot.selectedGroups.find(group => group.groupId === anchor!.groupId)!.targetRanges : targets
  if (!canEditSparklinePanelRanges(snapshot.owner, targetRanges) || !sparklinePanelOwnerCurrent(snapshot.owner)) return false
  sparklineTargetRange.value = targets[0]!
  const context: SparklineWorkbenchContext = { key: ++sparklineContextSequence, presentation, anchor, studio, workbookId: unitId, sheetId: sheet.id,
    targetRange: targets[0]!, targetRanges: [...targets],
    setOpen(open) { if (sparklineContext.value === context) sparklinePanelOpen.value = open },
    applied() {
      if (sparklineContext.value !== context || props.studio !== studio || !workbenchActive.value || activeSheetId.value !== context.sheetId) return
      const model = studio.getWorkbookModel(unitId)
      if (model) { workbook.value = readStudioWorkbookView(model); commitHistory({ prepared: true, syncSelection: false }) }
    },
    closed(owner) {
      if (sparklineContext.value !== context || sparklinePanelOpen.value) return
      sparklineContext.value = undefined
      if (!owner || !sparklinePanelOwnerCurrent(owner, true)) return
      void nextTick(() => { if (!sparklineContext.value && workbenchActive.value && props.studio === studio && !editingKey.value
        && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value && !axisSizePending.value && !rangeThemePending.value && !cellShiftPending.value
        && sparklinePanelOwnerCurrent(owner, true)) spreadsheetCanvas.value?.focus() })
    },
  }
  sparklineContext.value = context; sparklinePanelOpen.value = true
  return true
}
function removeContextSparklines(params?: unknown): void {
  const studio = props.studio, sheet = activeSheet.value, unitId = workbook.value.id
  if (!studio || !sheet || !unitId || !workbenchActive.value) return
  if (params !== undefined && (!params || typeof params !== 'object' || Array.isArray(params))) throw new TypeError('迷你图删除上下文无效。')
  const input = params as { sheetId?: string; ranges?: import('../api/events.ts').ApiRange[]; expectedRevision?: number; isSingle?: boolean } | undefined
  if (input?.sheetId !== undefined && input.sheetId !== sheet.id) throw new Error('迷你图右键目标已更改。')
  const changed = studio.executeCommandSync(SPARKLINE_PUBLIC_COMMANDS.remove, { targetInfo: { unitId, subUnitId: sheet.id }, ranges: input?.ranges,
    isSingle: input?.isSingle ?? true, expectedRevision: input?.expectedRevision ?? studio.getWorkbookRevision(unitId),
    historyGeneration: studio.editor.history.captureSavepoint(unitId).generation, expectedUserId: studio.currentUserId, host: 'workbench' })
  if (changed) { const model = studio.getWorkbookModel(unitId); if (model) { workbook.value = readStudioWorkbookView(model); commitHistory({ prepared: true, syncSelection: false }) } }
}
function changeOutline(axis: SheetAxis, operation: SheetOutlineOperation): void {
  const range = selectedRanges.value.length === 1 ? selectedRanges.value[0] : undefined
  if (!range) return
  const start = axis === SheetAxes.Row ? range.startRow : range.startColumn
  const end = axis === SheetAxes.Row ? range.endRow : range.endColumn
  runOutlineCommand({ kind: operation, axis, start, end })
}
function runOutlineCommand(action: SheetOutlineAction, context?: Pick<ChangeSheetOutlineInput, 'expectedRevision' | 'expectedHistoryGeneration' | 'expectedUserId' | 'host'>): void {
  const sheet = activeSheet.value
  if (!sheet) return
  try {
    const unitId = workbook.value.id
    if (props.studio && unitId && props.studio.getWorkbookModel(unitId)) {
      if (!props.studio.executeCommandSync<ChangeSheetOutlineInput, boolean>(CHANGE_SHEET_OUTLINE_COMMAND, { unitId, sheetId: sheet.id, action,
        expectedRevision: context?.expectedRevision ?? props.studio.getWorkbookRevision(unitId),
        expectedHistoryGeneration: context?.expectedHistoryGeneration ?? props.studio.editor.history.captureSavepoint(unitId).generation,
        expectedUserId: context?.expectedUserId ?? userId.value, host: context?.host ?? 'workbench' })) return
      const model = props.studio.getWorkbookModel(unitId)
      if (model) workbook.value = readStudioWorkbookView(model)
    } else {
      const outline = getSheetOutlineUpdate(sheet, action, userId.value)
      if (!outline) return
      const outlineHiddenRowSpans = getSheetOutlineHiddenSpans(outline, 'row', sheet.rowCount)
      const outlineHiddenColumnSpans = getSheetOutlineHiddenSpans(outline, 'column', sheet.columnCount)
      workbook.value = { ...workbook.value, sheets: workbook.value.sheets.map(candidate => candidate.id === sheet.id
        ? { ...candidate, outline, outlineHiddenRowSpans, outlineHiddenColumnSpans, outlineHiddenRows: undefined, outlineHiddenColumns: undefined }
        : candidate) }
    }
    commitHistory()
  } catch (error) {
    emit('notify', { type: 'warning', message: error instanceof Error ? error.message : '大纲操作失败。' })
  }
}
function openFunctionPanel(category?: string): void {
  if (category !== undefined && category !== '常用与统计' && !SHEET_FUNCTION_CATALOG.some(entry => entry.category === category)) return
  functionCategory.value = category ?? null
  if (category && !functionEntries.value.some(entry => entry.name === functionName.value)) {
    functionName.value = functionEntries.value[0]!.name
  }
  functionArguments.value = ''
  functionError.value = ''
  const studio = props.studio, unitId = workbook.value.id, model = studio && unitId ? studio.getWorkbookModel(unitId) : undefined
  functionPanelTarget.value = { studio, unitId, sheetId: activeSheetId.value, key: selectedKey.value,
    revision: model && studio && unitId ? studio.getWorkbookRevision(unitId) : standaloneInputGeneration, userId: userId.value,
    ...(model && studio && unitId ? { model, historyOwner: studio.editor.history.units[unitId],
      historyGeneration: studio.editor.history.captureSavepoint(unitId).generation } : { standaloneOwner: standaloneFormulaOwner }) }
  functionPreviewRequest.value = undefined
  functionReferenceRequest.value = undefined
  functionReferenceResult.value = undefined
  functionExternalFormulaPicks.value = []
  functionReferenceExternalPicks = undefined
  functionPanelOpen.value = true
}
function openFunctionCatalog(): boolean {
  if (!canUseFunctionCatalog.value) return false
  functionCatalogOpen.value = true
  return true
}
function closeFunctionCatalog(): void {
  functionCatalogOpen.value = false
  const studio = props.studio, unitId = workbook.value.id, sheetId = activeSheetId.value
  void nextTick(() => {
    if (studio === props.studio && unitId === workbook.value.id && sheetId === activeSheetId.value && workbenchActive.value
      && !functionCatalogOpen.value && !editingKey.value && !existingSheetSidebarOpen.value) spreadsheetCanvas.value?.focus()
  })
}
function insertCatalogFunction(name: string): void {
  const sheet = activeSheet.value
  if (!sheet || !functionCatalogOpen.value || !canUseFunctionCatalog.value || !SHEET_FUNCTION_CATALOG.some(entry => entry.name === name)) return
  beginEdit(sheetCellContentKey(sheet, selectedKey.value), `=${name}(`, 'formula')
}
function functionPanelOwnerCurrent(target: SheetFunctionPanelTarget): boolean {
  const studio = props.studio
  if (functionPanelTarget.value !== target || target.studio !== studio || target.unitId !== workbook.value.id
    || target.userId !== userId.value || !workbenchActive.value || studio?.isDisposed) return false
  if (target.model && studio && target.unitId) return studio.activeWorkbookId === target.unitId && studio.editor.state.activeKind === 'workbook'
    && !!studio.getWorkbookModel(target.unitId) && studio.getWorkbookRevision(target.unitId) === target.revision
    && studio.editor.history.units[target.unitId] === target.historyOwner
    && studio.editor.history.captureSavepoint(target.unitId).generation === target.historyGeneration
  return target.standaloneOwner === standaloneFormulaOwner && standaloneInputGeneration === target.revision
    && (!studio || !target.unitId || !studio.getWorkbookModel(target.unitId))
}
function functionPanelCurrent(): boolean {
  const target = functionPanelTarget.value, studio = props.studio
  const sheet = target && workbook.value.sheets.find(sheet => sheet.id === target.sheetId)
  const position = target && parseCellKey(target.key)
  if (!functionPanelOpen.value || !target || !sheet || sheet.chartSheet || !position || position.row < 0 || position.col < 0
    || position.row >= sheet.rowCount || position.col >= sheet.columnCount || contextReadOnly.value) return false
  try {
    if (!functionPanelOwnerCurrent(target)) return false
    const range = { startRow: position.row, endRow: position.row, startCol: position.col, endCol: position.col }
    const permissionGeneration = target.model && studio && target.unitId ? studio.getWorkbookProtectionPermissionGeneration(target.unitId) : undefined
    if (!canViewWorksheetProtection(sheet, target.userId) || !canEditWorksheetProtection(sheet, target.userId)
      || !canViewProtectedRanges(sheet, [range], target.userId) || !canEditProtectedRanges(sheet, [range], target.userId)) return false
    const model = target.model && studio && target.unitId ? studio.getWorkbookModel(target.unitId) : drawingWorkbook.value
    const modelSheet = model?.sheets.find(candidate => candidate.id === target.sheetId)
    if (target.model && studio && target.unitId) {
      studio.assertContentReadAllowed(target.unitId); studio.assertContentEditAllowed(target.unitId)
      studio.assertCanViewWorksheet(target.unitId, target.sheetId); studio.assertCanEditWorksheet(target.unitId, target.sheetId)
      studio.assertCanViewRange(target.unitId, target.sheetId, range); studio.assertCanEditRange(target.unitId, target.sheetId, range)
    }
    if (!model || !modelSheet || !canNativeCellEdit(model, modelSheet, position.row, position.col, nativeRangeAccess())) return false
    const currentGeneration = target.model && studio && target.unitId ? studio.getWorkbookProtectionPermissionGeneration(target.unitId) : undefined
    return permissionGeneration === currentGeneration && functionPanelOpen.value && !contextReadOnly.value && functionPanelOwnerCurrent(target)
  } catch { return false }
}
const { state: functionPreviewState } = useSheetFunctionPreview({ studio: () => props.studio, view: () => workbook.value,
  target: () => functionPanelTarget.value, request: () => functionPreviewRequest.value, references: () => functionExternalFormulaPicks.value,
  open: () => functionPanelOpen.value, active: () => workbenchActive.value, current: functionPanelCurrent,
  userId: () => userId.value, region: () => officeRegion.value, epoch: () => sparklineSourceEpoch.value,
  standaloneOwner: () => standaloneFormulaOwner, standaloneRevision: () => standaloneInputGeneration,
  standaloneDocumentId: detachedFormulaDocumentId })
function requestFunctionPreview(request?: SheetFunctionPreviewRequest): void {
  functionPreviewRequest.value = request && functionPanelCurrent() ? request : undefined
}
function requestFunctionReference(request?: SheetFunctionReferenceRequest): void {
  functionReferenceRequest.value = request && functionPanelCurrent() ? request : undefined
  if (functionReferenceExternalPicks?.id !== functionReferenceRequest.value?.id) functionReferenceExternalPicks = undefined
}
function finishFunctionReference(id: number, accepted: boolean): void {
  if (accepted && functionReferenceExternalPicks?.id === id && functionPanelCurrent()) {
    functionExternalFormulaPicks.value = functionReferenceExternalPicks.picks
  }
  functionReferenceExternalPicks = undefined
}
watch(functionName, () => { functionExternalFormulaPicks.value = []; functionReferenceExternalPicks = undefined }, { flush: 'sync' })
watch(functionPanelOpen, open => {
  if (open) return
  const target = functionPanelTarget.value
  functionPreviewRequest.value = undefined
  functionReferenceRequest.value = undefined; functionReferenceResult.value = undefined
  functionExternalFormulaPicks.value = []; functionReferenceExternalPicks = undefined
  if (target && functionPanelOwnerCurrent(target)) switchDisplayedSheet(target.sheetId)
  functionPanelTarget.value = undefined
})
watch([() => props.studio, () => workbook.value.id, workbenchActive, userId], () => {
  if (functionPanelOpen.value && !functionPanelCurrent()) {
    functionPanelTarget.value = undefined; functionReferenceRequest.value = undefined; functionPanelOpen.value = false
  }
}, { flush: 'sync' })
function insertFunction(): void {
  if (!functionPanelCurrent()) { functionError.value = '插入目标、权限或内容已更改，请重新打开插入函数。'; return }
  try {
    const picks = functionExternalFormulaPicks.value
    const formula = buildSheetFunctionFormula(functionName.value, functionArguments.value, picks)
    const target = functionPanelTarget.value!
    switchDisplayedSheet(target.sheetId)
    if (activeSheetId.value !== target.sheetId || !functionPanelCurrent()) return
    const prior = editSession.value
    beginEdit(target.key, formula, 'formula')
    if (!editSession.value || prior === editSession.value || editSession.value.documentId !== (target.unitId ?? detachedFormulaDocumentId)
      || editSession.value.sheetId !== target.sheetId || editRecorder?.value !== formula) return
    externalFormulaPicks = picks
    functionPanelOpen.value = false
  } catch (error) { functionError.value = error instanceof Error ? error.message : '无法插入函数。' }
}

function canReadSheetContentOwner(): boolean {
  sparklineSourceEpoch.value // Recheck content guards on permission/revision publication.
  const api = props.studio, unitId = workbook.value.id
  if (!api || !unitId) return true
  if (api.isDisposed) return false
  try { api.assertContentReadAllowed(unitId); return true } catch { return false }
}
function selectedCellCommentAccess(key: string) {
  const sheet = activeSheet.value, point = parseCellKey(key)
  if (!sheet || sheet.chartSheet || !point || !workbenchActive.value || editComposing.value || !canReadSheetContentOwner()) return undefined
  const merge = selectionMergeGeometry.value?.mergeAt(point.row, point.col), row = merge?.startRow ?? point.row, col = merge?.startColumn ?? point.col
  const range = { startRow: row, startCol: col, endRow: merge?.endRow ?? row, endCol: merge?.endColumn ?? col }
  if (!canViewWorksheetProtection(sheet, userId.value) || !canViewProtectedRanges(sheet, [range], userId.value)) return undefined
  const editable = !contextReadOnly.value && !nativeSheetRestriction(sheet.nativeProtection ?? undefined, 'objects')
    && canEditWorksheetProtection(sheet, userId.value) && canEditProtectedRanges(sheet, [range], userId.value)
  return { sheet, point, range, editable }
}
function selectedNoteAccess(key: string) {
  const access = selectedCellCommentAccess(key)
  if (!access) return undefined
  const { sheet, point, range } = access, note = sheetCellCommentAt(sheet.cellNotes, point, range)
  const row = note?.row ?? range.startRow, col = note?.col ?? range.startCol
  let editable = access.editable && !sheet.cellThreads?.some(item => item.row === row && item.col === col)
  const api = props.studio, id = workbook.value.id
  if (editable && api && id) try { api.assertContentEditAllowed(id) } catch { editable = false }
  return { present: !!note, editable, open: !!note || editable, row, col, note, sheet, range }
}
function selectedThreadAccess(key: string) {
  const access = selectedCellCommentAccess(key)
  if (!access) return undefined
  const { sheet, point, range } = access, thread = sheetCellCommentAt(sheet.cellThreads, point, range)
  const row = thread?.row ?? range.startRow, col = thread?.col ?? range.startCol
  let editable = access.editable && !sheet.cellNotes?.some(item => item.row === row && item.col === col)
  const api = props.studio, id = workbook.value.id
  if (editable && api && id) try { api.assertSheetThreadWriteAllowed(id, { sheetId: sheet.id, row, col, rootId: thread?.root.id }) }
  catch { editable = false }
  return { present: !!thread, editable, open: !!thread || editable, row, col, thread, sheet, range }
}
function noteTarget(row: number, col: number): SheetCellNoteTarget {
  const studio = props.studio, unitId = workbook.value.id ?? detachedFormulaDocumentId
  const managed = !!studio && !studio.isDisposed && !!studio.getWorkbookModel(unitId)
  return { unitId, sheetId: activeSheetId.value, row, col, expectedUserId: userId.value,
    expectedRevision: managed ? studio.getWorkbookRevision(unitId) : standaloneInputGeneration,
    expectedHistoryGeneration: managed ? studio.editor.history.captureSavepoint(unitId).generation : standaloneInputGeneration + 1 }
}
function cellNoteCurrent(target: SheetCellNoteTarget): boolean {
  if (!workbenchActive.value || editComposing.value || editingKey.value || props.studio?.isDisposed) return false
  const current = noteTarget(target.row, target.col)
  return target.unitId === current.unitId && target.sheetId === current.sheetId
    && (target.expectedRevision === undefined || target.expectedRevision === current.expectedRevision)
    && (target.expectedHistoryGeneration === undefined || target.expectedHistoryGeneration === current.expectedHistoryGeneration)
    && (target.expectedUserId === undefined || target.expectedUserId === current.expectedUserId)
}
function sameCellNote(a?: SheetCellNote, b?: SheetCellNote): boolean {
  return a === b || !!a && !!b && a.row === b.row && a.col === b.col && a.author === b.author && a.text === b.text
    && a.visible === b.visible && a.nativeText === b.nativeText && a.anchor?.join() === b.anchor?.join()
}
function readCellNoteSession(target: SheetCellNoteTarget, id: number): CellNoteSession | undefined {
  if (!cellNoteCurrent(target)) return
  const api = props.studio, previous = cellNoteSession.value, thread = cellThreadSession.value, epoch = cellNoteEpoch
  const info = selectedNoteAccess(cellAddress(target.row, target.col))
  if (!info?.open) return
  const context = Object.freeze(noteTarget(info.row, info.col)), key = cellAddress(info.row, info.col)
  const book = api?.getWorkbookModel(context.unitId)
  const note = api && book ? readSheetCellNoteForEditor(api, context) : info.note
  // BeforeCommandExecute can cancel a read. CommandExecuted can change the user,
  // open a different editor, replace the workbook or revoke access synchronously.
  if (note === false || api !== props.studio || epoch !== cellNoteEpoch || previous !== cellNoteSession.value
    || thread !== cellThreadSession.value || !cellNoteCurrent(context) || api?.getWorkbookModel(context.unitId) !== book
    || (api && api.currentUserId !== context.expectedUserId)) return
  const latest = selectedNoteAccess(key)
  if (!latest?.open || latest.row !== context.row || latest.col !== context.col || !sameCellNote(note, latest.note)) return
  return { id, studio: api, target: context, note, key,
    anchors: sheetCellCommentsInRange(latest.sheet.cellNotes, latest.range).map(item => cellAddress(item.row, item.col)) }
}
function openCellNoteTarget(target: SheetCellNoteTarget): boolean {
  const session = readCellNoteSession(target, cellNoteEpoch + 1)
  if (!session) return false
  closeCellThread()
  cellNoteEpoch = session.id
  cellNoteError.value = ''
  cellNoteSession.value = session
  return true
}
function readCellThreadSession(target: SheetCellNoteTarget): CellThreadSession | undefined {
  if (!cellNoteCurrent(target)) return
  const api = props.studio, epoch = cellThreadEpoch, noteEpoch = cellNoteEpoch, selection = inputNavigationState()
  const info = selectedThreadAccess(cellAddress(target.row, target.col))
  if (!info?.open) return
  const context = Object.freeze(noteTarget(info.row, info.col)), key = cellAddress(info.row, info.col)
  const book = api?.getWorkbookModel(context.unitId)
  const thread = api && book ? readSheetCellThreadForEditor(api, context) : info.thread && cloneModel(info.thread)
  if (thread === false || epoch !== cellThreadEpoch || noteEpoch !== cellNoteEpoch || api !== props.studio
    || !cellNoteCurrent(context) || api?.getWorkbookModel(context.unitId) !== book || selection !== inputNavigationState()
    || (api && api.currentUserId !== context.expectedUserId)) return
  const latest = selectedThreadAccess(key)
  if (!latest?.open || latest.row !== context.row || latest.col !== context.col || !equivalentModelData(thread, latest.thread)) return
  return { id: epoch + 1, studio: api, book, target: context, thread, key,
    anchors: sheetCellCommentsInRange(latest.sheet.cellThreads, latest.range).map(item => cellAddress(item.row, item.col)) }
}
function openCellThreadTarget(target: SheetCellNoteTarget): boolean {
  const session = readCellThreadSession(target)
  if (!session) return false
  closeCellNote()
  cellThreadEpoch = session.id
  cellThreadError.value = ''
  cellThreadSession.value = session
  return true
}
function cellThreadCurrent(session: CellThreadSession, write = false): boolean {
  const { target, studio } = session
  if (session !== cellThreadSession.value || studio !== props.studio || !cellNoteCurrent(target)
    || studio?.getWorkbookModel(target.unitId) !== session.book || (studio && studio.currentUserId !== target.expectedUserId)) return false
  const access = selectedThreadAccess(session.key)
  return !!access?.open && (!write || access.editable) && access.row === target.row && access.col === target.col
    && equivalentModelData(session.thread, access.thread)
}
function showCellComment(commandId: typeof SHEET_CELL_NOTE_COMMANDS.open | typeof SHEET_CELL_THREAD_COMMANDS.open | typeof SHEET_CELL_THREAD_COMMANDS.add, params?: unknown): void {
  const requested = params && typeof params === 'object' && 'key' in params && typeof params.key === 'string' ? params.key : selectedKey.value
  if (!finishEdit()) return
  const thread = commandId !== SHEET_CELL_NOTE_COMMANDS.open
  const info = thread ? selectedThreadAccess(requested) : selectedNoteAccess(requested)
  if (!info?.open || commandId === SHEET_CELL_THREAD_COMMANDS.add && !info.editable) return
  const target = noteTarget(info.row, info.col), api = props.studio
  if (!cellCommentRequestMatches(target, params)) return
  try {
    if (api?.getWorkbookModel(target.unitId)) api.executeCommandSync(commandId, target)
    else if (thread) openCellThreadTarget(target)
    else openCellNoteTarget(target)
  } catch (error) { emit('notify', { type: 'error', message: error instanceof Error ? error.message : '评论或批注无法打开。' }) }
}
function cellCommentRequestMatches(target: SheetCellNoteTarget, params?: unknown): boolean {
  if (!params || typeof params !== 'object') return true
  return (!('unitId' in params) || params.unitId === undefined || params.unitId === target.unitId)
    && (!('sheetId' in params) || params.sheetId === target.sheetId)
    && (!('expectedRevision' in params) || params.expectedRevision === undefined || params.expectedRevision === target.expectedRevision)
    && (!('expectedHistoryGeneration' in params) || params.expectedHistoryGeneration === undefined || params.expectedHistoryGeneration === target.expectedHistoryGeneration)
    && (!('expectedUserId' in params) || params.expectedUserId === undefined || params.expectedUserId === target.expectedUserId)
}
function closeCellNote(id?: number, restoreFocus = false): void {
  if (id !== undefined && cellNoteSession.value?.id !== id) return
  const epoch = ++cellNoteEpoch
  cellNoteSession.value = undefined
  cellNoteError.value = ''
  if (restoreFocus) void nextTick(() => {
    if (epoch === cellNoteEpoch && workbenchActive.value && !cellThreadSession.value && !editingKey.value) spreadsheetCanvas.value?.focus()
  })
}
onDeactivated(() => closeCellNote())
onUnmounted(() => closeCellNote())
function closeCellThread(id?: number): void {
  if (id !== undefined && cellThreadSession.value?.id !== id) return
  cellThreadEpoch++
  cellThreadSession.value = undefined
  cellThreadError.value = ''
}
onDeactivated(() => closeCellThread())
onUnmounted(() => closeCellThread())
type SheetCellNoteContextCommand = typeof SHEET_CELL_NOTE_COMMANDS['remove' | 'toggleVisibility']
function publishCellNote(target: SheetCellNoteTarget, commandId: SheetCellNoteContextCommand | typeof SHEET_CELL_NOTE_COMMANDS.set,
  change?: SheetCellNoteChange, owner?: CellNoteSession): boolean {
  const api = props.studio
  if (!cellNoteCurrent(target) || api?.getCommandDisabledReasons(commandId, target.unitId).length) return false
  if (api?.getWorkbookModel(target.unitId)) {
    if (owner) {
      const navigation = api.workbenchNavigationGeneration, selection = inputNavigationState()
      const sameLocation = () => !api.isDisposed && props.studio === api && api.workbenchNavigationGeneration === navigation
        && selection === inputNavigationState() && cellNoteSession.value === owner
      const outcome = executeSheetCellNoteEdit(api, target, change, () => sameLocation()
        && api === props.studio && cellNoteCurrent(target) && selectedNoteAccess(owner.key)?.editable === true)
      if (outcome !== 'saved' || !sameLocation()) {
        if (outcome === 'stale' || !sameLocation()) closeCellNote(owner.id)
        return false
      }
    } else if (!api.executeCommandSync(commandId, change ? { ...target, change } : target)) return false
    const committed = noteTarget(target.row, target.col)
    const result = api.getWorkbookModel(target.unitId)
    if (result && workbenchActive.value && workbook.value.id === target.unitId && props.studio === api && userId.value === target.expectedUserId) {
      applyExternalWorkbook(readStudioWorkbookView(result, api))
      commitHistory({ prepared: true, syncSelection: false, current: owner ? () => props.studio === api && cellNoteCurrent(committed) : undefined })
    }
    if (owner && (!result || props.studio !== api || !cellNoteCurrent(committed) || api.getWorkbookModel(target.unitId) !== result)) {
      closeCellNote(owner.id)
      return false
    }
  } else {
    const candidate = applyExcelWorkbookView(createBlankWorkbook(), workbook.value, officeRegion.value)
    const sheet = candidate.sheets.find(item => item.id === target.sheetId)
    if (!sheet) return false
    const range = sheetCellNoteRange(sheet, target.row, target.col)
    const changed = commandId === SHEET_CELL_NOTE_COMMANDS.toggleVisibility
      ? toggleSheetCellNoteVisibility(sheet, range, target)
      : changeSheetCellNote(sheet, range, userId.value, change, target)
    if (!changed) return false
    const generation = standaloneInputGeneration
    applyCommandWorkbook({ ...workbook.value, sheets: workbook.value.sheets.map(item => item.id === target.sheetId
      ? { ...item, cellNotes: sheet.cellNotes, rowCount: sheet.rowCount ?? item.rowCount, columnCount: sheet.columnCount ?? item.columnCount } : item) })
    const view = workbook.value
    commitHistory({ prepared: true, syncSelection: false, current: owner ? () => view === workbook.value && cellNoteSession.value === owner : undefined })
    if (owner && (view !== workbook.value || standaloneInputGeneration !== generation + 2)) {
      closeCellNote(owner.id)
      return false
    }
  }
  return true
}
function applyContextCellNote(commandId: SheetCellNoteContextCommand, params: unknown): boolean {
  if (!params || typeof params !== 'object' || !('key' in params) || typeof params.key !== 'string') return false
  const access = selectedNoteAccess(params.key)
  if (!access?.editable || !access.present) return false
  const target = noteTarget(access.row, access.col), api = props.studio
  if (!cellCommentRequestMatches(target, params)) return false
  try {
    const changed = publishCellNote(target, commandId)
    if (changed && props.studio === api && workbenchActive.value && activeSheetId.value === target.sheetId && userId.value === target.expectedUserId
      && (workbook.value.id ?? detachedFormulaDocumentId) === target.unitId && !editingKey.value && !cellNoteSession.value && !cellThreadSession.value) spreadsheetCanvas.value?.focus()
    return changed
  } catch (error) {
    emit('notify', { type: 'error', message: error instanceof Error ? error.message : '批注未能保存。' })
    return false
  }
}
function applyCellNote(id: number, change?: SheetCellNoteChange, keepOpen = false): boolean {
  const session = cellNoteSession.value
  if (!session || session.id !== id || publishingCellNote) return false
  const { target } = session
  const access = selectedNoteAccess(session.key)
  if (!cellNoteCurrent(target) || session.studio !== props.studio || !access?.editable || access.row !== target.row || access.col !== target.col
    || !sameCellNote(session.note, access.note)) { closeCellNote(id); return false }
  const commandId = change ? SHEET_CELL_NOTE_COMMANDS.set : SHEET_CELL_NOTE_COMMANDS.remove
  const unchanged = change && session.note && change.text === session.note.text && (change.visible ?? session.note.visible) === session.note.visible
    && (!change.anchor || change.anchor.join() === session.note.anchor?.join())
  publishingCellNote = session
  try {
    if (!unchanged && !publishCellNote(target, commandId, change, session)) {
      if (cellNoteSession.value === session) cellNoteError.value = '批注未能保存。'
      return false
    }
    if (cellNoteSession.value !== session || session.studio !== props.studio) return false
    if (!keepOpen || !change) { closeCellNote(id, true); return true }
    const next = noteTarget(target.row, target.col)
    if (target.unitId !== next.unitId || target.sheetId !== next.sheetId || target.expectedUserId !== next.expectedUserId) {
      closeCellNote(id); return false
    }
    const renewed = readCellNoteSession(next, id)
    if (!renewed?.note || renewed.key !== session.key || renewed.note.text !== change.text
      || (change.anchor && renewed.note.anchor?.join() !== change.anchor.join())
      || renewed.note.visible !== (change.visible ?? session.note?.visible ?? false) || !selectedNoteAccess(session.key)?.editable) {
      closeCellNote(id); return false
    }
    cellNoteError.value = ''
    cellNoteSession.value = renewed
    return true
  } catch (error) {
    if (cellNoteSession.value === session) cellNoteError.value = error instanceof Error ? error.message : '批注未能保存。'
    return false
  } finally {
    publishingCellNote = undefined
    if (cellNoteSession.value === session && !cellNoteCurrent(target)) closeCellNote(id)
  }
}
watch(() => {
  const session = cellNoteSession.value
  if (!session) return
  return [session, editingKey.value, editComposing.value, session.studio?.isDisposed,
    !session.studio?.isDisposed && session.studio?.getWorkbookModel(session.target.unitId) && session.studio.getWorkbookRevision(session.target.unitId),
    selectedKey.value, JSON.stringify(selectedRanges.value)] as const
}, (state, previous) => {
  if (!state || state[0] === publishingCellNote) return
  const session = state[0]
  if (!cellNoteCurrent(session.target) || (previous?.[0] === session && (state[5] !== previous[5] || state[6] !== previous[6]))) closeCellNote(session.id)
}, { flush: 'sync' })
function applyCellThread(change: SheetCellThreadChange, id?: number): void {
  const session = cellThreadSession.value
  if (!session || session.id !== id || publishingCellThread) return
  if (!cellThreadCurrent(session, true)) { closeCellThread(id); return }
  const { studio: api, target } = session, selection = inputNavigationState(), navigation = api?.workbenchNavigationGeneration
  const sameLocation = () => cellThreadSession.value === session && api === props.studio && !api?.isDisposed
    && workbenchActive.value && userId.value === target.expectedUserId && (!api || api.currentUserId === target.expectedUserId)
    && navigation === api?.workbenchNavigationGeneration && selection === inputNavigationState()
  const current = () => sameLocation() && cellThreadCurrent(session, true)
  const rejected = () => {
    if (current()) cellThreadError.value = '评论未能保存，请重试。'
    else closeCellThread(id)
  }
  publishingCellThread = session
  try {
    if (api && session.book) {
      const outcome = executeSheetCellThreadEdit(api, target, session.thread, change, current)
      if (outcome === 'rejected') { rejected(); return }
      if (outcome !== 'saved' || !sameLocation()) { closeCellThread(id); return }
      const result = api.getWorkbookModel(target.unitId), committed = noteTarget(target.row, target.col)
      const published = () => sameLocation() && cellNoteCurrent(committed) && api.getWorkbookModel(target.unitId) === result
      if (!result || !published()) { closeCellThread(id); return }
      applyExternalWorkbook(readStudioWorkbookView(result, api))
      commitHistory({ prepared: true, syncSelection: false, current: published })
      if (!published()) { closeCellThread(id); return }
    } else {
      const candidate = applyExcelWorkbookView(createBlankWorkbook(), workbook.value, officeRegion.value)
      const sheet = candidate.sheets.find(item => item.id === target.sheetId)
      if (!sheet || !applySheetCellThreadChange(candidate, target.sheetId, target.row, target.col, userId.value, change)
        || !current()) { rejected(); return }
      const generation = standaloneInputGeneration
      applyCommandWorkbook({ ...workbook.value, sheets: workbook.value.sheets.map(item => item.id === target.sheetId
        ? { ...item, cellThreads: sheet.cellThreads, rowCount: sheet.rowCount ?? item.rowCount, columnCount: sheet.columnCount ?? item.columnCount } : item) })
      const view = workbook.value
      commitHistory({ prepared: true, syncSelection: false, current: () => sameLocation() && workbook.value === view })
      if (!sameLocation() || workbook.value !== view || standaloneInputGeneration !== generation + 2) { closeCellThread(id); return }
    }
    if (change.kind === 'remove' && change.messageId === session.thread?.root.id) { closeCellThread(id); return }
    const renewed = readCellThreadSession(noteTarget(target.row, target.col))
    if (!renewed?.thread || !sameLocation() || renewed.key !== session.key
      || (session.thread && renewed.thread.root.id !== session.thread.root.id)) { closeCellThread(id); return }
    const fromPanel = panelThreadSession.value === session
    cellThreadEpoch = renewed.id
    cellThreadError.value = ''
    cellThreadSession.value = renewed
    if (fromPanel && threadPanelOpen.value && cellThreadSession.value === renewed) panelThreadSession.value = renewed
  } catch (error) {
    if (current()) cellThreadError.value = error instanceof Error ? error.message : '评论未能保存。'
    else closeCellThread(id)
  } finally {
    publishingCellThread = undefined
    if (cellThreadSession.value === session && !current()) closeCellThread(id)
  }
}
watch(() => [props.studio, workbook.value.id, workbenchActive.value] as const, ([api, id, active], _, cleanup) => {
  if (api && !api.isDisposed && id && active) {
    const closeNote = bindSheetCellNoteEditor(api, id, openCellNoteTarget), closeThread = bindSheetCellThreadEditor(api, id, openCellThreadTarget, toggleThreadPanel)
    cleanup(() => { closeNote(); closeThread() })
  }
}, { immediate: true })
watch(() => [props.studio, workbook.value, activeSheetId.value, workbenchActive.value, userId.value, contextReadOnly.value, sparklineSourceEpoch.value], () => {
  const session = cellNoteSession.value
  if (session && (session.studio !== props.studio || userId.value !== session.target.expectedUserId
    || activeSheetId.value !== session.target.sheetId || !workbenchActive.value
    || (session !== publishingCellNote && (!cellNoteCurrent(session.target) || !selectedNoteAccess(session.key)?.open)))) closeCellNote(session.id)
  const thread = cellThreadSession.value
  if (thread && (thread.studio !== props.studio || userId.value !== thread.target.expectedUserId
    || activeSheetId.value !== thread.target.sheetId || !workbenchActive.value
    || (thread !== publishingCellThread && !cellThreadCurrent(thread)))) closeCellThread(thread.id)
}, { flush: 'sync' })
async function executeRibbon(commandId: string, params?: unknown) {
  if (isSheetPivotTableUiCommand(commandId)) {
    try { return await pivotTableUi.execute(params, commandId) }
    catch (reason) { emit('notify', { type: 'error', message: reason instanceof Error ? reason.message : '透视表侧栏未能打开。' }); return false }
  }
  if (isSheetPivotChartUiCommand(commandId)) {
    try { return await pivotChartUi.execute(commandId, params) }
    catch (reason) { emit('notify', { type: 'error', message: reason instanceof Error ? reason.message : '透视图操作未能完成。' }); return false }
  }
  if (commandId === OFFICE_HISTORY_COMMANDS.sheets) {
    const state = persistentHistoryState.value, studio = props.studio
    if (state.disabled || !studio || !state.unitId || params !== undefined && (!params || typeof params !== 'object'
      || !('unitId' in params) || params.unitId !== state.unitId)) return false
    try { return FOffice.newAPI(studio).getWorkbook(state.unitId)?.openHistory() ?? false }
    catch (error) { emit('notify', { type: 'error', message: error instanceof Error ? error.message : '无法打开编辑历史。' }); return false }
  }
  if (commandId === SHEET_CELL_NOTE_COMMANDS.open || commandId === SHEET_CELL_THREAD_COMMANDS.open) { showCellComment(commandId, params); return }
  if (commandId === SHEET_CELL_NOTE_COMMANDS.remove || commandId === SHEET_CELL_NOTE_COMMANDS.toggleVisibility) return applyContextCellNote(commandId, params)
  if (commandId === SHEET_CELL_THREAD_COMMANDS.togglePanel) {
    const api = props.studio, unitId = workbook.value.id
    if (!canOpenThreadPanel.value) return
    if (api && unitId) api.executeCommandSync(commandId, { unitId })
    else toggleThreadPanel()
    return
  }
  if (commandId === SHEET_CELL_THREAD_COMMANDS.add) {
    if (cellThreadAccess.value?.editable) showCellComment(SHEET_CELL_THREAD_COMMANDS.add)
    return
  }
  const extensions = menuExtensions.value
  if (commandId === INVOKE_WORKBENCH_MENU && extensions) { await extensions.execute(params).catch(error => extensions.reportError(error)); return }
  if (commandId === freehandCommands.mode) {
    const tool = freehandToolFromInput(params)
    if (tool) setFreehandTool(tool)
    return
  }
  if (commandId === freehandCommands.style) {
    const style = freehandStyleFromInput(params, freehandStyles.value)
    if (style && freehandEditable.value) freehandStyles.value = { ...freehandStyles.value, [style.tool]: style }
    return
  }
  if (commandId === 'sheet.command.update-chart') {
    const target = chartSheetTypeTarget.value, studio = props.studio
    if (!studio || !target || target.disabled || !params || typeof params !== 'object'
      || !('unitId' in params) || params.unitId !== target.unitId || !('chartId' in params) || params.chartId !== target.chartId
      || !('expectedRevision' in params) || params.expectedRevision !== target.revision || !('patch' in params)) return
    try {
      const accepted = await studio.executeCommand(commandId, params)
      if (!accepted) throw new Error('图表类型未能提交。')
    } catch (error) { emit('notify', { type: 'error', message: error instanceof Error ? error.message : '更改图表类型失败。' }) }
    return
  }
  if ((Object.values(SHEET_SHAPE_COMMANDS) as readonly string[]).includes(commandId)) {
    if (shapeUiOpen.value) return
    if (commandId === SHEET_SHAPE_COMMANDS.changeType && params && typeof params === 'object' && 'create' in params) {
      const create = params.create
      if (create && typeof create === 'object' && 'catalogId' in create && typeof create.catalogId === 'string') { const entry = sheetShapeCatalogEntry(create.catalogId); if (entry) shapeUi.run(commandId, { shapeType: entry.preset }); return }
    }
    shapeUi.run(commandId, params); return
  }
  if (SHEET_PRINT_COMMAND_IDS.includes(commandId)) { await printUi.run(commandId, params); return }
  if (printPending.value) return
  if (commandId === NATIVE_EDITABLE_RANGE_COMMANDS.open) {
    if (canOpenNativeEditableRanges.value && finishEdit()) nativeEditableDialog.value = { mode: 'manage' }
    return
  }
  if (commandId === WORKBOOK_WINDOW_COMMANDS.open) {
    if (activeSheet.value && workbenchActive.value && !editComposing.value && finishEdit()) workbookWindowsOpen.value = true
    return
  }
  if (commandId === WORKBOOK_REVISION_COMMANDS.open) {
    if (!workbenchActive.value || editComposing.value || !finishEdit()) return
    const studio = props.studio, unitId = workbook.value.id
    if (studio && unitId) {
      try { studio.executeCommandSync(commandId, { unitId }) }
      catch (error) { emit('notify', { type: 'error', message: error instanceof Error ? error.message : '无法打开工作簿修订。' }) }
    }
    else workbookReviewOpen.value = hasWorkbookReview(workbook.value)
    return
  }
  if (commandId === 'sheet.operation.open-native-protection' || commandId === 'sheet.operation.open-native-workbook-protection') {
    if (canOpenNativeProtection.value && finishEdit()) {
      nativeProtectionScope.value = commandId === 'sheet.operation.open-native-workbook-protection' ? 'workbook' : 'sheet'
      nativeProtectionOpen.value = true
    }
    return
  }
  if (commandId === OPEN_SHEET_SOLVER_OPERATION) { solverUi.open(); return }
  if (solverUi.request.value) return
  if (commandId === OPEN_SHEET_GOAL_SEEK_OPERATION) { goalSeekUi.open(); return }
  if (goalSeekUi.request.value) return
  if (commandId === SHEET_TEXT_IMPORT_COMMANDS.open) { textImportUi.open(); return }
  if (commandId === OPEN_SHEET_LEGACY_QUERY_OPERATION) { legacyQueryUi.open(); return }
  if (commandId === WORKBOOK_EXTERNAL_LINK_COMMANDS.open) {
    const studio = props.studio, unitId = workbook.value.id
    if (studio && unitId && studio.getWorkbookModel(unitId)) studio.executeCommandSync(commandId, { unitId })
    else externalLinksUi.show()
    return
  }
  if (commandId === SHEET_XML_IMPORT_COMMANDS.open) { xmlImportUi.open(); return }
  if (xmlImportUi.request.value) return
  if (textImportUi.request.value) return
  if (commandId === OPEN_SHEET_REMOVE_DUPLICATES_OPERATION) { removeDuplicatesUi.open(); return }
  if (removeDuplicatesUi.request.value) return
  if (commandId === OPEN_SHEET_TEXT_TO_COLUMNS_OPERATION) { textToColumnsUi.open(); return }
  if (textToColumnsUi.request.value) return
  if ((watermarkUi.pending.value || printPending.value || shapeUiOpen.value) && commandId !== SHEET_INSTANCE_WATERMARK_COMMANDS.reset) return
  if (commandId === SHEET_CALCULATION_OPTIONS_OPERATION) { calculationOptions.executeOpen(); return }
  if (commandId === SHEET_MORE_FUNCTIONS_OPERATION) {
    if (!canUseFunctionCatalog.value) return false
    const studio = props.studio, unitId = workbook.value.id
    if (!studio || !unitId) return openFunctionCatalog()
    try {
      return studio.executeCommandSync(SHEET_MORE_FUNCTIONS_OPERATION, { unitId, sheetId: activeSheetId.value,
        expectedRevision: studio.getWorkbookRevision(unitId), expectedHistoryGeneration: studio.editor.history.captureSavepoint(unitId).generation,
        expectedUserId: studio.currentUserId })
    } catch (reason) {
      emit('notify', { type: 'error', message: reason instanceof Error ? reason.message : '无法打开函数目录。' })
      return false
    }
  }
  const crosshairOperation = (Object.values(SHEET_CROSSHAIR_OPERATIONS) as readonly string[]).includes(commandId)
  const zoomOperation = ['sheet.operation.zoom-in', 'sheet.operation.zoom-out', 'sheet.operation.reset-zoom', 'sheet.operation.set-zoom', SHEET_ZOOM_COMMANDS.fromToolbar].includes(commandId)
  if (zoomOperation && editingKey.value) { if (editSession.value) restoreCellInputFocus(editSession.value); return }
  if (commandId === SHEET_PERMISSION_OPEN_PANEL) return dispatchPermissionPanel(params)
  const newRangeProtectionRequested = commandId === 'sheet.operation.open-range-protection'
    && typeof params === 'object' && params !== null && 'mode' in params && params.mode === 'add'
  if (newRangeProtectionRequested && !canCreateRangeProtection.value) return
  if (commandId === OPEN_SHEET_TABLE_SETTINGS_OPERATION) { spreadsheetCanvas.value?.openTableSettings(params); return }
  if (commandId === SHEET_TABLE_COMMANDS.openSelector && !canCreateTable.value) return
  if ((commandId === OPEN_SHEET_RANGE_THEME_OPERATION || commandId === SHEET_RANGE_THEME_COMMANDS.set
    || commandId === SHEET_RANGE_THEME_COMMANDS.remove) && !canStartRangeTheme.value) return
  if (['sheet.operation.open-function', 'sheet.operation.insert-function', SHEET_INSERT_FUNCTION_OPERATION, 'sheet.operation.start-formula'].includes(commandId)
    && !canInsertFormula.value) return
  if (SHEET_IMAGE_COMMAND_IDS.includes(commandId)) { await runImageCommand(commandId, params); return }
  if (SHEET_WATERMARK_COMMAND_IDS.includes(commandId) || commandId === SHEET_INSTANCE_WATERMARK_COMMANDS.reset) { await watermarkUi.run(commandId, params); return }
  const clipboardAction = resolveSheetClipboardCommand(commandId)
  if (clipboardAction) {
    if (activeSheet.value?.chartSheet && !selectedImageIds.value.length && !clipboardAction.formulaOnly
      && (clipboardAction.action === 'copy' || clipboardAction.action === 'cut')
      && chartOverlay.value?.routeClipboardCommand(clipboardAction.action)) return
    await runClipboardCommand(commandId, params); return
  }
  if (SHEET_FILL_COMMAND_IDS.some(id => id === commandId)) { await runFillCommand(commandId, params); return }
  if (!canStyleSelection.value && (SHEET_FONT_FORMAT_COMMAND_IDS.includes(commandId)
    || SHEET_BORDER_FORMAT_COMMAND_IDS.includes(commandId) || SHEET_LAYOUT_FORMAT_COMMAND_IDS.includes(commandId)
    || [...Object.values(SHEET_NUMBER_FORMAT_COMMANDS), 'sheet.operation.open-custom-number-format', 'sheet.operation.open.numfmt.panel'].includes(commandId))) return
  if (SHEET_FONT_FORMAT_COMMAND_IDS.includes(commandId) && runInlineFontFormatCommand(commandId, params)) return
  if (commandId === 'sheet.command.set-range-subscript' || commandId === 'sheet.command.set-range-superscript') return
  if (commandId === SHEET_HYPERLINK_OPERATIONS.insert || commandId === SHEET_HYPERLINK_OPERATIONS.open || commandId === SHEET_HYPERLINK_OPERATIONS.copy) {
    if (params === undefined) return dispatchHyperlinkUi(commandId, hyperlinkRequest(hyperlinkSelectionKey()))
    if (!params || typeof params !== 'object' || !('key' in params) || typeof params.key !== 'string') return false
    const request = Object.keys(params).length === 1 ? hyperlinkRequest(params.key) : params as SheetHyperlinkRequest
    if (commandId === SHEET_HYPERLINK_OPERATIONS.insert && editingKey.value) return false
    return dispatchHyperlinkUi(commandId, request)
  }
  if (SHEET_CLEAR_COMMAND_IDS.includes(commandId) && !canQuickFormatSelection.value) return
  if (SHEET_MERGE_COMMAND_IDS.includes(commandId) && !canQuickFormatSelection.value) return
  if ([...Object.values(SHEET_NUMBER_FORMAT_COMMANDS), 'sheet.operation.open-custom-number-format', 'sheet.operation.open.numfmt.panel'].includes(commandId)
    && !canQuickFormatSelection.value) return
  if (SHEET_BORDER_FORMAT_COMMAND_IDS.includes(commandId) && !canQuickFormatSelection.value) return
  if (SHEET_LAYOUT_FORMAT_COMMAND_IDS.includes(commandId) && !canQuickFormatSelection.value) return
  if (['sheet.command.sort-ascending', 'sheet.command.sort-descending', 'sheet.command.toggle-auto-filter',
    'sheet.command.clear-filter', 'sheet.command.reapply-filter', 'sheet.operation.open-data-panel'].includes(commandId)) {
    if (props.studio?.getCommandDisabledReasons(commandId, workbook.value.id).length) return
    const filter = filterToolbar.value
    let allowed = canUseDataRange.value
    if (commandId === 'sheet.command.toggle-auto-filter') allowed = filter.canToggle
    else if (commandId === 'sheet.command.clear-filter' || commandId === 'sheet.command.reapply-filter') allowed = filter.canEditCriteria
    else if (commandId === 'sheet.operation.open-data-panel' && params !== 'sort' && filter.range) allowed = filter.rangeEditable
    if (!allowed) return
  }
  if (commandId !== 'sheet.command.undo' && commandId !== 'sheet.command.redo'
    && !SHEET_FORMAT_PAINTER_COMMAND_IDS.includes(commandId) && !crosshairOperation && !finishEdit()) return
  if ((SHEET_OUTLINE_COMMAND_IDS as readonly string[]).includes(commandId)) {
    try { runOutlineAlias(commandId, params) } catch (error) { emit('notify', { type: 'warning', message: error instanceof Error ? error.message : '大纲操作失败。' }) }
    return
  }
  const commands: Record<string, () => unknown> = {
    'sheet.command.undo': () => requestSheetHistory('undo'), 'sheet.command.redo': () => requestSheetHistory('redo'),
    'sheet.command.set-calculation-mode': () => {
      if ((params !== 'automatic' && params !== 'manual') || !props.studio || !workbook.value.id) return
      const book = FOffice.newAPI(props.studio).getWorkbook(workbook.value.id)
      if (!book) return
      book.setCalculationMode(params)
      const model = props.studio.getWorkbookModel(workbook.value.id)
      if (model) workbook.value = readStudioWorkbookView(model)
      commitHistory()
    },
    'sheet.command.set-number-format': () => {
      const ranges = selectedModelRanges()
      return runNumberFormatCommand(SHEET_NUMBER_FORMAT_COMMANDS.set, params, [ranges[activeSelectionIndex.value] ?? ranges.at(-1)!])
    },
    'sheet.command.set-currency-format': () => runNumberFormatCommand(SHEET_NUMBER_FORMAT_COMMANDS.currency),
    'sheet.command.set-percent-format': () => runNumberFormatCommand(SHEET_NUMBER_FORMAT_COMMANDS.percent),
    'sheet.command.increase-decimals': () => runNumberFormatCommand(SHEET_NUMBER_FORMAT_COMMANDS.increase),
    'sheet.command.decrease-decimals': () => runNumberFormatCommand(SHEET_NUMBER_FORMAT_COMMANDS.decrease),
    'sheet.command.text-to-number': convertSelectedTextCells,
    'sheet.command.toggle-auto-filter': () => runAutoFilterCommand('sheet.command.toggle-auto-filter'),
    'sheet.command.clear-filter': () => runAutoFilterCommand('sheet.command.clear-filter'),
    'sheet.command.reapply-filter': () => runAutoFilterCommand('sheet.command.reapply-filter'),
    'sheet.operation.insert-chart': () => openChartDialog(params),
    'sheet.operation.open-pivot': openPivotPanel,
    'sheet.operation.open-pivot-chart': () => openPivotChartPanel(params as Record<string, unknown> | undefined),
    [SHEET_SLICER_INSERT_DIALOG]: () => dispatchSlicerDialog(params),
    'sheet.operation.open-slicer': () => dispatchSlicerDialog({ control: 'slicer' }),
    'sheet.operation.open-timeline': () => dispatchSlicerDialog({ control: 'timeline' }),
    'sheet.operation.open-slicer-settings-dialog': () => { const id = slicerRibbonIntentId(params); if (id) openSlicerSettings(id) },
    'sheet.operation.open-slicer-connections-dialog': () => { const id = slicerRibbonIntentId(params); if (id) openSlicerConnections(id) },
    'sheet.command.update-slicer-presentation': async () => {
      const id = slicerRibbonIntentId(params)
      if (!id || typeof params !== 'object' || !params || !('patch' in params) || !('expectedRevision' in params)) return
      const patch = params.patch, revision = params.expectedRevision
      if (typeof patch !== 'object' || !patch || Object.keys(patch).some(key => key !== 'style') || !('style' in patch)
        || patch.style !== undefined && typeof patch.style !== 'string' || typeof revision !== 'number' || !Number.isSafeInteger(revision) || revision < 0) return
      await updateSlicerPresentation(id, { style: patch.style }, revision)
    },
    'sheet.operation.open-data-panel': () => { dataPanelColumn.value = undefined; return openDataPanel(params === 'sort' ? 'sort' : 'filter') },
    [SHEET_TABLE_COMMANDS.openSelector]: () => { openTableSelector() },
    'sheet.operation.open-data-validation': () => {
      if (canEditValidationSelection.value && !quickDataValidationBusy.value) openDataValidationPanel()
    },
    'sheet.operation.add-data-validation': () => applyQuickDataValidation('add-default'),
    'sheet.operation.quick-data-validation': () => applyQuickDataValidation(params),
    'sheet.operation.open-conditional-formatting': () => openConditionalFormattingPanel(params === 'create' ? 'create' : CONDITIONAL_FORMAT_EDITOR_TYPES.find(type => type === params)),
    [QUICK_CONDITIONAL_FORMAT_COMMANDS.dataBar]: () => runQuickConditionalFormatting(QUICK_CONDITIONAL_FORMAT_COMMANDS.dataBar, params),
    [QUICK_CONDITIONAL_FORMAT_COMMANDS.iconSet]: () => runQuickConditionalFormatting(QUICK_CONDITIONAL_FORMAT_COMMANDS.iconSet, params),
    [QUICK_CONDITIONAL_FORMAT_COMMANDS.clear]: () => runQuickConditionalFormatting(QUICK_CONDITIONAL_FORMAT_COMMANDS.clear, params),
    [QUICK_CONDITIONAL_FORMAT_COMMANDS.clearWorksheet]: () => runQuickConditionalFormatting(QUICK_CONDITIONAL_FORMAT_COMMANDS.clearWorksheet, params),
    'sheet.operation.open-sparkline': () => openSparklinePanel(params),
    [SHEET_SPARKLINE_OPEN_SELECTOR]: () => dispatchSparklineUi(SHEET_SPARKLINE_OPEN_SELECTOR, params),
    [SHEET_SPARKLINE_OPEN_PANEL]: () => dispatchSparklineUi(SHEET_SPARKLINE_OPEN_PANEL, params),
    [SPARKLINE_PUBLIC_COMMANDS.remove]: () => removeContextSparklines(params),
    [OPEN_SHEET_OUTLINE_SETTINGS_OPERATION]: () => { openOutlineSettings() },
    'sheet.operation.open-custom-number-format': openNumberFormatPanel,
    [OPEN_SHEET_RANGE_THEME_OPERATION]: () => openRangeThemeDialog(params),
    'sheet.operation.open.numfmt.panel': openNumberFormatPanel,
    'sheet.operation.close.numfmt.panel': closeNumberFormatPanel,
    'sheet.operation.open-range-protection': () => {
      if (props.studio && (params == null || typeof params === 'object' && !('sheetId' in params) && !('range' in params))) {
        return dispatchPermissionPanel({ showDetail: newRangeProtectionRequested })
      }
      if (typeof params === 'object' && params !== null && 'sheetId' in params && typeof params.sheetId === 'string') {
        const sheet = workbook.value.sheets.find(candidate => candidate.id === params.sheetId)
        if (sheet) {
          if (!activateSheet(sheet.id) || activeSheetId.value !== sheet.id) return
          protectionPanelRanges.value = 'range' in params && typeof params.range === 'string'
            ? parseProtectionRanges(params.range, sheet.name) : selectedModelRanges()
          protectionPanelRange.value = protectionPanelRanges.value.map(formatProtectionRange).join(', ')
          protectionStartNew.value = newRangeProtectionRequested
          protectionPanelOpen.value = true
        }
        return
      }
      protectionPanelRanges.value = selectedModelRanges()
      if (!protectionPanelRanges.value.length) return
      protectionPanelRange.value = protectionPanelRanges.value.map(formatProtectionRange).join(', ')
      protectionStartNew.value = newRangeProtectionRequested
      protectionPanelOpen.value = true
    },
    'sheet.operation.outline-group-rows': () => changeOutline('row', 'group'),
    'sheet.operation.outline-toggle-rows': () => changeOutline('row', 'toggle'),
    'sheet.operation.outline-remove-rows': () => changeOutline('row', 'remove'),
    'sheet.operation.outline-group-columns': () => changeOutline('column', 'group'),
    'sheet.operation.outline-toggle-columns': () => changeOutline('column', 'toggle'),
    'sheet.operation.outline-remove-columns': () => changeOutline('column', 'remove'),
    'sheet.operation.outline-collapse-rows': () => changeOutline('row', 'collapse'),
    'sheet.operation.outline-expand-rows': () => changeOutline('row', 'expand'),
    'sheet.operation.outline-collapse-columns': () => changeOutline('column', 'collapse'),
    'sheet.operation.outline-expand-columns': () => changeOutline('column', 'expand'),
    'sheet.operation.outline-summary-position': () => {
      if (typeof params !== 'object' || params === null || !('axis' in params) || !('atStart' in params)) return
      const value = params as { axis?: unknown; atStart?: unknown }
      if (isSheetAxis(value.axis) && typeof value.atStart === 'boolean') runOutlineCommand({ kind: 'summary-position', axis: value.axis, atStart: value.atStart }, sheetOutlineCommandInput(params))
    },
    'sheet.operation.outline-toggle-group': () => {
      if (typeof params !== 'object' || params === null || !('axis' in params) || !('groupId' in params)) return
      const value = params as { axis?: unknown; groupId?: unknown }
      if (isSheetAxis(value.axis) && typeof value.groupId === 'string') runOutlineCommand({ kind: 'toggle-group', axis: value.axis, groupId: value.groupId }, sheetOutlineCommandInput(params))
    },
    'sheet.operation.outline-set-level': () => {
      if (typeof params !== 'object' || params === null || !('axis' in params) || !('level' in params)) return
      const value = params as { axis?: unknown; level?: unknown }
      if (isSheetAxis(value.axis) && typeof value.level === 'number' && Number.isSafeInteger(value.level)) runOutlineCommand({ kind: 'set-level', axis: value.axis, level: value.level }, sheetOutlineCommandInput(params))
    },
    'sheet.operation.open-function': () => openFunctionPanel(typeof params === 'string' ? params : undefined),
    'sheet.operation.insert-function': () => {
      if (typeof params !== 'string') return
      const entry = SHEET_FUNCTION_CATALOG.find(entry => entry.name === params)
      if (!entry) return
      runInsertedFunction(entry.name)
    },
    [SHEET_INSERT_FUNCTION_OPERATION]: () => {
      if (!params || typeof params !== 'object' || !('value' in params) || typeof params.value !== 'string') return
      runInsertedFunction(params.value)
    },
    'sheet.command.sort-ascending': () => sortSelection(true, typeof params === 'object' && params !== null && 'extendSelection' in params ? params.extendSelection === true : undefined),
    'sheet.command.sort-descending': () => sortSelection(false, typeof params === 'object' && params !== null && 'extendSelection' in params ? params.extendSelection === true : undefined),
    'sheet.command.recalculate': recalculateWorkbook,
    'sheet.operation.start-formula': () => { beginEdit(selectedKey.value, activeCell.value.formula ?? '=', 'formula') },
    'sheet.command.toggle-gridlines': () => {
      const sheet = activeSheet.value
      if (!sheet || !canEditWorksheetProtection(sheet, userId.value)) return
      if (props.studio) props.studio.executeCommandSync('sheet.command.toggle-gridlines', { unitId: workbook.value.id, subUnitId: sheet.id })
      else { sheet.showGridlines = sheet.showGridlines === false; commitHistory() }
    },
    [SET_SHEET_FREEZE_COMMAND]: () => setFrozenFromCommand(params),
    'sheet.command.freeze-selection': () => freeze('selection', params),
    'sheet.command.set-row-frozen': () => freeze('row', params), 'sheet.command.set-col-frozen': () => freeze('column', params),
    'sheet.command.freeze-first-row': () => freeze('first-row'), 'sheet.command.freeze-first-column': () => freeze('first-column'),
    'sheet.command.unfreeze': () => freeze('cancel'),
    [SHEET_CROSSHAIR_OPERATIONS.toggle]: () => runCrosshairOperation(SHEET_CROSSHAIR_OPERATIONS.toggle),
    [SHEET_CROSSHAIR_OPERATIONS.enable]: () => runCrosshairOperation(SHEET_CROSSHAIR_OPERATIONS.enable),
    [SHEET_CROSSHAIR_OPERATIONS.disable]: () => runCrosshairOperation(SHEET_CROSSHAIR_OPERATIONS.disable),
    [SHEET_CROSSHAIR_OPERATIONS.setColor]: () => runCrosshairOperation(SHEET_CROSSHAIR_OPERATIONS.setColor, typeof params === 'string' ? { value: params } : params),
    'sheet.operation.zoom-in': () => setActiveSheetZoom(zoom.value + 10),
    'sheet.operation.zoom-out': () => setActiveSheetZoom(zoom.value - 10),
    'sheet.operation.reset-zoom': () => setActiveSheetZoom(100),
    'sheet.operation.set-zoom': () => typeof params === 'number' && setActiveSheetZoom(params),
    [SHEET_ZOOM_COMMANDS.fromToolbar]: () => params && typeof params === 'object' && 'value' in params
      && typeof params.value === 'number' && setActiveSheetZoom(params.value, true),
    'sheet.operation.toggle-fullscreen': toggleFullscreen,
    'sheet.operation.find': () => openSearch(),
    'sheet.operation.find-replace': () => openSearch(true),
    'sheet.operation.find-next': findNext,
    'sheet.operation.find-previous': findPrevious,
    'sheet.operation.find-all': browseFindResults,
    'sheet.operation.find-cancel': () => { cancelReplacement(); cancelFind() },
    'sheet.operation.replace': () => applyFindReplace(false),
    'sheet.operation.replace-all': () => applyFindReplace(true),
  }
  const command = SHEET_AXIS_DIMENSION_COMMAND_IDS.some(id => id === commandId) ? () => {
    const action = sheetAxisDimensionActionForCommand(commandId), input = sheetAxisDimensionCommandInput(params)
    if (action?.kind === 'set' && input.value === undefined) openAxisSizeDialog(action.axis, input)
    else return runAxisDimensionCommand(commandId, input)
  } : (SHEET_AXIS_STRUCTURE_COMMAND_IDS as readonly string[]).includes(commandId) ? () => runAxisStructureCommand(commandId, params)
    : SHEET_CELL_SHIFT_COMMAND_IDS.includes(commandId) ? () => runCellShiftCommand(commandId, params)
    : commandId === SHEET_RANGE_THEME_COMMANDS.set || commandId === SHEET_RANGE_THEME_COMMANDS.remove ? () => runRangeThemeCommand(commandId, params)
    : (SHEET_AXIS_VISIBILITY_COMMAND_IDS as readonly string[]).includes(commandId) ? () => runAxisVisibilityCommand(commandId, params)
    : SHEET_FONT_FORMAT_COMMAND_IDS.includes(commandId) ? () => runFontFormatCommand(commandId, params)
    : SHEET_LAYOUT_FORMAT_COMMAND_IDS.includes(commandId) ? () => runLayoutFormatCommand(commandId, params)
      : SHEET_BORDER_FORMAT_COMMAND_IDS.includes(commandId) ? () => runBorderFormatCommand(commandId, params)
        : SHEET_CLEAR_COMMAND_IDS.includes(commandId) ? async () => {
          if (await runClear(commandId, params) && ['all', 'format'].includes(clearModeForCommand(commandId) ?? '')
            && !(props.studio && workbook.value.id)) clearPainterSession()
        } : SHEET_MERGE_COMMAND_IDS.includes(commandId) ? () => runMerge(commandId, params)
          : SHEET_FORMAT_PAINTER_COMMAND_IDS.includes(commandId) ? () => runFormatPainterCommand(commandId, params) : commands[commandId]
  if (!command) return
  try { await command() } catch (error) {
    emit('notify', { type: error instanceof SheetAxisVisibilityError ? 'warning' : 'error', message: error instanceof Error ? error.message : '操作失败' })
    void nextTick(() => { if (workbenchActive.value && !editingKey.value && !mergeRequest.value && !painterRequest.value && !axisSizePending.value && !rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus() })
    return
  }
  if (crosshairOperation && editSession.value) restoreCellInputFocus(editSession.value)
  if ((!commandId.startsWith('sheet.operation.') || commandId.startsWith('sheet.operation.zoom') || commandId === 'sheet.operation.set-zoom' || crosshairOperation
    || SHEET_FORMAT_PAINTER_COMMAND_IDS.includes(commandId)) && !mergeRequest.value && !painterRequest.value && !axisSizePending.value && !rangeThemePending.value && !cellShiftPending.value) {
    void nextTick(() => { if (workbenchActive.value && !editingKey.value && !editComposing.value && !mergeRequest.value && !painterRequest.value
      && !axisSizePending.value && !rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus() })
  }
}

function runCrosshairOperation(id: SheetCrosshairOperation, input?: unknown): boolean {
  if (props.studio && !props.studio.isDisposed) return props.studio.executeCommandSync(id, input)
  const token = input && typeof input === 'object' && 'value' in input ? input.value : undefined
  const current = standaloneCrosshair.value, next = applySheetCrosshairOperation(current, id, token)
  if (current === next) return false
  standaloneCrosshair.value = next
  return true
}

function handlePainterEscape(event: KeyboardEvent): void {
  if (officeEmbedHasInnerBoundary(workbenchRef.value, event.target)) return
  if (event.key !== 'Escape' || event.isComposing || event.keyCode === 229 || editComposing.value || editingKey.value
    || !workbenchActive.value || !painterActive.value || mergeRequest.value || painterRequest.value || axisSizePending.value || rangeThemePending.value || cellShiftPending.value) return
  const target = event.target instanceof HTMLElement ? event.target : null
  const painterButton = target?.closest('[data-ribbon-item="sheet.operation.format-painter"], [data-ribbon-item="sheet.operation.continuous-format-painter"]')
  if (!target || !workbenchRef.value?.contains(target) && !painterButton) return
  event.preventDefault()
  cancelFormatPainter()
  if (!painterActive.value) void nextTick().then(() => nextTick(() => {
    if (workbenchActive.value && !painterRequest.value && !mergeRequest.value && !axisSizePending.value && !rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus()
  }))
}

function onWindowKeydown(event: KeyboardEvent) {
  if (pivotTableInsertOpen.value || event.defaultPrevented || officeEmbedHasInnerBoundary(workbenchRef.value, event.target)
    || event.isComposing || event.keyCode === 229 || editComposing.value || validationPanelComposing.value || externalFormulaDialog.value) return
  const target = event.target instanceof Element ? event.target : document.activeElement
  if (target?.closest('.excel-workbench') !== workbenchRef.value) return
  if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'p' && workbenchActive.value
    && document.activeElement?.closest('.excel-workbench') === workbenchRef.value) {
    event.preventDefault(); if (!printPending.value) void executeRibbon(SHEET_PRINT_COMMANDS.open); return
  }
  if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's') {
    // The application shell owns global shortcuts when it supplies the header.
    if (!props.showHeader) return
    event.preventDefault()
    void saveWorkbook()
  }
  if (canOpenFindPanel.value && (event.ctrlKey || event.metaKey) && !event.altKey && ['f', 'h'].includes(event.key.toLowerCase())
    && document.activeElement?.closest('.excel-workbench') === workbenchRef.value) {
    event.preventDefault()
    void executeRibbon(event.key.toLowerCase() === 'h' ? 'sheet.operation.find-replace' : 'sheet.operation.find')
  }
}

function handleWorkbenchKeydown(event: KeyboardEvent): void {
  if (externalFormulaDialog.value) return
  handleGridKeydown(event)
  // Embedded roots stop bubbling at their host boundary. Their own shortcuts
  // must run before that boundary, and window ignores already handled keys.
  onWindowKeydown(event)
}

watch([workbenchRef, menuExtensions], ([root, registry], _previous, cleanup) => {
  if (!root || !registry) return
  const owner = registry.shortcuts.bind(root, () => workbenchActive.value && !editComposing.value && !validationPanelComposing.value && !externalFormulaDialog.value)
  cleanup(() => owner.dispose())
}, { immediate: true, flush: 'post' })

// Initial standalone input may already carry protection; do not expose a
// default selection or an existing editor that is no longer authorized.
watch([() => activeSheet.value?.nativeProtection, userId], () => {
  const next = restoreNativeSheetViewState(activeSheet.value, { key: selectedKey.value, anchor: selectionAnchor.value,
    ranges: selectedRanges.value, activeRangeIndex: activeSelectionIndex.value, zoom: zoom.value })
  if (JSON.stringify(next.ranges) !== JSON.stringify(selectedRanges.value)) {
    selectedKey.value = next.key; selectedRanges.value = next.ranges; selectionAnchor.value = next.anchor
    activeSelectionIndex.value = next.activeRangeIndex ?? -1
  }
  if (editingKey.value && (!nativeCellAllowed(editingKey.value, 'edit') || !nativeCellAllowed(editingKey.value, 'showFormula'))) cancelEdit()
}, { immediate: true })

watch(selectedKey, () => {
  if (!applyingShortcutSelection) standaloneSelectionTabStart = undefined
  nameError.value = ''
}, { flush: 'sync' })
watch([() => workbook.value.id, activeSheetId, selectedKey], ([unitId, sheetId, key], [previousUnitId, previousSheetId, previousKey]) => {
  // A tab switch restores its own viewport, including a selection outside the visible area.
  if (unitId === previousUnitId && sheetId === previousSheetId && key !== previousKey) scrollToSelected()
}, { flush: 'post' })
watch(selectedRanges, (next, previous) => {
  if (!applyingShortcutSelection && JSON.stringify(next) !== JSON.stringify(previous)) standaloneSelectionTabStart = undefined
  if (!applyingApiSelection && !applyingShortcutSelection) activeSelectionIndex.value = -1
  if (!applyingHeaderSelection) resetHeaderSelection()
}, { flush: 'sync' })
watch([() => props.studio, () => workbook.value.id, activeSheetId, userId, workbenchActive], () => {
  nativeEditableDialog.value = undefined; resumeNativeRangeEdit = undefined
  standaloneNativeEditableRangeSessions.setPrincipal(userId.value)
}, { flush: 'sync' })
watch([() => workbook.value.id, activeSheetId, () => activeSheet.value?.rowCount, () => activeSheet.value?.columnCount], resetHeaderSelection, { flush: 'sync' })
watch([() => workbook.value.id, activeSheetId], () => { cellSelectionBase = undefined }, { flush: 'sync' })
watch(() => workbook.value.id, () => cancelEdit(), { flush: 'sync' })
watch(activeSheetId, id => { if (editingKey.value && !keepFormulaEditOnSheet(id)) cancelEdit() }, { flush: 'sync' })
watch(contextReadOnly, readOnly => { if (readOnly) { cancelEdit(); clearPainterSession(); cancelSort() } }, { flush: 'sync' })
watch([() => workbook.value.id, activeSheetId], () => { validationPanelOpen.value = false })
watch([() => workbook.value.id, activeSheetId], closeNumberFormatPanel, { flush: 'sync' })
watch(numberFormatSelectionKey, () => { numberFormatPreview.value = undefined }, { flush: 'sync' })
watch(editingKey, key => { if (key) closeNumberFormatPanel() }, { flush: 'sync' })
watch(canStyleSelection, editable => { if (!editable) closeNumberFormatPanel() }, { flush: 'sync' })
watch(customNumberFormatOpen, async numberFormatOpen => {
  if (!numberFormatOpen) numberFormatPreview.value = undefined
  if (numberFormatOpen) return
  await nextTick()
  if (workbenchActive.value && !customNumberFormatOpen.value && !validationPanelOpen.value && !editingKey.value && !rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus()
})
watch(hyperlinkDialogOpen, open => {
  if (open) return
  const previous = hyperlinkCell.value, restore = restoreHyperlinkFocus
  hyperlinkSelection.value = undefined
  hyperlinkCell.value = null
  hyperlinkLinks.value = []
  hyperlinkPicture.value = undefined
  hyperlinkSpan.value = undefined
  editingHyperlink.value = undefined
  hyperlinkDisplay.value = hyperlinkTarget.value = hyperlinkTooltip.value = hyperlinkError.value = ''
  void nextTick(() => { if (restore && previous && previous.studio === props.studio && !previous.studio.isDisposed && previous.unitId === workbook.value.id
    && previous.sheetId === activeSheetId.value && previous.expectedUserId === userId.value && !hyperlinkDialogOpen.value
    && !editingKey.value && !editComposing.value && workbenchActive.value && !rangeThemePending.value && !cellShiftPending.value && !imageUiOpen.value && !watermarkUi.pending.value && !printPending.value && !shapeUiOpen.value && !tableSelectorOpen.value && !conditionalFormattingOpen.value && !validationCellOpen.value) spreadsheetCanvas.value?.focus() }) })
watch(() => [props.studio, workbook.value.id, activeSheetId.value, userId.value, workbenchActive.value, contextReadOnly.value, sparklineSourceEpoch.value], () => {
  // A successful edit publishes a revision and closes the form in the same tick.
  // Only invalidate a still-open form, preserving its explicit close focus policy.
  if (!hyperlinkDialogOpen.value) return
  const target = hyperlinkCell.value
  if (linkPicking.value) {
    if (!linkPickerModel()) dismissHyperlinkEditor(false)
    return
  }
  if (target && (!hyperlinkDialogCurrent(target) || !hyperlinkAccess(target.key)?.insert)) dismissHyperlinkEditor(false)
})
defineExpose({ save: saveWorkbook, focus: () => spreadsheetCanvas.value?.focus(), activateSheet })

onMounted(() => {
  document.addEventListener('fullscreenchange', syncFullscreen)
  window.addEventListener('mouseup', stopSelecting)
  window.addEventListener('keydown', handlePainterEscape, true)
  window.addEventListener('keydown', onWindowKeydown)
})

onUnmounted(() => {
  workbenchActive.value = false
  cancelMerge()
  clearPainterSession()
  cancelSort()
  document.removeEventListener('fullscreenchange', syncFullscreen)
  window.removeEventListener('mouseup', stopSelecting)
  window.removeEventListener('keydown', handlePainterEscape, true)
  window.removeEventListener('keydown', onWindowKeydown)
})
onDeactivated(() => {
  workbenchActive.value = false
  cancelMerge()
  clearPainterSession()
  validationPanelOpen.value = false
  closeNumberFormatPanel()
  cancelSort()
  if (document.fullscreenElement === workbenchRef.value) {
    void document.exitFullscreen().catch((error: unknown) => emit('notify', { type: 'error', message: error instanceof Error ? error.message : '无法退出全屏' }))
  }
})
onActivated(() => { workbenchActive.value = true })


const { cancel: uiTableRowsCancel, confirm: uiTableRowsConfirm, pending: uiTableRowsPending } = tableRowActions
const { cancel: uiTableInputCancel, closed: uiTableInputClosed, confirm: uiTableInputConfirm, pending: uiTableInputPending } = tableInputConfirmation
const { afterClose: uiCalculationAfterClose, close: uiCalculationClose, confirm: uiCalculationConfirm, editable: uiCalculationEditable, error: uiCalculationError, settings: uiCalculationSettings } = calculationOptions
const { afterClose: uiWatermarkAfterClose, busy: uiWatermarkBusy, cancel: uiWatermarkCancel, confirm: uiWatermarkConfirm, error: uiWatermarkError, pending: uiWatermarkPending, prepareImage: uiWatermarkPrepareImage, preparedImage: uiWatermarkPreparedImage, request: uiWatermarkRequest, run: uiWatermarkRun } = watermarkUi
const { afterClose: uiShapeAfterClose, busy: uiShapeBusy, closeText: uiShapeCloseText, confirmText: uiShapeConfirmText, convertSmartArt: uiShapeConvertSmartArt, editable: uiShapeEditable, error: uiShapeError, objectListOpen: uiShapeObjectListOpen, objects: uiShapeObjects, openSmartArt: uiShapeOpenSmartArt, openText: uiShapeOpenText, panelOpen: uiShapePanelOpen, patch: uiShapePatch, patchObject: uiShapePatchObject, picture: uiShapePicture, placement: uiShapePlacement, run: uiShapeRun, shape: uiShapeShape, shapes: uiShapeShapes, smartArtCurrent: uiShapeSmartArtCurrent, smartArtOpen: uiShapeSmartArtOpen, smartArtOperation: uiShapeSmartArtOperation, textDraft: uiShapeTextDraft, textOpen: uiShapeTextOpen, toolbarVisible: uiShapeToolbarVisible } = shapeUi
const { afterClose: uiPrintAfterClose, busy: uiPrintBusy, cancel: uiPrintCancel, error: uiPrintError, gridOpen: uiPrintGridOpen, gridVisible: uiPrintGridVisible, open: uiPrintOpen, pageIndex: uiPrintPageIndex, pages: uiPrintPages, prepared: uiPrintPrepared, printing: uiPrintPrinting, progress: uiPrintProgress, refresh: uiPrintRefresh, run: uiPrintRun, saveSettings: uiPrintSaveSettings, settings: uiPrintSettings, update: uiPrintUpdate } = printUi
const { request: legacyQueryRequest, candidates: legacyQueryCandidates, busy: legacyQueryBusy, status: legacyQueryStatus, error: legacyQueryError } = legacyQueryUi
const { open: externalLinksOpen, links: externalLinks, mode: externalLinksMode, busy: externalLinksBusy,
  error: externalLinksError, startup: externalLinksStartup, resolverAvailable: externalLinksResolverAvailable } = externalLinksUi
const { request: xmlImportRequest, preview: xmlImportPreview, busy: xmlImportBusy,
  editable: xmlImportEditable, progress: xmlImportProgress } = xmlImportUi
const { request: textImportRequest, preview: textImportPreview, busy: textImportBusy,
  editable: textImportEditable, progress: textImportProgress } = textImportUi
const { request: textToColumnsRequest, busy: textToColumnsBusy, editable: textToColumnsEditable,
  progress: textToColumnsProgress, overwriteCount: textToColumnsOverwriteCount } = textToColumnsUi
const { request: solverRequest, editable: solverEditable, busy: solverBusy, progress: solverProgress,
  awaitingAcceptance: solverAwaitingAcceptance, picking: solverPicking, picked: solverPicked } = solverUi
const { request: goalSeekRequest, editable: goalSeekEditable, busy: goalSeekBusy, progress: goalSeekProgress,
  awaitingAcceptance: goalSeekAwaitingAcceptance, picking: goalSeekPicking, picked: goalSeekPicked } = goalSeekUi
const { request: removeDuplicatesRequest, editable: removeDuplicatesEditable,
  busy: removeDuplicatesBusy, progress: removeDuplicatesProgress } = removeDuplicatesUi
</script>

<template>
  <ConfigProvider :locale="componentLocale" :direction="officeDirection" :theme="componentTheme" :button="{ autoInsertSpace: false }">
  <section v-show="menuExtensions?.isUIVisible('global') !== false && menuExtensions?.isUIVisible('unit') !== false" v-bind="$attrs" ref="workbenchRef" class="excel-workbench" :dir="officeDirection" @keydown="handleWorkbenchKeydown">
    <WorkbenchUIPart part="global" :unit-id="workbook.id" />
    <WorkbenchUIPart part="unit" :unit-id="workbook.id" />
    <WorkbenchUIPart part="custom-header" :unit-id="workbook.id" />
    <WorkbenchUIPart part="header" :unit-id="workbook.id" />
    <header v-if="showHeader && chrome.header" class="excel-header">
      <div class="document-brand">
        <div class="excel-logo"><FileSpreadsheet :size="18" /></div>
        <div class="document-title-wrap">
          <div class="document-title">{{ workbook.name }}</div>
          <div class="document-status">本地工作簿</div>
        </div>
      </div>
      <div class="header-actions">
        <Upload accept=".xlsx,.xls,.xlsb,.ods,.csv,.tsv,.xml" :show-upload-list="false" :before-upload="importWorkbook"><Tooltip title="打开文件"><Button type="text" size="small" aria-label="打开文件"><FolderOpen :size="16" /></Button></Tooltip></Upload>
        <Tooltip title="保存"><Button type="text" size="small" aria-label="保存工作簿" :loading="workbookSnapshotPending" :disabled="workbookSnapshotPending" @click="saveWorkbook"><Save :size="16" /></Button></Tooltip>
        <Tooltip title="导出"><Button type="text" size="small" aria-label="导出工作簿" :disabled="workbookSnapshotPending" @click="exportWorkbook"><Download :size="16" /></Button></Tooltip>
      </div>
    </header>

    <WorkbenchUIPart part="header-menu" :unit-id="workbook.id" />
    <WorkbenchUIPart part="toolbar" :unit-id="workbook.id" />
    <WorkbenchRibbon v-if="chrome.toolbar && !embeddedTab" v-model="activeTab" :data-ribbon-editor-owner="ribbonEditorOwner" :tabs="ribbonTabs" :variant="props.ribbonVariant"
      :feature-search-scope="workbenchRef" :feature-search-context="() => spreadsheetCanvas?.featureSearchContext() ?? []" :ui-host="workbenchUiHost" :shortcuts="ribbonShortcuts"
      @context-command="(_key, commandId, params) => executeSheetContextCommand(commandId, params)" @shortcut-panel="value => { shortcutPanelOpen = value }" @execute="executeRibbon" />
    <SheetFormulaBar v-if="chrome.header && !embeddedTab && !activeSheet?.chartSheet" ref="formulaInput" :address="selectedAddress" :value="formulaValue"
      :names="nameBoxEntries" :name-owner="nameBoxOwner" @manage-names="requestDefinedNames(true)"
      :editing="Boolean(editingKey)" :edit-session-id="editSession?.sessionId" :input-context="cellInputContext" :keep-edit-focus="keepCellEditFocus" :composing="editComposing" :error="nameError"
      :show-external-reference="Boolean(studio)" :external-reference-available="canPickExternalFormula && formulaReferencePick?.kind === 'cell'"
      @pick-external-reference="openExternalFormulaPicker('cell')"
      @input-event="handleCellNativeInput" @format-command="executeRibbon" @format-keydown="handleInlineFormatHistoryKey" @begin="beginFormulaEdit"
      @confirm="finishFormulaEdit" @blur-commit="finishEdit()" @save="saveWorkbook" @cancel="cancelFormulaEdit" @navigate="navigateToAddress" @focus-grid="nameError = ''; spreadsheetCanvas?.focus()" />
    <SheetExternalFormulaReferencePicker v-if="studio && workbook.id" :open="Boolean(externalFormulaDialog)" :studio="studio" :target-id="workbook.id"
      :owner="externalFormulaDialog?.canvas.owner ?? ''" :sources="externalFormulaSources" :direction="officeDirection"
      @select="acceptExternalFormulaPick" @cancel="closeExternalFormulaPicker" @closed="finishExternalFormulaPicker" />
    <div v-if="sortBusy && !embeddedTab" class="sheet-find-panel" role="status"><span>{{ sortProgress }}</span><Button size="small" aria-label="取消排序" @click="cancelSort">取消</Button></div>
    <div v-if="sheetRangeTaskState" class="sheet-find-panel" role="status" data-testid="sheet-range-task-progress">
      <Spin size="small" /><span>{{ sheetRangeTaskState.label }}<template v-if="sheetRangeTaskState.total !== null"> {{ sheetRangeTaskState.processed }} / {{ sheetRangeTaskState.total }}</template></span>
      <Progress :percent="sheetRangeTaskState.percent" :show-info="false" size="small" style="width: 180px" />
      <Button size="small" aria-label="取消区域操作" @click="cancelSheetRangeTask">取消</Button>
    </div>
    <Form v-if="searchOpen && !embeddedTab" layout="inline" class="sheet-find-panel" role="search" @submit.prevent @keydown.stop="onFindPanelKeydown"
      @compositionstart.capture="findComposing = true" @compositionend.capture="findComposing = false">
      <div class="find-input-row">
        <Search :size="15" />
        <FormItem no-style>
          <Input ref="searchInput" v-model:value="searchText" size="small" :placeholder="t('find.find-placeholder', 'Find')" :aria-label="t('find.find', 'Find')" @press-enter="onFindInputEnter" />
        </FormItem>
        <span class="search-count" role="status">{{ replacePending ? `正在准备替换 · 已检查 ${replaceExamined} 个单元格` : findCount }}</span>
        <Button size="small" :disabled="!searchMatches.length" :title="t('find.previous-match', 'Previous match')" :aria-label="t('find.previous-match', 'Previous match')" @click="executeRibbon('sheet.operation.find-previous')"><ArrowUp :size="14" /></Button>
        <Button size="small" :disabled="!searchMatches.length" :title="t('find.next-match', 'Next match')" :aria-label="t('find.next-match', 'Next match')" @click="executeRibbon('sheet.operation.find-next')"><ArrowDown :size="14" /></Button>
        <Button v-if="searchStatus === 'searching' || replacePending" size="small" @click="executeRibbon('sheet.operation.find-cancel')">{{ t('find.cancel-search', 'Cancel find') }}</Button>
        <Button v-else size="small" :disabled="!searchText" @click="executeRibbon('sheet.operation.find-all')">{{ t('find.all', 'Find All') }}</Button>
        <Button type="text" size="small" :disabled="findComposing" :aria-label="t('find.close', 'Close find and replace')" @click="closeSearch"><X :size="15" /></Button>
      </div>
      <div class="find-options-row">
        <template v-if="findReplaceOpen">
          <FormItem no-style>
            <Input v-model:value="replaceText" size="small" :placeholder="t('find.replace-placeholder', 'Replace with')" :aria-label="t('find.replace', 'Replace')" @press-enter="event => onFindInputEnter(event, true)" />
          </FormItem>
          <Button size="small" :disabled="findComposing || replacePending || !hasReplaceableFindMatch" @click="executeRibbon('sheet.operation.replace')"><Replace :size="14" />{{ t('find.replace', 'Replace') }}</Button>
          <Button size="small" :disabled="findComposing || replacePending || !hasReplaceableFindMatch" @click="executeRibbon('sheet.operation.replace-all')"><ListRestart :size="14" />{{ t('find.replace-all', 'Replace All') }}</Button>
        </template>
        <Button v-else type="link" size="small" :disabled="findComposing" @click="executeRibbon('sheet.operation.find-replace')">{{ t('find.advanced-finding', 'Advanced find') }}</Button>
        <FormItem :label="t('find.scope', 'Find range')" :colon="false" :html-for="ribbonEditorOwner + '-find-scope'">
          <Select :id="ribbonEditorOwner + '-find-scope'" v-model:value="findScope" size="small" :aria-label="t('find.scope', 'Find range')" :options="[{ value: 'sheet', label: t('find.current-sheet', 'Current Sheet') }, { value: 'workbook', label: t('find.workbook', 'Workbook') }]" />
        </FormItem>
        <FormItem :label="t('find.direction', 'Find direction')" :colon="false" :html-for="ribbonEditorOwner + '-find-direction'">
          <Select :id="ribbonEditorOwner + '-find-direction'" v-model:value="findDirection" size="small" :aria-label="t('find.direction', 'Find direction')" :options="[{ value: 'row', label: t('find.by-row', 'By row') }, { value: 'column', label: t('find.by-column', 'By column') }]" />
        </FormItem>
        <FormItem :label="t('find.find-by', 'Find by')" :colon="false" :html-for="ribbonEditorOwner + '-find-by'">
          <Select :id="ribbonEditorOwner + '-find-by'" v-model:value="findBy" size="small" :aria-label="t('find.find-by', 'Find by')" :options="[{ value: 'value', label: t('find.value', 'Value') }, { value: 'formula', label: t('find.formula', 'Formula') }]" />
        </FormItem>
        <FormItem no-style>
          <Checkbox v-model:checked="findCaseSensitive">{{ t('find.case-sensitive', 'Match case') }}</Checkbox>
        </FormItem>
        <FormItem no-style>
          <Checkbox v-model:checked="findWholeCell">{{ t('find.whole-cell', 'Match entire cell') }}</Checkbox>
        </FormItem>
      </div>
      <Alert v-if="searchStatus === 'failed'" show-icon type="warning"
        :description="searchErrorCode === 'COMPUTE_MEMORY_LIMIT' ? t('find.memory-limit', 'The search exceeds the current memory limit') : t('find.failed', 'The search could not finish')" />
      <SheetFindResults v-if="showFindResults && searchStatus === 'ready' && searchMatches.length" ref="findResults"
        :matches="searchMatches" :label="t('find.results', 'Find results')" :active-sheet-id="activeSheetId" :active-key="selectedKey"
        :describe="describeFindMatch" @locate="locateFindResult" />
    </Form>

    <WorkbenchUIPart part="content" :unit-id="workbook.id" />
    <Splitter v-if="!embeddedTab" class="sheet-canvas-layout" :class="{ 'has-sidebar': sheetSidebarOpen }" :styles="sheetSplitterStyles" orientation="horizontal" @resize="resizeSheetSidebar">
      <SplitterPanel class="sheet-canvas-stack" :min="0" :resizable="sheetSidebarOpen" :destroy-on-hidden="false">
        <WorkbenchUIPart part="custom-left" :unit-id="workbook.id" />
        <WorkbenchUIPart part="left-sidebar" :unit-id="workbook.id" />
    <SpreadsheetCanvas v-if="activeRenderSheet" ref="spreadsheetCanvas" :read-only="contextReadOnly || pivotRangePreviewActive || !!sparklineRangeCanvas || conditionalRangePickerActive" :remote-presence="remotePresence" :edit-value="editValue" :edit-session-id="editSession?.sessionId" :arrow-edit-commits="cellEditArrowCommits && !editValue.trimStart().startsWith('=')" :input-context="cellInputContext" :keep-edit-focus="keepCellEditFocus" :prepare-fill="prepareCanvasFillGesture"
      @editor-cursor-change="cellEditArrowCommits = false"
      :freehand-tool="pivotRangePreviewActive || !!sparklineRangeCanvas || conditionalRangePickerActive ? 'select' : freehandTool" :freehand-styles="freehandStyles" @freehand-finish="finishFreehand" @freehand-exit="setFreehandTool('select')"
      :rich-text-editor-cell="richTextEditorCell" :edit-selection="editTextSelection" :filter-header-blocked="pivotRangePreviewActive || sortFilterHostBlocked || dataToolDialogs.blocked()" :filter-tables="workbook.tables?.filter(table => table.sheetId === activeSheetId)" :sort="sheetContextSort" @open-filter-column="openColumnFilter" @open-table-filter-column="openTableColumnFilter"
      :sheet="activeRenderSheet" :primary-chart="activeChartPage" :ole-files="oleFiles" :sparkline-sheets="availableSheets" :sparkline-metadata="workbook.metadata"
      :pivot-tables="workbook.pivotTables" :pivot-unit-id="workbook.id ?? detachedFormulaDocumentId" :pivot-control-can-use="canvasPivotCanUse" :pivot-control-disabled="canvasPivotDisabled"
      :pivot-table-selector-available="studio && workbook.id ? pivotChartUi.canOpenPivotTableSelector.value : undefined"
      :thread-panel-mark="threadMark" :default-note-size="studio?.defaultNoteSize" :cell-note-locks="cellNoteLocks" :cell-note-editor-key="cellNoteSession?.key"
      :open-note-preview="key => showCellComment(SHEET_CELL_NOTE_COMMANDS.open, { key })" picture-hyperlink-commands="edit" :hyperlink-labels="hyperlinkLabels" :hyperlink-access="hyperlinkAccess" :hyperlink-editor="hyperlinkEditor"
      :pivot-controls-blocked="sheetPivotChartUiBlocked() || pivotFilterBusy || pivotCollapseBusy || Boolean(pivotFilterSession) || pivotRangePreviewActive"
      @pivot-command="executeCanvasPivotCommand"
      :sparkline-workbook-context="sparklineSourceHost?.context" :sparkline-samples-service="studio?.sparklineSamplesService"
      :formula-worker-factory="studio ? () => studio!.createAuxiliaryWorker('formulaExpressions', workbook.id) : undefined"
      :compute-client-factory="canvasComputeClientFactory"
      :text-worker-factories="canvasTextWorkerFactories"
      :sparkline-assert-current="sparklineSourceHost?.assertCurrent" :sparkline-can-read-source="sparklineSourceHost?.canReadSource"
      :sparkline-permission-generation="sparklineSourceEpoch" :selected-key="selectedKey" :selected-range="emptyCellSelection" :selected-ranges="selectedRanges" :active-range-index="activeSelectionIndex"
      :editing-key="editSession?.sheetId === activeSheetId ? editingKey : null" :zoom="zoom" :current-user-id="studio?.currentUserId ?? 'local-user'" :workbook-owner="studio" :workbook-id="workbook.id"
      :crosshair-highlight="{ enabled: crosshair.enabled, color: crosshairColor }" :formula-reference-pick="chartPickCanvas ?? linkPickCanvas ?? pivotTableSourceCanvas ?? pivotTableRangeCanvas ?? tableSelectorRangeCanvas ?? sparklineRangeCanvas ?? conditionalRangeCanvas ?? formulaReferencePick?.canvas"
      @formula-reference="pickWorkbenchRange"
      :watermark="effectiveWatermark"
      :print-pages="uiPrintGridOpen && uiPrintGridVisible ? uiPrintPages : undefined"
      :watermark-user="watermarkUser"
      :workbook-revision="studio && !studio.isDisposed && workbook.id && studio.getWorkbookModel(workbook.id) ? studio.getWorkbookRevision(workbook.id) : standaloneInputGeneration"
      :workbook-history-generation="studio && !studio.isDisposed && workbook.id && studio.getWorkbookModel(workbook.id) ? studio.editor.history.captureSavepoint(workbook.id).generation : standaloneInputGeneration + 1"
      :can-format="canStyleSelection" :format-painter="formatPainterCanvas" :search-match-at="searchMatchAt" :number-format-preview="numberFormatPreview" :conditional-format-preview="conditionalFormattingPreview" :protection-preview="protectionPreview"
      :copy-range="clipboardCopyRange" :paste-options="clipboardPasteOptions" :fill-options="sheetFillOptions" :clipboard-capabilities="clipboardCapabilities"
      :paste-options-capabilities="clipboardPasteOptionsCapabilities"
      :validation-options="validationOptions" :validation-cell-entry="validationCellEntry" :validation-cell-popup="validationCellPopup" :validation-dropdown-ui="validationDropdownUi"
      :validation-checkbox-at="validationCheckboxAt" :validation-checkbox-error="validationCheckboxError" @clear-checkbox-error="clearValidationCheckboxError"
      :validation-feedback="validationFeedback" :validation-tag-options="validationTagOptions" :validation-input-owner="ribbonEditorOwner"
      :validation-current-year="new Date().getFullYear()" :overlay-commands="chartCommands" :slicers="slicerControls" :selected-slicer-id="selectedSlicerId"
      :drawing-scene="drawingScene" :selected-drawing-refs="selectedDrawingRefs" :shape-toolbar-visible="uiShapeToolbarVisible"
      :chart-resize-control-at="chartResizeControlAt" :chart-gesture-active="chartGestureActive" :chart-screenshot-commands="chartScreenshotCommands"
      @select-drawing="selectDrawing" @drawing-command="runDrawingCommand" @chart-event="routeCanvasChartEvent" @chart-hover-leave="chartOverlay?.clearChartPointer($event)" @viewport-origin="sheetViewportOrigin = $event" @zoom="setActiveSheetZoom"
      @viewport-headers="sheetViewportHeaderSize = $event" @chart-page-fit="applyChartPageFit"
      :ole-editor-label="oleEditorLabel" @open-ole-attachment="openOleAttachment" @open-embedding="openDrawingEmbedding"
      :selected-image-id="selectedImageId" :selected-image-ids="selectedImageIds" :image-interaction-blocked="imageUiOpen || Boolean(uiWatermarkPending) || printPending || shapeUiOpen || outlineUiOpen || validationPanelOpen || validationCellOpen || Boolean(rangeThemePending || cellShiftPending || axisSizePending || mergeRequest || painterRequest)"
      @select-image="selectImage" @edit-image="(imageId, row, column, input) => runImageCommand(SHEET_IMAGE_COMMANDS.edit, { ...input, imageId, row, column })" @save-image="(imageId, input) => runImageCommand(SHEET_IMAGE_COMMANDS.save, { ...input, imageId })" @image-command="runImageCommand"
      @select-cell="startCellSelection" @extend-selection="extendCellSelection" @extend-header-selection="extendHeaderSelection"
      @selection-end="finishCanvasSelection" @selection-cancel="stopSelecting" @fill-selection="fillSelection" @refill-selection="refillSelection" @select-header="selectHeader" @edit-cell="beginEdit" @finish-edit="finishEdit"
      @input-event="handleCellNativeInput" @editor-keydown="handleGridKeydown" @copy="handleSheetCopy" @cut="event => handleSheetCopy(event, true)" @paste="handleSheetPaste"
      @context-command="executeSheetContextCommand" @open-hyperlink="openCellHyperlink" @edit-hyperlink="editHoveredHyperlink"
      @copy-hyperlink="copyHoveredHyperlink" @remove-hyperlink="removeHoveredHyperlink" @select-slicer="selectSlicer"
      @slicer-item="handleSlicerItem" @slicer-clear="clearSlicer" @slicer-range="setSlicerTimelineRange" @slicer-scroll-to="scrollSlicerTo"
      @slicer-window="requestSlicerWindow" @slicer-retry="slicerCanvasData.retry"
      @slicer-level="({ slicerId, level, expectedRevision }) => updateSlicerPresentation(slicerId, { level }, expectedRevision)" @slicer-settings="openSlicerSettings" @slicer-connections="openSlicerConnections"
      @slicer-move="moveSlicer" @slicer-resize="resizeSlicer" @slicer-geometry="transformSlicer">
      <template #hyperlink="{ anchor }">
        <SheetHyperlinkEditor v-if="hyperlinkDialogOpen && hyperlinkCell" :anchor="linkPicking ? undefined : anchor" :picking="linkPicking" :locale="officeLocale" @pick="linkPicker.begin" :owner="ribbonEditorOwner"
          :cell-key="hyperlinkCell.key" :sheet-id="hyperlinkCell.sheetId" :labels="hyperlinkLabels" :form="hyperlinkForm"
          :editing="!!editingHyperlink" :show-label="hyperlinkShowLabel" :links="hyperlinkLinks" :offset="hyperlinkSpan?.start"
          :options="hyperlinkOptions" :error="hyperlinkError" :disabled="!hyperlinkDialogCurrent(hyperlinkCell) || !hyperlinkAccess(hyperlinkCell.key)?.insert"
          :removable="hyperlinkDialogCurrent(hyperlinkCell) && !!hyperlinkAccess(hyperlinkCell.key)?.remove"
          v-model:target="hyperlinkTarget" v-model:display="hyperlinkDisplay" v-model:tooltip="hyperlinkTooltip"
          @select="selectRichHyperlink" @clear-error="hyperlinkError = ''" @cancel="dismissHyperlinkEditor" @submit="confirmHyperlinkDialog"
          @open="openSelectedHyperlink" @remove="deleteSelectedHyperlink" />
      </template>
      <template #overlay="{ geometry, viewport, scrollHost, cancelGesture, focusGrid, hostPointer }">
        <OfficeOleSheetOverlay v-if="studio && workbook.id && embeddedDrawingSheet && drawingScene" :studio="studio" :unit-id="workbook.id"
          :sheet="embeddedDrawingSheet" :scene="drawingScene" :selected="selectedDrawingRefs" :geometry="geometry" :viewport="viewport"
          :active="workbenchActive" :disabled="embeddingInteractionBlocked || freehandTool !== 'select'" @focus="focusGrid" @notify="message => drawingError = message" />
        <SpreadsheetEmbeddingOverlay v-if="studio && workbook.id && embeddedDrawingSheet && drawingScene" :studio="studio" :unit-id="workbook.id"
          :sheet="embeddedDrawingSheet" :scene="drawingScene" :geometry="geometry" :viewport="viewport" :user-id="userId"
          :active="workbenchActive" :disabled="embeddingInteractionBlocked || freehandTool !== 'select'" :expanded-shape-id="openEmbeddingShapeId" :selected="selectedDrawingRefs"
          @enter="id => { cancelGesture(); enterDrawingEmbedding(id) }" @expand="openDrawingEmbedding" @collapse="closeDrawingEmbedding"
          @host-wheel="scrollHost" @host-pointer="hostPointer" @content-height="setEmbeddingContentHeight" @return-focus="() => { closeDrawingEmbedding(); focusGrid() }" />
      </template>
    </SpreadsheetCanvas>
        <ChartOverlay v-if="activeSheet" ref="chartOverlay" :read-only="contextReadOnly || pivotRangePreviewActive" :studio="props.studio" :workbook="chartWorkbook" :read-workbook-model="readWorkbookModel" :active-sheet-id="activeSheet.id" :zoom="zoom" :active="workbenchActive" :header-width="sheetViewportHeaders.width" :header-height="sheetViewportHeaders.height" :sheet-origin="sheetViewportOrigin" :restore-focus-allowed="!rangeThemePending && !cellShiftPending && !imageUiOpen && !uiWatermarkPending && !printPending && !shapeUiOpen && !outlineUiOpen && !pivotChartPanelOpen && !pivotTableInsertOpen && !chartEditorOpen && !chartModalOpen" :open-chart-editor="openFocusedChartPanel" :open-pivot-chart-settings="openPivotChartFieldSettings"
          :selected-drawing-refs="selectedDrawingRefs" :drawing-order="drawingOrder" :drawing-visible="canViewDrawing" :drawing-selectable="ref=>!!drawingScene&&effectiveSheetDrawingProperties(drawingScene,ref).selectable!==false" :route-drawing-event="routeChartDrawingEvent"
          @drawing-command="runDrawingCommand"
          @select-chart="selectChart" @object-change="handleChartObjectChange"
          :commit-chart-layout="updateChartLayout" @overlay-commands="publishChartCommands" @remove-chart="removeChart" />
        <WorkbenchUIPart part="custom-right" :unit-id="workbook.id" />
      </SplitterPanel>
      <SplitterPanel class="sheet-context-panel" :size="currentSheetSidebarWidth" :min="sheetSidebarOpen ? 280 : 0" :max="800" :resizable="sheetSidebarOpen">
        <PivotTablePanel v-if="pivotTableSidebarContext" :key="pivotTableSidebarContext.key" :open="pivotTableSidebarOpen" :studio="pivotTableSidebarContext.studio"
          :workbook-id="pivotTableSidebarContext.unitId" :sheet-id="pivotTableSidebarContext.sheetId" :pivot-table-id="pivotTableSidebarContext.pivotTableId" :source-range="''" sidebar
          :active="workbenchActive" :pick-source="pivotTableSourceUi.begin" @update:open="pivotTableSidebarContext.setOpen"
          @busy-change="pivotTableSidebarContext.setBusy" @settings="openPivotTableSettings" />
        <CustomNumberFormatPanel v-if="customNumberFormatOpen" v-model:open="customNumberFormatOpen" :disabled="!canStyleSelection" :date1904="activeDate1904" :current-pattern="numberFormatSource.pattern" :sample-value="numberFormatSource.sample" :selection-key="numberFormatSelectionKey" @preview="previewNumberFormat" @apply="applyCustomNumberFormat" @preference-error="(message) => emit('notify', { type: 'warning', message })" />
        <SheetDataValidationPanel v-else-if="validationPanelOpen && dataValidationPanelContext" :key="dataValidationPanelContext.key" :open="validationPanelOpen" :context="dataValidationPanelContext" :source-range="dataValidationPanelContext.defaultRange" :canvas-ranges="selectedModelRanges()" @add="applyQuickDataValidation('add-default')" />
        <ConditionalFormattingPanel v-else-if="conditionalFormattingContext && activeSheet" ref="conditionalFormattingPanel" :key="conditionalFormattingContext.key" :open="conditionalFormattingOpen"
          :rules="conditionalFormattingContext.rules" :default-range="conditionalFormattingContext.defaultRange" :selection-ranges="conditionalFormattingSelectionRanges"
          :initial-type="conditionalFormattingContext.initialType" :submit="conditionalFormattingContext.submit" :disabled="conditionalFormattingDisabled"
          :can-create="canCreateConditionalFormat" :can-edit-rule="conditionalFormattingContext.canEditRule" :can-apply-rules="conditionalFormattingContext.canApplyRules"
          @preview="conditionalFormattingContext.preview" @update:open="conditionalFormattingContext.setOpen" @closed="conditionalFormattingContext.closed" />
        <SheetDefinedNameSidebar v-else-if="definedNamesOpen && activeSheet" :owner="ribbonEditorOwner" :unit-id="workbook.id ?? 'standalone-workbook'"
          :session="currentNameSession()" :reference="absoluteSheetNameReference(activeSheet.name, selectedModelRanges())" :sheets="availableSheets"
          :disabled="contextReadOnly || !!editingKey" :entries="managedNames" :submit="submitDefinedName" @locate="locateManagedName" @close="requestDefinedNames(false)" />
        <SheetFunctionCatalogSidebar v-else-if="functionCatalogOpen && activeSheet" :owner="ribbonEditorOwner" :disabled="!canUseFunctionCatalog"
          @close="closeFunctionCatalog" @insert="insertCatalogFunction" />
        <PivotChartPanel v-if="pivotChartContext" :key="pivotChartContext.key" :open="pivotChartPanelOpen" :studio="pivotChartContext.studio" :workbook-id="pivotChartContext.unitId" :sheet-id="pivotChartContext.sheetId"
          :chart-id="pivotChartContext.chartId" :pivot-table-id="pivotChartContext.pivotTableId" :source-kind="pivotChartContext.sourceKind" :source-sheet-id="pivotChartContext.sourceSheetId" :source-range="pivotChartContext.sourceRange" :initial-field-id="pivotChartContext.initialFieldId"
          :create-mode="pivotChartContext.createMode" :pivot-table-sheet-id="pivotChartContext.pivotTableSheetId" :pivot-table-address="pivotChartContext.pivotTableAddress" :sidebar="pivotChartContext.sidebar" :active="workbenchActive" :standalone="pivotChartContext.standalone"
          @update:open="pivotChartContext.setOpen" @busy-change="pivotChartContext.setBusy" @owner-change="pivotChartContext.ownerChanged" @applied="pivotChartContext.applied" @closed="pivotChartContext.closed" />
      </SplitterPanel>
    </Splitter>
    <OfficeEmbeddedSheetTab v-else-if="embeddedTab && studio && workbook.id" data-office-embedding-boundary :studio="studio" :unit-id="workbook.id"
      :tab="embeddedTab" :active="workbenchActive" />
    <div v-if="quickDataValidationBusy && !validationPanelOpen" class="quick-validation-progress" role="status" aria-live="polite">
      <Spin size="small" /><span>{{ t(`sheet.validation.bulk.${quickDataValidationProgress?.phase ?? 'processing'}`, '正在处理单元格') }}<template v-if="quickDataValidationProgress"> {{ quickDataValidationProgress.processed }}<template v-if="quickDataValidationProgress.total !== null"> / {{ quickDataValidationProgress.total }}</template></template></span>
      <Progress v-if="quickDataValidationProgress?.total" :percent="Math.min(100, quickDataValidationProgress.processed / quickDataValidationProgress.total * 100)" :show-info="false" />
      <Button size="small" @click="cancelQuickDataValidation">{{ t('common.cancel', '取消') }}</Button>
    </div>
    <Alert v-if="drawingError" type="error" :title="drawingError" show-icon closable @close="drawingError = ''" />

    <ChartEditorPanel v-if="chartEditorContext" :picking="chartPicking" :locale="officeLocale" @pick="pickChartSource" :key="chartEditorContext.key" :open="chartEditorOpen" :chart="chartEditorChart" :sheet="chartEditorSheet" :sheets="chartEditorSheets" :source-revision="chartSourceRevision" :load-source="chartEditorContext.loadSource" :load-statistics="chartEditorContext.loadStatistics" :route="chartEditorRoute" :route-key="chartEditorRouteKey" :navigation-current="chartEditorContext.navigationCurrent" :date1904="activeDate1904" :busy="chartEditorBusy" :error="chartEditorError" @update:open="chartEditorContext.setOpen" @apply="chartEditorContext.apply" @closed="chartEditorContext.closed" />
    <ChartInsertDialog v-if="chartInsertContext" :key="chartInsertContext.key" :open="chartModalOpen" :config="chartInsertContext.config" :sheets="chartInsertSheets" :host-sheet-id="chartInsertContext.sheetId" :source-revision="chartSourceRevision" :load-source="chartInsertContext.loadSource" :load-statistics="chartInsertContext.loadStatistics" :date1904="activeDate1904" :busy="chartInsertBusy" :error="chartError" @update:open="chartInsertContext.setOpen" @apply="chartInsertContext.apply" @closed="chartInsertContext.closed" />


    <SheetTableRowDialog :open="!!uiTableRowsPending" :count="uiTableRowsPending?.count ?? 0" :blocked="editComposing || tableHostBlocked"
      @confirm="uiTableRowsConfirm" @cancel="uiTableRowsCancel" />
    <SheetTableRowDialog :open="!!uiTableInputPending" :count="uiTableInputPending?.count ?? 0" :blocked="editComposing || tableHostBlocked"
      title="拆分合并并继续输入" @confirm="uiTableInputConfirm" @cancel="uiTableInputCancel" @closed="uiTableInputClosed" />
    <Modal :open="Boolean(renameSheetId)" title="重命名工作表" ok-text="确定" cancel-text="取消" :width="360" @ok="confirmRenameSheet" @cancel="renameSheetId = null">
      <Form layout="vertical" @submit.prevent>
        <FormItem label="工作表名称" :validate-status="renameError ? 'error' : undefined">
          <Input v-model:value="renameValue" aria-label="工作表名称" :status="renameError ? 'error' : undefined" :maxlength="31" @press-enter="confirmRenameSheet" />
          <template #help><span v-if="renameError" role="alert">{{ renameError }}</span></template>
        </FormItem>
      </Form>
    </Modal>
    <SheetFunctionDialog v-model:open="functionPanelOpen" v-model:name="functionName" v-model:category="functionCategory"
      v-model:arguments-text="functionArguments" :disabled="functionPanelOpen && !functionPanelCurrent()" :error="functionError"
      :preview-state="functionPreviewState" @preview-request="requestFunctionPreview"
      :external-references="functionExternalFormulaPicks"
      :reference-result="functionReferenceResult" :reference-suspended="functionReferenceSuspended" :show-external-reference="Boolean(studio)"
      :external-reference-available="canPickExternalFormula && formulaReferencePick?.kind === 'function'"
      @reference-request="requestFunctionReference" @reference-finish="finishFunctionReference"
      @pick-external-reference="openExternalFormulaPicker('function')" @confirm="insertFunction" />
    <SheetCalculationOptionsDialog :settings="uiCalculationSettings" :editable="uiCalculationEditable" :error="uiCalculationError"
      @confirm="uiCalculationConfirm" @cancel="uiCalculationClose()" @closed="uiCalculationAfterClose" />
    <SheetAxisSizeDialog :request="axisSizeRequest" :error="axisSizeError" @confirm="confirmAxisSize" @cancel="cancelAxisSize" @closed="afterAxisSizeClose" />
    <SheetRangeThemeDialog :request="rangeThemeRequest" :error="rangeThemeError" @confirm="confirmRangeTheme" @cancel="cancelRangeTheme" @closed="afterRangeThemeClose" />
    <SheetSingleRangeDialog v-if="chartPicking" :locale="officeLocale" :draft="chartPickDraft" :error="chartPickError" :disabled="!chartRangeOwner?.model()"
      @change="chartPicker.update" @composition="value => chartPicker.composing.value = value" @cancel="chartPicker.finish()" @confirm="chartPicker.finish(true)" />
    <SheetSingleRangeDialog v-if="linkPicking" :locale="officeLocale" :draft="linkPickDraft" :error="linkPickError" :disabled="!linkPickerModel()"
      @change="linkPicker.update" @composition="value => linkPicker.composing.value = value" @cancel="linkPicker.finish()" @confirm="linkPicker.finish(true)" />
    <SheetTableSelectorDialog :locale="officeLocale" :auxiliary="tableAuxiliary !== undefined" @auxiliary="openTableAuxiliary" :open="tableSelectorOpen" :draft="tableSelectorDraft" :validation="tableSelectorValidation" :picking="tableSelectorPicking"
      :error="tableSelectorError" :can-submit="canSubmitTable" :submit="confirmTableSelector" @cancel="cancelTableSelector" @closed="afterTableSelectorClose"
      @update:draft="updateTableDraft" @begin-pick="beginTableRangePick" @stop-pick="stopTableRangePick" />
    <SheetSingleRangeDialog v-if="tableSelectorOpen && tableAuxiliary !== undefined" :locale="officeLocale" :draft="tableAuxiliary"
      :error="tableAuxiliaryError" :disabled="!canSubmitTable" @change="updateTableDraft" @composition="value => value ? stopTableRangePick() : beginTableRangePick()"
      @confirm="closeTableAuxiliary(true)" @cancel="closeTableAuxiliary(false)" />
    <SheetImagePickerDialog :request="imagePickerRequest" :busy="imageBusy" :error="imageError" :progress="imageProgress" @confirm="confirmImagePicker" @cancel="cancelImagePicker" @closed="afterImageClose" />
    <SheetImageEditorDialog :request="imageEditorRequest" :busy="imageBusy" :error="imageError" @confirm="confirmImageEditor" @cancel="cancelImageEditor" @closed="afterImageClose" />
    <SheetImageSaveDialog :request="imageSaveRequest" :busy="imageBusy" :error="imageError" @confirm="confirmImageSave" @cancel="cancelImageSave" @closed="afterImageClose" />
    <SheetWatermarkDialog :request="uiWatermarkRequest" :busy="uiWatermarkBusy" :error="uiWatermarkError" :prepared-image="uiWatermarkPreparedImage"
      :global-override="watermarkInstanceOverride !== undefined" @confirm="uiWatermarkConfirm" @cancel="uiWatermarkCancel" @closed="uiWatermarkAfterClose"
      @prepare-image="uiWatermarkPrepareImage" @use-workbook="uiWatermarkRun(SHEET_INSTANCE_WATERMARK_COMMANDS.reset)" />
    <SheetShapeFormatPanel :open="uiShapePanelOpen" :shape="uiShapeShape" :disabled="!uiShapeEditable" :busy="uiShapeBusy" :error="uiShapeError"
      @patch="uiShapePatch" @text-patch="uiShapeRun(SHEET_SHAPE_COMMANDS.text, {textPatch:$event})" @placement-kind="uiShapePlacement" @picture="uiShapePicture" @text="uiShapeOpenText()" @smart-art="uiShapeOpenSmartArt()" @rotate="uiShapeRun(SHEET_SHAPE_COMMANDS.rotate, {angle:$event})" @close="uiShapePanelOpen = false" @closed="uiShapeAfterClose" />
    <SheetSmartArtPanel :open="uiShapeSmartArtOpen" :data="uiShapeShape?.shapeData?.smartArt" :user-id="userId" :disabled="uiShapeBusy||!uiShapeEditable||!uiShapeSmartArtCurrent" :error="uiShapeError" @operation="uiShapeSmartArtOperation" @convert="uiShapeConvertSmartArt" @close="uiShapeSmartArtOpen=false" @closed="uiShapeAfterClose" />
    <SheetShapeObjectList :capture-edit="shapeUi.captureLayerEdit" :locale="officeLocale" :open="uiShapeObjectListOpen" @objects-patch="shapeUi.patchObjects" :objects="uiShapeObjects" :shapes="uiShapeShapes" :selected="selectedDrawingRefs" :disabled="!uiShapeEditable || contextReadOnly || uiShapeBusy" :error="uiShapeError"
      @select="(ref, additive) => selectDrawing(ref, additive)" @patch="(id, patch) => uiShapeRun(SHEET_SHAPE_COMMANDS.update, {shapeId:id,patch})"
      @object-patch="uiShapePatchObject" @object-arrange="(ref,arrangeType)=>runDrawingCommand(SHEET_DRAWING_GROUP_COMMAND_IDS.arrange,{selection:[ref],arrangeType})" @arrange="(id, arrangeType) => runDrawingCommand(SHEET_DRAWING_GROUP_COMMAND_IDS.arrange, {selection:[{kind:'shape',id}],arrangeType})" @close="uiShapeObjectListOpen = false" @closed="uiShapeAfterClose" />
    <SheetShapeTextDialog :open="uiShapeTextOpen" v-model:value="uiShapeTextDraft" :error="uiShapeError" @confirm="uiShapeConfirmText" @cancel="uiShapeCloseText" @closed="uiShapeAfterClose" />
    <SheetPrintDialog :key="`print-dialog-${printUi.dialogSession.value}`" @pending="printUi.setRangePending('dialog', $event)" :open="uiPrintOpen" :settings="uiPrintSettings" :prepared="uiPrintPrepared" :page-index="uiPrintPageIndex"
      :busy="uiPrintBusy" :printing="uiPrintPrinting" :error="uiPrintError" :progress="uiPrintProgress"
      :ignore-print-area="printUi.ignorePrintArea.value" @update:ignore-print-area="printUi.setIgnorePrintArea"
      :sheets="workbook.sheets" :active-sheet-id="activeSheetId" :can-save="printSettingsEditable" @change="uiPrintUpdate"
      @update:page-index="uiPrintPageIndex = $event" @cancel="uiPrintCancel()" @closed="uiPrintAfterClose" @confirm="uiPrintRun(SHEET_PRINT_COMMANDS.confirm)" @save="uiPrintSaveSettings" @retry="uiPrintRefresh" />
    <SheetPrintGridPanel :key="`print-grid-${printUi.gridSession.value}`" :printing="uiPrintPrinting" @pending="printUi.setRangePending('grid', $event)" :open="uiPrintGridOpen" :visible="uiPrintGridVisible" :settings="uiPrintSettings" :page-count="uiPrintPages.length"
      :busy="uiPrintBusy" :error="uiPrintError" :sheets="workbook.sheets" :active-sheet-id="activeSheetId" :can-save="printSettingsEditable"
      @change="uiPrintUpdate" @update:visible="uiPrintGridVisible = $event" @close="uiPrintRun(SHEET_PRINT_COMMANDS.closeGrid)" @closed="uiPrintAfterClose" @print="uiPrintRun(SHEET_PRINT_COMMANDS.open)" @save="uiPrintSaveSettings" />
    <SheetCellShiftConfirmationDialog :request="cellShiftRequest" :error="cellShiftError" @confirm="confirmCellShift" @cancel="cancelCellShift" @closed="afterCellShiftClose" />
    <SheetMergeConfirmationDialog :request="mergeRequest" :error="mergeError" @confirm="confirmMerge" @cancel="cancelMerge" @closed="afterMergeClose" />
    <SheetMergeConfirmationDialog :request="painterRequest" :error="painterError" :disabled="Boolean(editingKey) || editComposing" @confirm="confirmPainter" @cancel="cancelPainterConfirmation" @closed="afterPainterClose" />
    <WorkbenchUIPart part="footer" :unit-id="workbook.id" />
    <WorkbenchUIPart part="custom-footer" :unit-id="workbook.id" />
    <SheetFooter v-if="chrome.footer" ref="sheetFooter" :structure-editable="workbookStructureEditable" :sheets="availableSheets" :sheet-order="workbook.sheets.map(sheet => sheet.id)" :workbook-id="workbook.id" :revision="studio && !studio.isDisposed && workbook.id && studio.getWorkbookModel(workbook.id) ? studio.getWorkbookRevision(workbook.id) : undefined" :history-generation="studio && !studio.isDisposed && workbook.id && studio.getWorkbookModel(workbook.id) ? studio.editor.history.captureSavepoint(workbook.id).generation : undefined" :active-sheet-id="activeSheetId" :embedded-tab="!!embeddedTab" :zoom="zoom" :statistics="selectedStatistics" :number-format="activeCell.rawNumberFormat ?? activeCell.numberFormat"
      :gridlines="{ visible: activeSheet?.showGridlines !== false, disabled: !activeSheet || !canEditWorksheetProtection(activeSheet, userId) }"
      :crosshair="crosshair" :crosshair-palette="crosshairPalette" :editor-owner="ribbonEditorOwner" :activation-blocked="sheetActivationBlocked" :zoom-blocked="sheetZoomBlocked" :get-zoom-owner="getSheetZoomOwner" :get-tab-context="getSheetTabContext"
      :content-editable="!contextReadOnly" :menu-blocked="Boolean(editingKey || renameSheetId || pivotTableInsertOpen)" :is-tab-command-disabled="sheetTabCommandDisabled" :execute-tab-ui-command="executeTabUiCommand"
      @tab-command="executeSheetTabCommand" @view-command="executeRibbon" @activate="activateSheetFromTab" @activate-from-list="id => activateSheet(id, true)" @add="addSheet" @rename="renameSheet" @copy="copySheet" @tab-color="setSheetTabColor" @move="moveSheet" @protect-sheet="openWorksheetProtection" @unprotect-sheet="removeWorksheetProtection" @delete="deleteSheet" @hide="hideSheet" @show="showSheet" @update:zoom="setActiveSheetZoom" />
    <PivotTablePanel v-if="pivotPanelOpen && activeSheet" v-model:open="pivotPanelOpen" :studio="studio" :workbook-id="workbook.id" :sheet-id="activeSheet.id" :source-range="pivotSource" :pivot-table-id="pivotPanelReportId" :active="workbenchActive" :standalone="studio ? undefined : standalonePivotContext" />
    <SheetPivotTableSourcePicker v-if="pivotTableSourceRequest" :key="pivotTableSourceRequest.id" :request="pivotTableSourceRequest" :error="pivotTableSourceError"
      :locale="officeLocale" :reference="pivotTableSourceRequest.reference" @composition="pivotTableSourceUi.composition"
      @change="pivotTableSourceUi.update" @confirm="pivotTableSourceUi.confirm" @cancel="pivotTableSourceUi.cancel" />
    <SheetSingleRangeDialog v-if="pivotRangeDialog && pivotTableInsertRequest" :key="pivotRangeDialog.id" :locale="officeLocale"
      :draft="pivotRangeDialog.text" :error="pivotRangeDialog.error" :disabled="pivotTableInsertBusy || !pivotTableInsertRequest.current()"
      v-on="pivotChartUi.rangeBindings.value ?? {}" />
    <SheetPivotTableInsertDialog v-if="pivotTableInsertRequest" :selecting="!!pivotRangeDialog" @open-range="pivotChartUi.openRangeDialog" :key="pivotTableInsertRequest.id" :request="pivotTableInsertRequest" :open="pivotTableInsertOpen"
      :busy="pivotTableInsertBusy" :error="pivotTableInsertError" :picked="pivotTablePickedRange" :picking="pivotTableRangePicking?.field"
      @change="updatePivotTableInsertDraft" @begin-pick="beginPivotTableRangePick" @stop-pick="stopPivotTableRangePick"
      @confirm="confirmPivotTableInsert" @cancel="cancelPivotTableInsert" @closed="afterPivotTableInsertClose" />
    <SheetPivotTableFilterDialog v-if="pivotFilterSession" :key="pivotFilterSession.key" :owner="pivotFilterSession.owner"
      :pivot-table-id="pivotFilterSession.pivotTableId" :table-field-id="pivotFilterSession.tableFieldId" :active="workbenchActive"
      @busy="(value, owner) => { if (pivotFilterSession?.owner === owner) pivotFilterBusy = value }"
      @close="(restore, published, owner) => { if (pivotFilterSession?.owner === owner) closeCanvasPivotFilter(pivotFilterSession.key, restore, published) }"
      @notify="message => emit('notify', { type: 'error', message })" />
    <SlicerPanel v-if="slicerPanelOpen && activeSheet" v-model:open="slicerPanelOpen" :studio="studio" :workbook-id="workbook.id ?? detachedFormulaDocumentId" :sheet-id="activeSheet.id" :active="workbenchActive" :standalone="studio ? undefined : standalonePivotContext" :source-range="slicerInsertionTarget || selectedSlicerId ? undefined : slicerSourceRange" :initial-source="slicerInsertionTarget" :insert-options="slicerInsertionOptions" :insert-placement="slicerInsertionPlacement" :initial-kind="slicerKind" :initial-section="slicerPanelSection" :selected-slicer-id="selectedSlicerId" :member-data="slicerControls.find(({ model }) => model.id === selectedSlicerId)?.dataStatus" @changed="handleSlicerPanelChanged" @closed="handleSlicerPanelClosed" />
    <SheetQuickSortRangeDialog v-if="quickSortRequest" :request="quickSortRequest" :editable="quickSortEditable" @choose="chooseQuickSortRange" />
    <SheetLegacyQueryDialog :open="!!legacyQueryRequest" :options="legacyQueryCandidates" :busy="legacyQueryBusy"
      :status="legacyQueryStatus" :error="legacyQueryError" @refresh="legacyQueryUi.run" @close="legacyQueryUi.close"
      @closed="workbenchActive && spreadsheetCanvas?.focus()" />
    <SheetExternalLinksDialog :open="externalLinksOpen" :links="externalLinks" :mode="externalLinksMode"
      :busy="externalLinksBusy" :error="externalLinksError" :can-open-source="Boolean(studio)" :startup="externalLinksStartup"
      :resolver-available="externalLinksResolverAvailable" @close="externalLinksUi.close"
      @closed="workbenchActive && spreadsheetCanvas?.focus()" @run="externalLinksUi.run" />
    <SheetCellNoteDialog v-if="cellNoteSession" :key="cellNoteSession.id" :owner="cellNoteSession.id" :placement="cellNotePlacement"
      :address="cellNoteSession.key" :note="cellNoteSession.note" :anchors="cellNoteSession.anchors" :apply="applyCellNote"
      :editable="selectedNoteAccess(cellNoteSession.key)?.editable === true" :error="cellNoteError"
      :save-locked="cellNoteLocks?.set" :remove-locked="cellNoteLocks?.remove" :placeholder="translate('sheets-note-ui.note.placeholder', '在此输入')"
      @select="(id, key) => cellNoteSession?.id === id && showCellComment(SHEET_CELL_NOTE_COMMANDS.open, { key })" @close="closeCellNote" />
    <SheetThreadPanel :open="threadPanelOpen && canOpenThreadPanel" :title="translate('sheet.comments.panel-title', '评论管理')"
      :rows="threadPanelRows" :active-thread="activePanelThread" :user-id="userId" :active-sheet-id="activeSheetId" :locale="officeLocale" :can-add="!!cellThreadAccess?.editable"
      @close="threadPanelOpen = false" @select="openThreadPanelRow" @hover="hoveredThread = $event" @add="executeRibbon(SHEET_CELL_THREAD_COMMANDS.add)" />
    <SheetCellThreadDialog :owner-id="cellThreadSession?.id" :open="!!cellThreadSession" :address="cellThreadSession?.key" :thread="cellThreadSession?.thread"
      :anchors="cellThreadSession?.anchors ?? []" :people="cellThreadPeople" :user-id="userId"
      :editable="!!cellThreadSession && selectedThreadAccess(cellThreadSession.key)?.editable === true" :error="cellThreadError"
      @select="key => showCellComment(SHEET_CELL_THREAD_COMMANDS.open, { key })" @close="closeCellThread"
      @closed="workbenchActive && !cellThreadSession && !cellNoteSession && !editingKey && spreadsheetCanvas?.focus()" @change="applyCellThread" />
    <SheetXmlImportDialog v-if="xmlImportRequest" :request="xmlImportRequest" :preview="xmlImportPreview"
      :busy="xmlImportBusy" :editable="xmlImportEditable" :progress="xmlImportProgress"
      @preview="xmlImportUi.load" @submit="xmlImportUi.submit" @change="xmlImportUi.invalidate" @cancel="xmlImportUi.close()" />
    <SheetTextImportDialog v-if="textImportRequest" :request="textImportRequest" :preview="textImportPreview"
      :busy="textImportBusy" :editable="textImportEditable" :progress="textImportProgress"
      @preview="textImportUi.load" @submit="textImportUi.submit" @change="textImportUi.invalidate" @cancel="textImportUi.close()" />
    <SheetTextToColumnsDialog v-if="textToColumnsRequest" :request="textToColumnsRequest" :editable="textToColumnsEditable"
      :busy="textToColumnsBusy" :progress="textToColumnsProgress" :overwrite-count="textToColumnsOverwriteCount"
      @submit="textToColumnsUi.submit" @cancel="textToColumnsUi.close()" @settings-change="textToColumnsUi.resetOverwrite" />
    <SheetSolverDialog v-if="solverRequest" :request="solverRequest" :editable="solverEditable"
      :busy="solverBusy" :progress="solverProgress" :awaiting-acceptance="solverAwaitingAcceptance"
      :picking="solverPicking" :picked="solverPicked" @submit="solverUi.submit" @cancel="solverUi.close()"
      @action="solverUi.action" @accept="solverUi.acceptResult" @pick="solverUi.pick" @save-close="solverUi.saveAndClose"
      @restore="solverUi.finishResult(false)" @return-parameters="solverUi.finishResult(false, true)" />
    <div v-if="solverPicking" class="goal-seek-picker" role="region" aria-label="选择规划求解区域">
      <Alert type="info" message="请选择求解所需的单元格或区域" />
      <Button type="primary" @click="solverUi.finishPick">使用当前选区</Button>
      <Button @click="solverPicking = undefined">返回</Button>
    </div>
    <SheetGoalSeekDialog v-if="goalSeekRequest" :request="goalSeekRequest" :editable="goalSeekEditable"
      :busy="goalSeekBusy" :progress="goalSeekProgress" :awaiting-acceptance="goalSeekAwaitingAcceptance"
      :picking="goalSeekPicking" :picked="goalSeekPicked" @submit="goalSeekUi.submit" @cancel="goalSeekUi.close()"
      @action="goalSeekUi.action" @accept="goalSeekUi.acceptResult" @pick="goalSeekUi.pick" />
    <div v-if="goalSeekPicking" class="goal-seek-picker" role="region" aria-label="选择求解单元格">
      <Alert type="info" :message="goalSeekPicking === 'formula' ? '请选择一个公式单元格' : '请选择一个可变单元格'" />
      <Button type="primary" @click="goalSeekUi.finishPick">使用当前选区</Button>
      <Button @click="goalSeekPicking = undefined">返回</Button>
    </div>
    <SheetRemoveDuplicatesDialog v-if="removeDuplicatesRequest" :request="removeDuplicatesRequest" :editable="removeDuplicatesEditable"
      :busy="removeDuplicatesBusy" :progress="removeDuplicatesProgress" @submit="removeDuplicatesUi.submit" @cancel="removeDuplicatesUi.close()" />
    <SheetDataPanel v-if="dataPanelOpen && activeSheet && studio && workbook.id" v-model:open="dataPanelOpen" :studio="studio" :workbook-id="workbook.id" :sheet-id="activeSheet.id" :source-range="dataPanelRange" :source-primary="dataPanelPrimary" :initial-column="dataPanelColumn" :table-id="dataPanelTableId" :initial-mode="dataPanelMode" :editable="dataPanelEditable" :request-sort-range="selectDataPanelSortRange" :assert-current="assertDataPanelCurrent" @changed="receiveDataPanelChange" />
    <SheetNativeEditableRangesDialog v-if="activeSheet" :open="!!nativeEditableDialog" :mode="nativeEditableDialog?.mode ?? 'manage'"
      :studio="studio" :unit-id="nativeRangeUnitId()" :sheet-id="activeSheet.id" :active="workbenchActive"
      :standalone="studio ? undefined : standaloneProtectionContext" :selection="selectedModelRanges()" :unlock-names="nativeEditableDialog?.names"
      @changed="refreshWorksheetProtection" @unlocked="resumeNativeRangeEdit = nativeEditableDialog?.request"
      @update:open="open => { if (!open) nativeEditableDialog = undefined }" @closed="afterNativeEditableRangeDialogClose" />
    <SheetNativeProtectionDialog v-if="activeSheet" v-model:open="nativeProtectionOpen" :studio="studio" :unit-id="workbook.id ?? 'standalone-workbook'" :sheet-id="activeSheet.id" :scope="nativeProtectionScope" :active="workbenchActive" :standalone="studio ? undefined : standaloneProtectionContext" @applied="refreshWorksheetProtection" @restore-focus="restoreProtectionFocus" />
    <WorkbookRevisionDialog v-model:open="workbookReviewOpen" :rows="workbookRevisions" :error="workbookReviewError"
      @review="reviewWorkbookRevision" @locate="locateWorkbookRevision" @closed="restoreProtectionFocus" />
    <SheetWorkbookWindowsDialog v-if="activeSheet" v-model:open="workbookWindowsOpen" :studio="studio" :unit-id="workbook.id ?? 'standalone-workbook'"
      :sheet-id="activeSheet.id" :active="workbenchActive" :standalone="studio ? undefined : standaloneProtectionContext"
      :can-open-window="!windowView" @view="openWorkbookWindowView"
      @applied="refreshWorksheetProtection" @closed="workbookWindowViewIndex === undefined && restoreProtectionFocus()" />
    <SheetWorkbookWindowView v-if="studio && workbook.id && workbookWindowViewIndex !== undefined" :key="workbookWindowViewIndex"
      :studio="studio" :unit-id="workbook.id" :index="workbookWindowViewIndex" @closed="closeWorkbookWindowView" />
    <SheetRangeProtectionPanel v-if="protectionPanelOpen && activeSheet" v-model:open="protectionPanelOpen" :studio="studio" :workbook-id="workbook.id ?? 'standalone-workbook'" :sheet-id="activeSheet.id" :initial-rule-id="protectionPanelRuleId" @navigate="navigateProtectionRule" @preview="previewProtectionRule" :source-range="protectionPanelRange" :source-ranges="protectionPanelRanges" :start-new="protectionStartNew" :active="workbenchActive" :standalone="studio ? undefined : standaloneProtectionContext" :create-allowed="workbookProtectionPermissions.createProtect" :manage-allowed="workbookProtectionPermissions.manageProtect" @restore-focus="restoreProtectionFocus" />
    <SheetProtectionPanel v-if="worksheetProtectionSheetId" :open="Boolean(worksheetProtectionSheetId)" :studio="studio" :workbook-id="workbook.id ?? 'standalone-workbook'" :sheet-id="worksheetProtectionSheetId" :rule="workbook.sheets.find(sheet => sheet.id === worksheetProtectionSheetId)?.worksheetProtection ?? undefined" :active="workbenchActive" :standalone="studio ? undefined : standaloneProtectionContext" @update:open="open => { if (!open) worksheetProtectionSheetId = null }" @applied="refreshWorksheetProtection" @restore-focus="restoreProtectionFocus" />
    <SheetOutlineActionDialog v-if="outlineActionRequest" :key="outlineActionRequest.key" :open="outlineActionOpen" :studio="outlineActionRequest.studio" :workbook-id="outlineActionRequest.workbookId" :sheet-id="outlineActionRequest.sheetId" :ranges="outlineActionRequest.ranges" :operation="outlineActionRequest.operation"
      @update:open="outlineActionRequest.setOpen" @changed="outlineActionRequest.changed" />
    <SheetOutlineSettingsDialog v-if="outlineSettingsRequest" :key="outlineSettingsRequest.key" :open="outlineSettingsOpen" :studio="outlineSettingsRequest.studio" :workbook-id="outlineSettingsRequest.workbookId" :sheet-id="outlineSettingsRequest.sheetId"
      @update:open="outlineSettingsRequest.setOpen" @changed="outlineSettingsRequest.changed" />
    <SparklinePanel v-if="sparklineContext" ref="sparklinePanel" :key="sparklineContext.key" :open="sparklinePanelOpen" :studio="sparklineContext.studio" :workbook-id="sparklineContext.workbookId" :sheet-id="sparklineContext.sheetId" :target-range="sparklineContext.targetRange" :target-ranges="sparklineContext.targetRanges" :presentation="sparklineContext.presentation" :anchor="sparklineContext.anchor"
      @update:open="sparklineContext.setOpen" @applied="sparklineContext.applied" @closed="sparklineContext.closed" />
    <WorkbenchUIPart part="floating" :unit-id="workbook.id" />
    <WorkbenchExtensionHost v-if="menuExtensions && workbook.id" :unit-id="workbook.id" />
  </section>
  </ConfigProvider>
</template>

<style scoped>
.goal-seek-picker { position: absolute; right: 24px; bottom: 56px; z-index: 110; display: flex; align-items: center; gap: 8px; }

.quick-validation-progress { display: flex; align-items: center; gap: 8px; padding: 8px 12px; }
.quick-validation-progress :deep(.ant-progress) { flex: 0 1 180px; min-width: 80px; }
.excel-workbench { position: relative; display: flex; flex: 1; min-width: 0; min-height: 0; flex-direction: column; overflow: hidden; color: v-bind('sheetThemeToken.colorText'); background: v-bind('sheetThemeToken.colorBgContainer'); font-family: v-bind('sheetThemeToken.fontFamily'); font-size: 13px; }
.excel-header { display: flex; flex: 0 0 53px; align-items: center; justify-content: space-between; border-bottom: 1px solid v-bind('sheetThemeToken.colorBorderSecondary'); padding: 0 18px; background: v-bind('sheetThemeToken.colorBgContainer'); }
.document-brand, .header-actions { display: flex; align-items: center; gap: 10px; }
.excel-logo { display: grid; width: 30px; height: 30px; place-items: center; color: v-bind('sheetThemeToken.colorTextLightSolid'); border-radius: 6px; background: v-bind('sheetThemeToken.colorSuccess'); }
.document-title-wrap { display: grid; gap: 1px; }
.document-title { color: v-bind('sheetThemeToken.colorTextHeading'); font-size: 14px; font-weight: 600; line-height: 18px; }
.document-status { color: v-bind('sheetThemeToken.colorTextSecondary'); font-size: 11px; }
.header-actions { gap: 3px; }
.sheet-canvas-layout { display: flex; flex: 1; min-width: 0; min-height: 0; overflow: hidden; }
.sheet-canvas-layout:not(.has-sidebar) :deep(.ant-splitter-bar) { display: none; }
/* Splitter recreates Panel vnodes, so panel layout must target its generated DOM. */
.sheet-canvas-layout :deep(.sheet-canvas-stack) { position: relative; display: flex; height: 100%; min-width: 0; min-height: 0; overflow: hidden; }
.sheet-canvas-layout :deep(.sheet-canvas-stack .spreadsheet-canvas) { flex: 1; }
.sheet-canvas-layout :deep(.sheet-context-panel) { display: flex; height: 100%; min-width: 0; min-height: 0; overflow: hidden; }
.sheet-canvas-layout :deep(.sheet-context-panel .validation-sidebar) { width: 100%; min-width: 0; flex: 1; }
.chart-insert-form { display: flex; flex-direction: column; gap: 14px; padding: 12px 0 4px; }
.chart-insert-form :deep(.ant-form-item) { margin-bottom: 0; }
.chart-insert-error { margin: 8px 0 0; color: v-bind('sheetThemeToken.colorError'); }
.chart-insert-hint { margin: 0; color: v-bind('sheetThemeToken.colorTextSecondary'); font-size: 11px; }
.sheet-find-panel { display: flex; flex: 0 0 auto; flex-direction: column; gap: 5px; box-sizing: border-box; min-width: 0; border-bottom: 1px solid v-bind('sheetThemeToken.colorBorderSecondary'); padding: 6px 12px; color: v-bind('sheetThemeToken.colorTextSecondary'); background: v-bind('sheetThemeToken.colorBgContainer'); }
.find-input-row, .find-options-row { display: flex; min-width: 0; align-items: center; gap: 6px; }
.find-input-row :deep(.ant-input) { width: min(300px, 32vw); min-width: 100px; }
.find-options-row :deep(.ant-input) { width: min(240px, 25vw); min-width: 100px; }
.find-options-row :deep(.ant-select) { min-width: 105px; }
.find-options-row :deep(.ant-form-item) { margin-bottom: 0; }
.find-options-row :deep(.ant-form-item-label) { position: absolute; width: 1px; height: 1px; overflow: hidden; clip-path: inset(50%); }
.find-options-row :deep(.ant-checkbox-wrapper) { flex-shrink: 0; font-size: 12px; }
.search-count { flex-shrink: 0; font-size: 12px; }
@media (max-width: 760px) { .find-options-row { flex-wrap: wrap; } .find-options-row :deep(.ant-input) { flex: 1 1 160px; width: auto; } }
@media (max-width: 600px) { .sheet-find-panel { gap: 6px; padding: 6px; } .find-input-row :deep(.ant-input) { flex: 1; width: auto; } .find-options-row :deep(.ant-select) { flex: 1 1 105px; } .search-count { display: none; } }
</style>
