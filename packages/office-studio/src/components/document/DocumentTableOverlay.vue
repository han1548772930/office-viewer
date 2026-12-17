<script setup lang="ts">
import { DocBlockType, DocColumnType } from '../../domain/document-kinds'
import { documentTableFormatSlots, documentTableSplitContents } from '../../features/document/model/document-table-merge-origin'
import { documentTableCheckboxChecked } from '../../features/document/model/document-table-style'
import { computed, nextTick, onBeforeUnmount, ref, shallowRef, useId, watch } from 'vue'
import { Button, Checkbox, ConfigProvider, Popover, Select, Tooltip, theme } from 'antdv-next'
import { ChevronDown, Grid2X2, GripHorizontal, GripVertical, Merge, PaintBucket, Palette, Plus, Split, Trash2, Type } from 'lucide-vue-next'
import { createDocumentDefaultStyle, type DocumentModel } from '../../domain/model'
import { blockAtPoint, collapsedSelection, findDocumentBlock, marksAtPoint, runText, tableForBlock, type DocumentSelection, type DocumentTableViewSelection } from '../../features/document/model/document-model'
import { documentTableGrid, documentTableMergeState, documentTableWholeRange, type DocumentTableCellRange } from '../../features/document/model/document-table-grid'
import { DOCUMENT_TABLE_DEFAULT_BORDER, documentTableCellBorder, documentTableCellFill, documentTableCellMargin, documentTableRowProperties } from '../../features/document/model/document-table-style'
import { documentTableSelectedTextTargets } from '../../features/document/model/document-table-selection'
import { documentNoteTableCommandState, documentTableCommandState, documentTableSelection } from '../../features/document/commands/table-commands'
import { isDocumentNoteTableCommand, type DocumentTableCommand } from '../../features/document/commands/table-command-types'
import { canFormatDocumentParagraphs, documentNamedParagraphStyleState, orderedNumberingParagraph, type DocumentCommand } from '../../features/document/commands/document-commands'
import { blockHasNumbering } from '../../features/document/model/document-numbering'
import { documentFontSizeFormattingState, documentTextFormattingState } from '../../features/document/services/document-text-formatting'
import { documentClearFormattingState } from '../../features/document/services/document-clear-formatting'
import { resolveDocumentPermission, permissionTargetsForBlock, permissionTargetsForSelection, type DocumentPermissionContext } from '../../features/document/permissions/document-permissions'
import { documentTableDropBands, documentTableParagraphDrop } from '../../features/document/layout/document-table-drop'
import { documentFloatingTablePagePosition } from '../../features/document/layout/document-floating-table'
import type { DocumentLayout, LayoutRect, LayoutTableFragment } from '../../features/document/layout/document-layout-types'
import { documentTableTypedControlRect, documentTableHeaderDrop, documentTableRangeDrop, documentTableDropChangesOrder, documentTableLiveResize, documentTableResizeGuide, type DocumentTableControlInterval, documentTableRowHeaderInsert, documentTableControlSlices, documentTableControlOcclusions, documentTableResizeSegments } from '../../features/document/layout/document-table-controls'
import { DOCUMENT_TABLE_CORNER_OFFSET, DOCUMENT_TABLE_CORNER_SIZE, documentTableAxisSelection, documentTableAxisView, documentTableCanvasPopupAnchor, documentTableFloatingPopupAnchor, documentTableFloatingPosition, documentTableFragmentColumns, documentTableFragmentKey, documentTableFragmentOwnsLastRow, documentTableFragmentRows, documentTableHeaderCanReorder, documentTableHeaderContextContains, documentTableHeaderContextSelection, documentTableHeaderDragStarted, documentTableHeaderHit, documentTableVisibleRect, type DocumentTableDragPointer, type DocumentTableGesturePreview } from '../../features/document/layout/document-table-interaction'
import { sceneOffset, type DocumentViewport } from '../../features/document/rendering/document-scene'
import { officeEmbedClientPoint } from '../../features/embedding/office-embed-client-point'
import { DOCUMENT_MAX_FONT_SIZE } from '../../features/document/model/document-font-size'
import { ribbonFontOptions, type OfficeFontList } from '../../platform/ribbon/ribbon-fonts'
import type { RibbonItem } from '../../platform/ribbon/ribbon-schema'
import type { OfficeTranslator } from '../../i18n/office-i18n'
import RibbonEditableSelect from '../../platform/ribbon/RibbonEditableSelect.vue'
import { documentRibbonFontOptions } from './document-ribbon'
import DocumentColorControl from './DocumentColorControl.vue'
import DocumentTableColorControl from './DocumentTableColorControl.vue'
import DocumentTableFloatingBorderPanel from './DocumentTableFloatingBorderPanel.vue'
import DocumentTableFloatingTextPanel from './DocumentTableFloatingTextPanel.vue'
import type { DocumentTablePanelSurface } from './document-table-panel-viewport'
import DocumentTableMobileToolbar from './DocumentTableMobileToolbar.vue'
import { documentTableDisplayFragments, documentTableSliceSelection, documentTableSliceView, documentTableTouchKey } from '../../features/document/layout/document-table-touch-slice'
import { usesCompactTableTools } from '../../features/document/layout/document-table-touch'
import type { DocumentColorParams } from '../../features/document/services/document-colors'
import { documentTableCellBlocks } from '../../features/document/model/document-table-continuations'

const props = defineProps<{ model: DocumentModel; layout: DocumentLayout; selection: DocumentSelection; viewport: DocumentViewport;
  noteView?: DocumentTableViewSelection; noteOwnerKey?: string; captureNoteGesture?: () => (() => boolean) | undefined;
  permission?: DocumentPermissionContext; hover?: LayoutTableFragment; mobileFocused?: boolean; mobileTableSliceKey?: string; desktopTableSliceKey?: string; floatingToolbar?: boolean; disabled?: boolean; composing?: boolean; storyActive?: boolean;
  commandLocked?: (id: string) => boolean; fontList?: OfficeFontList; locale?: string; translate?: OfficeTranslator }>()
const emit = defineEmits<{ panel: [surface?: DocumentTablePanelSurface]; selection: [selection: DocumentSelection, fragment?: LayoutTableFragment]; command: [command: DocumentCommand, restoreFocus?: boolean, ownerKey?: string]; operation: [id: string, params?: unknown];
  'note-context': [view: DocumentTableViewSelection, event: MouseEvent, fragment: LayoutTableFragment];
  'note-selection': [view: DocumentTableViewSelection, fragment: LayoutTableFragment]; 'note-preview': [view?: DocumentTableViewSelection];
  preview: [preview?: DocumentTableGesturePreview]; 'drag-pointer': [pointer?: DocumentTableDragPointer]; 'control-hover': [fragment: LayoutTableFragment];
  'context-menu': [selection: DocumentSelection, event: MouseEvent, fragment: LayoutTableFragment]; 'delete-preview': [headers?: readonly LayoutRect[]]; focus: []; notify: [message: string] }>()
const { token } = theme.useToken()
const root = ref<HTMLDivElement>()
const floatingElement = ref<HTMLDivElement>()
const floatingPortal = ref<HTMLDivElement>()
const floatingPortalTarget = computed(() => root.value?.ownerDocument.body)
const floatingSize = shallowRef<{ width: number; height: number }>()
const floatingDismissed = ref(false)
const panelOpen = ref(false)
function panelChanged(surface?: DocumentTablePanelSurface) {
  panelOpen.value = !!surface
  emit('panel', surface)
}
const deleteHovered = ref(false)
const overlayId = useId()
const popup = ref<string>()
type FloatingPanel = 'border' | 'text-format'
const floatingPanel = ref<FloatingPanel>()
const floatingPopupKeys = new Set(['text-color', 'highlight', 'background', 'named-style', 'font-family', 'font-size'])
const context = computed(() => props.permission ?? { documentId: props.model.id ?? '', userId: 'local-user' })
const defaultTextColor = computed(() => props.model.defaultStyle?.text.color ?? createDocumentDefaultStyle().text.color)
const structuralView = computed(() => props.noteView ?? props.selection.tableSelection)
const selectionOwner = computed(() => props.storyActive || props.noteView ? undefined : documentTableSelection(props.model, props.selection))
const tableId = computed(() => {
  if (props.storyActive) return
  if (props.noteView) return props.noteView.tableId
  const owner = selectionOwner.value?.blockId
  if (props.mobileFocused || props.selection.tableSelection) return owner
  return props.hover?.tableId ?? owner
})
const selected = computed(() => selectionOwner.value?.blockId === tableId.value ? selectionOwner.value : undefined)
const source = computed(() => { const block = tableId.value ? findDocumentBlock(props.model, tableId.value) : undefined; return block ? tableForBlock(block) : undefined })
const tableGrid = computed(() => source.value ? documentTableGrid(source.value) : undefined)
const offset = computed(() => sceneOffset(props.layout, props.viewport))
const scale = computed(() => props.viewport.zoom / 100)
const overlayStyle = computed(() => ({ '--table-overlay-primary': token.value.colorPrimary, '--table-overlay-background': token.value.colorBgElevated,
  '--table-overlay-border': token.value.colorBorder,
  '--table-header-background': token.value.colorFillTertiary, '--table-header-hover': token.value.colorFillSecondary, '--table-overlay-shadow': token.value.boxShadowSecondary, '--table-overlay-text': token.value.colorText,
  '--table-overlay-active-background': token.value.controlItemBgActive, '--table-overlay-disabled-text': token.value.colorTextDisabled,
  '--table-overlay-disabled-background': token.value.colorBgContainerDisabled }))
const visible = (rectangle: { x: number; y: number; width: number; height: number }) => {
  const k = scale.value, off = offset.value
  return off.x + (rectangle.x + rectangle.width) * k > 0 && off.x + rectangle.x * k < props.viewport.width
    && off.y + (rectangle.y + rectangle.height) * k > 0 && off.y + rectangle.y * k < props.viewport.height
}
const tableSlices = computed(() => {
  const strips = documentTableDisplayFragments(props.layout.tableFragments ?? [],
    props.mobileFocused ? props.mobileTableSliceKey : undefined, structuralView.value)
    .filter(fragment => fragment.tableId === tableId.value)
  return props.mobileFocused ? strips : documentTableControlSlices(strips)
})
const fragments = computed(() => tableSlices.value.filter(fragment => visible(documentTableVisibleRect(fragment))))
const selectedRange = computed<DocumentTableCellRange | undefined>(() => props.noteView?.range ?? (selected.value ? { startRow: selected.value.startRow, endRow: selected.value.endRow,
  startColumn: selected.value.startColumn, endColumn: selected.value.endColumn } : undefined))
const target = computed(() => tableId.value && selectedRange.value ? { tableId: tableId.value, range: selectedRange.value } : undefined)
const mobile = computed(() => usesCompactTableTools(props.viewport.width))
const tableAccessible = computed(() => {
  const id = tableId.value
  if (!id || props.disabled && !props.composing || props.storyActive || !source.value) return false
  const rules = props.model.permissionRules ?? [], targets = permissionTargetsForBlock(props.model, id)
  return resolveDocumentPermission(rules, context.value, 'view', targets).allowed
    && resolveDocumentPermission(rules, context.value, 'edit', targets).allowed
})
const tableEditable = computed(() => !props.disabled && tableAccessible.value)
const floatingAllowed = computed(() => (mobile.value || !!props.floatingToolbar) && tableEditable.value
  && structuralView.value?.tableId === tableId.value)
const floatingAnchor = computed(() => {
  const view = structuralView.value, k = scale.value, origin = offset.value
  if (!floatingAllowed.value || floatingDismissed.value || gesture.value || !view || !target.value
    || !Number.isFinite(k) || k <= 0 || props.viewport.width <= 16 || props.viewport.height <= 16) return undefined
  const activeView = props.noteView ?? { ...view, range: target.value.range, pageAffinity: view.pageAffinity ?? props.selection.focus.pageAffinity }
  const slices = props.desktopTableSliceKey && !props.mobileFocused
    ? tableSlices.value.filter(item => documentTableTouchKey(item) === props.desktopTableSliceKey) : tableSlices.value
  return documentTableCanvasPopupAnchor(slices, activeView, origin, props.viewport, k)
})
// The table's clipped bounds remain valid as its selection scrolls under a
// drawer. Keep the portal mounted while the canvas is resized and revealed.
const keepPanel = computed(() => mobile.value && panelOpen.value && floatingAllowed.value && !floatingDismissed.value
  && !!target.value && !!structuralView.value)
const toolbarStyle = computed(() => {
  const maxWidth = `${Math.max(0, props.viewport.width - 16)}px`
  if (!floatingAnchor.value || !floatingSize.value || keepPanel.value) return { maxWidth, visibility: 'hidden' as const }
  const position = documentTableFloatingPosition(floatingAnchor.value, floatingSize.value, props.viewport)
  return { maxWidth, left: `${position.left}px`, top: `${position.top}px` }
})
watch(floatingElement, (element, _old, cleanup) => {
  floatingSize.value = undefined
  if (!element) return
  const measure = () => {
    if (element === floatingElement.value && element.offsetWidth && element.offsetHeight)
      floatingSize.value = { width: element.offsetWidth, height: element.offsetHeight }
  }
  measure()
  const doc = element.ownerDocument
  const Observer = (doc.defaultView as (Window & typeof globalThis) | null)?.ResizeObserver
  const observer = Observer && new Observer(measure)
  observer?.observe(element)
  const dismissOnOutside = (event: PointerEvent) => {
    if (mobile.value && props.mobileFocused) return
    const path = event.composedPath()
    if (path.includes(element) || floatingPortal.value && path.includes(floatingPortal.value)) return
    if (root.value && floatingAnchor.value) {
      const anchor = documentTableFloatingPopupAnchor(floatingAnchor.value)
      const { x, y } = officeEmbedClientPoint(root.value, event.clientX, event.clientY)
      if (x >= anchor.x && x <= anchor.x + anchor.width && y >= anchor.y && y <= anchor.y + anchor.height) return
    }
    dismissFloating()
  }
  doc.addEventListener('pointerdown', dismissOnOutside, true)
  cleanup(() => { observer?.disconnect(); doc.removeEventListener('pointerdown', dismissOnOutside, true) })
}, { flush: 'post' })
function floatingPopupContainer(trigger?: HTMLElement): HTMLElement {
  return floatingPortal.value ?? trigger?.ownerDocument.body ?? floatingPortalTarget.value ?? document.body
}
function setPopup(key: string, open: boolean) {
  if (open) { floatingPanel.value = undefined; popup.value = key }
  else if (popup.value === key) popup.value = undefined
}
function panelId(panel: FloatingPanel) { return `${overlayId}-table-${panel}` }
function setFloatingPanel(panel: FloatingPanel, open: boolean) {
  if (open) {
    if (!floatingAnchor.value || !(panel === 'border' ? borderPanelAvailable.value : textPanelAvailable.value)) return
    popup.value = undefined
    floatingPanel.value = panel
    const doc = root.value?.ownerDocument
    void nextTick(() => {
      if (floatingPanel.value === panel && floatingAnchor.value)
        doc?.getElementById(panelId(panel))?.querySelector<HTMLElement>('button:not(:disabled), input:not(:disabled)')?.focus({ preventScroll: true })
    })
  } else if (floatingPanel.value === panel) floatingPanel.value = undefined
}
function dismissFloating() {
  floatingDismissed.value = true
  deleteHovered.value = false
  floatingPanel.value = undefined
  if (floatingPopupKeys.has(popup.value ?? '')) popup.value = undefined
}
function at(x: number, y: number, centered = true) {
  return { left: `${offset.value.x + x * scale.value}px`, top: `${offset.value.y + y * scale.value}px`, transform: centered ? 'translate(-50%, -50%)' : undefined }
}
function point(event: Pick<PointerEvent, 'clientX' | 'clientY'>): { x: number; y: number } | undefined {
  const element = root.value
  if (!element || !Number.isFinite(scale.value) || scale.value <= 0 || !Number.isFinite(event.clientX) || !Number.isFinite(event.clientY)) return undefined
  const local = officeEmbedClientPoint(element, event.clientX, event.clientY)
  const x = (local.x - offset.value.x) / scale.value, y = (local.y - offset.value.y) / scale.value
  return Number.isFinite(x) && Number.isFinite(y) ? { x, y } : undefined
}
function state(command: DocumentTableCommand) {
  if (props.disabled || props.storyActive) return { available: false, reason: '请先完成当前输入' }
  if (props.commandLocked?.(command.id)) return { available: false, reason: '此表格命令已禁用' }
  if (props.noteView) return documentNoteTableCommandState(props.model, props.noteView, command, context.value)
  return documentTableCommandState(props.model, props.selection, command, context.value)
}
function commit(command: DocumentCommand, restoreFocus = true) {
  if (props.disabled || props.storyActive || props.commandLocked?.(command.id)) return
  if (props.noteView && !isDocumentNoteTableCommand(command)) return
  if (command.id.startsWith('doc.command.table-') && command.id !== 'doc.command.table-tab') {
    const availability = state(command as DocumentTableCommand)
    if (!availability.available) { if (availability.reason) emit('notify', availability.reason); return }
  }
  popup.value = undefined
  if (restoreFocus) floatingPanel.value = undefined
  emit('command', command, restoreFocus, props.noteOwnerKey)
  if (restoreFocus) emit('focus')
}
function canSelectAxis(selection: DocumentSelection): boolean {
  const rules = props.model.permissionRules
  return tableEditable.value && resolveDocumentPermission(rules ?? [], context.value, 'view', permissionTargetsForSelection(props.model, selection)).allowed
}
function axisSelection(fragment: LayoutTableFragment, kind: 'table' | 'row' | 'column', index: number | undefined, event: MouseEvent) {
  if (props.disabled || props.storyActive) return
  if (props.noteView) {
    if (!tableEditable.value || !props.captureNoteGesture?.()?.()) return
    const view = kind === 'table' ? documentTableSliceView(props.model, fragment)
      : documentTableAxisView(props.model, fragment.tableId, kind, index, fragment.page, event.shiftKey ? props.noteView : undefined)
    if (view) emit('note-selection', view, fragment)
    return
  }
  const selection = kind === 'table' ? documentTableSliceSelection(props.model, fragment, props.selection)
    : documentTableAxisSelection(props.model, fragment.tableId, kind, index, fragment.page, props.selection, event.shiftKey)
  if (!selection || !canSelectAxis(selection)) return
  popup.value = undefined
  emit('selection', selection, fragment)
  emit('focus')
}
function openHeaderContext(fragment: LayoutTableFragment, axis: 'row' | 'column', index: number, event: MouseEvent) {
  const grid = tableGrid.value
  if (gesture.value || props.disabled || props.storyActive || !grid || fragment.tableId !== tableId.value
    || index >= (axis === 'row' ? grid.rowCount : grid.columnCount)) return
  if (props.noteView) {
    if (!tableEditable.value || !props.captureNoteGesture?.()?.()) return
    const view = documentTableHeaderContextContains(props.noteView, fragment.tableId, axis, index) ? props.noteView
      : documentTableAxisView(props.model, fragment.tableId, axis, index, fragment.page)
    popup.value = undefined
    emit('note-context', view, event, fragment)
    return
  }
  const selection = documentTableHeaderContextSelection(props.model, fragment.tableId, axis, index, fragment.page, props.selection)
  if (!canSelectAxis(selection)) return
  popup.value = undefined
  emit('context-menu', selection, event, fragment)
}
function insertionVisible(axis: 'row' | 'column', index: number) {
  const range = props.noteView?.range
  if (!range) return true
  return axis === 'row' ? index >= range.startRow && index <= range.endRow : index >= range.startColumn && index <= range.endColumn
}
function rowCommand(fragment: LayoutTableFragment, row: number, position: 'before' | 'after'): DocumentTableCommand {
  return { id: 'doc.command.table-insert-row', tableId: fragment.tableId, count: 1, row, position, range: props.noteView?.range ?? { startRow: row, endRow: row, startColumn: 0, endColumn: fragment.columnWidths.length - 1 } }
}
function columnCommand(fragment: LayoutTableFragment, column: number, position: 'before' | 'after'): DocumentTableCommand {
  const rows = tableGrid.value!.rowCount
  return { id: 'doc.command.table-insert-column', tableId: fragment.tableId, count: 1, column, position, range: props.noteView?.range ?? { startRow: 0, endRow: rows - 1, startColumn: column, endColumn: column } }
}
function prepareGesture(kind: MutationGesture['kind'], fragment: LayoutTableFragment, index?: number) {
  const block = findDocumentBlock(props.model, fragment.tableId), table = block && tableForBlock(block)
  if (!table) return undefined
  const grid = documentTableGrid(table), axis = kind === 'row-move' ? 'row' : kind === 'column-move' ? 'column' : 'table'
  if (index !== undefined && (!Number.isSafeInteger(index) || index < 0
    || (kind === 'row-size' || kind === 'row-move') && index >= grid.rowCount
    || (kind === 'column-size' || kind === 'column-move') && index >= grid.columnCount)) return undefined
  const selectedAxis = props.noteView ? undefined : documentTableAxisSelection(props.model, fragment.tableId, axis, index, fragment.page, props.selection)
  const existing = structuralView.value
  const keepSelection = existing?.tableId === fragment.tableId && index !== undefined
    && (kind === 'row-move' && existing.kind === 'row' && index >= existing.range.startRow && index <= existing.range.endRow
      || kind === 'column-move' && existing.kind === 'column' && index >= existing.range.startColumn && index <= existing.range.endColumn)
  if (props.noteView && (kind === 'table-move' || (kind === 'row-move' || kind === 'column-move') && !keepSelection)) return
  const range = props.noteView ? { ...props.noteView.range } : keepSelection ? { ...existing!.range }
    : selectedAxis?.tableSelection?.range ?? documentTableWholeRange(grid)
  const row = fragment.rows.find(row => row.row === index)
  const size = kind === 'row-size' ? row && Math.max(1, (row.contentHeight ?? row.height) - (row.resizeInset ?? 0)) : kind === 'column-size' ? fragment.columnWidths[index!] : undefined
  const target = { tableId: fragment.tableId, range }
  const probe: DocumentTableCommand = kind === 'row-size' ? { id: 'doc.command.table-resize-row', ...target, row: index, height: size! }
    : kind === 'column-size' ? { id: 'doc.command.table-resize-column', ...target, column: index, width: size!, widths: [...fragment.columnWidths] }
    : kind === 'row-move' ? { id: 'doc.command.table-move-rows', ...target, fromRow: range.startRow, count: range.endRow - range.startRow + 1, toRow: range.startRow, position: 'before' }
    : kind === 'column-move' ? { id: 'doc.command.table-move-columns', ...target, fromColumn: range.startColumn, count: range.endColumn - range.startColumn + 1, toColumn: range.startColumn, position: 'before' }
    : { id: 'doc.command.table-move', ...target, deltaX: 0, deltaY: 0 }
  return { range, size, probe, selection: selectedAxis && { ...selectedAxis, tableSelection: { ...selectedAxis.tableSelection!, range } } }
}
function canGesture(kind: MutationGesture['kind'], fragment: LayoutTableFragment, index?: number): boolean {
  const prepared = prepareGesture(kind, fragment, index)
  return !!prepared && state(prepared.probe).available
}
const dropBands = computed(() => documentTableDropBands(props.layout))
const controls = computed(() => {
  const grid = tableGrid.value, zoom = scale.value
  if (props.mobileFocused || !tableAccessible.value || !grid || !(zoom > 0)) return []
  return fragments.value.map(fragment => {
    const rect = documentTableVisibleRect(fragment), resize = documentTableResizeSegments(fragment, grid)
    const occlusions = documentTableControlOcclusions(props.layout, fragment, zoom)
    const physicalRows = documentTableFragmentRows(fragment)
    const rows = physicalRows.filter(row => visible({ x: rect.x - 40 / zoom,
      y: row.visibleTop, width: 48 / zoom, height: row.visibleBottom - row.visibleTop })).map(row => ({ ...row,
      headers: occlusions.header('row', row.visibleTop, row.visibleBottom),
      showBefore: row === physicalRows[0] && row.y >= rect.y && occlusions.insert('row', row.y),
      showAfter: occlusions.insert('row', row.y + row.height),
      seams: row.ownsBottom ? resize.row(row.row) : [],
      insertBefore: rowCommand(fragment, row.row, 'before'), insertAfter: rowCommand(fragment, row.row, 'after'),
      ownsTableEnd: documentTableFragmentOwnsLastRow(fragment, row, grid.rowCount) }))
    const columns = documentTableFragmentColumns(fragment).filter(column => column.start < rect.x + rect.width
      && column.end > rect.x && visible({ x: column.start, y: rect.y - 32 / zoom, width: column.width, height: 40 / zoom }))
      .map(column => ({ ...column, midpoint: (Math.max(rect.x, column.start) + Math.min(rect.x + rect.width, column.end)) / 2,
        headers: occlusions.header('column', Math.max(rect.x, column.start), Math.min(rect.x + rect.width, column.end)),
        beforeDot: column.column === 0 ? occlusions.insertBox('column', column.start) : undefined,
        afterDot: occlusions.insertBox('column', column.end),
        seams: column.end <= rect.x + rect.width ? resize.column(column.column) : [],
        seamWidth: column.column === grid.columnCount - 1 ? 12 : 6,
        insertBefore: columnCommand(fragment, column.column, 'before'), insertAfter: columnCommand(fragment, column.column, 'after') }))
    return { fragment, key: documentTableFragmentKey(fragment), rect, rows, columns }
  })
})

interface PointerGesture {
  source: DocumentModel; permission: DocumentPermissionContext; fragment: LayoutTableFragment;
  pointerId: number; element: HTMLElement; noteCurrent?: () => boolean;
}
interface MutationGesture extends PointerGesture {
  kind: 'row-size' | 'column-size' | 'table-move' | 'row-move' | 'column-move';
  start: { x: number; y: number }; range: DocumentTableCellRange; index?: number; size?: number; headerAxis?: 'row' | 'column';
  command?: DocumentTableCommand; moved: boolean; reason?: string; seam?: DocumentTableControlInterval
}
interface HeaderSelectionGesture extends PointerGesture {
  kind: 'header-selection'; axis: 'row' | 'column'; baseline: DocumentSelection; index: number; page: number;
}
interface NoteHeaderGesture extends PointerGesture {
  kind: 'note-header'; axis: 'row' | 'column'; baseline: DocumentTableViewSelection; view: DocumentTableViewSelection; index: number
}
type Gesture = MutationGesture | HeaderSelectionGesture | NoteHeaderGesture
const gesture = shallowRef<Gesture>()

const resizeHover = shallowRef<DocumentTableControlInterval>()
let resizeTimer: ReturnType<typeof setTimeout> | undefined
watch(resizeHover, seam => {
  if (gesture.value) return
  if (seam) {
    for (const { fragment, rows, columns } of controls.value) {
      const row = rows.find(item => item.seams.includes(seam))
      const column = row ? undefined : columns.find(item => item.seams.includes(seam))
      if (!row && !column) continue
      const guide = documentTableResizeGuide(fragment, row ? 'row' : 'column', row ? row.visibleBottom : column!.end, seam)
      if (guide) { emit('preview', { guide, resize: 'hover', available: true }); return }
    }
  }
  emit('preview', undefined)
}, { flush: 'sync' })
function clearResizeHover() {
  if (resizeTimer !== undefined) clearTimeout(resizeTimer)
  resizeTimer = undefined
  resizeHover.value = undefined
}
function scheduleResizeHover(seam: DocumentTableControlInterval, event: PointerEvent) {
  clearResizeHover()
  if (gesture.value || event.pointerType === 'touch' || props.disabled) return
  resizeTimer = setTimeout(() => {
    resizeTimer = undefined
    if (!gesture.value && !props.disabled) resizeHover.value = seam
  }, 100)
}
watch([controls, () => props.disabled, () => props.storyActive], clearResizeHover)

function capturePointer(event: PointerEvent): HTMLElement | undefined {
  const element = root.value
  if (!element) return undefined
  try { element.setPointerCapture(event.pointerId) } catch { return undefined }
  element.ownerDocument.defaultView?.addEventListener('blur', cancelInteraction)
  element.ownerDocument.addEventListener('keydown', escape, true)
  return element
}

function startRowHeader(fragment: LayoutTableFragment, row: number, segment: { start: number; end: number }, event: PointerEvent) {
  if (gesture.value || event.button !== 0 || props.disabled || props.storyActive) return
  const location = point(event)
  if (!props.noteView && location && documentTableRowHeaderInsert(segment, location.y, scale.value)) {
    event.preventDefault()
    commit(rowCommand(fragment, row, 'after'))
    return
  }
  startHeaderGesture(fragment, 'row', row, event)
}
function columnDotStyle(box: LayoutRect, edge: number, table: LayoutRect) {
  return { ...at(box.x, box.y, false), width: `${box.width * scale.value}px`,
    '--dot-center': `${(edge - box.x) * scale.value}px`, '--guide-length': `${table.height * scale.value}px` }
}
function startHeaderGesture(fragment: LayoutTableFragment, axis: 'row' | 'column', index: number, event: PointerEvent) {
  if (gesture.value || event.button !== 0 || props.disabled || props.storyActive) return
  if (props.noteView) {
    const noteCurrent = props.captureNoteGesture?.()
    if (!tableEditable.value || !noteCurrent || !noteCurrent() || event.isPrimary === false) return
    const kind = axis === 'row' ? 'row-move' : 'column-move'
    if (!event.shiftKey && documentTableHeaderCanReorder(props.noteView, fragment.tableId, axis, index) && canGesture(kind, fragment, index)) {
      startGesture(kind, fragment, index, event, axis)
      return
    }
    const previous = event.shiftKey && props.noteView.kind === axis ? props.noteView : undefined
    const view = documentTableAxisView(props.model, fragment.tableId, axis, index, fragment.page, previous)
    const element = capturePointer(event)
    if (!element) { axisSelection(fragment, axis, index, event); return }
    event.preventDefault(); event.stopPropagation(); clearResizeHover()
    gesture.value = { kind: 'note-header', axis, source: props.model, permission: context.value, fragment,
      pointerId: event.pointerId, element, index, view, baseline: previous ?? view, noteCurrent }
    emit('note-preview', view)
    return
  }
  const selectedHeader = documentTableAxisSelection(props.model, fragment.tableId, axis, index, fragment.page, props.selection, event.shiftKey)
  if (!canSelectAxis(selectedHeader)) return
  const kind = axis === 'row' ? 'row-move' : 'column-move'
  if (!event.shiftKey && documentTableHeaderCanReorder(props.selection.tableSelection, fragment.tableId, axis, index) && canGesture(kind, fragment, index)) {
    startGesture(kind, fragment, index, event, axis)
    return
  }
  const element = capturePointer(event)
  if (!element) { axisSelection(fragment, axis, index, event); return }
  event.preventDefault(); event.stopPropagation()
  popup.value = undefined
  const baseline = event.shiftKey && props.selection.tableSelection?.tableId === fragment.tableId && props.selection.tableSelection.kind === axis
    ? props.selection : selectedHeader
  gesture.value = { kind: 'header-selection', axis, source: props.model, permission: context.value, fragment, pointerId: event.pointerId, element,
    index, page: fragment.page, baseline }
  emit('selection', selectedHeader, fragment)
}

function startGesture(kind: MutationGesture['kind'], fragment: LayoutTableFragment, index: number | undefined, event: PointerEvent, headerAxis?: 'row' | 'column', seam?: DocumentTableControlInterval) {
  if (gesture.value || event.button !== 0 || event.isPrimary === false || props.disabled || props.storyActive) return
  const start = point(event), prepared = prepareGesture(kind, fragment, index)
  if (!start || !prepared) return
  event.preventDefault(); event.stopPropagation()
  const source = props.model, { range, size, selection, probe } = prepared
  const availability = state(probe)
  // A locked move command still permits a short press to select the table.
  if (kind === 'table-move') {
    const slice = documentTableSliceSelection(props.model, fragment, props.selection)
    if (!slice || !canSelectAxis(slice)) return
  }
  if (kind !== 'table-move' && !availability.available) { if (availability.reason) emit('notify', availability.reason); return }
  popup.value = undefined
  const noteCurrent = props.noteView && props.captureNoteGesture?.()
  if (props.noteView && !noteCurrent?.()) return
  if (selection && !headerAxis && (kind === 'row-move' || kind === 'column-move')) emit('selection', selection, fragment)
  if (source !== props.model) return
  const element = capturePointer(event)
  if (!element) return
  clearResizeHover()
  gesture.value = { kind, source, seam, noteCurrent, permission: context.value, fragment, index, size, range, pointerId: event.pointerId, element, start, moved: false, headerAxis }
  // Suppress the selection as soon as the pointer is captured, before the
  // movement threshold. A resize also draws its pressed segment immediately.
  if (kind === 'row-size' || kind === 'column-size') continueGesture(event)
  else emit('preview', { available: true })
  if (!headerAxis && kind !== 'table-move' && gesture.value) emit('drag-pointer', event)
}
function moveGesture(event: PointerEvent) {
  if (!gesture.value || gesture.value.pointerId !== event.pointerId) return
  event.preventDefault(); event.stopPropagation()
  if (event.type === 'pointermove' && event.pointerType === 'mouse' && (event.buttons & 1) === 0) {
    cancelGesture()
    return
  }
  continueGesture(event)
  const current = gesture.value
  if (event.type === 'pointermove' && current && (current.kind === 'header-selection' || current.kind === 'note-header' || current.moved || !current.headerAxis && current.kind !== 'table-move')) emit('drag-pointer', event)
}
function continueGesture(event: DocumentTableDragPointer) {
  const drag = gesture.value, position = point(event)
  if (!drag || drag.pointerId !== event.pointerId) return
  if (!position || drag.source !== props.model || drag.permission !== context.value || !tableEditable.value) { cancelGesture(); return }
  if (drag.noteCurrent && !drag.noteCurrent() || !!props.noteView !== !!drag.noteCurrent) { cancelGesture(); return }
  if (drag.kind === 'note-header') {
    const active = fragments.value.find(item => documentTableFragmentKey(item) === documentTableFragmentKey(drag.fragment))
    if (!active) { cancelGesture(); return }
    const hit = documentTableHeaderHit([active], drag.axis, position.x, position.y)
    if (hit && hit.index !== drag.index) {
      const view = documentTableAxisView(props.model, active.tableId, drag.axis, hit.index, active.page, drag.baseline)
      gesture.value = { ...drag, index: hit.index, view }
      emit('note-preview', view)
    }
    return
  }
  if (drag.kind === 'header-selection') {
    const active = fragments.value.find(item => documentTableFragmentKey(item) === documentTableFragmentKey(drag.fragment))
    const hit = active && documentTableHeaderHit([active], drag.axis, position.x, position.y)
    if (hit && (hit.index !== drag.index || hit.fragment.page !== drag.page)) {
      const selection = documentTableAxisSelection(props.model, drag.fragment.tableId, drag.axis, hit.index, hit.fragment.page, drag.baseline, true)
      if (!canSelectAxis(selection)) return
      gesture.value = { ...drag, index: hit.index, page: hit.fragment.page }
      emit('selection', selection, hit.fragment)
    }
    return
  }
  if (drag.headerAxis) {
    if (!documentTableHeaderCanReorder(structuralView.value, drag.fragment.tableId, drag.headerAxis, drag.index!)) { cancelGesture(); return }
    if (!drag.moved && !documentTableHeaderDragStarted(drag.start, position)) return
  }
  if (drag.kind === 'table-move' && !drag.moved && !documentTableHeaderDragStarted(drag.start, position)) return
  const dx = position.x - drag.start.x, dy = position.y - drag.start.y, table = tableForBlock(findDocumentBlock(props.model, drag.fragment.tableId)!)!
  let command: DocumentTableCommand | undefined, preview: DocumentTableGesturePreview = { available: false }
  const target = { tableId: drag.fragment.tableId, range: drag.range }, fragment = drag.fragment
  if (drag.kind === 'row-size' || drag.kind === 'column-size') {
    const axis = drag.kind === 'row-size' ? 'row' : 'column'
    const key = documentTableTouchKey(fragment)
    const current = tableSlices.value.find(item => documentTableTouchKey(item) === key)
    const live = current && documentTableLiveResize(fragment, current, axis, drag.index!, drag.seam)
    if (!current || !live) { cancelGesture(); return }
    const size = Math.max(1, drag.size! + (axis === 'row' ? dy : dx))
    if (axis === 'row') {
      const properties = documentTableRowProperties(table, drag.index!)
      command = { id: 'doc.command.table-resize-row', ...target, row: drag.index, height: size,
        heightRule: properties.heightRule === 'auto' ? 'atLeast' : properties.heightRule, allowSplit: properties.allowSplit }
    } else {
      command = { id: 'doc.command.table-resize-column', ...target, column: drag.index, width: size, widths: [...current.columnWidths] }
    }
    preview.resize = 'active'
    preview.guide = documentTableResizeGuide(current, axis, live.edge + size - drag.size!, live.segment)
  } else if (drag.kind === 'table-move') {
    preview.tableMove = true
    preview.rectangle = { x: fragment.x + dx, y: fragment.y + dy, width: fragment.width, height: fragment.height }
    if ((event.ctrlKey || event.metaKey) && !dx && !dy) { gesture.value = { ...drag, command: undefined, reason: undefined }; emit('preview', { available: true }); return }
    if (event.ctrlKey || event.metaKey) command = { id: 'doc.command.table-move', ...target, deltaX: dx, deltaY: dy,
      pagePosition: source.value?.style?.positioning ? documentFloatingTablePagePosition(props.layout, drag.fragment.tableId) : undefined }
    else {
      const drop = documentTableParagraphDrop(props.layout, dropBands.value, fragment, position)
      if (drop) {
        command = { id: 'doc.command.table-move', ...target, targetBlockId: drop.targetBlockId, position: drop.position }
        preview = { tableMove: true, guide: drop.guide, available: false }
      }
    }
  } else {
    const axis = drag.kind === 'row-move' ? 'row' : 'column'
    const active = drag.headerAxis && fragments.value.find(item => documentTableFragmentKey(item) === documentTableFragmentKey(fragment))
    const localDrop = active && documentTableHeaderDrop(active, axis, position)
    const drop = localDrop || documentTableRangeDrop(tableSlices.value, fragment, axis, position)
    if (drop) {
      const start = axis === 'row' ? drag.range.startRow : drag.range.startColumn
      const end = axis === 'row' ? drag.range.endRow : drag.range.endColumn
      preview.guide = drop.guide
      preview.axisMove = true
      if (documentTableDropChangesOrder(start, end, drop)) {
        const side = drop.before ? 'before' : 'after'
        command = axis === 'row'
          ? { id: 'doc.command.table-move-rows', ...target, fromRow: start, count: end - start + 1, toRow: drop.index, position: side }
          : { id: 'doc.command.table-move-columns', ...target, fromColumn: start, count: end - start + 1, toColumn: drop.index, position: side }
      }
    }
  }
  const availability = command ? state(command) : { available: !!preview.guide,
    reason: drag.kind === 'table-move' ? '请拖到表格外的段落，或按 Ctrl 拖动调整表格偏移' : undefined }
  preview.available = availability.available
  const moved = command?.id === 'doc.command.table-resize-row' ? command.height !== drag.size
    : command?.id === 'doc.command.table-resize-column' ? command.width !== drag.size
      : drag.kind === 'table-move' || !!drag.headerAxis || drag.moved || Math.hypot(dx, dy) * scale.value > 3
  gesture.value = { ...drag, command, moved, reason: availability.reason }
  emit('preview', preview)
}
function endGesture(event: PointerEvent) {
  const drag = gesture.value
  if (!drag || drag.pointerId !== event.pointerId) return
  if (event.type === 'pointerup') moveGesture(event)
  const current = gesture.value
  cancelGesture()
  if (!current || current.source !== props.model || current.permission !== context.value || !tableEditable.value) return
  if (current.noteCurrent && !current.noteCurrent()) return
  if (current.kind === 'note-header') {
    if (event.type === 'pointerup') emit('note-selection', current.view, current.fragment)
    return
  }
  if (event.type === 'pointerup' && current.kind === 'table-move' && !current.moved) {
    axisSelection(current.fragment, 'table', undefined, event)
    return
  }
  if (event.type === 'pointerup' && current.kind !== 'header-selection' && current.moved) {
    if (current.command && state(current.command).available) { commit(current.command); return }
    else if (current.reason) emit('notify', current.reason)
  }
  emit('focus')
}
function cancelGesture() {
  const current = gesture.value
  gesture.value = undefined
  if (current?.kind === 'note-header') emit('note-preview', undefined)
  current?.element.ownerDocument.defaultView?.removeEventListener('blur', cancelInteraction)
  current?.element.ownerDocument.removeEventListener('keydown', escape, true)
  if (current?.element.hasPointerCapture(current.pointerId)) current.element.releasePointerCapture(current.pointerId)
  emit('preview', undefined)
  emit('drag-pointer', undefined)
}

function lostPointerCapture(event: PointerEvent) {
  if (gesture.value?.pointerId === event.pointerId) cancelGesture()
}
function cancelInteraction() {
  clearResizeHover()
  cancelGesture()
  popup.value = undefined
  floatingPanel.value = undefined
  deleteHovered.value = false
}
function escape(event: KeyboardEvent) {
  if (event.defaultPrevented || event.key !== 'Escape' || event.isComposing || event.keyCode === 229) return
  const path = event.composedPath()
  const floatingFocus = floatingElement.value && path.includes(floatingElement.value) || floatingPortal.value && path.includes(floatingPortal.value)
  if (mobile.value && floatingFocus && !gesture.value) return
  const panel = floatingPanel.value
  if (panel && floatingFocus && !gesture.value) {
    event.preventDefault(); event.stopPropagation()
    setFloatingPanel(panel, false)
    root.value?.ownerDocument.getElementById(`${panelId(panel)}-trigger`)?.focus({ preventScroll: true })
    return
  }
  if (gesture.value || popup.value || floatingFocus) {
    event.preventDefault(); event.stopPropagation()
    if (!popup.value && floatingFocus) dismissFloating()
    cancelInteraction(); emit('focus')
  }
}
watch(() => props.noteView, cancelInteraction)
watch(() => props.model, () => { cancelGesture(); popup.value = undefined; deleteHovered.value = false })
watch([() => JSON.stringify(props.permission), () => props.disabled, () => props.storyActive, () => props.viewport.zoom], cancelInteraction)
watch([mobile, () => props.mobileFocused, () => props.mobileTableSliceKey, () => props.model.id, () => context.value.userId, () => tableId.value, () => JSON.stringify(selectedRange.value), () => structuralView.value?.kind,
  () => structuralView.value?.pageAffinity, () => props.desktopTableSliceKey, () => props.floatingToolbar], () => {
  floatingDismissed.value = false
  deleteHovered.value = false
  popup.value = undefined
  floatingPanel.value = undefined
})
watch(() => !!floatingAnchor.value, visible => {
  if (visible) return
  floatingPanel.value = undefined
  if (floatingPopupKeys.has(popup.value ?? '')) popup.value = undefined
})
watch(tableEditable, editable => { if (!editable) cancelInteraction() })
onBeforeUnmount(cancelInteraction)
defineExpose({ cancelGesture, cancelInteraction, continueGesture })

const checklistControls = computed(() => props.layout.lines.filter(line => line.checklist && visible(line)).flatMap(line => {
  const rectangle = { x: line.x - 23, y: line.y + (line.height - 16) / 2, width: 16, height: 16 }
  const clip = line.clip && documentTableVisibleRect({ ...rectangle, clip: line.clip })
  if (clip && (clip.width < 16 || clip.height < 16)) return []
  const selection = collapsedSelection({ ...line.target, offset: 0, pageAffinity: line.page })
  const block = blockAtPoint(props.model, selection.focus)
  if (!block || block.id !== line.checklist!.blockId || block.type !== DocBlockType.Checklist) return []
  const allowed = !props.disabled && !props.storyActive && resolveDocumentPermission(props.model.permissionRules ?? [], context.value, 'edit', permissionTargetsForSelection(props.model, selection)).allowed
    && documentTextFormattingState(props.model, selection, context.value).available
  return [{ key: `${line.checklist!.blockId}:${line.page}:${line.y}`, rectangle, line, selection,
    checked: block.checklist?.checked === true, disabled: !allowed }]
}))
function toggleChecklist(control: typeof checklistControls.value[number]) {
  if (control.disabled) return
  const source = props.model, block = blockAtPoint(source, control.selection.focus)
  if (!block || block.id !== control.line.checklist?.blockId || block.type !== DocBlockType.Checklist) return
  emit('selection', control.selection)
  if (source === props.model) commit({ id: 'doc.command.toggle-checklist-item', blockId: block.id })
}
const typedControls = computed(() => {
  const grid = tableGrid.value, table = source.value, id = tableId.value, zoom = scale.value
  if (props.noteView || !grid || !table || !id || !tableEditable.value || zoom <= 0) return []
  const viewport = { x: -offset.value.x / zoom, y: -offset.value.y / zoom,
    width: props.viewport.width / zoom, height: props.viewport.height / zoom }
  let occupied: Set<string> | undefined
  return props.layout.cells.flatMap(cell => {
    if (cell.tableId !== id || !cell.cellId || cell.row === undefined || cell.columnIndex === undefined) return []
    const owner = grid.cellAt(cell.row, cell.columnIndex)
    if (!owner || owner.cell.id !== cell.cellId || owner.row !== cell.row || owner.column !== cell.columnIndex) return []
    const config = table.columnTypes?.[owner.column]
    if (!config || config.type !== DocColumnType.Checkbox && config.type !== DocColumnType.Dropdown) return []
    if (owner.row < Math.max(table.headerRowCount ?? 0, table.titleRow ? 1 : 0)) return []
    const rectangle = documentTableTypedControlRect(cell, cell.contentMargin ?? documentTableCellMargin(table, owner.cell, owner.row), config.type,
      zoom, viewport, fragments.value)
    if (!rectangle) return []
    const blocks = owner.cell.mergeOrigin
      ? documentTableSplitContents(grid, owner, occupied ??= new Set(grid.anchors.map(item => item.cell.id)))?.[0]?.blocks
      : documentTableCellBlocks(owner.cell)
    const block = blocks?.[0]
    if (!block || blocks?.length !== 1 || ['table', 'image', 'divider', 'pageBreak', 'columnBreak', 'sectionBreak'].includes(block.type)) return []
    if (!resolveDocumentPermission(props.model.permissionRules ?? [], context.value, 'view', permissionTargetsForBlock(props.model, block.id)).allowed) return []
    const text = runText(block.runs)
    const range = { startRow: owner.row, endRow: owner.row + owner.rowSpan - 1, startColumn: owner.column, endColumn: owner.column + owner.colSpan - 1 }
    const options = config.dropdownOptions ?? [], option = options.find(option => option.id === owner.cell.style.selectedDropdownOptionId && option.label === text)
      ?? (options.filter(option => option.label === text).length === 1 ? options.find(option => option.label === text) : undefined)
    const choiceOptions = options.map(option => ({ value: option.id, label: option.label, style: option.color ? { color: option.color } : undefined,
      disabled: !state({ id: 'doc.command.table-set-cell-text', tableId: tableId.value!, range, row: owner.row, column: owner.column, text: option.label, optionId: option.id }).available }))
    return [{ key: `typed:${id}:${cell.cellId}:${cell.page}:${cell.x}:${cell.y}`, cell, rectangle, text, config, range, option, choiceOptions,
      checked: documentTableCheckboxChecked(text), command: { id: 'doc.command.table-set-cell-text', tableId: tableId.value!, range, row: owner.row, column: owner.column, text } as DocumentTableCommand }]
  })
})
watch(typedControls, controls => {
  const key = popup.value
  if (key?.startsWith('typed:') && !controls.some(control => control.key === key && control.config.type === DocColumnType.Dropdown
    && control.choiceOptions.some(option => !option.disabled))) popup.value = undefined
})
function typedValue(control: typeof typedControls.value[number], value: unknown) {
  if (props.disabled || !typedControls.value.includes(control)) return
  const option = control.config.type === DocColumnType.Dropdown && typeof value === 'string' ? control.config.dropdownOptions?.find(option => option.id === value) : undefined
  if (control.config.type === DocColumnType.Dropdown && !option) return
  if (control.config.type === DocColumnType.Checkbox && typeof value !== 'boolean') return
  commit({ id: 'doc.command.table-set-cell-text', tableId: control.cell.tableId, range: control.range, row: control.cell.row!, column: control.cell.columnIndex!,
    text: option ? option.label : String(value), ...(option ? { optionId: option.id } : {}) })
}
const firstTextPoint = computed(() => {
  if (props.noteView) return undefined
  const view = props.selection.tableSelection
  if (!view || !selectedRange.value) return undefined
  const first = documentTableSelectedTextTargets(props.model, view, 'top-left')[0]
  if (!first) return undefined
  const point = { ...first, offset: 0 }
  if (!resolveDocumentPermission(props.model.permissionRules ?? [], context.value, 'view', permissionTargetsForSelection(props.model, collapsedSelection(point))).allowed) return undefined
  return point
})
const marks = computed(() => firstTextPoint.value ? marksAtPoint(props.model, { ...firstTextPoint.value, offset: 1 }) : {})
const firstParagraph = computed(() => firstTextPoint.value ? blockAtPoint(props.model, firstTextPoint.value) : undefined)
const namedStyleAvailable = computed(() => !props.disabled && !!firstParagraph.value && !props.commandLocked?.('doc.command.set-paragraph-named-style')
  && documentNamedParagraphStyleState(props.model, props.selection, context.value, 'top-left').available)
const listStyleAvailable = computed(() => !props.disabled && !!firstParagraph.value && !props.commandLocked?.('doc.command.set-block-type')
  && canFormatDocumentParagraphs(props.model, props.selection, context.value, 'top-left'))
const textState = computed(() => !props.disabled && selected.value && !props.commandLocked?.('doc.command.format-text')
  ? documentTextFormattingState(props.model, props.selection, context.value) : { available: false })
const fontSizeAvailable = computed(() => textState.value.available && documentFontSizeFormattingState(props.model, props.selection, context.value).available)
const fontFamilyItem = computed<RibbonItem>(() => ({ id: 'table-font-family', type: 'select', edit: { kind: 'font' },
  title: props.translate?.('doc.items.doc-font-family', '字体') ?? '字体', value: marks.value.fontFamily, disabled: !textState.value.available,
  options: ribbonFontOptions(marks.value.fontFamily, props.fontList) }))
const fontSizeItem = computed<RibbonItem>(() => ({ id: 'table-font-size', type: 'select', edit: { kind: 'number', min: 1, max: DOCUMENT_MAX_FONT_SIZE },
  title: props.translate?.('doc.items.doc-font-size', '字号') ?? '字号', value: marks.value.fontSize, disabled: !fontSizeAvailable.value,
  options: documentRibbonFontOptions(props.locale) }))
function setTableFontFamily(value: string | number, restoreFocus = true) {
  if (textState.value.available && typeof value === 'string' && value.trim()) commit({ id: 'doc.command.format-text', patch: { fontFamily: value } }, restoreFocus)
}
function setTableFontSize(value: string | number, restoreFocus = true) {
  if (fontSizeAvailable.value && typeof value === 'number' && Number.isFinite(value) && value >= 1 && value <= DOCUMENT_MAX_FONT_SIZE)
    commit({ id: 'doc.command.format-text', patch: { fontSize: Math.floor((value + 0.4) * 2) / 2 } }, restoreFocus)
}
const resetState = computed(() => !props.disabled && selected.value && !props.commandLocked?.('doc.command.clear-formatting')
  ? documentClearFormattingState(props.model, props.selection, context.value) : { available: false })
const quickMerge = computed(() => {
  if (!target.value) return undefined
  const merge = props.noteView && tableGrid.value ? documentTableMergeState(tableGrid.value, target.value.range) : selected.value
  if (merge?.canUnmergeCells) return { title: '拆分单元格', icon: Split,
    command: { id: 'doc.command.table-unmerge-cells', ...target.value } satisfies DocumentTableCommand }
  if (merge?.canMergeCells) return { title: '合并单元格', icon: Merge,
    command: { id: 'doc.command.table-merge-cells', ...target.value } satisfies DocumentTableCommand }
})
const quickDelete = computed(() => {
  if (!target.value) return undefined
  const kind = structuralView.value?.kind
  if (kind === 'row') return { title: '删除行', command: { id: 'doc.command.table-delete-rows', ...target.value } satisfies DocumentTableCommand }
  if (kind === 'column') return { title: '删除列', command: { id: 'doc.command.table-delete-columns', ...target.value } satisfies DocumentTableCommand }
})
const quickDeleteEnabled = computed(() => !!quickDelete.value && state(quickDelete.value.command).available)
const deleteAxis = computed(() => {
  const kind = structuralView.value?.kind
  return deleteHovered.value && floatingAnchor.value && quickDeleteEnabled.value && (kind === 'row' || kind === 'column') ? kind : undefined
})
function deleteHeaderActive(axis: 'row' | 'column', index: number): boolean {
  return deleteAxis.value === axis && selectedHeader(axis, index)
}
function selectedHeader(axis: 'row' | 'column', index: number): boolean {
  const range = selectedRange.value
  if (structuralView.value?.kind !== axis || !range) return false
  return axis === 'row' ? index >= range.startRow && index <= range.endRow : index >= range.startColumn && index <= range.endColumn
}
const deleteHeaders = computed(() => {
  const axis = deleteAxis.value
  if (!axis) return undefined
  const size = 10 / scale.value
  return axis === 'row'
    ? controls.value.flatMap(control => control.rows.filter(row => deleteHeaderActive('row', row.row))
      .flatMap(row => row.headers.map(({ start, end }): LayoutRect => ({
        x: control.rect.x - size, y: start, width: size, height: end - start }))))
    : controls.value.flatMap(control => control.columns.filter(column => deleteHeaderActive('column', column.column))
      .flatMap(column => column.headers.map(({ start, end }): LayoutRect => ({
        x: start, y: control.rect.y - size, width: end - start, height: size }))))
})
watch(deleteHeaders, headers => emit('delete-preview', headers))
watch(quickDeleteEnabled, enabled => { if (!enabled) deleteHovered.value = false })
const selectedOwner = computed(() => {
  const grid = tableGrid.value, range = selectedRange.value
  if (!grid || !range) return
  return documentTableFormatSlots(grid, [], range).cellAt(range.startRow, range.startColumn)
})
const border = computed(() => {
  const grid = tableGrid.value, owner = selectedOwner.value
  if (!grid || !owner) return undefined
  const side = (['top', 'right', 'bottom', 'left'] as const).find(side => owner.cell.style.borders?.[side]) ?? 'top'
  return documentTableCellBorder(grid, owner, side)
})
const background = computed(() => source.value && selectedOwner.value ? documentTableCellFill(source.value, selectedOwner.value.cell) : undefined)
const vertical = computed(() => selectedOwner.value?.cell.style.verticalAlign ?? 'top')
const borderPanelAvailable = computed(() => {
  if (mobile.value || !floatingAllowed.value || !target.value) return false
  const style = border.value ?? DOCUMENT_TABLE_DEFAULT_BORDER
  const commands: DocumentTableCommand[] = [
    { id: 'doc.command.table-set-border', ...target.value, preset: 'all', replacePreset: true },
    { id: 'doc.command.table-set-border-color', ...target.value, color: style.color },
    { id: 'doc.command.table-set-border-width', ...target.value, width: style.width },
    { id: 'doc.command.table-set-border-style', ...target.value, style: style.style },
  ]
  return commands.some(command => state(command).available)
})
const textPanelAvailable = computed(() => !mobile.value && floatingAllowed.value && !!target.value && (textState.value.available || resetState.value.available
  || state({ id: 'doc.command.table-set-text-align', ...target.value, value: 'left' }).available
  || state({ id: 'doc.command.table-set-vertical-align', ...target.value, value: 'top' }).available))
watch([borderPanelAvailable, textPanelAvailable], ([borderAvailable, textAvailable]) => {
  if (!borderAvailable && floatingPanel.value === 'border' || !textAvailable && floatingPanel.value === 'text-format') floatingPanel.value = undefined
})
const namedStyles = [{ value: 'normal', label: '正文' }, { value: 'title', label: '标题' }, { value: 'subtitle', label: '副标题' },
  { value: 'heading1', label: '标题 1' }, { value: 'heading2', label: '标题 2' }, { value: 'heading3', label: '标题 3' }, { value: 'heading4', label: '标题 4' }, { value: 'heading5', label: '标题 5' }] as const
const listStyles = [{ value: 'numbered', label: '编号列表' }, { value: 'bullet', label: '项目符号列表' }, { value: 'checklist', label: '清单' }] as const
const paragraphStyleOptions = computed(() => [
  ...namedStyles.map(style => ({ ...style, disabled: !namedStyleAvailable.value })),
  ...listStyles.map(style => ({ ...style, disabled: !listStyleAvailable.value })),
])
const activeParagraphStyle = computed(() => {
  const paragraph = firstParagraph.value
  if (!paragraph) return undefined
  if (paragraph.type === DocBlockType.Checklist) return 'checklist'
  if (blockHasNumbering(paragraph)) return orderedNumberingParagraph(paragraph) ? 'numbered' : 'bullet'
  const inferred = paragraph.type === DocBlockType.Heading ? `heading${paragraph.level}` : 'normal'
  return namedStyles.find(style => style.value === paragraph.metadata.namedStyleType)?.value
    ?? namedStyles.find(style => style.value === inferred)?.value ?? 'normal'
})
function textColor(params: DocumentColorParams) { if (textState.value.available) commit({ id: 'doc.command.format-text', ...params }) }
function setParagraphType(value: unknown) {
  const namedStyle = namedStyles.find(style => style.value === value)
  if (namedStyle) {
    if (namedStyleAvailable.value) commit({ id: 'doc.command.set-paragraph-named-style', tableScope: 'top-left', namedStyle: namedStyle.value })
    return
  }
  const listStyle = listStyles.find(style => style.value === value)
  if (listStyle && listStyleAvailable.value) commit({ id: 'doc.command.set-block-type', tableScope: 'top-left', type: listStyle.value })
}
</script>

<template>
  <div ref="root" class="document-table-overlay" :class="{ 'table-sizing-rows': gesture?.kind === 'row-size', 'table-sizing-columns': gesture?.kind === 'column-size' }" :style="overlayStyle" @keydown="escape" @pointermove="moveGesture" @pointerup="endGesture" @pointercancel="endGesture" @lostpointercapture="lostPointerCapture">
    <template v-for="control in controls" :key="`rows-${control.key}`">
      <Tooltip :title="noteView ? '选择当前表格片段' : '单击选择整个表格，拖动移动表格，Ctrl 拖动调整偏移'"><Button @pointerover="emit('control-hover', control.fragment)" class="table-overlay-handle table-select table-move" size="small"
        :style="{ ...at(control.rect.x - DOCUMENT_TABLE_CORNER_OFFSET / scale, control.rect.y - DOCUMENT_TABLE_CORNER_OFFSET / scale), width: `${DOCUMENT_TABLE_CORNER_SIZE}px`, height: `${DOCUMENT_TABLE_CORNER_SIZE}px` }"
        :disabled="disabled" aria-label="选择整个表格" :aria-pressed="structuralView?.tableId === control.fragment.tableId && structuralView.kind === 'table'"
        @pointerdown="!noteView && startGesture('table-move', control.fragment, undefined, $event)" @click="event => { if ((noteView || !event.detail) && !gesture) axisSelection(control.fragment, 'table', undefined, event) }">
        <GripVertical :size="16" aria-hidden="true" />
      </Button></Tooltip>
      <template v-for="row in control.rows" :key="row.id">
        <Tooltip v-for="segment in row.headers" :key="`row-${segment.start}`" :title="`选择第 ${row.row + 1} 行`"><Button @pointerover="emit('control-hover', control.fragment)" class="table-overlay-handle table-row-select" :aria-pressed="selectedHeader('row', row.row)" :class="{ 'table-header-delete-preview': deleteHeaderActive('row', row.row) }" size="small" :style="{ ...at(control.rect.x - 5 / scale, (segment.start + segment.end) / 2), height: `${(segment.end - segment.start) * scale}px` }" :disabled="disabled" :aria-label="`选择第 ${row.row + 1} 行`" @pointerdown.stop="startRowHeader(control.fragment, row.row, segment, $event)" @click="event => { if (event.detail === 0) axisSelection(control.fragment, 'row', row.row, event) }" @contextmenu.prevent.stop="openHeaderContext(control.fragment, 'row', row.row, $event)"></Button></Tooltip>
        <Tooltip v-if="!noteView || selectedHeader('row', row.row)" :title="`移动第 ${row.row + 1} 行`"><Button @pointerover="emit('control-hover', control.fragment)" class="table-overlay-handle table-axis-move" size="small" :style="at(control.rect.x - 35 / scale, (row.visibleTop + row.visibleBottom) / 2)" :disabled="!canGesture('row-move', control.fragment, row.row)" :aria-label="`移动第 ${row.row + 1} 行`" @pointerdown="startGesture('row-move', control.fragment, row.row, $event)"><GripVertical :size="12" /></Button></Tooltip>
        <Tooltip v-if="row.showBefore && insertionVisible('row', row.row)" :title="`在第 ${row.row + 1} 行上方插入`"><Button @pointerover="emit('control-hover', control.fragment)" class="table-overlay-handle table-insert-dot table-row-dot" size="small" :style="{ ...at(control.rect.x - 14 / scale, row.y), '--guide-length': `${control.rect.width * scale}px` }" :disabled="!state(row.insertBefore).available" :aria-label="`在第 ${row.row + 1} 行上方插入`" @pointerdown.stop @click="commit(row.insertBefore)"><Plus :size="12" /></Button></Tooltip>
        <template v-if="row.ownsBottom">
          <Tooltip v-for="seam in row.seams" :key="seam.start" :open="resizeHover === seam" :title="`调整第 ${row.row + 1} 行高度`"><Button @pointerover="emit('control-hover', control.fragment)" class="table-overlay-resize table-row-resize" :class="{ 'table-resize-ready': resizeHover === seam }" @pointerenter="scheduleResizeHover(seam, $event)" @pointerleave="clearResizeHover" @focus="resizeHover = seam" @blur="clearResizeHover" type="text" :style="{ ...at(seam.start, row.y + row.height, false), width: `${(seam.end - seam.start) * scale}px` }" :disabled="!canGesture('row-size', control.fragment, row.row)" :aria-label="`调整第 ${row.row + 1} 行高度`" @pointerdown="startGesture('row-size', control.fragment, row.row, $event, undefined, seam)" /></Tooltip>
          <Tooltip v-if="row.showAfter && insertionVisible('row', row.row)" :title="row.ownsTableEnd ? '在表格末尾插入行' : `在第 ${row.row + 1} 行下方插入`"><Button @pointerover="emit('control-hover', control.fragment)" class="table-overlay-handle table-insert-dot table-row-dot" size="small" :style="{ ...at(control.rect.x - 14 / scale, row.y + row.height), '--guide-length': `${control.rect.width * scale}px` }" :disabled="!state(row.insertAfter).available"  :aria-label="row.ownsTableEnd ? '在表格末尾插入行' : `在第 ${row.row + 1} 行下方插入`" @pointerdown.stop @click="commit(row.insertAfter)"><Plus :size="12" /></Button></Tooltip>
        </template>
      </template>
    </template>
    <template v-for="control in controls" :key="`columns-${control.key}`">
      <template v-for="column in control.columns" :key="column.column">
        <Tooltip v-for="segment in column.headers" :key="`col-${segment.start}`" :title="`选择第 ${column.column + 1} 列`"><Button @pointerover="emit('control-hover', control.fragment)" class="table-overlay-handle table-column-select" :aria-pressed="selectedHeader('column', column.column)" :class="{ 'table-header-delete-preview': deleteHeaderActive('column', column.column) }" size="small" :style="{ ...at((segment.start + segment.end) / 2, control.rect.y - 5 / scale), width: `${(segment.end - segment.start) * scale}px` }" :disabled="disabled" :aria-label="`选择第 ${column.column + 1} 列`" @pointerdown.stop="startHeaderGesture(control.fragment, 'column', column.column, $event)" @click="event => { if (event.detail === 0) axisSelection(control.fragment, 'column', column.column, event) }" @contextmenu.prevent.stop="openHeaderContext(control.fragment, 'column', column.column, $event)"></Button></Tooltip>
        <Tooltip v-if="!noteView || selectedHeader('column', column.column)" :title="`移动第 ${column.column + 1} 列`"><Button @pointerover="emit('control-hover', control.fragment)" class="table-overlay-handle table-axis-move" size="small" :style="at(column.midpoint, control.rect.y - 35 / scale)" :disabled="!canGesture('column-move', control.fragment, column.column)" :aria-label="`移动第 ${column.column + 1} 列`" @pointerdown="startGesture('column-move', control.fragment, column.column, $event)"><GripHorizontal :size="12" /></Button></Tooltip>
        <Tooltip v-if="column.beforeDot && insertionVisible('column', column.column)" :title="`在第 ${column.column + 1} 列左侧插入`"><Button @pointerover="emit('control-hover', control.fragment)" class="table-overlay-handle table-insert-dot table-column-dot" size="small" :style="columnDotStyle(column.beforeDot, column.start, control.rect)" :disabled="!state(column.insertBefore).available" :aria-label="`在第 ${column.column + 1} 列左侧插入`" @pointerdown.stop @click="commit(column.insertBefore)"><Plus :size="12" /></Button></Tooltip>
        <Tooltip v-for="seam in column.seams" :key="seam.start" :open="resizeHover === seam" :title="`调整第 ${column.column + 1} 列宽度`"><Button @pointerover="emit('control-hover', control.fragment)" class="table-overlay-resize table-column-resize" :class="{ 'table-resize-ready': resizeHover === seam }" @pointerenter="scheduleResizeHover(seam, $event)" @pointerleave="clearResizeHover" @focus="resizeHover = seam" @blur="clearResizeHover" type="text" :style="{ ...at(column.end, seam.start, false), width: `${column.seamWidth}px`, marginLeft: `${-column.seamWidth / 2}px`, height: `${(seam.end - seam.start) * scale}px` }" :disabled="!canGesture('column-size', control.fragment, column.column)" :aria-label="`调整第 ${column.column + 1} 列宽度`" @pointerdown="startGesture('column-size', control.fragment, column.column, $event, undefined, seam)" /></Tooltip>
        <Tooltip v-if="column.afterDot && insertionVisible('column', column.column)" :title="column.column === control.fragment.columnWidths.length - 1 ? '在表格末尾插入列' : `在第 ${column.column + 1} 列右侧插入`"><Button @pointerover="emit('control-hover', control.fragment)" class="table-overlay-handle table-insert-dot table-column-dot" size="small" :style="columnDotStyle(column.afterDot, column.end, control.rect)" :disabled="!state(column.insertAfter).available" :aria-label="column.column === control.fragment.columnWidths.length - 1 ? '在表格末尾插入列' : `在第 ${column.column + 1} 列右侧插入`" @pointerdown.stop @click="commit(column.insertAfter)"><Plus :size="12" /></Button></Tooltip>
      </template>
    </template>
    <div v-for="control in checklistControls" :key="control.key" class="document-checklist-control" :style="{ ...at(control.rectangle.x, control.rectangle.y, false), transform: `scale(${scale})` }" @pointerdown.stop @dblclick.stop>
      <Checkbox :checked="control.checked" :disabled="control.disabled" aria-label="切换清单状态" @change="toggleChecklist(control)" />
    </div>
    <div v-for="control in typedControls" :key="control.key" class="document-typed-cell-control" :style="{ ...at(control.rectangle.x, control.rectangle.y, false), width: `${control.rectangle.width * scale}px`, maxHeight: `${control.rectangle.height * scale}px` }" @pointerdown.stop @dblclick.stop>
      <Checkbox v-if="control.config.type === DocColumnType.Checkbox" :checked="control.checked" :disabled="!state({ ...control.command, id: 'doc.command.table-set-cell-text', row: control.cell.row!, column: control.cell.columnIndex!, text: control.checked ? 'false' : 'true' }).available" :aria-label="`第 ${control.cell.row! + 1} 行复选框`" @change="typedValue(control, !control.checked)" />
      <template v-else>
        <label class="table-cell-choice-label" :for="`${overlayId}-${control.key}`">{{ `第 ${control.cell.row! + 1} 行下拉选项，当前 ${control.text || '空值'}` }}</label>
        <Select :id="`${overlayId}-${control.key}`" class="table-cell-choice-action" variant="borderless" size="small" :value="control.option?.id" :options="control.choiceOptions" :popup-match-select-width="160" :open="popup === control.key" :disabled="disabled || !control.choiceOptions.some(option => !option.disabled)" @open-change="value => setPopup(control.key, value)" @change="value => typedValue(control, value)" />
      </template>
    </div>
    <Teleport v-if="floatingPortalTarget && (floatingAnchor || keepPanel)" :to="floatingPortalTarget">
      <div ref="floatingPortal" class="document-table-floating-popup-host" @keydown.capture="event => { if (!popup && floatingPanel) escape(event) }" @keydown="escape" />
    </Teleport>
    <ConfigProvider v-if="(floatingAnchor || keepPanel) && target" :get-popup-container="floatingPopupContainer">
    <div ref="floatingElement" class="document-table-floating-toolbar" :style="toolbarStyle" role="toolbar" aria-label="表格浮动工具栏" @pointerdown.stop @dblclick.stop @contextmenu.prevent.stop>
      <DocumentTableMobileToolbar v-if="mobile" :note-view="noteView" :model="model" :selection="selection" :permission="context" :table-id="target.tableId" :range="target.range"
        :marks="marks" :align="firstParagraph?.style.align" :vertical="vertical" :border="border" :background="background" :default-text-color="defaultTextColor"
        :text-available="textState.available" :font-family="fontFamilyItem" :font-size="fontSizeItem" :command-locked="commandLocked" :command-state="state"
        :popup-container="floatingPopupContainer" @panel="panelChanged" @command="commit" @font-family="value => setTableFontFamily(value, false)" @font-size="value => setTableFontSize(value, false)" @focus="emit('focus')" />
      <template v-else>
      <div v-if="!noteView || quickMerge" class="table-floating-group">
        <Select v-if="!noteView" size="small" class="table-floating-style" placeholder="文字样式" :value="activeParagraphStyle" :options="paragraphStyleOptions" :open="popup === 'named-style'"
          :disabled="!namedStyleAvailable && !listStyleAvailable" aria-label="文字样式" @open-change="value => setPopup('named-style', value)" @select="setParagraphType" />
        <Tooltip v-if="quickMerge" :title="quickMerge.title"><Button type="text" size="small" :disabled="!state(quickMerge.command).available"
          :aria-label="quickMerge.title" @pointerdown.prevent @click="commit(quickMerge.command)"><component :is="quickMerge.icon" :size="14" /></Button></Tooltip>
      </div>
      <div class="table-floating-group">
        <DocumentTableColorControl title="背景色" field="background" :icon="PaintBucket" default-color="#ffffff" :selected-color="background" :table-id="target.tableId" :range="target.range" :disabled="!state({ id: 'doc.command.table-set-background', ...target, color: background ?? '#ffffff' }).available" :open="popup === 'background'" @update:open="value => setPopup('background', value)" @insert="params => commit({ id: 'doc.command.table-set-background', ...params })" />
        <Popover :open="floatingPanel === 'border'" trigger="click" placement="bottomLeft" :arrow="false" destroy-on-hidden @open-change="value => setFloatingPanel('border', value)">
          <template #content>
            <DocumentTableFloatingBorderPanel :id="panelId('border')" :table-id="target.tableId" :range="target.range"
              :border="border" :command-state="state" @command="commit" />
          </template>
          <Button :id="`${panelId('border')}-trigger`" type="text" size="small" aria-label="表格边框" :aria-expanded="floatingPanel === 'border'"
            :aria-controls="panelId('border')" :disabled="!borderPanelAvailable" @pointerdown.prevent><Grid2X2 :size="16" /><ChevronDown :size="12" /></Button>
        </Popover>
      </div>
      <div v-if="!noteView" class="table-floating-group">
        <RibbonEditableSelect class="table-floating-font-family" :item="fontFamilyItem" :input-id="`${overlayId}-font-family`" :open="popup === 'font-family'" :measurement="false"
          @update:open="value => setPopup('font-family', value)" @execute="setTableFontFamily" />
        <RibbonEditableSelect class="table-floating-font-size" :item="fontSizeItem" :input-id="`${overlayId}-font-size`" :open="popup === 'font-size'" :measurement="false"
          @update:open="value => setPopup('font-size', value)" @execute="setTableFontSize" />
      </div>
      <div class="table-floating-group">
        <Popover :open="floatingPanel === 'text-format'" trigger="click" placement="bottomLeft" :arrow="false" destroy-on-hidden @open-change="value => setFloatingPanel('text-format', value)">
          <template #content>
            <DocumentTableFloatingTextPanel :id="panelId('text-format')" :table-id="target.tableId" :range="target.range"
              :marks="marks" :align="firstParagraph?.style.align" :vertical="vertical" :text-available="textState.available" :clear-available="resetState.available" :part="noteView ? 'vertical' : undefined"
              :command-state="state" @command="commit" />
          </template>
          <Button :id="`${panelId('text-format')}-trigger`" type="text" size="small" :aria-label="noteView ? '单元格垂直对齐' : '文字格式'" :aria-expanded="floatingPanel === 'text-format'"
            :aria-controls="panelId('text-format')" :disabled="!textPanelAvailable" @pointerdown.prevent><Type :size="16" /><ChevronDown :size="12" /></Button>
        </Popover>
      </div>
      <div v-if="!noteView" class="table-floating-group">
        <DocumentColorControl title="文字颜色" field="color" :icon="Palette" :default-color="defaultTextColor" :selected-color="marks.color" :disabled="!textState.available" :open="popup === 'text-color'" @update:open="value => setPopup('text-color', value)" @insert="textColor" />
        <DocumentColorControl title="文本高亮颜色" field="highlight" :icon="PaintBucket" default-color="#ffff00" :selected-color="marks.highlight" :disabled="!textState.available" :open="popup === 'highlight'" @update:open="value => setPopup('highlight', value)" @insert="textColor" />
      </div>
      <div v-if="quickDelete" class="table-floating-group">
        <Tooltip :title="quickDelete.title"><Button type="text" size="small" danger :disabled="!quickDeleteEnabled"
          :aria-label="quickDelete.title" @pointerenter="deleteHovered = quickDeleteEnabled" @pointerleave="deleteHovered = false" @pointercancel="deleteHovered = false"
          @pointerdown.prevent @click="commit(quickDelete.command)"><Trash2 :size="14" /></Button></Tooltip>
      </div>
      </template>
    </div>
    </ConfigProvider>
  </div>
</template>

<style scoped>
.document-table-overlay { position: absolute; inset: 0; z-index: 4; pointer-events: none; color: var(--table-overlay-text); }
.document-table-overlay.table-sizing-rows { cursor: ns-resize; }
.document-table-overlay.table-sizing-columns { cursor: ew-resize; }
.table-overlay-handle { position: absolute; z-index: 2; width: 20px; min-width: 20px; height: 20px; padding: 0; display: grid; place-items: center; pointer-events: auto; font-size: 10px; background: var(--table-overlay-background); border-color: var(--table-overlay-border); }
.table-overlay-handle:not(:disabled):hover { color: var(--table-overlay-primary); border-color: var(--table-overlay-primary); }
.table-overlay-handle:disabled { color: var(--table-overlay-disabled-text); background: var(--table-overlay-disabled-background); }
.table-overlay-handle.table-header-delete-preview:not(:disabled) { background: transparent; }
.table-move, .table-axis-move, .table-row-select, .table-column-select { touch-action: none; }
.table-move, .table-axis-move { cursor: grab; }
.table-overlay-handle.table-select { border-radius: 5px; }
.table-select:active { cursor: move; }
.table-overlay-handle.table-row-select, .table-overlay-handle.table-column-select { overflow: hidden; min-width: 0; min-height: 0; border-radius: 0; font-size: 9px; line-height: 1; }
.table-overlay-handle:is(.table-row-select, .table-column-select) { border: 0; box-shadow: none; background: var(--table-header-background); }
.table-overlay-handle:is(.table-row-select, .table-column-select):not(:disabled):hover { background: var(--table-header-hover); }
.table-overlay-handle:is(.table-row-select, .table-column-select)[aria-pressed="true"]:not(:disabled) { background: color-mix(in srgb, var(--table-overlay-primary) 18%, transparent); }
.table-overlay-handle:is(.table-row-select, .table-column-select).table-header-delete-preview[aria-pressed="true"]:not(:disabled) { background: transparent; }
.table-overlay-handle.table-row-select { width: 10px; }
.table-overlay-handle.table-column-select { height: 10px; }
.table-overlay-handle.table-insert-dot { --dot-center: 50%; width: 6px; min-width: 0; height: 6px; min-height: 0; z-index: 4; overflow: visible; border: 0; background: transparent; box-shadow: none; }
.table-insert-dot::before, .table-insert-dot::after, .table-insert-dot :deep(svg) { position: absolute; pointer-events: none; }
.table-insert-dot::before { content: ''; display: block; box-sizing: border-box; top: 50%; left: var(--dot-center); transform: translate(-50%, -50%); width: 4px; height: 4px; border-radius: 50%; background: var(--table-overlay-border); }
.table-insert-dot :deep(svg) { visibility: hidden; top: 50%; left: var(--dot-center); transform: translate(-50%, -50%); }
.table-insert-dot:not(:disabled):is(:hover, :focus-visible)::before { width: 12px; height: 12px; border: 1.5px solid var(--table-overlay-primary); background: var(--table-overlay-background); }
.table-insert-dot:not(:disabled):is(:hover, :focus-visible) :deep(svg) { visibility: visible; color: var(--table-overlay-primary); }
.table-insert-dot:not(:disabled):is(:hover, :focus-visible)::after { content: ''; background: var(--table-overlay-primary); }
.table-row-dot::after { left: 17px; top: 2px; height: 2px; width: var(--guide-length); }
.table-column-dot::after { left: calc(var(--dot-center) - 1px); top: 20px; width: 2px; height: var(--guide-length); }
.table-overlay-resize { position: absolute; z-index: 3; cursor: default; min-width: 0; padding: 0; pointer-events: auto; border: 0; border-radius: 0; background: transparent; touch-action: none; }
.table-row-resize { height: 6px; min-height: 6px; margin-top: -3px; }
.table-column-resize { width: 6px; height: auto; margin-left: -3px; }
.table-row-resize.table-resize-ready:not(:disabled) { cursor: ns-resize; }
.table-column-resize.table-resize-ready:not(:disabled) { cursor: ew-resize; }
.table-overlay-resize:not(:disabled):is(:hover, :focus-visible) { background: transparent; }
.table-overlay-resize:not(:disabled):focus-visible { outline: 1px solid var(--table-overlay-primary); }
.document-checklist-control { position: absolute; pointer-events: auto; transform-origin: top left; line-height: 16px; }
.document-typed-cell-control { position: absolute; overflow: hidden; pointer-events: auto; background: var(--table-overlay-background); }
.document-typed-cell-control :deep(.ant-select) { width: 100%; }
.table-cell-choice-action :deep(.ant-select-selection-item), .table-cell-choice-action :deep(.ant-select-selection-placeholder) { opacity: 0; }
.table-cell-choice-label { position: absolute; width: 1px; height: 1px; margin: -1px; padding: 0; overflow: hidden; clip-path: inset(50%); white-space: nowrap; }
.document-table-floating-toolbar { position: absolute; z-index: 6; display: flex; flex-wrap: wrap; align-items: center; gap: 4px; box-sizing: border-box; width: max-content; max-height: calc(100% - 16px); overflow: auto; pointer-events: auto; padding: 5px; border: 1px solid var(--table-overlay-border); border-radius: 7px; background: var(--table-overlay-background); box-shadow: var(--table-overlay-shadow); --ribbon-selector-height: 24px; }
.document-table-floating-popup-host { position: absolute; inset: 0; pointer-events: none; }
.document-table-floating-popup-host :deep(:is(.ant-popover, .ant-tooltip, .ant-select-dropdown, .ant-color-picker, .ant-drawer-content-wrapper)) { pointer-events: auto; }
.document-table-floating-toolbar:has(> .ant-drawer:only-child), .document-table-floating-toolbar:not(:has(button)) { padding: 0; border: 0; box-shadow: none; }
.table-floating-group { display: flex; flex-wrap: wrap; align-items: center; gap: 3px; min-width: 0; }
.table-floating-group + .table-floating-group { border-inline-start: 1px solid var(--table-overlay-border); padding-inline-start: 4px; }
.table-floating-style { width: 106px; }
.table-floating-font-family { width: 100px; }
.table-floating-font-size { width: 58px; }
</style>
