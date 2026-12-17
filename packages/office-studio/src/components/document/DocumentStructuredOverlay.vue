<script setup lang="ts">
import { DocBlockType } from '../../domain/document-kinds'
import { documentUsesModernFlavor } from '../../features/document/model/document-paragraph-pagination'
import { computed, nextTick, onDeactivated, onUnmounted, ref, shallowRef, watch } from 'vue'
import { Button, Popover, Slider, theme } from 'antdv-next'
import DocumentCharacterPicker, { type DocumentCharacterInsertIntent } from './DocumentCharacterPicker.vue'
import { documentCalloutIconHitRect } from '../../features/document/layout/document-callout-icon'
import type { DocumentModel } from '../../domain/model'
import { documentBlockAncestry, findDocumentBlock, runText, sameTarget, selectionCollapsed, type DocumentSelection } from '../../features/document/model/document-model'
import { isDocumentTextBlock } from '../../features/document/model/document-structural-blocks'
import { documentCodeFontFamily } from '../../features/document/code-blocks/document-code-fonts'
import { documentStructuredBlockAtSelection } from '../../features/document/commands/document-structure-commands'
import type { DocumentInputSession } from '../../features/document/model/document-input-session'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../../features/document/model/document-block-host'
import { resolveDocumentPermission, permissionTargetsForBlock, permissionTargetsForSelection, type DocumentPermissionContext } from '../../features/document/permissions/document-permissions'
import { lineForPoint } from '../../features/document/layout/document-layout'
import type { DocumentLayout, LayoutContainerDecoration, LayoutRect } from '../../features/document/layout/document-layout-types'
import { sceneOffset, type DocumentViewport } from '../../features/document/rendering/document-scene'
import { GripVertical } from 'lucide-vue-next'
import { documentBlockDropAt, documentBlockDropBands, type DocumentBlockDropBand } from '../../features/document/controllers/document-block-drop'
import { officeEmbedClientPoint } from '../../features/embedding/office-embed-client-point'
import { documentCodeScrollRegions, type DocumentCodeScrollOffsets, type DocumentCodeScrollRegion } from '../../features/document/layout/document-code-scroll'
import { DOCUMENT_TABLE_CORNER_OFFSET, DOCUMENT_TABLE_CORNER_SIZE, documentTableBlockMenuPosition, documentTableBlockMenuFragment, documentTableFragmentKey, documentTableVisibleRect } from '../../features/document/layout/document-table-interaction'
import { documentTableCommandState } from '../../features/document/commands/table-commands'
import { documentParagraphToolLeft, captureDocumentStructuredCanvasTarget, documentStructuredCanvasTargetCurrent, resizeDocumentColumnBoundary, documentColumnResizeLabels, documentColumnResizeBands,
  type DocumentStructuredCanvasTarget, type DocumentStructuredCanvasCommandRequest, type DocumentStructuredCanvasOperationRequest,
  type DocumentColumnResizeResult } from '../../features/document/controllers/document-structured-canvas'
import { documentTableBlockMenuItems, type DocumentStructureRibbonContext, type DocumentStructuredParagraphMenuContext } from './document-structure-ribbon'
import { documentContextItems } from './document-context-menu-state'
import type { WorkbenchMenuOverride } from '../../platform/ribbon/workbench-menu-registry'
import { documentChartMenuState } from './document-chart-menu.ts'
import { documentDecoratedToolbar } from './document-decorated-toolbar'
import DocumentStructuredPopMenus from './DocumentStructuredPopMenus.vue'
import { selectedLatexFormula } from '../../features/document/latex/latex-formula'
import { documentLatexSelectionState } from '../../features/document/commands/document-latex-commands'
import { documentLatexContextItems, documentLatexMountedMenuItem } from './document-latex-menu'
import { useI18n } from 'vue-i18n'
import { createRibbonTranslator, type OfficeLocale } from '../../i18n/office-i18n'

const props = defineProps<{ drawings?: readonly LayoutRect[]; source: DocumentModel; model: DocumentModel; layout: DocumentLayout; sourceLayout: DocumentLayout; selection: DocumentSelection; viewport: DocumentViewport;
  host?: DocumentAuxiliaryBlockHost; permission?: DocumentPermissionContext; captureInputSession?: (source?: DocumentModel) => DocumentInputSession | undefined;
  codeScrollOffsets: DocumentCodeScrollOffsets; codeScrollRegions?: readonly DocumentCodeScrollRegion[]; contentControlLabel?: boolean; disabled?: boolean; inactive?: boolean; chartCommandDisabled?: boolean;
  tableCommandLocked?: (id: string) => boolean; tableBlockMenuOverride?: (id: string, commandId?: string) => WorkbenchMenuOverride | undefined }>()
const emit = defineEmits<{ command: [request: DocumentStructuredCanvasCommandRequest]; operation: [request: DocumentStructuredCanvasOperationRequest];
  'code-scroll': [request: { source: DocumentModel; key: string; value: number }]; focus: [target: DocumentStructuredCanvasTarget] }>()
const { token } = theme.useToken()
const { t, locale } = useI18n({ useScope: 'global' })
const root = ref<HTMLDivElement>()
const popMenus = ref<{ cancelInteraction: (refocus?: boolean) => void; closeTableBlockMenu: () => void; hasInteraction: () => boolean }>()
const offset = computed(() => sceneOffset(props.layout, props.viewport)), scale = computed(() => props.viewport.zoom / 100)
const activeBlock = computed(() => props.inactive ? undefined : documentStructuredBlockAtSelection(props.model, props.selection))
const activeTitle = computed(() => ({ quote: '引用块', callout: '标注块', code: '代码块', columns: '多栏组' } as Record<string, string>)[activeBlock.value?.type ?? ''] ?? '高级块')
const columnBlock = computed(() => props.inactive ? undefined : documentStructuredBlockAtSelection(props.model, props.selection, 'columns'))
const focusId = computed(() => props.selection.tableSelection?.tableId ?? props.selection.focus.cellBlockId ?? props.selection.focus.blockId)
const columnId = computed(() => columnBlock.value?.columns?.columns.find(column => !!documentBlockAncestry({ blocks: column.blocks }, focusId.value))?.id)
const context = computed(() => props.permission ?? { documentId: props.source.id ?? '', userId: 'local-user' })
const disabled = computed(() => {
  if (props.disabled || props.inactive) return true
  try {
    return !resolveDocumentPermission(props.source.permissionRules ?? [], context.value, 'edit',
      permissionTargetsForSelection(props.model, props.selection)).allowed
  } catch (error) {
    // A table deletion can publish the new grid before the rebased selection.
    if (props.selection.tableSelection && error instanceof RangeError) return true
    throw error
  }
})
const inputBusy = computed(() => !!props.disabled || !!props.inactive)
const style = computed(() => ({ '--structured-bg': token.value.colorBgElevated, '--structured-border': token.value.colorBorder,
  '--structured-primary': token.value.colorPrimary, '--structured-text': token.value.colorText, '--structured-shadow': token.value.boxShadowSecondary }))
const visible = (rect: LayoutRect) => offset.value.x + (rect.x + rect.width) * scale.value > 0 && offset.value.x + rect.x * scale.value < props.viewport.width
  && offset.value.y + (rect.y + rect.height) * scale.value > 0 && offset.value.y + rect.y * scale.value < props.viewport.height
const containers = computed(() => (props.layout.containers ?? []).filter(container => sameDocumentBlockHost(container.host, props.host) && visible(container)))
const activeContainer = computed(() => containers.value.find(container => container.blockId === activeBlock.value?.id && container.page === props.selection.focus.pageAffinity)
  ?? containers.value.find(container => container.blockId === activeBlock.value?.id))
const decoration = computed(() => activeBlock.value && documentDecoratedToolbar(activeBlock.value))
const toolbarStyle = computed(() => {
  const rectangle = activeContainer.value
  if (!rectangle) return { display: 'none' }
  if (decoration.value) {
    const center = offset.value.x + (rectangle.x + rectangle.width / 2) * scale.value
    const top = offset.value.y + rectangle.y * scale.value - 8
    return { left: `${Math.min(props.viewport.width, Math.max(0, center))}px`, top: `${Math.max(8, top)}px`,
      transform: `translate(-50%, ${top < 40 ? '0' : '-100%'})`, maxWidth: 'calc(100% - 16px)' }
  }
  const left = Math.max(8, Math.min(offset.value.x + rectangle.x * scale.value, props.viewport.width - 290))
  return { left: `${left}px`,
    top: `${Math.max(8, offset.value.y + rectangle.y * scale.value - 34)}px`, maxWidth: `${props.viewport.width - left - 8}px` }
})
const paragraphLine = computed(() => props.inactive || props.selection.tableSelection ? undefined : lineForPoint(props.layout, props.selection.focus))
const latexState = computed(() => documentLatexSelectionState(props.model, props.selection, context.value, disabled.value))
const floatLatex = computed(() => {
  const line = paragraphLine.value
  if (!line || !visible(line) || props.inactive || props.selection.tableSelection || selectionCollapsed(props.selection)
    || activeBlock.value || !sameTarget(props.selection.anchor, props.selection.focus) || selectedLatexFormula(props.model, props.selection)
    || documentBlockAncestry(props.model, focusId.value)?.some(block => !!block.metadata.univerBodyBlockRangeSource)) return undefined
  // The content-control label occupies the 24px immediately above its text.
  // Keep both actions reachable, moving below the line when the viewport has
  // no room for the two rows above it (for example after scrolling).
  const lineTop = offset.value.y + line.y * scale.value
  const above = lineTop - 34 - (props.contentControlLabel ? 28 : 0)
  const top = props.contentControlLabel && above < 8 ? lineTop + line.height * scale.value + 4 : Math.max(8, above)
  return { item: documentLatexMountedMenuItem('float-text-style', latexState.value, t), style: props.viewport.width <= 640
    ? { left: '8px', bottom: '8px', maxWidth: 'calc(100% - 16px)' }
    : { left: `${Math.max(8, Math.min(offset.value.x + line.x * scale.value, props.viewport.width - 148))}px`,
      top: `${top}px`, maxWidth: `${Math.max(100, props.viewport.width - 16)}px` } }
})
const mobileLatex = computed(() => {
  const formula = props.viewport.width <= 640 && !props.inactive ? selectedLatexFormula(props.model, props.selection) : undefined
  if (!formula) return undefined
  return { items: documentLatexContextItems(formula, latexState.value, t).filter(item => item.id !== 'doc-context-latex-text'),
    style: { left: '8px', bottom: '8px', maxWidth: 'calc(100% - 16px)' } }
})
function paragraphGutter(x: number, page: number) {
  const left = offset.value.x + x * scale.value
  if (!props.selection.focus.cellBlockId) return left
  const table = props.layout.tableFragments?.find(fragment => fragment.page === page
    && fragment.tableId === props.selection.focus.blockId && sameDocumentBlockHost(fragment.host, props.host))
  // Keep the paragraph tools outside the row selector and insertion controls.
  return table ? Math.min(left, offset.value.x + documentTableVisibleRect(table).x * scale.value
    - DOCUMENT_TABLE_CORNER_OFFSET - DOCUMENT_TABLE_CORNER_SIZE / 2) : left
}
function paragraphToolStyle(left: number, top: number) {
  const x = documentParagraphToolLeft(Math.max(4, left), top, token.value.controlHeightSM,
    props.viewport.width, props.drawings ?? [], offset.value, scale.value)
  return { left: `${x}px`, top: `${top}px` }
}
const paragraphStyle = computed(() => {
  const line = paragraphLine.value
  if (!line || !visible(line)) return { display: 'none' }
  const gutter = line.codeBlock?.gutterX ?? line.x
  // Headings already use the inner gutter for their collapse button.
  const block = findDocumentBlock(props.model, focusId.value)
  const markerGutter = (block?.type === DocBlockType.Heading ? 28 : block?.type === DocBlockType.Checklist ? 24 : 0) * scale.value
  return paragraphToolStyle(paragraphGutter(gutter, line.page) - 30 - markerGutter, offset.value.y + line.y * scale.value)
})
function capture(): DocumentStructuredCanvasTarget {
  return captureDocumentStructuredCanvasTarget(props.source, props.selection, props.host, props.captureInputSession?.(props.source), context.value.userId)
}
function current(target: DocumentStructuredCanvasTarget): boolean {
  if (target.userId !== undefined && target.userId !== context.value.userId) return false
  return documentStructuredCanvasTargetCurrent(target, { source: props.source, selection: props.selection, host: props.host,
    session: props.captureInputSession?.(), requireSession: !!props.captureInputSession, disabled: disabled.value })
}
interface CalloutPickerTarget { key: string; blockId: string; target: DocumentStructuredCanvasTarget }
const iconPicker = shallowRef<CalloutPickerTarget>()
let measureContext: CanvasRenderingContext2D | null | undefined
const calloutIcons = computed(() => {
  if (disabled.value || typeof document === 'undefined') return []
  const zoom = scale.value
  if (!Number.isFinite(zoom) || zoom <= 0) return []
  return containers.value.flatMap(container => {
    const config = container.callout, page = props.layout.pages[container.page]
    if (!page || !config?.showIcon || !config.icon || !config.iconSize || !canEditIcon(container.blockId)) return []
    if (measureContext === undefined) measureContext = document.createElement('canvas').getContext('2d')
    if (measureContext) measureContext.font = `${config.iconSize * zoom}px sans-serif`
    const bounds = documentCalloutIconHitRect(container, (measureContext?.measureText(config.icon).width ?? 0) / zoom, page)
    if (!bounds || !visible(bounds)) return []
    const key = `${container.blockId}:${container.page}:${container.sectionFragment}:${container.column}:${container.y}:${container.x}`
    return [{ key, blockId: container.blockId, icon: config.icon, style: {
      left: `${offset.value.x + bounds.x * zoom}px`, top: `${offset.value.y + bounds.y * zoom}px`,
      width: `${bounds.width * zoom}px`, height: `${bounds.height * zoom}px` } }]
  })
})
function canEditIcon(id: string): boolean {
  return !disabled.value && !props.tableCommandLocked?.('docs-callout.command.update')
    && !!findDocumentBlock(props.model, id)?.callout?.showIcon
    && resolveDocumentPermission(props.source.permissionRules ?? [], context.value, 'edit', permissionTargetsForBlock(props.model, id)).allowed
}
function changeIconPicker(key: string, blockId: string, open: boolean) {
  if (!open) { if (iconPicker.value?.key === key) iconPicker.value = undefined; return }
  if (!canEditIcon(blockId)) return
  cancelInteraction()
  iconPicker.value = { key, blockId, target: capture() }
}
function chooseCalloutIcon(key: string, intent: DocumentCharacterInsertIntent) {
  const active = iconPicker.value
  if (!active || active.key !== key || !current(active.target) || !canEditIcon(active.blockId)) {
    if (active?.key === key) iconPicker.value = undefined
    intent.onResult?.(false); return
  }
  const { blockId, target } = active
  emit('command', { ...target, command: { id: 'docs-callout.command.update', blockId, config: { icon: intent.value } },
    keepOpen: intent.keepOpen, onResult: accepted => {
      intent.onResult?.(accepted)
      if (!accepted || !intent.keepOpen) { if (iconPicker.value === active) iconPicker.value = undefined; return }
      void nextTick(() => {
        if (iconPicker.value !== active) return
        if (!canEditIcon(blockId) || findDocumentBlock(props.model, blockId)?.callout?.icon !== intent.value
          || !calloutIcons.value.some(item => item.key === key)) { iconPicker.value = undefined; return }
        iconPicker.value = { key, blockId, target: capture() }
      })
    } })
}
const activeMenu = computed<(DocumentStructureRibbonContext & { title: string }) | undefined>(() => {
  const block = activeBlock.value
  return activeContainer.value && block && (block.type === DocBlockType.Quote || block.type === DocBlockType.Callout || block.type === DocBlockType.Code || block.type === DocBlockType.Columns)
    ? { blockId: block.id, type: block.type, title: activeTitle.value, disabled: disabled.value, code: block.code,
      fontFamily: block.code ? documentCodeFontFamily(block) : undefined, columns: block.columns, columnId: block.type === DocBlockType.Columns ? columnId.value : undefined } : undefined
})
const columnRoot = (id: string) => documentUsesModernFlavor(props.model) && props.model.blocks.some(block => block.id === id && block.type !== DocBlockType.Columns)
const belowInColumns = (id: string) => !!documentBlockAncestry(props.model, id)?.slice(0, -1).some(block => block.type === DocBlockType.Columns)
const paragraphContext = computed<DocumentStructuredParagraphMenuContext>(() => {
  const block = findDocumentBlock(props.model, focusId.value), active = activeBlock.value, afterBlockId = active?.id ?? focusId.value
  return { paragraphId: focusId.value, afterBlockId, columnTargetRoot: columnRoot(focusId.value), columnBelowRoot: columnRoot(afterBlockId),
    collapsed: selectionCollapsed(props.selection), disabled: disabled.value, inColumns: !!columnBlock.value, belowInColumns: belowInColumns(afterBlockId),
    activeBlockId: active?.id, activeType: activeMenu.value?.type,
    codeAllowed: active?.children ? active.children.every(isDocumentTextBlock) : !!block && isDocumentTextBlock(block),
    columns: columnBlock.value?.columns, columnId: columnId.value, columnGroupId: columnBlock.value?.id,
    chartInsertion: { ...documentChartMenuState(props.source, props.selection, props.host, afterBlockId, context.value,
      disabled.value || props.chartCommandDisabled), title: createRibbonTranslator(locale.value as OfficeLocale, 'doc')('doc.items.doc-insert-chart', '图表') } }
})
const paragraphControl = computed(() => {
  const line = paragraphLine.value, block = findDocumentBlock(props.model, focusId.value)
  return line && visible(line) && selectionCollapsed(props.selection) && block && isDocumentTextBlock(block)
    ? { key: `paragraph:${focusId.value}`, style: paragraphStyle.value, context: paragraphContext.value, empty: runText(block.runs).length === 0 } : undefined
})
const contentInsert = computed(() => {
  if (!paragraphControl.value) return undefined
  const active = activeBlock.value, block = findDocumentBlock(props.model, focusId.value)
  const candidates = active ? containers.value.filter(container => container.blockId === active.id && container.last)
    : props.layout.lines.filter(line => (line.target.cellBlockId ?? line.target.blockId) === focusId.value && line.end === runText(block?.runs ?? []).length && visible(line))
  const anchor = candidates.find(value => value.page === props.selection.focus.pageAffinity) ?? candidates[0]
  if (!anchor) return undefined
  const top = offset.value.y + (anchor.y + anchor.height) * scale.value + 2
  const paragraphTop = Number.parseFloat(paragraphStyle.value.top ?? '')
  const below = props.viewport.width > 640 && Number.isFinite(paragraphTop)
    ? Math.max(top, paragraphTop + token.value.controlHeightSM + 2) : top
  return { key: `content:${paragraphContext.value.afterBlockId}`, context: paragraphContext.value,
    style: paragraphToolStyle(paragraphGutter(anchor.x, anchor.page) - 28, below) }
})
const tableControls = computed(() => {
  if (props.inactive) return []
  const tableId = props.selection.tableSelection?.tableId ?? documentBlockAncestry(props.model, focusId.value)?.reverse().find(block => block.type === DocBlockType.Table)?.id
  return (props.layout.tableFragments ?? []).filter(fragment => {
    const rect = documentTableVisibleRect(fragment)
    return fragment.tableId === tableId && !fragment.continuedAfter && sameDocumentBlockHost(fragment.host, props.host) && rect.width > 0 && rect.height > 0 && visible(rect)
  })
    .map(fragment => { const rect = documentTableVisibleRect(fragment); return { key: `${fragment.tableId}:${fragment.page}:${fragment.sectionFragment}:${fragment.y}`, context: {
      paragraphId: focusId.value, afterBlockId: fragment.tableId, columnBelowRoot: columnRoot(fragment.tableId), disabled: disabled.value, inColumns: belowInColumns(fragment.tableId), belowInColumns: belowInColumns(fragment.tableId),
    }, style: { left: `${Math.max(4, Math.min(props.viewport.width - 30, offset.value.x + (rect.x + rect.width) * scale.value - 24))}px`,
      top: `${offset.value.y + (rect.y + rect.height) * scale.value + 4}px` } } })
})
const tableBlockControl = computed(() => {
  const view = props.selection.tableSelection, zoom = scale.value
  if (!view || inputBusy.value || !Number.isFinite(zoom) || zoom <= 0) return undefined
  const tableId = view.tableId
  if (!resolveDocumentPermission(props.source.permissionRules ?? [], context.value, 'edit', permissionTargetsForBlock(props.model, tableId)).allowed) return undefined
  const override = props.tableBlockMenuOverride?.('doc.menu.table-block')
  if (override?.hidden) return undefined
  const origin = offset.value
  const area = { x: -origin.x / zoom, y: -origin.y / zoom, width: props.viewport.width / zoom, height: props.viewport.height / zoom }
  const pageAffinity = view.pageAffinity ?? props.selection.focus.pageAffinity
  const fragment = documentTableBlockMenuFragment((props.layout.tableFragments ?? []).filter(candidate => sameDocumentBlockHost(candidate.host, props.host)),
    { ...view, pageAffinity }, area)
  if (!fragment) return undefined
  const rect = documentTableVisibleRect(fragment)
  const placement = documentTableBlockMenuPosition({ x: origin.x + rect.x * zoom, y: origin.y + rect.y * zoom }, props.viewport, true)
  if (!placement) return undefined
  const below = belowInColumns(tableId)
  const menuContext = { paragraphId: focusId.value, afterBlockId: tableId, columnBelowRoot: columnRoot(tableId), disabled: disabled.value || !!override?.disabled,
    inColumns: below, belowInColumns: below }
  const translate = createRibbonTranslator(locale.value as OfficeLocale, 'doc')
  const canDelete = documentTableCommandState(props.model, props.selection, { id: 'doc.command.table-delete', tableId }, context.value).available
  const items = documentContextItems(documentTableBlockMenuItems(menuContext, translate, props.tableCommandLocked, canDelete),
    (id, commandId) => props.tableBlockMenuOverride?.(id, commandId), menuContext.disabled)
  if (!items.length) return undefined
  return { key: documentTableFragmentKey(fragment), page: fragment.page, context: menuContext, items,
    title: override?.title ?? translate('doc.table-block.title', '表格操作'),
    style: { left: `${placement.left}px`, top: `${placement.top}px` } }
})

function editableColumnGroup(container: LayoutContainerDecoration) {
  if (disabled.value || !container.columnGroup || container.columnGroup.stacked || props.tableCommandLocked?.('doc.command.resize-column-group')) return
  const block = findDocumentBlock(props.model, container.blockId)
  if (block?.columns && resolveDocumentPermission(props.source.permissionRules ?? [], context.value, 'edit', permissionTargetsForBlock(props.model, block.id)).allowed) return block.columns
}
const handles = computed(() => containers.value.flatMap(container => editableColumnGroup(container) ? documentColumnResizeBands(container) : []))
function handleStyle(handle: typeof handles.value[number]) {
  const zoom = scale.value
  return { left: `${offset.value.x + handle.left * zoom}px`, top: `${offset.value.y + handle.top * zoom}px`,
    width: `${handle.width * zoom}px`, height: `${handle.height * zoom}px`,
    '--column-bar-left': `${(handle.x - handle.left - 1) * zoom}px`, '--column-bar-width': `${2 * zoom}px` }
}
interface BlockDrag {
  target: DocumentStructuredCanvasTarget
  pointerId: number
  element: HTMLElement
  sourceId: string
  bands: DocumentBlockDropBand[]
  drop?: ReturnType<typeof documentBlockDropAt>
}
const moving = shallowRef<BlockDrag>()
const moveHandle = computed(() => {
  const paragraph = paragraphControl.value
  if (disabled.value || props.viewport.width <= 640 || props.tableCommandLocked?.('doc.command.move-block')) return undefined
  const table = tableBlockControl.value
  if (table && !table.context.disabled && props.selection.tableSelection?.kind === 'table') {
    return { id: props.selection.tableSelection.tableId, style: { left: `max(0px, calc(${table.style.left} - 12px))`, top: table.style.top } }
  }
  if (!paragraph || paragraph.empty) return undefined
  const path = documentBlockAncestry(props.model, focusId.value)
  if (!path) return undefined
  const start = path.map(block => block.type).lastIndexOf('table') + 1
  const block = path.slice(start).find(item => item.type !== DocBlockType.Columns)
  if (!block || !resolveDocumentPermission(props.source.permissionRules ?? [], context.value, 'edit', permissionTargetsForBlock(props.model, block.id)).allowed) return undefined
  return { id: block.id, style: { left: `max(0px, calc(${paragraph.style.left} - 12px))`, top: paragraph.style.top } }
})
const moveLine = computed(() => {
  const drop = moving.value?.drop
  if (!drop) return undefined
  return { left: `${offset.value.x + drop.x * scale.value}px`, top: `${offset.value.y + drop.y * scale.value}px`,
    width: `${Math.max(60, drop.width * scale.value)}px` }
})
function startBlockDrag(event: PointerEvent) {
  const handle = moveHandle.value, element = event.currentTarget
  if (!handle || event.button !== 0 || !event.isPrimary || !(element instanceof HTMLElement)) return
  event.preventDefault(); event.stopPropagation(); cancelInteraction()
  const target = capture()
  if (!current(target)) return
  const bands = documentBlockDropBands(props.model, props.layout, handle.id, props.host)
  if (!bands.length) return
  element.setPointerCapture(event.pointerId)
  moving.value = { element, target, pointerId: event.pointerId, sourceId: handle.id, bands }
  element.addEventListener('lostpointercapture', cancelBlockPointer)
  window.addEventListener('pointermove', previewBlockDrag)
  window.addEventListener('pointerup', finishBlockDrag)
  window.addEventListener('pointercancel', cancelBlockPointer)
  window.addEventListener('blur', cancelBlockDrag)
}
function previewBlockDrag(event: PointerEvent) {
  const drag = moving.value, element = root.value
  if (!drag || drag.pointerId !== event.pointerId) return
  event.preventDefault()
  if (!element || moveHandle.value?.id !== drag.sourceId || !current(drag.target)) { cancelBlockDrag(); return }
  const point = officeEmbedClientPoint(element, event.clientX, event.clientY)
  const drop = documentBlockDropAt(drag.bands, drag.sourceId, (point.y - offset.value.y) / scale.value)
  const allowed = drop && resolveDocumentPermission(props.source.permissionRules ?? [], context.value, 'edit',
    permissionTargetsForBlock(props.model, drop.command.targetBlockId)).allowed
  moving.value = { ...drag, drop: allowed ? drop : undefined }
}
function finishBlockDrag(event: PointerEvent) {
  const drag = moving.value
  if (!drag || drag.pointerId !== event.pointerId) return
  event.preventDefault()
  cancelBlockDrag()
  if (drag.drop && moveHandle.value?.id === drag.sourceId && current(drag.target)) emit('command', { ...drag.target, command: drag.drop.command })
}
function cancelBlockPointer(event: PointerEvent) {
  if (event.pointerId === moving.value?.pointerId) cancelBlockDrag()
}
function cancelBlockDrag() {
  const drag = moving.value
  if (!drag) return
  moving.value = undefined
  window.removeEventListener('pointermove', previewBlockDrag)
  window.removeEventListener('pointerup', finishBlockDrag)
  window.removeEventListener('pointercancel', cancelBlockPointer)
  window.removeEventListener('blur', cancelBlockDrag)
  drag.element.removeEventListener('lostpointercapture', cancelBlockPointer)
  if (drag.element.hasPointerCapture(drag.pointerId)) drag.element.releasePointerCapture(drag.pointerId)
}
watch([() => props.layout, () => props.viewport.scrollLeft, () => props.viewport.scrollTop, () => context.value.userId,
  () => moveHandle.value?.id], cancelBlockDrag, { flush: 'sync' })
interface Gesture { target: DocumentStructuredCanvasTarget; container: LayoutContainerDecoration; index: number; startX: number;
  pointerId: number; element: HTMLElement; preview?: DocumentColumnResizeResult; moved: boolean }
const gesture = shallowRef<Gesture>()
function xAt(event: Pick<PointerEvent, 'clientX' | 'clientY'>): number | undefined {
  const element = root.value
  if (!element) return undefined
  return (officeEmbedClientPoint(element, event.clientX, event.clientY).x - offset.value.x) / scale.value
}
function startGesture(container: LayoutContainerDecoration, index: number, event: PointerEvent) {
  const group = editableColumnGroup(container)
  if (event.button !== 0 || !event.isPrimary || !(event.currentTarget instanceof HTMLElement) || !group) return
  const target = capture(), x = xAt(event)
  if (!current(target) || x === undefined || !resizeDocumentColumnBoundary(group, container, index, 0)) return
  event.preventDefault(); event.stopPropagation(); cancelInteraction()
  event.currentTarget.setPointerCapture(event.pointerId)
  event.currentTarget.addEventListener('lostpointercapture', lostColumnCapture)
  gesture.value = { target, container, index, startX: x, pointerId: event.pointerId, element: event.currentTarget, moved: false }
  window.addEventListener('pointermove', moveGesture)
  window.addEventListener('pointerup', finishGesture)
  window.addEventListener('pointercancel', cancelGesture)
}
function moveGesture(event: PointerEvent) {
  const drag = gesture.value, x = xAt(event)
  if (!drag || drag.pointerId !== event.pointerId || x === undefined) return
  event.preventDefault(); event.stopPropagation()
  if (!current(drag.target)) { cancelGesture(); return }
  const group = editableColumnGroup(drag.container)
  if (!group) { cancelGesture(); return }
  gesture.value = { ...drag, preview: resizeDocumentColumnBoundary(group, drag.container, drag.index, x - drag.startX), moved: drag.moved || Math.abs(x - drag.startX) >= 1 }
}
function finishGesture(event: PointerEvent) {
  moveGesture(event)
  const drag = gesture.value
  if (!drag || drag.pointerId !== event.pointerId) return
  event.preventDefault(); event.stopPropagation(); cancelGesture()
  if (!drag.moved || !drag.preview || !current(drag.target) || !editableColumnGroup(drag.container)
    || drag.preview.widths.every((width, index) => Math.abs(width - drag.container.columnGroup!.widths[index]!) < 1e-6)) return
  emit('command', { ...drag.target, command: { id: 'doc.command.resize-column-group', columnGroupId: drag.container.blockId, widthRatios: drag.preview.widthRatios } })
}
function lostColumnCapture(event: PointerEvent) {
  if (gesture.value?.pointerId === event.pointerId) cancelGesture()
}
function cancelGesture() {
  const drag = gesture.value; gesture.value = undefined
  window.removeEventListener('pointermove', moveGesture); window.removeEventListener('pointerup', finishGesture); window.removeEventListener('pointercancel', cancelGesture)
  drag?.element.removeEventListener('lostpointercapture', lostColumnCapture)
  if (drag?.element.hasPointerCapture(drag.pointerId)) drag.element.releasePointerCapture(drag.pointerId)
}
function keyboardResize(container: LayoutContainerDecoration, index: number, event: KeyboardEvent) {
  const group = editableColumnGroup(container)
  if (event.key !== 'ArrowLeft' && event.key !== 'ArrowRight' || !group) return
  event.preventDefault(); event.stopPropagation()
  const target = capture(), result = resizeDocumentColumnBoundary(group, container, index, (event.key === 'ArrowLeft' ? -1 : 1) * (event.shiftKey ? 24 : 8))
  if (result && current(target)) emit('command', { ...target, command: { id: 'doc.command.resize-column-group', columnGroupId: container.blockId, widthRatios: result.widthRatios } })
}
const dragHandle = computed(() => handles.value.find(item => item.container === gesture.value?.container && item.index === gesture.value?.index))
const guideStyle = computed(() => {
  const preview = gesture.value?.preview, handle = dragHandle.value, zoom = scale.value
  if (!preview || !handle) return { display: 'none' }
  return { left: `${offset.value.x + (preview.guideX - 1) * zoom}px`, top: `${offset.value.y + handle.top * zoom}px`,
    width: `${2 * zoom}px`, height: `${handle.height * zoom}px` }
})
const dragLabels = computed(() => {
  const drag = gesture.value, preview = drag?.preview, zoom = scale.value
  if (!drag || !preview || !dragHandle.value) return []
  const frame = drag.container
  let x = frame.x
  return documentColumnResizeLabels(preview.widths).map((percentage, index) => {
    const right = x + preview.widths[index]!
    x = right + frame.columnGroup!.gap
    return { percentage, style: { left: `${offset.value.x + (right - 8) * zoom}px`, top: `${offset.value.y + (frame.y + 4) * zoom}px`,
      transform: `translateX(-100%) scale(${zoom})` } }
  })
})
watch(dragHandle, handle => { if (gesture.value && !handle) cancelGesture() })

const sourceCodeRegions = computed(() => props.codeScrollRegions ?? documentCodeScrollRegions(props.sourceLayout))
const codeRegions = computed(() => props.inactive ? [] : sourceCodeRegions.value.filter(region => region.maxScroll > 0 && sameDocumentBlockHost(region.container.host, props.host) && visible(region.container)))
const scrollTarget = shallowRef<DocumentStructuredCanvasTarget>()
function captureScroll() { scrollTarget.value = capture() }
function codeStyle(region: DocumentCodeScrollRegion) {
  if (region.vertical) return {
    left: `${offset.value.x + (region.clip.x + Math.max(0, region.clip.width - 20)) * scale.value}px`,
    top: `${offset.value.y + region.clip.y * scale.value}px`,
    height: `${Math.max(1, region.clip.height * scale.value)}px`,
  }
  return { left: `${offset.value.x + region.clip.x * scale.value}px`, top: `${offset.value.y + (region.container.y + region.container.height - 20) * scale.value}px`,
    width: `${Math.max(1, region.clip.width * scale.value)}px` }
}
function scrollCode(region: DocumentCodeScrollRegion, value: number | number[]) {
  const target = scrollTarget.value
  if (typeof value !== 'number' || !target || props.disabled || props.inactive || target.source !== props.source || !sameDocumentBlockHost(target.host, props.host)) return
  emit('code-scroll', { source: target.source, key: region.key, value: Math.min(region.maxScroll, Math.max(0, value)) })
}
function finishCodeScroll() { const target = scrollTarget.value; scrollTarget.value = undefined; if (target && current(target)) emit('focus', target) }
function escape(event: KeyboardEvent) {
  if (event.key === 'Escape' && iconPicker.value) {
    event.preventDefault(); event.stopPropagation()
    const { target } = iconPicker.value
    iconPicker.value = undefined
    if (current(target)) emit('focus', target)
    return
  }
  if (event.key === 'Escape' && (moving.value || gesture.value || popMenus.value?.hasInteraction())) { event.preventDefault(); event.stopPropagation(); popMenus.value?.cancelInteraction(true); cancelInteraction() } }
function cancelInteraction() { cancelBlockDrag(); iconPicker.value = undefined; popMenus.value?.cancelInteraction(); scrollTarget.value = undefined; cancelGesture() }
watch([() => props.source, () => props.model], () => {
  cancelBlockDrag(); popMenus.value?.cancelInteraction(); scrollTarget.value = undefined; cancelGesture()
  const pending = iconPicker.value
  if (pending) void nextTick(() => {
    if (iconPicker.value === pending && !current(pending.target)) iconPicker.value = undefined
  })
}, { flush: 'post' })
watch([() => JSON.stringify(props.selection), () => JSON.stringify(props.host), () => props.disabled, () => props.inactive,
  () => props.viewport.zoom, () => props.viewport.width, () => props.viewport.height], cancelInteraction, { flush: 'sync' })
watch([() => tableBlockControl.value?.key, () => tableBlockControl.value?.context.disabled, () => context.value.userId,
  () => props.viewport.scrollLeft, () => props.viewport.scrollTop], () => { iconPicker.value = undefined; popMenus.value?.closeTableBlockMenu() }, { flush: 'sync' })
onDeactivated(cancelInteraction)
onUnmounted(() => { cancelInteraction(); window.removeEventListener('keydown', escape, true) })
watch(root, value => { if (value) window.addEventListener('keydown', escape, true) }, { flush: 'post' })
defineExpose({ cancelInteraction })
</script>

<template>
  <div ref="root" class="structured-overlay" :style="style" @pointerdown.stop @dblclick.stop @contextmenu.stop>
    <Button v-if="moveHandle" type="text" size="small" class="structured-move-block" :style="moveHandle.style"
      aria-label="拖动块" title="拖动块" @pointerdown="startBlockDrag" @click.prevent.stop><GripVertical :size="12" /></Button>
    <div v-if="moveLine" class="structured-move-line" :style="moveLine" aria-hidden="true" />
    <DocumentStructuredPopMenus ref="popMenus" :active="activeMenu" :decoration="decoration" :command-locked="tableCommandLocked" :toolbar-style="toolbarStyle" :paragraph="paragraphControl" :content-insert="contentInsert" :tables="tableControls" :table-block="tableBlockControl"
      :latex-state="latexState" :float-latex="floatLatex" :mobile-latex="mobileLatex"
      :mobile="viewport.width <= 640" :disabled="disabled" :capture-target="capture" :target-current="current"
      @command="request => emit('command', request)" @operation="request => emit('operation', request)" @focus="target => emit('focus', target)" />
    <Popover v-for="entry in calloutIcons" :key="entry.key" :open="iconPicker?.key === entry.key" trigger="click" placement="bottomLeft"
      destroy-on-hidden @open-change="open => changeIconPicker(entry.key, entry.blockId, open)">
      <template #content>
        <DocumentCharacterPicker v-if="iconPicker?.key === entry.key" mode="emoji" :active-emoji="entry.icon" :open="true"
          :disabled="disabled" @insert="intent => chooseCalloutIcon(entry.key, intent)" />
      </template>
      <Button type="text" class="structured-callout-icon" :style="entry.style" :data-document-callout-icon="entry.blockId"
        :aria-label="`更换标注图标 ${entry.icon}`" :aria-expanded="iconPicker?.key === entry.key" @pointerdown.prevent
        @contextmenu="changeIconPicker(entry.key, entry.blockId, false)" />
    </Popover>
    <!-- Canvas hit/resize handles are editor kernel geometry; menus and forms use antdv-next. -->
    <div v-for="handle in handles" :key="`${handle.container.blockId}:${handle.container.page}:${handle.container.sectionFragment}:${handle.index}`"
      class="structured-column-handle" :class="{ 'structured-column-handle--disabled': disabled, 'structured-column-handle--drag': handle === dragHandle }" :style="handleStyle(handle)"
      :data-document-column-group="handle.container.blockId" :data-document-column-boundary="handle.index"
      role="separator" aria-orientation="vertical" :aria-label="`调整第 ${handle.index + 1}、${handle.index + 2} 栏宽度`" :aria-disabled="disabled" :tabindex="disabled ? -1 : 0"
      @pointerdown="event => startGesture(handle.container, handle.index, event)" @keydown="event => keyboardResize(handle.container, handle.index, event)" />
    <div v-if="gesture?.preview" class="structured-column-guide" :style="guideStyle" aria-hidden="true" />
    <span v-for="(label, index) in dragLabels" :key="`column-width-${index}`" class="structured-column-label" :style="label.style" aria-hidden="true">{{ label.percentage }}%</span>
    <div v-for="region in codeRegions" :key="`${region.key}:${region.container.page}:${region.container.sectionFragment}:${region.container.y}`"
      class="structured-code-scroll" :style="codeStyle(region)" data-document-code-scroll :data-document-code-block="region.container.blockId" @pointerdown="captureScroll" @focusin="captureScroll">
      <Slider :value="Math.min(region.maxScroll, codeScrollOffsets[region.key] ?? 0)" :min="0" :max="region.maxScroll" :step="1" :disabled="inputBusy"
        :vertical="!!region.vertical" :reverse="region.vertical === 'down'"
        :aria-label="region.vertical ? '代码块垂直滚动' : '代码块水平滚动'" :aria-label-for-handle="region.vertical ? '代码块垂直滚动' : '代码块水平滚动'"
        :tooltip="{ open: false }" @update:value="value => scrollCode(region, value)" @change-complete="finishCodeScroll" />
    </div>
  </div>
</template>

<style scoped>
.structured-overlay .structured-move-block { position: absolute; cursor: grab; pointer-events: auto; touch-action: none; padding: 0; border: 0; width: 10px; min-width: 0; height: 16px; }
.structured-overlay .structured-move-block:active { cursor: grabbing; }
.structured-move-line { position: absolute; z-index: 10000; height: 2px; background: var(--structured-primary); border-radius: 999px; pointer-events: none; }
.structured-overlay { position: absolute; inset: 0; z-index: 4; pointer-events: none; color: var(--structured-text); }
.structured-callout-icon { position: absolute; pointer-events: auto; padding: 0; min-width: 0; border: 0; cursor: pointer; }
.structured-callout-icon:focus-visible { outline: 1px solid var(--structured-primary); }
.structured-column-handle { position: absolute; cursor: col-resize; pointer-events: auto; touch-action: none; }
.structured-column-handle::after { content: ''; position: absolute; left: var(--column-bar-left); width: var(--column-bar-width); height: 100%; background: #1a73e8; opacity: 0; }
.structured-column-handle:hover::after, .structured-column-handle:focus-visible::after { opacity: .9; }
.structured-column-handle.structured-column-handle--drag::after { opacity: .36; }
.structured-column-handle:focus-visible { outline: 1px solid var(--structured-primary); }
.structured-column-handle--disabled { pointer-events: none; }
.structured-column-guide { position: absolute; background: #1a73e8; opacity: .9; }
.structured-column-label { position: absolute; transform-origin: right top; padding: 0 6px; height: 22px; border-radius: 5px; background: #9ca3af; color: #fff; font: 600 12px/22px Arial, sans-serif; }
.structured-code-scroll { position: absolute; pointer-events: auto; }
.structured-code-scroll :deep(.ant-slider) { margin: 0 5px; }
</style>
