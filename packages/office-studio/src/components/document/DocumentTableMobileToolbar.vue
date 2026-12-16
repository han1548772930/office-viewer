<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, ref, useId, watch } from 'vue'
import { Button, Drawer, Menu, Tabs, theme } from 'antdv-next'
import { ChevronDown, ChevronLeft, ChevronRight, ChevronUp, Palette } from 'lucide-vue-next'
import type { DocumentTablePanelSurface } from './document-table-panel-viewport'
import type { DocumentModel } from '../../domain/model'
import type { DocumentCommand } from '../../features/document/commands/document-commands'
import type { DocumentTableActionState } from '../../features/document/commands/table-commands'
import { DOCUMENT_TABLE_COMMAND_IDS, type DocumentTableCommand } from '../../features/document/commands/table-command-types'
import type { DocumentTableCellRange } from '../../features/document/model/document-table-grid'
import type { DocumentSelection, DocumentTableViewSelection, RunPatch } from '../../features/document/model/document-model'
import { documentUsesTraditionalPagination } from '../../features/document/model/document-paragraph-pagination'
import type { DocumentPermissionContext } from '../../features/document/permissions/document-permissions'
import { createRibbonMenuModel, ribbonMenuInvocation } from '../../platform/ribbon/ribbon-command-menu'
import type { RibbonItem } from '../../platform/ribbon/ribbon-schema'
import RibbonEditableSelect from '../../platform/ribbon/RibbonEditableSelect.vue'
import DocumentColorControl from './DocumentColorControl.vue'
import { DOCUMENT_TABLE_DEFAULT_BORDER } from '../../features/document/model/document-table-style'
import { DOCUMENT_STANDARD_COLORS, documentColorParams, documentColorPreview, type DocumentColorParams } from '../../features/document/services/document-colors'
import DocumentTableFloatingBorderPanel from './DocumentTableFloatingBorderPanel.vue'
import DocumentTableFloatingTextPanel from './DocumentTableFloatingTextPanel.vue'
import { documentCommandFromRibbon } from './document-ribbon'
import { createDocumentTableRibbon } from './document-table-ribbon'
import { documentTableMobileActions, tableDrawerPercent, tableDrawerRelease, type TableDrawerSnap } from './document-table-mobile-tools'

type Border = NonNullable<Extract<DocumentTableCommand, { id: 'doc.command.table-set-border' }>['border']>
const props = defineProps<{ model: DocumentModel; selection: DocumentSelection; noteView?: DocumentTableViewSelection; permission: DocumentPermissionContext;
  tableId: string; range: DocumentTableCellRange; marks: RunPatch; align?: string; vertical: 'top' | 'center' | 'bottom';
  border?: Border; background?: string; defaultTextColor: string; textAvailable: boolean;
  fontFamily: RibbonItem; fontSize: RibbonItem; commandLocked?: (id: string) => boolean;
  commandState: (command: DocumentTableCommand) => DocumentTableActionState; popupContainer: () => HTMLElement }>()
const emit = defineEmits<{ command: [command: DocumentCommand, restoreFocus: boolean]; 'font-family': [value: string | number];
  'font-size': [value: string | number]; focus: []; panel: [surface?: DocumentTablePanelSurface] }>()
const id = useId()
const { token } = theme.useToken()
const drawer = ref<'style' | 'layout'>()
const activeStyle = ref(props.noteView ? 'cell' : 'text')
const popup = ref<string>()
const paletteRoot = ref<HTMLElement>()
const styleRoot = ref<HTMLElement>()
type ColorKey = 'color' | 'highlight' | 'background' | 'border'
const colorKey = ref<ColorKey>()
const target = computed(() => ({ tableId: props.tableId, range: props.range }))
const colors = computed(() => {
  const line = props.border?.color ?? DOCUMENT_TABLE_DEFAULT_BORDER.color
  const fields = activeStyle.value === 'text' ? [
    { key: 'color', title: '文字颜色', current: props.marks.color, fallback: props.defaultTextColor, enabled: props.textAvailable },
    { key: 'highlight', title: '文本高亮颜色', current: props.marks.highlight, fallback: '#ffff00', enabled: props.textAvailable },
  ] as const : [
    { key: 'background', title: '背景色', current: props.background, fallback: '#ffffff',
      enabled: props.commandState({ id: 'doc.command.table-set-background', ...target.value, color: props.background ?? '#ffffff' }).available },
    { key: 'border', title: '边框颜色', current: props.border?.color, fallback: DOCUMENT_TABLE_DEFAULT_BORDER.color,
      enabled: props.commandState({ id: 'doc.command.table-set-border-color', ...target.value, color: line }).available },
  ] as const
  return fields.map(item => {
    const field = item.key === 'highlight' || item.key === 'background' ? 'highlight' as const : 'color' as const
    return { ...item, field, preview: documentColorPreview(field, item.current, item.fallback) }
  })
})
const palette = computed(() => colors.value.find(item => item.key === colorKey.value))
function openPalette(key: ColorKey) {
  popup.value = undefined
  colorKey.value = key
  void nextTick(() => paletteRoot.value?.querySelector<HTMLElement>('button:not(:disabled)')?.focus({ preventScroll: true }))
}
function backToStyle() {
  const key = colorKey.value
  colorKey.value = undefined
  popup.value = undefined
  void nextTick(() => styleRoot.value?.querySelector<HTMLElement>(`[data-table-color="${key}"]`)?.focus({ preventScroll: true }))
}
function paletteEscape(event: KeyboardEvent) {
  if (event.defaultPrevented || event.isComposing || event.keyCode === 229 || popup.value) return
  event.preventDefault()
  event.stopPropagation()
  backToStyle()
}
function applyColor(params?: DocumentColorParams) {
  const item = palette.value
  if (!item?.enabled || !params) return
  const value = params.patch[item.field]
  if (typeof value !== 'string' && !params.clearFields?.includes(item.field)) return
  const color = typeof value === 'string' ? value : null
  if (item.key === 'background') emit('command', { id: 'doc.command.table-set-background', ...target.value, color }, false)
  else if (item.key === 'border') emit('command', { id: 'doc.command.table-set-border-color', ...target.value, color }, false)
  else emit('command', { id: 'doc.command.format-text', ...params }, false)
}
const remove = computed<DocumentTableCommand>(() => ({ id: 'doc.command.table-delete', ...target.value }))
const snap = ref<TableDrawerSnap>('compact')
const draggingPercent = ref<number>()
const heightUnit = globalThis.CSS?.supports('height', '1dvh') ? 'dvh' : 'vh'
const drawerSize = computed(() => `${draggingPercent.value ?? tableDrawerPercent(snap.value)}${heightUnit}`)
let drag: { pointer: number; y: number; current: number; time: number; height: number; moved: boolean } | undefined
let suppressClick = false
const panelMarker = ref<HTMLElement>()
watch([drawer, panelMarker, draggingPercent], () => {
  const element = drawer.value && panelMarker.value?.closest<HTMLElement>('.ant-drawer-content-wrapper')
  emit('panel', element ? { element, dragging: draggingPercent.value !== undefined } : undefined)
}, { flush: 'post' })
onBeforeUnmount(() => emit('panel', undefined))
function beginResize(event: PointerEvent) {
  const button = event.currentTarget as HTMLElement
  const view = button.ownerDocument.defaultView
  if (drag || !view || event.button !== 0 || !event.isPrimary) return
  suppressClick = false
  // Embedded WebViews can expose Pointer Events without capture support.
  try { button.setPointerCapture(event.pointerId) } catch { /* keep local pointer events */ }
  drag = { pointer: event.pointerId, y: event.clientY, current: event.clientY, time: performance.now(), height: view.innerHeight, moved: false }
}
function resize(event: PointerEvent) {
  if (!drag || drag.pointer !== event.pointerId) return
  const delta = event.clientY - drag.y
  drag.current = event.clientY
  drag.moved ||= Math.abs(delta) > 6
  draggingPercent.value = tableDrawerPercent(snap.value, delta, drag.height)
}
function endResize(event: PointerEvent) {
  if (!drag || drag.pointer !== event.pointerId) return
  const previous = drag, percent = draggingPercent.value ?? tableDrawerPercent(snap.value)
  drag = undefined
  draggingPercent.value = undefined
  suppressClick = previous.moved
  if (!previous.moved) return
  const endY = event.type === 'pointerup' ? event.clientY : previous.current
  const result = tableDrawerRelease(snap.value, endY - previous.y, performance.now() - previous.time, percent)
  if (result === 'closed') close(true)
  else snap.value = result
}
function toggleSnap(event: MouseEvent) {
  if (suppressClick && event.detail) { suppressClick = false; return }
  snap.value = snap.value === 'compact' ? 'expanded' : 'compact'
}
const layout = computed(() => {
  if (drawer.value !== 'layout') return createRibbonMenuModel([])
  const items = createDocumentTableRibbon({ model: props.model, selection: props.selection, noteTable: props.noteView, permission: props.permission,
    mode: documentUsesTraditionalPagination(props.model) ? 'traditional' : 'modern', floatingToolbarOpen: false,
    disabledCommands: DOCUMENT_TABLE_COMMAND_IDS.filter(id => props.commandLocked?.(id)) })?.groups.flatMap(group => group.items) ?? []
  return createRibbonMenuModel(documentTableMobileActions(items))
})
const branchId = ref<string>()
const branch = computed(() => layout.value.source.find(item => item.id === branchId.value && !item.disabled && !item.hidden))
const layoutPage = computed(() => {
  const page = branch.value?.children ?? layout.value.source.map(item => item.type === 'menu'
    ? { ...item, type: 'button' as const, children: undefined } : item)
  return createRibbonMenuModel(page)
})
function selectLayout(key: string | number) {
  const id = String(key)
  const item = layout.value.source.find(entry => entry.id === id)
  if (!branch.value && item?.type === 'menu') {
    if (!item.hidden && !item.disabled && item.children?.some(child => !child.hidden)) branchId.value = id
    return
  }
  if (!layoutPage.value.actions.has(id)) return
  const invocation = ribbonMenuInvocation(layout.value, id)
  const command = invocation && documentCommandFromRibbon(invocation.commandId, invocation.params)
  if (command) emit('command', command, false)
}
function setPopup(key: string, open: boolean) {
  if (open) popup.value = key
  else if (popup.value === key) popup.value = undefined
}
function close(restoreFocus: boolean) {
  drawer.value = undefined
  branchId.value = undefined
  colorKey.value = undefined
  popup.value = undefined
  drag = undefined
  suppressClick = false
  draggingPercent.value = undefined
  snap.value = 'compact'
  if (!restoreFocus) activeStyle.value = props.noteView ? 'cell' : 'text'
  if (restoreFocus) emit('focus')
}
watch([() => props.model.id, () => props.permission.userId, () => props.tableId, () => !!props.noteView, () => props.noteView?.pageAffinity], () => close(false))
watch(() => JSON.stringify(props.range), () => { popup.value = undefined })
watch(branch, current => { if (!current) branchId.value = undefined })
watch(activeStyle, () => { popup.value = undefined; colorKey.value = undefined })
watch(() => palette.value?.enabled, enabled => { if (colorKey.value && !enabled) backToStyle() })
</script>

<template>
  <Button v-if="!drawer" size="small" type="text" aria-label="表格样式" @click="drawer = 'style'">样式</Button>
  <Button v-if="!drawer" size="small" type="text" aria-label="表格布局" @click="drawer = 'layout'">布局</Button>
  <Button v-if="!drawer" size="small" type="text" danger aria-label="删除表格" :disabled="!commandState(remove).available" @click="emit('command', remove, true)">删除</Button>
  <Drawer :open="!!drawer" :title="palette?.title ?? branch?.title ?? (drawer === 'layout' ? '表格布局' : '表格样式')" placement="bottom" :size="drawerSize"
    :mask="false" :get-container="popupContainer" :focusable="{ focusTriggerAfterClose: false }" destroy-on-hidden @close="close(true)">
    <template #extra>
      <span ref="panelMarker" hidden aria-hidden="true" />
      <Button v-if="branch" type="text" aria-label="返回表格布局" @click="branchId = undefined"><ChevronLeft :size="18" /></Button>
      <Button v-if="palette" type="text" aria-label="返回表格样式" @click="backToStyle"><ChevronLeft :size="18" /></Button>
      <Button type="text" class="document-table-mobile-handle" :aria-expanded="snap === 'expanded'" :aria-label="snap === 'expanded' ? '收起表格面板' : '展开表格面板'"
        @pointerdown.stop="beginResize" @pointermove.stop="resize" @pointerup.stop="endResize" @pointercancel="endResize" @lostpointercapture="endResize" @click="toggleSnap">
        <ChevronDown v-if="snap === 'expanded'" :size="18" /><ChevronUp v-else :size="18" />
      </Button>
    </template>
    <Menu v-if="drawer === 'layout'" class="office-command-menu" :items="layoutPage.items" mode="inline" :selectable="false" @click="info => selectLayout(info.key)" />
    <div v-else-if="palette" ref="paletteRoot" class="document-table-mobile-palette" @keydown.esc="paletteEscape">
      <div class="document-table-mobile-swatches" :style="{ '--table-color-ring': token.colorPrimary, '--table-color-edge': token.colorBorder }">
        <Button v-for="color in DOCUMENT_STANDARD_COLORS" :key="color" type="text" :aria-label="color.toUpperCase()" :disabled="!palette.enabled"
          :aria-pressed="!!palette.current && palette.preview.toLowerCase() === color" @click="applyColor(documentColorParams(palette.field, color))">
          <span class="document-table-mobile-swatch" :style="{ backgroundColor: color }" />
        </Button>
      </div>
      <DocumentColorControl custom-only :title="palette.title" :field="palette.field" :icon="Palette" :default-color="palette.fallback" :selected-color="palette.current"
        :disabled="!palette.enabled" :open="popup === 'custom'" overflow @update:open="value => setPopup('custom', value)" @insert="applyColor" />
      <Button :disabled="!palette.enabled" @click="applyColor(documentColorParams(palette.field, null))">{{ palette.field === 'highlight' ? '无背景' : '自动颜色' }}</Button>
    </div>
    <div v-else-if="drawer === 'style'" ref="styleRoot" class="document-table-mobile-style"
      @keydown.esc="event => { if (!event.defaultPrevented && !event.isComposing && !popup) { event.stopPropagation(); close(true) } }">
      <Tabs v-if="!noteView" v-model:active-key="activeStyle" :items="[{ key: 'text', label: '文字格式' }, { key: 'cell', label: '单元格' }]" :animated="false" />
      <template v-if="!noteView && activeStyle === 'text'">
        <DocumentTableFloatingTextPanel :id="`${id}-mobile-text`" :table-id="tableId" :range="range" :marks="marks" :align="align" :vertical="vertical"
          :text-available="textAvailable" :clear-available="false" part="text" :command-state="commandState" @command="command => emit('command', command, false)">
          <template #fonts>
            <div class="document-table-mobile-formats">
              <RibbonEditableSelect :item="fontFamily" :input-id="`${id}-mobile-family`" :open="popup === 'family'" :measurement="false"
                @update:open="value => setPopup('family', value)" @execute="value => emit('font-family', value)" />
              <RibbonEditableSelect :item="fontSize" :input-id="`${id}-mobile-size`" :open="popup === 'size'" :measurement="false"
                @update:open="value => setPopup('size', value)" @execute="value => emit('font-size', value)" />
            </div>
          </template>
        </DocumentTableFloatingTextPanel>
      </template>
      <template v-else>
        <DocumentTableFloatingTextPanel :id="`${id}-mobile-cell`" :table-id="tableId" :range="range" :marks="marks" :vertical="vertical" :text-available="false"
          :clear-available="false" part="vertical" :command-state="commandState" @command="command => emit('command', command, false)" />
      </template>
      <div class="document-table-mobile-colors">
        <Button v-for="item in colors" :key="item.key" type="text" :aria-label="item.title" :data-table-color="item.key" :disabled="!item.enabled" @click="openPalette(item.key)">
          {{ item.title }}<span class="document-table-mobile-swatch" :style="{ backgroundColor: item.preview }" /><ChevronRight :size="16" />
        </Button>
      </div>
      <template v-if="activeStyle === 'cell'">
        <DocumentTableFloatingBorderPanel :id="`${id}-mobile-border`" :table-id="tableId" :range="range" :border="border" :command-state="commandState" mobile
          @command="command => emit('command', command, false)" />
      </template>
    </div>
  </Drawer>
</template>

<style scoped>
.document-table-mobile-colors, .document-table-mobile-palette { display: grid; gap: 4px; }
.document-table-mobile-colors :deep(.ant-btn) { justify-content: flex-start; }
.document-table-mobile-colors .document-table-mobile-swatch { margin-inline-start: auto; }
.document-table-mobile-swatch { box-sizing: border-box; display: block; width: 24px; max-width: 100%; height: 24px; border: 1px solid currentColor; border-radius: 6px; }
.document-table-mobile-palette { gap: 8px; padding-block-end: env(safe-area-inset-bottom, 0px); }
.document-table-mobile-swatches { display: grid; grid-template-columns: repeat(auto-fit, minmax(40px, 1fr)); gap: 8px; }
.document-table-mobile-swatches :deep(.ant-btn) { justify-self: center; width: 40px; height: 40px; padding: 0; border-radius: 8px; }
.document-table-mobile-swatches .document-table-mobile-swatch { width: 32px; height: 32px; border-color: transparent; }
.document-table-mobile-swatches :deep([aria-label="#FFFFFF"]) .document-table-mobile-swatch { border-color: var(--table-color-edge); }
.document-table-mobile-swatches :deep(.ant-btn[aria-pressed="true"]) { outline: 2px solid var(--table-color-ring); outline-offset: 2px; }
.document-table-mobile-handle { touch-action: none; cursor: ns-resize; }
.document-table-mobile-style :deep(.document-table-text-panel-row .ant-btn) { flex: 1; }
.document-table-mobile-style { display: grid; gap: 12px; --ribbon-selector-height: 32px; }
.document-table-mobile-formats { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; }
.document-table-mobile-formats > * { min-width: 88px; }
</style>
