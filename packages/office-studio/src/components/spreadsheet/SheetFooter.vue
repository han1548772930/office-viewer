<script setup lang="ts">
import WorkbenchZoomInput from '../WorkbenchZoomInput.vue'
import WorkbenchZoomSlider from '../WorkbenchZoomSlider.vue'
import { SHEET_VIEW_ZOOM_PRESETS } from '../../domain/view-zoom.ts'
import { computed, h, inject, nextTick, onMounted, onUnmounted, ref, watch } from 'vue'
import { Button, Dropdown, Tooltip, theme } from 'antdv-next'
import '../../platform/ribbon/office-menu-popup.css'
import { ChevronDown, ChevronLeft, ChevronRight, Crosshair, Grid2X2, List, Lock, MoreHorizontal, Plus, ZoomIn, ZoomOut } from 'lucide-vue-next'
import type { ExcelSheetView } from '../../services/excelViewAdapter'
import { formatSelectionStatistic, selectSelectionStatistic, visibleSheetMenuEntries } from '../../features/sheet-workbench/sheet-workbench'
import type { calculateSelectionStatistics, SelectionStatisticType } from '../../features/sheet-workbench/sheet-workbench'
import { createSheetTabMenu } from './sheet-tab-menu.ts'
import { OfficeTranslatorKey, useOfficeRegion } from '../../i18n/office-i18n.ts'
import { sheetTabDropOrder } from '../../features/sheet-workbench/sheet-tab-drag-sort.ts'
import { sheetTabNavigationIndex, snapshotSheetTabOwner, sameSheetTabOwner } from '../../features/sheet-workbench/sheet-tab-navigation.ts'
import type { WorksheetLifecycleCommandInput } from '../../features/sheet-workbench/sheet-worksheet-lifecycle.ts'
import SheetTabColorDialog from './SheetTabColorDialog.vue'
import { SHEET_CROSSHAIR_OPERATIONS, type SheetCrosshairState, type SheetCrosshairSwatch } from '../../features/sheet-crosshair/crosshair-highlight.ts'
import { useWorkbenchThemeColorTokens } from '../../platform/workbench-theme-colors'
import { parseColor } from '../../rendering/geometry'
import { sheetGridlinePaint } from '../../rendering/spreadsheet/gridline-paint'

const props = defineProps<{ sheets: ExcelSheetView[]; sheetOrder?: readonly string[]; structureEditable?: boolean; workbookId?: string; revision?: number; historyGeneration?: number; activeSheetId: string; embeddedTab?: boolean; zoom: number; statistics: ReturnType<typeof calculateSelectionStatistics>; numberFormat?: string;
  gridlines?: { visible: boolean; disabled: boolean }; crosshair?: SheetCrosshairState; crosshairPalette?: readonly SheetCrosshairSwatch[]; editorOwner?: string; activationBlocked?: boolean; zoomBlocked?: boolean; getZoomOwner: () => unknown }>()
const emit = defineEmits<{
  (event: 'activate', id: string): void
  (event: 'add'): void
  (event: 'rename', id: string): void
  (event: 'copy', id: string): void
  (event: 'move', id: string, order: number): void
  (event: 'tab-color', id: string, color: string, context?: WorksheetLifecycleCommandInput): void
  (event: 'protect-sheet', id: string): void
  (event: 'unprotect-sheet', id: string): void
  (event: 'delete', id: string): void
  (event: 'hide', id: string): void
  (event: 'show', id: string): void
  (event: 'view-command', id: string, input?: unknown): void
  (event: 'update:zoom', value: number): void
}>()
const tabs = ref<HTMLElement | null>(null)
const crosshairPaletteOpen = ref(false)
watch(() => [props.workbookId, props.activeSheetId, props.embeddedTab], () => { crosshairPaletteOpen.value = false })
const { token } = theme.useToken()
const palette = useWorkbenchThemeColorTokens()
const footerTheme = computed(() => {
  const named = palette.value, dark = named && token.value.colorBgContainer.toLowerCase() === named['gray.800']?.toLowerCase()
  return {
    '--sheet-footer-bg': token.value.colorBgContainer, '--sheet-footer-text': token.value.colorText,
    '--sheet-footer-border': named?.[dark ? 'gray.600' : 'gray.200'] ?? token.value.colorBorder,
    '--sheet-tab-active-bg': named?.[dark ? 'gray.700' : 'gray.0'] ?? token.value.colorBgContainer,
    '--sheet-tab-active-text': named?.['primary.700'] ?? token.value.colorPrimaryActive,
    '--sheet-tab-hover-bg': named?.[dark ? 'gray.700' : 'gray.100'] ?? token.value.colorFillTertiary,
    '--sheet-tab-focus': named?.['primary.500'] ?? token.value.colorPrimaryBorder,
  }
})
function tabStyle(sheet: ExcelSheetView) {
  if (!sheet.tabColor) return undefined
  const [red, green, blue] = parseColor(sheetGridlinePaint(sheet.tabColor)), dark = (red * .299 + green * .587 + blue * .114) * 255 < 128
  return { '--sheet-tab-color': sheet.tabColor, '--sheet-tab-color-text': palette.value?.[dark ? 'gray.0' : 'gray.900'] ?? (dark ? '#ffffff' : token.value.colorText) }
}
const translate = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const preferredStatistic = ref<SelectionStatisticType>('SUM')
const visibleSheets = computed(() => props.sheets.filter(sheet => sheet.visible !== false))
const sheetOrder = computed(() => props.sheetOrder ?? props.sheets.map(sheet => sheet.id))
const draggingTab = ref<{ id: string; order: string } | null>(null)
const tabDrop = ref<{ id: string; after: boolean } | null>(null)
const tabColorRequest = ref<{ sheetId: string; name: string; color?: string; context: WorksheetLifecycleCommandInput } | null>(null)

function openTabColor(id: string) {
  const sheet = props.sheets.find(candidate => candidate.id === id)
  if (!sheet) return
  tabColorRequest.value = { sheetId: id, name: sheet.name, color: sheet.tabColor,
    context: { unitId: props.workbookId, expectedRevision: props.revision, expectedHistoryGeneration: props.historyGeneration,
      ...(props.workbookId ? { host: { unitId: props.workbookId, sheetId: props.activeSheetId } } : {}) } }
}
function confirmTabColor(color: string) {
  const request = tabColorRequest.value
  if (!request || request.context.unitId !== props.workbookId) return
  const sheet = props.sheets.find(candidate => candidate.id === request.sheetId)
  if (!sheet || sheet.tabColor !== request.color || request.context.host && request.context.host.sheetId !== props.activeSheetId) return
  emit('tab-color', request.sheetId, color, request.context)
  tabColorRequest.value = null
}
function restoreTabFocus() {
  void nextTick(() => tabs.value?.querySelector<HTMLButtonElement>('[aria-selected="true"]')?.focus())
}
watch(() => [props.workbookId, props.activeSheetId, props.revision, props.sheets], () => {
  const request = tabColorRequest.value
  if (request && (request.context.unitId !== props.workbookId || request.context.expectedRevision !== props.revision
    || request.context.host && request.context.host.sheetId !== props.activeSheetId
    || props.sheets.find(sheet => sheet.id === request.sheetId)?.tabColor !== request.color)) tabColorRequest.value = null
})

function startTabDrag(event: DragEvent, id: string) {
  if (props.structureEditable === false) { event.preventDefault(); return }
  draggingTab.value = { id, order: JSON.stringify(sheetOrder.value) }
  tabDrop.value = null
  if (event.dataTransfer) { event.dataTransfer.effectAllowed = 'move'; event.dataTransfer.setData('text/plain', id) }
}
function overTabDrag(event: DragEvent, id: string) {
  if (!draggingTab.value) return
  event.preventDefault()
  if (event.dataTransfer) event.dataTransfer.dropEffect = 'move'
  const element = event.currentTarget
  if (!(element instanceof HTMLElement)) return
  const bounds = element.getBoundingClientRect()
  const rtl = getComputedStyle(element).direction === 'rtl'
  tabDrop.value = { id, after: rtl ? event.clientX < bounds.left + bounds.width / 2 : event.clientX > bounds.left + bounds.width / 2 }
  if (tabs.value) {
    const viewport = tabs.value.getBoundingClientRect()
    if (event.clientX < viewport.left + 24) tabs.value.scrollBy({ left: -16 })
    else if (event.clientX > viewport.right - 24) tabs.value.scrollBy({ left: 16 })
  }
}
function endTabDrag() { draggingTab.value = null; tabDrop.value = null }
function dropTab(event: DragEvent, id: string) {
  const drag = draggingTab.value, drop = tabDrop.value
  if (!drag) return
  event.preventDefault()
  endTabDrag()
  if (props.structureEditable === false || drag.order !== JSON.stringify(sheetOrder.value) || !drop || drop.id !== id) return
  const order = sheetTabDropOrder(sheetOrder.value, visibleSheets.value.map(sheet => sheet.id), drag.id, id, drop.after)
  if (order !== undefined && order >= 0 && order !== sheetOrder.value.indexOf(drag.id)) emit('move', drag.id, order)
}
const menuEntries = computed(() => visibleSheetMenuEntries(props.sheets, props.activeSheetId))
const statistic = computed(() => selectSelectionStatistic(props.statistics, preferredStatistic.value))
const region = useOfficeRegion()
function statisticCaption(item: NonNullable<typeof statistic.value>) { return formatSelectionStatistic(item, { locale: region.value, numberFormat: props.numberFormat }) }
const statisticsMenu = computed(() => ({
  items: props.statistics.items.map(item => ({ key: item.id, label: statisticCaption(item) })),
  selectedKeys: statistic.value ? [statistic.value.id] : [],
  onClick: ({ key }: { key: string | number }) => {
    const item = props.statistics.items.find(candidate => candidate.id === key)
    if (item) preferredStatistic.value = item.id
  },
}))
const allSheetsMenu = computed(() => ({
  items: menuEntries.value.filter(sheet => !sheet.hidden || props.structureEditable !== false).map(sheet => ({ key: sheet.id, label: h('span', { 'data-ribbon-editor-owner': props.editorOwner },
    `${sheet.name}${sheet.hidden ? '（隐藏，点击显示）' : ''}`), disabled: props.activationBlocked })),
  selectedKeys: [props.activeSheetId],
  onClick: ({ key }: { key: string | number }) => {
    if (props.activationBlocked) return
    const sheet = menuEntries.value.find(entry => entry.id === String(key))
    if (sheet?.hidden && props.structureEditable !== false) emit('show', sheet.id)
    else if (sheet && !sheet.hidden) emit('activate', sheet.id)
  },
}))

function sheetMenu(id: string) {
  const targetSheet = props.sheets.find(sheet => sheet.id === id)
  return createSheetTabMenu(id, visibleSheets.value.length, Boolean(targetSheet?.worksheetProtection), translate, {
    rename: sheetId => emit('rename', sheetId),
    copy: sheetId => emit('copy', sheetId),
    protect: sheetId => emit('protect-sheet', sheetId),
    unprotect: sheetId => emit('unprotect-sheet', sheetId),
    setColor: (sheetId, color) => emit('tab-color', sheetId, color),
    customColor: openTabColor,
    hide: sheetId => emit('hide', sheetId),
    delete: sheetId => emit('delete', sheetId),
  }, props.structureEditable !== false)
}

function onTabKeydown(event: KeyboardEvent, index: number) {
  if (props.activationBlocked || event.defaultPrevented || event.isComposing || event.keyCode === 229) return
  const sheets = visibleSheets.value
  const next = sheetTabNavigationIndex(sheets.length, index, event.key)
  if (next === undefined) return
  event.preventDefault()
  event.stopPropagation()
  const sheet = sheets[next]
  const root = tabs.value, owner = snapshotSheetTabOwner(props.getZoomOwner())
  if (!sheet || !root?.isConnected) return
  // The source focuses the candidate tab before requesting activation; avoid a
  // delayed callback that could focus a replacement workbench or new input.
  root.querySelectorAll<HTMLButtonElement>('[role="tab"]')[next]?.focus()
  if (root !== tabs.value || !root.isConnected || !sameSheetTabOwner(owner, props.getZoomOwner())) return
  if (sheet.id !== props.activeSheetId) emit('activate', sheet.id)
}

const canScrollLeft = ref(false)
const canScrollRight = ref(false)
let observer: ResizeObserver | undefined
function measureTabs() {
  const element = tabs.value
  if (!element) return
  canScrollLeft.value = element.scrollLeft > 1
  canScrollRight.value = element.scrollLeft + element.clientWidth < element.scrollWidth - 1
}
function scrollTabs(direction: -1 | 1) { tabs.value?.scrollBy({ left: direction * 160, behavior: 'smooth' }) }
watch(() => [props.activeSheetId, props.sheets.map(sheet => `${sheet.id}:${sheet.name}:${sheet.visible}`).join('|')], () => {
  void nextTick(() => {
    const active = tabs.value?.querySelector<HTMLButtonElement>('[aria-selected="true"]')
    if (active && tabs.value) {
      if (active.offsetLeft < tabs.value.scrollLeft) tabs.value.scrollLeft = active.offsetLeft
      else if (active.offsetLeft + active.offsetWidth > tabs.value.scrollLeft + tabs.value.clientWidth) tabs.value.scrollLeft = active.offsetLeft + active.offsetWidth - tabs.value.clientWidth
    }
    measureTabs()
  })
})
onMounted(() => { if (tabs.value) { observer = new ResizeObserver(measureTabs); observer.observe(tabs.value); measureTabs() } })
onUnmounted(() => { observer?.disconnect(); endTabDrag() })
</script>

<template>
  <footer class="sheet-bar" :style="footerTheme" :data-ribbon-editor-owner="editorOwner" data-testid="sheet-footer" @keydown.stop>
    <div class="sheet-navigation">
      <Tooltip title="添加工作表"><Button type="text" size="small" aria-label="添加工作表" :disabled="structureEditable === false" @click="emit('add')"><Plus :size="17" /></Button></Tooltip>
      <Dropdown :trigger="['click']" placement="topLeft" :menu="allSheetsMenu" :classes="{ root: 'office-command-menu' }"><Button type="text" size="small" aria-label="所有工作表" :data-ribbon-editor-owner="editorOwner"><List :size="16" /></Button></Dropdown>
      <div ref="tabs" class="sheet-tabs" role="tablist" aria-label="工作表" @scroll="measureTabs">
        <Dropdown v-for="(sheet, index) in visibleSheets" :key="sheet.id" :trigger="['contextmenu']" placement="topLeft" :menu="sheetMenu(sheet.id)" :classes="{ root: 'office-command-menu' }">
          <Button class="sheet-tab" :class="{ active: activeSheetId === sheet.id, dragging: draggingTab?.id === sheet.id, 'drop-before': tabDrop?.id === sheet.id && !tabDrop.after, 'drop-after': tabDrop?.id === sheet.id && tabDrop.after }" :style="tabStyle(sheet)" type="text" html-type="button" role="tab" :aria-label="sheet.name" :aria-selected="activeSheetId === sheet.id" :tabindex="activeSheetId === sheet.id ? 0 : -1" :disabled="activationBlocked" :data-sheet-id="sheet.id" :draggable="structureEditable !== false" @dragstart="startTabDrag($event, sheet.id)" @dragover="overTabDrag($event, sheet.id)" @drop="dropTab($event, sheet.id)" @dragend="endTabDrag" @click="emit('activate', sheet.id)" @dblclick="structureEditable !== false && emit('rename', sheet.id)" @keydown="onTabKeydown($event, index)"><Lock v-if="sheet.nativeProtection?.flags.sheet || sheet.worksheetProtection || sheet.rangeProtectionRules?.length" :size="12" aria-label="工作表包含保护规则" /><span>{{ sheet.name }}</span></Button>
        </Dropdown>
      </div>
      <div v-if="canScrollLeft || canScrollRight" class="sheet-scroll-controls">
        <Button type="text" size="small" aria-label="向左滚动工作表" :disabled="!canScrollLeft" @click="scrollTabs(-1)"><ChevronLeft :size="14" /></Button>
        <Button type="text" size="small" aria-label="向右滚动工作表" :disabled="!canScrollRight" @click="scrollTabs(1)"><ChevronRight :size="14" /></Button>
      </div>
    </div>
    <Dropdown v-if="statistic && !embeddedTab" :trigger="['click']" placement="topRight" :menu="statisticsMenu" :classes="{ root: 'office-command-menu' }">
      <Button class="selection-statistic" type="text" size="small" aria-label="选区统计" :title="statisticCaption(statistic)"><span class="statistic-caption">{{ statisticCaption(statistic) }}</span><span class="statistic-compact" aria-hidden="true">Σ</span><ChevronDown :size="12" /></Button>
    </Dropdown>
    <Dropdown :trigger="['click']" placement="topRight" :menu="sheetMenu(activeSheetId)" :classes="{ root: 'office-command-menu' }"><Button class="sheet-menu" type="text" size="small" aria-label="工作表操作"><MoreHorizontal :size="16" /></Button></Dropdown>
    <div v-if="!embeddedTab" class="sheet-footer-views" :data-ribbon-editor-owner="editorOwner">
      <template v-if="crosshair">
        <Tooltip title="十字高亮">
          <Button type="text" size="small" aria-label="底栏十字高亮" :aria-pressed="crosshair.enabled"
            @click="emit('view-command', SHEET_CROSSHAIR_OPERATIONS.toggle)"><Crosshair :size="15" /></Button>
        </Tooltip>
        <Dropdown v-model:open="crosshairPaletteOpen" :trigger="['click']" placement="topRight" :menu="{ items: [] }">
          <Button type="text" size="small" class="sheet-footer-palette-trigger" aria-label="底栏十字高亮颜色" :aria-expanded="crosshairPaletteOpen"><ChevronDown :size="11" /></Button>
          <template #popupRender>
            <div class="sheet-footer-palette" role="group" aria-label="十字高亮颜色" :style="footerTheme" :data-ribbon-editor-owner="editorOwner"
              @keydown.esc.stop.prevent="crosshairPaletteOpen = false">
              <Tooltip v-for="swatch in crosshairPalette" :key="swatch.token" :title="swatch.label">
                <Button size="small" :aria-label="swatch.label" :aria-pressed="crosshair.token === swatch.token"
                  @click="crosshairPaletteOpen = false; emit('view-command', SHEET_CROSSHAIR_OPERATIONS.setColor, { value: swatch.token })">
                  <span class="sheet-footer-swatch" :style="{ background: swatch.color }" />
                </Button>
              </Tooltip>
            </div>
          </template>
        </Dropdown>
      </template>
      <Tooltip v-if="gridlines" title="网格线">
        <Button type="text" size="small" aria-label="底栏网格线" :disabled="gridlines.disabled" :aria-pressed="gridlines.visible"
          @click="emit('view-command', 'sheet.command.toggle-gridlines')"><Grid2X2 :size="15" /></Button>
      </Tooltip>
    </div>
    <div v-if="!embeddedTab" class="sheet-zoom">
      <Tooltip title="缩小"><Button type="text" size="small" aria-label="缩小工作表" :disabled="zoomBlocked || zoom <= 10" @click="emit('update:zoom', Math.max(10, zoom - 10))"><ZoomOut :size="15" /></Button></Tooltip>
      <WorkbenchZoomSlider class="zoom-slider" :get-owner="getZoomOwner" label="工作表缩放" :disabled="zoomBlocked" :value="zoom" @change="value => emit('update:zoom', value)" />
      <Tooltip title="恢复 100%"><Button type="text" size="small" class="zoom-value" aria-label="恢复工作表缩放" :disabled="zoomBlocked" @click="emit('update:zoom', 100)">{{ zoom }}%</Button></Tooltip>
      <Tooltip title="放大"><Button type="text" size="small" aria-label="放大工作表" :disabled="zoomBlocked || zoom >= 400" @click="emit('update:zoom', Math.min(400, zoom + 10))"><ZoomIn :size="15" /></Button></Tooltip>
      <WorkbenchZoomInput :get-owner="getZoomOwner" :value="zoom" :presets="SHEET_VIEW_ZOOM_PRESETS" :disabled="zoomBlocked" label="工作表缩放百分比" @change="value => emit('update:zoom', value)" />
    </div>
    <SheetTabColorDialog :request="tabColorRequest" @confirm="confirmTabColor" @cancel="tabColorRequest = null" @closed="restoreTabFocus" />
  </footer>
</template>

<style scoped>
.sheet-bar { display: flex; box-sizing: border-box; flex: 0 0 36px; min-width: 0; height: 36px; align-items: center; gap: 4px; border-top: 1px solid var(--sheet-footer-border); padding: 0 8px; color: var(--sheet-footer-text); background: var(--sheet-footer-bg); }
.sheet-navigation { display: flex; flex: 1; min-width: 0; height: 100%; align-items: center; }
.sheet-bar :deep(.ant-btn) { display: inline-flex; flex-shrink: 0; height: 28px; align-items: center; justify-content: center; padding: 0 6px; color: var(--sheet-footer-text); font-size: 12px; }
.sheet-tabs { position: relative; display: flex; min-width: 0; height: 100%; flex: 1; align-items: stretch; overflow-x: auto; scrollbar-width: none; }
.sheet-tabs::-webkit-scrollbar { display: none; }
.sheet-tab.ant-btn { display: flex; flex-shrink: 0; height: calc(100% - 8px); margin: 4px; align-items: center; border: 0; border-radius: 4px; border-right: 1px solid transparent; border-left: 1px solid transparent; padding: 0 8px; color: var(--sheet-tab-color-text, var(--sheet-footer-text)); background: var(--sheet-tab-color, transparent); cursor: pointer; font: inherit; font-size: 12px; font-weight: 500; white-space: nowrap; transition: background-color 150ms, color 150ms, box-shadow 150ms; }
.sheet-tab.ant-btn:hover { background: var(--sheet-tab-color, var(--sheet-tab-hover-bg)); }
.sheet-tab.ant-btn.active { color: var(--sheet-tab-active-text); background: var(--sheet-tab-active-bg); box-shadow: inset 0 -2px 0 var(--sheet-tab-color, transparent), 0 1px 3px rgb(0 0 0 / 10%); font-weight: 500; }
.sheet-tab.ant-btn.dragging { opacity: 0.6; }
.sheet-tab.ant-btn.drop-before { border-inline-start-color: var(--sheet-tab-active-text); }
.sheet-tab.ant-btn.drop-after { border-inline-end-color: var(--sheet-tab-active-text); }
.sheet-tab:focus-visible { outline: 2px solid var(--sheet-tab-focus); outline-offset: -3px; }
.sheet-scroll-controls, .sheet-zoom { display: flex; flex-shrink: 0; align-items: center; }
.selection-statistic { max-width: 230px; }
.statistic-caption { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.statistic-compact { display: none; }
.sheet-menu { border-right: 1px solid var(--sheet-footer-border); border-radius: 0; }
.sheet-footer-views { display: flex; flex-shrink: 0; align-items: center; }
.sheet-footer-views button[aria-pressed="true"] { background: var(--sheet-tab-active-bg); color: var(--sheet-tab-active-text); }
.sheet-footer-views .sheet-footer-palette-trigger { padding-inline: 2px; }
.sheet-footer-palette { display: grid; grid-template-columns: repeat(8, 24px); gap: 2px; padding: 6px; border: 1px solid var(--sheet-footer-border); border-radius: 6px; background: var(--sheet-footer-bg); }
.sheet-footer-palette button { display: grid; width: 24px; height: 24px; place-items: center; padding: 2px; }
.sheet-footer-palette button[aria-pressed="true"] { border-color: var(--sheet-tab-active-text); }
.sheet-footer-swatch { display: block; width: 16px; height: 16px; border-radius: 2px; }
.zoom-slider { width: 88px; margin: 0 8px; }
.zoom-value { min-width: 43px; font-variant-numeric: tabular-nums; }
@media (max-width: 900px) { .zoom-slider { display: none; } }
@media (max-width: 600px) { .statistic-caption { display: none; } .statistic-compact { display: inline; } .sheet-bar { gap: 1px; padding: 0 3px; } }
</style>
