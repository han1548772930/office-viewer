<script setup lang="ts">
import WorkbenchZoomInput from '../WorkbenchZoomInput.vue'
import WorkbenchZoomSlider from '../WorkbenchZoomSlider.vue'
import { SHEET_VIEW_ZOOM_PRESETS } from '../../domain/view-zoom.ts'
import { computed, h, inject, nextTick, onMounted, onUnmounted, ref, shallowRef, watch } from 'vue'
import { Button, Dropdown, Tooltip, theme } from 'antdv-next'
import '../../platform/ribbon/office-menu-popup.css'
import { ChevronDown, ChevronLeft, ChevronRight, Crosshair, Grid2X2, List, Lock, MoreHorizontal, Plus, ZoomIn, ZoomOut } from 'lucide-vue-next'
import type { ExcelSheetView } from '../../services/excelViewAdapter'
import { formatSelectionStatistic, selectSelectionStatistic, visibleSheetMenuEntries } from '../../features/sheet-workbench/sheet-workbench'
import type { calculateSelectionStatistics, SelectionStatisticType } from '../../features/sheet-workbench/sheet-workbench'
import { ribbonSwatchTarget } from '../../platform/ribbon/ribbon-command-menu.ts'
import { WorkbenchMenuRegistryKey } from '../../platform/ribbon/workbench-menu-registry.ts'
import { SHEET_TAB_UI_COMMANDS, type SheetTabUiCommandId, type SheetTabUiInput, type SheetTabUiRequest } from '../../api/sheet-tab-ui-commands.ts'
import { useSheetTabActions } from '../../features/sheet-workbench/use-sheet-tab-actions.ts'
import SheetTabRenameInput from './SheetTabRenameInput.vue'
import SheetTabContextMenu from './SheetTabContextMenu.vue'
import SheetTabDeleteDialog from './SheetTabDeleteDialog.vue'
import { OfficeDirectionKey, OfficeTranslatorKey, useOfficeRegion } from '../../i18n/office-i18n.ts'
import { createSheetTabDragController, type SheetTabDragState } from '../../features/sheet-workbench/sheet-tab-drag-controller.ts'
import { sheetTabNavigationIndex, snapshotSheetTabContext,
  sameSheetTabContext, sameSheetTabHost, type SheetTabContext } from '../../features/sheet-workbench/sheet-tab-navigation.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import type { WorksheetLifecycleCommandInput } from '../../features/sheet-workbench/sheet-worksheet-lifecycle.ts'
import SheetTabColorDialog from './SheetTabColorDialog.vue'
import { SHEET_CROSSHAIR_OPERATIONS, type SheetCrosshairState, type SheetCrosshairSwatch } from '../../features/sheet-crosshair/crosshair-highlight.ts'
import { useWorkbenchThemeColorTokens } from '../../platform/workbench-theme-colors'
import { parseColor } from '../../rendering/geometry'
import { sheetGridlinePaint } from '../../rendering/spreadsheet/gridline-paint'

const props = defineProps<{ sheets: ExcelSheetView[]; sheetOrder?: readonly string[]; structureEditable?: boolean; contentEditable?: boolean; menuBlocked?: boolean; isTabCommandDisabled?: (commandId: string, sheetId: string) => boolean; executeTabUiCommand?: (id: SheetTabUiCommandId, input: SheetTabUiInput) => boolean; workbookId?: string; revision?: number; historyGeneration?: number; activeSheetId: string; embeddedTab?: boolean; zoom: number; statistics: ReturnType<typeof calculateSelectionStatistics>; numberFormat?: string;
  gridlines?: { visible: boolean; disabled: boolean }; crosshair?: SheetCrosshairState; crosshairPalette?: readonly SheetCrosshairSwatch[]; editorOwner?: string; activationBlocked?: boolean; zoomBlocked?: boolean; getZoomOwner: () => unknown; getTabContext?: () => SheetTabContext }>()
const emit = defineEmits<{
  (event: 'activate', id: string, focusOrigin?: HTMLElement): void
  (event: 'activate-from-list', id: string): void
  (event: 'add'): void
  (event: 'rename', id: string, name?: string, context?: WorksheetLifecycleCommandInput, complete?: (applied: boolean) => void): void
  (event: 'copy', id: string, context?: WorksheetLifecycleCommandInput): void
  (event: 'move', id: string, order: number, context?: WorksheetLifecycleCommandInput): void
  (event: 'tab-color', id: string, color: string, context?: WorksheetLifecycleCommandInput, complete?: (applied: boolean) => void): void
  (event: 'protect-sheet', id: string): void
  (event: 'unprotect-sheet', id: string): void
  (event: 'delete', id: string, context?: WorksheetLifecycleCommandInput, complete?: (applied: boolean) => void): void
  (event: 'hide', id: string, context?: WorksheetLifecycleCommandInput): void
  (event: 'show', id: string, context?: WorksheetLifecycleCommandInput): void
  (event: 'view-command', id: string, input?: unknown): void
  (event: 'tab-command', id: string, input?: unknown): void
  (event: 'update:zoom', value: number): void
}>()
const tabs = ref<HTMLElement | null>(null)
const allSheetsOpen = ref(false), allSheetsOwner = shallowRef<SheetTabContext>()
const crosshairPaletteOpen = ref(false)
const paletteDirection = inject(OfficeDirectionKey, ref<'ltr' | 'rtl'>('ltr'))
const paletteTrigger = shallowRef<{ $el: HTMLButtonElement }>()
const paletteGroup = shallowRef<HTMLDivElement>()
const keyboardOpen = ref(false)
function focusPalette(): void {
  const group = paletteGroup.value
  if (!group || !crosshairPaletteOpen.value || !keyboardOpen.value) return
  const chip = group.querySelector<HTMLButtonElement>('button[aria-pressed="true"]:enabled') ?? group.querySelector<HTMLButtonElement>('button:enabled')
  if (!chip) return
  keyboardOpen.value = false
  chip.focus({ preventScroll: true })
}
watch([crosshairPaletteOpen, paletteGroup], ([open]) => {
  if (!open) keyboardOpen.value = false
  else void nextTick(focusPalette)
}, { flush: 'post' })
function paletteKey(event: KeyboardEvent, trigger = false): void {
  if (event.defaultPrevented || event.isComposing || event.keyCode === 229 || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return
  if (event.key === 'Escape' && crosshairPaletteOpen.value) {
    event.stopPropagation(); event.preventDefault()
    crosshairPaletteOpen.value = false
    paletteTrigger.value?.$el.focus({ preventScroll: true })
    return
  }
  if (trigger) {
    if (!['ArrowUp', 'ArrowDown', 'Enter', ' '].includes(event.key)) return
    event.preventDefault(); event.stopPropagation()
    keyboardOpen.value = true
    crosshairPaletteOpen.value = true
    void nextTick(focusPalette)
    return
  }
  if (!crosshairPaletteOpen.value || !paletteGroup.value || !event.key.startsWith('Arrow')) return
  const chips = Array.from(paletteGroup.value.querySelectorAll<HTMLButtonElement>('button'))
  const index = chips.findIndex(chip => event.composedPath().includes(chip))
  if (index < 0) return
  event.preventDefault(); event.stopPropagation()
  const next = ribbonSwatchTarget(index, event.key, 8, paletteDirection.value === 'rtl', chips.map(chip => chip.disabled))
  chips[next]?.focus({ preventScroll: true })
}
function chooseCrosshairColor(token: string): void {
  if (!crosshairPaletteOpen.value || !props.crosshair || !props.crosshairPalette?.some(item => item.token === token)) return
  crosshairPaletteOpen.value = false
  emit('view-command', SHEET_CROSSHAIR_OPERATIONS.setColor, { value: token })
}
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
    '--sheet-crosshair-ring': named?.['primary.600'] ?? token.value.colorPrimary,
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
interface TabInteraction { owner: SheetTabContext; root: HTMLElement }
const draggingTab = shallowRef<SheetTabDragState>()
const tabColorDialogId = ref(0)
const tabColorRequest = shallowRef<TabInteraction & { requestId: number; sheetId: string; name: string; color?: string; context: WorksheetLifecycleCommandInput } | null>(null)
let stopped = false, focusGeneration = 0
let tabColorFocus: TabInteraction & { requestId: number; generation: number; element: Element | null; dialog: Element | null } | undefined

function readTabContext(): SheetTabContext {
  return snapshotSheetTabContext(props.getTabContext?.() ?? {
    owner: props.getZoomOwner(), source: props.sheets, workbookId: props.workbookId, activeSheetId: props.activeSheetId,
    revision: props.revision, historyGeneration: props.historyGeneration,
  })
}
function interactionCurrent(interaction: TabInteraction): boolean {
  return !stopped && interaction.root === tabs.value && interaction.root.isConnected
    && sameSheetTabContext(interaction.owner, readTabContext())
}
function commandContext(owner: SheetTabContext): WorksheetLifecycleCommandInput {
  return { unitId: owner.workbookId, expectedRevision: owner.revision, expectedHistoryGeneration: owner.historyGeneration,
    ...(owner.workbookId ? { host: { unitId: owner.workbookId, sheetId: owner.activeSheetId } } : {}) }
}
const tabDrag = createSheetTabDragController({ root: () => tabs.value, order: () => sheetOrder.value,
  visibleIds: () => visibleSheets.value.map(sheet => sheet.id), context: readTabContext,
  allowed: () => !stopped && props.structureEditable !== false && !props.activationBlocked && !tabRenameRequest.value && !tabDeleteRequest.value,
  preview: state => { draggingTab.value = state }, move: (id, order, context) => emit('move', id, order, context),
})
const menuExtensions = inject(WorkbenchMenuRegistryKey, undefined)
const { menuRequest: tabMenuRequest, renameRequest: tabRenameRequest, deleteRequest: tabDeleteRequest,
  menu: tabMenu, current: tabActionCurrent, openMenu: openTabMenu, closeMenu: closeTabMenu,
  startRename: startTabRename, requestRename: requestTabRename, startDelete: startTabDelete, confirmRename: confirmTabRename, cancelRename: cancelTabRename,
  confirmDelete: confirmTabDelete, cancelDelete: cancelTabDelete } = useSheetTabActions({
  root: () => tabs.value, context: readTabContext, sheets: () => props.sheets,
  blocked: () => Boolean(props.activationBlocked || props.menuBlocked), structureEditable: () => props.structureEditable !== false,
  contentEditable: () => props.contentEditable !== false, registry: () => menuExtensions?.value,
  editorOwner: () => props.editorOwner, translate,
  commandDisabled: (commandId, sheetId) => props.isTabCommandDisabled?.(commandId, sheetId) ?? false,
  rename: (id, name, context, complete) => emit('rename', id, name, context, complete),
  remove: (id, context, complete) => emit('delete', id, context, complete), copy: (id, context) => emit('copy', id, context),
  hide: (id, context) => emit('hide', id, context), show: (id, context) => emit('show', id, context),
  color: (id, value, context, complete) => emit('tab-color', id, value, context, complete), customColor: openTabColor,
  protect: id => emit('protect-sheet', id), unprotect: id => emit('unprotect-sheet', id),
  viewProtection: id => emit('view-command', 'sheet.operation.open-range-protection', { sheetId: id }),
  command: (id, params) => emit('tab-command', id, params),
  ...(props.executeTabUiCommand ? { uiCommand: (id: SheetTabUiCommandId, input: SheetTabUiInput) => props.executeTabUiCommand!(id, input) } : {}),
  showMenu: () => setAllSheetsOpen(true),
})
function sheetListBlocked() {
  const id = readTabContext().activeSheetId
  return !id || Boolean(tabRenameRequest.value || tabDeleteRequest.value
    || props.isTabCommandDisabled?.(SHEET_TAB_UI_COMMANDS.showMenu, id))
}
function setAllSheetsOpen(open: boolean): boolean {
  if (open && sheetListBlocked()) return false
  allSheetsOwner.value = open ? readTabContext() : undefined
  allSheetsOpen.value = open
  return true
}
function toggleAllSheetsDropdown(open: boolean) {
  if (!open) { setAllSheetsOpen(false); return }
  if (sheetListBlocked()) return
  if (props.executeTabUiCommand) props.executeTabUiCommand(SHEET_TAB_UI_COMMANDS.showMenu, { subUnitId: readTabContext().activeSheetId })
  else setAllSheetsOpen(true)
}
function requestUi(request: Pick<SheetTabUiRequest, 'commandId' | 'sheetId' | 'assertCurrent'>): boolean {
  request.assertCurrent()
  if (request.commandId === SHEET_TAB_UI_COMMANDS.rename) return startTabRename(request.sheetId)
  if (request.commandId === SHEET_TAB_UI_COMMANDS.removeConfirm) return startTabDelete(request.sheetId)
  if (request.commandId === SHEET_TAB_UI_COMMANDS.showMenu) return setAllSheetsOpen(true)
  return false
}
defineExpose({ requestUi })
function clearTabColorFocus() { focusGeneration++; tabColorFocus = undefined }

function openTabColor(id: string) {
  const sheet = props.sheets.find(candidate => candidate.id === id), root = tabs.value
  if (!sheet || !root?.isConnected || props.activationBlocked || props.contentEditable === false
    || props.isTabCommandDisabled?.('sheet.command.set-tab-color', id)) return
  clearTabColorFocus()
  const owner = readTabContext()
  tabColorRequest.value = { requestId: ++tabColorDialogId.value, sheetId: id, name: sheet.name, color: sheet.tabColor, root, owner, context: commandContext(owner) }
}
function closeTabColor(restore: boolean, owner = readTabContext()) {
  const request = tabColorRequest.value
  clearTabColorFocus()
  if (restore && request && request.root === tabs.value && request.root.isConnected && sameSheetTabHost(request.owner, owner)) {
    const element = request.root.ownerDocument.activeElement
    tabColorFocus = { requestId: request.requestId, root: request.root, owner: snapshotSheetTabContext(owner), generation: focusGeneration,
      element, dialog: element?.closest('[role="dialog"]') ?? null }
  }
  tabColorRequest.value = null
}
function cancelTabColor(requestId: number) {
  const request = tabColorRequest.value
  if (request?.requestId !== requestId) return
  closeTabColor(Boolean(request && interactionCurrent(request)))
}
function confirmTabColor(color: string, requestId: number) {
  const request = tabColorRequest.value
  if (!request || request.requestId !== requestId) return
  const sheet = props.sheets.find(candidate => candidate.id === request.sheetId)
  if (!interactionCurrent(request) || !sheet || sheet.tabColor !== request.color) { closeTabColor(false); return }
  const context = bindWorkbookCommandGuard({ ...request.context }, () => {
    if (tabColorRequest.value !== request || !interactionCurrent(request)) throw new Error('标签颜色的工作表宿主或内容已更改。')
  })
  let applied: boolean | undefined
  emit('tab-color', request.sheetId, color, context, result => { applied = result })
  if (tabColorRequest.value !== request) return
  if (applied === false && interactionCurrent(request) && color.trim() !== (request.color ?? '').trim()) return
  const owner = readTabContext()
  closeTabColor(sameSheetTabHost(request.owner, owner), owner)
}
function restoreTabFocus(requestId: number) {
  const request = tabColorFocus
  if (request?.requestId !== requestId) return
  tabColorFocus = undefined
  if (!request || request.generation !== focusGeneration || tabColorRequest.value || props.activationBlocked || !interactionCurrent(request)) return
  const document = request.root.ownerDocument, active = document.activeElement
  if (active && active !== document.body && active !== document.documentElement && active !== request.element
    && !request.root.contains(active) && !request.dialog?.contains(active)) return
  const target = request.root.querySelector<HTMLButtonElement>('[role="tab"][aria-selected="true"]')
  if (target?.isConnected && !target.disabled) target.focus({ preventScroll: true })
}
watch(() => [props.workbookId, props.activeSheetId, props.revision, props.historyGeneration, props.sheets,
  props.activationBlocked, props.structureEditable, props.getTabContext?.()], () => {
  tabDrag.refresh()
  const request = tabColorRequest.value
  if (request && (!interactionCurrent(request) || props.activationBlocked
    || props.sheets.find(sheet => sheet.id === request.sheetId)?.tabColor !== request.color)) closeTabColor(false)
  if (tabColorFocus && !interactionCurrent(tabColorFocus)) clearTabColorFocus()
  if (allSheetsOwner.value && (!sameSheetTabContext(allSheetsOwner.value, readTabContext()) || sheetListBlocked())) setAllSheetsOpen(false)
})

function tabActivationBlocked() { return props.activationBlocked || Boolean(tabRenameRequest.value || tabDeleteRequest.value) }
function onTabPointerDown(event: PointerEvent, id: string) {
  if (tabActivationBlocked() || event.defaultPrevented) return
  const wasActive = readTabContext().activeSheetId === id
  if (!wasActive) emit('activate', id, event.button === 0 ? (event.currentTarget as HTMLElement) : undefined)
  if (wasActive) tabDrag.start(event, id)
}
function onTabClick(event: MouseEvent, id: string) {
  if (event.detail === 0 && !tabActivationBlocked() && !event.defaultPrevented) emit('activate', id, event.currentTarget as HTMLElement)
}
function onTabWheel(event: WheelEvent) {
  const root = tabs.value
  if (!root || root.scrollWidth <= root.clientWidth) return
  const delta = Math.abs(event.deltaX) > Math.abs(event.deltaY) ? event.deltaX : event.deltaY
  if (!delta) return
  event.preventDefault()
  root.scrollLeft += delta * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? root.clientWidth : 1)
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
const allSheetsMenu = computed(() => {
  const owner = allSheetsOwner.value
  return {
  items: menuEntries.value.map(sheet => ({ key: sheet.id, label: h('span', { 'data-ribbon-editor-owner': props.editorOwner },
    `${sheet.name}${sheet.hidden ? '（隐藏，点击显示）' : ''}`), disabled: Boolean(props.activationBlocked || sheet.hidden && (props.structureEditable === false
      || props.isTabCommandDisabled?.('sheet.command.set-worksheet-show', sheet.id))) })),
  selectedKeys: [props.activeSheetId],
  onClick: ({ key }: { key: string | number }) => {
    if (props.activationBlocked || sheetListBlocked() || !allSheetsOpen.value || !owner || owner !== allSheetsOwner.value || !sameSheetTabContext(owner, readTabContext())) return
    const sheet = menuEntries.value.find(entry => entry.id === String(key))
    if (sheet?.hidden && (props.structureEditable === false || props.isTabCommandDisabled?.('sheet.command.set-worksheet-show', sheet.id))) return
    setAllSheetsOpen(false)
    if (sheet?.hidden && props.structureEditable !== false) emit('show', sheet.id, bindWorkbookCommandGuard(commandContext(owner), () => {
      if (!sameSheetTabContext(owner, readTabContext())) throw new Error('工作表列表的工作台或内容已更改。')
    }))
    else if (sheet && !sheet.hidden && sheet.id !== owner.activeSheetId) emit('activate-from-list', sheet.id)
  },
  }
})

function onTabKeydown(event: KeyboardEvent, index: number) {
  if (tabActivationBlocked() || event.defaultPrevented || event.isComposing || event.keyCode === 229) return
  const sheets = visibleSheets.value
  if (event.key === 'ContextMenu' || event.key === 'F10' && event.shiftKey) {
    event.preventDefault(); event.stopPropagation(); if (sheets[index]) openTabMenu(sheets[index]!.id); return
  }
  const next = sheetTabNavigationIndex(sheets.length, index, event.key)
  if (next === undefined) return
  event.preventDefault()
  event.stopPropagation()
  const sheet = sheets[next]
  const root = tabs.value, owner = readTabContext()
  const target = root?.querySelectorAll<HTMLButtonElement>('[role="tab"]')[next]
  if (!sheet || !root?.isConnected || !target || target.dataset.sheetId !== sheet.id || target.disabled) return
  target.focus()
  if (!interactionCurrent({ root, owner }) || tabActivationBlocked() || !target.isConnected || !root.contains(target)
    || root.ownerDocument.activeElement !== target) return
  if (sheet.id !== owner.activeSheetId) emit('activate', sheet.id, target)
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
onUnmounted(() => { stopped = true; observer?.disconnect(); tabDrag.dispose(); clearTabColorFocus() })
</script>

<template>
  <footer class="sheet-bar" :style="footerTheme" :data-ribbon-editor-owner="editorOwner" data-testid="sheet-footer" @keydown.stop>
    <div class="sheet-navigation">
      <Tooltip title="添加工作表"><Button type="text" size="small" aria-label="添加工作表" :disabled="structureEditable === false" @click="emit('add')"><Plus :size="17" /></Button></Tooltip>
      <Dropdown :open="allSheetsOpen" :trigger="['click']" placement="topLeft" :menu="allSheetsMenu" :classes="{ root: 'office-command-menu' }" @update:open="toggleAllSheetsDropdown"><Button type="text" size="small" aria-label="所有工作表" :data-ribbon-editor-owner="editorOwner" :disabled="sheetListBlocked()"><List :size="16" /></Button></Dropdown>
      <div ref="tabs" class="sheet-tabs" role="tablist" aria-label="工作表" @scroll="measureTabs" @wheel="onTabWheel" @dragstart.prevent>
        <div v-for="(sheet, index) in visibleSheets" :key="sheet.id" class="sheet-tab-slot" :data-sheet-id="sheet.id">
          <SheetTabRenameInput v-if="tabRenameRequest?.sheetId === sheet.id" :key="tabRenameRequest.requestId" :request="tabRenameRequest"
            :sheets="sheets" :current="tabActionCurrent" :editor-owner="editorOwner" @confirm="confirmTabRename" @cancel="cancelTabRename" />
          <Button v-else class="sheet-tab" :class="{ active: activeSheetId === sheet.id, dragging: draggingTab?.id === sheet.id }" :style="[tabStyle(sheet), draggingTab && { transform: `translateX(${draggingTab.offsets[sheet.id] ?? 0}px)`, transition: draggingTab.id === sheet.id ? 'none' : 'transform 150ms' }]" type="text" html-type="button" role="tab" :aria-label="sheet.name" :aria-selected="activeSheetId === sheet.id" :tabindex="activeSheetId === sheet.id ? 0 : -1" :disabled="activationBlocked" :data-sheet-id="sheet.id" :draggable="false" @pointerdown="onTabPointerDown($event, sheet.id)" @click="onTabClick($event, sheet.id)" @dblclick="requestTabRename(sheet.id)" @contextmenu.prevent="openTabMenu(sheet.id)" @keydown="onTabKeydown($event, index)"><Lock v-if="sheet.nativeProtection?.flags.sheet || sheet.worksheetProtection || sheet.rangeProtectionRules?.length" :size="12" aria-label="工作表包含保护规则" /><span>{{ sheet.name }}</span></Button>
        </div>
      </div>
      <div v-if="canScrollLeft || canScrollRight" class="sheet-scroll-controls">
        <Button type="text" size="small" aria-label="向左滚动工作表" :disabled="!canScrollLeft" @click="scrollTabs(-1)"><ChevronLeft :size="14" /></Button>
        <Button type="text" size="small" aria-label="向右滚动工作表" :disabled="!canScrollRight" @click="scrollTabs(1)"><ChevronRight :size="14" /></Button>
      </div>
    </div>
    <Dropdown v-if="statistic && !embeddedTab" :trigger="['click']" placement="topRight" :menu="statisticsMenu" :classes="{ root: 'office-command-menu' }">
      <Button class="selection-statistic" type="text" size="small" aria-label="选区统计" :title="statisticCaption(statistic)"><span class="statistic-caption">{{ statisticCaption(statistic) }}</span><span class="statistic-compact" aria-hidden="true">Σ</span><ChevronDown :size="12" /></Button>
    </Dropdown>
    <Button class="sheet-menu" type="text" size="small" aria-label="工作表操作" :aria-expanded="Boolean(tabMenuRequest)" :disabled="activationBlocked || menuBlocked || Boolean(tabRenameRequest || tabDeleteRequest)" @click="openTabMenu(activeSheetId)"><MoreHorizontal :size="16" /></Button>
    <div v-if="!embeddedTab" class="sheet-footer-views" :data-ribbon-editor-owner="editorOwner">
      <template v-if="crosshair">
        <Tooltip title="十字高亮">
          <Button type="text" size="small" aria-label="底栏十字高亮" :aria-pressed="crosshair.enabled"
            @click="emit('view-command', SHEET_CROSSHAIR_OPERATIONS.toggle)"><Crosshair :size="15" /></Button>
        </Tooltip>
        <Dropdown v-model:open="crosshairPaletteOpen" :trigger="['click']" placement="topRight" :menu="{ items: [] }">
          <Button type="text" size="small" ref="paletteTrigger" class="sheet-footer-palette-trigger" @keydown="paletteKey($event, true)" aria-label="底栏十字高亮颜色" :aria-expanded="crosshairPaletteOpen"><ChevronDown :size="11" /></Button>
          <template #popupRender>
            <div ref="paletteGroup" :dir="paletteDirection" class="sheet-footer-palette" role="group" aria-label="十字高亮颜色" :style="footerTheme" :data-ribbon-editor-owner="editorOwner"
              @keydown.capture="paletteKey($event)">
              <Tooltip v-for="swatch in crosshairPalette" :key="swatch.token" :title="swatch.label">
                <Button size="small" :aria-label="swatch.label" :aria-pressed="crosshair.token === swatch.token"
                  @click="chooseCrosshairColor(swatch.token)">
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
    <SheetTabColorDialog :key="tabColorDialogId" :request-id="tabColorDialogId" :request="tabColorRequest" @confirm="confirmTabColor" @cancel="cancelTabColor" @closed="restoreTabFocus" />
    <SheetTabContextMenu v-if="tabMenuRequest && tabMenu.items.length" :key="tabMenuRequest.requestId" :request="tabMenuRequest" :items="tabMenu.items" :selected-keys="tabMenu.selectedKeys"
      :current="tabActionCurrent" :editor-owner="editorOwner" @select="key => tabMenu.onClick({ key })" @close="closeTabMenu" />
    <SheetTabDeleteDialog v-if="tabDeleteRequest" :key="tabDeleteRequest.requestId" :request="tabDeleteRequest" :current="tabActionCurrent" @confirm="confirmTabDelete" @cancel="cancelTabDelete" />
  </footer>
</template>

<style scoped>
.sheet-bar { display: flex; box-sizing: border-box; flex: 0 0 36px; min-width: 0; height: 36px; align-items: center; gap: 4px; border-top: 1px solid var(--sheet-footer-border); padding: 0 8px; color: var(--sheet-footer-text); background: var(--sheet-footer-bg); }
.sheet-navigation { display: flex; flex: 1; min-width: 0; height: 100%; align-items: center; }
.sheet-bar :deep(.ant-btn) { display: inline-flex; flex-shrink: 0; height: 28px; align-items: center; justify-content: center; padding: 0 6px; color: var(--sheet-footer-text); font-size: 12px; }
.sheet-tabs { position: relative; display: flex; min-width: 0; height: 100%; flex: 1; align-items: stretch; overflow-x: auto; scrollbar-width: none; }
.sheet-tabs::-webkit-scrollbar { display: none; }
.sheet-tab-slot { display: flex; flex-shrink: 0; height: calc(100% - 8px); margin: 4px; align-items: stretch; }
.sheet-tab.ant-btn { display: flex; flex-shrink: 0; height: 100%; align-items: center; border: 0; border-radius: 4px; border-right: 1px solid transparent; border-left: 1px solid transparent; padding: 0 8px; color: var(--sheet-tab-color-text, var(--sheet-footer-text)); background: var(--sheet-tab-color, transparent); cursor: pointer; font: inherit; font-size: 12px; font-weight: 500; white-space: nowrap; transition: background-color 150ms, color 150ms, box-shadow 150ms; }
.sheet-tab.ant-btn:hover { background: var(--sheet-tab-color, var(--sheet-tab-hover-bg)); }
.sheet-tab.ant-btn.active { color: var(--sheet-tab-active-text); background: var(--sheet-tab-active-bg); box-shadow: inset 0 -2px 0 var(--sheet-tab-color, transparent), 0 1px 3px rgb(0 0 0 / 10%); font-weight: 500; }
.sheet-tab.ant-btn.dragging { position: relative; z-index: 2; cursor: move; }
.sheet-tab:focus-visible { outline: 2px solid var(--sheet-tab-focus); outline-offset: -3px; }
.sheet-scroll-controls, .sheet-zoom { display: flex; flex-shrink: 0; align-items: center; }
.selection-statistic { max-width: 230px; }
.statistic-caption { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.statistic-compact { display: none; }
.sheet-menu { border-right: 1px solid var(--sheet-footer-border); border-radius: 0; }
.sheet-footer-views { display: flex; flex-shrink: 0; align-items: center; }
.sheet-footer-views button[aria-pressed="true"] { background: var(--sheet-tab-active-bg); color: var(--sheet-tab-active-text); }
.sheet-footer-views .sheet-footer-palette-trigger { padding-inline: 2px; }
.sheet-footer-palette { display: grid; grid-template-columns: repeat(8, 20px); gap: 12px 8px; padding: 6px; border: 1px solid var(--sheet-footer-border); border-radius: 6px; background: var(--sheet-footer-bg); }
.sheet-footer-palette button { display: grid; box-sizing: border-box; min-width: 20px; width: 20px; height: 20px; place-items: stretch; padding: 0; border: 1px solid var(--sheet-footer-border); border-radius: 4px; background: transparent; box-shadow: none; }
.sheet-footer-palette button:is([aria-pressed="true"], :hover, :focus-visible) { outline: 1.5px solid var(--sheet-crosshair-ring); outline-offset: 1px; }
.sheet-footer-palette button :deep(span) { display: block; width: 100%; height: 100%; border-radius: inherit; }
.sheet-footer-swatch { display: block; width: 100%; height: 100%; border-radius: inherit; }
.zoom-slider { width: 88px; margin: 0 8px; }
.zoom-value { min-width: 43px; font-variant-numeric: tabular-nums; }
@media (max-width: 900px) { .zoom-slider { display: none; } }
@media (max-width: 600px) { .statistic-caption { display: none; } .statistic-compact { display: inline; } .sheet-bar { gap: 1px; padding: 0 3px; } }
</style>
