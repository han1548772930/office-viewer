<script setup lang="ts">
import { computed, h, inject, nextTick, onActivated, onBeforeUnmount, onDeactivated, onMounted, ref, useId, watch } from 'vue'
import { Alert, Button, Menu, Popover, Tooltip } from 'antdv-next'
import type { MenuItemType, MenuRef } from 'antdv-next'
import { ChevronDown, Database, EllipsisVertical, Eye, House, LayoutPanelLeft, ListPlus, MoreVertical, Sigma } from 'lucide-vue-next'
import RibbonItemControl from './RibbonItem.vue'
import RibbonGridToolbar from './RibbonGridToolbar.vue'
import { ribbonOverflowIdentity, CLASSIC_RIBBON, GRID_RIBBON, fitRibbonItems, nextRibbonTab, resolveRibbonTab, ribbonPlacementKey, simpleRibbonTab, visibleRibbonTabs, type RibbonGroup, type RibbonItem, type RibbonTab, type RibbonVariant } from './ribbon-schema'
import { OfficeDirectionKey, OfficeTranslatorKey } from '../../i18n/office-i18n'
import { provideRibbonPopupScope } from './ribbon-popup-scope'
import { useRibbonTheme } from './ribbon-theme'
import RibbonOverflowPanel from './RibbonOverflowPanel.vue'
import FeatureSearchDialog from './FeatureSearchDialog.vue'
import { collectFeatureSearchResults, type FeatureSearchResult } from './feature-search'
import ShortcutPanel from './ShortcutPanel.vue'
import { isWorkbenchUiOperation, OPEN_FEATURE_SEARCH, OPEN_OFFICE_SIGNATURES, workbenchUiShortcut, type WorkbenchUiHost, type WorkbenchUiOperation } from './workbench-operations'
import { INVOKE_WORKBENCH_MENU } from './workbench-menu-registry'

const props = withDefaults(defineProps<{ tabs: RibbonTab[]; modelValue?: string; direction?: 'ltr' | 'rtl'; label?: string; variant?: RibbonVariant;
  featureSearchScope?: HTMLElement | null; contextPosition?: string; contextAliases?: readonly string[]; featureSearchContext?: () => readonly RibbonGroup[]; uiHost?: WorkbenchUiHost;
  shortcuts?: readonly { title: string; shortcut: string }[]; hidden?: boolean; delegateMenu?: boolean }>(), { modelValue: undefined, label: '功能区', variant: 'classic' })
const emit = defineEmits<{
  'update:modelValue': [id: string]; execute: [commandId: string, params?: unknown]; contextCommand: [key: string, commandId: string, params?: unknown]; shortcutPanel: [open: boolean]
}>()
const id = useId()
const translate = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const workspaceDirection = inject(OfficeDirectionKey, ref<'ltr' | 'rtl'>('ltr'))
const direction = computed(() => props.direction ?? workspaceDirection.value)
const popupScope = provideRibbonPopupScope(direction)
const themeStyle = useRibbonTheme()
const resolvedVariant = computed(() => props.uiHost?.extensions?.ribbonType.value ?? props.variant)
const resolvedTabs = computed(() => props.uiHost?.extensions?.decorateTabs(props.tabs, props.uiHost.menuUnitId) ?? props.tabs)
const menuError = computed(() => props.uiHost?.extensions?.error.value ?? '')
const ribbonStyle = computed(() => ({
  '--ribbon-tab-height': `${resolvedVariant.value === 'grid' ? GRID_RIBBON.tabHeight : CLASSIC_RIBBON.tabHeight}px`,
  '--ribbon-tab-button-height': `${resolvedVariant.value === 'grid' ? GRID_RIBBON.tabHeight : CLASSIC_RIBBON.tabButtonHeight}px`,
  '--ribbon-toolbar-height': `${resolvedVariant.value === 'grid' ? GRID_RIBBON.toolbarHeight : CLASSIC_RIBBON.toolbarHeight}px`,
  '--ribbon-button-height': `${CLASSIC_RIBBON.buttonHeight}px`,
  '--ribbon-item-gap': `${CLASSIC_RIBBON.itemGap}px`,
  '--ribbon-group-padding': `${CLASSIC_RIBBON.groupPadding}px`,
  '--ribbon-separator-width': `${CLASSIC_RIBBON.separatorWidth}px`,
  '--ribbon-horizontal-padding': `${resolvedVariant.value === 'grid' ? GRID_RIBBON.groupPadding : CLASSIC_RIBBON.horizontalPadding}px`,
}))
const selectedId = ref(props.modelValue)
const previousRegular = ref<string>()
const tabs = computed(() => visibleRibbonTabs(resolvedTabs.value))
const activeId = computed(() => resolveRibbonTab(resolvedTabs.value, props.modelValue ?? selectedId.value, previousRegular.value))
const activeTab = computed(() => resolvedVariant.value === 'simple' ? simpleRibbonTab(tabs.value) : tabs.value.find(tab => tab.id === activeId.value))
const singleRow = computed(() => resolvedVariant.value === 'simple' || resolvedVariant.value === 'collapsed')
const selector = ref<HTMLElement>()
const selectorOpen = ref(false)
const selectorMenu = ref<MenuRef | null>(null)
const tabIcons = { home: House, insert: ListPlus, formulas: Sigma, data: Database, view: Eye, layout: LayoutPanelLeft }
const categoryItems = computed<MenuItemType[]>(() => tabs.value.map(tab => ({ key: tab.id, label: tab.title, icon: h(tabIcons[tab.id as keyof typeof tabIcons] ?? EllipsisVertical, { size: 18 }) })))
function closeSelector() { selectorOpen.value = false; selector.value?.querySelector('button')?.focus({ preventScroll: true }) }
async function openSelector() { selectorOpen.value = true; await nextTick(); selectorMenu.value?.focus() }
const toolbar = ref<HTMLElement>()
const measurer = ref<HTMLElement>()
const tablist = ref<HTMLElement>()
const moreButton = ref<HTMLElement>()
const moreMenuRef = ref<{ focus: () => void } | null>(null)
const availableWidth = ref(Number.POSITIVE_INFINITY)
const measuredWidths = ref<Record<string, number>>({})
const moreOpen = ref(false)
const moreTooltipOpen = ref(false)
const featureSearchOpen = ref(false)
const shortcutPanelOpen = ref(false)
watch(shortcutPanelOpen, open => emit('shortcutPanel', open))
function searchContextGroups() {
  const extensions = props.uiHost?.extensions, groups = props.featureSearchContext?.() ?? []
  return [...groups.map(group => ({ ...group, items: extensions?.decorateItems(group.items, props.uiHost?.menuUnitId) ?? group.items })),
    ...(extensions?.contextGroups(props.contextPosition ?? props.uiHost?.contextPosition ?? 'contextMenu.mainArea', props.uiHost?.menuUnitId, props.contextAliases) ?? [])]
}
const contextGroups = computed(() => featureSearchOpen.value ? searchContextGroups() : undefined)
let boundUi: ReturnType<WorkbenchUiHost['bind']> | undefined
let hostActive = true
let observer: ResizeObserver | undefined
let disposed = false
let measurePending = false

const fitted = computed(() => fitRibbonItems((activeTab.value?.groups ?? []).flatMap(group => group.items.map(item => {
  const id = ribbonPlacementKey(group.id, item.id)
  return { id, groupId: group.id, width: measuredWidths.value[id] ?? item.width ?? (item.type === 'select' ? 96 : 32) }
})), availableWidth.value))
function groupsFor(ids: readonly string[]): RibbonGroup[] {
  const visible = new Set(ids)
  return (activeTab.value?.groups ?? []).flatMap((group) => {
    const items = group.items.filter(item => visible.has(ribbonPlacementKey(group.id, item.id)))
    return items.length ? [{ ...group, items }] : []
  })
}
const visibleGroups = computed(() => groupsFor(fitted.value.visibleIds))
const overflowGroups = computed(() => groupsFor(fitted.value.overflowIds))

function selectTab(tabId: string) {
  const tab = tabs.value.find((candidate) => candidate.id === tabId)
  if (!tab) return
  selectedId.value = tabId
  if (!tab.contextual) previousRegular.value = tabId
  moreOpen.value = false
  emit('update:modelValue', tabId)
}

function tabStyle(tab: RibbonTab) {
  if (resolvedVariant.value !== 'grid') return undefined
  const selected = tab.id === activeId.value
  return {
    height: `${GRID_RIBBON.tabHeight}px`,
    padding: '0 12px',
    borderRadius: '0',
    background: 'transparent',
    color: selected ? 'var(--ribbon-primary)' : 'var(--ribbon-text-secondary)',
    fontWeight: 600,
    boxShadow: 'none',
  }
}

function onTabKeydown(event: KeyboardEvent) {
  const target = event.target instanceof HTMLElement ? event.target.closest<HTMLElement>('[role="tab"]') : null
  if (!target) return
  const targetId = nextRibbonTab(resolvedTabs.value, target.dataset.tabId ?? '', event.key, direction.value)
  if (!targetId) return
  event.preventDefault()
  event.stopPropagation()
  selectTab(targetId)
  Array.from(tablist.value?.querySelectorAll<HTMLButtonElement>('[role="tab"]') ?? []).find((button) => button.dataset.tabId === targetId)?.focus()
}

function openWorkbenchUi(id: WorkbenchUiOperation): boolean {
  if (id === OPEN_OFFICE_SIGNATURES) return props.uiHost?.execute(id) ?? false
  if (!hostActive || props.hidden) return false
  moreOpen.value = selectorOpen.value = false
  popupScope.close()
  if (id === OPEN_FEATURE_SEARCH) {
    shortcutPanelOpen.value = false
    featureSearchOpen.value = true
    return true
  }
  shortcutPanelOpen.value = !shortcutPanelOpen.value
  return true
}

function execute(commandId: string, params?: unknown) {
  const extensions = props.uiHost?.extensions
  // Editors that present a command result must receive the invocation exactly
  // once, including when reached through overflow or feature search.
  if (commandId === INVOKE_WORKBENCH_MENU && extensions && !props.delegateMenu) {
    void extensions.execute(params, props.uiHost?.menuUnitId).catch(error => extensions.reportError(error))
    return
  }
  if (isWorkbenchUiOperation(commandId)) {
    if (props.uiHost) {
      if (props.uiHost.canExecute?.(commandId) === false) return
      try { (boundUi?.execute ?? props.uiHost.execute)(commandId) }
      catch (error) { if (props.uiHost.extensions) props.uiHost.extensions.reportError(error); else throw error }
    }
    else openWorkbenchUi(commandId)
    return
  }
  if (commandId.startsWith('sidebar.operation.')) moreOpen.value = false
  emit('execute', commandId, params)
}

function executeSearchResult(selected: FeatureSearchResult) {
  if (!hostActive || disposed || props.hidden) return
  // Closing the search and restoring editor focus can change the target,
  // command parameters or permission before the choice is dispatched.
  const results = collectFeatureSearchResults(resolvedTabs.value, '', selected.contextId
    ? { title: '', groups: searchContextGroups() } : undefined)
  const result = results.find(item => item.id === selected.id && item.commandId === selected.commandId)
  if (!result) return
  if (result.commandId === INVOKE_WORKBENCH_MENU) { execute(result.commandId, result.params); return }
  if (result.contextId) {
    emit('contextCommand', result.contextId, result.commandId, result.params)
    return
  }
  execute(result.commandId, result.params)
}

function onWorkbenchUiShortcut(event: KeyboardEvent) {
  if (!hostActive || props.hidden || props.uiHost?.extensions?.shortcuts.isEnabled() === false || !(event.target instanceof Element)) return
  const scope = props.featureSearchScope, workbenches = '.excel-workbench,.document-workbench,.pdf-workbench'
  if (scope?.matches(workbenches) && scope.contains(event.target) && event.target.closest(workbenches) !== scope) return
  if (event.target.closest('[role="dialog"]:not([data-office-shortcut-panel])')) return
  const id = workbenchUiShortcut(event)
  if (!id || props.uiHost?.canExecute?.(id) === false) return
  event.preventDefault()
  event.stopPropagation()
  execute(id)
}

function executeSlot(item: RibbonItem, commandId: string, params?: unknown) {
  if (!item.disabled && !item.hidden) execute(commandId, params)
}

async function measure() {
  if (measurePending || disposed || resolvedVariant.value === 'grid') return
  measurePending = true
  await nextTick()
  measurePending = false
  if (disposed) return
  if (toolbar.value) availableWidth.value = toolbar.value.getBoundingClientRect().width - (selector.value?.getBoundingClientRect().width ?? 0)
  const widths: Record<string, number> = {}
  for (const element of measurer.value?.querySelectorAll<HTMLElement>('[data-measure-item]') ?? []) {
    const itemId = element.dataset.measureItem
    if (itemId) widths[itemId] = element.getBoundingClientRect().width
  }
  measuredWidths.value = widths
}

function closeMore(event?: KeyboardEvent) {
  if (event) { event.preventDefault(); event.stopPropagation() }
  moreOpen.value = false
  moreButton.value?.querySelector<HTMLButtonElement>('button')?.focus()
}

async function openMore() {
  popupScope.close()
  moreOpen.value = true
  await nextTick()
  moreMenuRef.value?.focus()
}


watch(activeId, (value) => {
  popupScope.close()
  const tab = tabs.value.find((candidate) => candidate.id === value)
  if (tab && !tab.contextual) previousRegular.value = tab.id
  moreOpen.value = false
  if (value && props.modelValue !== undefined && props.modelValue !== value) emit('update:modelValue', value)
}, { immediate: true })
watch(resolvedVariant, () => { moreOpen.value = selectorOpen.value = false; popupScope.close(); void measure() })
watch(selector, (element, previous) => { if (previous) observer?.unobserve(previous); if (element) observer?.observe(element) }, { flush: 'post' })
watch(selectorOpen, open => { if (open) { moreOpen.value = false; popupScope.close() } })
watch(moreOpen, (open) => { moreTooltipOpen.value = false; if (open) popupScope.close() })
watch(activeTab, () => { void measure() }, { flush: 'post' })
watch(toolbar, (element, previous) => {
  if (previous) observer?.unobserve(previous)
  if (element) observer?.observe(element)
  void measure()
}, { flush: 'post' })
watch(() => moreOpen.value ? ribbonOverflowIdentity(overflowGroups.value) : undefined, (next, previous) => {
  if (next !== undefined && previous !== undefined && next !== previous) moreOpen.value = false
})
watch(() => props.featureSearchScope, (scope, _previous, onCleanup) => {
  if (!scope) return
  scope.addEventListener('keydown', onWorkbenchUiShortcut, true)
  onCleanup(() => scope.removeEventListener('keydown', onWorkbenchUiShortcut, true))
}, { immediate: true })
watch(() => props.uiHost, (host, _previous, onCleanup) => {
  if (!host) return
  const binding = host.bind(openWorkbenchUi, {
    current: () => hostActive && !disposed && !props.hidden,
    focused: () => !!props.featureSearchScope?.contains(props.featureSearchScope.ownerDocument.activeElement),
  })
  boundUi = binding
  onCleanup(() => { binding.dispose(); if (boundUi === binding) boundUi = undefined })
}, { immediate: true })
onMounted(() => {
  observer = new ResizeObserver(() => { void measure() })
  if (toolbar.value) observer.observe(toolbar.value)
  if (selector.value) observer.observe(selector.value)
  void measure()
})
onBeforeUnmount(() => { disposed = true; observer?.disconnect() })
onActivated(() => { hostActive = true })
onDeactivated(() => { hostActive = featureSearchOpen.value = shortcutPanelOpen.value = false })
</script>

<template>
  <section v-if="tabs.length" class="workbench-ribbon" data-testid="workbench-ribbon" :dir="direction" :aria-label="label" :style="[ribbonStyle, themeStyle]">
    <Alert v-if="menuError" type="error" :message="menuError" closable show-icon @close="() => { if (props.uiHost?.extensions) props.uiHost.extensions.error.value = '' }" />
    <div v-if="!singleRow" ref="tablist" class="workbench-ribbon-tabs" :class="{ 'is-grid': resolvedVariant === 'grid' }" role="tablist" :aria-label="label" aria-orientation="horizontal" @keydown="onTabKeydown">
      <Button v-for="tab in tabs" :id="`${id}-tab-${tab.id}`" :key="tab.id" type="text" role="tab" class="workbench-ribbon-tab" :styles="{ root: { border: 0 } }" :class="{ 'is-selected': tab.id === activeId, 'is-contextual': tab.contextual, 'is-grid-tab': resolvedVariant === 'grid' }" :style="tabStyle(tab)" :aria-selected="tab.id === activeId" :aria-controls="`${id}-panel`" :tabindex="tab.id === activeId ? 0 : -1" :data-tab-id="tab.id" @mousedown.prevent @click="selectTab(tab.id)">{{ tab.title }}</Button>
      <div v-if="$slots['tab-extra']" class="ribbon-tab-extra"><slot name="tab-extra" /></div>
    </div>
    <div v-else-if="$slots['tab-extra']" class="ribbon-tab-extra ribbon-single-row-extra"><slot name="tab-extra" /></div>
    <div :id="`${id}-panel`" ref="toolbar" class="workbench-ribbon-toolbar" :class="{ 'is-grid': resolvedVariant === 'grid', 'is-single-row': singleRow }" :role="singleRow ? 'group' : 'tabpanel'" :aria-label="singleRow ? label : undefined" :aria-labelledby="singleRow ? undefined : `${id}-tab-${activeId}`">
      <RibbonGridToolbar v-if="resolvedVariant === 'grid' && activeTab" :key="activeTab.id" :groups="activeTab.groups" :title="activeTab.title" :direction="direction" :align-start="activeTab.id === 'data'" @execute="execute">
        <template v-for="(_, name) in $slots" #[name]="slotProps"><slot :name="name" v-bind="slotProps" /></template>
      </RibbonGridToolbar>
      <template v-else>
        <span v-if="resolvedVariant === 'collapsed'" ref="selector" class="ribbon-category-anchor">
          <Popover v-model:open="selectorOpen" :trigger="['hover', 'click']" :placement="direction === 'rtl' ? 'bottomRight' : 'bottomLeft'">
            <Button type="text" size="small" class="ribbon-category-toggle" :styles="{ root: { border: 0 } }" aria-haspopup="menu" :aria-expanded="selectorOpen" @mousedown.prevent @keydown.down.prevent="openSelector" @keydown.esc.stop.prevent="closeSelector">{{ activeTab?.title }}<ChevronDown :size="14" /></Button>
            <template #content><Menu ref="selectorMenu" class="ribbon-category-menu office-command-menu" :items="categoryItems" :selected-keys="activeId ? [activeId] : []" @click="({ key }) => { selectTab(String(key)); closeSelector() }" @keydown.esc.stop.prevent="closeSelector" /></template>
          </Popover>
        </span>
        <div class="ribbon-visible-groups" role="toolbar" :aria-label="activeTab?.title">
          <div v-for="group in visibleGroups" :key="group.id" class="workbench-ribbon-group" role="group" :aria-label="group.title">
            <template v-for="item in group.items" :key="item.id">
              <div v-if="$slots[`item-${item.id}`]" class="ribbon-custom-item" :data-ribbon-item="item.id"><slot :name="`item-${item.id}`" :item="item" :execute="(commandId: string, params?: unknown) => executeSlot(item, commandId, params)" /></div>
                <RibbonItemControl v-else :item="item" @execute="execute" />
            </template>
          </div>
        </div>
        <span v-if="overflowGroups.length" ref="moreButton" class="ribbon-more-anchor" :class="{ 'has-visible-groups': visibleGroups.length > 0 }">
          <Popover v-model:open="moreOpen" trigger="click" :placement="direction === 'rtl' ? 'bottomLeft' : 'bottomRight'" :align="{ overflow: { shiftX: true, adjustX: true, adjustY: true } }" :destroy-on-hidden="true">
            <Tooltip :title="translate('common.more', '更多功能')" :trigger="['hover', 'focus']" :open="!moreOpen && moreTooltipOpen" :mouse-enter-delay="0.6" @open-change="value => { moreTooltipOpen = !moreOpen && value }"><Button type="text" size="small" class="ribbon-more-button" :styles="{ root: { border: 0 } }" :aria-label="translate('common.more', '更多功能')" aria-haspopup="dialog" :aria-expanded="moreOpen" @mousedown.prevent @keydown.down.prevent="openMore" @keydown.esc="closeMore"><MoreVertical :size="CLASSIC_RIBBON.iconSize" /></Button></Tooltip>
            <template #content>
              <RibbonOverflowPanel ref="moreMenuRef" :groups="overflowGroups" :direction="direction" :label="translate('common.more', '更多功能')" @execute="execute" @close="closeMore">
                <template v-for="(_, name) in $slots" #[name]="slotProps"><slot :name="name" v-bind="slotProps" /></template>
              </RibbonOverflowPanel>
            </template>
          </Popover>
        </span>
      </template>
    </div>
    <div v-if="resolvedVariant !== 'grid'" ref="measurer" class="ribbon-measurer" aria-hidden="true" inert>
      <template v-for="group in activeTab?.groups ?? []" :key="group.id">
        <span v-for="item in group.items" :key="item.id" :data-measure-item="ribbonPlacementKey(group.id, item.id)" class="ribbon-measure-item">
          <slot v-if="$slots[`item-${item.id}`]" :name="`item-${item.id}`" :item="item" :measurement="true" :execute="() => undefined" />
          <RibbonItemControl v-else :item="item" measurement />
        </span>
      </template>
    </div>
    <FeatureSearchDialog v-model:open="featureSearchOpen" :tabs="resolvedTabs" :context-groups="contextGroups" @execute="executeSearchResult" />
    <ShortcutPanel v-model:open="shortcutPanelOpen" :registry="uiHost?.extensions?.shortcuts" :tabs="resolvedTabs" :shortcuts="shortcuts" @keydown="onWorkbenchUiShortcut" />
  </section>
</template>

<style scoped>
.workbench-ribbon { position: relative; flex: 0 0 auto; min-width: 0; background: var(--ribbon-background); color: var(--ribbon-text); border-bottom: 1px solid var(--ribbon-border); }
.workbench-ribbon-tabs { display: flex; height: var(--ribbon-tab-height); min-width: 0; gap: 4px; align-items: center; justify-content: safe center; padding: 0 var(--ribbon-horizontal-padding); overflow-x: auto; scrollbar-width: none; border-radius: 6px; background: var(--ribbon-surface); box-sizing: border-box; }
.workbench-ribbon-tabs::-webkit-scrollbar { display: none; }
.workbench-ribbon-tabs.is-grid { align-items: flex-end; justify-content: flex-start; gap: 0; padding-inline: 8px; border-radius: 0; }
.workbench-ribbon-tab { position: relative; box-sizing: border-box; flex: 0 0 auto; height: var(--ribbon-tab-button-height); min-width: 0; padding: 0 8px; border-radius: 2px; color: var(--ribbon-text-secondary); font-size: 14px; line-height: 20px; }
.workbench-ribbon-tab.is-selected,
.workbench-ribbon-tab.is-selected:not(:disabled):hover,
.workbench-ribbon-tab.is-selected:not(:disabled):active { color: var(--ribbon-primary); background: var(--ribbon-active-background); font-weight: 600; box-shadow: var(--ribbon-shadow); }
.workbench-ribbon-tab.is-contextual { color: var(--ribbon-contextual); }
.workbench-ribbon-tabs.is-grid .workbench-ribbon-tab.is-grid-tab { border-radius: 0; background: transparent; color: var(--ribbon-text-secondary); font-weight: 600; }
.workbench-ribbon-tabs.is-grid .workbench-ribbon-tab.is-grid-tab::after { position: absolute; inset-inline: 0; bottom: 0; height: 3px; background: transparent; content: ''; }
.workbench-ribbon-tabs.is-grid .workbench-ribbon-tab.is-grid-tab.is-selected { background: transparent; color: var(--ribbon-primary); box-shadow: none; }
.workbench-ribbon-tabs.is-grid .workbench-ribbon-tab.is-grid-tab.is-selected::after { background: var(--ribbon-primary); }
.workbench-ribbon-tab:focus-visible { outline: 2px solid var(--ribbon-primary); outline-offset: -3px; }
.ribbon-tab-extra { display: flex; flex: 0 0 auto; align-items: center; margin-inline-start: auto; }
.ribbon-tab-extra:empty { display: none; }
.workbench-ribbon-toolbar { display: flex; min-width: 0; height: var(--ribbon-toolbar-height); align-items: center; justify-content: center; padding: 0 var(--ribbon-horizontal-padding); box-sizing: border-box; }
.workbench-ribbon-toolbar.is-grid { display: block; padding: 0; }
.workbench-ribbon-toolbar.is-single-row { justify-content: flex-start; }
.ribbon-category-anchor { display: inline-flex; flex: none; padding-inline-end: 8px; }
.ribbon-category-anchor .ribbon-category-toggle { height: 28px; padding-inline: 12px 8px; gap: 6px; border-radius: 14px; background: var(--ribbon-text); color: var(--ribbon-background); white-space: nowrap; }
.ribbon-category-menu { max-width: 384px; min-width: 160px; }
.ribbon-single-row-extra { justify-content: flex-end; }
.ribbon-visible-groups { display: flex; min-width: 0; align-items: center; }
.workbench-ribbon-group { display: flex; flex: 0 0 auto; gap: var(--ribbon-item-gap); align-items: center; padding: 0 var(--ribbon-group-padding); box-sizing: border-box; }
.workbench-ribbon-group + .workbench-ribbon-group { border-inline-start: var(--ribbon-separator-width) solid var(--ribbon-border); }
.ribbon-more-anchor { display: flex; flex: 0 0 auto; padding-inline-start: var(--ribbon-group-padding); }
.ribbon-more-anchor.has-visible-groups { border-inline-start: var(--ribbon-separator-width) solid var(--ribbon-border); }
.ribbon-more-button { display: inline-flex; box-sizing: border-box; height: var(--ribbon-button-height); width: var(--ribbon-button-height); min-width: var(--ribbon-button-height); align-items: center; justify-content: center; padding: 0; }
.ribbon-more-button :deep(svg) { display: block; flex: 0 0 auto; }
.ribbon-more-button:not(:disabled):hover { background: var(--ribbon-hover-background); }
.ribbon-more-button[aria-expanded="true"]:not(:disabled),
.ribbon-more-button[aria-expanded="true"]:not(:disabled):hover,
.ribbon-more-button[aria-expanded="true"]:not(:disabled):active { background: var(--ribbon-active-background); color: var(--ribbon-primary); }
.ribbon-custom-item { display: inline-flex; align-items: center; min-height: 28px; flex: 0 0 auto; }
.ribbon-measurer { position: absolute; inset-inline-start: 0; top: 0; display: flex; width: 0; height: 0; overflow: hidden; visibility: hidden; pointer-events: none; contain: layout; }
.ribbon-measure-item { display: inline-flex; flex: 0 0 auto; }
</style>
