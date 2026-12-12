<script setup lang="ts">
import { computed, inject, nextTick, onBeforeUnmount, ref, useId, watch, watchPostEffect } from 'vue'
import { Button, Menu, Popover, Select, Tooltip } from 'antdv-next'
import type { MenuInfo, MenuRef } from 'antdv-next'
import { ChevronDown } from 'lucide-vue-next'
import { CLASSIC_RIBBON, GRID_RIBBON, ribbonInvocation, visibleRibbonItems, type RibbonItem } from './ribbon-schema'
import { OfficeTranslatorKey } from '../../i18n/office-i18n'
import { provideRibbonPopupScope, RibbonPopupScopeKey, RibbonEditorFocusScopeKey } from './ribbon-popup-scope'
import { useRibbonTheme } from './ribbon-theme'
import { createRibbonMenuModel, ribbonMenuInvocation, ribbonSwatchColumns, ribbonSwatchTarget } from './ribbon-command-menu'
import RibbonEditableSelect from './RibbonEditableSelect.vue'
import './office-menu-popup.css'

const props = withDefaults(defineProps<{ item: RibbonItem; overflow?: boolean; measurement?: boolean; grid?: boolean; large?: boolean; alignStart?: boolean; showLabel?: boolean; iconSize?: number; fullWidth?: boolean }>(), { overflow: false, measurement: false, grid: false, large: false, alignStart: false, fullWidth: false })
const emit = defineEmits<{ execute: [commandId: string, params?: unknown] }>()
const translate = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const localOpen = ref(false)
const root = ref<HTMLElement>()
const panel = ref<HTMLElement>()
const menuRef = ref<MenuRef | null>(null)
const popupId = useId()
const popupScope = inject(RibbonPopupScopeKey, undefined)
const editorFocusScope = inject(RibbonEditorFocusScopeKey, undefined)
const childPopupScope = provideRibbonPopupScope(popupScope?.direction)
const direction = childPopupScope.direction
const themeStyle = useRibbonTheme()
const trigger = ref<HTMLElement>()
const tooltipOpen = ref(false)
const open = computed({
  get: () => popupScope ? popupScope.activeId.value === popupId : localOpen.value,
  set: (value: boolean) => {
    if (value && (props.item.disabled || props.item.hidden || props.measurement)) return
    if (popupScope) {
      if (value) popupScope.activeId.value = popupId
      else if (popupScope.activeId.value === popupId) popupScope.close()
    } else localOpen.value = value
    if (!value) childPopupScope.close()
    tooltipOpen.value = false
  },
})
const classicStyle = { '--ribbon-button-height': `${CLASSIC_RIBBON.buttonHeight}px`, '--ribbon-selector-height': `${CLASSIC_RIBBON.selectorHeight}px` }
const children = computed(() => visibleRibbonItems(props.item.children ?? []))
const paletteColumns = computed(() => ribbonSwatchColumns(props.item.swatchColumns, children.value))
const menuModel = computed(() => createRibbonMenuModel(children.value))
const showLabel = computed(() => {
  if (props.grid && props.large && props.item.type !== 'menu') return true
  const requested = props.showLabel ?? props.item.showLabel
  return requested ?? !props.item.icon
})
const iconSize = computed(() => props.iconSize ?? (props.grid && props.large ? GRID_RIBBON.largeIconSize : CLASSIC_RIBBON.iconSize))
const description = computed(() => props.item.disabledReason && props.item.disabled ? `${props.item.title}：${props.item.disabledReason}` : props.item.tooltip ?? props.item.title)
const isDropdown = computed(() => (props.item.type === 'menu' || props.item.type === 'split') && (children.value.length > 0 || Boolean(props.item.popupComponent)))
const style = computed(() => props.item.width && !props.overflow && !props.grid ? { width: `${props.item.width}px` } : undefined)
const itemStyle = computed(() => [classicStyle, style.value, themeStyle.value, { '--ribbon-icon-size': `${iconSize.value}px`, '--ribbon-grid-button-size': `${GRID_RIBBON.buttonSize}px`, '--ribbon-grid-row-height': `${GRID_RIBBON.rowHeight}px` }])

watchPostEffect(() => {
  // Ant Menu 1.8 forwards class/style but omits arbitrary ARIA and data attrs.
  // Decorate its exposed list; rendering and keyboard navigation remain Ant's.
  const list = menuRef.value?.menu?.list
  if (!list) return
  list.setAttribute('aria-label', props.item.title)
  list.setAttribute('dir', direction.value)
  if (editorFocusScope) list.setAttribute('data-ribbon-editor-owner', editorFocusScope.ownerId)
})

function execute(value?: unknown) {
  if (props.measurement) return
  const invocation = ribbonInvocation(props.item, typeof value === 'string' || typeof value === 'number' ? value : undefined)
  if (invocation) {
    open.value = false
    emit('execute', invocation.commandId, invocation.params)
  }
}

function forward(commandId: string, params?: unknown, options?: { keepOpen?: boolean }) {
  if (!commandId || props.item.disabled || props.item.hidden || props.measurement) return
  if (!options?.keepOpen) open.value = false
  emit('execute', commandId, params)
}

function executeMenuItem({ key }: MenuInfo) {
  if (props.item.disabled || props.item.hidden || props.measurement) return
  const invocation = ribbonMenuInvocation(menuModel.value, String(key))
  if (!invocation) return
  open.value = false
  emit('execute', invocation.commandId, invocation.params)
}

async function openMenu(event: KeyboardEvent, last = false) {
  if (props.item.disabled || props.measurement || !isDropdown.value) return
  if (event.currentTarget instanceof HTMLElement) trigger.value = event.currentTarget
  open.value = true
  await nextTick()
  const controls = menuRef.value?.menu?.list.querySelectorAll<HTMLElement>('[role="menuitem"]:not([aria-disabled="true"])')
  const target = last ? controls?.[controls.length - 1] : controls?.[0]
  if (target) target.focus()
  else if (menuRef.value) menuRef.value.focus()
  else panel.value?.querySelector<HTMLElement>('button:not(:disabled), input:not(:disabled), [tabindex="0"]')?.focus()
}

function onPaletteKeydown(event: KeyboardEvent) {
  if (!paletteColumns.value || !open.value || event.defaultPrevented || event.isComposing || event.keyCode === 229
    || event.ctrlKey || event.metaKey || event.altKey || event.shiftKey || !event.key.startsWith('Arrow')) return
  const list = menuRef.value?.menu?.list
  if (!list || !(event.target instanceof HTMLElement)) return
  const controls = Array.from(list.querySelectorAll<HTMLElement>('[role="menuitem"]'))
  const index = controls.findIndex(control => control.contains(event.target as Node))
  if (index < 0) return
  event.preventDefault()
  event.stopPropagation()
  const next = ribbonSwatchTarget(index, event.key, paletteColumns.value, direction.value === 'rtl',
    controls.map(control => control.getAttribute('aria-disabled') === 'true' || control.classList.contains('ant-menu-item-disabled')))
  controls[next]?.focus()
}

function closeMenu() {
  open.value = false
  const target = trigger.value ?? root.value?.querySelector<HTMLButtonElement>('button[aria-haspopup]')
  if (target?.isConnected) target.focus({ preventScroll: true })
}

function onTriggerEscape(event: KeyboardEvent) {
  if (!open.value || event.isComposing || event.keyCode === 229) return
  event.preventDefault(); event.stopPropagation(); closeMenu()
}

function onPanelKeydown(event: KeyboardEvent) {
  if (event.defaultPrevented || event.isComposing || event.keyCode === 229) return
  if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); closeMenu(); return }
  if (event.key === 'Tab') { open.value = false; return }
  if (event.target instanceof HTMLElement && event.target.matches('input, textarea, [contenteditable="true"]')) return
  if (event.target instanceof HTMLElement && event.target.closest('[role="combobox"]')) return
}

watch(() => props.item.disabled || props.item.hidden || !isDropdown.value, (unavailable) => {
  if (unavailable && props.item.type !== 'select') open.value = false
})
watch(() => props.item.disabled || props.item.hidden, (unavailable) => { if (unavailable) open.value = false })
watch(open, (value) => { if (!value) { childPopupScope.close(); tooltipOpen.value = false } })
onBeforeUnmount(() => { open.value = false })
</script>

<template>
  <span ref="root" class="workbench-ribbon-item" :data-ribbon-editor-owner="editorFocusScope?.ownerId" :class="{ 'is-overflow': overflow, 'is-active': item.activated, 'is-disabled': item.disabled || measurement, 'has-label': showLabel, 'has-icon': Boolean(item.icon), 'is-selector': isDropdown || item.type === 'select', 'is-grid': grid, 'is-grid-large': grid && large, 'is-grid-full-width': grid && fullWidth, 'is-grid-align-start': grid && !large && alignStart && Boolean(item.icon) && !showLabel }" :style="itemStyle" :data-ribbon-item="item.id">
    <component v-if="item.inlineComponent" :is="item.inlineComponent" v-bind="item.popupProps" :disabled="item.disabled || measurement" :measurement="measurement" :grid="grid" :overflow="overflow" :icon-size="iconSize" :open="open" @update:open="(value: boolean) => { open = value }" @insert="(value: unknown, options?: { keepOpen?: boolean }) => forward(item.popupCommandId ?? item.commandId ?? '', value, options)" @execute="forward" />
    <Tooltip v-else :styles="{ root: { pointerEvents: 'none' }, container: { pointerEvents: 'none' }, arrow: { pointerEvents: 'none' } }" :title="measurement ? undefined : description" :trigger="['hover', 'focus']" :open="!open && tooltipOpen" :mouse-enter-delay="0.6" @open-change="value => { tooltipOpen = !open && value }">
      <span v-if="item.type === 'select'" class="ribbon-select-wrap">
        <label :for="`${popupId}-select`" :class="overflow ? 'ribbon-select-label' : grid && (large || showLabel) ? 'ribbon-grid-select-title' : 'ribbon-sr-only'">{{ item.title }}</label>
        <RibbonEditableSelect v-if="item.edit" v-model:open="open" :input-id="`${popupId}-select`" :item="item" :measurement="measurement" class="ribbon-select"
          :style="{ width: grid && fullWidth ? '100%' : `${item.width ?? 96}px`, minWidth: grid && fullWidth ? '0' : undefined }" @execute="execute" />
        <Select v-else
          :id="`${popupId}-select`" :value="item.value == null ? undefined : item.value" :options="item.options ?? []" :disabled="item.disabled || measurement"
          :placeholder="item.placeholder ?? (item.value === null ? translate('common.mixed', '混合') : item.title)" :aria-label="item.title" size="small" variant="borderless"
          class="ribbon-select" :style="{ width: overflow ? '150px' : grid && fullWidth ? '100%' : `${item.width ?? 96}px`, height: `${grid && !overflow ? GRID_RIBBON.rowHeight : CLASSIC_RIBBON.selectorHeight}px`, alignItems: 'center', flex: overflow ? '1 1 0' : undefined, minWidth: overflow || (grid && fullWidth) ? '0' : undefined, maxWidth: overflow ? '150px' : undefined }" :popup-match-select-width="false"
          :open="open" @open-change="value => { open = value }" @change="execute"
        >
          <template #optionRender="{ option }"><span :data-ribbon-editor-owner="editorFocusScope?.ownerId" :style="option.data.preview">{{ option.data.label }}</span></template>
        </Select>
      </span>
      <span v-else-if="isDropdown" class="ribbon-dropdown" :class="{ 'ribbon-split': item.type === 'split' }">
        <Button v-if="item.type === 'split'" type="text" size="small" class="ribbon-button" :styles="{ root: { border: 0 } }" :class="{ 'is-active': item.activated }" :disabled="item.disabled || measurement" :aria-label="item.title" :aria-pressed="item.activated === undefined ? undefined : item.activated" @mousedown.prevent @click="execute()">
          <span v-if="item.icon" class="ribbon-button-icon" aria-hidden="true"><component :is="item.icon" :size="iconSize" :style="{ color: item.iconColor }" /><span v-if="item.swatch" class="ribbon-icon-color-bar" :style="{ backgroundColor: item.swatch }" /></span>
          <span v-else-if="item.swatch" class="ribbon-color-swatch" :style="{ backgroundColor: item.swatch }" aria-hidden="true" /><span v-if="showLabel" class="ribbon-button-label">{{ item.title }}</span>
        </Button>
        <Popover v-model:open="open" trigger="click" :placement="direction === 'rtl' ? 'bottomRight' : 'bottomLeft'" :align="{ overflow: { shiftX: true, shiftY: true, adjustX: true, adjustY: true } }" :destroy-on-hidden="!item.popupComponent">
          <Button type="text" size="small" class="ribbon-button" :styles="{ root: { border: 0 } }" :class="{ 'ribbon-split-arrow': item.type === 'split', 'is-active': item.activated }" :disabled="item.disabled || measurement" :aria-label="item.type === 'split' ? `${item.title}选项` : item.title" :aria-pressed="item.type === 'menu' ? item.activated : undefined" :aria-haspopup="item.popupComponent ? 'dialog' : 'menu'" :aria-expanded="open" :aria-controls="popupId" @mousedown.prevent @keydown.down.prevent.stop="openMenu" @keydown.up.prevent.stop="openMenu($event, true)" @keydown.esc="onTriggerEscape">
            <span v-if="item.type === 'menu' && item.icon" class="ribbon-button-icon" aria-hidden="true"><component :is="item.icon" :size="iconSize" :style="{ color: item.iconColor }" /></span>
            <span class="ribbon-dropdown-caption"><span v-if="item.type === 'menu' && showLabel" class="ribbon-button-label">{{ item.title }}</span><ChevronDown class="ribbon-dropdown-chevron" :size="12" aria-hidden="true" /></span>
          </Button>
          <template #content>
            <div v-if="item.popupComponent" :id="popupId" ref="panel" class="ribbon-component-popup" role="dialog" :data-ribbon-editor-owner="editorFocusScope?.ownerId" :dir="direction" :style="themeStyle" :aria-label="item.title" @keydown="onPanelKeydown">
              <component :is="item.popupComponent" v-bind="item.popupProps" :disabled="item.disabled || measurement" :open="open" @update:open="(value: boolean) => { open = value }" @insert="(value: unknown, options?: { keepOpen?: boolean }) => forward(item.popupCommandId ?? item.commandId ?? '', value, options)" @execute="forward" />
            </div>
            <div v-else :id="popupId" ref="panel" class="ribbon-command-menu-host" @keydown.capture="onPaletteKeydown" :data-ribbon-editor-owner="editorFocusScope?.ownerId" :dir="direction" :style="themeStyle" @keydown.esc.capture.stop.prevent="closeMenu">
              <Menu ref="menuRef" :aria-label="item.title" class="ribbon-command-menu office-command-menu"
                :class="{ 'ribbon-palette': paletteColumns }" :style="paletteColumns ? { '--swatch-columns': paletteColumns } : undefined" :items="menuModel.items" :selected-keys="menuModel.selectedKeys" :trigger-sub-menu-action="'click'" @click="executeMenuItem" />
            </div>
          </template>
        </Popover>
      </span>
      <Button v-else type="text" size="small" class="ribbon-button" :styles="{ root: { border: 0 } }" :class="{ 'is-active': item.activated }" :disabled="item.disabled || measurement" :aria-label="item.title" :aria-pressed="item.activated === undefined ? undefined : item.activated" @mousedown.prevent @click="event => { if (!item.subId || event.detail <= 1) execute() }" @dblclick="item.subId && forward(item.subId)">
        <span v-if="item.icon" class="ribbon-button-icon" aria-hidden="true"><component :is="item.icon" :size="iconSize" :style="{ color: item.iconColor }" /><span v-if="item.swatch" class="ribbon-icon-color-bar" :style="{ backgroundColor: item.swatch }" /></span>
        <span v-else-if="item.swatch" class="ribbon-color-swatch" :style="{ backgroundColor: item.swatch }" aria-hidden="true" /><span v-if="showLabel" class="ribbon-button-label">{{ item.title }}</span>
      </Button>
    </Tooltip>
  </span>
</template>

<style scoped>
.workbench-ribbon-item { display: inline-flex; box-sizing: border-box; flex: 0 0 auto; min-width: var(--ribbon-button-height); height: var(--ribbon-selector-height); align-items: center; vertical-align: middle; }
.workbench-ribbon-item.is-grid { box-sizing: border-box; width: 100%; min-width: var(--ribbon-grid-button-size); height: 100%; }
.ribbon-button { display: inline-flex; box-sizing: border-box; min-width: var(--ribbon-button-height); height: var(--ribbon-button-height); padding: 0; gap: 4px; align-items: center; justify-content: center; font-size: 14px; line-height: 20px; white-space: nowrap; color: var(--ribbon-text); border-radius: 4px; }
.workbench-ribbon-item.is-grid :deep(.ant-tooltip-trigger) { display: flex; width: 100%; height: 100%; }
.workbench-ribbon-item.is-grid .ribbon-button { width: 100%; min-width: var(--ribbon-grid-button-size); height: 100%; padding-inline: 4px; font-size: 12px; line-height: 16px; }
.ribbon-button-icon > :deep(svg) { display: block; width: var(--ribbon-icon-size); height: var(--ribbon-icon-size); }
.workbench-ribbon-item.is-grid.is-grid-large .ribbon-button { flex-direction: column; gap: 2px; padding: 2px 4px; white-space: normal; }
.workbench-ribbon-item.is-grid.is-grid-large .ribbon-button :deep(svg) { flex: 0 0 auto; }
.ribbon-button-label { min-width: 0; max-width: 100%; overflow: hidden; text-overflow: ellipsis; }
.workbench-ribbon-item.is-grid.is-grid-large .ribbon-button-label { white-space: nowrap; }
.ribbon-dropdown-caption { display: inline-flex; min-width: 0; max-width: 100%; align-items: center; justify-content: center; gap: 4px; }
.ribbon-dropdown-caption .ribbon-dropdown-chevron { display: block; width: 12px; height: 12px; flex: 0 0 12px; }
.has-label .ribbon-button { padding-inline: 6px; }
.workbench-ribbon-item:not(.has-icon) .ribbon-button { padding-inline: 8px; }
.is-selector .ribbon-button { height: var(--ribbon-selector-height); }
.ribbon-button :deep(svg) { flex-shrink: 0; }
.ribbon-color-swatch { display: inline-block; width: 14px; height: 14px; flex: 0 0 14px; border: 1px solid var(--ribbon-border); border-radius: 2px; }
.ribbon-button-icon { position: relative; display: inline-flex; flex: 0 0 auto; align-items: center; justify-content: center; }
.ribbon-icon-color-bar { position: absolute; inset-inline: 0; bottom: -2px; height: 3px; border-radius: 1px; }
.ribbon-button:disabled .ribbon-icon-color-bar { opacity: 0.35; }
.ribbon-button:focus-visible { outline: 2px solid var(--ribbon-primary); outline-offset: -2px; }
.ribbon-select-wrap { display: flex; min-width: 0; max-width: 100%; align-items: center; gap: 12px; }
.workbench-ribbon-item.is-grid .ribbon-select-wrap { box-sizing: border-box; width: 100%; height: 100%; flex-direction: column; align-items: stretch; justify-content: center; gap: 2px; }
.ribbon-grid-select-title { display: block; overflow: hidden; font-size: 11px; line-height: 14px; text-align: center; text-overflow: ellipsis; white-space: nowrap; }
.workbench-ribbon-item .ribbon-select { box-sizing: border-box; min-width: 52px; height: var(--ribbon-selector-height); align-items: center; padding-block: 0; border-radius: 4px; font-size: 14px; line-height: 20px; }
.ribbon-select :deep(.ant-select-suffix) { display: inline-flex; align-items: center; justify-content: center; line-height: 0; }
.ribbon-select :deep(.ant-select-suffix svg) { display: block; width: 12px; height: 12px; flex: 0 0 12px; }
.workbench-ribbon-item:not(.is-disabled) .ribbon-select:hover { background: var(--ribbon-hover-background); }
.workbench-ribbon-item.is-grid .ribbon-select, .workbench-ribbon-item.is-grid .ribbon-select :deep(input) { font-size: 12px; line-height: 16px; }
.workbench-ribbon-item.is-grid:not(.is-grid-large):not(.is-overflow) .ribbon-select-wrap { flex-direction: row; align-items: center; gap: 4px; }
.workbench-ribbon-item.is-grid:not(.is-grid-large):not(.is-overflow) .ribbon-grid-select-title { flex: 0 1 auto; max-width: 40%; text-align: start; }
.workbench-ribbon-item.is-grid:not(.is-grid-large):not(.is-overflow) .ribbon-select { box-sizing: border-box; min-width: 0; height: var(--ribbon-grid-row-height); flex: 1 1 auto; border: 1px solid var(--ribbon-border); background: var(--ribbon-background); }
.workbench-ribbon-item.is-grid:not(.is-grid-large):not(.is-overflow) .ribbon-select:focus-within { border-color: var(--ribbon-primary); }
.workbench-ribbon-item.is-grid-align-start .ribbon-button:not(.ribbon-split-arrow) { justify-content: flex-start; }
.ribbon-sr-only { position: absolute; width: 1px; height: 1px; padding: 0; margin: -1px; overflow: hidden; clip-path: inset(50%); white-space: nowrap; border: 0; }
.ribbon-dropdown { display: flex; align-items: center; }
.ribbon-split .ribbon-button:not(.ribbon-split-arrow) { min-width: var(--ribbon-selector-height); padding-inline: 4px; }
.ribbon-dropdown .ribbon-button.ribbon-split-arrow { min-width: 24px; width: 24px; padding: 0; border-start-start-radius: 0; border-end-start-radius: 0; }
.ribbon-dropdown .ribbon-button.ribbon-split-arrow::before { position: absolute; inset-block: 0; inset-inline-start: 0; width: 1px; background: var(--ribbon-border); content: ''; pointer-events: none; }
.workbench-ribbon-item.is-grid .ribbon-dropdown { width: 100%; height: 100%; }
.workbench-ribbon-item.is-grid.has-icon .ribbon-dropdown { min-width: calc(var(--ribbon-icon-size) + 24px); }
.workbench-ribbon-item.is-grid .ribbon-split .ribbon-button:not(.ribbon-split-arrow) { width: auto; min-width: calc(var(--ribbon-icon-size) + 8px); flex: 1 1 auto; }
.workbench-ribbon-item.is-grid .ribbon-button.ribbon-split-arrow { width: 16px; min-width: 16px; flex: 0 0 16px; padding: 0; justify-content: center; }
.workbench-ribbon-item.is-grid .ribbon-button.ribbon-split-arrow::before { display: none; }
.workbench-ribbon-item.is-grid.is-grid-large .ribbon-split-arrow { flex-direction: row; gap: 0; padding: 0; }
.ribbon-command-menu { min-width: min(180px, calc(100vw - 48px)); max-width: calc(100vw - 48px); color: var(--ribbon-text); }
.ribbon-command-menu :deep(.ant-menu-item), .ribbon-command-menu :deep(.ant-menu-submenu-title) { min-height: 30px; height: auto; line-height: 22px; padding-block: 4px; white-space: normal; }
.ribbon-command-menu :deep(.ribbon-menu-item-label) { display: flex; min-width: 0; align-items: center; gap: 12px; }
.ribbon-command-menu :deep(.ribbon-menu-item-text) { min-width: 0; overflow-wrap: anywhere; }
.ribbon-command-menu :deep(.ribbon-menu-item-shortcut) { flex: 0 0 auto; margin-inline-start: auto; color: var(--ribbon-text-secondary); font-size: 11px; }
.ribbon-component-popup { display: flex; flex-direction: column; box-sizing: border-box; max-width: calc(100vw - 48px); max-height: calc(100vh - 32px); max-height: calc(100dvh - 32px); overflow: auto; overscroll-behavior: contain; }
.ribbon-component-popup > :deep(*) { flex-shrink: 1; min-height: 0; max-width: 100%; }
.ribbon-button:not(:disabled):hover { background: var(--ribbon-hover-background); }
.ribbon-button.is-active:not(:disabled),
.ribbon-button[aria-expanded="true"]:not(:disabled),
.ribbon-button.is-active:not(:disabled):hover,
.ribbon-button[aria-expanded="true"]:not(:disabled):hover,
.ribbon-button.is-active:not(:disabled):active,
.ribbon-button[aria-expanded="true"]:not(:disabled):active { background: var(--ribbon-active-background); color: var(--ribbon-primary); }
.ribbon-button:disabled { color: var(--ribbon-disabled); background: transparent; cursor: not-allowed; }
.workbench-ribbon-item.is-grid.is-overflow { width: auto; min-width: 28px; height: auto; min-height: 28px; }
.is-overflow > :deep(span), .is-overflow .ribbon-dropdown, .is-overflow .ribbon-select-wrap { width: 100%; }
.is-overflow .ribbon-button { width: 100%; height: auto; min-height: 28px; justify-content: flex-start; white-space: normal; text-align: start; }
.workbench-ribbon-item.is-grid.is-overflow .ribbon-button { height: auto; min-height: 28px; }
.workbench-ribbon-item.is-overflow .ribbon-select-wrap { flex-direction: row; align-items: center; justify-content: space-between; gap: 12px; }
.workbench-ribbon-item.is-overflow .ribbon-dropdown { align-items: stretch; }
.is-overflow .ribbon-select { flex: 1; min-width: 0; max-width: 150px; }
.is-overflow .ribbon-select-label { min-width: 0; flex: 0 1 auto; overflow: hidden; font-size: 13px; text-overflow: ellipsis; white-space: nowrap; }
.is-overflow .ribbon-split-arrow { width: 24px; flex: 0 0 24px; }
.workbench-ribbon-item.is-overflow .ribbon-button.ribbon-split-arrow { width: 24px; min-width: 24px; flex: 0 0 24px; padding: 0; justify-content: center; }
.is-overflow .ribbon-button:not(.ribbon-split-arrow) .ribbon-dropdown-caption { flex: 1 1 auto; justify-content: space-between; }
.ribbon-command-menu.office-command-menu.ribbon-palette {
  --ribbon-swatch-size: 20px; --ribbon-swatch-radius: 4px;
  display: grid; grid-template-columns: repeat(var(--swatch-columns), 20px); gap: 12px 8px; padding: 6px;
  min-width: 0; width: max-content; overflow-x: auto;
}
.ribbon-palette.ant-menu::before, .ribbon-palette.ant-menu::after { display: none; }
.ribbon-palette.ant-menu :deep(.ant-menu-item) {
  width: 20px; height: 20px; min-height: 20px; margin: 0; padding: 0; border-radius: 4px; background: transparent;
}
.ribbon-palette.ant-menu :deep(.ant-menu-item .ribbon-menu-swatch) {
  box-sizing: border-box; width: 20px; height: 20px; border: 1px solid var(--ribbon-border); border-radius: 4px;
}
.ribbon-palette.ant-menu :deep(.ant-menu-title-content) {
  position: absolute; width: 1px; height: 1px; padding: 0; margin: -1px; overflow: hidden; clip-path: inset(50%);
}
.ribbon-palette.ant-menu :deep(.ant-menu-item:not(.ant-menu-item-disabled):is(:hover, :focus-visible, .ant-menu-item-selected)) {
  outline: 1.5px solid var(--ribbon-primary); outline-offset: 1px;
}
.ribbon-palette.ant-menu :deep(.ant-menu-item-disabled .ribbon-menu-swatch) { opacity: .45; }
</style>
