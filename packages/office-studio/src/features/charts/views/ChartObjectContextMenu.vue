<script setup lang="ts">
import { computed, h, nextTick, onDeactivated, onMounted, onUnmounted, ref, shallowRef, watch } from 'vue'
import { Button, Dropdown, Tooltip } from 'antdv-next'
import '../../../platform/ribbon/office-menu-popup.css'
import { CHART_OBJECT_MENU, type ChartObjectAction, type ChartObjectCapabilities, type ChartObjectTarget } from '../chart-object-commands'
import type { ChartVector } from '../chart-geometry'

const props = defineProps<{
  selected: boolean
  disabled?: boolean
  chartId: string
  menuHost?: HTMLElement | null
  menuPosition?: ChartVector
  capture(): ChartObjectTarget | undefined
  current(target: ChartObjectTarget): boolean
  capabilities(target?: ChartObjectTarget): ChartObjectCapabilities
  execute(action: ChartObjectAction, target: ChartObjectTarget): Promise<boolean>
  move?(target: ChartObjectTarget): boolean
  restoreFocus(target?: ChartObjectTarget): void
  interceptContext?(event: MouseEvent): boolean
  interceptKeyboard?(event: KeyboardEvent): boolean
}>()
const emit = defineEmits<{ (event: 'select'): void }>()
const contextOpen = ref(false), moreOpen = ref(false)
const captured = shallowRef<ChartObjectTarget>()
const items = computed(() => {
  const capabilities = props.capabilities(captured.value)
  const entries = CHART_OBJECT_MENU.filter(entry => !capabilities[entry.action].hidden).map(entry => ({
    key: entry.action, label: h(Tooltip, { title: capabilities[entry.action].reason }, () => h('span', entry.label)),
    disabled: capabilities[entry.action].disabled, danger: entry.action === 'delete', extra: entry.shortcut,
  }))
  return props.move ? [...entries.slice(0, 2), { key: 'move', label: h(Tooltip, { title: capabilities.edit.reason }, () => h('span', '移动图表')),
    disabled: capabilities.edit.disabled, danger: false, extra: undefined }, ...entries.slice(2)] : entries
})
function open(kind: 'context' | 'more', value: boolean): void {
  if (props.disabled) { close(); return }
  if (value) {
    const target = props.capture()
    if (!target || !props.current(target)) return
    captured.value = target; emit('select')
    contextOpen.value = kind === 'context'; moreOpen.value = kind === 'more'
  } else {
    if (kind === 'context') contextOpen.value = false
    else moreOpen.value = false
  }
}
async function choose({ key }: { key: string | number }): Promise<void> {
  if (props.disabled) { close(); return }
  const target = captured.value, action = CHART_OBJECT_MENU.find(entry => entry.action === key)?.action
  contextOpen.value = false; moreOpen.value = false
  if (key === 'move' && target && props.current(target) && !props.capabilities(target).edit.disabled) {
    props.move?.(target); return
  }
  if (!target || !action || !props.current(target)) return
  const accepted = await props.execute(action, target)
  if (action !== 'edit' || !accepted) { await nextTick(); props.restoreFocus(target) }
}
function keyboard(event: KeyboardEvent): void {
  if (props.disabled) return
  if (event.defaultPrevented || event.isComposing || event.keyCode === 229) return
  if (props.interceptKeyboard?.(event)) return
  if (event.key === 'ContextMenu' || event.key === 'F10' && event.shiftKey && !event.ctrlKey && !event.metaKey && !event.altKey) {
    event.preventDefault(); event.stopPropagation(); open('context', true)
  } else if (event.key === 'Escape' && (contextOpen.value || moreOpen.value)) {
    event.preventDefault(); event.stopPropagation(); close(true)
  }
}
function context(event: MouseEvent): void {
  if (props.disabled) { event.preventDefault(); close(); return }
  if (props.interceptContext?.(event)) { contextOpen.value = false; moreOpen.value = false; event.preventDefault(); event.stopPropagation() }
}
function close(restore = false): void {
  const target = captured.value
  contextOpen.value = false; moreOpen.value = false; captured.value = undefined
  if (restore) void nextTick(() => {
    requestAnimationFrame(() => { if (!contextOpen.value && !moreOpen.value) props.restoreFocus(target) })
  })
}
function popupKeyDown(event: KeyboardEvent): void {
  if ((contextOpen.value || moreOpen.value) && event.key === 'Escape' && !event.isComposing && event.keyCode !== 229) {
    event.preventDefault(); event.stopPropagation(); close(true)
  }
}
watch(() => captured.value && props.current(captured.value), current => { if (captured.value && !current) close() }, { flush: 'sync' })
watch(() => props.selected, selected => { if (!selected) close() })
watch(() => props.disabled, disabled => { if (disabled) close() }, { flush: 'sync' })
onMounted(() => document.addEventListener('keydown', popupKeyDown, true))
onUnmounted(() => document.removeEventListener('keydown', popupKeyDown, true))
onDeactivated(() => close())
defineExpose({ openKeyboard: () => open('context', true), close })
</script>

<template>
  <div class="chart-context-controls" :data-chart-menu-id="chartId" @keydown="keyboard" @contextmenu.capture="context">
    <Dropdown :disabled="disabled" :trigger="['contextmenu']" :open="contextOpen" :menu="{ items, selectable: false }" :classes="{ root: 'office-command-menu' }" auto-focus destroy-on-hidden
      @update:open="value => open('context', value)" @menu-click="choose">
      <slot />
    </Dropdown>
    <Teleport :to="menuHost ?? 'body'" :disabled="!menuHost">
      <div v-if="selected && !disabled && (!menuHost || menuPosition)" class="chart-context-more-controls" :class="{ 'chart-menu-viewport-anchor': menuHost }"
        :data-chart-menu-id="chartId" :style="menuHost && menuPosition ? { left: `${menuPosition.x}px`, top: `${menuPosition.y}px` } : undefined" @keydown="keyboard">
        <Dropdown :trigger="['click']" :open="moreOpen" :menu="{ items, selectable: false }" :classes="{ root: 'office-command-menu' }" auto-focus destroy-on-hidden
          @update:open="value => open('more', value)" @menu-click="choose">
          <Tooltip title="图表菜单">
            <Button class="chart-object-more" type="default" size="small" aria-label="图表菜单" :aria-expanded="moreOpen"
              @pointerdown.stop @click.stop>···</Button>
          </Tooltip>
        </Dropdown>
      </div>
    </Teleport>
  </div>
</template>

<style scoped>
.chart-context-controls { position: absolute; inset: 0; pointer-events: none; }
.chart-context-more-controls { position: absolute; inset: 0; pointer-events: none; }
.chart-menu-viewport-anchor { inset: auto; width: 32px; height: 24px; z-index: var(--chart-author-layer); }
.chart-object-more { position: absolute; right: 8px; top: 8px; min-width: 32px; pointer-events: auto; }
.chart-menu-viewport-anchor .chart-object-more { position: static; }
</style>
