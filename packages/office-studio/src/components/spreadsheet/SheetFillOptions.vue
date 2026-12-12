<script setup lang="ts">
import { computed, h, nextTick, onActivated, onDeactivated, onMounted, onUnmounted, ref, useId, watch, type CSSProperties, type VNode } from 'vue'
import { Button, Dropdown, Tooltip } from 'antdv-next'
import { ChevronDown, Copy } from 'lucide-vue-next'
import '../../platform/ribbon/office-menu-popup.css'
import type { SheetFillOptionsView } from '../../features/sheet-workbench/sheet-fill-store.ts'
import type { SheetFillApplyType } from '../../features/sheet-workbench/sheet-fill.ts'

const props = defineProps<{ options: SheetFillOptionsView; position: CSSProperties; revision?: number;
  selectionKey: string; label?: string; labels?: Partial<Record<SheetFillApplyType, string>> }>()
const emit = defineEmits<{
  (event: 'refill', value: { sessionId: string; applyType: SheetFillApplyType }): void
  (event: 'restore-focus'): void
}>()
const open = ref(false), owner = useId().replace(/:/g, '-')
const popupClass = `sheet-fill-options-popup-${owner}`
let active = true, focusRequest = 0, focusFrame = 0
const modes = ['COPY', 'SERIES', 'ONLY_FORMAT', 'NO_FORMAT'] as const
const defaultLabels: Record<SheetFillApplyType, string> = { COPY: '复制单元格', SERIES: '填充序列',
  ONLY_FORMAT: '仅填充格式', NO_FORMAT: '不带格式填充' }
const menu = computed(() => {
  const { id, supportsSeries, applyType } = props.options
  const revision = props.revision, selection = props.selectionKey
  const available = modes.filter(key => key !== 'SERIES' || supportsSeries)
  return { items: available.map(key => ({ key, label: props.labels?.[key] ?? defaultLabels[key] })),
    selectable: true, selectedKeys: [applyType], onClick: ({ key }: { key: string }) => {
      const mode = available.find(value => value === key)
      if (!mode || !active || !open.value || id !== props.options.id || revision !== props.revision
        || selection !== props.selectionKey || mode === 'SERIES' && !props.options.supportsSeries) return
      closeAndRestore()
      emit('refill', { sessionId: id, applyType: mode })
    } }
})
function owns(element: Element | null): boolean {
  return Boolean(element && (element.closest(`[data-sheet-fill-options-owner="${owner}"]`) || element.closest(`.${popupClass}`)))
}
function focusMenu(): void {
  const request = ++focusRequest, id = props.options.id, revision = props.revision, selection = props.selectionKey
  cancelAnimationFrame(focusFrame)
  void nextTick(() => {
    const attempt = (remaining: number) => {
      focusFrame = 0
      if (!active || request !== focusRequest || !open.value || props.options.id !== id
        || props.revision !== revision || props.selectionKey !== selection) return
      const focused = document.activeElement
      if (focused !== document.body && !owns(focused)) return
      const popupMenu = document.querySelector<HTMLElement>(`.${popupClass} [role="menu"]`)
      if (popupMenu) popupMenu.focus({ preventScroll: true })
      else if (remaining > 0) focusFrame = requestAnimationFrame(() => attempt(remaining - 1))
    }
    focusFrame = requestAnimationFrame(() => attempt(2))
  })
}
function setOpen(value: boolean): void {
  if (!active || value === open.value) return
  if (!value) { closeAndRestore(); return }
  open.value = true
  focusMenu()
}
function closeAndRestore(): void {
  const id = props.options.id, revision = props.revision, selection = props.selectionKey
  open.value = false
  const request = ++focusRequest
  void nextTick(() => {
    if (active && request === focusRequest && !open.value && props.options.id === id
      && props.revision === revision && props.selectionKey === selection
      && (document.activeElement === document.body || owns(document.activeElement))) emit('restore-focus')
  })
}
function onKeydown(event: KeyboardEvent): void {
  if (!active || event.defaultPrevented || event.isComposing || event.keyCode === 229) return
  if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); closeAndRestore() }
  else if (event.key === 'ArrowDown' && !open.value) { event.preventDefault(); setOpen(true) }
}
const popup = (node: VNode) => h('div', { onKeydownCapture: onKeydown }, [node])
function onFocusIn(event: FocusEvent): void {
  if (open.value && event.target instanceof Element && !owns(event.target)) { open.value = false; focusRequest++ }
}
watch([() => props.options.id, () => props.options.unitId, () => props.options.sheetId, () => props.options.userId,
  () => props.revision, () => props.selectionKey, () => props.position.left, () => props.position.top], () => {
  open.value = false; focusRequest++; cancelAnimationFrame(focusFrame)
}, { flush: 'sync' })
function onWheel(): void { if (active && open.value) closeAndRestore() }
onMounted(() => {
  document.addEventListener('focusin', onFocusIn, true)
  document.addEventListener('wheel', onWheel, { capture: true, passive: true })
})
onActivated(() => { active = true })
onDeactivated(() => { active = false; open.value = false; focusRequest++; cancelAnimationFrame(focusFrame) })
onUnmounted(() => { active = false; open.value = false; focusRequest++; cancelAnimationFrame(focusFrame); document.removeEventListener('focusin', onFocusIn, true); document.removeEventListener('wheel', onWheel, true) })
</script>

<template>
  <Dropdown :open="open" :trigger="['click']" :menu="menu" :popup-render="popup"
    :classes="{ root: `sheet-fill-options-popup office-command-menu ${popupClass}` }" :auto-focus="false"
    :destroy-on-hidden="true" :auto-adjust-overflow="true" placement="bottomLeft" @open-change="setOpen">
    <Tooltip :title="label ?? '自动填充选项'" :open="open ? false : undefined">
      <Button class="sheet-fill-options" :style="position" :data-sheet-fill-options-owner="owner" size="small"
        :aria-label="label ?? '自动填充选项'" :aria-expanded="open" aria-haspopup="menu"
        @pointerdown.stop @keydown.stop="onKeydown" @dblclick.stop @contextmenu.stop>
        <Copy :size="14" /><ChevronDown :size="12" />
      </Button>
    </Tooltip>
  </Dropdown>
</template>

<style scoped>
.sheet-fill-options { position: absolute; z-index: 4; display: inline-flex; align-items: center; justify-content: center;
  gap: 8px; width: 24px; height: 24px; padding: 0 4px; color: var(--sheet-canvas-text);
  background: var(--sheet-canvas-background); border-color: var(--sheet-canvas-border); }
.sheet-fill-options:not(:hover):not([aria-expanded="true"]) :deep(svg:last-child) { display: none; }
.sheet-fill-options:hover, .sheet-fill-options[aria-expanded="true"] { width: 44px; background: var(--sheet-canvas-header-hover, var(--sheet-canvas-background)); }
.sheet-fill-options:focus-visible { outline: 2px solid var(--sheet-canvas-primary); outline-offset: 1px; }
</style>
