<script setup lang="ts">
import { computed, inject, nextTick, onMounted, onUnmounted, ref, useId, watch } from 'vue'
import { Menu, theme } from 'antdv-next'
import type { MenuItemType, MenuRef } from 'antdv-next'
import type { SheetTabActionRequest } from '../../features/sheet-workbench/use-sheet-tab-actions.ts'
import { OfficeDirectionKey } from '../../i18n/office-i18n.ts'
import '../../platform/ribbon/office-menu-popup.css'

const props = defineProps<{ request: SheetTabActionRequest; current: (request: SheetTabActionRequest) => boolean;
  items: MenuItemType[]; selectedKeys?: string[]; editorOwner?: string }>()
const emit = defineEmits<{ select: [key: string]; close: [restoreFocus: boolean] }>()
const panel = ref<HTMLElement>(), menu = ref<MenuRef | null>(null), left = ref(0), top = ref(0)
const direction = inject(OfficeDirectionKey, ref<'ltr' | 'rtl'>('ltr')), { token } = theme.useToken()
const submenuOwner = `sheet-tab-submenu-${useId().replace(/:/g, '-')}`
let alive = true, observer: ResizeObserver | undefined
const style = computed(() => ({ left: `${left.value}px`, top: `${top.value}px`, color: token.value.colorText,
  background: token.value.colorBgElevated, borderColor: token.value.colorBorderSecondary, boxShadow: token.value.boxShadowSecondary }))
function submenus(items: MenuItemType[]): MenuItemType[] {
  return items.map(item => item && 'children' in item && item.children ? { ...item,
    popupClassName: `office-command-submenu ${submenuOwner}`, children: submenus(item.children) } : item)
}
const items = computed(() => submenus(props.items))
const openKeys = ref<string[]>([])
function changeOpenKeys(keys: string[]) {
  // Switching from swatches to the taller editor repositions the popup under
  // the pointer. A hover leave must not dismiss the focused color draft.
  const active = props.request.root.ownerDocument.activeElement
  if (!keys.length && openKeys.value.includes('tab-color') && active?.closest(`.${submenuOwner} .sheet-color-custom`)) return
  openKeys.value = keys
}
function align() {
  if (!alive || !props.current(props.request)) { emit('close', false); return }
  const bounds = props.request.anchor.getBoundingClientRect(), root = props.request.root.getBoundingClientRect()
  if (bounds.right <= root.left || bounds.left >= root.right) { emit('close', false); return }
  const document = props.request.root.ownerDocument, width = document.documentElement.clientWidth, height = document.documentElement.clientHeight
  const menuBounds = panel.value?.getBoundingClientRect()
  left.value = Math.max(4, Math.min(direction.value === 'rtl' ? bounds.right - (menuBounds?.width ?? 0) : bounds.left, width - (menuBounds?.width ?? 0) - 4))
  // Fixed Univer SheetBarTabsContextMenu anchors above the tab with a 6px gap.
  top.value = Math.max(4, Math.min(bounds.top - (menuBounds?.height ?? 0) - 6, height - (menuBounds?.height ?? 0) - 4))
}
function outside(event: PointerEvent) {
  const target = event.target instanceof Element ? event.target : null
  if (!target || panel.value?.contains(target) || target.closest(`.${submenuOwner}`)) return
  emit('close', false)
}
function key(event: KeyboardEvent) {
  if (event.key !== 'Escape') return
  event.preventDefault(); event.stopPropagation(); emit('close', true)
}
function viewport(event: Event) {
  const target = event.target instanceof Element ? event.target : null
  if (target && (panel.value?.contains(target) || target.closest(`.${submenuOwner}`))) return
  align()
}
watch(() => [props.request, props.items, direction.value], () => { void nextTick(align) })
onMounted(() => {
  const document = props.request.root.ownerDocument, window = document.defaultView!
  document.addEventListener('pointerdown', outside, true); document.addEventListener('keydown', key, true)
  window.addEventListener('scroll', viewport, true); window.addEventListener('resize', viewport)
  observer = new ResizeObserver(align); if (panel.value) observer.observe(panel.value); observer.observe(props.request.anchor)
  void nextTick(() => { if (!alive || !props.current(props.request)) return; align(); menu.value?.menu?.list?.setAttribute('aria-label', '工作表上下文菜单'); menu.value?.focus({ preventScroll: true }) })
})
onUnmounted(() => {
  alive = false; observer?.disconnect()
  const document = props.request.root.ownerDocument, window = document.defaultView!
  document.removeEventListener('pointerdown', outside, true); document.removeEventListener('keydown', key, true)
  window.removeEventListener('scroll', viewport, true); window.removeEventListener('resize', viewport)
})
</script>

<template>
  <Teleport to="body"><div ref="panel" class="sheet-tab-context-menu" :dir="direction" :style="style" :data-ribbon-editor-owner="editorOwner">
    <Menu ref="menu" class="office-command-menu" mode="vertical" aria-label="工作表上下文菜单" :items="items" :selected-keys="selectedKeys" :selectable="false"
      :open-keys="openKeys" @open-change="changeOpenKeys" @click="({ key }) => current(request) && emit('select', String(key))" />
  </div></Teleport>
</template>

<style scoped>
.sheet-tab-context-menu { position: fixed; z-index: 3000; box-sizing: border-box; width: max-content; min-width: min(208px, calc(100vw - 8px)); max-width: calc(100vw - 8px); max-height: calc(100dvh - 8px); overflow: hidden; border: 1px solid; border-radius: 6px; padding: 4px 8px; }
.sheet-tab-context-menu :deep(.ant-menu) { border-inline-end: 0; }
</style>

<style>
.sheet-tab-color-picker.ant-menu-item { height: auto; min-height: 32px; padding: 8px; overflow: visible; cursor: default; line-height: normal; }
.sheet-tab-color-picker.ant-menu-item:hover { background: transparent; }
.sheet-tab-color-picker .ant-menu-title-content { display: block; }
</style>
