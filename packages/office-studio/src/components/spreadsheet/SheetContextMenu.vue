<script setup lang="ts">
import { SheetAxes } from '../../domain/sheet-axis-structure.ts'
import { computed, h, inject, nextTick, onBeforeUnmount, onMounted, ref, useId, watch, watchPostEffect } from 'vue'
import { Button, Menu, Tooltip, theme } from 'antdv-next'
import type { MenuItemType, MenuRef } from 'antdv-next'
import { ArrowDownAZ, ArrowDownToLine, ArrowDownWideNarrow, ArrowLeftToLine, ArrowRightToLine, ArrowUpAZ, ArrowUpToLine, ChartLine, ClipboardPaste, Columns3, Copy, Download, Eraser, Eye, EyeOff, Grid2X2, Group, Hash, Image, Link, LockKeyhole, Minus, PinOff, Plus, Rows3, Scissors, ShieldCheck, Snowflake, Table2, Trash2 } from 'lucide-vue-next'
import SheetAxisMenuInput from './SheetAxisMenuInput.vue'
import type { SheetContextMenuContext } from './sheet-context-menu.ts'
import type { GridHit, GridRange } from '../../rendering/spreadsheet/layout.ts'
import { createSheetContextMenuItems, translateSheetContextMenuItems } from './sheet-context-menu.ts'
import { OfficeDirectionKey, OfficeTranslatorKey } from '../../i18n/office-i18n.ts'
import { WorkbenchMenuRegistryKey, INVOKE_WORKBENCH_MENU } from '../../platform/ribbon/workbench-menu-registry'
import { createRibbonMenuModel, ribbonMenuInvocation } from '../../platform/ribbon/ribbon-command-menu'
import '../../platform/ribbon/office-menu-popup.css'
import type { SheetClipboardCapabilities } from '../../features/sheet-workbench/sheet-clipboard-capabilities.ts'

const props = defineProps<{
  axisDimension?: SheetContextMenuContext['axisDimension']
  readOnly?: boolean
  hit: GridHit | null
  sheetId: string
  x: number
  y: number
  open: boolean
  canDeleteRow: boolean
  canDeleteColumn: boolean
  frozen: boolean
  hasHiddenRows: boolean
  hasHiddenColumns: boolean
  canClearFormat?: boolean
  canFormat?: boolean
  canConvertText?: boolean
  hasHyperlink?: boolean
  hyperlink?: SheetContextMenuContext['hyperlink']
  cellNote?: SheetContextMenuContext['cellNote']
  cellThread?: SheetContextMenuContext['cellThread']
  hasCellImages?: boolean
  canSaveCellImages?: boolean
  contextImage?: { id: string; row: number; column: number }
  canShiftHorizontally?: boolean
  canShiftVertically?: boolean
  selectedRanges?: readonly GridRange[]
  rowCount?: number
  columnCount?: number
  canStructureRows?: boolean
  canStructureColumns?: boolean
  canVisibilityRows?: boolean
  canVisibilityColumns?: boolean
  clipboardCapabilities?: SheetClipboardCapabilities
  sparkline?: SheetContextMenuContext['sparkline']
  outline?: SheetContextMenuContext['outline']
  table?: SheetContextMenuContext['table']
  sort?: SheetContextMenuContext['sort']
  pivotTableInsert?: SheetContextMenuContext['pivotTableInsert']
}>()
const emit = defineEmits<{
  'update:open': [value: boolean]
  'restore-focus': []
  command: [commandId: string, params?: unknown]
}>()

const panel = ref<HTMLElement>()
const submenuOwner = `sheet-context-submenu-${useId().replace(/:/g, '-')}`
const submenuClass = `sheet-context-menu__submenu office-command-submenu ${submenuOwner}`
let panelObserver: ResizeObserver | undefined
const { token } = theme.useToken()
const translate = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const direction = inject(OfficeDirectionKey, ref<'ltr' | 'rtl'>('ltr'))
const extensions = inject(WorkbenchMenuRegistryKey, undefined)
const items = computed(() => {
  const source = props.hit ? translateSheetContextMenuItems(createSheetContextMenuItems(props.hit, props), translate) : []
  const configure = (item: (typeof source)[number]): (typeof source)[number] => {
    const config = extensions?.value?.getMenuConfig(item.id, item.commandId)
    return { ...item, ...(config ? { label: config.title ?? item.label, hidden: config.hidden ?? item.hidden,
      disabled: item.disabled || config.disabled, icon: config.icon ?? item.icon, commandId: config.commandId ?? item.commandId,
      params: config.params ?? item.params } : {}), ...(item.children ? { children: item.children.map(configure) } : {}) }
  }
  return source.map(configure).filter(item => !item.hidden)
})
const extensionGroups = computed(() => extensions?.value?.contextGroups(props.hit?.kind === SheetAxes.Row ? 'contextMenu.rowHeader'
  : props.hit?.kind === SheetAxes.Column ? 'contextMenu.colHeader' : 'contextMenu.mainArea') ?? [])
const extensionMenu = computed(() => createRibbonMenuModel(extensionGroups.value.filter(group => !group.hidden).flatMap(group => group.items)))
const itemById = computed(() => {
  const entries = new Map<string, (typeof items.value)[number]>()
  const visit = (entry: (typeof items.value)[number]) => {
    entries.set(entry.id, entry)
    entry.children?.forEach(visit)
  }
  items.value.forEach(visit)
  return entries
})
const quickItems = computed(() => items.value.filter(item => item.quick))
const regularItems = computed(() => items.value.filter(item => !item.quick))
const selectedKeys = computed(() => regularItems.value.filter(item => item.active).map(item => item.id))
function contextSubmenus(entries: MenuItemType[]): MenuItemType[] {
  return entries.map(item => item && 'children' in item && item.children
    ? { ...item, popupClassName: submenuClass, children: contextSubmenus(item.children) }
    : item)
}
const menuItems = computed<MenuItemType[]>(() => [...toMenuItems(regularItems.value),
  ...(extensionMenu.value.items.length ? [{ type: 'divider' as const }, ...contextSubmenus(extensionMenu.value.items)] : [])])
const position = computed(() => ({
  left: `${Math.max(4, props.x)}px`, top: `${Math.max(4, props.y)}px`,
  '--context-border': token.value.colorBorderSecondary, '--context-background': token.value.colorBgElevated,
  '--context-text': token.value.colorText, '--context-disabled': token.value.colorTextDisabled,
  '--context-hover': token.value.colorBgTextHover, '--context-focus': token.value.colorPrimary,
  '--context-shadow': token.value.boxShadowSecondary,
}))
const menuRef = ref<MenuRef | null>(null)

const menuIcons = {
  CopyDoubleIcon: Copy,
  CutIcon: Scissors,
  PasteSpecialDoubleIcon: ClipboardPaste,
  ClearFormatDoubleIcon: Eraser,
  AllBorderIcon: Grid2X2,
  FreezeToSelectedIcon: Snowflake,
  FreezeRowIcon: Rows3,
  FreezeColumnIcon: Columns3,
  CancelFreezeIcon: PinOff,
  ProtectIcon: ShieldCheck,
  LockIcon: LockKeyhole,
  EyeIcon: Eye,
  AddNoteIcon: Plus,
  DeleteNoteIcon: Trash2,
  HideNoteIcon: EyeOff,
  HideDoubleIcon: EyeOff,
  InsertDoubleIcon: Plus,
  ReduceDoubleIcon: Minus,
  InsertRowAboveDoubleIcon: ArrowUpToLine,
  InsertRowBelowDoubleIcon: ArrowDownToLine,
  LeftInsertColumnDoubleIcon: ArrowLeftToLine,
  RightInsertColumnDoubleIcon: ArrowRightToLine,
  InsertCellShiftRightDoubleIcon: ArrowRightToLine,
  InsertCellDownDoubleIcon: ArrowDownToLine,
  DeleteCellShiftLeftDoubleIcon: ArrowLeftToLine,
  DeleteCellShiftUpDoubleIcon: ArrowUpToLine,
  DeleteRowDoubleIcon: Trash2,
  DeleteColumnDoubleIcon: Trash2,
  AdjustHeightDoubleIcon: Rows3,
  AdjustWidthDoubleIcon: Columns3,
  AutoHeightDoubleIcon: Rows3,
  AutoWidthDoubleIcon: Columns3,
  ConvertToNumberIcon: Hash,
  LinkIcon: Link,
  ImageIcon: Image,
  SaveImagesIcon: Download,
  SparklineIcon: ChartLine,
  PivotTableIcon: Table2,
  OutlineIcon: Group,
  AscendingIcon: ArrowUpAZ,
  ExpandAscendingIcon: ArrowUpAZ,
  DescendingIcon: ArrowDownAZ,
  ExpandDescendingIcon: ArrowDownAZ,
  CustomSortIcon: ArrowDownWideNarrow,
} as const

function axisMenuLabel(item: (typeof items.value)[number]) {
  const axis = props.axisDimension
  const standard = item.id === 'row-height' && item.commandId === 'sheet.command.set-row-height'
    || item.id === 'column-width' && item.commandId === 'sheet.command.set-worksheet-col-width'
  if (!axis || !standard || extensions?.value?.getMenuConfig(item.id, item.commandId)?.params !== undefined) return item.label
  return h('div', { class: 'sheet-axis-menu-label' }, [h('span', item.label),
    h(SheetAxisMenuInput, { label: item.label, size: axis.size, disabled: item.disabled,
      onCancel: () => close(true), onSubmit: (value: number) => {
        const current = itemById.value.get(item.id)
        if (!current || current.commandId !== item.commandId || current.params !== item.params || current.disabled) return
        execute({ ...current, params: { ...(item.params as object), value } })
      } }), h('span', { 'aria-hidden': 'true' }, 'px')])
}
function toMenuItem(item: (typeof items.value)[number]): MenuItemType {
  const Icon = iconComponent(item)
  return {
    key: item.id,
    ...(props.axisDimension && ['row-height', 'column-width'].includes(item.id) ? { 'aria-label': item.label } : {}),
    label: item.disabled && item.disabledReason
      ? h(Tooltip, { title: `${item.label}：${item.disabledReason}`, zIndex: 3002 }, {
        default: () => h('span', { 'aria-description': item.disabledReason }, item.label),
      }) : axisMenuLabel(item),
    disabled: item.disabled,
    icon: Icon ? h(Icon, { size: 16 }) : undefined,
    children: item.children ? toMenuItems(item.children) : undefined,
    ...(item.children ? { popupClassName: submenuClass } : {}),
  }
}
function iconComponent(item: (typeof items.value)[number]) {
  return item.icon ? extensions?.value?.getComponent(item.icon) ?? menuIcons[item.icon as keyof typeof menuIcons] : undefined
}
function toMenuItems(source: typeof items.value): MenuItemType[] {
  return source.filter(item => !item.hidden).map(item => item.type === 'divider'
    ? { type: 'divider' as const, key: item.id }
    : toMenuItem(item))
}

function close(restoreFocus = false) {
  emit('update:open', false)
  if (restoreFocus) emit('restore-focus')
}
function execute(item: (typeof items.value)[number] | undefined) {
  if (!props.open || !item || item.children?.length) return
  if (item.hidden || item.disabled) return
  close(true)
  emit('command', item.commandId, typeof item.params === 'function' ? item.params() : item.params)
}
function selectMenu(key: string): void {
  const registry = extensions?.value, invocation = ribbonMenuInvocation(extensionMenu.value, key)
  if (registry && invocation?.commandId === INVOKE_WORKBENCH_MENU) {
    close(); void registry.execute(invocation.params).catch(error => registry.reportError(error)); return
  }
  execute(itemById.value.get(key))
}
function onKeydown(event: KeyboardEvent) {
  if (props.open && event.key === 'Escape' && !event.isComposing && event.keyCode !== 229) {
    const target = event.target instanceof Element ? event.target : null
    if (target && !panel.value?.contains(target) && !target.closest(`.${submenuOwner}`)) return
    event.preventDefault(); close(true)
  }
}
function onOutsidePointer(event: PointerEvent) {
  const target = event.target instanceof Element ? event.target : null
  if (props.open && !panel.value?.contains(event.target as Node) && !target?.closest(`.${submenuOwner}`)) close()
}
function onViewportChange(event: Event) {
  const target = event.target
  if (target instanceof Element && (panel.value?.contains(target) || target.closest(`.${submenuOwner}`))) return
  if (props.open) close()
}

function alignPanel(): void {
  const element = panel.value
  if (!props.open || !element) return
  const bounds = element.getBoundingClientRect()
  element.style.left = `${Math.max(4, Math.min(props.x, window.innerWidth - bounds.width - 4))}px`
  element.style.top = `${Math.max(4, Math.min(props.y, window.innerHeight - bounds.height - 4))}px`
}
// Ant Menu forwards class and style only. Label the same list that owns keyboard focus.
watchPostEffect(() => {
  menuRef.value?.menu?.list?.setAttribute('aria-label', translate('sheet.context-menu.aria-label', '单元格上下文菜单'))
})
watch(panel, element => {
  panelObserver?.disconnect()
  if (element) { panelObserver ??= new ResizeObserver(alignPanel); panelObserver.observe(element) }
})
watch(() => [props.open, props.x, props.y] as const, async ([open]) => {
  if (!open) return
  await nextTick()
  if (!props.open) return
  alignPanel()
  menuRef.value?.focus({ preventScroll: true })
}, { immediate: true })
onMounted(() => {
  document.addEventListener('pointerdown', onOutsidePointer)
  document.addEventListener('keydown', onKeydown)
  window.addEventListener('resize', onViewportChange)
  window.addEventListener('scroll', onViewportChange, true)
})
onBeforeUnmount(() => {
  panelObserver?.disconnect()
  document.removeEventListener('pointerdown', onOutsidePointer)
  document.removeEventListener('keydown', onKeydown)
  window.removeEventListener('resize', onViewportChange)
  window.removeEventListener('scroll', onViewportChange, true)
})
</script>

<template>
  <Teleport to="body">
    <div v-if="open && items.length" ref="panel" class="sheet-context-menu" :dir="direction" :style="position">
      <div v-if="quickItems.length" class="sheet-context-menu__quick" role="group" aria-label="快捷操作">
        <Tooltip
          v-for="item in quickItems"
          :key="item.id"
          :title="item.disabled && item.disabledReason ? `${item.label}：${item.disabledReason}` : item.label"
          :z-index="3002"
        >
          <span class="sheet-context-menu__quick-trigger">
            <Button
              type="text"
              size="small"
              class="sheet-context-menu__quick-item"
              :aria-label="item.label"
              :aria-description="item.disabledReason"
              :disabled="item.disabled"
              @click="execute(item)"
            >
              <component :is="iconComponent(item)" v-if="iconComponent(item)" :size="16" />
              <span>{{ item.label }}</span>
            </Button>
          </span>
        </Tooltip>
      </div>
      <Menu v-if="menuItems.length" ref="menuRef" class="office-command-menu" mode="vertical"
        :items="menuItems" :selected-keys="selectedKeys" :selectable="false" @click="({ key }) => selectMenu(String(key))" />
    </div>
  </Teleport>
</template>

<style scoped>
.sheet-context-menu :deep(.sheet-axis-menu-label) { display: inline-flex; gap: 4px; align-items: center; }
.sheet-context-menu { position: fixed; z-index: 3000; box-sizing: border-box; display: flex; flex-direction: column; width: max-content; min-width: min(208px, calc(100vw - 8px)); max-width: calc(100vw - 8px); max-height: calc(100vh - 8px); max-height: calc(100dvh - 8px); overflow: hidden; border: 1px solid var(--context-border); border-radius: 6px; background: var(--context-background); box-shadow: var(--context-shadow); color: var(--context-text); padding: 4px 8px; }
.sheet-context-menu__quick { display: grid; flex: 0 0 auto; grid-template-columns: repeat(3, minmax(0, 1fr)); align-items: center; gap: 6px; padding: 4px 0; }
.sheet-context-menu__quick-trigger { display: block; min-width: 0; }
.sheet-context-menu :deep(.sheet-context-menu__quick-item) { display: flex; min-width: 0; width: 100%; height: 48px; flex-direction: column; align-items: center; justify-content: center; gap: 2px; border: 0; border-radius: 6px; padding: 4px; color: inherit; line-height: normal; }
.sheet-context-menu :deep(.sheet-context-menu__quick-item:not(:disabled):hover) { background: var(--context-hover); }
.sheet-context-menu :deep(.sheet-context-menu__quick-item:focus-visible) { outline: 2px solid var(--context-focus); outline-offset: -2px; }
.sheet-context-menu :deep(.sheet-context-menu__quick-item:disabled) { color: var(--context-disabled); cursor: default; }
.sheet-context-menu :deep(.sheet-context-menu__quick-item span) { max-width: 100%; overflow: hidden; font-size: 12px; line-height: 16px; text-overflow: ellipsis; white-space: nowrap; }
.sheet-context-menu :deep(.office-command-menu) { min-height: 0; max-height: none; flex: 1 1 auto; padding: 4px 0; font-size: 14px; }
.sheet-context-menu :deep(.ant-menu-item .ant-menu-title-content), .sheet-context-menu :deep(.ant-menu-submenu-title .ant-menu-title-content) { white-space: normal; }
.sheet-context-menu :deep(.ant-menu-item-divider) { margin: 4px 3px; }
:global(.sheet-context-menu__submenu.ant-menu-submenu-popup) { z-index: 3001; }
</style>
