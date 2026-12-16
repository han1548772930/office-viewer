<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, shallowRef, watch } from 'vue'
import { Button, Dropdown, Tooltip, theme } from 'antdv-next'
import { Ellipsis, Plus, X } from 'lucide-vue-next'
import { ribbonInvocation, visibleRibbonItems, type RibbonGroup, type RibbonItem } from '../../platform/ribbon/ribbon-schema.ts'
import { PDF_MENU_KEYS } from '../../features/pdf/pdf-menu-keys.ts'
import './pdf-context-menu.css'
import { pdfContextInvocation, pdfContextGroups, pdfQuickTiles } from './pdf-context-menu.ts'
import type { FPdf } from '../../api/pdf-facade.ts'
import { PDF_THUMBNAIL_ROW_HEIGHT as ROW_HEIGHT, pdfThumbnailReveal, pdfThumbnailWindow, pdfThumbnailSelection, reconcilePdfThumbnailSelection } from '../../features/pdf/pdf-page-selection.ts'
import { pdfPageCaption } from '../../features/pdf/pdf-page-labels.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { validPdfVisiblePageRegion, type PdfVisiblePageRegion } from '../../features/pdf/pdf-page-viewport.ts'
import PdfPageCanvas from './PdfPageCanvas.vue'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'
import { PDF_WORKBENCH_ACTIONS as actions } from '../../features/pdf/pdf-workbench-actions.ts'
import { usePdfThumbnailResize, type PdfThumbnailZoomSession } from './use-pdf-thumbnail-resize.ts'
import { usePdfThumbnailDrag } from './use-pdf-thumbnail-drag.ts'
import { usePdfThumbnailPan } from './use-pdf-thumbnail-pan.ts'
import { usePdfThumbnailNavigation } from './use-pdf-thumbnail-navigation.ts'

const props = defineProps<{
  pdf: FPdf
  mobile?: boolean
  pageLabels?: readonly string[]
  pages: readonly PdfPage[]
  userId: string
  currentId: string
  revision: number
  queue: PdfRasterQueue
  editable: boolean
  copyable?: boolean
  exportable: boolean
  printable?: boolean
  downloadable?: boolean
  frameEditable?: boolean
  includeAnnotations?: boolean
  viewportRegions?: ReadonlyMap<string, PdfVisiblePageRegion>
  contextItems?: readonly RibbonGroup[]
  decorateItems?: (items: RibbonItem[]) => RibbonItem[]
  isActionDisabled?: (action: string, pageId: string) => boolean
  beginZoom?: (pageId: string) => PdfThumbnailZoomSession | undefined
  navigateRegion?: (pageId: string, x: number, y: number) => boolean
  navigatePage?: (pageId: string, fit?: boolean) => boolean
}>()
const emit = defineEmits<{
  close: []
  insert: []
  contextCommand: [command: string, params: unknown]
  select: [pageId: string]
  execute: [action: string, pageId: string, pageIds?: readonly string[]]
  move: [pageId: string, finalIndex: number]
}>()

const { start: resizeRegion, preview: resizePreview, cancel: cancelResize } = usePdfThumbnailResize(id => {
  cancelPan()
  return props.beginZoom?.(id)
})
function activeRegion(id: string) {
  if (props.mobile || id !== props.currentId) return
  const region = resizePreview.value?.id === id ? resizePreview.value.region : props.viewportRegions?.get(id)
  return region && validPdfVisiblePageRegion(region) ? region : undefined
}
function panPosition(region: PdfVisiblePageRegion) {
  return { left: region.x * 100 + '%', top: region.y * 100 + '%', width: region.width * 100 + '%', height: region.height * 100 + '%' }
}
function gripPosition(region: PdfVisiblePageRegion) {
  return { left: (region.x + region.width) * 100 + '%', top: (region.y + region.height) * 100 + '%' }
}
watch([() => props.pdf, () => props.currentId, () => props.revision, () => props.userId], cancelResize, { flush: 'sync' })
// The active marker uses the same cancellable page command as other navigation.
const { start: panRegion, cancel: cancelPan } = usePdfThumbnailPan(id => {
  const owner = props.pdf, revision = props.revision, user = props.userId, navigate = props.navigateRegion
  if (!navigate) return
  const current = () => {
    try { return props.pdf === owner && props.revision === revision && owner.getRevision() === revision && props.userId === user
      && props.currentId === id && props.navigateRegion === navigate && !props.isActionDisabled?.(actions.goToPage, id) } catch { return false }
  }
  if (!current()) return
  cancelResize()
  return { current, apply: (x, y) => current() && navigate(id, x, y) && current() }
})
watch([() => props.pdf, () => props.userId, () => props.revision, () => props.currentId], cancelPan, { flush: 'sync' })

// pdfs-ui 1.6.3 tf uses 210px rows and an independent scroll area.
const PREVIEW_WIDTH = 148
const PREVIEW_HEIGHT = 156
const { token } = theme.useToken()
const scroller = ref<HTMLElement>()
const scrollTop = ref(0)
const visibleHeight = ref(0)
const previewWidth = ref(PREVIEW_WIDTH)
const activeIndex = computed(() => props.pages.findIndex(page => page.id === props.currentId))
const rasterOwner = computed(() => ({ pdf: props.pdf, userId: props.userId }))
const selection = shallowRef<ReadonlySet<string>>(new Set())
const selecting = ref(false)
const firstSelected = computed(() => props.pages.find(page => selection.value.has(page.id))?.id)
let anchor = ''
function selectIds(id: string, toggle = false, range = false) {
  const next = pdfThumbnailSelection(props.pages, selection.value, anchor, id, toggle, range)
  selection.value = next.ids; anchor = next.anchor
}
watch([rasterOwner, () => props.mobile, () => props.editable], () => { selecting.value = false }, { flush: 'sync' })
watch(rasterOwner, () => { selection.value = new Set(); anchor = '' }, { flush: 'sync' })
watch([rasterOwner, () => props.currentId, () => props.pages, selecting], () => {
  const next = reconcilePdfThumbnailSelection(props.pages, selection.value, anchor, props.currentId, selecting.value)
  const previous = [...selection.value]
  if (next.ids.size !== previous.length || [...next.ids].some((id, i) => previous[i] !== id)) selection.value = next.ids
  anchor = next.anchor
}, { flush: 'sync', immediate: true })
const { dragId, drop, start: startDrag, over: dragOver, finish: dropPage, leave: leaveDrag, cancel: finishDrag } = usePdfThumbnailDrag({
  context: () => ({ owner: rasterOwner.value, revision: props.revision, pages: props.pages, enabled: props.editable && !props.mobile, selection: selection.value }),
  valid: context => {
    try { return context.owner === rasterOwner.value && context.revision === props.pdf.getRevision() } catch { return false }
  },
  element: () => scroller.value, rowHeight: ROW_HEIGHT, canMove, scrolled: updateScroll,
  move: (id, finalIndex) => emit('move', id, finalIndex),
  moveGroup: order => emit('execute', actions.reorderPages, props.currentId, order),
})
let observer: ResizeObserver | undefined
const { key: pageKey } = usePdfThumbnailNavigation({
  context: () => ({ owner: rasterOwner.value, revision: props.revision, pages: props.pages, currentId: props.currentId }),
  element: () => scroller.value, revision: () => props.pdf.getRevision(),
  disabled: id => props.isActionDisabled?.(actions.goToPage, id) === true,
  revealActive,
  navigate: id => selectThumbnail(id),
})

const rows = computed(() => pdfThumbnailWindow(props.pages.length, scrollTop.value, visibleHeight.value))
const visible = computed(() => {
  const { start, end } = rows.value
  const entries = props.pages.slice(start, end).map((page, offset) => ({ page, index: start + offset }))
  // Retain the native drag source element while rows scroll out of the virtual
  // window. Removing it can end the browser's drag before the distant drop.
  const source = dragId.value ? props.pages.findIndex(page => page.id === dragId.value) : -1
  if (source >= 0 && !entries.some(item => item.index === source)) entries.push({ page: props.pages[source]!, index: source })
  return entries.map(({ page, index }) => {
    const sideways = page.rotation % 180 !== 0
    const width = sideways ? page.height : page.width
    const height = sideways ? page.width : page.height
    const scale = Math.min(previewWidth.value / width, PREVIEW_HEIGHT / height)
    return { page, index, caption: pdfPageCaption(page, index, props.pageLabels), width: Math.max(1, width * scale), height: Math.max(1, height * scale) }
  })
})

function selectThumbnail(id: string, event?: MouseEvent) {
  if (selecting.value) {
    selectIds(id, true, event?.shiftKey)
    return true
  }
  const owner = rasterOwner.value
  if (props.navigatePage) { if (!props.navigatePage(id, !props.mobile) || owner !== rasterOwner.value) return false }
  else emit('select', id)
  selectIds(id, event?.ctrlKey || event?.metaKey, event?.shiftKey)
  if (props.mobile) emit('close')
  return true
}
function beginDrag(event: DragEvent, id: string) {
  if (!canMove(id)) { event.preventDefault(); return }
  if (!selection.value.has(id)) selectIds(id)
  startDrag(event, id)
}
function onPageKey(event: KeyboardEvent, index: number) {
  if (event.key !== 'Delete') return pageKey(event, index)
  if (event.defaultPrevented || event.isComposing || event.repeat || !props.editable || !selection.value.size ||
      selection.value.size === props.pages.length || props.isActionDisabled?.(actions.remove, props.currentId)) return
  event.preventDefault(); event.stopPropagation()
  emit('execute', actions.remove, props.currentId, Array.from(selection.value))
}
function revealActive(): void {
  const element = scroller.value
  const index = activeIndex.value
  if (!element || index < 0) return
  const next = pdfThumbnailReveal(props.pages.length, index, element.scrollTop, element.clientHeight)
  if (next !== element.scrollTop) element.scrollTop = next
  scrollTop.value = element.scrollTop
}

function updateScroll(): void {
  const element = scroller.value
  if (!element) return
  scrollTop.value = element.scrollTop
  visibleHeight.value = element.clientHeight
}

// Use the actual Ant button content box (including theme padding and scrollbar
// gutter), not a CSS max-width applied to just one axis of the rendered canvas.
function measureViewport(): void {
  updateScroll()
  const paper = scroller.value?.querySelector<HTMLElement>('.pdf-thumbnail-paper')
  if (paper && paper.clientWidth > 0) previewWidth.value = Math.min(PREVIEW_WIDTH, paper.clientWidth)
}

type ThumbnailMenuItem = {
  invocation?: ReturnType<typeof ribbonInvocation>
  key: string
  label: string
  disabled?: boolean
  danger?: boolean
}

function menuItems(index: number, pageId: string, group: ReadonlySet<string>): ThumbnailMenuItem[] {
  const atFirst = !!group?.has(props.pages[0]?.id ?? ''), atLast = !!group?.has(props.pages.at(-1)?.id ?? '')
  const single = group.size === 1
  const pageActions: ThumbnailMenuItem[] = []
  if (props.editable) pageActions.push(
    { key: actions.copyPage, label: '复制页面', disabled: !props.copyable || !single || props.pages.length >= 4000 },
    { key: actions.rotateLeft, label: '向左旋转' },
    { key: actions.rotateRight, label: '向右旋转' },
  )
  if (props.frameEditable) pageActions.push(
    { key: actions.cropPage, label: '裁剪页面' },
    { key: actions.pageSize, label: '页面尺寸' },
  )
  if (props.editable) pageActions.push(
    { key: actions.moveEarlier, label: '向前移动', disabled: !single || index === 0 || atFirst },
    { key: actions.moveLater, label: '向后移动', disabled: !single || index === props.pages.length - 1 || atLast },
    { key: actions.remove, label: '删除页面', danger: true, disabled: props.pages.length <= 1 || group?.size === props.pages.length },
    { key: actions.insertBefore, label: '在前面插入空白页', disabled: props.pages.length >= 4000 },
    { key: actions.insertAfter, label: '在后面插入空白页', disabled: props.pages.length >= 4000 },
    { key: actions.appendBefore, label: '从 PDF 插入到前面', disabled: props.pages.length >= 4000 },
    { key: actions.appendAfter, label: '从 PDF 插入到后面', disabled: props.pages.length >= 4000 },
  )
  if (props.exportable) pageActions.push({ key: actions.extractPages, label: '提取页面' }, { key: actions.splitPdf, label: '拆分页面' })
  if (props.downloadable) pageActions.push({ key: actions.downloadFormats, label: '下载所选页' })
  if (props.printable) pageActions.push({ key: actions.print, label: '打印所选页' })
  const controls: RibbonItem[] = pageActions.map(item => ({ id: item.key, title: item.label, type: 'button',
    commandId: item.key, menuId: PDF_MENU_KEYS.thumbnails[item.key], disabled: item.disabled || props.isActionDisabled?.(item.key, pageId) }))
  return visibleRibbonItems(props.decorateItems?.(controls) ?? controls).map(item => ({ key: item.id, label: item.title,
    disabled: item.disabled, danger: item.id === actions.remove, invocation: ribbonInvocation(item) }))
}

type MenuSource = 'context' | 'single' | 'group'
interface ThumbnailMenuContext {
  owner: typeof rasterOwner.value
  pageId: string
  revision: number
  source: MenuSource
  ids: ReadonlySet<string>
}
const menuContext = shallowRef<ThumbnailMenuContext>()
const menuOpen = ref<string>()
function closeMenu(): void { menuOpen.value = undefined; menuContext.value = undefined }
function currentMenu(context: ThumbnailMenuContext): boolean {
  try {
    return context === menuContext.value && context.owner === rasterOwner.value && context.revision === props.pdf.getRevision()
      && props.pages.some(page => page.id === context.pageId)
      && (context.source === 'single' || context.ids === selection.value)
  } catch { return false }
}
function prepareMenu(event: MouseEvent, pageId: string): void {
  closeMenu()
  const owner = rasterOwner.value
  if (props.isActionDisabled?.(actions.goToPage, pageId) || props.navigatePage?.(pageId, false) === false || rasterOwner.value !== owner) {
    event.preventDefault(); event.stopImmediatePropagation(); return
  }
  if (!props.navigatePage) emit('select', pageId)
  if (!selection.value.has(pageId)) selectIds(pageId)
  menuContext.value = { owner, pageId, revision: props.pdf.getRevision(), source: 'context', ids: selection.value }
}
function changeMenu(open: boolean, pageId: string, source: MenuSource = 'context'): void {
  if (!open) {
    if (menuContext.value?.pageId === pageId && menuContext.value.source === source) closeMenu()
    return
  }
  if (source !== 'context') {
    if (!props.mobile || !props.editable || (source === 'group' && (!selecting.value || firstSelected.value !== pageId))) return
    menuContext.value = { owner: rasterOwner.value, pageId, revision: props.revision, source,
      ids: source === 'single' ? new Set([pageId]) : selection.value }
  }
  const context = menuContext.value
  if (context?.pageId === pageId && context.source === source && currentMenu(context)) menuOpen.value = pageId
}
const contextExtensions = computed(() => pdfContextGroups(props.contextItems ?? []))
watch(contextExtensions, closeMenu, { flush: 'sync' })
function menuProps(pageId: string, source: MenuSource = 'context') {
  const context = menuContext.value
  const group = source === 'single' || !selection.value.has(pageId) ? new Set([pageId]) : selection.value
  const index = props.pages.findIndex(page => page.id === pageId)
  const builtins = menuItems(index, pageId, group).map(({ key, label, danger, disabled }) => ({ key, label, danger, disabled }))
  const slots = contextExtensions.value
  const quick = ({ key }: ThumbnailMenuItem) => key === actions.copyPage || key === actions.rotateLeft || key === actions.rotateRight
  const layout = ({ key }: ThumbnailMenuItem) => key === actions.moveEarlier || key === actions.moveLater || key === actions.pageSize || key === actions.cropPage
  const items = source === 'context' ? [
    ...pdfQuickTiles([...builtins.filter(quick), ...slots.quick]), ...slots.format, ...builtins.filter(layout), ...slots.layout,
    ...builtins.filter(item => !quick(item) && !layout(item)), ...slots.others,
  ] : builtins
  return { items, onClick: ({ key }: { key: string | number }) => {
    if (context?.source === source && context.pageId === pageId) executeAction(String(key), context)
  } }
}
watch([rasterOwner, () => props.revision, () => props.currentId, selection, selecting, () => props.editable], () => {
  const context = menuContext.value
  if (context && (!currentMenu(context) || (context.source === 'context' ? props.currentId !== context.pageId : !props.editable))) closeMenu()
}, { flush: 'sync' })
watch(selecting, closeMenu, { flush: 'sync' })
onBeforeUnmount(closeMenu)

function executeAction(action: string, context: ThumbnailMenuContext): void {
  const { pageId, ids, source } = context
  if (!currentMenu(context) || (context.source === 'context' && props.currentId !== pageId)) return
  const index = props.pages.findIndex(page => page.id === pageId)
  if (index < 0) return
  const extension = source === 'context' && contextExtensions.value.actions.get(action)
  if (extension) {
    const invocation = pdfContextInvocation(extension)
    closeMenu()
    if (invocation) emit('contextCommand', invocation.commandId, invocation.params)
    return
  }
  const item = menuItems(index, pageId, ids).find(item => item.key === action)
  if (!item?.invocation || item.disabled || !currentMenu(context)) return
  if (item.invocation.commandId !== action || item.invocation.params !== undefined) {
    closeMenu()
    emit('contextCommand', item.invocation.commandId, item.invocation.params ?? { pageId, pageIds: Array.from(ids) })
    return
  }
  const batch = action === actions.rotateLeft || action === actions.rotateRight || action === actions.remove
    || action === actions.moveEarlier || action === actions.moveLater
  closeMenu()
  const output = action === actions.extractPages || action === actions.downloadFormats || action === actions.splitPdf || action === actions.print
  emit('execute', action, pageId, output || batch && ids.size > 1 ? Array.from(ids) : undefined)
}

function canMove(pageId: string): boolean {
  return !props.mobile && props.editable && props.pages.length > 1 && props.pages.some(page => page.id === pageId)
    && !props.isActionDisabled?.(selection.value.has(pageId) && selection.value.size > 1 ? actions.reorderPages : actions.movePage, pageId)
}

watch([() => props.currentId, activeIndex, () => props.pages.length, visibleHeight], revealActive, { flush: 'post' })
onMounted(() => {
  measureViewport()
  revealActive()
  if (scroller.value && typeof ResizeObserver !== 'undefined') {
    observer = new ResizeObserver(measureViewport)
    observer.observe(scroller.value)
  }
})
onBeforeUnmount(() => observer?.disconnect())
</script>

<template>
  <aside class="pdf-thumbnails" data-pdf-page-thumbnail-bar="true" :class="{ 'pdf-thumbnails-mobile': mobile }" aria-label="页面缩略图">
    <header class="pdf-thumbnails-header">
      <Button type="primary" :size="mobile ? 'large' : 'small'" aria-label="新建页面" :disabled="!editable || pages.length >= 4000 || isActionDisabled?.(actions.insertAfter, currentId)"
        class="pdf-thumbnail-add" @click="emit('insert')"><template #icon><Plus :size="14" /></template>新建</Button>
      <Tooltip v-if="!mobile" title="关闭缩略图">
        <Button size="small" type="text" aria-label="关闭缩略图" :disabled="isActionDisabled?.(actions.thumbnails, currentId)" @click="emit('close')"><template #icon><X :size="15" /></template></Button>
      </Tooltip>
    </header>
    <div v-if="mobile && editable" class="pdf-thumbnail-mobile-actions">
      <Button :aria-label="selecting ? '完成' : '选择页面'" :aria-pressed="selecting" @click="selecting = !selecting">{{ selecting ? '完成' : '选择页面' }}</Button>
      <Dropdown v-if="selecting" :trigger="['click']" :disabled="!firstSelected" :open="!!firstSelected && menuOpen === firstSelected && menuContext?.source === 'group'"
        :menu="menuProps(firstSelected ?? '', 'group')" @open-change="open => changeMenu(open, firstSelected ?? '', 'group')">
        <Button :disabled="!firstSelected">更多({{ selection.size }})</Button>
      </Dropdown>
    </div>
    <div ref="scroller" class="pdf-thumbnails-scroll" @scroll.passive="updateScroll"
      @dragover="dragOver" @dragleave="leaveDrag" @drop="dropPage">
      <ol class="pdf-thumbnail-list" :data-pdf-thumbnail-virtual-start="rows.start" :data-pdf-thumbnail-virtual-end="rows.end" :style="{ height: `${pages.length * ROW_HEIGHT}px` }">
        <li v-for="item in visible" :key="item.page.id" class="pdf-thumbnail-item" :style="{ top: `${item.index * ROW_HEIGHT}px`, height: `${ROW_HEIGHT}px` }"
          :class="{ 'pdf-drop-before': drop?.index === item.index && !drop.after, 'pdf-drop-after': drop?.index === item.index && drop.after }"
          :aria-posinset="item.index + 1" :aria-setsize="pages.length" :draggable="canMove(item.page.id)" @dragstart="beginDrag($event, item.page.id)"
          @dragend="finishDrag">
          <Dropdown v-if="mobile && editable" :trigger="['click']" :open="menuOpen === item.page.id && menuContext?.source === 'single'"
            :menu="menuProps(item.page.id, 'single')" @open-change="open => changeMenu(open, item.page.id, 'single')">
            <Button class="pdf-thumbnail-more" :aria-label="`${item.caption.title}，更多`"><template #icon><Ellipsis :size="16" /></template></Button>
          </Dropdown>
          <Dropdown auto-focus destroy-on-hidden :trigger="['contextmenu']" :disabled="!editable && !frameEditable && !exportable && !downloadable && !printable && !contextExtensions.available"
            :open="menuOpen === item.page.id && menuContext?.source === 'context'" @open-change="open => changeMenu(open, item.page.id)" :menu="menuProps(item.page.id)">
            <Button type="text" class="pdf-thumbnail" :class="{ 'pdf-thumbnail-current': item.page.id === currentId }"
               :data-pdf-page-thumbnail-active="item.page.id === currentId" :data-pdf-page-thumbnail-selected="selection.has(item.page.id)"
              :disabled="!selecting && isActionDisabled?.(actions.goToPage, item.page.id)"
              @keydown="onPageKey($event, item.index)" :aria-pressed="selection.has(item.page.id)"
              @contextmenu.capture="prepareMenu($event, item.page.id)"
              :aria-label="item.caption.title" :title="item.caption.title" :aria-current="item.page.id === currentId ? 'page' : undefined" @click="selectThumbnail(item.page.id, $event)">
              <span class="pdf-thumbnail-paper" aria-hidden="true">
                <span class="pdf-region-control" :data-pdf-thumbnail-page-id="item.page.id" :style="{ width: item.width + 'px', height: item.height + 'px' }">
                <PdfPageCanvas :pdf="pdf" :page="item.page" :revision="revision" :width="item.width" :height="item.height" :queue="queue"
                  :interaction-owner="rasterOwner" :include-annotations="includeAnnotations" :viewport-region="activeRegion(item.page.id)" :preload="item.index < rows.visibleStart || item.index >= rows.visibleEnd" thumbnail />
                <span v-if="navigateRegion && activeRegion(item.page.id)" class="pdf-region-pan" data-pdf-thumbnail-viewport-selection="true"
                  :style="panPosition(activeRegion(item.page.id)!)" @pointerdown="panRegion($event, item.page.id, activeRegion(item.page.id))"
                  @click.stop.prevent @dragstart.stop.prevent />
                <span v-if="beginZoom && activeRegion(item.page.id) && !isActionDisabled?.(actions.setZoom, item.page.id)"
                  class="pdf-region-resize" data-pdf-thumbnail-viewport-resize-handle="true" :style="gripPosition(activeRegion(item.page.id)!)"
                  @pointerdown.stop="resizeRegion($event, item.page.id, activeRegion(item.page.id))" @click.stop.prevent @dragstart.stop.prevent />
                </span>
              </span>
              <span class="pdf-thumbnail-number">{{ item.caption.text }}</span>
            </Button>
          </Dropdown>
        </li>
      </ol>
    </div>
  </aside>
</template>

<style scoped>
.pdf-thumbnails { box-sizing: border-box; flex: 1 1 auto; width: 100%; min-width: 0; padding: 10px; display: flex; flex-direction: column; min-height: 0; border-inline-end: 1px solid v-bind('token.colorBorderSecondary'); background: v-bind('token.colorBgContainer'); }
.pdf-thumbnails-header { flex: none; display: flex; align-items: center; justify-content: space-between; gap: 6px; margin-bottom: 12px; }
.pdf-thumbnail-add { flex: 1; }
.pdf-thumbnails-scroll { flex: 1 1 auto; min-height: 0; overflow: auto; scrollbar-gutter: stable; overscroll-behavior: contain; overflow-anchor: none; }
.pdf-thumbnail-list { position: relative; margin: 0; padding: 0; list-style: none; }
.pdf-thumbnail-item { position: absolute; inset-inline: 4px; display: grid; grid-template-columns: minmax(0, 1fr); place-items: center; }
.pdf-drop-before::before, .pdf-drop-after::after { content: ''; position: absolute; z-index: 1; inset-inline: 4px; height: 2px; background: v-bind('token.colorPrimary'); pointer-events: none; }
.pdf-drop-before::before { inset-block-start: 0; }
.pdf-drop-after::after { inset-block-end: 0; }
.pdf-thumbnail { min-width: 0; width: 100%; height: 202px; padding: 4px; display: flex; flex-direction: column; align-items: center; justify-content: space-between; }
.pdf-thumbnail[aria-pressed="true"] { background: v-bind('token.colorPrimaryBg'); color: v-bind('token.colorPrimaryText'); }
.pdf-region-pan { position: absolute; cursor: move; touch-action: none; }
.pdf-region-resize { position: absolute; z-index: 1; width: 14px; height: 14px; border-radius: 50%; transform: translate(-50%, -50%); background: v-bind('token.colorPrimary'); touch-action: none; cursor: nwse-resize; }
.pdf-region-control { position: relative; display: block; cursor: pointer; }
.pdf-thumbnail-paper { width: 100%; height: 166px; display: grid; place-items: center; min-width: 0; }
.pdf-thumbnail-paper :deep(.pdf-page-canvas) { max-width: 100%; box-shadow: v-bind('token.boxShadowTertiary'); }
.pdf-thumbnail-number { overflow: hidden; max-width: 100%; white-space: nowrap; text-overflow: ellipsis; border-radius: v-bind('`${token.borderRadiusSM}px`'); padding: 0 6px; font-size: 12px; line-height: 16px; }
.pdf-thumbnail-current .pdf-thumbnail-number { color: v-bind('token.colorPrimary'); }
.pdf-thumbnails-mobile { width: 100%; height: 100%; border: none; }
.pdf-thumbnails-mobile .pdf-thumbnail[aria-pressed="true"] { outline: 2px solid v-bind('token.colorPrimary'); outline-offset: -2px; }
.pdf-thumbnail-mobile-actions { display: flex; gap: 8px; margin-bottom: 8px; }
.pdf-thumbnail-mobile-actions > *, .pdf-thumbnails-mobile .pdf-thumbnail-add { flex: 1; min-height: 44px; }
.pdf-thumbnails-mobile .pdf-thumbnail-more { position: absolute; inset-inline-end: 0; top: 0; z-index: 1; width: 44px; height: 44px; }
</style>
