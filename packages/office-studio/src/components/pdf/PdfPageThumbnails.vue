<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, shallowRef, watch } from 'vue'
import { Button, Dropdown, Tooltip, theme } from 'antdv-next'
import { Plus, X } from 'lucide-vue-next'
import type { FPdf } from '../../api/pdf-facade.ts'
import { pdfThumbnailSelection } from '../../features/pdf/pdf-page-selection.ts'
import { pdfPageCaption } from '../../features/pdf/pdf-page-labels.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfVisiblePageRegion } from '../../features/pdf/pdf-page-viewport.ts'
import PdfPageCanvas from './PdfPageCanvas.vue'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'
import { PDF_WORKBENCH_ACTIONS as actions } from '../../features/pdf/pdf-workbench-actions.ts'
import { usePdfThumbnailResize, type PdfThumbnailZoomSession } from './use-pdf-thumbnail-resize.ts'
import { usePdfThumbnailDrag } from './use-pdf-thumbnail-drag.ts'
import { bindPdfPointerLifetime, capturePdfPointer, releasePdfPointer, type PdfPointerLifetime } from './pdf-pointer-lifetime.ts'
import { usePdfThumbnailNavigation } from './use-pdf-thumbnail-navigation.ts'

const props = defineProps<{
  pdf: FPdf
  pageLabels?: readonly string[]
  pages: readonly PdfPage[]
  userId: string
  currentId: string
  revision: number
  queue: PdfRasterQueue
  editable: boolean
  exportable: boolean
  frameEditable?: boolean
  includeAnnotations?: boolean
  viewportRegions?: ReadonlyMap<string, PdfVisiblePageRegion>
  isActionDisabled?: (action: string, pageId: string) => boolean
  beginZoom?: (pageId: string) => PdfThumbnailZoomSession | undefined
  navigateRegion?: (pageId: string, x: number, y: number) => boolean
  navigatePage?: (pageId: string) => boolean
}>()
const emit = defineEmits<{
  close: []
  insert: []
  select: [pageId: string]
  execute: [action: string, pageId: string, pageIds?: readonly string[]]
  move: [pageId: string, finalIndex: number]
}>()

const { start: resizeRegion, preview: resizePreview, cancel: cancelResize } = usePdfThumbnailResize(id => props.beginZoom?.(id))
function activeRegion(id: string) {
  if (id !== props.currentId) return
  return resizePreview.value?.id === id ? resizePreview.value.region : props.viewportRegions?.get(id)
}
function panPosition(region: PdfVisiblePageRegion) {
  return { left: region.x * 100 + '%', top: region.y * 100 + '%', width: region.width * 100 + '%', height: region.height * 100 + '%' }
}
function gripPosition(region: PdfVisiblePageRegion) {
  return { left: (region.x + region.width) * 100 + '%', top: (region.y + region.height) * 100 + '%' }
}
watch([() => props.pdf, () => props.currentId, () => props.revision, () => props.userId], cancelResize, { flush: 'sync' })
// Only the active viewport marker pans. The rest of each thumbnail remains a page selection / reorder target.
let pan: { id: string; pointer: number; target: HTMLElement; dx: number; dy: number; width: number; height: number; owner: FPdf; revision: number; user: string; lastX: number; lastY: number; lifetime: PdfPointerLifetime } | undefined
function stopPan() {
  const old = pan
  pan = undefined
  if (old) { old.lifetime.release(); releasePdfPointer(old.target, old.pointer) }
}
function moveRegion(event: PointerEvent) {
  const p = pan
  if (!p || p.pointer !== event.pointerId) return
  if (!p.lifetime.current() || !p.target.getClientRects().length || props.pdf !== p.owner || props.revision !== p.revision || props.userId !== p.user || props.isActionDisabled?.(actions.goToPage, p.id)) { stopPan(); return }
  const rect = p.target.parentElement!.getBoundingClientRect()
  if (!rect.width || !rect.height || p.lastX === event.clientX && p.lastY === event.clientY) return
  p.lastX = event.clientX; p.lastY = event.clientY
  const clamp = (n: number, span: number) => Math.max(0, Math.min(1 - span, n))
  const x = clamp((event.clientX - rect.left) / rect.width - p.dx, p.width)
  const y = clamp((event.clientY - rect.top) / rect.height - p.dy, p.height)
  if (!props.navigateRegion?.(p.id, x, y)) stopPan()
}
function startRegion(event: PointerEvent, id: string) {
  if (!event.isPrimary || event.button !== 0 || !props.navigateRegion || props.isActionDisabled?.(actions.goToPage, id)) return
  const target = event.currentTarget as HTMLElement, rect = target.parentElement!.getBoundingClientRect()
  if (!rect.width || !rect.height) return
  const r = activeRegion(id)
  if (!r || !event.currentTarget) return
  const x = (event.clientX - rect.left) / rect.width, y = (event.clientY - rect.top) / rect.height
  if (x < r.x || x > r.x + r.width || y < r.y || y > r.y + r.height) return
  stopPan()
  const lifetime = bindPdfPointerLifetime(target, stopPan, event.pointerId)
  pan = { id, pointer: event.pointerId, target, dx: x - r.x, dy: y - r.y, width: r.width, height: r.height,
    lifetime, lastX: event.clientX, lastY: event.clientY,
    owner: props.pdf, revision: props.revision, user: props.userId }
  event.preventDefault()
  if (!lifetime.current() || !capturePdfPointer(target, event.pointerId)) { stopPan(); return }
}
function finishRegion(event: PointerEvent, commit: boolean) {
  if (pan?.pointer !== event.pointerId || pan.target !== event.currentTarget) return
  if (commit) moveRegion(event)
  stopPan()
}
watch([() => props.pdf, () => props.userId, () => props.revision, () => props.currentId], stopPan, { flush: 'sync' })
onBeforeUnmount(stopPan)

// The Univer PDF demo uses its own 210px thumbnail rows and an independent scroll area.
const ROW_HEIGHT = 210
const PREVIEW_WIDTH = 148
const PREVIEW_HEIGHT = 156
const MAX_PREVIEWS = 18
const { token } = theme.useToken()
const scroller = ref<HTMLElement>()
const scrollTop = ref(0)
const visibleHeight = ref(0)
const previewWidth = ref(PREVIEW_WIDTH)
const activeIndex = computed(() => props.pages.findIndex(page => page.id === props.currentId))
const rasterOwner = computed(() => ({ pdf: props.pdf, userId: props.userId }))
const selection = shallowRef<ReadonlySet<string>>(new Set())
let anchor = ''
function selectIds(id: string, toggle = false, range = false) {
  const next = pdfThumbnailSelection(props.pages, selection.value, anchor, id, toggle, range)
  selection.value = next.ids; anchor = next.anchor
}
watch(rasterOwner, () => { selection.value = new Set(); anchor = '' }, { flush: 'sync' })
watch(() => props.pages, pages => {
  const next = pages.filter(page => selection.value.has(page.id)).map(page => page.id)
  if (next.length !== selection.value.size) selection.value = new Set(next)
  if (!pages.some(page => page.id === anchor)) anchor = ''
}, { flush: 'sync' })
const { dragId, drop, start: startDrag, over: dragOver, finish: dropPage, leave: leaveDrag, cancel: finishDrag } = usePdfThumbnailDrag({
  context: () => ({ owner: rasterOwner.value, revision: props.revision, pages: props.pages, enabled: props.editable, selection: selection.value }),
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

const first = computed(() => Math.max(0, Math.min(props.pages.length - 1, Math.floor(scrollTop.value / ROW_HEIGHT) - 3)))
const visible = computed(() => {
  const count = Math.min(MAX_PREVIEWS, Math.ceil(visibleHeight.value / ROW_HEIGHT) + 7)
  const entries = props.pages.slice(first.value, first.value + count).map((page, offset) => ({ page, index: first.value + offset }))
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
  if (props.navigatePage) { if (!props.navigatePage(id)) return false }
  else emit('select', id)
  selectIds(id, event?.ctrlKey || event?.metaKey, event?.shiftKey)
  return true
}
function beginDrag(event: DragEvent, id: string) {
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
  const top = index * ROW_HEIGHT
  if (top < element.scrollTop) element.scrollTop = top
  else if (top + ROW_HEIGHT > element.scrollTop + element.clientHeight) element.scrollTop = top + ROW_HEIGHT - element.clientHeight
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
  key: string
  label: string
  disabled?: boolean
  danger?: boolean
}

function menuItems(index: number, pageId: string): ThumbnailMenuItem[] {
  const group = selection.value.has(pageId) ? selection.value : undefined
  const atFirst = !!group?.has(props.pages[0]?.id ?? ''), atLast = !!group?.has(props.pages.at(-1)?.id ?? '')
  const pageActions: ThumbnailMenuItem[] = []
  if (props.editable) pageActions.push(
    { key: actions.insertBefore, label: '在前面插入空白页', disabled: props.pages.length === 4000 },
    { key: actions.insertAfter, label: '在后面插入空白页', disabled: props.pages.length === 4000 },
    { key: actions.appendBefore, label: '从 PDF 插入到前面', disabled: props.pages.length === 4000 },
    { key: actions.appendAfter, label: '从 PDF 插入到后面', disabled: props.pages.length === 4000 },
    { key: actions.rotateLeft, label: '向左旋转' },
    { key: actions.rotateRight, label: '向右旋转' },
  )
  if (props.frameEditable) pageActions.push(
    { key: actions.cropPage, label: '裁剪页面' },
    { key: actions.pageSize, label: '页面尺寸' },
  )
  if (props.editable) pageActions.push(
    { key: actions.moveEarlier, label: '向前移动', disabled: index === 0 || atFirst },
    { key: actions.moveLater, label: '向后移动', disabled: index === props.pages.length - 1 || atLast },
    { key: actions.remove, label: '删除页面', danger: true, disabled: props.pages.length <= 1 || group?.size === props.pages.length },
  )
  if (props.exportable) pageActions.push({ key: actions.extractPages, label: '提取页面' })
  return pageActions.map(item => ({ ...item, disabled: item.disabled || props.isActionDisabled?.(item.key, pageId) }))
}

function executeAction(action: string, pageId: string): void {
  const index = props.pages.findIndex(page => page.id === pageId)
  if (index < 0) return
  const item = menuItems(index, pageId).find(item => item.key === action)
  if (!item || item.disabled) return
  const batch = action === actions.rotateLeft || action === actions.rotateRight || action === actions.remove
    || action === actions.moveEarlier || action === actions.moveLater
  emit('execute', action, pageId, batch && selection.value.has(pageId) && selection.value.size > 1 ? Array.from(selection.value) : undefined)
}

function canMove(pageId: string): boolean {
  return props.editable && props.pages.length > 1 && props.pages.some(page => page.id === pageId)
    && !props.isActionDisabled?.(selection.value.has(pageId) && selection.value.size > 1 ? actions.reorderPages : actions.movePage, pageId)
}

watch([() => props.currentId, activeIndex], revealActive, { flush: 'post' })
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
  <aside class="pdf-thumbnails" aria-label="页面缩略图">
    <header class="pdf-thumbnails-header">
      <Button type="primary" size="small" aria-label="新建页面" :disabled="!editable || pages.length >= 4000 || isActionDisabled?.(actions.insertAfter, currentId)"
        class="pdf-thumbnail-add" @click="emit('insert')"><template #icon><Plus :size="14" /></template>新建</Button>
      <Tooltip title="关闭缩略图">
        <Button size="small" type="text" aria-label="关闭缩略图" :disabled="isActionDisabled?.(actions.thumbnails, currentId)" @click="emit('close')"><template #icon><X :size="15" /></template></Button>
      </Tooltip>
    </header>
    <div ref="scroller" class="pdf-thumbnails-scroll" @scroll.passive="updateScroll"
      @dragover="dragOver" @dragleave="leaveDrag" @drop="dropPage">
      <ol class="pdf-thumbnail-list" :style="{ height: `${pages.length * ROW_HEIGHT}px` }">
        <li v-for="item in visible" :key="item.page.id" class="pdf-thumbnail-item" :style="{ top: `${item.index * ROW_HEIGHT}px`, height: `${ROW_HEIGHT}px` }"
          :class="{ 'pdf-drop-before': drop?.index === item.index && !drop.after, 'pdf-drop-after': drop?.index === item.index && drop.after }"
          :aria-posinset="item.index + 1" :aria-setsize="pages.length" :draggable="canMove(item.page.id)" @dragstart="beginDrag($event, item.page.id)"
          @dragend="finishDrag">
          <Dropdown :trigger="['contextmenu']" :disabled="!editable && !frameEditable && !exportable"
            :menu="{ items: menuItems(item.index, item.page.id), onClick: ({ key }) => executeAction(String(key), item.page.id) }">
            <Button type="text" class="pdf-thumbnail" :class="{ 'pdf-thumbnail-current': item.page.id === currentId }"
              :disabled="isActionDisabled?.(actions.goToPage, item.page.id)"
              @keydown="onPageKey($event, item.index)" :aria-pressed="selection.has(item.page.id)"
              @contextmenu.capture="!selection.has(item.page.id) && selectIds(item.page.id)"
              :aria-label="item.caption.title" :title="item.caption.title" :aria-current="item.page.id === currentId ? 'page' : undefined" @click="selectThumbnail(item.page.id, $event)">
              <span class="pdf-thumbnail-paper" aria-hidden="true">
                <span class="pdf-region-control" :style="{ width: item.width + 'px', height: item.height + 'px' }">
                <PdfPageCanvas :pdf="pdf" :page="item.page" :revision="revision" :width="item.width" :height="item.height" :queue="queue"
                  :interaction-owner="rasterOwner" :include-annotations="includeAnnotations" :viewport-region="activeRegion(item.page.id)" thumbnail />
                <span v-if="navigateRegion && activeRegion(item.page.id)" class="pdf-region-pan" data-pdf-thumbnail-viewport-selection="true"
                  :style="panPosition(activeRegion(item.page.id)!)" @pointerdown="startRegion($event, item.page.id)" @pointermove="moveRegion"
                  @pointerup="finishRegion($event, true)" @pointercancel="finishRegion($event, false)" @lostpointercapture="finishRegion($event, false)"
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
.pdf-thumbnails { flex: 0 0 clamp(104px, 24vw, 220px); width: clamp(104px, 24vw, 220px); display: flex; flex-direction: column; min-height: 0; border-inline-end: 1px solid v-bind('token.colorBorderSecondary'); background: v-bind('token.colorBgContainer'); }
.pdf-thumbnails-header { flex: none; display: flex; align-items: center; justify-content: space-between; gap: 6px; padding: 8px 10px; border-bottom: 1px solid v-bind('token.colorBorderSecondary'); }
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
</style>
