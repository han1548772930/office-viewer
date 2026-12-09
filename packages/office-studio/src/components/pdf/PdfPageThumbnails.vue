<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, watch } from 'vue'
import { Button, Dropdown, Tooltip, theme } from 'antdv-next'
import { Plus, X } from 'lucide-vue-next'
import type { FPdf } from '../../api/pdf-facade.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfVisiblePageRegion } from '../../features/pdf/pdf-page-viewport.ts'
import PdfPageCanvas from './PdfPageCanvas.vue'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'
import { PDF_WORKBENCH_ACTIONS as actions } from '../../features/pdf/pdf-workbench-actions.ts'

const props = defineProps<{
  pdf: FPdf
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
}>()
const emit = defineEmits<{
  close: []
  insert: []
  select: [pageId: string]
  execute: [action: string, pageId: string]
  move: [pageId: string, finalIndex: number]
}>()

// The Univer PDF demo uses its own 210px thumbnail rows and an independent scroll area.
const ROW_HEIGHT = 210
const PREVIEW_WIDTH = 122
const PREVIEW_HEIGHT = 158
const MAX_PREVIEWS = 18
const { token } = theme.useToken()
const scroller = ref<HTMLElement>()
const scrollTop = ref(0)
const visibleHeight = ref(0)
const previewWidth = ref(PREVIEW_WIDTH)
const activeIndex = computed(() => props.pages.findIndex(page => page.id === props.currentId))
const dragId = ref('')
let dragOwner: { pdf: FPdf; revision: number; user: string } | undefined
const dragType = 'application/x-office-studio-pdf-page'
function currentDrag(): boolean {
  return !!dragOwner && dragOwner.pdf === props.pdf && dragOwner.revision === props.revision
    && dragOwner.user === props.userId && props.pdf.getRevision() === dragOwner.revision && canMove(dragId.value)
}
const drop = ref<{ index: number; after: boolean }>()
let observer: ResizeObserver | undefined

const first = computed(() => Math.max(0, Math.min(props.pages.length - 1, Math.floor(scrollTop.value / ROW_HEIGHT) - 2)))
const visible = computed(() => {
  const count = Math.min(MAX_PREVIEWS, Math.ceil(visibleHeight.value / ROW_HEIGHT) + 5)
  return props.pages.slice(first.value, first.value + count).map((page, offset) => {
    const sideways = page.rotation % 180 !== 0
    const width = sideways ? page.height : page.width
    const height = sideways ? page.width : page.height
    const scale = Math.min(previewWidth.value / width, PREVIEW_HEIGHT / height)
    return { page, index: first.value + offset, width: Math.max(1, width * scale), height: Math.max(1, height * scale) }
  })
})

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
    { key: actions.moveEarlier, label: '向前移动', disabled: index === 0 },
    { key: actions.moveLater, label: '向后移动', disabled: index === props.pages.length - 1 },
    { key: actions.remove, label: '删除页面', danger: true, disabled: props.pages.length <= 1 },
  )
  if (props.exportable) pageActions.push({ key: actions.extractPages, label: '提取页面' })
  return pageActions.map(item => ({ ...item, disabled: item.disabled || props.isActionDisabled?.(item.key, pageId) }))
}

function executeAction(action: string, pageId: string): void {
  const index = props.pages.findIndex(page => page.id === pageId)
  if (index < 0) return
  const item = menuItems(index, pageId).find(item => item.key === action)
  if (item && !item.disabled) emit('execute', action, pageId)
}

function canMove(pageId: string): boolean {
  return props.editable && props.pages.length > 1 && !props.isActionDisabled?.(actions.movePage, pageId)
}

function startDrag(event: DragEvent, pageId: string): void {
  if (!canMove(pageId) || !event.dataTransfer) { event.preventDefault(); return }
  finishDrag()
  dragOwner = { pdf: props.pdf, revision: props.revision, user: props.userId }
  dragId.value = pageId
  event.dataTransfer.effectAllowed = 'move'
  event.dataTransfer.setData(dragType, pageId)
}

function dragOver(event: DragEvent, index: number): void {
  if (!currentDrag() || !event.dataTransfer) return
  event.preventDefault()
  event.dataTransfer.dropEffect = 'move'
  const rect = (event.currentTarget as HTMLElement).getBoundingClientRect()
  drop.value = { index, after: event.clientY >= rect.top + rect.height / 2 }
}

function finishDrag(): void { dragOwner = undefined; dragId.value = ''; drop.value = undefined }

function dropPage(event: DragEvent, targetId: string): void {
  const id = dragId.value
  const valid = currentDrag() && event.dataTransfer?.getData(dragType) === id
  finishDrag()
  if (!valid) return
  const from = props.pages.findIndex(page => page.id === id)
  const to = props.pages.findIndex(page => page.id === targetId)
  if (from < 0 || to < 0) return
  event.preventDefault()
  const rect = (event.currentTarget as HTMLElement).getBoundingClientRect()
  const target = to + (event.clientY >= rect.top + rect.height / 2 ? 1 : 0)
  const index = target - (from < target ? 1 : 0)
  if (from >= 0 && from !== index) emit('move', id, index)
}

watch([() => props.currentId, activeIndex], revealActive, { flush: 'post' })
watch([() => props.pdf, () => props.revision, () => props.userId, () => props.editable], finishDrag, { flush: 'sync' })
watch(() => dragId.value && canMove(dragId.value), allowed => { if (!allowed) finishDrag() })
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
        @click="emit('insert')"><template #icon><Plus :size="14" /></template>新建</Button>
      <Tooltip title="关闭缩略图">
        <Button size="small" type="text" aria-label="关闭缩略图" :disabled="isActionDisabled?.(actions.thumbnails, currentId)" @click="emit('close')"><template #icon><X :size="15" /></template></Button>
      </Tooltip>
    </header>
    <div ref="scroller" class="pdf-thumbnails-scroll" @scroll.passive="updateScroll">
      <ol class="pdf-thumbnail-list" :style="{ height: `${pages.length * ROW_HEIGHT}px` }">
        <li v-for="item in visible" :key="item.page.id" class="pdf-thumbnail-item" :style="{ top: `${item.index * ROW_HEIGHT}px`, height: `${ROW_HEIGHT}px` }"
          :class="{ 'pdf-drop-before': drop?.index === item.index && !drop.after, 'pdf-drop-after': drop?.index === item.index && drop.after }"
          :aria-posinset="item.index + 1" :aria-setsize="pages.length" :draggable="canMove(item.page.id)" @dragstart="startDrag($event, item.page.id)"
          @dragover="dragOver($event, item.index)" @dragend="finishDrag" @drop="dropPage($event, item.page.id)">
          <Dropdown :trigger="['contextmenu']" :disabled="!editable && !frameEditable && !exportable"
            :menu="{ items: menuItems(item.index, item.page.id), onClick: ({ key }) => executeAction(String(key), item.page.id) }">
            <Button type="text" class="pdf-thumbnail" :class="{ 'pdf-thumbnail-current': item.page.id === currentId }"
              :disabled="isActionDisabled?.(actions.goToPage, item.page.id)"
              :aria-label="`第 ${item.index + 1} 页`" :aria-current="item.page.id === currentId ? 'page' : undefined" @click="emit('select', item.page.id)">
              <span class="pdf-thumbnail-paper" aria-hidden="true">
                <PdfPageCanvas :pdf="pdf" :page="item.page" :revision="revision" :width="item.width" :height="item.height" :queue="queue"
                  :include-annotations="includeAnnotations" :viewport-region="viewportRegions?.get(item.page.id)" thumbnail />
              </span>
              <span class="pdf-thumbnail-number">{{ item.index + 1 }}</span>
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
.pdf-thumbnails-scroll { flex: 1 1 auto; min-height: 0; overflow: auto; scrollbar-gutter: stable; overscroll-behavior: contain; }
.pdf-thumbnail-list { position: relative; margin: 0; padding: 0; list-style: none; }
.pdf-thumbnail-item { position: absolute; inset-inline: 4px; display: grid; grid-template-columns: minmax(0, 1fr); place-items: center; }
.pdf-drop-before::before, .pdf-drop-after::after { content: ''; position: absolute; z-index: 1; inset-inline: 4px; height: 2px; background: v-bind('token.colorPrimary'); pointer-events: none; }
.pdf-drop-before::before { inset-block-start: 0; }
.pdf-drop-after::after { inset-block-end: 0; }
.pdf-thumbnail { min-width: 0; width: 100%; height: 194px; padding: 4px; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 7px; }
.pdf-thumbnail-current { background: v-bind('token.colorPrimaryBg'); color: v-bind('token.colorPrimaryText'); }
.pdf-thumbnail-paper { width: 100%; height: 158px; display: grid; place-items: center; min-width: 0; }
.pdf-thumbnail-paper :deep(.pdf-page-canvas) { max-width: 100%; box-shadow: v-bind('token.boxShadowTertiary'); }
.pdf-thumbnail-number { border-radius: v-bind('`${token.borderRadiusSM}px`'); padding: 0 6px; font-size: 12px; line-height: 16px; }
.pdf-thumbnail-current .pdf-thumbnail-number { background: v-bind('token.colorPrimary'); color: v-bind('token.colorTextLightSolid'); }
</style>
