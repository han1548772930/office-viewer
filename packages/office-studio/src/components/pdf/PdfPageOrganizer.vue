<script setup lang="ts">
import { computed, nextTick, ref, shallowRef, watch } from 'vue'
import { Button, Modal, theme } from 'antdv-next'
import { ArrowLeft, ArrowRight, Plus, RotateCcw, RotateCw, Trash2 } from 'lucide-vue-next'
import type { FPdf } from '../../api/pdf-facade.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { PDF_WORKBENCH_ACTIONS as actions, type PdfWorkbenchAction, type PdfWorkbenchActionParams } from '../../features/pdf/pdf-workbench-actions.ts'
import PdfPageCanvas from './PdfPageCanvas.vue'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'

const props = defineProps<{
  open: boolean
  pdf: FPdf
  pages: readonly PdfPage[]
  activeId: string
  revision: number
  editable: boolean
  numberable?: boolean
  isActionDisabled?: (action: string) => boolean
  queue: PdfRasterQueue
}>()
const emit = defineEmits<{
  close: []
  closed: []
  openPage: [id: string]
  action: [action: PdfWorkbenchAction, params: Omit<PdfWorkbenchActionParams, 'unitId'>]
}>()
const { token } = theme.useToken()
const grid = ref<HTMLElement>()
const gridSize = shallowRef({ width: 0, height: 0, top: 0 })
const selected = shallowRef<ReadonlySet<string>>(new Set())
const dragged = ref<string>()
const target = ref<string>()
let rangeAnchor: string | undefined
const rowHeight = 190
const tileWidth = 140

const columns = computed(() => Math.max(1, Math.floor(gridSize.value.width / tileWidth)))
const totalRows = computed(() => Math.ceil(props.pages.length / columns.value))
const firstRow = computed(() => Math.max(0, Math.floor(gridSize.value.top / rowHeight) - 1))
const tiles = computed(() => {
  const start = firstRow.value * columns.value
  const rows = Math.ceil(gridSize.value.height / rowHeight) + 3
  return props.pages.slice(start, start + rows * columns.value).map((page, offset) => {
    const sideways = page.rotation % 180 !== 0
    const width = sideways ? page.height : page.width, height = sideways ? page.width : page.height
    const scale = Math.min(112 / width, 144 / height)
    return { page, index: start + offset, width: Math.max(1, width * scale), height: Math.max(1, height * scale) }
  })
})
const selectedIds = computed(() => props.pages.flatMap(page => selected.value.has(page.id) ? [page.id] : []))
const selectedFirst = computed(() => props.pages.findIndex(page => page.id === selectedIds.value[0]))
const selectedLast = computed(() => props.pages.findIndex(page => page.id === selectedIds.value.at(-1)))
const blocked = (action: string) => props.isActionDisabled?.(action) === true
const reorderable = computed(() => props.open && props.editable && !blocked(actions.reorderPages))

function measure(): void {
  const element = grid.value
  if (element) gridSize.value = { width: element.clientWidth, height: element.clientHeight, top: element.scrollTop }
}

function reveal(index: number): void {
  const element = grid.value
  if (!element || index < 0) return
  const top = Math.floor(index / columns.value) * rowHeight
  if (top < element.scrollTop) element.scrollTop = top
  else if (top + rowHeight > element.scrollTop + element.clientHeight) element.scrollTop = top + rowHeight - element.clientHeight
  measure()
}

watch(grid, (element, _, cleanup) => {
  if (!element) return
  measure()
  reveal(props.pages.findIndex(page => page.id === props.activeId))
  if (typeof ResizeObserver === 'undefined') return
  const observer = new ResizeObserver(measure)
  observer.observe(element)
  cleanup(() => observer.disconnect())
}, { flush: 'post' })

watch([() => props.open, () => props.pdf], ([open]) => {
  resetDrag()
  rangeAnchor = open ? props.activeId : undefined
  selected.value = rangeAnchor ? new Set([rangeAnchor]) : new Set()
}, { immediate: true })

watch(() => props.pages, pages => {
  const retained = pages.filter(page => selected.value.has(page.id)).map(page => page.id)
  selected.value = new Set(retained.length ? retained : pages.filter(page => page.id === props.activeId).map(page => page.id))
  resetDrag()
  if (rangeAnchor && !pages.some(page => page.id === rangeAnchor)) rangeAnchor = selected.value.values().next().value
})
watch(reorderable, enabled => { if (!enabled) resetDrag() })
watch(() => props.activeId, id => {
  if (!props.open || !props.pages.some(page => page.id === id)) return
  if (!selected.value.has(id)) { selected.value = new Set([id]); rangeAnchor = id }
  reveal(props.pages.findIndex(page => page.id === id))
}, { flush: 'post' })

function choose(id: string, event: MouseEvent | KeyboardEvent): void {
  if (!props.open || !props.pages.some(page => page.id === id)) return
  if (event.shiftKey && rangeAnchor) {
    const from = props.pages.findIndex(page => page.id === rangeAnchor)
    const to = props.pages.findIndex(page => page.id === id)
    if (from >= 0 && to >= 0) {
      selected.value = new Set(props.pages.slice(Math.min(from, to), Math.max(from, to) + 1).map(page => page.id))
      return
    }
  }
  rangeAnchor = id
  if (event.ctrlKey || event.metaKey) {
    const next = new Set(selected.value)
    if (next.has(id)) next.delete(id)
    else next.add(id)
    selected.value = next
  } else selected.value = new Set([id])
}

function focusPage(index: number, event: KeyboardEvent): void {
  const page = props.pages[index]
  if (!page) return
  choose(page.id, event)
  reveal(index)
  const pdf = props.pdf, revision = props.revision, element = grid.value
  void nextTick(() => {
    if (props.open && props.pdf === pdf && props.revision === revision && grid.value === element && props.pages[index]?.id === page.id) {
      element?.querySelector<HTMLElement>(`[data-page-index="${index}"]`)?.focus({ preventScroll: true })
    }
  })
}

function pageKey(index: number, id: string, event: KeyboardEvent): void {
  if (event.isComposing || event.keyCode === 229) return
  const rtl = grid.value && getComputedStyle(grid.value).direction === 'rtl'
  const steps: Record<string, number> = { ArrowLeft: rtl ? 1 : -1, ArrowRight: rtl ? -1 : 1, ArrowUp: -columns.value, ArrowDown: columns.value }
  const step = steps[event.key]
  if (step !== undefined) {
    event.preventDefault()
    focusPage(Math.max(0, Math.min(props.pages.length - 1, index + step)), event)
  } else if (event.key === 'Enter' && !event.shiftKey && !event.ctrlKey && !event.metaKey) {
    event.preventDefault()
    openPage(id)
  }
}

function rotate(degrees: -90 | 90): void {
  const action = degrees < 0 ? actions.rotateLeft : actions.rotateRight
  if (props.open && props.editable && !blocked(action) && selectedIds.value.length) emit('action', action, { pageIds: selectedIds.value })
}

function remove(): void {
  const ids = selectedIds.value
  if (props.open && props.editable && !blocked(actions.remove) && ids.length && ids.length < props.pages.length) emit('action', actions.remove, { pageIds: ids })
}

function move(targetId: string, after: boolean): void {
  const ids = selectedIds.value
  if (!reorderable.value || !ids.length || selected.value.has(targetId)) return
  const remaining = props.pages.flatMap(page => selected.value.has(page.id) ? [] : [page.id])
  const position = remaining.indexOf(targetId)
  if (position < 0) return
  remaining.splice(position + Number(after), 0, ...ids)
  emit('action', actions.reorderPages, { pageIds: remaining })
}

function step(direction: -1 | 1): void {
  const action = direction < 0 ? actions.moveEarlier : actions.moveLater
  const adjacent = props.pages[(direction < 0 ? selectedFirst.value : selectedLast.value) + direction]
  if (props.open && props.editable && !blocked(action) && selectedIds.value.length && adjacent) emit('action', action, { pageIds: selectedIds.value })
}

function openPage(id: string): void {
  if (props.open && !blocked(actions.goToPage)) emit('openPage', id)
}

function resetDrag(): void { dragged.value = target.value = undefined }

function startDrag(id: string, event: DragEvent): void {
  if (!reorderable.value || !event.dataTransfer) { event.preventDefault(); return }
  if (!selected.value.has(id)) selected.value = new Set([id])
  dragged.value = id
  event.dataTransfer.effectAllowed = 'move'
  event.dataTransfer.setData('text/plain', id)
}

function dragOver(id: string, event: DragEvent): void {
  if (!dragged.value || !reorderable.value || selected.value.has(id)) return
  event.preventDefault()
  target.value = id
  if (event.dataTransfer) event.dataTransfer.dropEffect = 'move'
}

function drop(id: string, event: DragEvent): void {
  if (!dragged.value || !reorderable.value || !(event.currentTarget instanceof HTMLElement)) { resetDrag(); return }
  event.preventDefault()
  const box = event.currentTarget.getBoundingClientRect()
  const rightHalf = event.clientX > box.x + box.width / 2
  move(id, getComputedStyle(event.currentTarget).direction === 'rtl' ? !rightHalf : rightHalf)
  resetDrag()
}
</script>

<template>
  <Modal :open="open" title="组织页面" :width="1040" :footer="null" :destroy-on-hidden="true"
    :focusable="{ focusTriggerAfterClose: false }" :keyboard="!blocked(actions.closeOrganizer)"
    :closable="{ disabled: blocked(actions.closeOrganizer), afterClose: () => emit('closed') }" @cancel="emit('close')">
    <div class="organizer-toolbar">
      <span role="status">共 {{ pages.length }} 页</span>
      <span class="organizer-selection" v-if="selectedIds.length > 1">已选 {{ selectedIds.length }} 页</span>
      <Button size="small" :disabled="!editable || blocked(actions.insertAfter) || pages.length >= 4000" @click="emit('action', actions.insertAfter, { pageId: selectedIds.at(-1) ?? activeId })">
        <template #icon><Plus :size="16" /></template>插入空白页
      </Button>
      <Button size="small" aria-label="向左旋转所选页" title="向左旋转所选页" :disabled="!editable || blocked(actions.rotateLeft) || !selectedIds.length" @click="rotate(-90)"><template #icon><RotateCcw :size="16" /></template></Button>
      <Button size="small" aria-label="向右旋转所选页" title="向右旋转所选页" :disabled="!editable || blocked(actions.rotateRight) || !selectedIds.length" @click="rotate(90)"><template #icon><RotateCw :size="16" /></template></Button>
      <Button size="small" aria-label="前移所选页" title="前移所选页" :disabled="!editable || blocked(actions.moveEarlier) || !selectedIds.length || selectedFirst <= 0" @click="step(-1)"><template #icon><ArrowLeft :size="16" /></template></Button>
      <Button size="small" aria-label="后移所选页" title="后移所选页" :disabled="!editable || blocked(actions.moveLater) || !selectedIds.length || selectedLast < 0 || selectedLast >= pages.length - 1" @click="step(1)"><template #icon><ArrowRight :size="16" /></template></Button>
      <Button v-if="numberable" size="small" :disabled="blocked(actions.pageNumbers) || !selectedIds.length" @click="emit('action', actions.pageNumbers, { pageIds: selectedIds })">所选页页码</Button>
      <Button size="small" danger aria-label="删除所选页" title="删除所选页" :disabled="!editable || blocked(actions.remove) || !selectedIds.length || selectedIds.length === pages.length" @click="remove"><template #icon><Trash2 :size="16" /></template></Button>
    </div>
    <div ref="grid" class="organizer-scroll" role="region" aria-label="页面网格" @scroll.passive="measure">
      <div class="organizer-extent" :style="{ height: `${totalRows * rowHeight}px` }">
        <ol class="organizer-grid" :style="{ top: `${firstRow * rowHeight}px`, gridTemplateColumns: `repeat(${columns}, minmax(0, 1fr))` }">
          <li v-for="tile in tiles" :key="tile.page.id" :style="{ height: `${rowHeight}px` }" :class="{ 'is-drop-target': target === tile.page.id }"
            :aria-posinset="tile.index + 1" :aria-setsize="pages.length" :draggable="reorderable"
            @dragstart="event => startDrag(tile.page.id, event)" @dragover="event => dragOver(tile.page.id, event)"
            @drop="event => drop(tile.page.id, event)" @dragend="resetDrag">
            <Button class="organizer-page" type="text" :data-page-index="tile.index" :aria-pressed="selected.has(tile.page.id)" :aria-label="`第 ${tile.index + 1} 页`"
              @click="event => choose(tile.page.id, event)" @dblclick="openPage(tile.page.id)"
              @keydown="(event: KeyboardEvent) => pageKey(tile.index, tile.page.id, event)">
              <span class="organizer-paper" aria-hidden="true"><PdfPageCanvas :pdf="pdf" :page="tile.page" :revision="revision" :queue="queue" :width="tile.width" :height="tile.height" thumbnail /></span>
              <span>{{ tile.index + 1 }}</span>
            </Button>
          </li>
        </ol>
      </div>
    </div>
  </Modal>
</template>

<style scoped>
.organizer-toolbar { display: flex; align-items: center; flex-wrap: wrap; gap: 6px; padding-block: 0 8px; }
.organizer-toolbar [role='status'] { margin-inline-end: auto; }
.organizer-selection { color: v-bind('token.colorTextSecondary'); }
.organizer-scroll { height: min(60vh, 560px); overflow: auto; scrollbar-gutter: stable; background: v-bind('token.colorFillQuaternary'); }
.organizer-extent { position: relative; }
.organizer-grid { position: absolute; inset-inline: 0; display: grid; list-style: none; padding: 0; margin: 0; }
.organizer-grid li { box-sizing: border-box; padding: 4px; min-width: 0; }
.organizer-grid li.is-drop-target { outline: 2px solid v-bind('token.colorPrimary'); outline-offset: -2px; }
.organizer-page { display: flex; width: 100%; height: 100%; flex-direction: column; align-items: center; justify-content: center; gap: 6px; }
.organizer-page[aria-pressed='true'] { background: v-bind('token.colorPrimaryBg'); color: v-bind('token.colorPrimaryText'); }
.organizer-paper { display: grid; width: 100%; height: 144px; place-items: center; }
.organizer-paper :deep(.pdf-page-canvas) { box-shadow: v-bind('token.boxShadowTertiary'); }
</style>
