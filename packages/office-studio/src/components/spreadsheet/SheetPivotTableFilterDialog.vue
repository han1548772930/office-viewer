<script setup lang="ts">
import { computed, h, onMounted, onScopeDispose, ref, watch, type VNode } from 'vue'
import { Modal } from 'antdv-next'
import type { PivotTablePanelOwner } from '../../features/pivot/services/pivot-table-panel-host.ts'
import { createPivotPanelDraft, type PivotPanelDraft } from '../../features/pivot/services/pivot-panel-state.ts'
import { usePivotTableFieldFilter } from '../../features/pivot/views/use-pivot-table-field-filter.ts'
import PivotChartFieldFilterPopup from '../../features/pivot/views/PivotChartFieldFilterPopup.vue'
import type { PivotChartFieldButtonAction } from '../../features/pivot/services/pivot-chart-field-button-state.ts'

const props = defineProps<{ owner: PivotTablePanelOwner; pivotTableId: string; tableFieldId: string; active: boolean }>()
const emit = defineEmits<{ close: [restoreFocus: boolean, published: boolean, owner: PivotTablePanelOwner];
  busy: [value: boolean, owner: PivotTablePanelOwner]; notify: [message: string] }>()
const draft = ref<PivotPanelDraft | null>(null), position = ref({ x: 0, y: 0 })
let disposed = false, closed = false, opened = false, initialError = '', releaseDrag: (() => void) | undefined
try {
  const workbook = props.owner.getWorkbook()
  draft.value = createPivotPanelDraft(workbook, props.owner.sheetId, 'A1', props.pivotTableId)
  props.owner.assertCurrent()
} catch (reason) { initialError = reason instanceof Error ? reason.message : String(reason) }
const filters = usePivotTableFieldFilter({
  get studio() { return props.owner.studio }, get unitId() { return props.owner.unitId }, get sheetId() { return props.owner.sheetId },
  get pivotId() { return props.pivotTableId }, get panelDraft() { return draft.value }, get owner() { return props.owner },
  get active() { return props.active && !closed && !disposed }, get sourceReady() { return draft.value !== null },
  restoreFocus: () => {}, applied: () => finish(true, true),
})
const { field, fieldId, draft: filterDraft, conditions, isOpen, loading, busy, composing, readable,
  navigationDisabled, editDisabled, stale, error } = filters
const dialogOpen = computed(() => props.active && !closed && isOpen.value)
function finish(restoreFocus: boolean, published = false) {
  if (closed || disposed) return
  closed = true; releaseDrag?.(); emit('close', restoreFocus, published, props.owner)
}
function close() { if (!busy.value && !composing.value) { filters.close(false); finish(true) } }
function action(value: PivotChartFieldButtonAction) { if (value !== 'remove') void filters.mutate(value) }
function keydown(event: KeyboardEvent) {
  if (event.key === 'Escape' && !event.defaultPrevented && !event.isComposing && event.keyCode !== 229 && !busy.value && !composing.value) {
    event.preventDefault(); event.stopPropagation(); close()
  }
}
function startDrag(event: PointerEvent) {
  const source = event.target instanceof Element ? event.target : undefined, heading = source?.closest<HTMLElement>('.field-heading')
  if (event.button !== 0 || !event.isPrimary || !heading || source?.closest('button') || busy.value || composing.value
    || !props.active || !props.owner.current() || ![event.clientX, event.clientY].every(Number.isFinite)) return
  releaseDrag?.()
  const pointerId = event.pointerId, document = heading.ownerDocument, startX = event.clientX, startY = event.clientY,
    originX = position.value.x, originY = position.value.y
  try { heading.setPointerCapture(pointerId) } catch { return }
  event.preventDefault()
  const stop = () => releaseDrag?.()
  const move = (next: PointerEvent) => {
    if (next.pointerId !== pointerId) return
    if (!heading.isConnected || !dialogOpen.value || busy.value || composing.value || !props.owner.current()
      || ![next.clientX, next.clientY].every(Number.isFinite)) { stop(); return }
    position.value = { x: originX + next.clientX - startX, y: originY + next.clientY - startY }
  }
  const end = (next: PointerEvent) => { if (next.pointerId === pointerId) { move(next); stop() } }
  const cancel = (next: PointerEvent) => { if (next.pointerId === pointerId) stop() }
  const visibility = () => { if (document.hidden) stop() }
  heading.addEventListener('pointermove', move); heading.addEventListener('pointerup', end)
  heading.addEventListener('pointercancel', cancel); heading.addEventListener('lostpointercapture', cancel)
  document.defaultView?.addEventListener('blur', stop); document.addEventListener('visibilitychange', visibility)
  releaseDrag = () => {
    releaseDrag = undefined; heading.removeEventListener('pointermove', move); heading.removeEventListener('pointerup', end)
    heading.removeEventListener('pointercancel', cancel); heading.removeEventListener('lostpointercapture', cancel)
    document.defaultView?.removeEventListener('blur', stop); document.removeEventListener('visibilitychange', visibility)
    if (heading.hasPointerCapture(pointerId)) heading.releasePointerCapture(pointerId)
  }
}
const renderDialog = (node: VNode) => h('div', { style: { transform: `translate(${position.value.x}px, ${position.value.y}px)` } }, [node])
watch(isOpen, value => { if (value) opened = true; else if (opened && !busy.value) finish(false) }, { flush: 'post' })
watch([busy, composing], () => { if (busy.value || composing.value) releaseDrag?.(); emit('busy', busy.value || composing.value, props.owner) }, { flush: 'sync' })
watch(() => props.active, active => { if (!active) { filters.close(false); finish(false) } }, { flush: 'sync' })
onMounted(async () => {
  if (initialError) { emit('notify', initialError); finish(false); return }
  await filters.open(props.tableFieldId)
  if (!disposed && !isOpen.value) { if (error.value) emit('notify', error.value); finish(false) }
})
onScopeDispose(() => { disposed = true; releaseDrag?.(); emit('busy', false, props.owner) })
</script>

<template>
  <Modal :open="dialogOpen" :title="null" :width="336" :footer="null" :closable="false" :mask="false" :scroll-lock="false"
    :keyboard="false" :focusable="{ trap: true, focusTriggerAfterClose: false }" :modal-render="renderDialog"
    :styles="{ container: { padding: 0 }, body: { padding: 0 } }" destroy-on-hidden @cancel="close">
    <div @pointerdown.capture="startDrag">
      <PivotChartFieldFilterPopup v-if="field" :key="fieldId" :field="field" :draft="filterDraft" :conditions="conditions"
        subject-label="透视表" test-id="sheet-pivot-table-canvas-filter" :show-sort="field.area === 'row' || field.area === 'column'"
        :show-management="false" :readable="readable" :loading="loading" :busy="busy" :composing="composing" :disabled="editDisabled"
        :navigation-disabled="navigationDisabled" :stale="stale" :error="error" @search="filters.search" @select="filters.select"
        @select-all="filters.selectAll" @date-change="filters.dateChange" @label-change="filters.labelChange" @action="action"
        @retry="filters.open(fieldId)" @close="close" @composition-start="filters.compositionStart"
        @composition-end="filters.compositionEnd" @keydown="keydown" />
    </div>
  </Modal>
</template>

<style scoped>
:deep(.field-heading) { cursor: move; touch-action: none; }
</style>
