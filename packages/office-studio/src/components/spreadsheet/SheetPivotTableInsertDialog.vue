<script setup lang="ts">
import { computed, h, inject, nextTick, onScopeDispose, ref, useId, watch, type VNode } from 'vue'
import { Alert, Button, Form, FormItem, Input, Modal, RadioGroup } from 'antdv-next'
import { Grid2X2 } from 'lucide-vue-next'
import type { SheetPivotTableInsertRequest, SheetPivotTablePickedRange } from './use-sheet-pivot-chart-ui.ts'
import { prepareSheetPivotTableInsert, type SheetPivotTableInsertDraft } from '../../features/pivot/services/sheet-pivot-chart-ui.ts'
import type { SheetPivotTableRangeField } from '../../features/pivot/services/sheet-pivot-table-range-pick.ts'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'

const props = defineProps<{ request: SheetPivotTableInsertRequest; open: boolean; busy: boolean; error: string;
  picked?: SheetPivotTablePickedRange; picking?: SheetPivotTableRangeField }>()
const emit = defineEmits<{ confirm: [id: number, draft: SheetPivotTableInsertDraft]; cancel: [id: number, draft: SheetPivotTableInsertDraft]; closed: [id: number];
  change: [id: number, draft: SheetPivotTableInsertDraft]; 'begin-pick': [id: number, field: SheetPivotTableRangeField, draft: SheetPivotTableInsertDraft]; 'stop-pick': [id: number] }>()
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const draft = ref<SheetPivotTableInsertDraft>({ ...props.request.draft }), composing = ref(false), fieldId = `pivot-table-insert-${useId()}`
const sourceInput = ref<{ focus(options?: { preventScroll?: boolean }): void } | null>(null),
  positionInput = ref<{ focus(options?: { preventScroll?: boolean }): void } | null>(null)
const position = ref({ x: 0, y: 0 })
const validation = computed(() => {
  try { prepareSheetPivotTableInsert(props.request.request.source, props.request.request.sheetId, draft.value, props.request.request.userId); return '' }
  catch (reason) { return reason instanceof Error ? reason.message : '数据透视表来源或位置无效。' }
})
const disabled = computed(() => props.busy || composing.value || !props.open || !props.request.current() || !!validation.value)
const positionOptions = computed(() => [{ value: 'new', label: t('sheet.pivot-table.new-sheet', '新工作表'),
  disabled: !!props.request.request.source.nativeProtection?.flags.structure }, { value: 'existing', label: t('sheet.pivot-table.existing-sheet', '现有工作表') }])
function confirm() { if (!disabled.value) emit('confirm', props.request.id, { ...draft.value }) }
function stopPick() { emit('stop-pick', props.request.id) }
function beginPick(field: SheetPivotTableRangeField) {
  if (props.open && !props.busy && !composing.value && props.request.current()) emit('begin-pick', props.request.id, field, { ...draft.value })
}
function togglePick(field: SheetPivotTableRangeField) { if (props.picking === field) stopPick(); else beginPick(field) }
function compositionStart() { stopPick(); composing.value = true }
function compositionEnd() { composing.value = false; emit('change', props.request.id, { ...draft.value }) }
function cancel() { if (!props.busy && !composing.value) { stopPick(); emit('cancel', props.request.id, { ...draft.value }) } }
watch(draft, value => { if (props.open && !props.busy && !composing.value) emit('change', props.request.id, { ...value }) }, { deep: true, flush: 'sync' })
watch(() => draft.value.positionType, value => { if (value !== 'existing' && props.picking === 'positionReference') stopPick() }, { flush: 'sync' })
watch(() => props.picked, picked => {
  const request = props.request
  if (!picked || picked.requestId !== request.id || !props.open || props.busy || composing.value || !request.current()) return
  draft.value = { ...draft.value, [picked.field]: picked.reference }
  void nextTick(() => {
    if (props.request !== request || !props.open || props.busy || composing.value || props.picked !== picked
      || props.picking !== picked.field || !request.current()) return
    const target = picked.field === 'sourceReference' ? sourceInput.value : positionInput.value
    target?.focus({ preventScroll: true })
  })
})

let releaseDrag: (() => void) | undefined
function startDrag(event: PointerEvent) {
  if (event.button !== 0 || !event.isPrimary || props.busy || composing.value || !props.open || !props.request.current()
    || ![event.clientX, event.clientY].every(Number.isFinite)) return
  const target = event.currentTarget as HTMLElement, start = { x: event.clientX, y: event.clientY },
    pointerId = event.pointerId, originX = position.value.x, originY = position.value.y, document = target.ownerDocument
  releaseDrag?.()
  if (!target.isConnected) return
  try { target.setPointerCapture(pointerId) } catch { return }
  event.preventDefault()
  const stop = () => releaseDrag?.()
  const move = (next: PointerEvent) => {
    if (next.pointerId !== pointerId) return
    if (!target.isConnected || !props.open || props.busy || composing.value || !props.request.current()
      || ![next.clientX, next.clientY].every(Number.isFinite)) { stop(); return }
    position.value = { x: originX + next.clientX - start.x, y: originY + next.clientY - start.y }
  }
  const end = (next: PointerEvent) => { if (next.pointerId === pointerId) { move(next); stop() } }
  const cancel = (next: PointerEvent) => { if (next.pointerId === pointerId) stop() }
  const visibility = () => { if (document.hidden) stop() }
  const key = (next: KeyboardEvent) => { if (next.key === 'Escape' && !next.isComposing) stop() }
  target.addEventListener('pointermove', move); target.addEventListener('pointerup', end)
  target.addEventListener('pointercancel', cancel); target.addEventListener('lostpointercapture', cancel)
  document.defaultView?.addEventListener('blur', stop); document.addEventListener('visibilitychange', visibility)
  document.addEventListener('keydown', key)
  releaseDrag = () => {
    releaseDrag = undefined; target.removeEventListener('pointermove', move)
    target.removeEventListener('pointerup', end); target.removeEventListener('pointercancel', cancel); target.removeEventListener('lostpointercapture', cancel)
    document.defaultView?.removeEventListener('blur', stop); document.removeEventListener('visibilitychange', visibility)
    document.removeEventListener('keydown', key)
    if (target.hasPointerCapture(pointerId)) target.releasePointerCapture(pointerId)
  }
}
// antdv-next 1.8.4 passes the original VNode directly to this render prop.
const renderDialog = (node: VNode) => h('div', { style: { transform: `translate(${position.value.x}px, ${position.value.y}px)` } }, [node])
watch([() => props.open, () => props.busy, composing], ([open, busy, ime]) => { if (!open || busy || ime) { releaseDrag?.(); stopPick() } }, { flush: 'sync' })
onScopeDispose(() => { releaseDrag?.(); stopPick() })
</script>

<template>
  <Modal :open="open" :width="400" :mask="false" :scroll-lock="false" :keyboard="!composing && !busy"
    :focusable="{ trap: false, focusTriggerAfterClose: false }" :modal-render="renderDialog"
    :closable="{ disabled: busy || composing, afterClose: () => emit('closed', request.id) }"
    :ok-text="t('sheet.pivot-table.confirm', '确定')" :cancel-text="t('sheet.pivot-table.cancel', '取消')"
    :ok-button-props="{ disabled }" :cancel-button-props="{ disabled: busy || composing }" :confirm-loading="busy" @ok="confirm" @cancel="cancel">
    <template #title><span class="sheet-pivot-table-insert-title" @pointerdown="startDrag">{{ t('sheet.pivot-table.insert-title', '插入数据透视表') }}</span></template>
    <Form layout="vertical" :model="draft" @submit.prevent="confirm">
      <FormItem :label="t('sheet.pivot-table.source-range', '数据源范围')" name="sourceReference" :html-for="fieldId + '-source'">
        <Input :id="fieldId + '-source'" ref="sourceInput" v-model:value="draft.sourceReference" :disabled="busy" :aria-label="t('sheet.pivot-table.source-range', '数据源范围')"
          @focus="beginPick('sourceReference')" @compositionstart="compositionStart" @compositionend="compositionEnd">
          <template #suffix><Button type="text" size="small" :disabled="busy || composing" :aria-pressed="picking === 'sourceReference'"
            :aria-label="t('sheet.pivot-table.source-range', '数据源范围')" @pointerdown.prevent @click="togglePick('sourceReference')"><Grid2X2 :size="16" /></Button></template>
        </Input>
      </FormItem>
      <FormItem :label="t('sheet.pivot-table.position', '透视表放置位置')" name="positionType">
        <RadioGroup v-model:value="draft.positionType" class="sheet-pivot-table-insert-position" :options="positionOptions" :disabled="busy || composing" />
      </FormItem>
      <FormItem v-if="draft.positionType === 'existing'" name="positionReference" :html-for="fieldId + '-position'">
        <Input :id="fieldId + '-position'" ref="positionInput" v-model:value="draft.positionReference" :disabled="busy" :aria-label="t('sheet.pivot-table.position', '透视表放置位置')"
          @focus="beginPick('positionReference')" @compositionstart="compositionStart" @compositionend="compositionEnd">
          <template #suffix><Button type="text" size="small" :disabled="busy || composing" :aria-pressed="picking === 'positionReference'"
            :aria-label="t('sheet.pivot-table.position', '透视表放置位置')" @pointerdown.prevent @click="togglePick('positionReference')"><Grid2X2 :size="16" /></Button></template>
        </Input>
      </FormItem>
      <Alert v-if="error || validation" type="error" :title="error || validation" show-icon />
    </Form>
  </Modal>
</template>

<style scoped>
.sheet-pivot-table-insert-title { display: block; cursor: move; touch-action: none; user-select: none; }
.sheet-pivot-table-insert-position { display: flex; flex-direction: column; gap: 12px; }
</style>
