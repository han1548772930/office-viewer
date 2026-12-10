<script setup lang="ts">
import { computed, onBeforeUnmount, ref, watch, watchPostEffect } from 'vue'
import { Button, Slider, Tooltip } from 'antdv-next'
import { zoomPercentToPosition, zoomPositionToPercent } from '../domain/zoom-slider.ts'
import { handleZoomSliderKey } from '../platform/dom/zoom-slider-key.ts'

const props = withDefaults(defineProps<{ getOwner: () => unknown; value: number; label: string; disabled?: boolean; min?: number; max?: number; resetLabel?: string; resetAriaLabel?: string }>(), { min: 10, max: 400, resetLabel: '重置缩放 (100%)' })
const emit = defineEmits<{ change: [percent: number] }>()
const preview = ref<number>()
const root = ref<HTMLElement>()
const position = computed(() => zoomPercentToPosition(preview.value ?? props.value, props.min, props.max))
let gesture: { owner: unknown; pointerId: number; last: number; dispose: () => void } | undefined
let pending: number | undefined
let timer: ReturnType<typeof setTimeout> | undefined

function cancel(): void {
  clearTimeout(timer); timer = undefined
  pending = undefined
  const previous = gesture
  gesture = undefined
  previous?.dispose()
  preview.value = undefined
}
watch([() => props.getOwner(), () => props.disabled, () => props.min, () => props.max], cancel, { flush: 'sync' })
onBeforeUnmount(cancel)
watchPostEffect(() => {
  // Ant owns the handle; expose the document percentage instead of the internal
  // piecewise rail coordinate to assistive technology.
  const handle = root.value?.querySelector<HTMLElement>('[role="slider"]')
  if (!handle) return
  handle.setAttribute('aria-valuemin', String(props.min))
  handle.setAttribute('aria-valuemax', String(props.max))
  handle.setAttribute('aria-valuenow', String(preview.value ?? props.value))
  handle.setAttribute('aria-valuetext', `${preview.value ?? props.value}%`)
})

function flush(): void {
  clearTimeout(timer); timer = undefined
  const value = pending, current = gesture
  pending = undefined
  if (!current || props.disabled || current.owner !== props.getOwner()) { cancel(); return }
  if (value !== undefined && value !== current.last) {
    current.last = value
    emit('change', value)
  }
}
function finish(): void { flush(); cancel() }
function begin(event: PointerEvent): void {
  const target = event.target as Element | null
  if (props.disabled || event.button !== 0 || event.isPrimary === false || gesture
    || target?.closest('[data-u-comp="zoom-reset"]')) return
  const document = target?.ownerDocument, window = document?.defaultView
  if (!document || !window) return
  const up = (event: PointerEvent) => { if (event.pointerId === gesture?.pointerId) finish() }
  const abortPointer = (event: PointerEvent) => { if (event.pointerId === gesture?.pointerId) cancel() }
  const hidden = () => { if (document.hidden) cancel() }
  const escape = (event: KeyboardEvent) => { if (event.key === 'Escape' && !event.isComposing) cancel() }
  // Univer Slider.tsx onPointerOut: leaving the window (relatedTarget === null) commits like pointerup.
  const out = (event: PointerEvent) => { if (event.pointerId === gesture?.pointerId && event.relatedTarget === null) finish() }
  window.addEventListener('pointerup', up)
  window.addEventListener('pointerout', out)
  window.addEventListener('pointercancel', abortPointer)
  window.addEventListener('blur', cancel)
  window.addEventListener('keydown', escape, true)
  document.addEventListener('visibilitychange', hidden)
  gesture = { owner: props.getOwner(), pointerId: event.pointerId, last: props.value, dispose: () => {
    window.removeEventListener('pointerup', up)
    window.removeEventListener('pointerout', out)
    window.removeEventListener('pointercancel', abortPointer)
    window.removeEventListener('blur', cancel)
    window.removeEventListener('keydown', escape, true)
    document.removeEventListener('visibilitychange', hidden)
  } }
}
function change(value: number | number[]): void {
  if (props.disabled || typeof value !== 'number' || !gesture) return
  const percent = zoomPositionToPercent(value, props.min, props.max)
  if (gesture.owner !== props.getOwner()) { cancel(); return }
  preview.value = pending = percent
  // Univer coalesces drag commits every 50 ms, then flushes the final sample.
  if (timer === undefined) timer = setTimeout(flush, 50)
}
function key(event: KeyboardEvent): void {
  handleZoomSliderKey(event, props.value, props.disabled, value => {
    cancel()
    emit('change', value)
  }, props.min, props.max)
}
function reset(): void { cancel(); if (!props.disabled) emit('change', 100) }
function text(value?: number): string { return `${zoomPositionToPercent(value ?? position.value, props.min, props.max)}%` }
</script>

<template>
  <div ref="root" class="workbench-zoom-slider" @pointerdown.capture="begin" @keydown.capture="key">
    <Slider :min="0" :max="100" :step="0.01" :value="position" :disabled="disabled" :keyboard="false"
      :aria-label-for-handle="label" :aria-value-text-formatter-for-handle="text" :tooltip="{ formatter: text }"
      @change="change" @change-complete="finish" />
    <Tooltip :title="resetLabel">
      <Button type="text" size="small" class="zoom-reset" data-u-comp="zoom-reset" :aria-label="resetAriaLabel ?? label + '重置为 100%'"
        :disabled="disabled" @pointerdown.stop @click="reset"><span class="zoom-reset-mark" aria-hidden="true" /></Button>
    </Tooltip>
  </div>
</template>

<style scoped>
.workbench-zoom-slider { position: relative; display: inline-flex; align-items: center; height: 24px; min-width: 0; }
.workbench-zoom-slider :deep(.ant-slider) { width: 100%; margin-inline: 6px; }
.workbench-zoom-slider :deep(.ant-slider-handle) { z-index: 3; }
.workbench-zoom-slider .zoom-reset { position: absolute; z-index: 1; left: 50%; top: 50%; transform: translate(-50%, -50%); display: grid; place-items: center; width: 24px; height: 24px; padding: 0; }
.zoom-reset-mark { width: 3px; height: 12px; border-radius: 2px; background: currentColor; }
</style>
