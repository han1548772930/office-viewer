<script setup lang="ts">
import { computed, inject, onBeforeUnmount, ref, watch } from 'vue'
import { Input, Select, Slider } from 'antdv-next'
import { parseSheetImageTransparency, SHEET_IMAGE_TRANSPARENCIES, sheetImageTransparency,
  sheetImageTransparencyQueue, stepSheetImageTransparency } from '../../features/sheet-images/sheet-image-transparency.ts'
import { SheetImageOpacityKey } from './sheet-image-opacity-key.ts'
import type { SheetImageEditorRequest } from './use-sheet-images.ts'
import { useSheetMenuComposition } from './use-sheet-menu-composition.ts'

const props = defineProps<{ request: SheetImageEditorRequest; opacity: number; disabled: boolean }>()
const emit = defineEmits<{ change: [opacity: number]; complete: [opacity: number] }>()
const preview = inject(SheetImageOpacityKey, undefined), composition = useSheetMenuComposition()
const queue = sheetImageTransparencyQueue(opacity => preview?.preview(props.request, opacity))
const presets = SHEET_IMAGE_TRANSPARENCIES.map(value => ({ label: `${value}%`, value }))
const percentage = computed(() => sheetImageTransparency(props.opacity / 100))
const input = ref<string>()
watch(() => props.request, () => { queue.clear(); composition.reset(); input.value = undefined }, { flush: 'sync' })
watch(() => props.disabled, disabled => { if (disabled) queue.clear() }, { flush: 'sync' })
onBeforeUnmount(queue.clear)
function change(value: unknown, dragging = false) {
  if (props.disabled || typeof value !== 'number' || !Number.isFinite(value)) return
  input.value = undefined
  emit('change', 100 - value)
  if (dragging) queue.drag(value)
  else { queue.flush(value); emit('complete', (100 - value) / 100) }
}
function cancelDrag() {
  queue.clear()
  const image = props.request.image
  if ('anchor' in image) {
    emit('change', image.opacity * 100)
    preview?.preview(props.request, image.opacity)
  }
}
function keydown(event: KeyboardEvent) {
  const next = stepSheetImageTransparency(percentage.value, event.key)
  if (next === undefined || composition.blocked(event)) return
  event.stopPropagation(); event.preventDefault(); change(next)
}
function commit() {
  if (input.value === undefined || composition.blocked()) return
  const raw = input.value, next = parseSheetImageTransparency(raw)
  input.value = undefined
  // Merely visiting the rounded field must not quantize a fractional opacity.
  if (next !== undefined && raw !== String(percentage.value)) change(next)
}
function enter(event: KeyboardEvent) {
  event.stopPropagation()
  if (composition.blocked(event)) return
  event.preventDefault(); commit(); (event.target as HTMLInputElement).blur()
}
</script>
<template>
  <div class="sheet-image-transparency">
    <div @keydown.capture="keydown" @pointercancel="cancelDrag">
      <Slider :value="percentage" :disabled="disabled" :min="0" :max="100" :step="1" aria-label-for-handle="图片透明度"
        @change="change($event, true)" @change-complete="change($event)" />
    </div>
    <Input :value="input ?? `${percentage}%`" :disabled="disabled" aria-label="图片透明度百分比"
      @focus="input = String(percentage)" @update:value="input = String($event)" @blur="commit" @keydown.enter="enter"
      @compositionstart="composition.start" @compositionend="composition.end" />
    <Select :value="percentage" :options="presets" aria-label="图片透明度预设" :disabled="disabled" @change="change($event)">
      <template #labelRender>{{ percentage }}%</template>
    </Select>
  </div>
</template>
<style scoped>
.sheet-image-transparency { display: grid; grid-template-columns: minmax(0, 1fr) 68px 68px; align-items: center; gap: 8px; }
</style>
