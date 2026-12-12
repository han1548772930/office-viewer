<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Form, FormItem, Select, theme } from 'antdv-next'
import type { PdfAnnotationBounds } from '../../features/pdf/pdf-annotation-model.ts'
import { fitPdfImageCropRatio, movePdfImageCrop, PDF_FULL_IMAGE, PDF_IMAGE_CROP_RATIOS,
  type PdfImageCropHandle } from '../../features/pdf/pdf-image-crop.ts'

const props = defineProps<{
  initial: PdfAnnotationBounds
  aspect: number
  disabled: boolean
  load: (signal: AbortSignal) => Promise<Blob | undefined>
  apply: (crop: PdfAnnotationBounds | null) => boolean
}>()
const emit = defineEmits<{ close: [] }>()
const { token } = theme.useToken()
const canvas = ref<HTMLCanvasElement>()
const area = ref<HTMLElement>()
const status = ref<'loading' | 'ready' | 'unavailable'>('loading')
const failed = ref(false)
const crop = shallowRef<PdfAnnotationBounds>(props.initial)
const ratio = ref('free')
const ratios = [{ value: 'free', label: '自由裁剪' }, ...PDF_IMAGE_CROP_RATIOS.map(value => ({ value, label: value }))]
const corners = [
  { name: 'nw', label: '左上角', x: 0, y: 1 }, { name: 'ne', label: '右上角', x: 2, y: 1 },
  { name: 'sw', label: '左下角', x: 0, y: 3 }, { name: 'se', label: '右下角', x: 2, y: 3 },
] as const
const locked = computed(() => props.disabled || status.value !== 'ready')
const relativeRatio = computed(() => {
  if (ratio.value === 'free') return undefined
  const [w, h] = ratio.value.split(':')
  return Number(w) / Number(h) / props.aspect
})
const frame = computed(() => {
  const [x, y, r, b] = crop.value
  return { left: `${x * 100}%`, top: `${y * 100}%`, width: `${(r - x) * 100}%`, height: `${(b - y) * 100}%` }
})

watch([canvas, () => props.load, () => props.aspect], async ([surface, load, aspect], _, cleanup) => {
  if (!surface) return
  cancelDrag()
  failed.value = false
  ratio.value = 'free'
  crop.value = props.initial
  status.value = 'loading'
  const task = new AbortController()
  cleanup(() => { task.abort(); surface.width = surface.height = 0 })
  try {
    const blob = await load(task.signal)
    if (task.signal.aborted) return
    if (!blob || !Number.isFinite(aspect) || aspect <= 0) { status.value = 'unavailable'; return }
    const bitmap = await createImageBitmap(blob)
    try {
      if (task.signal.aborted) return
      const ctx = surface.getContext('2d')
      if (!ctx) { status.value = 'unavailable'; return }
      const width = Math.min(bitmap.width, 1024, 4096 * aspect)
      surface.width = Math.max(1, Math.round(width))
      surface.height = Math.max(1, Math.round(width / aspect))
      ctx.drawImage(bitmap, 0, 0, surface.width, surface.height)
      status.value = 'ready'
    } finally { bitmap.close() }
  } catch { if (!task.signal.aborted) status.value = 'unavailable' }
})

let drag: { pointer: number; x: number; y: number; before: PdfAnnotationBounds; handle: PdfImageCropHandle } | undefined
function finish(restore: boolean): void {
  if (!drag) return
  const { pointer, before } = drag
  drag = undefined
  if (restore) crop.value = before
  if (area.value?.hasPointerCapture(pointer)) area.value.releasePointerCapture(pointer)
}
function cancelDrag(): void { finish(true) }
function start(event: PointerEvent, handle: PdfImageCropHandle): void {
  if (drag || event.pointerType === 'touch' && !event.isPrimary) { cancelDrag(); return }
  if (locked.value || event.button !== 0 || !area.value) return
  area.value.setPointerCapture(event.pointerId)
  drag = { handle, pointer: event.pointerId, x: event.clientX, y: event.clientY, before: crop.value }
}
function move(event: PointerEvent): void {
  if (!drag || event.pointerId !== drag.pointer || locked.value) return
  const rect = area.value?.getBoundingClientRect()
  if (!rect?.width || !rect.height) { cancelDrag(); return }
  crop.value = movePdfImageCrop(drag.before, drag.handle, (event.clientX - drag.x) / rect.width,
    (event.clientY - drag.y) / rect.height, relativeRatio.value)
}
function end(event: PointerEvent, cancelled: boolean): void {
  if (drag?.pointer !== event.pointerId) return
  if (!cancelled) move(event)
  finish(cancelled || locked.value)
}
function adjust(event: KeyboardEvent, handle: PdfImageCropHandle): void {
  if (locked.value || drag || !['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(event.key)) return
  event.preventDefault()
  event.stopPropagation()
  const step = event.shiftKey ? .1 : .01
  crop.value = movePdfImageCrop(crop.value, handle, event.key === 'ArrowRight' ? step : event.key === 'ArrowLeft' ? -step : 0,
    event.key === 'ArrowDown' ? step : event.key === 'ArrowUp' ? -step : 0, relativeRatio.value)
}
function selectRatio(value: unknown): void {
  if (locked.value || !ratios.some(option => option.value === value)) return
  cancelDrag()
  ratio.value = String(value)
  if (relativeRatio.value) crop.value = fitPdfImageCropRatio(crop.value, relativeRatio.value)
}
function reset(): void { cancelDrag(); ratio.value = 'free'; crop.value = PDF_FULL_IMAGE; failed.value = false }
function accept(): void {
  if (locked.value || drag) return
  try {
    if (props.apply(crop.value.every((v, i) => v === PDF_FULL_IMAGE[i]) ? null : crop.value)) { emit('close'); return }
  } catch { /* Keep the user's crop available for retry. */ }
  failed.value = true
}
watch(locked, value => { if (value) cancelDrag() }, { flush: 'sync' })
onMounted(() => window.addEventListener('blur', cancelDrag))
onBeforeUnmount(() => { cancelDrag(); window.removeEventListener('blur', cancelDrag) })
</script>

<template>
  <Form class="pdf-image-crop" data-pdf-image-cropper="true" layout="vertical" @submit.prevent @keydown.esc.stop.prevent="emit('close')">
    <span>拖动四角调整裁剪范围，拖动选区移动裁剪框。</span>
    <FormItem label="裁剪比例"><Select :value="ratio" aria-label="裁剪比例" :options="ratios" :disabled="locked" @change="selectRatio" /></FormItem>
    <span v-if="status !== 'ready'" role="status">{{ status === 'loading' ? '正在加载原图…' : '无法读取原图，请返回图片属性调整裁剪。' }}</span>
    <div v-show="status === 'ready'" class="crop-padding">
      <div ref="area" class="crop-area" :style="{ aspectRatio: String(aspect), maxWidth: `${Math.min(420, 240 * aspect)}px` }"
        @pointermove="move" @pointerup="end($event, false)" @lostpointercapture="end($event, true)" @pointercancel="end($event, true)">
        <canvas ref="canvas" />
        <div class="crop-mask"><div :style="frame" /></div>
        <Button type="text" class="crop-move" data-crop-handle="move" aria-label="移动裁剪框" :disabled="locked" :style="frame"
          @pointerdown="start($event, 'move')" @keydown="adjust($event, 'move')" />
        <Button v-for="corner in corners" :key="corner.name" type="text" class="crop-corner" :aria-label="corner.label" :disabled="locked"
          :style="{ left: `${crop[corner.x] * 100}%`, top: `${crop[corner.y] * 100}%`, cursor: `${corner.name}-resize` }"
          :data-crop-handle="corner.name" @pointerdown="start($event, corner.name)" @keydown="adjust($event, corner.name)"><span /></Button>
      </div>
    </div>
    <div class="crop-actions">
      <Button type="primary" :disabled="locked" @click="accept">完成</Button>
      <Button @click="emit('close')">取消</Button>
      <Button :disabled="locked" @click="reset">重置</Button>
    </div>
    <Alert v-if="failed" type="error" message="图片裁剪未能提交，请重试。" />
  </Form>
</template>

<style scoped>
.pdf-image-crop { padding: 10px; display: flex; flex-direction: column; gap: 8px; overflow: auto; color: v-bind('token.colorText'); }
.crop-padding { padding: 22px; }
.crop-area { position: relative; margin: auto; touch-action: none; user-select: none; }
.crop-area canvas, .crop-mask { position: absolute; inset: 0; width: 100%; height: 100%; }
.crop-area canvas { background: v-bind('token.colorFillTertiary'); }
.crop-mask { overflow: hidden; pointer-events: none; }
.crop-mask div { position: absolute; box-shadow: 0 0 0 1000px v-bind('token.colorBgMask'); }
.crop-area .crop-move, .crop-area .crop-corner { position: absolute; background: transparent; min-width: 0; padding: 0; border-radius: 0; }
.crop-area .crop-move { border: 1px solid v-bind('token.colorPrimary'); cursor: move; }
.crop-area .crop-corner { width: 44px; height: 44px; transform: translate(-50%, -50%); border: none; }
.crop-corner span { width: 12px; height: 12px; border: 1px solid v-bind('token.colorPrimary'); background: v-bind('token.colorBgContainer'); }
.crop-actions { display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px; }
</style>
