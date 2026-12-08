<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, ref, shallowRef, useId, watch } from 'vue'
import { Alert, Button, Checkbox, ColorPicker, Form, FormItem, Input, Modal, Segmented, Select, Slider, Space, Tooltip, Upload, theme, type ColorValueType } from 'antdv-next'
import { Eraser, Redo2, Undo2, Upload as UploadIcon } from 'lucide-vue-next'
import { paintDocumentSignatureArtwork } from '../../platform/dom/document-signature-artwork.ts'
import { type DocumentSignatureArtwork, type DocumentSignatureStroke, validateDocumentSignatureArtwork } from '../../features/document/services/document-signature-artwork.ts'
import { decodeSheetImageSource, inspectSheetImageBytes } from '../../features/sheet-images/sheet-image-io.ts'
import { SHEET_IMAGE_MAX_FILE_BYTES } from '../../features/sheet-images/sheet-image-bytes.ts'
import { encodePdfSignatureArtwork, PDF_SIGNATURE_PREVIEW_HEIGHT, PDF_SIGNATURE_PREVIEW_WIDTH, type PdfSignatureImage } from './pdf-signature-artwork.ts'

const props = defineProps<{ open: boolean; busy: boolean; error: string; fonts?: readonly { value: string; label?: string }[] }>()
const emit = defineEmits<{ submit: [image: PdfSignatureImage]; close: []; closed: [] }>()
const modes = [{ value: 'type', label: '键入' }, { value: 'draw', label: '手写' }, { value: 'upload', label: '图片' }]
type Mode = 'type' | 'draw' | 'upload'
const { token } = theme.useToken()
const id = useId()
const mode = ref<Mode>('type')
const text = ref(''), font = ref('Arial'), color = ref('#111111'), bold = ref(false), italic = ref(true), width = ref(2)
const fonts = computed(() => Array.from(new Map([
  ...['Arial', 'Georgia', 'Times New Roman', 'Segoe Script'].map(value => ({ value, label: value })), ...(props.fonts ?? []),
].map(option => [option.value, { value: option.value, label: option.label || option.value }])).values()))
const canvas = ref<HTMLCanvasElement>()
const composing = ref(false)
const drawing = ref(false)
const strokes = ref<DocumentSignatureStroke[]>([])
const undone = ref<DocumentSignatureStroke[]>([])
const upload = shallowRef<PdfSignatureImage>()
const uploadedName = ref('')
const preparing = ref(false)
const error = ref('')
const working = computed(() => props.busy || preparing.value)
const artwork = computed<DocumentSignatureArtwork>(() => mode.value === 'draw' ? { kind: 'draw', strokes: strokes.value }
  : { kind: 'type', text: text.value, font: font.value, color: color.value, bold: bold.value, italic: italic.value })
const ready = computed(() => {
  if (mode.value === 'upload') return !!upload.value
  try { validateDocumentSignatureArtwork(artwork.value); return true } catch { return false }
})
let active: AbortController | undefined
let pointer: number | undefined
let points = 0
let preview: HTMLImageElement | undefined
let previewUrl: string | undefined
let frame: number | undefined

function paint(): void {
  const target = canvas.value
  if (!target || !props.open) return
  if (mode.value !== 'upload' && ready.value) {
    paintDocumentSignatureArtwork(target, artwork.value)
    return
  }
  target.width = PDF_SIGNATURE_PREVIEW_WIDTH
  target.height = PDF_SIGNATURE_PREVIEW_HEIGHT
  if (!preview || mode.value !== 'upload') return
  const scale = Math.min(target.width / preview.naturalWidth, target.height / preview.naturalHeight)
  const w = preview.naturalWidth * scale, h = preview.naturalHeight * scale
  target.getContext('2d')?.drawImage(preview, (target.width - w) / 2, (target.height - h) / 2, w, h)
}

function schedulePaint(): void {
  if (frame !== undefined || !props.open) return
  frame = requestAnimationFrame(() => {
    frame = undefined
    try { paint() } catch (reason) { error.value = reason instanceof Error ? reason.message : '无法预览签名。' }
  })
}

function endStroke(event?: PointerEvent, cancelled = false): void {
  if (pointer === undefined || event && event.pointerId !== pointer) return
  if (event && !cancelled) addPoint(event)
  const ending = pointer
  pointer = undefined
  drawing.value = false
  if (canvas.value?.hasPointerCapture(ending)) canvas.value.releasePointerCapture(ending)
  if (cancelled) points -= strokes.value.pop()?.points.length ?? 0
  else undone.value = []
  schedulePaint()
}

function addPoint(event: PointerEvent): void {
  const target = canvas.value, stroke = strokes.value.at(-1)
  if (!target || !stroke || points >= 16_384) return
  const rect = target.getBoundingClientRect()
  if (!rect.width || !rect.height) return
  const x = Math.max(0, Math.min(1, (event.clientX - rect.left) / rect.width))
  const y = Math.max(0, Math.min(1, (event.clientY - rect.top) / rect.height))
  const last = stroke.points.at(-1)
  if (last && Math.abs(last.x - x) + Math.abs(last.y - y) < .001) return
  stroke.points.push({ x, y })
  points++
}

function startStroke(event: PointerEvent): void {
  if (mode.value !== 'draw' || !props.open || working.value || pointer !== undefined || !event.isPrimary || event.button !== 0 || !canvas.value) return
  if (points >= 16_384 || strokes.value.length >= 512) { error.value = '签名笔画超过预算。'; return }
  event.preventDefault()
  pointer = event.pointerId
  canvas.value.setPointerCapture(pointer)
  drawing.value = true
  strokes.value.push({ color: color.value, width: width.value, points: [] })
  error.value = ''
  addPoint(event)
  schedulePaint()
}

function moveStroke(event: PointerEvent): void {
  if (pointer !== event.pointerId || working.value) return
  event.preventDefault()
  const samples = event.getCoalescedEvents?.()
  for (const sample of samples?.length ? samples : [event]) addPoint(sample)
  schedulePaint()
}

function undo(): void {
  const stroke = strokes.value.pop()
  if (!stroke) return
  points -= stroke.points.length
  undone.value.push(stroke)
  schedulePaint()
}

function redo(): void {
  const stroke = undone.value.pop()
  if (!stroke) return
  points += stroke.points.length
  strokes.value.push(stroke)
  schedulePaint()
}

function clearUpload(): void {
  if (preview) preview.src = ''
  if (previewUrl) URL.revokeObjectURL(previewUrl)
  preview = undefined
  previewUrl = undefined
  upload.value = undefined
  uploadedName.value = ''
}

function clear(): void {
  if (mode.value === 'upload') clearUpload()
  else if (mode.value === 'type') text.value = ''
  else { strokes.value = []; undone.value = []; points = 0 }
  error.value = ''
  schedulePaint()
}

function setColor(value: ColorValueType): void {
  if (typeof value === 'string') color.value = value
  else if (value && 'toHexString' in value) color.value = value.toHexString()
}

async function readUpload(file: File): Promise<void> {
  if (!props.open || working.value || mode.value !== 'upload') return
  if (!file.size || file.size > SHEET_IMAGE_MAX_FILE_BYTES) { error.value = '签名图片须非空且不超过 8 MiB。'; return }
  const execution = new AbortController()
  active = execution
  preparing.value = true
  error.value = ''
  let url: string | undefined
  let decoded: HTMLImageElement | undefined
  try {
    const image = inspectSheetImageBytes(new Uint8Array(await file.arrayBuffer()))
    execution.signal.throwIfAborted()
    if (image.mimeType !== 'image/png' && image.mimeType !== 'image/jpeg') throw new TypeError('请选择 PNG 或 JPEG 签名图片。')
    url = URL.createObjectURL(file)
    decoded = await decodeSheetImageSource(url, execution.signal)
    execution.signal.throwIfAborted()
    clearUpload()
    preview = decoded
    previewUrl = url
    url = undefined
    upload.value = { method: 'image', file, width: image.width, height: image.height }
    uploadedName.value = file.name
    schedulePaint()
  } catch (reason) {
    if (active === execution) error.value = reason instanceof Error ? reason.message : '无法读取签名图片。'
  } finally {
    if (url) URL.revokeObjectURL(url)
    if (decoded && decoded !== preview) decoded.src = ''
    if (active === execution) { active = undefined; preparing.value = false }
  }
}

function chooseUpload(file: File): false { void readUpload(file); return false }

async function confirm(): Promise<void> {
  if (!props.open || working.value || composing.value || drawing.value || !ready.value) return
  if (mode.value === 'upload') { if (upload.value) emit('submit', upload.value); return }
  const owner = canvas.value?.ownerDocument
  if (!owner) return
  const execution = new AbortController()
  active = execution
  preparing.value = true
  error.value = ''
  try {
    const result = await encodePdfSignatureArtwork(owner, artwork.value, execution.signal)
    if (active === execution && props.open) emit('submit', result)
  } catch (reason) {
    if (active === execution) error.value = reason instanceof Error ? reason.message : '无法生成签名。'
  } finally { if (active === execution) { active = undefined; preparing.value = false } }
}

function reset(): void {
  const pending = active
  active = undefined
  pending?.abort()
  preparing.value = false
  endStroke(undefined, true)
  if (frame !== undefined) cancelAnimationFrame(frame)
  frame = undefined
  if (canvas.value) { canvas.value.width = 0; canvas.value.height = 0 }
  clearUpload()
  mode.value = 'type'
  text.value = ''
  strokes.value = []; undone.value = []; points = 0
  font.value = 'Arial'; color.value = '#111111'; bold.value = false; italic.value = true; width.value = 2
  error.value = ''
  composing.value = false
}

watch(() => props.open, open => { reset(); if (open) void nextTick(schedulePaint) })
watch([canvas, mode, text, font, color, bold, italic], () => {
  endStroke(undefined, true)
  schedulePaint()
})
onBeforeUnmount(reset)
</script>

<template>
  <Modal :open="open" title="插入签名" width="min(610px, calc(100vw - 24px))" :focusable="{ focusTriggerAfterClose: false }"
    :closable="{ afterClose: () => emit('closed'), disabled: composing }" :keyboard="!composing" :mask="{ closable: false }"
    :ok-button-props="{ loading: working, disabled: composing || drawing || !ready }" :cancel-button-props="{ disabled: composing }"
    ok-text="应用签名" :cancel-text="working ? '取消处理' : '取消'" destroy-on-hidden
    @ok="confirm" @cancel="() => { if (!composing) emit('close') }">
    <!-- ONLYOFFICE web-apps f79972a4 common/main/lib/view/PdfSignDialog.js represents three visual signature input modes. -->
    <Form v-if="open" layout="vertical" :disabled="working" @finish="confirm" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem label="签名方式"><Segmented v-model:value="mode" :options="modes" :disabled="working || composing || drawing" block aria-label="签名方式" /></FormItem>
      <template v-if="mode === 'type'">
        <FormItem label="签名文字" :html-for="`${id}-name`"><Input :id="`${id}-name`" v-model:value="text" :maxlength="256" @press-enter="confirm" /></FormItem>
        <FormItem label="字体" :html-for="`${id}-font`"><Select :id="`${id}-font`" v-model:value="font" :options="fonts" show-search :virtual="fonts.length > 32" /></FormItem>
        <FormItem label="字形"><Space><Checkbox v-model:checked="bold">加粗</Checkbox><Checkbox v-model:checked="italic">斜体</Checkbox></Space></FormItem>
      </template>
      <FormItem v-if="mode !== 'upload'" label="颜色"><ColorPicker :value="color" :disabled="working || drawing" aria-label="签名颜色" disabled-alpha @change="setColor" /></FormItem>
      <FormItem v-if="mode === 'draw'" label="笔画粗细"><Slider v-model:value="width" :disabled="working || drawing" :min=".5" :max="12" :step=".5" aria-label="签名笔画粗细" /></FormItem>
      <FormItem v-if="mode === 'upload'" label="签名图片">
        <Space wrap>
          <Upload accept=".png,.jpg,.jpeg,image/png,image/jpeg" :show-upload-list="false" :before-upload="chooseUpload" :disabled="working">
            <Button :disabled="working"><template #icon><UploadIcon :size="16" /></template>选择签名图片</Button>
          </Upload>
          <span v-if="uploadedName" class="pdf-signature-file">{{ uploadedName }}</span>
        </Space>
      </FormItem>
      <FormItem label="签名预览">
        <canvas ref="canvas" class="pdf-signature-canvas" :class="{ 'is-drawing': mode === 'draw' }" role="img"
          :aria-label="mode === 'draw' ? '手写签名画布' : '签名预览'" @pointerdown="startStroke" @pointermove="moveStroke"
          @pointerup="endStroke($event)" @pointercancel="endStroke($event, true)" @lostpointercapture="endStroke($event, true)" />
      </FormItem>
      <Space>
        <Tooltip v-if="mode === 'draw'" title="撤销笔画"><Button type="text" aria-label="撤销笔画" :disabled="working || drawing || !strokes.length" @click="undo"><template #icon><Undo2 :size="16" /></template></Button></Tooltip>
        <Tooltip v-if="mode === 'draw'" title="重做笔画"><Button type="text" aria-label="重做笔画" :disabled="working || drawing || !undone.length" @click="redo"><template #icon><Redo2 :size="16" /></template></Button></Tooltip>
        <Tooltip title="清空签名"><Button type="text" aria-label="清空签名" :disabled="working || drawing || composing" @click="clear"><template #icon><Eraser :size="16" /></template></Button></Tooltip>
      </Space>
      <Alert v-if="error || props.error" type="error" :title="error || props.error" show-icon />
    </Form>
  </Modal>
</template>

<style scoped>
.pdf-signature-canvas { display: block; width: 100%; height: auto; aspect-ratio: 10 / 3; border: 1px solid v-bind('token.colorBorder'); background: white; }
.pdf-signature-canvas.is-drawing { cursor: crosshair; touch-action: none; }
.pdf-signature-file { overflow-wrap: anywhere; }
</style>
