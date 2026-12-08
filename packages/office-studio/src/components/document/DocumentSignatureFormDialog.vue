<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Checkbox, ColorPicker, Form, FormItem, Input, Modal, Select, Slider, Space, Upload, theme } from 'antdv-next'
import type { ColorValueType } from 'antdv-next'
import type { DocumentImage } from '../../features/document/model/document-model'
import { documentImageFromResource, prepareDocumentImageSource } from '../../api/document-images'
import { documentSignatureArtworkImage, paintDocumentSignatureArtwork } from '../../platform/dom/document-signature-artwork'
import { validateDocumentSignatureArtwork, type DocumentSignatureArtwork, type DocumentSignatureStroke } from '../../features/document/services/document-signature-artwork'
import type { DocumentSignatureLibraryStore } from '../../features/document/stores/document-signature-library-store'
import { removeDocumentSignatureImageBackground } from '../../platform/dom/document-signature-image'

const props = defineProps<{ open: boolean; disabled?: boolean; canClear?: boolean; error?: string
  computeClientFactory?: Parameters<typeof removeDocumentSignatureImageBackground>[2]['computeClientFactory']
  fonts?: Array<string | { value: string; label?: string }>; isCurrent(): boolean
  library: DocumentSignatureLibraryStore; userId: string
  apply(image: DocumentImage | undefined): boolean; afterClose(): void }>()
const emit = defineEmits<{ 'update:open': [value: boolean] }>()
const { token } = theme.useToken()
const mode = ref<'type' | 'draw' | 'upload'>('type'), text = ref(''), font = ref('Arial'), color = ref('#111111')
const bold = ref(false), italic = ref(false), width = ref(2), canvas = ref<HTMLCanvasElement>(), composing = ref(false)
const strokes = ref<DocumentSignatureStroke[]>([]), undone = ref<DocumentSignatureStroke[]>([]), drawing = ref(false)
const asset = shallowRef<DocumentImage>(), busy = ref(false), error = ref('')
const saveSignature = ref(false), libraryError = ref('')
const removeWhite = ref(false), uploadedAsset = shallowRef<DocumentImage>()
const savedImages = computed(() => props.library.images(props.userId))
let pointer: number | undefined, points = 0, pending: AbortController | undefined, preview: HTMLImageElement | undefined, uploadedPreview: HTMLImageElement | undefined, generation = 0
const unavailable = computed(() => !!props.disabled || busy.value)
const fonts = computed(() => (props.fonts?.length ? props.fonts : ['Arial', 'Times New Roman', 'Georgia', 'cursive']).map(value => typeof value === 'string' ? { value, label: value } : value))
const form = computed(() => ({ mode: mode.value, text: text.value, font: font.value, color: color.value, width: width.value }))
const artwork = (): DocumentSignatureArtwork => mode.value === 'draw' ? { kind: 'draw', strokes: strokes.value }
  : { kind: 'type', text: text.value, font: font.value, color: color.value, bold: bold.value, italic: italic.value }
const ready = computed(() => { try { if (mode.value === 'upload') return !!asset.value; validateDocumentSignatureArtwork(artwork()); return true } catch { return false } })
function paint() {
  const target = canvas.value
  if (!target) return
  target.width = 1200; target.height = 360
  try {
    if (mode.value === 'upload') {
      if (!preview) return
      const scale = Math.min(target.width / preview.naturalWidth, target.height / preview.naturalHeight)
      const w = preview.naturalWidth * scale, h = preview.naturalHeight * scale
      target.getContext('2d')?.drawImage(preview, (target.width - w) / 2, (target.height - h) / 2, w, h)
    } else if (ready.value) paintDocumentSignatureArtwork(target, artwork())
  } catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
}
function endStroke(event?: PointerEvent) {
  if (event && event.pointerId !== pointer) return
  const id = pointer; pointer = undefined; drawing.value = false
  if (id !== undefined && canvas.value?.hasPointerCapture(id)) canvas.value.releasePointerCapture(id)
}
function addPoint(event: PointerEvent) {
  const target = canvas.value, stroke = strokes.value.at(-1)
  if (!target || !stroke) return
  if (points >= 16384) { error.value = '签名笔画超过点数预算。'; endStroke(); return }
  const rect = target.getBoundingClientRect()
  if (!rect.width || !rect.height) return
  const point = { x: Math.max(0, Math.min(1, (event.clientX - rect.left) / rect.width)), y: Math.max(0, Math.min(1, (event.clientY - rect.top) / rect.height)) }
  const last = stroke.points.at(-1)
  if (last && Math.abs(last.x - point.x) + Math.abs(last.y - point.y) < 0.001) return
  stroke.points.push(point); points++
}
function startStroke(event: PointerEvent) {
  if (mode.value !== 'draw' || unavailable.value || pointer !== undefined || event.button !== 0 || !props.isCurrent()) return
  if (strokes.value.length >= 512 || points >= 16384) { error.value = '签名笔画超过预算。'; return }
  event.preventDefault(); pointer = event.pointerId; canvas.value?.setPointerCapture(pointer)
  strokes.value.push({ points: [], color: color.value, width: width.value }); undone.value = []; drawing.value = true
  addPoint(event); paint()
}
function moveStroke(event: PointerEvent) {
  if (pointer !== event.pointerId || !drawing.value || unavailable.value) return
  event.preventDefault()
  const samples = event.getCoalescedEvents?.()
  for (const sample of samples?.length ? samples : [event]) addPoint(sample)
  paint()
}
function undo() { endStroke(); const stroke = strokes.value.pop(); if (stroke) { points -= stroke.points.length; undone.value.push(stroke); paint() } }
function redo() { endStroke(); const stroke = undone.value.pop(); if (stroke) { points += stroke.points.length; strokes.value.push(stroke); paint() } }
function releaseUpload() {
  if (preview) preview.src = ''; if (uploadedPreview) uploadedPreview.src = ''
  preview = uploadedPreview = undefined; uploadedAsset.value = asset.value = undefined; removeWhite.value = false
}
function clearDraft() { endStroke(); text.value = ''; strokes.value = []; undone.value = []; points = 0; releaseUpload(); paint() }
function setColor(value: ColorValueType) {
  if (typeof value === 'string') color.value = value
  else if (value && 'toHexString' in value) color.value = value.toHexString()
}
async function readImage(file: File | DocumentImage) {
  if (unavailable.value || !props.isCurrent()) return
  const version = ++generation, active = new AbortController(); pending?.abort(); pending = active; busy.value = true; error.value = ''
  const current = () => !active.signal.aborted && version === generation && props.open && props.isCurrent()
  let decoded: HTMLImageElement | undefined
  try {
    const saved = !(file instanceof File), resource = await prepareDocumentImageSource(saved ? file.src : file, active.signal, current)
    const image = decoded = new Image(); image.src = resource.source
    await image.decode()
    if (!current()) { image.src = ''; return }
    releaseUpload()
    uploadedPreview = preview = image; uploadedAsset.value = asset.value = documentImageFromResource(resource, { alt: saved ? file.alt : file.name,
      width: saved ? file.width : Math.min(300, resource.width), ...(saved ? { height: file.height } : {}) }); paint()
  } catch (reason) { if (current()) error.value = reason instanceof Error ? reason.message : String(reason) }
  finally { if (decoded && decoded !== preview) decoded.src = ''; if (pending === active) { pending = undefined; busy.value = false } }
}
function beforeUpload(file: File): false { void readImage(file); return false }
async function changeBackground(enabled: boolean) {
  if (unavailable.value || composing.value || !uploadedPreview || !uploadedAsset.value || !props.isCurrent()) return
  removeWhite.value = enabled
  if (!enabled) {
    if (preview && preview !== uploadedPreview) preview.src = ''
    preview = uploadedPreview; asset.value = uploadedAsset.value; paint(); return
  }
  const version = ++generation, active = new AbortController(), original = uploadedAsset.value, source = uploadedPreview
  pending?.abort(); pending = active; busy.value = true; error.value = ''
  const current = () => !active.signal.aborted && version === generation && props.open && props.isCurrent() && original === uploadedAsset.value
  let decoded: HTMLImageElement | undefined
  try {
    const value = await removeDocumentSignatureImageBackground(source, original, { computeClientFactory: props.computeClientFactory, signal: active.signal, isCurrent: current })
    const image = decoded = new Image(); image.src = value.src; await image.decode()
    if (!current()) return
    if (preview && preview !== source) preview.src = ''
    preview = image; asset.value = value; paint()
  } catch (reason) {
    if (current()) { error.value = reason instanceof Error ? reason.message : String(reason); removeWhite.value = false; asset.value = original; preview = source; paint() }
  } finally { if (decoded && decoded !== preview) decoded.src = ''; if (pending === active) { pending = undefined; busy.value = false } }
}
function refreshLibrary() {
  libraryError.value = ''
  try { props.library.read(props.userId) } catch (reason) { libraryError.value = reason instanceof Error ? reason.message : String(reason) }
}
function chooseSaved(image: DocumentImage) {
  if (unavailable.value || composing.value || !props.isCurrent()) return
  endStroke(); mode.value = 'upload'; saveSignature.value = false; void readImage(image)
}
function removeSaved(image: DocumentImage) {
  if (unavailable.value || composing.value || !props.isCurrent()) return
  try { props.library.remove(props.userId, image.src); libraryError.value = '' }
  catch (reason) { libraryError.value = reason instanceof Error ? reason.message : String(reason) }
}
function apply(clear = false) {
  if (unavailable.value || composing.value || drawing.value || !props.isCurrent() || (!clear && !ready.value)) return
  error.value = ''
  try {
    const image = clear ? undefined : mode.value === 'upload' ? asset.value! : documentSignatureArtworkImage(artwork())
    if (image && saveSignature.value) props.library.save(props.userId, image)
    if (props.apply(image)) emit('update:open', false)
  } catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
}
function cancelTasks() {
  generation++; pending?.abort()
  if (pending && removeWhite.value) { removeWhite.value = false; asset.value = uploadedAsset.value; preview = uploadedPreview }
  pending = undefined; busy.value = false; endStroke()
}
watch(() => [props.open, props.userId] as const, ([open]) => { cancelTasks(); clearDraft(); composing.value = false; if (open) {
  error.value = ''; mode.value = 'type'; saveSignature.value = false; refreshLibrary(); void nextTick(paint)
} }, { immediate: true })
watch([mode, text, font, color, bold, italic], () => { endStroke(); void nextTick(paint) })
watch(() => props.disabled, disabled => { if (disabled) cancelTasks() })
onBeforeUnmount(() => { cancelTasks(); releaseUpload(); if (canvas.value) { canvas.value.width = 0; canvas.value.height = 0 } })
</script>

<template>
  <Modal :open="open" title="填写签名" :width="660" destroy-on-hidden :focus-trigger-after-close="false"
    :keyboard="!composing" :closable="{ afterClose: afterClose, disabled: composing }" :mask="{ closable: !composing }" @cancel="!composing && emit('update:open', false)">
    <Form layout="vertical" :model="form" :disabled="unavailable" @submit.prevent @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem v-if="savedImages.length" label="保存的签名"><Space wrap align="start">
        <Space v-for="(image, index) in savedImages" :key="index" orientation="vertical">
          <Button class="saved-signature" :disabled="unavailable || composing" :aria-label="`使用签名 ${index + 1}`" @click="chooseSaved(image)"><img :src="image.src" alt="" /></Button>
          <Button size="small" :disabled="unavailable || composing" :aria-label="`删除签名 ${index + 1}`" @click="removeSaved(image)">删除</Button>
        </Space>
      </Space></FormItem>
      <FormItem label="签名方式" name="mode"><Select v-model:value="mode" :options="[{ value: 'type', label: '键入' }, { value: 'draw', label: '手写' }, { value: 'upload', label: '图片' }]" /></FormItem>
      <template v-if="mode === 'type'">
        <FormItem label="签名文字" name="text"><Input v-model:value="text" :maxlength="256" aria-label="签名文字" /></FormItem>
        <FormItem label="字体" name="font"><Select v-model:value="font" :options="fonts" show-search /></FormItem>
        <FormItem label="文字样式"><Space><Checkbox v-model:checked="bold">加粗</Checkbox><Checkbox v-model:checked="italic">斜体</Checkbox></Space></FormItem>
      </template>
      <FormItem v-if="mode !== 'upload'" label="颜色" name="color"><ColorPicker :value="color" disabled-alpha @change="setColor" /></FormItem>
      <FormItem v-if="mode === 'draw'" label="笔画粗细" name="width"><Slider v-model:value="width" :min="0.5" :max="12" :step="0.5" /></FormItem>
      <FormItem v-if="mode === 'upload'" label="签名图片"><Upload accept="image/png,image/jpeg,image/gif,image/webp,image/bmp" :show-upload-list="false" :before-upload="beforeUpload" :disabled="unavailable">
        <Button :disabled="unavailable" :loading="busy">选择图片</Button>
      </Upload></FormItem>
      <FormItem v-if="mode === 'upload'" label="图片处理"><Checkbox :checked="removeWhite" :disabled="unavailable || composing || !uploadedAsset" @update:checked="changeBackground">移除白色背景</Checkbox></FormItem>
      <FormItem label="签名预览"><canvas ref="canvas" class="signature-canvas" :style="{ borderColor: token.colorBorder }" role="img" :aria-label="mode === 'draw' ? '手写签名画布；也可使用键入方式' : '签名预览'"
        @pointerdown="startStroke" @pointermove="moveStroke" @pointerup="endStroke" @pointercancel="endStroke" @lostpointercapture="endStroke" /></FormItem>
      <Space><Button v-if="mode === 'draw'" :disabled="!strokes.length || unavailable" @click="undo">撤销笔画</Button><Button v-if="mode === 'draw'" :disabled="!undone.length || unavailable" @click="redo">重做笔画</Button>
        <Button :disabled="unavailable || composing" @click="clearDraft">清空预览</Button></Space>
      <FormItem label="签名保存"><Checkbox v-model:checked="saveSignature">保存签名供以后使用</Checkbox></FormItem>
    </Form>
    <Alert v-if="libraryError" type="warning" show-icon :message="libraryError" role="status" />
    <Alert v-if="error || props.error" type="error" show-icon :message="error || props.error" role="alert" />
    <template #footer><Button v-if="canClear" :disabled="unavailable || composing" @click="apply(true)">清除已填签名</Button>
      <Button :disabled="composing" @click="emit('update:open', false)">取消</Button>
      <Button type="primary" :disabled="unavailable || composing || drawing || !ready" @click="apply()">应用签名</Button></template>
  </Modal>
</template>

<style scoped>
.signature-canvas { display: block; width: 100%; height: auto; aspect-ratio: 10 / 3; border: 1px solid; background: white; touch-action: none; }
.saved-signature { width: 160px; height: 56px; }
.saved-signature img { max-width: 140px; max-height: 42px; object-fit: contain; background: white; }
</style>
