<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Alert, Button, Checkbox, Form, FormItem, Input, InputNumber, Modal, RadioGroup, Select, Upload, type UploadFile } from 'antdv-next'
import { ArrowDown, ArrowDownToLine, ArrowUp, ArrowUpToLine, ImagePlus } from 'lucide-vue-next'
import type { SheetImagePanelSelectionChanges } from '../../features/sheet-images/sheet-image-panel-selection.ts'
import type { SheetImageEditorRequest } from './use-sheet-images.ts'
import type { SheetImageCommandInput } from '../../features/sheet-images/sheet-image-commands.ts'
import { applySheetImageEditorCropRatio, createSheetImageEditorDraft, sheetImagePatchFromDraft, sheetImageTransformFromDraft, rebaseSheetImageTransform, sheetImageHasPendingCrop, type SheetImageEditorDraft } from '../../features/sheet-images/sheet-image-editor-state.ts'
import { changeSheetImageDimension, changeSheetImageCoordinate, sheetImageDraftPosition, SHEET_IMAGE_FIELD_LIMITS as limits } from '../../features/sheet-images/sheet-image-transform-fields.ts'
import { SHEET_IMAGE_ACCEPT } from '../../features/sheet-images/sheet-image-model.ts'
import { SHEET_IMAGE_CROP_PRESETS, type SheetImageCropType } from '../../features/sheet-images/sheet-image-crop.ts'
import { SHEET_IMAGE_ALIGN_PRESETS, type SheetImageAlignType } from '../../features/sheet-images/sheet-image-selection.ts'
import SheetImageTransparency from './SheetImageTransparency.vue'
import { useSheetMenuComposition } from './use-sheet-menu-composition.ts'
import SheetImagePreview from './SheetImagePreview.vue'
const props = defineProps<{ request: SheetImageEditorRequest | null; busy: boolean; error: string }>()
const emit = defineEmits<{ confirm: [patch: SheetImageCommandInput['patch'], files: File[], alignType?: SheetImageAlignType]; cancel: []; closed: [] }>()
const draft = ref<SheetImageEditorDraft>(), fileList = ref<UploadFile[]>([]), draftError = ref('')
const composition = useSheetMenuComposition()
const cropPreset = ref<SheetImageCropType>('0')
const anchorOptions = [
  { value: '1', label: '与单元格一起移动和调整大小' },
  { value: '0', label: '移动但不调整大小与单元格' },
  { value: '2', label: '不要移动或调整大小与单元格' },
]
const arrangeOptions = [
  { value: 0, label: '上移一层', icon: ArrowUp }, { value: 1, label: '下移一层', icon: ArrowDown },
  { value: 2, label: '置于顶层', icon: ArrowUpToLine }, { value: 3, label: '置于底层', icon: ArrowDownToLine },
] as const
const alignOptions = [
  { value: '0', label: '选择对齐方式' },
  { label: '水平对齐', options: SHEET_IMAGE_ALIGN_PRESETS.slice(0, 3) },
  { label: '垂直对齐', options: SHEET_IMAGE_ALIGN_PRESETS.slice(3, 6) },
  { label: '分布', options: SHEET_IMAGE_ALIGN_PRESETS.slice(6) },
]
const alignType = ref<SheetImageAlignType>('0')
const anchorChanged = ref(false)
let cropFramePending = false
const files = computed(() => fileList.value.flatMap(item => item instanceof File ? [item] : item.originFileObj ? [item.originFileObj] : []))
watch(() => props.request, request => {
  composition.reset(); cropFramePending = false; anchorChanged.value = false; alignType.value = '0'
  draft.value = request ? createSheetImageEditorDraft(request.image, request.row, request.column, request.axes) : undefined
  fileList.value = []; draftError.value = ''; cropPreset.value = '0'
}, { immediate: true, flush: 'sync' })
function coordinate(axis: 'left' | 'top' | 'rotation', value: unknown) {
  if (!draft.value) return
  try { changeSheetImageCoordinate(draft.value, axis, value); draftError.value = '' }
  catch (reason: unknown) { draftError.value = reason instanceof Error ? reason.message : '图片位置无效。' }
}
function marker(axis: 'row' | 'column' | 'offsetX' | 'offsetY', value: unknown) {
  if (!draft.value || typeof value !== 'number') return
  const before = draft.value[axis]
  draft.value[axis] = value
  try { sheetImageDraftPosition(draft.value); draftError.value = '' }
  catch (reason: unknown) {
    draft.value[axis] = before
    draftError.value = reason instanceof Error ? reason.message : '图片锚点无效。'
  }
}
function resize(axis: 'width' | 'height', value: unknown): void {
  if (!draft.value) return
  try { changeSheetImageDimension(draft.value, axis, value); draftError.value = '' }
  catch (reason: unknown) { draftError.value = reason instanceof Error ? reason.message : '图片尺寸无效。' }
}
function applyCropPreset(): void {
  const ratio = SHEET_IMAGE_CROP_PRESETS.find(preset => preset.value === cropPreset.value)?.ratio
  if (!draft.value || ratio === undefined) return
  try { applySheetImageEditorCropRatio(draft.value, ratio); cropFramePending = true; draftError.value = '' }
  catch (reason: unknown) { draftError.value = reason instanceof Error ? reason.message : '无法应用裁剪比例。' }
}
function changeAlignment(value: unknown) {
  const option = SHEET_IMAGE_ALIGN_PRESETS.find(item => item.value === value)
  if (option || value === '0') void property({ alignType: option?.value ?? '0' })
}
function changeAnchor(value: unknown) {
  if (value === '0' || value === '1' || value === '2') void property({ anchorType: value })
}
function commitTransform(event?: KeyboardEvent) {
  const current = draft.value, request = props.request
  if (event?.isComposing || composition.blocked() || !current || !request?.commitProperty || request.anchorIds || !current.floating || props.busy || draftError.value) return
  // Preset crops change the frame and source together. Keep both in the same Apply transaction.
  if (cropFramePending || sheetImageHasPendingCrop(current)) return
  try {
    const transform = sheetImageTransformFromDraft(current)
    if (Object.keys(transform).length === 1 && current.originalImage?.keepRatio === transform.keepRatio) return
    void property({ transform })
  } catch (error) { draftError.value = error instanceof Error ? error.message : '图片变换无效。' }
}
function changeRatio(value: unknown) {
  if (!draft.value || typeof value !== 'boolean') return
  draft.value.keepRatio = value
  draft.value.ratio = draft.value.width / draft.value.height
  commitTransform()
}
async function property(changes: SheetImagePanelSelectionChanges): Promise<void> {
  const request = props.request, current = draft.value
  if (!request || !current || props.busy || composition.blocked()) return
  if (!request.commitProperty) {
    if (changes.anchorType) { current.anchorType = changes.anchorType; anchorChanged.value = true }
    if (changes.alignType) alignType.value = changes.alignType
    return
  }
  const committed = await request.commitProperty(changes)
  if (request !== props.request || current !== draft.value) return
  if (changes.transform) {
    const image = committed ?? current.originalImage
    if (image) rebaseSheetImageTransform(current, image)
    return
  }
  if (!committed) {
    if (changes.opacity !== undefined && current.originalImage) current.opacity = current.originalImage.opacity * 100
    return
  }
  current.originalImage = committed
  current.opacity = committed.opacity * 100
  if (changes.alignType) alignType.value = changes.alignType
  if (changes.anchorType) {
    const next = createSheetImageEditorDraft(committed, undefined, undefined, request.axes)
    // A placement change can normalize the marker without moving the frame.
    // Retain independently edited geometry, title, crop and replacement file.
    if (current.initial && next.initial) {
      for (const field of ['row', 'column', 'offsetX', 'offsetY', 'left', 'top'] as const) {
        if (current[field] === current.initial[field]) current[field] = next[field]
        current.initial[field] = next[field]
      }
      current.initial.anchorType = next.anchorType
    }
    current.anchorType = next.anchorType
    anchorChanged.value = false
  }
}
function confirm(): void {
  if (!draft.value || props.busy || composition.blocked()) return
  if (props.request?.anchorIds) {
    const { originalImage, opacity, anchorType } = draft.value
    emit('confirm', {
      ...(anchorChanged.value ? { anchorType } : {}),
      ...(originalImage && opacity !== originalImage.opacity * 100 ? { opacity: opacity / 100 } : {}),
    }, [], props.request.commitProperty ? undefined : alignType.value)
    return
  }
  try { const patch = sheetImagePatchFromDraft(draft.value); draftError.value = ''; emit('confirm', patch, files.value) }
  catch (reason: unknown) { draftError.value = reason instanceof Error ? reason.message : '图片属性无效。' }
}
</script>
<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="Boolean(request)" title="图片属性" :width="560" :confirm-loading="busy" :focus-trigger-after-close="false"
    :mask="{ closable: false }" ok-text="应用" cancel-text="取消" destroy-on-hidden @ok="confirm" :keyboard="!composition.composing.value" @cancel="emit('cancel')" >
    <Form v-if="draft && request" layout="vertical" :model="draft" :preserve="false" :disabled="busy" @submit.prevent="confirm"
      @compositionstart.capture="composition.start" @compositionend.capture="composition.end">
      <FormItem v-if="draft.floating && request.arrange" label="排列" extra="排列、对齐、透明度和锚点立即生效。单图变换在离开输入框或按回车后生效，已有裁剪草稿时随裁剪一起应用。取消保留已生效的更改。">
        <div class="image-arrange">
          <Button v-for="item in arrangeOptions" :key="item.value" html-type="button" :disabled="busy" @click="request.arrange?.(item.value)">
            <component :is="item.icon" :size="16" />{{ item.label }}
          </Button>
        </div>
      </FormItem>
      <FormItem v-if="request.anchorIds" label="对齐">
        <Select :value="alignType" @update:value="changeAlignment" :options="alignOptions" aria-label="图片对齐方式" />
      </FormItem>
      <template v-if="!request.anchorIds">
      <SheetImagePreview :resource="request.image.resource" :frame="draft.floating ? { width: draft.width, height: draft.height } : undefined"
        :crop="draft.floating ? draft.crop : undefined" :rotation="draft.rotation" :flip-x="draft.flipX" :flip-y="draft.flipY" :opacity="draft.opacity / 100" />
      <div v-if="draft.floating" class="image-fields image-transform">
        <FormItem label="宽度（像素）"><InputNumber :value="draft.width" :min="limits.minSize" :max="100000" :precision="limits.precision" aria-label="图片宽度" @blur="commitTransform()" @keydown.enter.prevent.stop="commitTransform($event)" @change="resize('width', $event)" /></FormItem>
        <FormItem label="高度（像素）"><InputNumber :value="draft.height" :min="limits.minSize" :max="100000" :precision="limits.precision" aria-label="图片高度" @blur="commitTransform()" @keydown.enter.prevent.stop="commitTransform($event)" @change="resize('height', $event)" /></FormItem>
        <FormItem label="缩放"><Checkbox :checked="draft.keepRatio" @update:checked="changeRatio">锁定纵横比</Checkbox></FormItem>
        <FormItem label="水平位置（像素）"><InputNumber :value="draft.left" :precision="limits.precision" aria-label="图片水平位置" @blur="commitTransform()" @keydown.enter.prevent.stop="commitTransform($event)" @change="coordinate('left', $event)" /></FormItem>
        <FormItem label="垂直位置（像素）"><InputNumber :value="draft.top" :precision="limits.precision" aria-label="图片垂直位置" @blur="commitTransform()" @keydown.enter.prevent.stop="commitTransform($event)" @change="coordinate('top', $event)" /></FormItem>
        <FormItem label="旋转（度）"><InputNumber :value="draft.rotation" :precision="limits.precision" :min="limits.rotationMin" :max="limits.rotationMax" aria-label="图片旋转角度" @blur="commitTransform()" @keydown.enter.prevent.stop="commitTransform($event)" @change="coordinate('rotation', $event)" /></FormItem>
      </div>
      <div v-if="draft.floating" class="image-fields">
        <template v-if="draft.anchorType !== '2'">
          <FormItem label="锚点行号"><InputNumber :value="draft.row" @blur="commitTransform()" @keydown.enter.prevent.stop="commitTransform($event)" @change="marker('row', $event)" :min="1" :max="1048576" :precision="0" aria-label="图片锚点行号" /></FormItem>
          <FormItem label="锚点列号"><InputNumber :value="draft.column" @blur="commitTransform()" @keydown.enter.prevent.stop="commitTransform($event)" @change="marker('column', $event)" :min="1" :max="16384" :precision="0" aria-label="图片锚点列号" /></FormItem>
          <FormItem label="水平偏移（像素）"><InputNumber :value="draft.offsetX" @blur="commitTransform()" @keydown.enter.prevent.stop="commitTransform($event)" @change="marker('offsetX', $event)" aria-label="图片水平偏移" /></FormItem>
          <FormItem label="垂直偏移（像素）"><InputNumber :value="draft.offsetY" @blur="commitTransform()" @keydown.enter.prevent.stop="commitTransform($event)" @change="marker('offsetY', $event)" aria-label="图片垂直偏移" /></FormItem>
        </template>
      </div>
      <div v-if="draft.floating" class="image-fields">
        <FormItem label="翻转"><Checkbox v-model:checked="draft.flipX">水平翻转</Checkbox><Checkbox v-model:checked="draft.flipY">垂直翻转</Checkbox></FormItem>
      </div>
      <FormItem v-if="draft.floating" label="裁剪比例">
        <div class="crop-preset"><Select v-model:value="cropPreset" :options="[...SHEET_IMAGE_CROP_PRESETS]" aria-label="图片裁剪比例" />
          <Button :disabled="cropPreset === '0' || !request.axes" @click="applyCropPreset">应用比例</Button>
          <Button @click="draft.crop = { top: 0, left: 0, bottom: 0, right: 0 }">重置裁剪</Button>
        </div>
      </FormItem>
      <div v-if="draft.floating" class="image-fields">
        <FormItem label="顶部裁剪（像素）"><InputNumber v-model:value="draft.crop.top" :min="-100000" :max="100000" aria-label="图片顶部裁剪" /></FormItem>
        <FormItem label="左侧裁剪（像素）"><InputNumber v-model:value="draft.crop.left" :min="-100000" :max="100000" aria-label="图片左侧裁剪" /></FormItem>
        <FormItem label="底部裁剪（像素）"><InputNumber v-model:value="draft.crop.bottom" :min="-100000" :max="100000" aria-label="图片底部裁剪" /></FormItem>
        <FormItem label="右侧裁剪（像素）"><InputNumber v-model:value="draft.crop.right" :min="-100000" :max="100000" aria-label="图片右侧裁剪" /></FormItem>
      </div>
      <FormItem label="标题"><Input v-model:value="draft.title" :maxlength="4096" aria-label="图片标题" /></FormItem>
      <FormItem label="替代文本"><Input.TextArea v-model:value="draft.altText" :maxlength="4096" :rows="2" aria-label="图片替代文本" /></FormItem>
      <FormItem label="替换图片">
        <Upload v-model:file-list="fileList" :accept="SHEET_IMAGE_ACCEPT" :max-count="1" :before-upload="() => false" :disabled="busy" list-type="text">
          <Button :disabled="busy"><ImagePlus :size="16" />选择替换图片</Button>
        </Upload>
      </FormItem>
      </template>
      <FormItem v-if="draft.floating" :label="request.anchorIds ? '透明度（首张图片）' : '透明度'">
        <SheetImageTransparency :request="request" :opacity="draft.opacity" :disabled="busy" @change="draft.opacity = $event" @complete="property({ opacity: $event })" />
      </FormItem>
      <FormItem v-if="draft.floating" :label="request.anchorIds ? `锚点属性（${request.anchorIds.length} 张图片）` : '锚点属性'">
        <RadioGroup :value="draft.anchorType" :options="anchorOptions" orientation="vertical" aria-label="图片锚点类型" @update:value="changeAnchor" />
      </FormItem>
      <Alert v-if="draftError || error" type="error" :title="draftError || error" show-icon />
    </Form>
  </Modal>
</template>
<style scoped>
.image-arrange { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; }
.image-fields { display: grid; grid-template-columns: 1fr 1fr; column-gap: 16px; }
.image-transform { grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 0 8px; }
.image-fields :deep(.ant-input-number) { width: 100%; }
.crop-preset { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; }
.crop-preset :deep(.ant-select) { min-width: 112px; }
@media (max-width: 480px) { .image-fields { grid-template-columns: 1fr; } }
</style>
