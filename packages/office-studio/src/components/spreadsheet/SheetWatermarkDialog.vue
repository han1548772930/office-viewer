<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Alert, Button, Checkbox, ColorPicker, Form, FormItem, Input, InputNumber, Modal, Select, Slider, Upload, type FormInstance, type UploadFile } from 'antdv-next'
import type { SheetWatermarkImageTile, SheetWatermarkModel, SheetWatermarkRichText } from '../../domain/sheet-watermark.ts'
import type { SheetImageResource } from '../../domain/sheet-images.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { createSheetWatermarkEditorDraft, sheetWatermarkEditorValue } from '../../features/sheet-watermark/sheet-watermark-editor-draft.ts'
import { SHEET_IMAGE_ACCEPT } from '../../features/sheet-images/sheet-image-model.ts'
import type { SheetWatermarkEditorRequest } from './use-sheet-watermark.ts'
import SheetWatermarkPreview from './SheetWatermarkPreview.vue'
import SheetWatermarkRichTextEditor from './SheetWatermarkRichTextEditor.vue'
import { collapseSheetWatermarkRichText, createSheetWatermarkRichTextDraft, setSheetWatermarkRichText } from '../../features/sheet-watermark/sheet-watermark-rich-text-editor.ts'
const props = defineProps<{ request: SheetWatermarkEditorRequest | null; busy: boolean; error: string; preparedImage?: SheetImageResource; globalOverride?: boolean; title?: string; readOnly?: boolean }>()
const emit = defineEmits<{ confirm: [model: SheetWatermarkModel]; cancel: []; closed: []; 'prepare-image': [files: File[]]; 'use-workbook': [] }>()
const form = ref<FormInstance>(), draft = ref<SheetWatermarkModel>(), fileList = ref<UploadFile[]>([]), draftError = ref('')
const composing = ref(false)
const fieldId = `sheet-watermark-${useId()}`
const formDisabled = computed(() => props.busy || props.readOnly === true)
const types = [{ value: 'text', label: '文字水印' }, { value: 'image', label: '图片水印' }, { value: 'userInfo', label: '当前用户信息' }]
const directions = [{ value: 'ltr', label: '从左到右' }, { value: 'rtl', label: '从右到左' }, { value: 'inherit', label: '跟随页面' }]
const rectSides = [{ key: 'left', label: '左侧' }, { key: 'top', label: '顶部' }, { key: 'right', label: '右侧' }, { key: 'bottom', label: '底部' }] as const
const tileAlignments = [{ value: 'tl', label: '左上' }, { value: 't', label: '顶部居中' }, { value: 'tr', label: '右上' },
  { value: 'l', label: '左侧居中' }, { value: 'ctr', label: '居中' }, { value: 'r', label: '右侧居中' },
  { value: 'bl', label: '左下' }, { value: 'b', label: '底部居中' }, { value: 'br', label: '右下' }]
const tileFlips = [{ value: 'none', label: '不交替翻转' }, { value: 'x', label: '水平交替翻转' }, { value: 'y', label: '垂直交替翻转' }, { value: 'xy', label: '水平与垂直交替翻转' }]
watch(() => props.request, request => {
  draft.value = request ? createSheetWatermarkEditorDraft(request.watermark) : undefined
  fileList.value = []; draftError.value = ''; composing.value = false
}, { immediate: true, flush: 'sync' })
watch(() => props.preparedImage, resource => {
  if (!draft.value || !props.request) return
  const { resource: _previous, ...current } = draft.value.config.image!, author = props.request.watermark?.config.image
  const ratio = resource ? resource.width / resource.height : author?.originRatio ?? 1
  const selected = resource ?? author?.resource
  draft.value.config.image = { ...current, url: resource?.source ?? author?.url ?? '', originRatio: ratio,
    height: current.maintainAspectRatio ? current.width / ratio : current.height, ...(selected ? { resource: cloneModel(selected) } : {}) }
})
const active = computed(() => draft.value?.config[draft.value.type])
const text = computed(() => draft.value?.config.text), image = computed(() => draft.value?.config.image), user = computed(() => draft.value?.config.userInfo)
const font = computed(() => draft.value?.type === 'userInfo' ? user.value : text.value)
const preview = computed(() => { try { return draft.value ? sheetWatermarkEditorValue(draft.value, props.request?.watermark) : undefined } catch { return undefined } })
function richTextChanged(value: SheetWatermarkRichText): void { if (text.value && !formDisabled.value) setSheetWatermarkRichText(text.value, value) }
function richTextEnabled(enabled: unknown): void {
  if (!text.value || formDisabled.value || typeof enabled !== 'boolean') return
  if (enabled) setSheetWatermarkRichText(text.value, createSheetWatermarkRichTextDraft(text.value))
  else collapseSheetWatermarkRichText(text.value)
}
function uploadChanged(): void { emit('prepare-image', fileList.value.flatMap(item => item instanceof File ? [item] : item.originFileObj ? [item.originFileObj] : [])) }
function urlChanged(value: string): void { if (image.value) { image.value.url = value; if (image.value.resource?.source !== value) delete image.value.resource } }
function submitSingleLine(event: KeyboardEvent): void {
  if (event.isComposing || composing.value || formDisabled.value) return
  event.preventDefault(); form.value?.submit()
}
function resizeImage(axis: 'width' | 'height', value: unknown): void {
  if (!image.value || typeof value !== 'number') return
  image.value[axis] = value
  if (image.value.maintainAspectRatio) {
    if (axis === 'width') image.value.height = value / image.value.originRatio
    else image.value.width = value * image.value.originRatio
  }
}
function setFontFamily(value: string): void {
  if (!font.value || formDisabled.value) return
  if (value.trim()) font.value.fontFamily = value
  else delete font.value.fontFamily
}
function setFittedText(value: unknown): void {
  const current = font.value
  if (!current || formDisabled.value || typeof value !== 'boolean') return
  if (value) {
    current.fitWidth = current.fitWidth ?? Math.min(100000, Math.max(1, (draft.value?.type === 'text' ? text.value?.content?.length ?? 8 : 12) * current.fontSize * .65))
    current.fitHeight = current.fitHeight ?? current.fontSize
  } else { delete current.fitWidth; delete current.fitHeight }
}
function setImageRect(key: 'crop' | 'fillRect', enabled: unknown): void {
  if (!image.value || formDisabled.value || typeof enabled !== 'boolean') return
  if (enabled) { if (key === 'fillRect') delete image.value.tile; image.value[key] ??= { left: 0, top: 0, right: 0, bottom: 0 } }
  else delete image.value[key]
}
function imageRectSide(key: 'crop' | 'fillRect', side: 'left' | 'top' | 'right' | 'bottom', value: unknown): void {
  const rectangle = image.value?.[key]
  if (rectangle && !formDisabled.value && typeof value === 'number') rectangle[side] = value / 100
}
function setImageTile(enabled: unknown): void {
  if (!image.value || formDisabled.value || typeof enabled !== 'boolean') return
  if (enabled) { delete image.value.fillRect; image.value.tile ??= { offsetX: 0, offsetY: 0, scaleX: 1, scaleY: 1, align: 'tl', flip: 'none' } }
  else delete image.value.tile
}
function tileNumber(key: 'scaleX' | 'scaleY' | 'offsetX' | 'offsetY' | 'dpi', value: unknown): void {
  const tile = image.value?.tile
  if (tile && !formDisabled.value && typeof value === 'number') tile[key] = key === 'scaleX' || key === 'scaleY' ? value / 100 : value
}
function tileChoice(key: 'align' | 'flip', value: unknown): void {
  const tile = image.value?.tile
  if (!tile || formDisabled.value || typeof value !== 'string') return
  if (key === 'align' && tileAlignments.some(option => option.value === value)) tile.align = value as SheetWatermarkImageTile['align']
  if (key === 'flip' && tileFlips.some(option => option.value === value)) tile.flip = value as SheetWatermarkImageTile['flip']
}
async function confirm(): Promise<void> {
  if (!draft.value || formDisabled.value || composing.value) return
  const currentDraft = draft.value, request = props.request
  try {
    await form.value?.validate()
    if (draft.value !== currentDraft || props.request !== request || formDisabled.value || composing.value) return
    const model = sheetWatermarkEditorValue(currentDraft, request?.watermark); draftError.value = ''; emit('confirm', model)
  }
  catch (reason: unknown) { draftError.value = reason instanceof Error ? reason.message : '请检查水印字段。' }
}
</script>
<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="Boolean(request)" :title="title ?? '工作簿水印'" :width="620" :confirm-loading="busy" :focus-trigger-after-close="false" :mask="{ closable: false }" :keyboard="!composing" :ok-button-props="{ disabled: composing || formDisabled }"
    ok-text="应用" cancel-text="取消" destroy-on-hidden @ok="confirm" @cancel="emit('cancel')" >
    <Form v-if="draft && active && request" ref="form" layout="vertical" :model="draft" :preserve="false" :disabled="formDisabled" @finish="confirm" @compositionstart="composing = true" @compositionend="composing = false">
      <Alert v-if="globalOverride" type="info" title="当前画布由全局水印设置控制。使用工作簿水印后可查看此处的修改。" show-icon>
        <template #action><Button size="small" :disabled="formDisabled" @click="emit('use-workbook')">使用工作簿水印</Button></template>
      </Alert>
      <FormItem label="水印类型" :html-for="`${fieldId}-type`"><Select :id="`${fieldId}-type`" v-model:value="draft.type" :options="types" aria-label="水印类型" /></FormItem>
      <FormItem v-if="draft.type === 'text' && text" label="文字格式"><Checkbox :checked="Boolean(text.richText)" @update:checked="richTextEnabled">分段格式与文本框</Checkbox></FormItem>
      <SheetWatermarkRichTextEditor v-if="draft.type === 'text' && text?.richText" :value="text.richText" :disabled="formDisabled" @update:value="richTextChanged" />
      <FormItem v-else-if="draft.type === 'text' && text" label="水印文字" :name="['config', 'text', 'content']" :rules="[{ required: true, message: '请输入水印文字。' }]">
        <Input.TextArea v-model:value="text.content" :rows="2" :maxlength="32768" aria-label="水印文字" />
      </FormItem>
      <FormItem v-if="draft.type === 'userInfo' && user" label="显示当前用户的信息">
        <Checkbox v-model:checked="user.name">姓名</Checkbox><Checkbox v-model:checked="user.email">邮箱</Checkbox>
        <Checkbox v-model:checked="user.phone">电话</Checkbox><Checkbox v-model:checked="user.uid">用户编号</Checkbox>
      </FormItem>
      <template v-if="draft.type === 'image' && image">
        <FormItem label="选择图片"><Upload v-model:file-list="fileList" :accept="SHEET_IMAGE_ACCEPT" :max-count="1" :before-upload="() => false" :disabled="formDisabled" @change="uploadChanged"><Button :disabled="formDisabled">选择水印图片</Button></Upload></FormItem>
        <FormItem label="图片来源" :name="['config', 'image', 'url']" :rules="[{ required: true, message: '请选择图片或输入图片地址。' }]">
          <Input :value="image.resource ? image.resource.name : image.url" :readonly="Boolean(image.resource)" aria-label="水印图片地址" @update:value="urlChanged" @press-enter="submitSingleLine" />
        </FormItem>
        <div class="watermark-fields">
          <FormItem label="宽度（像素）"><InputNumber :value="image.width" :min="1" :max="100000" aria-label="水印图片宽度" @change="resizeImage('width', $event)" /></FormItem>
          <FormItem label="高度（像素）"><InputNumber :value="image.height" :min="1" :max="100000" aria-label="水印图片高度" @change="resizeImage('height', $event)" /></FormItem>
          <FormItem label="缩放"><Checkbox v-model:checked="image.maintainAspectRatio">锁定纵横比</Checkbox></FormItem>
          <FormItem label="原始宽高比"><InputNumber v-model:value="image.originRatio" :min="0.000001" :max="1000000" aria-label="水印图片宽高比" /></FormItem>
        </div>
        <FormItem label="源图片裁剪"><Checkbox :checked="Boolean(image.crop)" @update:checked="setImageRect('crop', $event)">按图片比例裁剪</Checkbox></FormItem>
        <div v-if="image.crop" class="watermark-fields">
          <FormItem v-for="side in rectSides" :key="side.key" :label="`${side.label}裁剪（%）`"><InputNumber :value="image.crop[side.key] * 100" :min="-10000" :max="10000" :aria-label="`水印图片${side.label}裁剪`" @change="imageRectSide('crop', side.key, $event)" /></FormItem>
        </div>
        <FormItem label="图片填充"><Checkbox :checked="Boolean(image.tile)" @update:checked="setImageTile">在水印框内平铺图片</Checkbox></FormItem>
        <div v-if="image.tile" class="watermark-fields">
          <FormItem label="平铺水平缩放（%）"><InputNumber :value="image.tile.scaleX * 100" :min="0.0001" :max="10000000" aria-label="水印框内水平缩放" @change="tileNumber('scaleX', $event)" /></FormItem>
          <FormItem label="平铺垂直缩放（%）"><InputNumber :value="image.tile.scaleY * 100" :min="0.0001" :max="10000000" aria-label="水印框内垂直缩放" @change="tileNumber('scaleY', $event)" /></FormItem>
          <FormItem label="平铺水平偏移（像素）"><InputNumber :value="image.tile.offsetX" :min="-100000" :max="100000" aria-label="水印框内水平偏移" @change="tileNumber('offsetX', $event)" /></FormItem>
          <FormItem label="平铺垂直偏移（像素）"><InputNumber :value="image.tile.offsetY" :min="-100000" :max="100000" aria-label="水印框内垂直偏移" @change="tileNumber('offsetY', $event)" /></FormItem>
          <FormItem label="平铺对齐"><Select :value="image.tile.align" :options="tileAlignments" aria-label="水印框内图片对齐" @update:value="tileChoice('align', $event)" /></FormItem>
          <FormItem label="平铺翻转"><Select :value="image.tile.flip" :options="tileFlips" aria-label="水印框内图片交替翻转" @update:value="tileChoice('flip', $event)" /></FormItem>
          <FormItem label="图片像素密度（DPI）"><InputNumber :value="image.tile.dpi ?? 96" :min="1" :max="96000" aria-label="水印图片像素密度" @change="tileNumber('dpi', $event)" /></FormItem>
        </div>
        <template v-else>
          <FormItem label="拉伸填充区域"><Checkbox :checked="Boolean(image.fillRect)" @update:checked="setImageRect('fillRect', $event)">调整图片在水印框内的范围</Checkbox></FormItem>
          <div v-if="image.fillRect" class="watermark-fields">
            <FormItem v-for="side in rectSides" :key="side.key" :label="`${side.label}填充边距（%）`"><InputNumber :value="image.fillRect[side.key] * 100" :min="-10000" :max="10000" :aria-label="`水印图片${side.label}填充边距`" @change="imageRectSide('fillRect', side.key, $event)" /></FormItem>
          </div>
        </template>
      </template>
      <div v-if="draft.type !== 'image' && font && !(draft.type === 'text' && text?.richText)" class="watermark-fields">
        <FormItem label="字体"><Input :value="font.fontFamily ?? ''" :maxlength="256" placeholder="Arial" aria-label="水印字体" @update:value="setFontFamily" @press-enter="submitSingleLine" /></FormItem>
        <FormItem label="字号（像素）"><InputNumber v-model:value="font.fontSize" :min="1" :max="512" aria-label="水印字号" /></FormItem>
        <FormItem label="文字颜色"><ColorPicker :value="font.color" format="rgb" @change="(_value, css) => { if (font) font.color = css }" /></FormItem>
        <FormItem label="字体样式"><Checkbox v-model:checked="font.bold">加粗</Checkbox><Checkbox v-model:checked="font.italic">斜体</Checkbox></FormItem>
        <FormItem label="文字方向"><Select v-model:value="font.direction" :options="directions" aria-label="水印文字方向" /></FormItem>
        <FormItem label="文字尺寸"><Checkbox :checked="font.fitWidth !== undefined && font.fitHeight !== undefined" @update:checked="setFittedText">按指定尺寸缩放文字</Checkbox></FormItem>
        <template v-if="font.fitWidth !== undefined && font.fitHeight !== undefined">
          <FormItem label="文字宽度（像素）"><InputNumber v-model:value="font.fitWidth" :min="1" :max="100000" aria-label="水印文字宽度" /></FormItem>
          <FormItem label="文字高度（像素）"><InputNumber v-model:value="font.fitHeight" :min="1" :max="100000" aria-label="水印文字高度" /></FormItem>
        </template>
      </div>
      <div class="watermark-fields">
        <FormItem label="水平起点（像素）"><InputNumber v-model:value="active.x" :min="-100000" :max="100000" aria-label="水印水平起点" /></FormItem>
        <FormItem label="垂直起点（像素）"><InputNumber v-model:value="active.y" :min="-100000" :max="100000" aria-label="水印垂直起点" /></FormItem>
        <FormItem label="旋转（度）"><InputNumber v-model:value="active.rotate" :min="-360000" :max="360000" aria-label="水印旋转角度" /></FormItem>
        <FormItem label="平铺"><Checkbox v-model:checked="active.repeat">重复显示水印</Checkbox></FormItem>
        <FormItem label="水印翻转"><Checkbox v-model:checked="active.flipX">水平翻转</Checkbox><Checkbox v-model:checked="active.flipY">垂直翻转</Checkbox></FormItem>
        <FormItem label="水平间隔（像素）"><InputNumber v-model:value="active.spacingX" :disabled="!active.repeat || formDisabled" :min="0" :max="100000" aria-label="水印水平间隔" /></FormItem>
        <FormItem label="垂直间隔（像素）"><InputNumber v-model:value="active.spacingY" :disabled="!active.repeat || formDisabled" :min="0" :max="100000" aria-label="水印垂直间隔" /></FormItem>
      </div>
      <FormItem label="不透明度"><Slider :value="active.opacity * 100" :min="0" :max="100" aria-label="水印不透明度" @change="value => { if (active) active.opacity = Number(value) / 100 }" /></FormItem>
      <FormItem label="预览"><SheetWatermarkPreview :watermark="preview" :user-id="request.userId" :user="request.user" /></FormItem>
      <Alert v-if="draftError || error" type="error" :title="draftError || error" show-icon />
    </Form>
  </Modal>
</template>
<style scoped>
.watermark-fields { display: grid; grid-template-columns: 1fr 1fr; column-gap: 16px; }
.watermark-fields :deep(.ant-input-number) { width: 100%; }
</style>
