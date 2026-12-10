<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Alert, Form, FormItem, InputNumber, Modal } from 'antdv-next'
import type { PdfPageFrameChange, PdfRectangle } from '../../api/pdf-facade.ts'
import PdfPageCanvas from './PdfPageCanvas.vue'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'
import type { PdfPageFrameRequest } from './use-pdf-page-frame.ts'

const props = defineProps<{ request?: PdfPageFrameRequest; busy: boolean; error: string; queue: PdfRasterQueue }>()
const emit = defineEmits<{ submit: [change: PdfPageFrameChange]; close: []; closed: [] }>()
const axes = [{ id: 'left', label: '左边裁剪' }, { id: 'top', label: '上边裁剪' }, { id: 'right', label: '右边裁剪' }, { id: 'bottom', label: '下边裁剪' }] as const
const crop = ref<Record<typeof axes[number]['id'], number | null>>({ left: 0, top: 0, right: 0, bottom: 0 })
const dimensions = ref<{ width: number | null; height: number | null }>({ width: 0, height: 0 })
const validation = ref(''), composing = ref(false), id = useId()
const pageSize = computed(() => {
  const page = props.request?.page
  if (!page) return { width: 1, height: 1 }
  return page.rotation % 180 === 0 ? { width: page.width, height: page.height } : { width: page.height, height: page.width }
})
const preview = computed(() => {
  const { width, height } = pageSize.value, scale = Math.min(186 / width, 248 / height)
  return { width: Math.max(1, width * scale), height: Math.max(1, height * scale) }
})
const area = computed<PdfRectangle | undefined>(() => {
  const { left, top, right, bottom } = crop.value
  if (left == null || top == null || right == null || bottom == null || ![left, top, right, bottom].every(value => Number.isFinite(value) && value >= 0)
    || left + right >= 100 || top + bottom >= 100) return undefined
  return { x: left / 100, y: top / 100, width: 1 - (left + right) / 100, height: 1 - (top + bottom) / 100 }
})

watch(() => props.request, request => {
  composing.value = false
  if (!request) return
  crop.value = { left: 0, top: 0, right: 0, bottom: 0 }
  dimensions.value = { ...pageSize.value }
  validation.value = ''
})

function confirm(): void {
  const request = props.request
  if (!request || props.busy || composing.value) return
  const pageId = request.page.id
  validation.value = ''
  if (request.mode === 'crop') {
    const rectangle = area.value
    if (!rectangle || rectangle.width * pageSize.value.width < 1 || rectangle.height * pageSize.value.height < 1) {
      validation.value = '裁剪后的宽度和高度都必须至少为 1 pt。'
      return
    }
    emit('submit', { type: 'crop', pageId, bounds: [rectangle.x, rectangle.y, Math.min(1, rectangle.x + rectangle.width), Math.min(1, rectangle.y + rectangle.height)] })
    return
  }
  const { width, height } = dimensions.value
  if (width == null || height == null || ![width, height].every(value => Number.isFinite(value) && value >= 1 && value <= 14_400)) {
    validation.value = '页面宽度和高度必须在 1 到 14400 pt 之间。'
    return
  }
  emit('submit', { type: 'resize', pageId, width, height })
}
</script>

<template>
  <Modal :open="!!request" :title="request?.mode === 'crop' ? '裁剪页面' : '页面尺寸'" width="min(540px, calc(100vw - 24px))"
    :focusable="{ focusTriggerAfterClose: false }" :closable="{ afterClose: () => emit('closed'), disabled: composing }" :mask="{ closable: false }" :keyboard="!composing"
    :ok-button-props="{ loading: busy, disabled: composing }" :cancel-button-props="{ disabled: composing }" ok-text="应用设置" :cancel-text="busy ? '取消处理' : '取消'" destroy-on-hidden @ok="confirm" @cancel="() => { if (!composing) emit('close') }">
    <div v-if="request" class="pdf-page-frame-layout">
      <Form layout="vertical" :model="request.mode === 'crop' ? crop : dimensions" :disabled="busy" @finish="confirm" @compositionstart="composing = true" @compositionend="composing = false">
        <template v-if="request.mode === 'crop'">
          <FormItem v-for="axis in axes" :key="axis.id" :label="axis.label" :html-for="`${id}-${axis.id}`">
            <InputNumber :id="`${id}-${axis.id}`" v-model:value="crop[axis.id]" :min="0" :max="99.999" :step="1" suffix="%" :aria-label="axis.label" />
          </FormItem>
        </template>
        <template v-else>
          <FormItem label="宽度" :html-for="`${id}-width`"><InputNumber :id="`${id}-width`" v-model:value="dimensions.width" :min="1" :max="14400" :step="1" suffix="pt" aria-label="页面宽度" /></FormItem>
          <FormItem label="高度" :html-for="`${id}-height`"><InputNumber :id="`${id}-height`" v-model:value="dimensions.height" :min="1" :max="14400" :step="1" suffix="pt" aria-label="页面高度" /></FormItem>
        </template>
        <Alert v-if="validation || error" type="error" :title="validation || error" show-icon />
      </Form>
      <div v-if="request.mode === 'crop' && !busy" class="pdf-page-frame-preview" role="region" aria-label="裁剪预览">
        <PdfPageCanvas :pdf="request.pdf" :page="request.page" :revision="request.revision" :queue="queue" :selection-region="area" :width="preview.width" :height="preview.height" />
      </div>
    </div>
  </Modal>
</template>

<style scoped>
.pdf-page-frame-layout { display: flex; flex-wrap: wrap; align-items: start; gap: 12px 22px; }
.pdf-page-frame-layout form { flex: 1 0 min(100%, 180px); }
.pdf-page-frame-preview { flex: 1 1 186px; display: grid; place-items: center; min-width: 0; }
</style>
