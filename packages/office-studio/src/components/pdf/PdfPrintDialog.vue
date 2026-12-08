<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Alert, Checkbox, Form, FormItem, Input, InputNumber, Modal, Pagination, Select, Spin, theme } from 'antdv-next'
import { pdfPrintPages, type PdfPrintOptions } from '../../features/pdf/pdf-print.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'
import type { PdfPrintDialogRequest } from './use-pdf-print.ts'
import PdfPageCanvas from './PdfPageCanvas.vue'

const props = defineProps<{ request: PdfPrintDialogRequest | null; queue: PdfRasterQueue; busy: boolean; error: string }>()
const emit = defineEmits<{ print: [options: PdfPrintOptions]; cancel: []; closed: [] }>()
const { token } = theme.useToken()
const fieldsId = useId()

function defaults() {
  return { scope: 'all' as NonNullable<PdfPrintOptions['scope']>, pageRanges: '', copies: 1 as number | null,
    reverse: false, color: 'color' as NonNullable<PdfPrintOptions['color']>, includeAnnotations: true }
}

const draft = ref(defaults())
const composing = ref(false)
const validationShown = ref(false)
const previewIndex = ref(1)

// ONLYOFFICE web-apps f79972a4, PDF Print.js:118 and :572 select the pages
// before rendering the preview and handing the print job to the platform.
const plan = computed(() => {
  const request = props.request
  if (!request) return undefined
  const { scope, pageRanges, copies, reverse, color, includeAnnotations } = draft.value
  if (copies === null || !Number.isSafeInteger(copies) || copies < 1 || copies > 999) return { error: '请输入 1 至 999 的整数份数。' }
  const options: PdfPrintOptions = { scope, currentPageId: request.currentPageId, copies, reverse, color, includeAnnotations,
    ...(scope === 'custom' ? { pageRanges } : {}) }
  try { return { options, pages: pdfPrintPages(request.pages, options) } }
  catch (reason) { return { error: scope === 'custom' && reason instanceof Error && reason.name === 'DocumentPrintError'
    ? reason.message : '所选范围和份数超出打印页数限制，或没有可打印的页面。' } }
})

const preview = computed(() => {
  const page = plan.value?.pages?.[previewIndex.value - 1]
  if (!page) return undefined
  const horizontal = page.rotation % 180 !== 0
  const width = horizontal ? page.height : page.width
  const height = horizontal ? page.width : page.height
  const scale = Math.min(242 / width, 282 / height)
  return { page, width: Math.max(1, width * scale), height: Math.max(1, height * scale) }
})
const scopes = computed(() => {
  const request = props.request
  const count = request?.pages.length ?? 0
  const current = request?.pages.findIndex(page => page.id === request.currentPageId) ?? -1
  return [
    { value: 'all', label: `全部页面（${count} 页）` },
    { value: 'current', label: current >= 0 ? `当前页面（第 ${current + 1} 页）` : '当前页面', disabled: current < 0 },
    { value: 'odd', label: '奇数页' },
    { value: 'even', label: '偶数页', disabled: count < 2 },
    { value: 'custom', label: '自定义页码' },
  ]
})
const colors = [{ value: 'color', label: '彩色' }, { value: 'grayscale', label: '灰度' }]
const rangeLengthLimit = 48_000
const fieldError = computed(() => validationShown.value ? plan.value?.error : '')

watch(() => props.request, () => {
  draft.value = defaults()
  previewIndex.value = 1
  composing.value = false
  validationShown.value = false
})
watch([() => draft.value.scope, () => draft.value.pageRanges, () => draft.value.reverse], () => { previewIndex.value = 1 })
watch(() => plan.value?.pages?.length, count => { previewIndex.value = Math.min(previewIndex.value, count ?? 1) })

function confirm(): void {
  if (props.busy || composing.value || !props.request) return
  if (!plan.value?.options) { validationShown.value = true; return }
  emit('print', plan.value.options)
}
</script>

<template>
  <Modal :open="!!request" title="打印 PDF" width="min(680px, calc(100vw - 24px))" :focusable="{ focusTriggerAfterClose: false }"
    :closable="{ afterClose: () => emit('closed'), disabled: composing }" :keyboard="!composing" :mask="{ closable: false }"
    :ok-button-props="{ loading: busy, disabled: composing }" :cancel-button-props="{ disabled: composing }"
    ok-text="打印" :cancel-text="busy ? '取消准备' : '取消'" destroy-on-hidden @ok="confirm" @cancel="() => { if (!composing) emit('cancel') }">
    <div v-if="request" class="pdf-print-layout">
      <Form :model="draft" layout="vertical" :disabled="busy" @submit.prevent="confirm" @compositionstart="composing = true" @compositionend="composing = false">
        <FormItem label="打印范围" :html-for="`${fieldsId}-scope`"><Select :id="`${fieldsId}-scope`" v-model:value="draft.scope" :options="scopes" :virtual="false" /></FormItem>
        <FormItem v-if="draft.scope === 'custom'" label="页码">
          <Input v-model:value="draft.pageRanges" aria-label="PDF 打印页码" :status="fieldError ? 'error' : undefined"
            :maxlength="rangeLengthLimit" placeholder="1,3-5,8-" />
        </FormItem>
        <FormItem label="份数">
          <InputNumber v-model:value="draft.copies" :min="1" :max="999" :precision="0" aria-label="PDF 打印份数" />
        </FormItem>
        <FormItem label="颜色" :html-for="`${fieldsId}-color`"><Select :id="`${fieldsId}-color`" v-model:value="draft.color" :options="colors" :virtual="false" /></FormItem>
        <FormItem><Checkbox v-model:checked="draft.includeAnnotations">打印批注和标记</Checkbox></FormItem>
        <FormItem><Checkbox v-model:checked="draft.reverse">从最后一页开始</Checkbox></FormItem>
        <Alert v-if="fieldError || error" type="error" :title="fieldError || error" show-icon />
      </Form>
      <div class="pdf-print-preview" role="region" aria-label="PDF 打印预览">
        <div class="pdf-print-paper" :class="{ 'is-grayscale': draft.color === 'grayscale' }">
          <div v-if="busy" role="status" aria-label="正在准备打印"><Spin /></div>
          <PdfPageCanvas v-else-if="preview" :pdf="request.pdf" :page="preview.page" :revision="request.revision" :queue="queue"
            :width="preview.width" :height="preview.height" :include-annotations="draft.includeAnnotations" />
        </div>
        <Pagination v-if="plan?.pages?.length" v-model:current="previewIndex" :total="plan.pages.length" :page-size="1" size="small"
          :show-size-changer="false" simple :disabled="busy" />
      </div>
    </div>
  </Modal>
</template>

<style scoped>
.pdf-print-layout { display: grid; grid-template-columns: minmax(0, 1fr) minmax(0, 1fr); gap: 18px; }
.pdf-print-layout :deep(.ant-form-item) { margin-block-end: 12px; }
.pdf-print-preview { display: flex; padding: 8px; flex-direction: column; align-items: center; gap: 9px; min-width: 0; background: v-bind('token.colorFillSecondary'); border-radius: v-bind('`${token.borderRadiusSM}px`'); }
.pdf-print-paper { width: 100%; min-height: 282px; display: grid; place-items: center; overflow: hidden; }
.pdf-print-paper :deep(.pdf-page-canvas) { max-width: 100%; box-shadow: v-bind('token.boxShadowTertiary'); }
.pdf-print-paper.is-grayscale :deep(.pdf-raster) { filter: grayscale(1); }
@media (max-width: 540px) { .pdf-print-layout { grid-template-columns: minmax(0, 1fr); } }
</style>
