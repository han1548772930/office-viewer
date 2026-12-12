<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Alert, Checkbox, Form, FormItem, Input, InputNumber, Modal, Pagination, Select, Spin, theme } from 'antdv-next'
import { PDF_PRINT_PAPER_SIZES, pdfPrintLayout, pdfPrintPages, type PdfPrintOptions } from '../../features/pdf/pdf-print.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'
import type { PdfPrintDialogRequest } from './use-pdf-print.ts'
import PdfPageCanvas from './PdfPageCanvas.vue'

const props = defineProps<{ request: PdfPrintDialogRequest | null; queue: PdfRasterQueue; busy: boolean; error: string }>()
const emit = defineEmits<{ print: [options: PdfPrintOptions]; cancel: []; closed: [] }>()
const { token } = theme.useToken()
const fieldsId = useId()
const margins = [
  { side: 'top', label: '上边距' }, { side: 'right', label: '右边距' },
  { side: 'bottom', label: '下边距' }, { side: 'left', label: '左边距' },
] as const
const paperSizes = [
  { value: 'source', label: '原始页面尺寸' },
  ...Object.keys(PDF_PRINT_PAPER_SIZES).map(value => ({ value, label: value })),
  { value: 'custom', label: '自定义尺寸' },
]
const orientations = [{ value: 'auto', label: '跟随原页' }, { value: 'portrait', label: '纵向' }, { value: 'landscape', label: '横向' }]

function defaults() {
  return { scope: (props.request?.pageIds ? 'selection' : 'all') as NonNullable<PdfPrintOptions['scope']>, pageRanges: '', copies: 1 as number | null,
    paper: 'source' as 'source' | 'custom' | keyof typeof PDF_PRINT_PAPER_SIZES,
    orientation: 'auto' as NonNullable<PdfPrintOptions['orientation']>, width: 612 as number | null, height: 792 as number | null,
    margins: { top: 0, right: 0, bottom: 0, left: 0 } as Record<typeof margins[number]['side'], number | null>,
    reverse: false, color: 'color' as NonNullable<PdfPrintOptions['color']>, includeAnnotations: true }
}

const draft = ref(defaults())
const composing = ref(false)
const validationShown = ref(false)
const previewIndex = ref(1)
const previewHost = ref<HTMLElement>()
const previewWidth = ref(242)

// Univer PDF Print materializes the current document before opening the system
// print dialog. Preview and printer layout share the same physical page plan.
const plan = computed(() => {
  const request = props.request
  if (!request) return undefined
  const { scope, pageRanges, copies, paper, orientation, width, height, reverse, color, includeAnnotations } = draft.value
  const { top, right, bottom, left } = draft.value.margins
  if (copies === null || !Number.isSafeInteger(copies) || copies < 1 || copies > 999) return { error: '请输入 1 至 999 的整数份数。' }
  if (top === null || right === null || bottom === null || left === null) return { error: '请输入打印页边距。' }
  let paperSize: PdfPrintOptions['paperSize']
  if (paper === 'custom') {
    if (width === null || height === null) return { error: '请输入自定义纸张的宽度和高度。' }
    paperSize = { width, height }
  } else if (paper !== 'source') paperSize = paper
  const options: PdfPrintOptions = { scope, currentPageId: request.currentPageId, copies, paperSize, orientation,
    margins: { top, right, bottom, left }, reverse, color, includeAnnotations,
    ...(scope === 'selection' ? { pageIds: request.pageIds } : {}),
    ...(scope === 'custom' ? { pageRanges } : {}) }
  let pages: PdfPrintDialogRequest['pages']
  try { pages = pdfPrintPages(request.pages, options) }
  catch (reason) { return { error: scope === 'custom' && reason instanceof Error && reason.name === 'DocumentPrintError'
    ? reason.message : '所选范围和份数超出打印页数限制，或没有可打印的页面。' } }
  try { return { options, pages, layouts: pages.map(page => pdfPrintLayout(page, options)) } }
  catch (reason) { return { error: reason instanceof Error ? reason.message : '无法生成 PDF 打印排版。' } }
})

const preview = computed(() => {
  const index = previewIndex.value - 1
  const page = plan.value?.pages?.[index], layout = plan.value?.layouts?.[index]
  if (!page || !layout) return undefined
  const { width, height, content } = layout
  const scale = Math.min(previewWidth.value / width, 282 / height)
  return {
    page, width: Math.max(1, content.width * scale), height: Math.max(1, content.height * scale),
    paperStyle: { width: `${width * scale}px`, height: `${height * scale}px` },
    contentStyle: { left: `${content.x * scale}px`, top: `${content.y * scale}px` },
  }
})
const scopes = computed(() => {
  const request = props.request
  const count = request?.pages.length ?? 0
  const current = request?.pages.findIndex(page => page.id === request.currentPageId) ?? -1
  return [
    { value: 'all', label: `全部页面（${count} 页）` },
    { value: 'current', label: current >= 0 ? `当前页面（第 ${current + 1} 页）` : '当前页面', disabled: current < 0 },
    ...(request?.pageIds ? [{ value: 'selection', label: `所选页面（${request.pageIds.length} 页）` }] : []),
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
watch(previewHost, (host, _, onCleanup) => {
  if (!host) return
  const resize = () => { if (host.clientWidth) previewWidth.value = Math.min(242, host.clientWidth) }
  resize()
  if (typeof ResizeObserver === 'undefined') return
  const observer = new ResizeObserver(resize)
  observer.observe(host)
  onCleanup(() => observer.disconnect())
})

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
        <div class="pdf-print-fields">
          <FormItem label="纸张大小" :html-for="`${fieldsId}-paper`">
            <Select :id="`${fieldsId}-paper`" v-model:value="draft.paper" :options="paperSizes" :virtual="false" />
          </FormItem>
          <FormItem label="纸张方向" :html-for="`${fieldsId}-orientation`">
            <Select :id="`${fieldsId}-orientation`" v-model:value="draft.orientation" :options="orientations" :virtual="false" />
          </FormItem>
        </div>
        <div v-if="draft.paper === 'custom'" class="pdf-print-fields">
          <FormItem label="纸张宽度"><InputNumber v-model:value="draft.width" :min="1" :max="14400" suffix="pt" aria-label="纸张宽度" /></FormItem>
          <FormItem label="纸张高度"><InputNumber v-model:value="draft.height" :min="1" :max="14400" suffix="pt" aria-label="纸张高度" /></FormItem>
        </div>
        <div class="pdf-print-fields">
          <FormItem v-for="{ side, label } in margins" :key="side" :label="label">
            <InputNumber v-model:value="draft.margins[side]" :min="0" suffix="pt" :aria-label="label" />
          </FormItem>
        </div>
        <FormItem label="颜色" :html-for="`${fieldsId}-color`"><Select :id="`${fieldsId}-color`" v-model:value="draft.color" :options="colors" :virtual="false" /></FormItem>
        <FormItem><Checkbox v-model:checked="draft.includeAnnotations">打印批注和标记</Checkbox></FormItem>
        <FormItem><Checkbox v-model:checked="draft.reverse">从最后一页开始</Checkbox></FormItem>
        <Alert v-if="fieldError || error" type="error" :title="fieldError || error" show-icon />
      </Form>
      <div class="pdf-print-preview" role="region" aria-label="PDF 打印预览">
        <div ref="previewHost" class="pdf-print-paper" :class="{ 'is-grayscale': draft.color === 'grayscale' }">
          <div v-if="busy" role="status" aria-label="正在准备打印"><Spin /></div>
          <div v-else-if="preview" class="pdf-print-preview-sheet" :style="preview.paperStyle">
            <div class="pdf-print-preview-content" :style="preview.contentStyle">
              <PdfPageCanvas :pdf="request.pdf" :page="preview.page" :revision="request.revision" :queue="queue"
                :width="preview.width" :height="preview.height" :include-annotations="draft.includeAnnotations" />
            </div>
          </div>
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
.pdf-print-fields { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 0 8px; }
.pdf-print-fields :deep(.ant-input-number) { width: 100%; }
.pdf-print-preview { display: flex; padding: 8px; flex-direction: column; align-items: center; gap: 9px; min-width: 0; background: v-bind('token.colorFillSecondary'); border-radius: v-bind('`${token.borderRadiusSM}px`'); }
.pdf-print-paper { width: 100%; min-height: 282px; display: grid; place-items: center; overflow: hidden; }
.pdf-print-preview-sheet { position: relative; overflow: hidden; background: v-bind('token.colorWhite'); box-shadow: v-bind('token.boxShadowTertiary'); }
.pdf-print-preview-content { position: absolute; }
.pdf-print-paper.is-grayscale :deep(.pdf-raster) { filter: grayscale(1); }
@media (max-width: 540px) { .pdf-print-layout { grid-template-columns: minmax(0, 1fr); } }
</style>
