<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Alert, Checkbox, Form, FormItem, Input, InputNumber, Modal, Select } from 'antdv-next'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { pdfDownloadRequiresCopy, type PdfDownloadFormat } from '../../features/pdf/pdf-download-model.ts'
import { pdfPageFilePlan, type PdfPageExportSelection } from './pdf-page-file-plan.ts'

export interface PdfDownloadRequest { readonly pageIds?: readonly string[]; readonly pages: readonly PdfPage[]; readonly pageId: string }
export interface PdfDownloadSelection {
  format: PdfDownloadFormat; pageIds: readonly string[]; dpi?: number; quality?: number; includeAnnotations?: boolean
}

const props = defineProps<{ request?: PdfDownloadRequest; canCopy: boolean; busy: boolean; error: string; minimumDpi: number; maximumDpi: number }>()
const emit = defineEmits<{ download: [settings: PdfDownloadSelection]; close: []; closed: [] }>()
const id = useId()
const outputs = [
  { value: 'txt', label: 'TXT' },
  { value: 'rtf', label: 'RTF' },
  { value: 'docx', label: 'DOCX' },
  { value: 'pdfa', label: 'PDF/A-2b' },
  { value: 'png', label: 'PNG' },
  { value: 'jpg', label: 'JPG' },
] as const satisfies readonly { value: PdfDownloadFormat; label: string }[]
const formats = computed(() => outputs.map(option => ({ ...option, disabled: !props.canCopy && pdfDownloadRequiresCopy(option.value) })))
const scopes = computed(() => [{ label: '全部页面', value: 'all' }, { label: '当前页', value: 'current' }, { label: '指定页码', value: 'custom' },
  ...(props.request?.pageIds ? [{ value: 'selection', label: `所选页面（${props.request.pageIds.length} 页）` }] : []),
  { label: '奇数页', value: 'odd' }, { label: '偶数页', value: 'even', disabled: (props.request?.pages.length ?? 0) < 2 }])
const defaults = () => ({ format: (props.canCopy ? 'txt' : 'png') as PdfDownloadFormat, scope: (props.request?.pageIds ? 'selection' : 'all') as PdfPageExportSelection['scope'], ranges: '',
  dpi: Math.max(props.minimumDpi, Math.min(150, props.maximumDpi)) as number | null, quality: 90 as number | null, includeAnnotations: true })
const draft = ref(defaults())
const validation = ref(''), composing = ref(false)
const rasterized = computed(() => draft.value.format === 'png' || draft.value.format === 'jpg' || draft.value.format === 'pdfa')
watch(() => props.request, () => { draft.value = defaults(); validation.value = ''; composing.value = false })
watch(() => props.canCopy, allowed => { if (!allowed && pdfDownloadRequiresCopy(draft.value.format)) draft.value.format = 'png' })

function confirm(): void {
  const request = props.request
  if (!request || props.busy || composing.value) return
  const { format, scope, ranges, dpi, quality, includeAnnotations } = draft.value
  if (pdfDownloadRequiresCopy(format) && !props.canCopy) return
  try {
    const [pageIds] = pdfPageFilePlan(request.pages, request.pageId, { scope, ranges, pageIds: request.pageIds })
    if (!pageIds) return
    if (rasterized.value && (dpi == null || !Number.isSafeInteger(dpi) || dpi < props.minimumDpi || dpi > props.maximumDpi
      || format === 'jpg' && (quality == null || !Number.isSafeInteger(quality) || quality < 1 || quality > 100))) {
      validation.value = format === 'jpg' ? '请输入有效的分辨率和 JPG 质量。' : '请输入有效的分辨率。'
      return
    }
    validation.value = ''
    emit('download', { format, pageIds, ...(rasterized.value ? { dpi: dpi ?? undefined, includeAnnotations,
      ...(format === 'jpg' ? { quality: quality ?? undefined } : {}) } : {}) })
  } catch (reason) { validation.value = reason instanceof Error ? reason.message : '页码范围无效。' }
}
</script>

<template>
  <Modal :open="!!request" title="下载 PDF 内容" width="min(440px, calc(100vw - 24px))" :focusable="{ focusTriggerAfterClose: false }"
    :closable="{ afterClose: () => emit('closed'), disabled: composing }" :keyboard="!composing" :mask="{ closable: false }"
    :ok-button-props="{ loading: busy, disabled: composing }" :cancel-button-props="{ disabled: composing }"
    ok-text="导出并下载" :cancel-text="busy ? '取消导出' : '取消'" destroy-on-hidden @ok="confirm" @cancel="() => { if (!composing) emit('close') }">
    <Form v-if="request" :model="draft" layout="vertical" :disabled="busy" @submit.prevent="confirm" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem label="文件格式" :html-for="`${id}-format`"><Select :id="`${id}-format`" v-model:value="draft.format" :options="formats" :virtual="false" /></FormItem>
      <FormItem label="页码范围" :html-for="`${id}-scope`"><Select :id="`${id}-scope`" v-model:value="draft.scope" :options="scopes" :virtual="false" /></FormItem>
      <FormItem v-if="draft.scope === 'custom'" label="页码"><Input v-model:value="draft.ranges" :maxlength="2048" placeholder="1,3-5,8-" aria-label="下载页码" /></FormItem>
      <template v-if="rasterized">
        <FormItem label="分辨率"><InputNumber v-model:value="draft.dpi" :min="minimumDpi" :max="maximumDpi" :precision="0" suffix="dpi" aria-label="图片分辨率" /></FormItem>
        <FormItem v-if="draft.format === 'jpg'" label="图片质量"><InputNumber v-model:value="draft.quality" :min="1" :max="100" :precision="0" suffix="%" aria-label="JPG 质量" /></FormItem>
        <FormItem><Checkbox v-model:checked="draft.includeAnnotations">{{ draft.format === 'pdfa' ? '归档批注和标记的外观' : '保留批注和标记' }}</Checkbox></FormItem>
      </template>
      <Alert v-if="validation || error" type="error" :title="validation || error" show-icon />
    </Form>
  </Modal>
</template>
