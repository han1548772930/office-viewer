<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Alert, Checkbox, Form, FormItem, Input, InputNumber, Modal, Select } from 'antdv-next'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { nativePdfDownload, pdfDownloadRequiresCopy, type PdfArchiveTags, type PdfDownloadFormat } from '../../features/pdf/pdf-download-model.ts'
import { pdfPageFilePlan, type PdfPageExportSelection } from './pdf-page-file-plan.ts'

export interface PdfDownloadRequest { readonly pageIds?: readonly string[]; readonly pages: readonly PdfPage[]; readonly pageId: string }
export interface PdfDownloadSelection {
  archiveTags?: PdfArchiveTags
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
  tagged: false, language: '', pageLanguages: new Map<string, string>(), sectionTitles: new Map<string, string>(),
  descriptions: new Map<string, string>(), actualTexts: new Map<string, string>(), descriptionPage: '',
  dpi: Math.max(props.minimumDpi, Math.min(150, props.maximumDpi)) as number | null, quality: 90 as number | null, includeAnnotations: true })
const draft = ref(defaults())
const validation = ref(''), composing = ref(false)
const rasterized = computed(() => draft.value.format === 'png' || draft.value.format === 'jpg' || draft.value.format === 'pdfa')
const descriptionOptions = computed(() => {
  const request = props.request
  if (!request || !draft.value.tagged || draft.value.format !== 'pdfa') return []
  try {
    const [ids] = pdfPageFilePlan(request.pages, request.pageId, { scope: draft.value.scope, ranges: draft.value.ranges, pageIds: request.pageIds })
    const numbers = new Map(request.pages.map((page, index) => [page.id, index + 1]))
    return (ids ?? []).map(value => ({ value, label: `第 ${numbers.get(value)} 页` }))
  } catch { return [] }
})
const descriptionId = computed({
  get: () => descriptionOptions.value.find(item => item.value === draft.value.descriptionPage)?.value ?? descriptionOptions.value[0]?.value,
  set: (value: string | undefined) => { draft.value.descriptionPage = value ?? '' },
})
const description = computed({
  get: () => draft.value.descriptions.get(descriptionId.value ?? '') ?? '',
  set: (value: string) => { if (descriptionId.value) draft.value.descriptions.set(descriptionId.value, value) },
})
const pageLanguage = computed({
  get: () => draft.value.pageLanguages.get(descriptionId.value ?? '') ?? '',
  set: (value: string) => { if (descriptionId.value) draft.value.pageLanguages.set(descriptionId.value, value) },
})
const sectionTitle = computed({
  get: () => draft.value.sectionTitles.get(descriptionId.value ?? '') ?? '',
  set: (value: string) => { if (descriptionId.value) draft.value.sectionTitles.set(descriptionId.value, value) },
})
const actualText = computed({
  get: () => draft.value.actualTexts.get(descriptionId.value ?? '') ?? '',
  set: (value: string) => { if (descriptionId.value) draft.value.actualTexts.set(descriptionId.value, value) },
})
watch(() => props.request, () => { draft.value = defaults(); validation.value = ''; composing.value = false })
watch(() => props.canCopy, allowed => { if (!allowed && pdfDownloadRequiresCopy(draft.value.format)) { draft.value = defaults(); validation.value = '' } })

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
    let archiveTags: PdfArchiveTags | undefined
    if (format === 'pdfa' && draft.value.tagged) {
      const missing = pageIds.find(pageId => !draft.value.descriptions.get(pageId)?.trim())
      if (missing) { descriptionId.value = missing; throw new TypeError('请填写当前归档页的替代文本。') }
      archiveTags = { language: draft.value.language.trim(), pages: pageIds.map(pageId => {
        const text = draft.value.actualTexts.get(pageId)
        const language = draft.value.pageLanguages.get(pageId)?.trim()
        const title = draft.value.sectionTitles.get(pageId)?.trim()
        return { pageId, altText: draft.value.descriptions.get(pageId)!, ...(text && { actualText: text }),
          ...(language && { language }), ...(title && { sectionTitle: title }) }
      }) }
      nativePdfDownload(format, request.pages, { pageIds, archiveTags })
    }
    validation.value = ''
    emit('download', { format, pageIds, ...(archiveTags ? { archiveTags } : {}), ...(rasterized.value ? { dpi: dpi ?? undefined, includeAnnotations,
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
      <template v-if="draft.format === 'pdfa'">
        <FormItem><Checkbox v-model:checked="draft.tagged">带标签的页面影像（PDF/A-2a 实验选项）</Checkbox></FormItem>
        <template v-if="draft.tagged">
          <Alert type="info" title="每页按一张图像归档，请逐页描述全部重要内容。不会恢复原文的段落和表格结构。" show-icon />
          <FormItem label="归档语言"><Input v-model:value="draft.language" :maxlength="63" placeholder="zh-CN" aria-label="归档语言" /></FormItem>
          <FormItem label="描述页面" :html-for="`${id}-description`"><Select :id="`${id}-description`" v-model:value="descriptionId" :options="descriptionOptions" /></FormItem>
          <FormItem label="页面语言（可选）"><Input :key="'lang-' + descriptionId" v-model:value="pageLanguage" :disabled="busy || !descriptionId" :maxlength="63" :placeholder="draft.language" aria-label="页面语言" /></FormItem>
          <FormItem label="新章节标题（可选）"><Input :key="'section-' + descriptionId" v-model:value="sectionTitle" :disabled="busy || !descriptionId" :maxlength="8192" aria-label="新章节标题" /></FormItem>
          <FormItem label="替代文本"><Input.TextArea :key="descriptionId" v-model:value="description" :disabled="busy || !descriptionId" :maxlength="8192" :rows="3" aria-label="替代文本" /></FormItem>
          <FormItem label="页面正文（可选）"><Input.TextArea :key="'text-' + descriptionId" v-model:value="actualText" :disabled="busy || !descriptionId" :maxlength="8192" :rows="3" aria-label="页面正文" /></FormItem>
        </template>
      </template>
      <Alert v-if="validation || error" type="error" :title="validation || error" show-icon />
    </Form>
  </Modal>
</template>
