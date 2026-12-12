<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Alert, Checkbox, Form, FormItem, Input, InputNumber, Modal, Progress, Select } from 'antdv-next'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { pdfPageFilePlan, type PdfPageExportSelection } from './pdf-page-file-plan.ts'
import type { PdfOcrSelection } from './use-pdf-ocr.ts'

export interface PdfOcrLanguage { readonly value: string; readonly label: string }

const props = defineProps<{
  request?: Readonly<{ pages: readonly PdfPage[]; pageId: string }>
  languages: readonly PdfOcrLanguage[]
  modes: Readonly<{ searchable: boolean; editable: boolean }>
  busy: boolean
  progress?: Readonly<{ completed: number; total: number }>
  error: string
}>()
const emit = defineEmits<{ recognize: [selection: PdfOcrSelection]; close: []; closed: [] }>()
const id = useId()
const scopes = computed(() => [{ label: '当前页', value: 'current' }, { label: '全部页面', value: 'all' }, { label: '指定页码', value: 'custom' },
  { label: '奇数页', value: 'odd' }, { label: '偶数页', value: 'even', disabled: (props.request?.pages.length ?? 0) < 2 }])
const defaults = () => ({
  scope: 'current' as PdfPageExportSelection['scope'],
  ranges: '',
  languages: props.languages.find(option => option.value === 'eng') ? ['eng'] : props.languages.slice(0, 1).map(option => option.value),
  dpi: 200 as number | null,
  mode: props.modes.searchable ? 'searchable' as const : 'editable' as const,
})
const draft = ref(defaults())
const validation = ref('')
const composing = ref(false)
const percent = computed(() => props.progress?.total ? Math.round(props.progress.completed * 100 / props.progress.total) : 0)
const modes = computed(() => [{ value: 'searchable', label: '添加可搜索文字层', disabled: !props.modes.searchable },
  { value: 'editable', label: '下载可编辑文字副本', disabled: !props.modes.editable }])

watch(() => props.request, () => { draft.value = defaults(); validation.value = ''; composing.value = false })
watch(() => props.languages, available => {
  const supported = new Set(available.map(({ value }) => value))
  draft.value.languages = draft.value.languages.filter(language => supported.has(language))
})

function setLanguage(language: string, selected: boolean): void {
  const selectedLanguages = new Set(draft.value.languages)
  if (selected) selectedLanguages.add(language)
  else selectedLanguages.delete(language)
  draft.value.languages = props.languages.filter(option => selectedLanguages.has(option.value)).map(({ value }) => value)
  validation.value = ''
}

function confirm(): void {
  const request = props.request
  if (!request || props.busy || composing.value) return
  const { languages, dpi, scope, ranges, mode } = draft.value
  if (!props.modes[mode]) return
  if (!languages.length) { validation.value = '请选择至少一种识别语言。'; return }
  if (dpi === null || !Number.isSafeInteger(dpi) || dpi < 72 || dpi > 400) {
    validation.value = '请输入 72 至 400 之间的分辨率。'
    return
  }
  if (scope === 'custom' && !ranges.trim()) { validation.value = '请输入要识别的页码范围。'; return }
  try {
    const [pageIds] = pdfPageFilePlan(request.pages, request.pageId, { scope, ranges })
    if (!pageIds?.length) return
    validation.value = ''
    emit('recognize', { pageIds, languages, dpi, mode })
  } catch (reason) { validation.value = reason instanceof Error ? reason.message : '页码范围无效。' }
}
</script>

<template>
  <Modal :open="!!request" title="识别 PDF 文字" width="min(440px, calc(100vw - 24px))"
    :focusable="{ focusTriggerAfterClose: false }" :closable="{ afterClose: () => emit('closed'), disabled: composing }"
    :mask="{ closable: false }" :keyboard="!composing"
    :ok-button-props="{ loading: busy, disabled: composing || !modes.find(option => option.value === draft.mode && !option.disabled) }" :cancel-button-props="{ disabled: composing }"
    :ok-text="draft.mode === 'editable' ? '识别并下载副本' : '生成可搜索文字'" :cancel-text="busy ? '取消识别' : '取消'" destroy-on-hidden
    @ok="confirm" @cancel="() => { if (!composing) emit('close') }">
    <Form v-if="request" :model="draft" layout="vertical" :disabled="busy"
      @finish="confirm" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem label="识别页码" :html-for="`${id}-ocr-scope`">
        <Select :id="`${id}-ocr-scope`" v-model:value="draft.scope" :options="scopes" :virtual="false" />
      </FormItem>
      <FormItem label="输出" :html-for="`${id}-ocr-mode`">
        <Select :id="`${id}-ocr-mode`" v-model:value="draft.mode" :options="modes" :virtual="false" />
      </FormItem>
      <FormItem v-if="draft.scope === 'custom'" label="页码" :html-for="`${id}-ocr-pages`">
        <Input :id="`${id}-ocr-pages`" v-model:value="draft.ranges" placeholder="1,3-5,8-" :maxlength="2048" />
      </FormItem>
      <FormItem label="识别语言">
        <div class="pdf-ocr-languages" role="group" aria-label="识别语言">
          <Checkbox v-for="{ value, label } in languages" :key="value" :checked="draft.languages.includes(value)"
            @update:checked="checked => setLanguage(value, checked)">{{ label }}</Checkbox>
        </div>
      </FormItem>
      <FormItem label="分辨率" :html-for="`${id}-ocr-dpi`">
        <InputNumber :id="`${id}-ocr-dpi`" v-model:value="draft.dpi" :min="72" :max="400" :precision="0" suffix="dpi" aria-label="识别分辨率" />
      </FormItem>
      <div v-if="busy && progress" role="status" aria-live="polite">
        已识别 {{ progress.completed }} / {{ progress.total }} 页
        <Progress :percent="percent" :show-info="false" />
      </div>
      <Alert v-if="validation || error" type="error" :title="validation || error" show-icon />
    </Form>
  </Modal>
</template>

<style scoped>
.pdf-ocr-languages { display: flex; flex-wrap: wrap; gap: 6px 12px; }
</style>
