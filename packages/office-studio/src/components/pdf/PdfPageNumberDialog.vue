<script setup lang="ts">
import { Alert, Button, Form, FormItem, Input, InputNumber, Modal, Select, Space } from 'antdv-next'
import { computed, reactive, ref, useId, watch } from 'vue'
import { DEFAULT_PDF_PAGE_NUMBER_SETTINGS, selectPdfPageNumberIds, type PdfPageNumberChange, type PdfPageNumberScope,
  type PdfPageNumberSettings, type PdfPageNumberTarget } from '../../features/pdf/pdf-page-numbering.ts'

const props = defineProps<{ request?: PdfPageNumberTarget; busy?: boolean; locked?: boolean; error?: string }>()
const emit = defineEmits<{ change: [change: PdfPageNumberChange]; close: []; closed: [] }>()
const fieldId = useId()
const draft = reactive<{
  scope: PdfPageNumberScope
  ranges: string
  start: number | null
  position: PdfPageNumberSettings['position']
  format: PdfPageNumberSettings['format']
  fontSize: number | null
}>({ scope: 'all', ranges: '', ...DEFAULT_PDF_PAGE_NUMBER_SETTINGS })
const composing = ref(false)
const validation = ref('')
const scopes = computed(() => [
  { label: '全部页面', value: 'all' },
  { label: '当前页', value: 'current', disabled: !props.request?.currentPageId },
  { label: '已选页面', value: 'selection', disabled: !props.request?.selectedPageIds?.length },
  { label: '指定页码', value: 'custom' },
])
const positions = [
  { label: '页眉左侧', value: 'header-left' },
  { label: '页眉居中', value: 'header-center' },
  { label: '页眉右侧', value: 'header-right' },
  { label: '页脚左侧', value: 'footer-left' },
  { label: '页脚居中', value: 'footer-center' },
  { label: '页脚右侧', value: 'footer-right' },
]
const formats = [
  { label: '1, 2, 3', value: 'decimal' },
  { label: '- 1 -, - 2 -, - 3 -', value: 'decimalDash' },
  { label: 'I, II, III', value: 'upperRoman' },
  { label: 'i, ii, iii', value: 'lowerRoman' },
  { label: 'A, B, C', value: 'upperLetter' },
  { label: 'a, b, c', value: 'lowerLetter' },
]
const disabled = computed(() => !!props.busy || props.locked || composing.value || !props.request?.pages.length)

watch(() => props.request, request => {
  Object.assign(draft, DEFAULT_PDF_PAGE_NUMBER_SETTINGS, {
    scope: request?.selectedPageIds?.length ? 'selection' : 'all', ranges: '',
  })
  validation.value = ''
  composing.value = false
}, { immediate: true })

function submit(type: PdfPageNumberChange['type']): void {
  const request = props.request
  if (!request || disabled.value) return
  try {
    const pageIds = selectPdfPageNumberIds(request, draft.scope, draft.ranges)
    const { start, position, format, fontSize } = draft
    if (type === 'apply' && (start === null || fontSize === null)) throw new RangeError('请输入起始页码和字号。')
    validation.value = ''
    if (type === 'remove') emit('change', { type, pageIds })
    else if (start !== null && fontSize !== null) emit('change', { type, pageIds, settings: { start, position, format, fontSize } })
  } catch (reason) {
    validation.value = reason instanceof Error ? reason.message : 'PDF 页码范围无效。'
  }
}

function close(): void {
  if (!composing.value && !props.busy) emit('close')
}
</script>

<template>
  <Modal :open="!!request" title="PDF 页码" width="min(480px, calc(100vw - 24px))" :mask="{ closable: false }"
    :focusable="{ focusTriggerAfterClose: false }" :closable="{ disabled: !!busy || composing, afterClose: () => emit('closed') }"
    :keyboard="!busy && !composing" destroy-on-hidden @cancel="close">
    <Form v-if="request" layout="vertical" @submit.prevent="submit('apply')"
      @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem label="页面范围" :html-for="`${fieldId}-scope`">
        <Select :id="`${fieldId}-scope`" v-model:value="draft.scope" :options="scopes" :virtual="false" :disabled="busy" />
      </FormItem>
      <FormItem v-if="draft.scope === 'custom'" label="页码范围" :html-for="`${fieldId}-range`">
        <Input :id="`${fieldId}-range`" v-model:value="draft.ranges" :maxlength="2048" placeholder="1,3-5,8-" :disabled="busy" />
      </FormItem>
      <div class="pdf-page-number-fields">
        <FormItem label="起始页码" :html-for="`${fieldId}-start`">
          <InputNumber :id="`${fieldId}-start`" v-model:value="draft.start" :min="1" :max="Number.MAX_SAFE_INTEGER"
            :precision="0" :disabled="busy" />
        </FormItem>
        <FormItem label="编号格式" :html-for="`${fieldId}-format`">
          <Select :id="`${fieldId}-format`" v-model:value="draft.format" :options="formats" :virtual="false" :disabled="busy" />
        </FormItem>
        <FormItem label="位置" :html-for="`${fieldId}-position`">
          <Select :id="`${fieldId}-position`" v-model:value="draft.position" :options="positions" :virtual="false" :disabled="busy" />
        </FormItem>
        <FormItem label="字号（pt）" :html-for="`${fieldId}-size`">
          <InputNumber :id="`${fieldId}-size`" v-model:value="draft.fontSize" :min="1" :max="288" :step="0.5" :disabled="busy" />
        </FormItem>
      </div>
      <Alert v-if="validation || error" type="error" :title="validation || error" show-icon />
    </Form>
    <template #footer>
      <Space>
        <Button danger :disabled="disabled" @click="submit('remove')">移除页码</Button>
        <Button :disabled="busy || composing" @click="close">取消</Button>
        <Button type="primary" :loading="busy" :disabled="disabled" @click="submit('apply')">应用</Button>
      </Space>
    </template>
  </Modal>
</template>

<style scoped>
.pdf-page-number-fields { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); column-gap: 12px; }
.pdf-page-number-fields :deep(.ant-input-number) { inline-size: 100%; }
</style>
