<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Alert, Button, Form, FormItem, Input, InputNumber, Modal, Progress, Select, Upload, type UploadFile } from 'antdv-next'
import { FileUp } from 'lucide-vue-next'
import { pdfPageFilePlan, type PdfAppendPlacement, type PdfPageExportSelection } from './pdf-page-file-plan.ts'
import type { PdfPageFileRequest } from './use-pdf-page-files.ts'

const props = defineProps<{
  request?: PdfPageFileRequest; busy: boolean; finished: boolean; error: string; warnings: readonly string[]
  exported: number; exportTotal: number; appended: number; ready: boolean
}>()
const emit = defineEmits<{
  append: [files: readonly File[], placement: PdfAppendPlacement]
  prepare: [groups?: readonly (readonly string[])[]]
  download: []
  cancel: []
  close: []
  closed: []
}>()
const fileList = ref<UploadFile[]>([])
const fieldsId = useId()
const placement = ref<PdfAppendPlacement>('end')
const scope = ref<PdfPageExportSelection['scope']>('current')
const ranges = ref('')
const groupSize = ref<number | null>(1)
const validation = ref('')
const composing = ref(false)
const files = computed(() => fileList.value.flatMap(item => item instanceof File ? [item] : item.originFileObj ? [item.originFileObj] : []))
const reference = computed(() => (props.request?.pages.findIndex(page => page.id === props.request?.reference) ?? -1) + 1)
const placements = computed(() => [
  { label: `第 ${reference.value} 页之前`, value: 'before', disabled: !reference.value },
  { label: `第 ${reference.value} 页之后`, value: 'after', disabled: !reference.value },
  { label: '文档末尾', value: 'end' },
])
const scopes = computed(() => [{ label: '当前页', value: 'current' }, { label: '指定页码', value: 'custom' }, { label: '全部页面', value: 'all' },
  ...(props.request?.pageIds ? [{ value: 'selection', label: `所选页面（${props.request.pageIds.length} 页）` }] : []),
  { label: '奇数页', value: 'odd' }, { label: '偶数页', value: 'even', disabled: (props.request?.pages.length ?? 0) < 2 }])
const fileError = computed(() => files.value.length > 32 ? '一次最多合并 32 个 PDF 文件。' : files.value.some(file => !file.size) ? '请选择非空的 PDF 文件。' : '')
const title = computed(() => props.request?.mode === 'append' ? '从 PDF 插入页面' : props.request?.mode === 'split' ? '拆分 PDF' : '提取 PDF 页面')
const okLabel = computed(() => {
  if (props.finished) return '完成'
  if (props.ready) return props.request?.mode === 'split' ? `下载第 ${props.exported + 1} 份` : '下载'
  if (props.exportTotal) return '继续处理'
  if (props.request?.mode === 'append') return '插入'
  if (props.request?.mode === 'split') return '开始拆分'
  return '提取并下载'
})
watch(() => props.request, request => {
  fileList.value = []
  placement.value = request?.placement ?? 'end'
  scope.value = request?.pageIds ? 'selection' : request?.mode === 'split' ? 'all' : 'current'
  ranges.value = ''
  groupSize.value = 1
  validation.value = ''
  composing.value = false
})

function confirm(): void {
  const request = props.request
  if (!request || props.busy || composing.value) return
  if (props.finished) { emit('close'); return }
  if (props.ready) { emit('download'); return }
  if (request.mode === 'append') {
    if (files.value.length && !fileError.value) emit('append', files.value, placement.value)
    return
  }
  if (props.exportTotal) { emit('prepare'); return }
  try {
    if (request.mode === 'split' && groupSize.value == null) throw new RangeError('请输入每份页数。')
    const groups = pdfPageFilePlan(request.pages, request.reference, { scope: scope.value, ranges: ranges.value, pageIds: request.pageIds,
      groupSize: request.mode === 'split' ? groupSize.value ?? undefined : undefined })
    validation.value = ''
    emit('prepare', groups)
  } catch (reason) { validation.value = reason instanceof Error ? reason.message : '页码范围无效。' }
}

function cancel(): void {
  if (composing.value) return
  if (props.busy) emit('cancel')
  else emit('close')
}
</script>

<template>
  <Modal :open="!!request" :title="title" width="min(490px, calc(100vw - 24px))" :focusable="{ focusTriggerAfterClose: false }"
    :closable="{ afterClose: () => emit('closed'), disabled: composing }" :keyboard="!composing" :mask="{ closable: false }"
    :ok-text="okLabel" :cancel-text="busy ? '停止处理' : finished ? '关闭' : '取消'"
    :ok-button-props="{ loading: busy, disabled: composing || request?.mode === 'append' && !finished && (!files.length || !!fileError) }"
    destroy-on-hidden @ok="confirm" @cancel="cancel">
    <Form v-if="request" layout="vertical" @submit.prevent="confirm" @compositionstart="composing = true" @compositionend="composing = false">
      <template v-if="request.mode === 'append' && !finished">
        <FormItem label="插入位置" :html-for="`${fieldsId}-placement`"><Select :id="`${fieldsId}-placement`" v-model:value="placement" :options="placements" :virtual="false" :disabled="busy" /></FormItem>
        <FormItem label="PDF 文件" :validate-status="fileError ? 'error' : undefined" :help="fileError || undefined">
          <Upload v-model:file-list="fileList" accept=".pdf,application/pdf" multiple :before-upload="() => false" :disabled="busy" list-type="text">
            <Button :disabled="busy"><template #icon><FileUp :size="16" /></template>选择 PDF 文件</Button>
          </Upload>
        </FormItem>
      </template>
      <template v-else-if="request.mode !== 'append' && !exportTotal">
        <FormItem label="页码范围" :html-for="`${fieldsId}-scope`"><Select :id="`${fieldsId}-scope`" v-model:value="scope" :options="scopes" :virtual="false" /></FormItem>
        <FormItem v-if="scope === 'custom'" label="页码"><Input v-model:value="ranges" :maxlength="2048" aria-label="输出页码" placeholder="1,3-5,8-" /></FormItem>
        <FormItem v-if="request.mode === 'split'" label="每份页数"><InputNumber v-model:value="groupSize" :min="1" :max="request.pages.length" :precision="0" aria-label="每份页数" /></FormItem>
      </template>
      <template v-if="exportTotal">
        <Progress v-if="request.mode === 'split'" :percent="Math.round(exported * 100 / exportTotal)" :show-info="false" />
        <div role="status" aria-live="polite">
          <template v-if="request.mode === 'split'">已发起 {{ exported }} / {{ exportTotal }} 份下载</template>
          <template v-if="busy">{{ request.mode === 'split' ? `，正在生成第 ${exported + 1} 份` : '正在提取页面' }}</template>
          <template v-else-if="ready && request.mode === 'split'">，第 {{ exported + 1 }} 份已生成</template>
          <template v-else-if="finished && request.mode === 'extract'">已发起 PDF 下载</template>
        </div>
      </template>
      <div v-if="request.mode === 'append' && (busy || finished)" role="status" aria-live="polite">{{ finished ? `已插入 ${appended} 页` : '正在合并 PDF' }}</div>
      <Alert v-if="validation || error" type="error" :title="validation || error" show-icon />
      <Alert v-if="warnings.length" type="warning" title="合并诊断" show-icon>
        <template #description><ul class="pdf-merge-warnings"><li v-for="(warning, index) in warnings" :key="index">{{ warning }}</li></ul></template>
      </Alert>
    </Form>
  </Modal>
</template>

<style scoped>
.pdf-merge-warnings { margin: 0; padding-inline-start: 1.2em; max-height: 180px; overflow: auto; overflow-wrap: anywhere; }
</style>
