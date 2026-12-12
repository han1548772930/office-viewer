<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Alert, Checkbox, Form, FormItem, Input, InputNumber, Modal, Select } from 'antdv-next'
import type { DocumentPrintDialogRequest } from './document-print-dialog-types'
import { normalizeDocumentPrintSettings, type DocumentPrintSettings } from '../../features/document/services/document-print'
import { DOCUMENT_PRINT_RANGE_MAX_LENGTH } from '../../features/document/printing/document-print-task'
const props = defineProps<{ request: DocumentPrintDialogRequest | null; busy: boolean; error: string; progress: string; readonlyReason: string }>()
const emit = defineEmits<{ print: [settings: DocumentPrintSettings]; cancel: []; closed: [] }>()
const draft = ref(normalizeDocumentPrintSettings()), pageRanges = ref(''), composition = ref(false), localError = ref('')
const disabled = computed(() => props.busy || Boolean(props.readonlyReason))
watch(() => props.request, request => {
  if (request) {
    const { pageRanges: ranges, ...settings } = request.settings
    draft.value = settings
    pageRanges.value = ranges ?? ''
  }
  composition.value = false
  localError.value = ''
}, { immediate: true })
function print() {
  if (!props.request || disabled.value || composition.value) return
  try {
    const options = draft.value.scope === 'custom' ? { ...draft.value, pageRanges: pageRanges.value } : draft.value
    const settings = normalizeDocumentPrintSettings(options, props.request.pageCount)
    localError.value = ''
    emit('print', settings)
  }
  catch (reason) { localError.value = reason instanceof Error ? reason.message : '请检查打印设置。' }
}
</script>
<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="Boolean(request)" title="打印文档" :width="520" :mask="{ closable: false }" :focus-trigger-after-close="false" :keyboard="!composition"
    :confirm-loading="busy" :ok-button-props="{ disabled: disabled || composition }" ok-text="打印" :cancel-text="busy ? '取消准备' : '取消'" destroy-on-hidden
    @ok="print" @cancel="emit('cancel')">
    <Form v-if="request" :model="draft" layout="vertical" :disabled="disabled" @submit.prevent="print" @compositionstart="composition = true" @compositionend="composition = false">
      <Alert v-if="readonlyReason" type="warning" :title="readonlyReason" show-icon />
      <FormItem label="打印范围"><Select v-model:value="draft.scope" aria-label="文档打印范围" @update:value="localError = ''"
        :options="[{ value: 'all', label: `全部物理页（共 ${request.pageCount} 页）` }, { value: 'current', label: `当前物理页（第 ${draft.currentPage} 页）` }, { value: 'pages', label: '指定物理页范围' }, { value: 'custom', label: '自定义页码' }, { value: 'selection', label: request.drawingSelection ? '所选绘图' : request.auxiliarySelection ? '所选页眉、页脚或注释内容' : '所选正文或表格', disabled: !request.canPrintSelection }]" /></FormItem>
      <Alert v-if="draft.scope === 'selection'" type="info" :title="request.drawingSelection ? '按原页位置打印所选图片、形状、图表或完整组合，保留水印。' : request.auxiliarySelection ? '仅打印当前页的所选页眉、页脚或分隔区。注释正文选区可跨页，保留水印。' : '按原页位置打印所选正文或单元格，保留水印，省略页眉、页脚及注释正文。'" show-icon />
      <div v-if="draft.scope === 'pages'" class="print-range">
        <FormItem label="起始页"><InputNumber v-model:value="draft.startPage" :min="1" :max="request.pageCount" :precision="0" aria-label="文档打印起始页" /></FormItem>
        <FormItem label="结束页"><InputNumber v-model:value="draft.endPage" :min="draft.startPage" :max="request.pageCount" :precision="0" aria-label="文档打印结束页" /></FormItem>
      </div>
      <FormItem v-if="draft.scope === 'custom'" label="物理页码">
        <Input v-model:value="pageRanges" aria-label="文档打印物理页码" :status="localError ? 'error' : undefined"
          :maxlength="DOCUMENT_PRINT_RANGE_MAX_LENGTH" placeholder="1,3-5,8-" @update:value="localError = ''" />
      </FormItem>
      <FormItem label="份数"><InputNumber v-model:value="draft.copies" :min="1" :max="999" :precision="0" aria-label="文档打印份数" /></FormItem>
      <FormItem label="颜色"><Select v-model:value="draft.color" aria-label="文档打印颜色" :options="[{ value: 'color', label: '彩色' }, { value: 'grayscale', label: '灰度' }]" /></FormItem>
      <FormItem label="页面质量"><Select v-model:value="draft.dpr" aria-label="文档打印质量" :options="[{ value: 1, label: '标准' }, { value: 2, label: '高' }, { value: 3, label: '更高' }, { value: 4, label: '最高' }]" /></FormItem>
      <FormItem><Checkbox v-model:checked="draft.reverse">从最后一页开始</Checkbox></FormItem>
      <Alert type="info" title="使用文档各节的纸张和页边距。可在浏览器打印对话框中选择打印机或保存为 PDF。" show-icon />
      <Alert v-if="progress" type="info" :title="progress" show-icon />
      <Alert v-if="error || localError" type="error" :title="error || localError" show-icon />
    </Form>
  </Modal>
</template>
<style scoped>
.print-range { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }
.print-range :deep(.ant-input-number) { width: 100%; }
</style>
