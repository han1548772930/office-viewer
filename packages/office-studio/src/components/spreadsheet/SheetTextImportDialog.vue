<script setup lang="ts">
import { computed, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Checkbox, CheckboxGroup, Form, FormItem, Input, Modal, Progress, Select, Table, Upload } from 'antdv-next'
import type { SheetTextImportDraft, SheetTextImportRequest } from './use-sheet-text-import.ts'
import { sheetTextImportDestination, type SheetTextImportPreview } from '../../features/sheet-workbench/sheet-text-import.ts'
import { dataPanelAddress } from '../../features/sheet-sort-filter/sheet-data-panel-state.ts'
import { normalizeSheetTextToColumnsOptions, type SheetTextToColumnsOptions } from '../../features/sheet-workbench/sheet-text-to-columns.ts'

const props = defineProps<{ request: SheetTextImportRequest; preview?: SheetTextImportPreview; busy: boolean; editable: boolean; progress: number }>()
const emit = defineEmits<{ preview: [draft: SheetTextImportDraft]; submit: [overwrite: boolean]; change: []; cancel: [] }>()
const sourceType = ref<'file' | 'url' | 'text'>('file'), file = shallowRef<File>(), url = ref(''), text = ref(''), encoding = ref('auto')
const address = ref('A1'), auto = ref(true), delimiters = ref([2]), custom = ref(''), qualifier = ref<'"' | "'" | ''>('"'), collapse = ref(false)
const detectNumbers = ref(true), decimal = ref('.'), group = ref(','), overwrite = ref(false), composing = ref(false)
const settings = computed<SheetTextToColumnsOptions>(() => ({ ...(auto.value ? {} : { delimiter: delimiters.value.reduce((mask, flag) => mask | (flag & 31), 0), customDelimiter: custom.value, colonDelimiter: delimiters.value.includes(32) }),
  textQualifier: qualifier.value, treatMultipleDelimitersAsOne: collapse.value, detectNumbers: detectNumbers.value,
  ...(detectNumbers.value ? { decimalSeparator: decimal.value, groupSeparator: group.value } : {}) }))
const error = computed(() => {
  try { sheetTextImportDestination(address.value); normalizeSheetTextToColumnsOptions(settings.value); return '' }
  catch (failure) { return failure instanceof Error ? failure.message : '导入设置无效。' }
})
const disabled = computed(() => props.busy || !props.editable || composing.value)
watch(() => props.request, value => {
  address.value = dataPanelAddress(value.range); decimal.value = value.decimalSeparator; group.value = value.groupSeparator
  const settings = value.settings
  sourceType.value = value.text === undefined ? 'file' : 'text'; text.value = value.text ?? ''; file.value = undefined; url.value = ''; encoding.value = 'auto'
  auto.value = settings.delimiter === undefined && !settings.colonDelimiter
  delimiters.value = [1, 2, 4, 8, 16].filter(flag => (settings.delimiter ?? (settings.colonDelimiter ? 0 : 2)) & flag)
  if (settings.colonDelimiter) delimiters.value.push(32)
  custom.value = settings.customDelimiter ?? ''; qualifier.value = settings.textQualifier ?? '"'
  collapse.value = settings.treatMultipleDelimitersAsOne ?? false; detectNumbers.value = settings.detectNumbers ?? true; overwrite.value = false
}, { immediate: true })
watch([sourceType, file, url, text, encoding, address, settings], () => { overwrite.value = false; emit('change') })
function selectFile(value: File): false { file.value = value; return false }
function loadPreview() {
  if (disabled.value || error.value) return
  const source = sourceType.value === 'file' ? file.value : sourceType.value === 'url' ? url.value.trim() : text.value
  if (source === undefined || sourceType.value === 'url' && !source) return
  emit('preview', { source, sourceType: sourceType.value, encoding: encoding.value, range: sheetTextImportDestination(address.value), settings: settings.value })
}
const columns = computed(() => Array.from({ length: Math.min(12, props.preview?.columnCount ?? 0) }, (_, index) => ({ title: `第 ${index + 1} 列`, dataIndex: `c${index}`, width: 140, ellipsis: true })))
const rows = computed(() => props.preview?.rows.map((values, key) => ({ key, ...Object.fromEntries(values.map((value, index) => [`c${index}`, value])) })) ?? [])
</script>
<template>
  <Modal open title="从文本/CSV 导入" :width="800" :footer="null" :keyboard="!composing" :mask="{ closable: false }" @cancel="!composing && emit('cancel')">
    <Form layout="vertical" :disabled="busy || !editable" @submit.prevent="loadPreview" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem label="数据来源" name="sourceType"><Select v-model:value="sourceType" aria-label="数据来源" :options="[{ label: '文件', value: 'file' }, { label: 'URL', value: 'url' }, { label: '文本', value: 'text' }]" /></FormItem>
      <FormItem v-if="sourceType === 'file'" label="文本文件" name="file"><Upload :show-upload-list="false" :before-upload="selectFile" :disabled="disabled" accept=".csv,.tsv,.txt,text/*"><Button :disabled="disabled">选择文件</Button></Upload> {{ file?.name }}</FormItem>
      <FormItem v-else-if="sourceType === 'url'" label="文件 URL" name="url"><Input v-model:value="url" aria-label="文件 URL" placeholder="https://…" /></FormItem>
      <FormItem v-else label="文本数据" name="text"><Input.TextArea v-model:value="text" aria-label="文本数据" :rows="5" /></FormItem>
      <FormItem v-if="sourceType !== 'text'" label="字符编码" name="encoding"><Select v-model:value="encoding" aria-label="字符编码" :options="[
        { label: '自动（BOM / UTF-8）', value: 'auto' }, { label: 'UTF-8', value: 'utf-8' }, { label: 'UTF-16 LE', value: 'utf-16le' },
        { label: 'UTF-16 BE', value: 'utf-16be' }, { label: '简体中文 GB18030', value: 'gb18030' }, { label: '繁体中文 Big5', value: 'big5' },
        { label: '日文 Shift-JIS', value: 'shift_jis' }, { label: '西欧 Windows-1252', value: 'windows-1252' }]" /></FormItem>
      <FormItem label="目标起始单元格" name="destination"><Input v-model:value="address" aria-label="导入目标单元格" /></FormItem>
      <FormItem name="automatic"><Checkbox v-model:checked="auto">自动识别分隔符</Checkbox></FormItem>
      <FormItem v-if="!auto" label="分隔符" name="delimiters"><CheckboxGroup v-model:value="delimiters" :options="[{ label: '制表符', value: 1 }, { label: '逗号', value: 2 }, { label: '分号', value: 4 }, { label: '空格', value: 8 }, { label: '自定义', value: 16 }, { label: '冒号', value: 32 }]" /></FormItem>
      <FormItem v-if="!auto && delimiters.includes(16)" label="自定义分隔符" name="custom"><Input v-model:value="custom" aria-label="自定义分隔符" :maxlength="1" /></FormItem>
      <FormItem label="文本限定符" name="qualifier"><Select v-model:value="qualifier" aria-label="文本限定符" :options="[{ label: '双引号', value: '&quot;' }, { label: '单引号', value: &quot;'&quot; }, { label: '无', value: '' }]" /></FormItem>
      <FormItem name="collapse"><Checkbox v-model:checked="collapse">将连续分隔符视为一个</Checkbox></FormItem>
      <FormItem name="detectNumbers"><Checkbox v-model:checked="detectNumbers">识别数字</Checkbox></FormItem>
      <div v-if="detectNumbers" class="text-import-row"><FormItem label="小数分隔符" name="decimal"><Input v-model:value="decimal" aria-label="小数分隔符" :maxlength="1" /></FormItem><FormItem label="千位分隔符（可留空）" name="group"><Input v-model:value="group" aria-label="千位分隔符（可留空）" :maxlength="1" /></FormItem></div>
      <Alert v-if="error" type="error" :message="error" show-icon />
      <FormItem v-if="preview" label="数据预览" name="preview"><Table size="small" :columns="columns" :data-source="rows" :pagination="false" :scroll="{ x: 'max-content', y: 200 }" /><p>{{ preview.rowCount }} 行 × {{ preview.columnCount }} 列；预览前 20 行、12 列。</p></FormItem>
      <FormItem v-if="preview?.overwriteCount" name="overwrite"><Checkbox v-model:checked="overwrite">确认覆盖 {{ preview.overwriteCount }} 个非空单元格</Checkbox></FormItem>
      <Progress v-if="busy" :percent="Math.round(progress * 100)" />
      <div class="text-import-actions"><Button :disabled="composing" @click="emit('cancel')">{{ busy ? '取消处理' : '取消' }}</Button><Button html-type="submit" :disabled="disabled || !!error">读取并预览</Button><Button type="primary" :disabled="disabled || !!error || !preview || !!preview.overwriteCount && !overwrite" @click="emit('submit', overwrite)">导入</Button></div>
    </Form>
  </Modal>
</template>
<style scoped>
.text-import-row, .text-import-actions { display: flex; gap: 12px; }
.text-import-actions { justify-content: flex-end; }
</style>
