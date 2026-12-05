<script setup lang="ts">
import { computed, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Checkbox, Form, FormItem, Input, Modal, Progress, Select, Table, TextArea, Upload } from 'antdv-next'
import type { SheetXmlImportDraft, SheetXmlImportRequest } from './use-sheet-xml-import.ts'
import type { SheetXmlDateOrder } from '../../features/sheet-workbench/sheet-xml-import.ts'
import { sheetTextImportDestination, type SheetTextImportPreview } from '../../features/sheet-workbench/sheet-text-import.ts'
import { validateSheetName } from '../../features/sheet-workbench/sheet-workbench.ts'
import { dataPanelAddress } from '../../features/sheet-sort-filter/sheet-data-panel-state.ts'
const props = defineProps<{ request: SheetXmlImportRequest; preview?: SheetTextImportPreview; busy: boolean; editable: boolean; progress: number }>()
const emit = defineEmits<{ preview: [draft: SheetXmlImportDraft]; submit: [overwrite: boolean]; change: []; cancel: [] }>()
const sourceType = ref<'file' | 'url' | 'text'>('file'), file = shallowRef<File>(), url = ref(''), text = ref(''), encoding = ref('auto')
const dateOrder = ref<SheetXmlDateOrder>('iso')
const destination = ref<'existing' | 'new'>('existing'), address = ref('A1'), name = ref(''), overwrite = ref(false), composing = ref(false)
const disabled = computed(() => props.busy || !props.editable || composing.value)
const error = computed(() => {
  try { if (destination.value === 'existing') sheetTextImportDestination(address.value)
    else if (name.value) { const valid = validateSheetName(name.value, []); if (!valid.valid) return valid.message }
    return ''
  } catch (failure) { return failure instanceof Error ? failure.message : '导入设置无效。' }
})
watch(() => props.request, value => {
  address.value = dataPanelAddress(value.range); destination.value = value.newWorksheet ? 'new' : 'existing'; name.value = value.name ?? ''
  dateOrder.value = value.dateOrder ?? 'iso'
  sourceType.value = value.text === undefined ? 'file' : 'text'; text.value = value.text ?? ''; file.value = undefined; url.value = ''; encoding.value = 'auto'; overwrite.value = false
}, { immediate: true })
watch([sourceType, file, url, text, encoding, destination, address, name, dateOrder], () => { overwrite.value = false; emit('change') })
function selectFile(value: File): false { file.value = value; return false }
function loadPreview() {
  if (disabled.value || error.value) return
  const source = sourceType.value === 'file' ? file.value : sourceType.value === 'url' ? url.value.trim() : text.value
  if (source === undefined || sourceType.value === 'url' && !source) return
  emit('preview', { source, sourceType: sourceType.value, encoding: encoding.value, newWorksheet: destination.value === 'new', name: name.value || undefined, dateOrder: dateOrder.value,
    range: destination.value === 'new' ? { startRow: 0, endRow: 0, startCol: 0, endCol: 0 } : sheetTextImportDestination(address.value) })
}
const columns = computed(() => Array.from({ length: Math.min(12, props.preview?.columnCount ?? 0) }, (_, index) => ({ title: `第 ${index + 1} 列`, dataIndex: `c${index}`, width: 140, ellipsis: true })))
const rows = computed(() => props.preview?.rows.map((values, key) => ({ key, ...Object.fromEntries(values.map((value, index) => [`c${index}`, value])) })) ?? [])
</script>
<template>
  <Modal open title="从 XML 导入" :width="800" :footer="null" :keyboard="!composing" :mask="{ closable: false }" @cancel="!composing && emit('cancel')">
    <Form layout="vertical" :disabled="busy || !editable" @submit.prevent="loadPreview" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem label="数据来源" name="sourceType"><Select v-model:value="sourceType" aria-label="XML 数据来源" :options="[{ label: '文件', value: 'file' }, { label: 'URL', value: 'url' }, { label: '文本', value: 'text' }]" /></FormItem>
      <FormItem v-if="sourceType === 'file'" label="XML 文件" name="file"><Upload :show-upload-list="false" :before-upload="selectFile" :disabled="disabled" accept=".xml,application/xml,text/xml"><Button :disabled="disabled">选择 XML 文件</Button></Upload> {{ file?.name }}</FormItem>
      <FormItem v-else-if="sourceType === 'url'" label="文件 URL" name="url"><Input v-model:value="url" aria-label="XML 文件 URL" placeholder="https://…" /></FormItem>
      <FormItem v-else label="XML 数据" name="text"><TextArea v-model:value="text" aria-label="XML 数据" :rows="6" /></FormItem>
      <FormItem v-if="sourceType !== 'text'" label="字符编码" name="encoding"><Select v-model:value="encoding" aria-label="XML 字符编码" :options="[
        { label: '自动（BOM / UTF-8）', value: 'auto' }, { label: 'UTF-8', value: 'utf-8' }, { label: 'UTF-16 LE', value: 'utf-16le' },
        { label: 'UTF-16 BE', value: 'utf-16be' }, { label: '简体中文 GB18030', value: 'gb18030' }, { label: '西欧 Windows-1252', value: 'windows-1252' }]" /></FormItem>
      <FormItem label="日期识别" name="dateOrder"><Select v-model:value="dateOrder" aria-label="XML 日期顺序" :options="[
        { label: '仅识别 ISO 日期（默认）', value: 'iso' }, { label: '日 / 月 / 年', value: 'dmy' },
        { label: '月 / 日 / 年', value: 'mdy' }, { label: '年 / 月 / 日', value: 'ymd' }]" /></FormItem>
      <FormItem label="导入目标" name="destination"><Select v-model:value="destination" aria-label="XML 导入目标" :options="[{ label: '现有工作表', value: 'existing' }, { label: '新工作表', value: 'new' }]" /></FormItem>
      <FormItem v-if="destination === 'existing'" label="目标起始单元格" name="address"><Input v-model:value="address" aria-label="XML 目标起始单元格" /></FormItem>
      <FormItem v-else label="新工作表名称（可留空）" name="name"><Input v-model:value="name" aria-label="XML 新工作表名称" /></FormItem>
      <Alert v-if="error" type="error" :message="error" show-icon />
      <FormItem v-if="preview" label="数据预览" name="preview"><Table size="small" :columns="columns" :data-source="rows" :pagination="false" :scroll="{ x: 'max-content', y: 200 }" /><p>{{ preview.rowCount }} 行 × {{ preview.columnCount }} 列；预览前 20 行、12 列。</p></FormItem>
      <FormItem v-if="preview?.overwriteCount" name="overwrite"><Checkbox v-model:checked="overwrite">确认覆盖 {{ preview.overwriteCount }} 个非空单元格</Checkbox></FormItem>
      <Progress v-if="busy" :percent="progress" />
      <div class="xml-import-actions"><Button :disabled="composing" @click="emit('cancel')">{{ busy ? '取消处理' : '取消' }}</Button><Button html-type="submit" :disabled="disabled || !!error">读取并预览</Button><Button type="primary" :disabled="disabled || !!error || !preview || !!preview.overwriteCount && !overwrite" @click="emit('submit', overwrite)">导入</Button></div>
    </Form>
  </Modal>
</template>
<style scoped>
.xml-import-actions { display: flex; gap: 12px; justify-content: flex-end; }
</style>
