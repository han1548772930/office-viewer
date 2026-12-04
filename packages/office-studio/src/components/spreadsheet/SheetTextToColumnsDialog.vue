<script setup lang="ts">
import { Alert, Button, Checkbox, CheckboxGroup, Form, FormItem, Input, Modal, Progress, Select, Table, theme } from 'antdv-next'
import { computed, ref, watch } from 'vue'
import { SheetSplitDelimiterType as D, splitSheetTextToColumns, sheetTextToColumnsValue, normalizeSheetTextToColumnsOptions,
  type SheetTextToColumnsOptions } from '../../features/sheet-workbench/sheet-text-to-columns.ts'
import type { SheetTextToColumnsRequest } from './use-sheet-text-to-columns.ts'

const props = defineProps<{ request: SheetTextToColumnsRequest; editable: boolean; busy: boolean; progress: number; overwriteCount: number }>()
const emit = defineEmits<{ submit: [settings: SheetTextToColumnsOptions, allowOverwrite: boolean]; cancel: []; settingsChange: [] }>()
const { token } = theme.useToken()
const delimiters = ref<number[]>([]), custom = ref(''), collapse = ref(false), qualifier = ref<'"' | "'" | ''>('"'), overwrite = ref(false), composing = ref(false)
const detectNumbers = ref(true), decimal = ref('.'), group = ref(',')
const colonOption = 32
const delimiterOptions = [{ label: '制表符', value: D.Tab }, { label: '逗号', value: D.Comma }, { label: '分号', value: D.Semicolon }, { label: '冒号', value: colonOption }, { label: '空格', value: D.Space }, { label: '自定义', value: D.Custom }]
const qualifierOptions = [{ label: '双引号', value: '"' }, { label: '单引号', value: "'" }, { label: '无', value: '' }]
const settings = computed<SheetTextToColumnsOptions>(() => ({ delimiter: delimiters.value.reduce((mask, flag) => mask | (flag & 31), 0), customDelimiter: custom.value,
  colonDelimiter: delimiters.value.includes(colonOption),
  treatMultipleDelimitersAsOne: collapse.value, textQualifier: qualifier.value, detectNumbers: detectNumbers.value,
  ...(detectNumbers.value ? { decimalSeparator: decimal.value, groupSeparator: group.value } : {}) }))
const invalidCustom = computed(() => delimiters.value.includes(D.Custom) && custom.value.length !== 1)
const settingsError = computed(() => {
  try { normalizeSheetTextToColumnsOptions(settings.value); return '' }
  catch (error) { return error instanceof Error ? error.message : '分列设置无效。' }
})
const disabled = computed(() => !props.editable || props.busy || composing.value || !!settingsError.value)
watch(() => props.request, value => {
  delimiters.value = [value.defaultDelimiter]; custom.value = ''; collapse.value = false; qualifier.value = '"'; overwrite.value = false
  detectNumbers.value = true; decimal.value = value.decimalSeparator; group.value = value.groupSeparator
}, { immediate: true })
watch(settings, () => { overwrite.value = false; emit('settingsChange') })
const preview = computed(() => props.request.samples.map(sample => {
  let values: string[]
  try { values = splitSheetTextToColumns(sample.text, settings.value).map(text => {
    const value = settingsError.value ? text : sheetTextToColumnsValue(text, settings.value)
    return typeof value === 'string' ? value : String(value.value)
  }) } catch { values = ['输出超出最大列数'] }
  return { key: sample.row, row: sample.row + 1, values, ...Object.fromEntries(values.slice(0, 12).map((value, index) => [`field${index}`, value])) }
}))
const columns = computed(() => [{ title: '行', dataIndex: 'row', width: 64 }, ...Array.from({ length: Math.min(12, Math.max(1, ...preview.value.map(row => row.values.length))) }, (_, index) => ({ title: `第 ${index + 1} 列`, dataIndex: `field${index}`, width: 140, ellipsis: true }))])
function submit(): void { if (!disabled.value && (!props.overwriteCount || overwrite.value)) emit('submit', settings.value, overwrite.value) }
</script>

<template>
  <Modal open title="文本分列" :width="760" :footer="null" :keyboard="!composing" :mask="{ closable: false }" @cancel="!composing && emit('cancel')">
    <Form layout="vertical" :disabled="busy || !editable" @submit.prevent="submit" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem label="分隔符" name="delimiter"><CheckboxGroup v-model:value="delimiters" :options="delimiterOptions" /></FormItem>
      <FormItem v-if="delimiters.includes(D.Custom)" label="自定义分隔符" name="custom" :validate-status="invalidCustom ? 'error' : undefined" :help="invalidCustom ? '请输入一个字符' : undefined">
        <Input v-model:value="custom" aria-label="自定义分隔符" :maxlength="1" :style="{ width: '120px' }" />
      </FormItem>
      <FormItem label="文本限定符" name="qualifier"><Select v-model:value="qualifier" aria-label="文本限定符" :style="{ width: '160px' }" :options="qualifierOptions" /></FormItem>
      <FormItem name="collapse"><Checkbox v-model:checked="collapse">将连续分隔符视为一个</Checkbox></FormItem>
      <FormItem name="detectNumbers"><Checkbox v-model:checked="detectNumbers">识别数字</Checkbox></FormItem>
      <div v-if="detectNumbers" class="text-to-columns-separators">
        <FormItem label="小数分隔符" name="decimal"><Input v-model:value="decimal" aria-label="小数分隔符" :maxlength="1" /></FormItem>
        <FormItem label="千位分隔符（可留空）" name="group"><Input v-model:value="group" aria-label="千位分隔符" :maxlength="1" /></FormItem>
      </div>
      <Alert v-if="settingsError && !invalidCustom" type="error" show-icon :message="settingsError" />
      <FormItem label="数据预览" name="preview">
        <Table size="small" :columns="columns" :data-source="preview" :pagination="false" :scroll="{ x: 'max-content', y: 240 }" />
        <p :style="{ color: token.colorTextSecondary }">预览前 20 个文本单元格、前 12 列及每格前 4096 个字符。完整数据将在确认时处理，源列右侧将用于存放结果。</p>
      </FormItem>
      <Alert v-if="overwriteCount" type="warning" show-icon :message="`分列结果将覆盖右侧 ${overwriteCount} 个非空单元格。`" />
      <FormItem v-if="overwriteCount" name="overwrite"><Checkbox v-model:checked="overwrite">确认覆盖这些单元格</Checkbox></FormItem>
      <Progress v-if="busy" :percent="Math.round(progress * 100)" :show-info="true" />
      <div class="text-to-columns-actions"><Button :disabled="composing" @click="emit('cancel')">{{ busy ? '取消处理' : '取消' }}</Button><Button type="primary" html-type="submit" :loading="busy" :disabled="disabled || !!overwriteCount && !overwrite">完成分列</Button></div>
    </Form>
  </Modal>
</template>

<style scoped>
.text-to-columns-actions { display: flex; justify-content: flex-end; gap: 8px; }
.text-to-columns-separators { display: flex; flex-wrap: wrap; gap: 16px; }
.text-to-columns-separators :deep(.ant-input) { width: 120px; }
</style>
