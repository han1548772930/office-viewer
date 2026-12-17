<script setup lang="ts">
import { Alert, Button, Form, FormItem, Input, InputNumber, Modal, Select, Space, SpaceCompact, Upload } from 'antdv-next'
import { computed, onBeforeUnmount, reactive, ref, watch } from 'vue'
import type { FDocument } from '../../api/facade'
import type { DocumentSelection } from '../../features/document/model/document-model'
import type { DocumentAuxiliaryBlockHost } from '../../features/document/model/document-block-host'
import type { DocumentMailMergeData } from '../../features/document/services/document-mail-merge-data'
import type { DocumentMailMergeOutput } from '../../features/document/services/document-mail-merge'
import type { DocumentMailMergeDownload, DocumentMailMergeOutputFormat } from './use-document-mail-merge'

const props = defineProps<{ open: boolean; documentApi?: FDocument; selection?: DocumentSelection;
  host?: DocumentAuxiliaryBlockHost; readOnly?: boolean; closeDisabled?: boolean; afterClose?: () => void;
  outputBusy?: boolean; outputProgress?: string; outputError?: string; downloads?: DocumentMailMergeDownload[] }>()
const emit = defineEmits<{ 'update:open': [open: boolean]; saved: []; inserted: [selection: DocumentSelection];
  preview: [result: DocumentMailMergeOutput]; output: [results: DocumentMailMergeOutput[], format: DocumentMailMergeOutputFormat];
  cancelOutput: []; download: [index: number]; composing: [value: boolean]; error: [message: string] }>()
const draft = reactive<DocumentMailMergeData>({ version: 1, fields: ['姓名'], records: [['']] })
const record = ref(1), from = ref(1), to = ref(1), field = ref<string>(), fieldName = ref('')
const error = ref(''), busy = ref(false), progress = ref(''), dirty = ref(false), composing = ref(false)
const format = ref<DocumentMailMergeOutputFormat>('docx')
const sourceUrl = ref('')
const sourceWorksheet = ref('')
const hasNativeConnection = ref(false)
const panelContent = ref<HTMLElement | null>(null)
defineExpose({ getFocusRoot: () => panelContent.value?.closest<HTMLElement>('[role="dialog"]') })
let revision = -1, generation = -1, user = '', ownerApi: FDocument | undefined, task: AbortController | undefined
const count = computed(() => draft.records.length)
const currentRow = computed(() => draft.records[Math.max(0, record.value - 1)])
const disabled = computed(() => props.readOnly || busy.value || props.outputBusy || !props.documentApi)
const actionsDisabled = computed(() => disabled.value || composing.value)
const capture = () => { ownerApi = props.documentApi; revision = ownerApi?.getModelRevision() ?? -1; generation = ownerApi?.getHistoryGeneration() ?? -1; user = ownerApi?.getCurrentUserId() ?? '' }
function current(): FDocument {
  const api = props.documentApi
  if (!props.open || !api || api !== ownerApi || api.isDisposed || props.readOnly || api.getModelRevision() !== revision
    || api.getHistoryGeneration() !== generation || api.getCurrentUserId() !== user) throw new Error('邮件合并模板已更改，请关闭并重新打开面板。')
  return api
}
function report(cause: unknown) { error.value = cause instanceof Error ? cause.message : String(cause); emit('error', error.value) }
function attempt(action: () => void) { try { error.value = ''; action() } catch (cause) { report(cause) } }
function assign(data: DocumentMailMergeData) {
  draft.version = 1; draft.fields = [...data.fields]; draft.records = data.records.map(row => [...row]); draft.name = data.name
  draft.fieldMappings = data.fieldMappings?.map(mapping => ({ ...mapping }))
  record.value = 1; from.value = 1; to.value = Math.max(1, count.value); field.value = draft.fields[0]
}
watch(() => [props.open, props.documentApi] as const, (_current, previous) => {
  task?.abort(); task = undefined; busy.value = false; progress.value = ''; dirty.value = false; error.value = ''
  composing.value = false; emit('composing', false)
  if (!props.open || !props.documentApi) { if (previous?.[0]) emit('cancelOutput'); return }
  fieldName.value = ''; sourceUrl.value = ''; sourceWorksheet.value = ''; format.value = 'docx'; hasNativeConnection.value = false
  capture()
  attempt(() => { const saved = current().getMailMergeData(); assign(saved ?? { version: 1, fields: ['姓名'], records: [['']] }); dirty.value = !saved
    hasNativeConnection.value = !!current().getMailMergeConnection() })
}, { immediate: true })
watch(() => props.readOnly, value => { if (value) task?.abort() })
function updateValue(column: number, value: string) { if (!disabled.value && currentRow.value) { currentRow.value[column] = value; dirty.value = true } }
function addField() {
  if (actionsDisabled.value) return
  attempt(() => {
    current(); const name = fieldName.value.trim()
    if (!name || draft.fields.some(field => field.toLocaleLowerCase() === name.toLocaleLowerCase())) throw new Error('请输入不重复的字段名称。')
    draft.fields.push(name); for (const row of draft.records) row.push(''); field.value = name; fieldName.value = ''; dirty.value = true
  })
}
function removeField() {
  if (actionsDisabled.value || draft.fields.length < 2) return
  attempt(() => { current(); const index = draft.fields.indexOf(field.value ?? ''); if (index < 0) return
    const [removed] = draft.fields.splice(index, 1)
    for (const row of draft.records) row.splice(index, 1)
    for (const mapping of draft.fieldMappings ?? []) if (mapping.column === removed) mapping.column = null
    field.value = draft.fields[0]; dirty.value = true })
}
function addRecord() {
  if (actionsDisabled.value) return
  attempt(() => { current(); draft.records.push(draft.fields.map(() => '')); record.value = count.value; to.value = count.value; dirty.value = true })
}
function removeRecord() {
  if (actionsDisabled.value || !count.value) return
  attempt(() => { current(); draft.records.splice(record.value - 1, 1); record.value = Math.max(1, Math.min(record.value, count.value));
    from.value = Math.min(from.value, Math.max(1, count.value)); to.value = Math.min(to.value, Math.max(1, count.value)); dirty.value = true })
}
function save() {
  if (actionsDisabled.value) return
  attempt(() => { current().setMailMergeData(draft); capture(); dirty.value = false; emit('saved') })
}
function insert() {
  if (actionsDisabled.value || dirty.value || !field.value || !props.selection) return
  attempt(() => { const result = current().insertMailMergeField(field.value!, props.selection!, props.host); capture(); emit('inserted', result.selection) })
}
function preview() {
  if (actionsDisabled.value || dirty.value || !count.value) return
  attempt(() => emit('preview', current().previewMailMerge(record.value - 1)))
}
function createDocument() {
  if (actionsDisabled.value || dirty.value || !count.value) return
  attempt(() => { current().createMailMergeDocument(record.value - 1); emit('update:open', false) })
}
async function generate() {
  if (actionsDisabled.value || dirty.value || !count.value) return
  const controller = new AbortController(); task?.abort(); task = controller
  try {
    const api = current()
    if (!Number.isSafeInteger(from.value) || !Number.isSafeInteger(to.value) || from.value < 1 || to.value < from.value || to.value > count.value) throw new RangeError('输出记录范围无效。')
    busy.value = true; error.value = ''
    const results = await api.generateMailMerge({ recordIndices: Array.from({ length: to.value - from.value + 1 }, (_, index) => from.value - 1 + index),
      signal: controller.signal, assertCurrent: () => { current() }, onProgress: (completed, total) => { progress.value = `${completed} / ${total}` } })
    controller.signal.throwIfAborted(); current(); emit('output', results, format.value)
  } catch (cause) { if (!controller.signal.aborted) report(cause) }
  finally { if (task === controller) { task = undefined; busy.value = false; progress.value = '' } }
}
function importData(source: File | string): void {
  if (actionsDisabled.value) return
  const controller = new AbortController(); task?.abort(); task = controller
  void (async () => {
    try {
      const api = current(); busy.value = true; error.value = ''
      const data = await api.importMailMergeData(source, { signal: controller.signal, name: typeof source === 'string' ? undefined : source.name,
        worksheet: sourceWorksheet.value.trim() || undefined })
      controller.signal.throwIfAborted(); current(); assign(data); dirty.value = true
    } catch (cause) { if (!controller.signal.aborted) report(cause) }
    finally { if (task === controller) { task = undefined; busy.value = false } }
  })()
}
function importFile(file: File): false { importData(file); return false }
async function importConnection() {
  if (actionsDisabled.value) return
  const controller = new AbortController(); task?.abort(); task = controller
  try {
    const api = current(); busy.value = true; error.value = ''
    const data = await api.importMailMergeConnection({ signal: controller.signal, worksheet: sourceWorksheet.value.trim() || undefined })
    controller.signal.throwIfAborted(); current(); assign(data); dirty.value = true
  } catch (cause) { if (!controller.signal.aborted) report(cause) }
  finally { if (task === controller) { task = undefined; busy.value = false } }
}
function setComposing(value: boolean) { composing.value = value; emit('composing', value) }
// The owner accepts or cancels the close operation before tasks are released.
// A rejected close keeps both the current draft and its running import/output.
function close() { if (!composing.value && !props.closeDisabled) emit('update:open', false) }
function handleEscape(event: KeyboardEvent) {
  if (event.defaultPrevented || event.isComposing || event.keyCode === 229) return
  event.stopPropagation()
  close()
}
onBeforeUnmount(() => { task?.abort(); emit('composing', false) })
</script>

<template>
  <Modal :closable="{ disabled: composing || closeDisabled, afterClose: afterClose }" :keyboard="!composing && !closeDisabled" :focusable="{ trap: false, focusTriggerAfterClose: false }"
    :open="open" title="邮件合并" :width="720" :footer="null" @cancel="close">
    <div ref="panelContent">
    <Alert v-if="error" type="error" :message="error" show-icon />
    <Alert v-if="outputError" type="error" :message="outputError" show-icon />
    <Form :model="draft" layout="vertical" @compositionstart.capture="setComposing(true)" @compositionend.capture="setComposing(false)"
      @keydown.esc="handleEscape">
      <FormItem label="收件人数据">
        <Space wrap>
          <Upload accept=".csv,.tsv,.txt,.xlsx,.xls,.xlsb,.ods" :show-upload-list="false" :before-upload="importFile" :disabled="actionsDisabled">
            <Button :disabled="actionsDisabled">导入数据文件</Button>
          </Upload>
          <Button v-if="hasNativeConnection" :disabled="actionsDisabled" @click="importConnection">读取文档中的数据源连接</Button>
          <Button :disabled="actionsDisabled" @click="addRecord">添加收件人</Button>
          <Button :disabled="actionsDisabled || !count" @click="removeRecord">删除当前收件人</Button>
          <Button type="primary" :disabled="actionsDisabled" @click="save">保存数据源</Button>
        </Space>
      </FormItem>
      <FormItem label="工作簿来源工作表">
        <Input v-model:value="sourceWorksheet" :disabled="disabled" placeholder="可选；留空使用工作簿当前工作表" />
      </FormItem>
      <FormItem label="从 URL 导入 CSV / TSV 或工作簿">
        <SpaceCompact style="width: 100%">
          <Input v-model:value="sourceUrl" :disabled="disabled" placeholder="https://example.com/recipients.csv" />
          <Button :disabled="actionsDisabled || !sourceUrl.trim()" @click="importData(sourceUrl.trim())">导入</Button>
        </SpaceCompact>
      </FormItem>
      <FormItem label="当前收件人">
        <InputNumber v-model:value="record" :min="1" :max="Math.max(1, count)" :precision="0" :disabled="disabled || !count" />
        <span> / {{ count }}</span>
      </FormItem>
      <FormItem v-for="(name, column) of draft.fields" :key="column" :label="name" :name="['records', record - 1, column]">
        <Input.TextArea :value="String(currentRow?.[column] ?? '')" :disabled="disabled || !currentRow" :auto-size="{ minRows: 1, maxRows: 4 }" @update:value="value => updateValue(column, String(value ?? ''))" />
      </FormItem>
      <FormItem label="新增字段">
        <SpaceCompact style="width: 100%"><Input v-model:value="fieldName" :disabled="disabled" placeholder="字段名称" /><Button :disabled="actionsDisabled" @click="addField">添加</Button></SpaceCompact>
      </FormItem>
      <FormItem label="插入合并字段">
        <Space wrap>
          <Select v-model:value="field" style="min-width: 160px" :options="draft.fields.map(value => ({ value, label: `«${value}»` }))" :disabled="disabled" />
          <Button :disabled="actionsDisabled || dirty || !selection" @click="insert">插入到选区</Button>
          <Button :disabled="actionsDisabled || draft.fields.length < 2" @click="removeField">删除字段列</Button>
        </Space>
      </FormItem>
      <Alert v-if="dirty" type="info" message="保存数据源后可插入字段、预览和生成文档。" />
      <FormItem label="预览与输出">
        <Space wrap>
          <Button :disabled="actionsDisabled || dirty || !count" @click="preview">预览当前收件人</Button>
          <Button :disabled="actionsDisabled || dirty || !count" @click="createDocument">生成并打开文档</Button>
        </Space>
      </FormItem>
      <FormItem label="批量输出范围">
        <Space wrap>
          <InputNumber v-model:value="from" :min="1" :max="Math.max(1, count)" :precision="0" :disabled="disabled" />
          <span>至</span><InputNumber v-model:value="to" :min="1" :max="Math.max(1, count)" :precision="0" :disabled="disabled" />
          <Select v-model:value="format" :disabled="disabled" :options="[{ value: 'docx', label: 'Word（DOCX）' }, { value: 'pdf', label: 'PDF' }]" style="min-width: 148px" />
          <Button :disabled="actionsDisabled || dirty || !count" @click="generate">生成范围</Button>
          <Button v-if="busy" @click="task?.abort()">取消</Button><span>{{ progress }}</span>
          <Button v-if="outputBusy" @click="emit('cancelOutput')">取消输出</Button><span>{{ outputProgress }}</span>
        </Space>
      </FormItem>
      <FormItem v-if="downloads?.length" label="下载合并结果">
        <Space wrap>
          <Button v-for="(file, index) of downloads" :key="index" :disabled="actionsDisabled" @click="emit('download', index)">{{ file.name }}</Button>
        </Space>
      </FormItem>
    </Form>
    </div>
  </Modal>
</template>
