<script setup lang="ts">
import { computed, onDeactivated, onUnmounted, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Checkbox, Drawer, Form, FormItem, Input, InputNumber, Select, Space, Tabs , TextArea } from 'antdv-next'
import type { CellScalar } from '../../domain/model'
import type { DocumentDrawingChartDTO } from '../../domain/document-charts'
import type { ChartSettingsDraft } from '../../features/charts/chart-settings-draft'
import type { ChartSettingsProjection } from '../../features/charts/chart-settings-data'
import { documentChartSettingsDraft, documentChartSettingsPreview, documentChartWithSettings, DocumentChartSettingsComputer } from '../../features/document/charts/document-chart-settings'
import { normalizeDocumentChartData, normalizeDocumentCharts } from '../../features/document/charts/document-chart-model'
import ChartSettingsFields from '../../features/charts/views/ChartSettingsFields.vue'
import ChartOptionFields from '../../features/charts/views/ChartOptionFields.vue'
import ChartHierarchyMappingFields from '../../features/charts/views/ChartHierarchyMappingFields.vue'
import ChartChordMappingFields from '../../features/charts/views/ChartChordMappingFields.vue'
import { chartDataMappingControls, chartAggregationControls } from '../../features/charts/chart-type-settings-controls'
import { chartNumber } from '../../features/charts/chart-data'
import { resolveChartType } from '../../features/charts/chart-catalog'
import { cloneChartDraftConfig } from '../../features/charts/chart-settings-draft'
import type { ChartConfig } from '../../features/charts/chart-engine'
import type { ComputeClientOptions, OfficeComputeClient } from '../../compute/client'
import DocumentShapePlacementControl from './DocumentShapePlacementControl.vue'
const props = defineProps<{ open: boolean; chart?: DocumentDrawingChartDTO; disabled?: boolean; error?: string; inserting?: boolean;
  unitId?: string; computeClientFactory?: (options?: ComputeClientOptions) => OfficeComputeClient }>()
const emit = defineEmits<{ (event: 'apply', chart: DocumentDrawingChartDTO): void; (event: 'remove'): void; (event: 'close'): void; (event: 'closed'): void }>()
const draft = ref<DocumentDrawingChartDTO>(), settings = shallowRef<ChartSettingsDraft>(), projection = shallowRef<ChartSettingsProjection>({}), error = ref(''), composing = ref(false), resourceLoading = ref(false), preparing = ref(false), session = ref(0), activeTab = ref('style'),
  row = ref(0), field = ref(0), textValue = ref(''), scalarType = ref<'text'|'number'|'boolean'|'empty'>('text'), numberValue = ref(0), booleanValue = ref(false)
let computer = new DocumentChartSettingsComputer(undefined, props.computeClientFactory)
let controller: AbortController | undefined
watch(() => [props.computeClientFactory, props.unitId], () => {
  controller?.abort(); computer.dispose(); computer = new DocumentChartSettingsComputer(undefined, props.computeClientFactory)
  session.value++
}, { flush: 'sync' })
const fieldOptions = computed(() => draft.value?.data.fields.map((name, value) => ({ value, label: name || `字段 ${value + 1}` })) ?? []),
  currentValue = computed(() => draft.value?.data.records[row.value]?.[field.value] ?? null), recordCount = computed(() => draft.value?.data.records.length ?? 0),
  controlsDisabled = computed(() => props.disabled || composing.value || resourceLoading.value),
  numericFields = computed(() => fieldOptions.value.filter(field => draft.value?.data.records.some(record => chartNumber(record[field.value]) !== null))),
  descriptor = computed(() => settings.value && resolveChartType(settings.value.config.type))
watch(() => [props.open, props.chart], () => {
  if (!props.open || !props.chart) { controller?.abort(); return }
  draft.value = normalizeDocumentCharts([props.chart])[0]!
  settings.value = documentChartSettingsDraft(draft.value); session.value++; error.value = ''; composing.value = false; row.value = 0; field.value = 0
}, { immediate: true })
watch([row,field,currentValue], ([,,value]) => {
  scalarType.value = value === null ? 'empty' : typeof value === 'number' ? 'number' : typeof value === 'boolean' ? 'boolean' : 'text'
  if (typeof value === 'number') numberValue.value = value
  else if (typeof value === 'boolean') booleanValue.value = value
  else textValue.value = value ?? ''
}, { immediate: true })
watch(() => [props.open, props.disabled, props.computeClientFactory, props.unitId, draft.value?.data, settings.value?.config], () => {
  controller?.abort(); preparing.value = false
  const source = draft.value, config = settings.value
  if (!props.open || props.disabled || !source || !config) { projection.value = {}; return }
  const chart = documentChartWithSettings(source, config), signal = new AbortController(), captured = session.value
  controller = signal; projection.value = documentChartSettingsPreview(chart); preparing.value = true
  const current = () => { if (signal.signal.aborted || captured !== session.value || !props.open || draft.value !== source || settings.value !== config) throw new Error('图表数据或设置已变化。') }
  void computer.prepare(chart, signal.signal, current, props.unitId).then(value => { current(); projection.value = value }).catch(reason => {
    if (!signal.signal.aborted && captured === session.value) projection.value = { ...projection.value, error: reason instanceof Error ? reason.message : String(reason) }
  }).finally(() => { if (controller === signal) preparing.value = false })
}, { immediate: true, flush:'sync' })
function updateData(change: (data: NonNullable<typeof draft.value>['data']) => void): void {
  if (!draft.value || controlsDisabled.value) return
  try {
    const data = normalizeDocumentChartData(draft.value.data); change(data)
    draft.value = { ...draft.value, data: normalizeDocumentChartData(data) }
    row.value = Math.max(0, Math.min(row.value, data.records.length - 1)); field.value = Math.max(0, Math.min(field.value, data.fields.length - 1)); error.value = ''
  } catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
}
function setCell(): void {
  const value: CellScalar = scalarType.value === 'empty' ? null : scalarType.value === 'number' ? numberValue.value : scalarType.value === 'boolean' ? booleanValue.value : textValue.value
  updateData(data => { const record = data.records[row.value]; if (!record) throw new RangeError('请先添加数据行。'); record[field.value] = value; if (data.formattedRecords) data.formattedRecords[row.value]![field.value] = null })
}
function appendRow(): void { updateData(data => { data.records.push(data.fields.map(() => null)); data.formattedRecords?.push(data.fields.map(() => null)); row.value = data.records.length - 1 }) }
function removeRow(): void { updateData(data => { data.records.splice(row.value, 1); data.formattedRecords?.splice(row.value, 1) }) }
function appendField(): void {
  updateData(data => { data.fields.push(`字段 ${data.fields.length + 1}`); for (const record of data.records) record.push(null); for (const record of data.formattedRecords ?? []) record.push(null); field.value = data.fields.length - 1 })
}
function renameField(value: string): void { updateData(data => { data.fields[field.value] = value }) }
function changeConfig(value: ChartConfig): void { if(settings.value)settings.value={...settings.value,config:cloneChartDraftConfig(value)} }
function submit(): void {
  if (!draft.value || !settings.value || controlsDisabled.value || preparing.value || projection.value.error) return
  try { const chart = normalizeDocumentCharts([documentChartWithSettings(draft.value, settings.value)])[0]!; emit('apply', chart); error.value = '' }
  catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
}
onUnmounted(() => { controller?.abort(); computer.dispose() })
onDeactivated(()=>controller?.abort())
</script>
<template>
  <Drawer :open="open" :title="inserting?'插入图表':'编辑图表'" :size="560" :mask="false" :keyboard="!composing" :after-open-change="shown=>{if(!shown)emit('closed')}" @close="()=>{if(!composing)emit('close')}">
    <Alert v-if="error||props.error" :message="error||props.error" type="error" show-icon />
    <Form v-if="draft&&settings" layout="vertical" :disabled="disabled" @finish="submit" @compositionstart.capture="composing=true" @compositionend.capture="composing=false">
      <Tabs v-model:active-key="activeTab" :items="[{key:'style',label:'样式'},{key:'data',label:'数据'},{key:'position',label:'位置'}]" :animated="false" destroy-on-hidden>
        <template #contentRender="{item:tab}">
          <ChartSettingsFields v-if="tab.key==='style'" v-model:draft="settings" :projection="projection" :active="open" :session-key="session" panel-tab="style" :date1904="draft.data.date1904" :disabled="controlsDisabled" @resource-loading="resourceLoading=$event" />
          <template v-else-if="tab.key==='data'">
            <FormItem label="字段"><Select v-model:value="field" :options="fieldOptions" /></FormItem>
            <FormItem label="字段名称"><Input :value="draft.data.fields[field]" @change="event=>renameField(event.target.value ?? '')" /></FormItem>
            <FormItem label="数据行"><InputNumber :value="recordCount?row+1:0" :min="recordCount?1:0" :max="recordCount" :disabled="!recordCount||controlsDisabled" @update:value="value=>{if(typeof value==='number')row=Math.max(0,value-1)}" /></FormItem>
            <FormItem label="值类型"><Select v-model:value="scalarType" :options="[{value:'text',label:'文本'},{value:'number',label:'数值'},{value:'boolean',label:'布尔值'},{value:'empty',label:'空值'}]" /></FormItem>
            <FormItem v-if="scalarType==='text'" label="文本"><TextArea v-model:value="textValue" :rows="3" /></FormItem>
            <FormItem v-else-if="scalarType==='number'" label="数值"><InputNumber v-model:value="numberValue" /></FormItem>
            <FormItem v-else-if="scalarType==='boolean'"><Checkbox v-model:checked="booleanValue">真</Checkbox></FormItem>
            <Space wrap><Button :disabled="!recordCount||controlsDisabled" @click="setCell">写入当前值</Button><Button :disabled="controlsDisabled" @click="appendRow">添加数据行</Button><Button :disabled="!recordCount||controlsDisabled" @click="removeRow">删除数据行</Button><Button :disabled="controlsDisabled" @click="appendField">添加字段</Button></Space>
            <ChartHierarchyMappingFields v-if="descriptor?.dataShape==='hierarchy'" :config="settings.config" :fields="fieldOptions" :numeric-fields="numericFields" :field-count="fieldOptions.length" :disabled="controlsDisabled" @update:config="changeConfig" />
            <ChartChordMappingFields v-else-if="settings.config.type==='chord'" :config="settings.config" :fields="fieldOptions" :numeric-fields="numericFields" :field-count="fieldOptions.length" :disabled="controlsDisabled" @update:config="changeConfig" />
            <ChartOptionFields v-else :config="settings.config" :controls="chartDataMappingControls(settings.config,fieldOptions.length,projection.data,draft.data)" :fields="fieldOptions" :field-count="fieldOptions.length" :disabled="controlsDisabled" @update:config="changeConfig" />
            <ChartOptionFields v-if="descriptor?.dataShape==='category'" :config="settings.config" :controls="chartAggregationControls(settings.config)" :disabled="controlsDisabled" @update:config="changeConfig" />
          </template>
          <template v-else>
            <DocumentShapePlacementControl :placement="draft.placement" :disabled="controlsDisabled" @change="draft={...draft,placement:$event}" />
            <FormItem label="宽度"><InputNumber v-model:value="draft.geometry.width" :min="1" :max="100000" /></FormItem><FormItem label="高度"><InputNumber v-model:value="draft.geometry.height" :min="1" :max="100000" /></FormItem>
            <FormItem label="名称"><Input v-model:value="draft.name" /></FormItem><FormItem label="替代文字"><TextArea v-model:value="draft.description" :rows="2" /></FormItem>
          </template>
        </template>
      </Tabs>
      <Alert v-if="preparing" type="info" message="正在准备当前图表数据…" show-icon />
      <Alert v-if="projection.error" type="warning" :message="projection.error" show-icon />
      <Space class="document-chart-actions"><Button type="primary" html-type="submit" :disabled="controlsDisabled||preparing||!!projection.error">{{inserting?'插入':'应用'}}</Button><Button v-if="!inserting" danger :disabled="controlsDisabled" @click="emit('remove')">删除图表</Button><Button :disabled="composing" @click="emit('close')">关闭</Button></Space>
    </Form>
  </Drawer>
</template>
<style scoped>.document-chart-actions{margin-top:16px}</style>
