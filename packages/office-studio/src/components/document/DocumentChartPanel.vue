<script setup lang="ts">
import { computed, nextTick, onDeactivated, onUnmounted, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Checkbox, Form, FormItem, Input, InputNumber, Modal, Select, Space, Tabs, TextArea, Upload } from 'antdv-next'
import { FolderOpen, Sheet } from 'lucide-vue-next'
import type { CellScalar, DocumentPermissionAction } from '../../domain/model'
import type { DocumentChartData, DocumentDrawingChartDTO } from '../../domain/document-charts'
import type { DocumentChartDataEditMode } from '../../features/document/charts/document-chart-resources'
import type { OfficeDirection } from '../../i18n/regional-settings'
import type { RibbonVariant } from '../../platform/ribbon/ribbon-schema'
import type { WorkbenchThemeService } from '../../platform/workbench-theme-service'
import type { ChartSettingsDraft } from '../../features/charts/chart-settings-draft'
import type { ChartSettingsProjection } from '../../features/charts/chart-settings-data'
import { documentChartSettingsDraft, documentChartSettingsPreview, documentChartWithSettings, DocumentChartSettingsComputer, recalculateDocumentChartData } from '../../features/document/charts/document-chart-settings'
import { normalizeDocumentChartData, normalizeDocumentCharts } from '../../features/document/charts/document-chart-model'
import { createDocumentChartGridWorkbook, readDocumentChartGridWorkbook } from '../../features/document/charts/document-chart-grid'
import { planWorkbookAxisStructureCommand } from '../../features/sheet-workbench/sheet-axis-structure-command'
import { formatSheetValue } from '../../features/sheet-workbench/sheet-number-format'
import ChartSettingsFields from '../../features/charts/views/ChartSettingsFields.vue'
import ChartOptionFields from '../../features/charts/views/ChartOptionFields.vue'
import ChartHierarchyMappingFields from '../../features/charts/views/ChartHierarchyMappingFields.vue'
import ChartChordMappingFields from '../../features/charts/views/ChartChordMappingFields.vue'
import { chartDataMappingControls, chartAggregationControls } from '../../features/charts/chart-type-settings-controls'
import { chartNumber } from '../../features/charts/chart-data'
import { resolveChartType } from '../../features/charts/chart-catalog'
import { cloneChartDraftConfig } from '../../features/charts/chart-settings-draft'
import { planChartEditPanelRoute, type ChartEditPanelNavigation, type ChartEditPanelRoute } from '../../features/charts/chart-edit-panel-route.ts'
import type { ChartConfig } from '../../features/charts/chart-engine'
import type { ComputeClientOptions, OfficeComputeClient } from '../../compute/client'
import { createOfficeParserClient, type OfficeParserClient } from '../../services/wasmAdapter'
import { canEditDocumentChartEmbeddedWorkbook, canRefreshDocumentChartFromEmbeddedWorkbook, canRefreshDocumentChartFromWorkbook, loadDocumentChartEmbeddedWorkbookData, loadDocumentChartWorkbookData } from '../../features/document/charts/document-chart-workbook-refresh'
import DocumentChartDataGrid from './DocumentChartDataGrid.vue'
import { documentChartWithLinkedData, linkedDocumentChartWorkbook, loadDocumentChartLinkedWorkbookData, type DocumentChartLinkReader } from '../../features/document/charts/document-chart-workbook-refresh'
import DocumentShapePlacementControl from './DocumentShapePlacementControl.vue'
const props = defineProps<{ open: boolean; chart?: DocumentDrawingChartDTO; disabled?: boolean; dataPreparing?: boolean; error?: string; inserting?: boolean;
  route?: ChartEditPanelRoute; getContainer?: () => HTMLElement; sharedData?: { editable: boolean };
  unitId?: string; computeClientFactory?: (options?: ComputeClientOptions) => OfficeComputeClient;
  linkReader?: DocumentChartLinkReader
  parserFactory?: () => OfficeParserClient; writerFactory?: () => import('../../services/exportService').OfficeWriterClient;
  userId: string; locale?: string; region?: string; direction?: OfficeDirection; themeService?: WorkbenchThemeService;
  ribbonVariant?: RibbonVariant; assertGridAccess(action: DocumentPermissionAction): void }>()
const emit = defineEmits<{ (event: 'apply', chart: DocumentDrawingChartDTO, dataEditMode?: DocumentChartDataEditMode): void; (event: 'remove'): void; (event: 'close'): void; (event: 'closed'): void }>()
const dataEditMode = ref<DocumentChartDataEditMode>('duplicateIfShared')
const draft = ref<DocumentDrawingChartDTO>(), settings = shallowRef<ChartSettingsDraft>(), projection = shallowRef<ChartSettingsProjection>({}), error = ref(''), composing = ref(false), resourceLoading = ref(false), preparing = ref(false), session = ref(0), activeTab = ref('style'),
  row = ref(0), field = ref(0), textValue = ref(''), scalarType = ref<'text'|'number'|'boolean'|'empty'>('text'), numberValue = ref(0), booleanValue = ref(false)
const gridOpen = ref(false), gridChart = shallowRef<DocumentDrawingChartDTO>(), gridButton = ref<{ $el?: HTMLElement }>()
const embeddedGrid = ref(false), embeddedButton = ref<{ $el?: HTMLElement }>()
const sourceLoading = ref(false)
const navigation = shallowRef<ChartEditPanelNavigation>(), navigationKey = ref(0), navigationError = ref(''), dialogShown = ref(false)
let dataFocusTicket = 0
const calculated = shallowRef<{ source: DocumentChartData; data: DocumentChartData; region: string; userId: string }>()
let dataEdited = false
let computer = new DocumentChartSettingsComputer(undefined, props.computeClientFactory)
let controller: AbortController | undefined
let workbookSource: AbortController | undefined
function cancelWorkbookSource(): void {
  workbookSource?.abort()
  workbookSource = undefined
  sourceLoading.value = false
}
watch(() => [props.open, props.chart, props.disabled, props.userId, props.region, props.parserFactory, props.writerFactory, props.unitId, props.linkReader], cancelWorkbookSource, { flush: 'sync' })
watch(() => [props.computeClientFactory, props.unitId], () => {
  controller?.abort(); computer.dispose(); computer = new DocumentChartSettingsComputer(undefined, props.computeClientFactory)
  session.value++
}, { flush: 'sync' })
const fieldOptions = computed(() => draft.value?.data.fields.map((name, value) => ({ value, label: name || `字段 ${value + 1}` })) ?? []),
  currentValue = computed(() => previewData()?.records[row.value]?.[field.value] ?? null), recordCount = computed(() => draft.value?.data.records.length ?? 0),
  controlsDisabled = computed(() => props.disabled || composing.value || resourceLoading.value || sourceLoading.value),
  numericFields = computed(() => {
    const data = previewData()
    return fieldOptions.value.filter(field => data?.records.some(record => chartNumber(record[field.value]) !== null))
  }),
  descriptor = computed(() => settings.value && resolveChartType(settings.value.config.type))
watch(() => [props.open, props.chart], () => {
  gridOpen.value = false
  dataEditMode.value = 'duplicateIfShared'
  if (!props.open || !props.chart) { controller?.abort(); return }
  dataEdited = Object.values(props.chart.data.cells ?? {}).some(cell => !!cell.formula); calculated.value = undefined
  draft.value = normalizeDocumentCharts([props.chart])[0]!
  settings.value = documentChartSettingsDraft(draft.value); session.value++; error.value = ''; composing.value = false; row.value = 0; field.value = 0
}, { immediate: true })
watch(() => [props.open, props.chart, props.route], () => {
  navigation.value = undefined; navigationError.value = ''; navigationKey.value++; dataFocusTicket++
  if (props.open) activeTab.value = props.route?.tab ?? 'style'
}, { immediate: true, flush: 'sync' })
watch(() => props.open, () => { dialogShown.value = false; dataFocusTicket++ }, { flush: 'sync' })
watch(() => [props.open, props.route, settings.value, projection.value], () => {
  if (!props.open || !props.route || !settings.value || navigation.value || !projection.value.prepared) return
  try { navigation.value = planChartEditPanelRoute(settings.value.config, props.route, projection.value.data); navigationError.value = '' }
  catch (reason) { navigationError.value = reason instanceof Error ? reason.message : String(reason) }
}, { flush: 'post' })
function navigationCurrent(): boolean {
  if (!props.open || props.disabled || composing.value || gridOpen.value) return false
  try { props.assertGridAccess('view'); return true } catch { return false }
}
function focusDataRoute(): void {
  if (props.route?.tab !== 'data' || activeTab.value !== 'data' || !dialogShown.value || !navigationCurrent()) return
  const ticket = ++dataFocusTicket, requested = props.route
  void nextTick(() => {
    const element = gridButton.value?.$el
    if (ticket === dataFocusTicket && props.route === requested && activeTab.value === 'data' && dialogShown.value
      && navigationCurrent() && element?.isConnected && !element.matches(':disabled, [aria-disabled="true"]')) element.focus({ preventScroll: true })
  })
}
watch(() => [props.open, props.route, props.disabled, activeTab.value], focusDataRoute, { flush: 'post' })
watch([row,field,currentValue], ([,,value]) => {
  scalarType.value = value === null ? 'empty' : typeof value === 'number' ? 'number' : typeof value === 'boolean' ? 'boolean' : 'text'
  if (typeof value === 'number') numberValue.value = value
  else if (typeof value === 'boolean') booleanValue.value = value
  else textValue.value = value ?? ''
}, { immediate: true })
watch(() => [props.open, props.disabled, props.computeClientFactory, props.unitId, props.region, props.userId, draft.value?.data, settings.value?.config], () => {
  controller?.abort(); preparing.value = false
  const source = draft.value, config = settings.value
  if (!props.open || props.disabled || !source || !config) { projection.value = {}; return }
  const chart = documentChartWithSettings(source, config), signal = new AbortController(), captured = session.value
  controller = signal; projection.value = documentChartSettingsPreview(chart); preparing.value = true
  const current = () => { if (signal.signal.aborted || captured !== session.value || !props.open || props.disabled || draft.value?.data !== source.data || settings.value !== config) throw new Error('图表数据或设置已变化。') }
  const prepare = async () => {
    const region = props.region ?? 'zh-CN', userId = props.userId, data = previewData()
    let next = chart
    if (dataEdited && data === source.data) {
      const data = await recalculateDocumentChartData(chart, { userId, region, signal: signal.signal, computeFactory: props.computeClientFactory })
      current()
      calculated.value = { source: source.data, data, region, userId }
      next = { ...chart, data }
    } else if (data && data !== source.data) next = { ...chart, data }
    return computer.prepare(next, signal.signal, current, props.unitId)
  }
  void prepare().then(value => { current(); projection.value = value }).catch(reason => {
    if (!signal.signal.aborted && captured === session.value) projection.value = { ...projection.value, error: reason instanceof Error ? reason.message : String(reason) }
  }).finally(() => { if (controller === signal) preparing.value = false })
}, { immediate: true })
function previewData(): DocumentChartData | undefined {
  const input = draft.value?.data, result = calculated.value
  return result && result.source === input && result.region === (props.region ?? 'zh-CN') && result.userId === props.userId ? result.data : input
}
function clearFormula(data: DocumentChartData, key: string): void {
  const cell = data.cells?.[key]
  if (!cell?.formula) return
  if (cell.numberFormat) data.cells![key] = { numberFormat: cell.numberFormat }
  else delete data.cells![key]
  if (!Object.keys(data.cells!).length) delete data.cells
}
function updateData(change: (data: NonNullable<typeof draft.value>['data']) => void): void {
  if (!draft.value || controlsDisabled.value) return
  try {
    const data = normalizeDocumentChartData(previewData()); change(data)
    const validated = normalizeDocumentChartData(data)
    dataEdited = Object.values(validated.cells ?? {}).some(cell => cell.formula)
    draft.value = { ...draft.value, data: validated }
    row.value = Math.max(0, Math.min(row.value, data.records.length - 1)); field.value = Math.max(0, Math.min(field.value, data.fields.length - 1)); error.value = ''
  } catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
}
function setCell(): void {
  const value: CellScalar = scalarType.value === 'empty' ? null : scalarType.value === 'number' ? numberValue.value : scalarType.value === 'boolean' ? booleanValue.value : textValue.value
  updateData(data => {
    const record = data.records[row.value]
    if (!record) throw new RangeError('请先添加数据行。')
    const key = (row.value + 1) + ':' + field.value
    record[field.value] = value
    clearFormula(data, key)
    const pattern = data.cells?.[key]?.numberFormat
    const display = pattern && value !== null ? formatSheetValue(value, pattern, data.date1904, props.region) ?? null : null
    if (display !== null) data.formattedRecords ??= data.records.map(record => record.map(() => null))
    if (data.formattedRecords) data.formattedRecords[row.value]![field.value] = display
  })
}
function appendRow(): void { updateData(data => { data.records.push(data.fields.map(() => null)); data.formattedRecords?.push(data.fields.map(() => null)); row.value = data.records.length - 1 }) }
function removeRow(): void {
  if (!draft.value || !settings.value || controlsDisabled.value || !recordCount.value) return
  try {
    const chart = documentChartWithSettings({ ...draft.value, data: previewData() ?? draft.value.data }, settings.value)
    const workbook = createDocumentChartGridWorkbook(chart.data, chart.id)
    const sheetId = workbook.activeSheetId
    const result = planWorkbookAxisStructureCommand(workbook, sheetId, [{ axis: 'row', kind: 'delete', start: row.value + 1, count: 1 }], props.userId)
    const candidate = readDocumentChartGridWorkbook(chart, result.workbook, sheetId, props.region ?? 'zh-CN')
    replaceGridData(candidate, Object.values(candidate.data.cells ?? {}).some(cell => cell.formula))
  } catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
}
function appendField(): void {
  updateData(data => { data.fields.push(`字段 ${data.fields.length + 1}`); for (const record of data.records) record.push(null); for (const record of data.formattedRecords ?? []) record.push(null); field.value = data.fields.length - 1 })
}
function renameField(value: string): void { updateData(data => { data.fields[field.value] = value; clearFormula(data, '0:' + field.value) }) }
function changeConfig(value: ChartConfig): void { if(settings.value)settings.value={...settings.value,config:cloneChartDraftConfig(value)} }
function openDataGrid(embedded = false): void {
  if (!draft.value || !settings.value || controlsDisabled.value || dataEdited && preparing.value) return
  try {
    props.assertGridAccess('edit')
    gridChart.value = documentChartWithSettings({ ...draft.value, data: previewData() ?? draft.value.data }, settings.value)
    embeddedGrid.value = embedded
    gridOpen.value = true
    error.value = ''
  } catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
}
function chooseWorkbookSource(file?: File | 'linked'): false {
  const chart = draft.value, factory = props.parserFactory ?? createOfficeParserClient
  if (!chart || !settings.value || controlsDisabled.value || !canRefreshDocumentChartFromWorkbook(chart)) return false
  if (file === 'linked' && !props.linkReader) return false
  const abort = new AbortController(), originalSettings = settings.value
  workbookSource = abort
  sourceLoading.value = true
  error.value = ''
  const assertCurrent = () => {
    if (workbookSource !== abort || !props.open || props.disabled || draft.value !== chart || settings.value !== originalSettings) {
      throw new Error('图表或来源工作簿已变化。')
    }
    props.assertGridAccess('edit')
    if (file === 'linked') props.assertGridAccess('copy')
  }
  const context = { signal: abort.signal, unitId: props.unitId, baseRevision: chart.revision, assertCurrent }
  const region = props.region ?? 'zh-CN'
  const loading = file === 'linked' ? loadDocumentChartLinkedWorkbookData(chart, props.linkReader!, factory, region, context)
    : file ? loadDocumentChartWorkbookData(chart, file, factory, region, context)
    : loadDocumentChartEmbeddedWorkbookData(chart, factory, region, context)
  void loading
    .then(data => {
      assertCurrent()
      const next = file === 'linked' ? documentChartWithLinkedData(chart, data) : { ...chart, data }
      replaceGridData(documentChartWithSettings(next, originalSettings))
    })
    .catch(reason => { if (workbookSource === abort && !abort.signal.aborted) error.value = reason instanceof Error ? reason.message : String(reason) })
    .finally(() => { if (workbookSource === abort) { workbookSource = undefined; sourceLoading.value = false } })
  return false
}
function acceptGridData(chart: DocumentDrawingChartDTO): void {
  if (!gridOpen.value || chart.id !== draft.value?.id) return
  try {
    props.assertGridAccess('edit')
    replaceGridData(chart)
  } catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
}
function replaceGridData(chart: DocumentDrawingChartDTO, recalculate = false): void {
  if (!draft.value) return
  dataEdited = recalculate
  calculated.value = undefined
  const next = { ...draft.value, data: chart.data }
  if (chart.metadata === undefined) delete next.metadata
  else next.metadata = chart.metadata
  draft.value = next
  settings.value = documentChartSettingsDraft(chart)
  row.value = Math.min(row.value, Math.max(0, chart.data.records.length - 1))
  field.value = Math.min(field.value, chart.data.fields.length - 1)
  error.value = ''
}
function dataGridClosed(): void {
  if (gridOpen.value) return
  gridChart.value = undefined
  if (props.open && !props.disabled) void nextTick(() => (embeddedGrid.value ? embeddedButton : gridButton).value?.$el?.focus())
}
function submit(): void {
  if (!draft.value || !settings.value || controlsDisabled.value || gridOpen.value || preparing.value || projection.value.error) return
  try {
    if (dataEditMode.value === 'updateShared' && !props.sharedData?.editable) throw new Error('共享图表的编辑权限已变化，请重新选择更新范围。')
    const chart = normalizeDocumentCharts([documentChartWithSettings({ ...draft.value, data: previewData() ?? draft.value.data }, settings.value)])[0]!
    if (props.sharedData) emit('apply', chart, dataEditMode.value)
    else emit('apply', chart)
    error.value = ''
  }
  catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
}
onUnmounted(() => { controller?.abort(); cancelWorkbookSource(); computer.dispose() })
onDeactivated(() => { controller?.abort(); cancelWorkbookSource() })
</script>
<template>
  <Modal :open="open" :title="inserting?'插入图表':'编辑图表'" width="min(1200px, calc(100vw - 32px))" centered
    :footer="null" :get-container="getContainer" :mask="{ enabled: true, closable: false }" :keyboard="!composing&&!gridOpen"
    :closable="{ disabled: composing || gridOpen, afterClose: () => emit('closed') }" :focus-trigger-after-close="false"
    :after-open-change="shown=>{dialogShown=shown;if(shown)focusDataRoute()}" @cancel="()=>{if(!composing&&!gridOpen)emit('close')}">
    <Alert v-if="error||props.error" :message="error||props.error" type="error" show-icon />
    <Alert v-if="dataPreparing" type="info" message="正在读取图表默认数据…" show-icon />
    <Form v-if="draft&&settings" :model="draft" layout="vertical" :disabled="disabled" @finish="submit" @compositionstart.capture="composing=true" @compositionend.capture="composing=false">
      <Tabs v-model:active-key="activeTab" :items="[{key:'style',label:'样式'},{key:'data',label:'数据'},{key:'position',label:'位置'}]" :animated="false" destroy-on-hidden>
        <template #contentRender="{item:tab}">
          <ChartSettingsFields v-if="tab.key==='style'" v-model:draft="settings" :projection="projection" :active="open" :session-key="session" panel-tab="style"
            :navigation="navigation" :navigation-key="navigationKey" :navigation-ready="dialogShown && !gridOpen && !!projection.prepared"
            :navigation-current="navigationCurrent" :date1904="draft.data.date1904" :disabled="controlsDisabled" @resource-loading="resourceLoading=$event" />
          <template v-else-if="tab.key==='data'">
            <FormItem v-if="sharedData" label="共享数据更新范围">
              <Select v-model:value="dataEditMode" :disabled="controlsDisabled" :options="[
                { value: 'duplicateIfShared', label: '为当前图表复制数据' },
                { value: 'updateShared', label: '更新所有共用该数据源的图表', disabled: !sharedData.editable },
              ]" />
            </FormItem>
            <FormItem>
              <Space wrap>
                <Button ref="gridButton" :disabled="controlsDisabled || dataEdited && preparing" @click="openDataGrid()"><template #icon><Sheet :size="14" /></template>编辑数据表</Button>
                <Button v-if="canEditDocumentChartEmbeddedWorkbook(draft)" ref="embeddedButton" :disabled="controlsDisabled || preparing" @click="openDataGrid(true)">编辑嵌入工作簿</Button>
                <Button v-if="canRefreshDocumentChartFromEmbeddedWorkbook(draft)" :disabled="controlsDisabled" @click="chooseWorkbookSource()">从嵌入工作簿更新</Button>
                <Button v-if="props.linkReader && linkedDocumentChartWorkbook(draft)" :disabled="controlsDisabled" @click="chooseWorkbookSource('linked')">从外部链接更新</Button>
                <Upload v-if="canRefreshDocumentChartFromWorkbook(draft)" accept=".xlsx,.xlsm,.xlsb,.xls,.ods" :show-upload-list="false"
                  :disabled="controlsDisabled" :before-upload="chooseWorkbookSource">
                  <Button :disabled="controlsDisabled" :loading="sourceLoading"><template #icon><FolderOpen :size="14" /></template>从工作簿更新并嵌入</Button>
                </Upload>
              </Space>
            </FormItem>
            <FormItem label="字段"><Select v-model:value="field" :options="fieldOptions" /></FormItem>
            <FormItem label="字段名称"><Input aria-label="字段名称" :value="draft.data.fields[field]" @change="event=>renameField(event.target.value ?? '')" /></FormItem>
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
      <Alert v-if="navigationError" type="warning" :message="navigationError" show-icon />
      <Space class="document-chart-actions"><Button type="primary" html-type="submit" :disabled="controlsDisabled||preparing||!!projection.error">{{inserting?'插入':'应用'}}</Button><Button v-if="!inserting" danger :disabled="controlsDisabled" @click="emit('remove')">删除图表</Button><Button :disabled="composing||gridOpen" @click="emit('close')">关闭</Button></Space>
    </Form>
  </Modal>
  <DocumentChartDataGrid v-model:open="gridOpen" :embedded="embeddedGrid" :parser-factory="parserFactory" :writer-factory="writerFactory" :unit-id="unitId" :chart="gridChart" :disabled="disabled || !open" :user-id="userId"
    :locale="locale" :region="region" :direction="direction" :theme-service="themeService" :ribbon-variant="ribbonVariant"
    :assert-access="assertGridAccess" @apply="acceptGridData" @closed="dataGridClosed" />
</template>
<style scoped>.document-chart-actions{margin-top:16px}</style>
