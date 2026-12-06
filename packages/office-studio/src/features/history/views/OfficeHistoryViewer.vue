<script setup lang="ts">
import { Alert, Button, Empty, Form, FormItem, Input, Listy, Modal, Pagination, Progress, Select, Slider, Space, Spin, Tag, theme } from 'antdv-next'
import { computed, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import type { DocumentModel, WorkbookModel } from '../../../domain/model'
import { workbookFromInput, documentFromInput, type WorkbookInput } from '../../../api/model-utils'
import { cloneModel } from '../../../domain/serialization'
import { prepareDocumentSnapshotInput, releaseDocumentSnapshotPreparationOwner } from '../../document/services/document-snapshot-preparation'
import { prepareWorkbookSheetImageInput } from '../../sheet-images/sheet-image-input-preparation'
import type { OfficeServerClient } from '../../collaboration/office-server-client'
import type { SyncSnapshot, SyncVersion } from '../../collaboration/office-server-protocol'
import { officeHistoryValueLabel as valueLabel } from '../office-history-value-label'
import { decodeOfficeHistoryPointer, OFFICE_HISTORY_CHANGE_KINDS,
  type OfficeHistoryChange, type OfficeHistoryChangeKind, type OfficeHistoryDifference } from '../office-history-diff'
import { prepareOfficeHistoryQuery, type OfficeHistoryQueryItem } from '../office-history-query'
import { compareOfficeHistoryText, previewHistoryText } from '../office-history-text'
import { OfficeHistorySession, type OfficeHistoryProgress } from '../office-history-session'
import OfficeHistoryCanvas from './OfficeHistoryCanvas.vue'
import type { OfficeStudio } from '../../../api/office-studio'

const props = defineProps<{ open: boolean; client: OfficeServerClient; unitId: string; sourceRevision: number; fromRevision?: number; jobId?: string;
  versions: readonly SyncVersion[]; userId: string; permissionAdminUserId?: string; owner: object; current: () => boolean; canCopy: boolean;
  historyHasMore?: boolean; historyLoading?: boolean; loadMoreHistory?: () => Promise<void>; locale?: string;
  canRestore?: boolean; currentRevision?: number; studio?: OfficeStudio }>()
const emit = defineEmits<{ 'update:open': [value: boolean]; restore: [revision: number] }>()
const { token } = theme.useToken()
const mode = ref<'single' | 'compare'>(props.fromRevision === undefined ? 'single' : 'compare')
const fromRevision = ref(props.fromRevision ?? props.sourceRevision), sourceRevision = ref(props.sourceRevision), zoom = ref(100)
const kind = ref<OfficeHistoryChangeKind | 'all'>('all'), page = ref(1), selectedIndex = ref<number>()
const scope = ref<string>(), search = ref(''), appliedSearch = ref('')
const source = shallowRef<WorkbookModel | DocumentModel>(), before = shallowRef<WorkbookModel | DocumentModel>()
const difference = shallowRef<OfficeHistoryDifference>(), progress = shallowRef<OfficeHistoryProgress>(), busy = ref(false), error = ref('')
const sourceTimestamp = ref<number>(), beforeTimestamp = ref<number>()
const snapshotOwner = Object.freeze({})
let session = new OfficeHistorySession(props.client), client = props.client, controller: AbortController | undefined, generation = 0, disposed = false
const kindLabels: Record<OfficeHistoryChangeKind, string> = { added: '新增', removed: '删除', content: '内容', format: '格式', order: '顺序' }
const prepared = computed(() => difference.value && before.value && source.value
  ? prepareOfficeHistoryQuery(difference.value, before.value, source.value) : undefined)
const rows = computed(() => prepared.value?.matchingIndices({ kind: kind.value === 'all' ? undefined : kind.value,
  sheetId: scope.value, search: appliedSearch.value }) ?? [])
const visibleRows = computed(() => rows.value.slice((page.value - 1) * 30, page.value * 30)
  .map(index => prepared.value!.item(index)!))
const selected = computed(() => selectedIndex.value === undefined ? undefined : prepared.value?.item(selectedIndex.value))
const textPath = computed(() => selected.value && decodeOfficeHistoryPointer(selected.value.change.path))
const inlineDifference = computed(() => {
  const change = selected.value?.change
  if (typeof change?.before === 'string' && typeof change.after === 'string' && ['text', 'formula', 'value'].includes(textPath.value?.at(-1) ?? '')) {
    return compareOfficeHistoryText(change.before, change.after)
  }
})
const runTextChange = computed(() => textPath.value?.at(-1) === 'text' && textPath.value?.at(-3) === 'runs' ? inlineDifference.value : undefined)
const inlineBefore = computed(() => inlineDifference.value ? previewHistoryText(inlineDifference.value.before) : undefined)
const inlineAfter = computed(() => inlineDifference.value ? previewHistoryText(inlineDifference.value.after) : undefined)
const revisionOptions = computed(() => {
  const revisions = new Set([props.sourceRevision, sourceRevision.value, fromRevision.value, ...props.versions.map(item => item.revision)])
  return [...revisions].sort((a, b) => b - a).map(value => ({ value, label: `版本 ${value}` }))
})
const kindOptions = [{ value: 'all', label: '全部变更' }, ...OFFICE_HISTORY_CHANGE_KINDS.map(value => ({ value, label: kindLabels[value] }))]
const fieldLabels: Record<string, string> = { text: '文字', value: '单元格值', formula: '公式', display: '显示内容', style: '格式', authoredStyle: '直接格式',
  font: '字体', family: '字体', size: '字号', bold: '加粗', italic: '倾斜', underline: '下划线', strike: '删除线', color: '颜色', fill: '填充',
  numberFormat: '数字格式', horizontal: '水平对齐', vertical: '垂直对齐', wrap: '自动换行', runs: '文字片段', blocks: '内容顺序',
  name: '名称', title: '标题', width: '宽度', height: '高度', position: '位置', range: '范围', rowCount: '行数', columnCount: '列数',
  columnWidths: '列宽', rowHeights: '行高', page: '页面设置', sectionSetup: '分节设置', contentControls: '内容控件', permissionRules: '权限',
  footnotes: '脚注', endnotes: '尾注', shapes: '形状', charts: '图表', slicers: '切片器', tables: '表格', sheets: '工作表', metadata: '对象属性' }
function changeLabel(change: OfficeHistoryChange): string {
  const parts = decodeOfficeHistoryPointer(change.path), field = [...parts].reverse().find(part => !part.startsWith('@') && !/^\d+(?::\d+)?$/u.test(part))
  return `${kindLabels[change.kind]} · ${fieldLabels[field ?? ''] ?? '对象属性'}`
}
function rowLocation(item: OfficeHistoryQueryItem): string {
  return item.after?.label ?? item.before?.label ?? '文档设置'
}
function selectRow(index: number): void {
  selectedIndex.value = index
  const position = rows.value.indexOf(index)
  if (position >= 0) page.value = Math.floor(position / 30) + 1
}
function step(direction: -1 | 1): void {
  const position = selectedIndex.value === undefined ? -1 : rows.value.indexOf(selectedIndex.value)
  const next = rows.value[Math.max(0, Math.min(rows.value.length - 1, position + direction))]
  if (next !== undefined) selectRow(next)
}
function cancel(): void { generation++; controller?.abort(); session.cancel(); busy.value = false }
async function prepare(snapshot: SyncSnapshot, signal: AbortSignal, current: () => boolean): Promise<WorkbookModel | DocumentModel> {
  if (snapshot.model.kind === 'workbook') {
    const prepared = await prepareWorkbookSheetImageInput(snapshot.model, { signal, current })
    return workbookFromInput(prepared as unknown as WorkbookInput)
  }
  const prepared = await prepareDocumentSnapshotInput(snapshot.model as unknown as Partial<DocumentModel> & Record<string, unknown>, { signal, current, owner: snapshotOwner,
    workerFactory: props.studio && (() => props.studio!.createAuxiliaryWorker('documentSnapshot', props.unitId)) })
  return documentFromInput(prepared)
}
async function load(): Promise<void> {
  cancel(); const publication = ++generation
  source.value = undefined; before.value = undefined; difference.value = undefined; progress.value = undefined; selectedIndex.value = undefined
  error.value = ''; page.value = 1; sourceTimestamp.value = undefined; beforeTimestamp.value = undefined
  if (!props.open || disposed) return
  if (!props.current()) { emit('update:open', false); return }
  if (client !== props.client) { session.dispose(); client = props.client; session = new OfficeHistorySession(client) }
  const request = { unitId: props.unitId, sourceRevision: sourceRevision.value, ...(mode.value === 'compare' ? { fromRevision: fromRevision.value } : {}),
    ...(props.jobId && mode.value === 'compare' && sourceRevision.value === props.sourceRevision && fromRevision.value === props.fromRevision ? { jobId: props.jobId } : {}) }
  const owner = props.owner, task = new AbortController(); controller = task; busy.value = true
  const current = () => !disposed && !task.signal.aborted && props.open && generation === publication && props.owner === owner && props.current()
  try {
    const preview = await session.open(request, { signal: task.signal, current, onProgress: value => { if (current()) progress.value = value } })
    const nextSource = await prepare(preview.source, task.signal, current)
    const nextBefore = preview.before ? preview.before === preview.source ? cloneModel(nextSource) : await prepare(preview.before, task.signal, current) : undefined
    if (!current()) return
    source.value = nextSource; before.value = nextBefore; difference.value = preview.difference
    sourceTimestamp.value = preview.source.timestamp; beforeTimestamp.value = preview.before?.timestamp
    if (scope.value && !prepared.value?.scopes.some(item => item.sheetId === scope.value)) scope.value = undefined
    selectedIndex.value = rows.value[0]
  } catch (reason) {
    if (generation === publication && !task.signal.aborted && !disposed) error.value = reason instanceof Error ? reason.message : '历史版本读取失败。'
  } finally { if (generation === publication) { busy.value = false; controller = undefined } }
}
async function loadMore(): Promise<void> {
  try { await props.loadMoreHistory?.() } catch (reason) { if (!disposed) error.value = reason instanceof Error ? reason.message : '历史分页失败。' }
}
watch(() => [props.sourceRevision, props.fromRevision, props.unitId, props.owner] as const, () => {
  mode.value = props.fromRevision === undefined ? 'single' : 'compare'; sourceRevision.value = props.sourceRevision
  fromRevision.value = props.fromRevision ?? props.versions.find(item => item.revision < props.sourceRevision)?.revision ?? props.sourceRevision
  kind.value = 'all'; scope.value = undefined; search.value = ''; appliedSearch.value = ''
}, { immediate: true })
watch(() => [props.open, props.unitId, props.client, props.owner, props.jobId, mode.value, sourceRevision.value, fromRevision.value] as const,
  () => { void load() }, { immediate: true, flush: 'post' })
watch([kind, scope, appliedSearch], () => { page.value = 1; selectedIndex.value = rows.value[0] })
onBeforeUnmount(() => { disposed = true; cancel(); session.dispose(); releaseDocumentSnapshotPreparationOwner(snapshotOwner) })
</script>

<template>
  <Modal :open="open" :title="mode === 'compare' ? '历史版本对比' : '历史版本预览'" width="94vw" :footer="null" destroy-on-hidden
    :styles="{ container: { top: '18px' }, body: { height: 'calc(100vh - 145px)', display: 'flex', flexDirection: 'column', padding: token.padding + 'px' } }"
    @cancel="emit('update:open', false)">
    <Alert v-if="error" type="error" :message="error" show-icon closable @close="error = ''" />
    <Form layout="inline" :model="{ mode, fromRevision, sourceRevision, zoom }" class="history-toolbar">
      <FormItem label="视图" name="mode"><Select v-model:value="mode" :options="[{ value: 'single', label: '版本预览' }, { value: 'compare', label: '版本对比' }]" /></FormItem>
      <FormItem v-if="mode === 'compare'" label="原版本" name="fromRevision"><Select v-model:value="fromRevision" :options="revisionOptions" :style="{ width: '130px' }" /></FormItem>
      <FormItem :label="mode === 'compare' ? '新版本' : '版本'" name="sourceRevision"><Select v-model:value="sourceRevision" :options="revisionOptions" :style="{ width: '130px' }" /></FormItem>
      <FormItem label="缩放" name="zoom"><Slider v-model:value="zoom" :min="20" :max="200" :step="10" :style="{ width: '120px' }" /></FormItem>
      <Space><span>{{ zoom }}%</span><Button v-if="historyHasMore" :loading="historyLoading" @click="loadMore">更多版本</Button><Button v-if="busy" @click="cancel">取消读取</Button><Button v-else @click="load">重新读取</Button>
        <Button v-if="canRestore && source && sourceRevision !== currentRevision" :disabled="busy" @click="emit('restore', sourceRevision)">恢复此版本</Button>
      </Space>
    </Form>
    <Alert v-if="difference?.axisIdentityFallback" type="warning" message="部分工作表缺少可用的行列身份，已按版本中的单元格坐标比较。" show-icon />
    <div v-if="busy" class="history-loading"><Spin /><span>{{ progress?.stage === 'comparing' ? '正在比较确认版本' : '正在读取历史版本' }}</span><Progress v-if="progress?.job?.total" :percent="Math.min(100, Math.round(progress.job.completed / progress.job.total * 100))" /></div>
    <div v-else-if="source" class="history-content" :class="{ comparing: mode === 'compare' }">
      <aside v-if="difference" class="history-change-list" :style="{ borderColor: token.colorBorderSecondary }">
        <Form layout="vertical" :model="{ kind, scope, search }" @finish="appliedSearch = search">
          <FormItem label="变更分类" name="kind"><Select v-model:value="kind" :options="kindOptions" /></FormItem>
          <FormItem v-if="prepared?.scopes.length" label="工作表范围" name="scope">
            <Select v-model:value="scope" allow-clear placeholder="所有工作表" :options="prepared.scopes.map(item => ({ value: item.sheetId, label: item.label }))" />
          </FormItem>
          <FormItem label="搜索变更" name="search"><Input.Search v-model:value="search" allow-clear @search="value => { appliedSearch = value }" /></FormItem>
        </Form>
        <Space wrap><Tag v-for="changeKind in OFFICE_HISTORY_CHANGE_KINDS" :key="changeKind">{{ kindLabels[changeKind] }} {{ difference.counts[changeKind] }}</Tag></Space>
        <Space class="history-change-navigation"><Button :disabled="!rows.length || selectedIndex === rows[0]" @click="step(-1)">上一处</Button><Button :disabled="!rows.length || selectedIndex === rows.at(-1)" @click="step(1)">下一处</Button></Space>
        <Listy :items="visibleRows" row-key="index" :row-hoverable="false" class="history-change-rows">
          <template #itemRender="item"><Button type="text" class="history-change-button" :aria-pressed="selectedIndex === item.index" :style="{ background: selectedIndex === item.index ? token.colorPrimaryBg : undefined }" @click="selectRow(item.index)"><span>{{ changeLabel(item.change) }}</span><span :style="{ color: token.colorTextSecondary }">{{ rowLocation(item) }}</span></Button></template>
        </Listy>
        <Empty v-if="!rows.length" description="所选分类没有差异" :image="Empty.PRESENTED_IMAGE_SIMPLE" />
        <Pagination v-if="rows.length > 30" v-model:current="page" :page-size="30" :total="rows.length" :show-size-changer="false" size="small" />
      </aside>
      <div class="history-version-panes">
        <div v-if="before" class="history-version-pane"><p :style="{ color: token.colorTextSecondary }">版本 {{ fromRevision }} · {{ beforeTimestamp === undefined ? '' : new Date(beforeTimestamp).toLocaleString() }}</p><OfficeHistoryCanvas :studio="studio" :model="before" :revision="fromRevision" :user-id="userId" :permission-admin-user-id="permissionAdminUserId" :zoom="zoom" :location="selected?.before" :can-copy="canCopy" :locale="locale" :text-changes="runTextChange?.before" :text-prefix-length="runTextChange?.prefixLength" /></div>
        <div class="history-version-pane"><p :style="{ color: token.colorTextSecondary }">版本 {{ sourceRevision }} · {{ sourceTimestamp === undefined ? '' : new Date(sourceTimestamp).toLocaleString() }}</p><OfficeHistoryCanvas :studio="studio" :model="source" :revision="sourceRevision" :user-id="userId" :permission-admin-user-id="permissionAdminUserId" :zoom="zoom" :location="selected?.after" :can-copy="canCopy" :locale="locale" :text-changes="runTextChange?.after" :text-prefix-length="runTextChange?.prefixLength" /></div>
        <div v-if="selected" class="history-change-values" :style="{ background: token.colorBgContainer, borderColor: token.colorBorderSecondary,
          userSelect: canCopy ? undefined : 'none' }" @copy="event => { if (!canCopy) event.preventDefault() }">
          <span>{{ changeLabel(selected.change) }}</span>
          <span>
            <template v-if="inlineBefore?.length"><span v-for="(segment, index) in inlineBefore" :key="index" :style="{ background: segment.kind === 'delete' ? token.colorErrorBg : undefined }">{{ segment.text }}</span></template>
            <template v-else>{{ valueLabel(selected.change.before) }}</template>
          </span>
          <span aria-hidden="true">→</span>
          <span>
            <template v-if="inlineAfter?.length"><span v-for="(segment, index) in inlineAfter" :key="index" :style="{ background: segment.kind === 'insert' ? token.colorSuccessBg : undefined }">{{ segment.text }}</span></template>
            <template v-else>{{ valueLabel(selected.change.after) }}</template>
          </span>
        </div>
      </div>
    </div>
    <Empty v-else description="选择历史版本以预览" />
  </Modal>
</template>

<style scoped>
.history-toolbar { flex: none; margin-bottom: 12px; row-gap: 8px; }
.history-loading { min-height: 0; flex: 1; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 16px; }
.history-content { display: flex; flex: 1; min-height: 0; gap: 12px; }
.history-change-list { width: 240px; flex: none; display: flex; flex-direction: column; min-height: 0; padding-right: 10px; border-right: 1px solid; }
.history-change-navigation { margin-top: 10px; }
.history-change-rows { flex: 1; min-height: 0; overflow: auto; }
.history-change-button { width: 100%; height: auto; text-align: left; display: flex; flex-direction: column; align-items: flex-start; white-space: normal; }
.history-version-panes { display: flex; position: relative; flex: 1; min-width: 0; gap: 10px; padding-bottom: 62px; }
.history-version-pane { flex: 1; min-width: 0; display: flex; flex-direction: column; min-height: 0; }
.history-version-pane > p { flex: none; margin: 0 0 6px; }
.history-version-pane :deep(.history-canvas) { flex: 1; min-height: 0; }
.history-change-values { position: absolute; bottom: 0; left: 0; right: 0; max-height: 58px; display: flex; align-items: flex-start; gap: 10px; overflow: auto; padding: 8px; border: 1px solid; white-space: pre-wrap; overflow-wrap: anywhere; }
.history-change-values > span { flex: 1; }
.history-change-values > span:first-child, .history-change-values > span:nth-child(3) { flex: none; }
</style>
