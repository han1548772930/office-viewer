<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Form, Modal, Progress, theme } from 'antdv-next'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { bindWorkbookCommandGuard, workbookCommandParamsSignature } from '../../api/workbook-command-guards.ts'
import type { SheetTableModel, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import type { SheetTableConfigPublication } from '../../features/sheet-tables/sheet-table-config.ts'
import { SHEET_TABLE_CONVERT_COMMAND, bindSheetTableConvertOptions, type SheetTableConvertProgress } from '../../features/sheet-tables/sheet-table-convert.ts'
import { resolveVisibleSheetSelection } from '../../features/sheet-workbench/sheet-selection.ts'

const props = defineProps<{ studio: OfficeStudio; unitId: string; sheetId: string; tableId: string; table?: SheetTableModel;
  revision: number; hostOpen: boolean; disabled: boolean; blocked: boolean; assertCurrent(revision?: number): void }>()
const emit = defineEmits<{ changed: [publication: SheetTableConfigPublication]; converted: []; error: [message: string] }>()
const { token } = theme.useToken()
const open = ref(false), busy = ref(false), error = ref(''), progress = ref<SheetTableConvertProgress>()
const disabled = computed(() => !props.hostOpen || props.disabled || props.blocked)
const percent = computed(() => progress.value?.phase === 'references' ? 99 : progress.value && progress.value.total > 0 ? Math.min(99, Math.round(progress.value.processed / progress.value.total * 100)) : 0)
const owner = shallowRef<{ studio: OfficeStudio; model: WorkbookModel; table: SheetTableModel; unitId: string; sheetId: string;
  revision: number; history: number; userId: string; generation: number; selection: ReturnType<OfficeStudio['getSelectionState']> }>()
let generation = 0, stopped = false, controller: AbortController | undefined
function close(): void {
  if (props.blocked) return
  generation++; controller?.abort(); controller = undefined; open.value = false; busy.value = false; owner.value = undefined; error.value = ''; progress.value = undefined
}
watch(() => [props.studio, props.unitId, props.sheetId, props.tableId, props.hostOpen], () => { controller?.abort(); generation++; open.value = false; busy.value = false; owner.value = undefined }, { flush: 'sync' })
onBeforeUnmount(() => { stopped = true; generation++; controller?.abort(); controller = undefined })
function show(): void {
  if (disabled.value || busy.value || !props.table) return
  try {
    props.assertCurrent(props.revision)
    const model = props.studio.getWorkbookModel(props.unitId)
    if (!model) throw new Error('表格工作簿已关闭。')
    owner.value = { studio: props.studio, model, table: cloneModel(props.table), unitId: props.unitId, sheetId: props.sheetId, revision: props.revision,
      history: props.studio.editor.history.captureSavepoint(props.unitId).generation, userId: props.studio.currentUserId, generation,
      selection: props.studio.getSelectionState(props.unitId, props.sheetId) }
    error.value = ''; progress.value = undefined; open.value = true
  } catch (failure) { emit('error', failure instanceof Error ? failure.message : String(failure)) }
}
async function submit(): Promise<void> {
  const captured = owner.value
  if (!captured || disabled.value || busy.value || !open.value) return
  const task = new AbortController(); controller = task; busy.value = true; error.value = ''
  const { studio, unitId, sheetId, revision, history, userId, table } = captured
  const closeIfOwned = () => { if (controller === task && owner.value === captured) close() }
  const hostCurrent = () => !stopped && props.hostOpen && generation === captured.generation && controller === task && props.studio === studio && props.unitId === unitId
    && props.sheetId === sheetId && props.tableId === table.id && studio.currentUserId === userId && studio.activeWorkbookId === unitId
    && studio.editor.state.activeKind === 'workbook' && studio.getWorkbookModel(unitId)?.activeSheetId === sheetId
    && studio.editor.history.captureSavepoint(unitId).generation === history
  const current = () => {
    task.signal.throwIfAborted()
    if (!hostCurrent() || disabled.value || studio.getWorkbookModel(unitId) !== captured.model || studio.getWorkbookRevision(unitId) !== revision
      || workbookCommandParamsSignature(studio.getSelectionState(unitId, sheetId)) !== workbookCommandParamsSignature(captured.selection)) throw new Error('表格转换的宿主、选区或内容版本已更改，请重新打开转换。')
    props.assertCurrent(revision)
  }
  try {
    current()
    const params = bindSheetTableConvertOptions(bindWorkbookCommandGuard({ unitId, sheetId, tableId: table.id, expectedRevision: revision,
      expectedHistoryGeneration: history, expectedUserId: userId, host: 'workbench' as const }, current), { signal: task.signal,
      onProgress: value => { if (hostCurrent()) progress.value = value } })
    const changed = await studio.executeCommand<typeof params, boolean>(SHEET_TABLE_CONVERT_COMMAND, params)
    if (!changed) { closeIfOwned(); return }
    if (!hostCurrent() || studio.getWorkbookRevision(unitId) !== revision + 1) { closeIfOwned(); return }
    const model = studio.getWorkbookModel(unitId), sheet = model?.sheets.find(sheet => sheet.id === sheetId), selection = studio.getSelectionState(unitId, sheetId)
    if (!model || !sheet || model.tables?.some(item => item.id === table.id)) { closeIfOwned(); return }
    if (!captured.selection?.primary || !selection?.primary) { emit('converted'); closeIfOwned(); return }
    const old = captured.selection, primary = captured.selection.primary, hidden = (model.tables ?? []).filter(item => item.sheetId === sheetId).flatMap(item => item.autoFilter?.filteredRows ?? [])
    const expected = resolveVisibleSheetSelection({ ranges: old.ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn,
      endCol: range.endColumn, rangeType: range.rangeType })), activeRangeIndex: old.activeRangeIndex, primary: { ...primary } },
    { ...sheet, rowCount: sheet.rowCount ?? 1_048_576, columnCount: sheet.columnCount ?? 16_384, filteredRows: sheet.autoFilter?.filteredRows }, hidden)
    if (expected.primary?.row !== selection.primary.row || expected.primary.column !== selection.primary.column) { emit('converted'); closeIfOwned(); return }
    emit('changed', { unitId, sheetId, tableId: table.id, baseRevision: revision, revision: revision + 1, historyGeneration: history, userId,
      range: { ...table.range }, columnIds: [], primary: { ...selection.primary }, removed: true })
    closeIfOwned()
  } catch (failure) {
    if (hostCurrent() && !task.signal.aborted) error.value = failure instanceof Error ? failure.message : String(failure)
  } finally {
    if (controller === task) { controller = undefined; busy.value = false }
  }
}
function afterClose(): void { void nextTick(() => { if (!stopped && !open.value) progress.value = undefined }) }
</script>
<template>
  <div class="table-convert-action" :style="{ marginTop: `${token.marginXS}px` }"><Button :disabled="disabled || busy || !table" @click="show">转换为普通区域</Button></div>
  <Modal :closable="{ afterClose: afterClose }" :open="open" title="将表格转换为普通区域" :footer="null" :width="520" :keyboard="!blocked" @cancel="close" >
    <Form layout="vertical" :disabled="disabled" :aria-busy="busy" @submit.prevent="submit">
      <p>保留数据、公式、汇总行和当前格式；移除表格筛选和关联切片器，将表格公式引用转换为普通单元格引用。可通过一次撤销恢复。</p>
      <Progress v-if="busy" :percent="percent" :status="'active'" :aria-label="progress?.phase === 'references' ? '正在转换表格引用' : '正在保留表格格式'" />
      <Alert v-if="error" type="error" :title="error" show-icon role="alert" />
      <div :style="{ display: 'flex', justifyContent: 'end', gap: `${token.marginXS}px`, marginTop: `${token.marginSM}px` }">
        <Button :disabled="blocked" @click="close">{{ busy ? '取消转换' : '取消' }}</Button>
        <Button type="primary" :loading="busy" :disabled="disabled || busy" @click="submit">确认转换为普通区域</Button>
      </div>
    </Form>
  </Modal>
</template>
