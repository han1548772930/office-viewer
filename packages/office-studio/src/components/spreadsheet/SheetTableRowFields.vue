<script setup lang="ts">
import { Button, Checkbox, FormItem, Input, InputNumber, Modal } from 'antdv-next'
import { computed, onBeforeUnmount, ref, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import type { SheetTableModel } from '../../domain/model.ts'
import { sheetTableDataRows } from '../../features/sheet-tables/sheet-table-filter.ts'
import { SHEET_TABLE_ROW_COMMANDS, SheetTableRowMergeConfirmationError, type SheetTableRowCommandInput } from '../../features/sheet-tables/sheet-table-rows.ts'
import { SHEET_TABLE_CALCULATED_COLUMN_COMMAND } from '../../features/sheet-tables/sheet-table-calculated-columns.ts'
import type { SheetTableColumnPublication } from '../../features/sheet-tables/sheet-table-columns.ts'
import { resolveVisibleSheetSelection } from '../../features/sheet-workbench/sheet-selection.ts'

const props = defineProps<{ studio: OfficeStudio; unitId: string; sheetId: string; table: SheetTableModel; column: number;
  primary?: { row: number; column: number }; revision: number; disabled: boolean; blocked: boolean; assertCurrent(revision?: number): void }>()
const emit = defineEmits<{ changed: [structure?: SheetTableColumnPublication]; error: [message: string] }>()
const rowNumber = ref<number | null>(null), count = ref<number | null>(1), formula = ref(''), array = ref(false)
const confirmation = ref<{ action: 'insert' | 'remove'; input: SheetTableRowCommandInput; merges: number }>()
const rows = computed(() => sheetTableDataRows(props.table)), controlsDisabled = computed(() => props.disabled || props.blocked)
const field = computed(() => props.table.columns[props.column - props.table.range.startCol])
const dataCount = computed(() => Math.max(0, rows.value.endRow - rows.value.startRow + 1))
const composing = ref(false), saving = ref(false)
const applied = ref<{ id: string; value: string; array: boolean }>()
const formulaDisabled = computed(() => controlsDisabled.value || composing.value || saving.value || !field.value || !!confirmation.value)
const canStop = computed(() => !formulaDisabled.value && !!field.value?.formula?.trim())
let generation = 0, stopped = false
watch(() => [props.unitId, props.sheetId, props.table.id, props.revision], () => {
  generation++; confirmation.value = undefined
  rowNumber.value = Math.max(rows.value.startRow, Math.min(props.primary?.row ?? rows.value.startRow, Math.max(rows.value.startRow, rows.value.endRow))) + 1
}, { immediate: true })
watch([() => props.studio, () => props.unitId, () => props.sheetId, () => props.table.id, () => props.column, () => field.value?.id], () => {
  applied.value = undefined; composing.value = false
  formula.value = field.value?.formula ?? ''; array.value = field.value?.formulaIsArray === true
}, { immediate: true })
watch([() => field.value?.formula, () => field.value?.formulaIsArray], () => {
  formula.value = field.value?.formula ?? ''; array.value = field.value?.formulaIsArray === true
  if (applied.value?.value !== formula.value || applied.value?.array !== array.value) applied.value = undefined
})
watch([formula, array], () => {
  if (applied.value?.value !== formula.value || applied.value?.array !== array.value) applied.value = undefined
})
onBeforeUnmount(() => { stopped = true; generation++; confirmation.value = undefined })
function validCount(): number {
  if (count.value === null || !Number.isSafeInteger(count.value) || count.value < 1 || count.value > 1_048_576) throw new RangeError('请输入有效的表格行数。')
  return count.value
}
function run(action: 'before' | 'after' | 'append' | 'remove'): void {
  if (controlsDisabled.value) return
  try {
    const amount = validCount()
    if (action !== 'append' && (rowNumber.value === null || !Number.isSafeInteger(rowNumber.value))) throw new RangeError('请输入工作表行号。')
    const index = action === 'append' ? rows.value.endRow + 1 : Number(rowNumber.value) - 1 + Number(action === 'after')
    publish(action === 'remove' ? 'remove' : 'insert', { unitId: props.unitId, sheetId: props.sheetId, tableId: props.table.id, index, count: amount,
      expectedRevision: props.revision, expectedHistoryGeneration: props.studio.editor.history.captureSavepoint(props.unitId).generation,
      expectedUserId: props.studio.currentUserId, host: 'workbench' })
  } catch (failure) { emit('error', failure instanceof Error ? failure.message : String(failure)) }
}
function publish(action: 'insert' | 'remove', input: SheetTableRowCommandInput): void {
  const version = generation, studio = props.studio, selected = studio.getSelectionState(input.unitId, props.sheetId)
  const current = () => {
    if (stopped || version !== generation || props.studio !== studio || props.unitId !== input.unitId || props.sheetId !== input.sheetId
      || props.table.id !== input.tableId || controlsDisabled.value) throw new Error('表格行编辑宿主已改变。')
    props.assertCurrent(input.expectedRevision)
  }
  current()
  try {
    if (!studio.executeCommandSync(SHEET_TABLE_ROW_COMMANDS[action], bindWorkbookCommandGuard(input, current))) return
    if (stopped || version !== generation || props.studio !== studio || props.unitId !== input.unitId || props.sheetId !== input.sheetId) return
    const workbook = studio.getWorkbookModel(input.unitId), table = workbook?.tables?.find(table => table.id === input.tableId && table.sheetId === input.sheetId)
    const sheet = workbook?.sheets.find(sheet => sheet.id === input.sheetId), next = studio.getSelectionState(input.unitId, props.sheetId)
    if (!workbook || !table || !sheet || !selected || !next?.primary) return
    const data = sheetTableDataRows(table), row = data.startRow <= data.endRow ? Math.min(input.index, data.endRow) : table.range.startRow
    const col = selected.primary && selected.primary.column >= table.range.startCol && selected.primary.column <= table.range.endCol ? selected.primary.column : table.range.startCol
    const hidden = (workbook.tables ?? []).filter(table => table.sheetId === sheet.id).flatMap(table => table.autoFilter?.filteredRows ?? [])
    const expected = resolveVisibleSheetSelection({ ranges: [{ startRow: row, endRow: row, startCol: col, endCol: col }], activeRangeIndex: 0,
      primary: { row, column: col } }, { ...sheet, rowCount: sheet.rowCount ?? 1_048_576, columnCount: sheet.columnCount ?? 16_384, filteredRows: sheet.autoFilter?.filteredRows }, hidden)
    const revision = studio.getWorkbookRevision(input.unitId)
    if (revision === (input.expectedRevision ?? -1) + 1 && studio.currentUserId === input.expectedUserId
      && studio.editor.history.captureSavepoint(input.unitId).generation === input.expectedHistoryGeneration
      && expected.primary?.row === next.primary.row && expected.primary.column === next.primary.column) {
      emit('changed', { unitId: input.unitId, sheetId: table.sheetId, tableId: table.id, baseRevision: input.expectedRevision!, revision,
        historyGeneration: input.expectedHistoryGeneration!, userId: studio.currentUserId, range: { ...table.range },
        columnIds: table.columns.map(column => column.id), primary: { ...next.primary } })
    }
  } catch (failure) {
    if (failure instanceof SheetTableRowMergeConfirmationError && !input.dismantlePartialMerges) {
      confirmation.value = { action, input: { ...input }, merges: failure.ranges.length }; return
    }
    throw failure
  }
}
function confirm(): void {
  const request = confirmation.value
  if (!request || controlsDisabled.value) return
  try { publish(request.action, { ...request.input, dismantlePartialMerges: true }); confirmation.value = undefined }
  catch (failure) { confirmation.value = undefined; emit('error', failure instanceof Error ? failure.message : String(failure)) }
}
function applyFormula(stop = false): void {
  if (formulaDisabled.value || (stop ? !canStop.value : !formula.value.trim())) return
  const draft = formula.value, asArray = array.value
  saving.value = true; applied.value = undefined
  try {
    const column = props.table.columns[props.column - props.table.range.startCol]
    if (!column) throw new Error('计算列字段已更改。')
    const version = generation, studio = props.studio, unitId = props.unitId, sheetId = props.sheetId, tableId = props.table.id, revision = props.revision
    const current = () => {
      if (stopped || version !== generation || studio !== props.studio || unitId !== props.unitId || sheetId !== props.sheetId || tableId !== props.table.id
        || controlsDisabled.value || composing.value || field.value?.id !== column.id || formula.value !== draft || array.value !== asArray) throw new Error('计算列宿主已更改。')
      props.assertCurrent(revision)
    }
    current()
    const changed = studio.executeCommandSync(SHEET_TABLE_CALCULATED_COLUMN_COMMAND, bindWorkbookCommandGuard({ unitId, sheetId, tableId,
      calculatedColumn: { columnId: column.id, formula: stop ? '' : draft, formulaIsArray: asArray }, expectedRevision: revision,
      expectedHistoryGeneration: studio.editor.history.captureSavepoint(unitId).generation, expectedUserId: studio.currentUserId, host: 'workbench' }, current))
    if (changed && !stopped && version === generation && studio === props.studio && unitId === props.unitId && sheetId === props.sheetId
      && props.table.id === tableId && field.value?.id === column.id) {
      const stored = studio.getWorkbookModel(unitId)?.tables?.find(item => item.id === tableId && item.sheetId === sheetId)
        ?.columns.find(item => item.id === column.id)
      if (stored) {
        formula.value = stored.formula ?? ''; array.value = stored.formulaIsArray === true
        applied.value = { id: column.id, value: formula.value, array: array.value }
      }
      emit('changed')
    }
  } catch (failure) { emit('error', failure instanceof Error ? failure.message : String(failure)) }
  finally { saving.value = false }
}
</script>

<template>
  <FormItem label="目标工作表行号"><InputNumber v-model:value="rowNumber" :min="rows.startRow + 1" :max="Math.max(rows.startRow, rows.endRow) + 1" :precision="0" :disabled="controlsDisabled" aria-label="表格数据行号" /></FormItem>
  <FormItem label="编辑行数"><InputNumber v-model:value="count" :min="1" :max="1048576" :precision="0" :disabled="controlsDisabled" aria-label="表格编辑行数" /></FormItem>
  <div class="table-row-actions"><Button :disabled="controlsDisabled" @click="run('before')">在上方插入表格行</Button><Button :disabled="controlsDisabled || rows.endRow < rows.startRow" @click="run('after')">在下方插入表格行</Button><Button :disabled="controlsDisabled" @click="run('append')">在表末追加数据行</Button><Button danger :disabled="controlsDisabled || rows.endRow < rows.startRow" @click="run('remove')">删除表格数据行</Button></div>
  <div :key="field?.id" @compositionstart.capture="composing = true" @compositionend.capture="composing = false">
    <FormItem label="此字段计算列公式"><Input.TextArea v-model:value="formula" :rows="2" :maxlength="32768" :disabled="controlsDisabled" aria-label="表格计算列公式" placeholder="例如：=[@单价]*[@数量]" /></FormItem>
  </div>
  <FormItem :label="null"><Checkbox v-model:checked="array" :disabled="formulaDisabled">每行使用单格数组公式</Checkbox></FormItem>
  <p>应用后立即覆盖此列的 {{ dataCount }} 个数据单元格，不包含表头和汇总行。停止自动填充会保留现有单元格。操作可撤销。</p>
  <div class="table-row-actions"><Button :disabled="formulaDisabled || !formula.trim()" @click="applyFormula()">应用到此表格列</Button><Button :disabled="!canStop" @click="applyFormula(true)">停止此列自动填充</Button></div>
  <p v-if="applied && applied.id === field?.id" role="status">列设置已应用</p>
  <Modal :open="!!confirmation" title="拆分合并并移动表格行" :footer="null" :width="420" :keyboard="!blocked" @cancel="!blocked && (confirmation = undefined)">
    <p>下方移动区域需要拆分 {{ confirmation?.merges }} 个跨越表格列带的合并单元格。拆分和行编辑共用一次撤销。</p>
    <div class="table-row-actions"><Button :disabled="blocked" @click="confirmation = undefined">取消</Button><Button type="primary" :disabled="controlsDisabled" @click="confirm">确认拆分并继续</Button></div>
  </Modal>
</template>

<style scoped>
.table-row-actions { display: flex; flex-wrap: wrap; gap: 8px; }
p { margin: 0; font-size: 12px; line-height: 1.6; }
</style>
