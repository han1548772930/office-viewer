<script setup lang="ts">
import { computed, ref } from 'vue'
import { Checkbox, FormItem, Input, Select } from 'antdv-next'
import type { SheetTableModel } from '../../domain/model.ts'
import type { SheetTableDesignChanges, SheetTableDesignColumnInput } from '../../features/sheet-tables/sheet-table-design.ts'
import { SHEET_TABLE_TOTALS_FUNCTIONS, type SheetTableTotalsFunction } from '../../features/sheet-tables/sheet-table-totals.ts'
const props = defineProps<{ table: SheetTableModel; modelValue: SheetTableDesignChanges; activeColumnId: string; disabled: boolean }>()
const emit = defineEmits<{ 'update:modelValue': [value: SheetTableDesignChanges] }>()
const selectedColumn = ref(props.activeColumnId || props.table.columns[0]?.id || '')
const columns = computed(() => props.table.columns.map(column => ({ value: column.id, label: column.name })))
const functions = { none: '无（文本标签）', average: '平均值', count: '非空计数', countNums: '数值计数', max: '最大值', min: '最小值', sum: '求和', stdDev: '标准偏差', var: '方差', custom: '自定义公式' }
const options = SHEET_TABLE_TOTALS_FUNCTIONS.map(value => ({ value, label: functions[value] }))
const totals = computed(() => props.modelValue.showTotalsRow ?? props.table.showTotalsRow)
const current = computed<SheetTableDesignColumnInput>(() => {
  const edited = props.modelValue.totalsColumns?.find(column => column.columnId === selectedColumn.value)
  if (edited) return edited
  const column = props.table.columns.find(column => column.id === selectedColumn.value)
  const func = column?.totalsRowFunction
  return { columnId: selectedColumn.value,
    function: SHEET_TABLE_TOTALS_FUNCTIONS.some(value => value === func) ? func as SheetTableTotalsFunction : column?.totalsRowFormula ? 'custom' : 'none',
    formula: column?.totalsRowFormula ?? '', formulaIsArray: column?.totalsRowFormulaIsArray ?? false, label: column?.totalsRowLabel ?? '' }
})
function toggle(key: Exclude<keyof SheetTableDesignChanges, 'totalsColumns'>, value: boolean): void {
  if (!props.disabled) emit('update:modelValue', { ...props.modelValue, [key]: value })
}
function update(patch: Partial<SheetTableDesignColumnInput>): void {
  if (props.disabled || !selectedColumn.value) return
  const next = { ...current.value, ...patch }
  if (patch.function !== undefined) {
    if (patch.function !== 'custom') { delete next.formula; delete next.formulaIsArray }
    if (patch.function !== 'none') delete next.label
  }
  if (next.function !== 'custom') { delete next.formula; delete next.formulaIsArray }
  if (next.function !== 'none') delete next.label
  const entries = [...(props.modelValue.totalsColumns ?? []).filter(column => column.columnId !== selectedColumn.value), next]
  emit('update:modelValue', { ...props.modelValue, totalsColumns: entries })
}
</script>
<template>
  <div data-sheet-table-design-fields>
    <FormItem :label="null"><Checkbox :checked="totals" :disabled="disabled" @update:checked="toggle('showTotalsRow', $event)">显示表格汇总行</Checkbox></FormItem>
    <FormItem :label="null"><Checkbox :checked="modelValue.showFirstColumn === true" :indeterminate="modelValue.showFirstColumn === undefined" :disabled="disabled" @update:checked="toggle('showFirstColumn', $event)">强调表格首列</Checkbox></FormItem>
    <FormItem :label="null"><Checkbox :checked="modelValue.showLastColumn === true" :indeterminate="modelValue.showLastColumn === undefined" :disabled="disabled" @update:checked="toggle('showLastColumn', $event)">强调表格末列</Checkbox></FormItem>
    <FormItem :label="null"><Checkbox :checked="modelValue.showRowStripes !== false" :disabled="disabled" @update:checked="toggle('showRowStripes', $event)">表格交替行底纹</Checkbox></FormItem>
    <FormItem :label="null"><Checkbox :checked="modelValue.showColumnStripes === true" :disabled="disabled" @update:checked="toggle('showColumnStripes', $event)">表格交替列底纹</Checkbox></FormItem>
    <template v-if="totals">
      <FormItem label="汇总字段" name="table-totals-column"><Select v-model:value="selectedColumn" :options="columns" :disabled="disabled" aria-label="汇总字段" /></FormItem>
      <FormItem label="汇总方式" name="table-totals-function"><Select :value="current.function" :options="options" :disabled="disabled" aria-label="汇总方式" @update:value="value => { if (SHEET_TABLE_TOTALS_FUNCTIONS.some(item => item === value)) update({ function: value as SheetTableTotalsFunction }) }" /></FormItem>
      <FormItem v-if="current.function === 'custom'" label="汇总公式"><Input.TextArea :value="current.formula ?? ''" :rows="2" :maxlength="32768" :disabled="disabled" aria-label="汇总公式" placeholder="=SUBTOTAL(109,Table1[Amount])" @update:value="update({ formula: String($event ?? '') })" /></FormItem>
      <FormItem v-if="current.function === 'custom'" :label="null"><Checkbox :checked="current.formulaIsArray === true" :disabled="disabled" @update:checked="update({ formulaIsArray: $event })">汇总格使用单格数组公式</Checkbox></FormItem>
      <FormItem v-if="current.function === 'none'" label="汇总标签"><Input :value="current.label ?? ''" :maxlength="32768" :disabled="disabled" aria-label="汇总标签" @update:value="update({ label: String($event ?? '') })" /></FormItem>
    </template>
  </div>
</template>
