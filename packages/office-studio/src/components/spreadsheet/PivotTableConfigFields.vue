<script setup lang="ts">
import { Checkbox, FormItem, InputNumber, Select } from 'antdv-next'
import { computed, inject, useId } from 'vue'
import type { PivotDateGroupingMode, PivotTableOptions } from '../../domain/model.ts'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'

const props = defineProps<{ options: PivotTableOptions; dateGroupingMode: PivotDateGroupingMode; disabled: boolean }>()
const emit = defineEmits<{ change: [options: Partial<PivotTableOptions>]; 'date-grouping': [mode: PivotDateGroupingMode] }>()
const translate = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const t = (key: string, fallback: string) => translate(`sheets-pivot-ui.config.${key}`, fallback)
const id = `pivot-config-${useId()}`
const layout = computed(() => props.options.layout ?? 'tabular')
const layoutOptions = computed(() => [
  { value: 'tabular', label: t('layoutTabular', '表格形式') },
  { value: 'outline', label: t('layoutOutline', '大纲形式') },
  { value: 'compact', label: t('layoutCompact', '紧凑形式') },
])
const groupingOptions = computed(() => [
  { value: 'derived', label: t('dateGroupingLegacy', '按日期组合') },
  { value: 'excelLike', label: t('dateGroupingExcelLike', '按日期单位（Excel 样式）') },
])
const subtotalOptions = computed(() => [
  { value: 'top', label: t('rowSubtotalTop', '组的顶部') },
  { value: 'bottom', label: t('rowSubtotalBottom', '组的底部') },
])
const directionOptions = computed(() => [
  { value: 'down', label: t('pageDownThenOver', '先向下，再向右') },
  { value: 'over', label: t('pageOverThenDown', '先向右，再向下') },
])
function setLayout(value: unknown) {
  if (!props.disabled && (value === 'compact' || value === 'outline' || value === 'tabular')) emit('change', { layout: value })
}
function setGrouping(value: unknown) {
  if (!props.disabled && (value === 'derived' || value === 'excelLike')) emit('date-grouping', value)
}
function setSubtotal(value: unknown) {
  if (!props.disabled && (value === 'top' || value === 'bottom')) emit('change', { rowSubtotalPosition: value })
}
function setWrap(value: unknown) {
  if (!props.disabled && typeof value === 'number' && Number.isSafeInteger(value) && value >= 1 && value <= 20) emit('change', { pageWrap: value })
}
function setFlag(key: 'repeatRowLabels' | 'repeatColLabels' | 'showRowSubtotals' | 'showColSubtotals' | 'showRowGrandTotal' | 'showColGrandTotal', checked: unknown) {
  if (typeof checked === 'boolean' && !props.disabled && !(key === 'repeatRowLabels' && layout.value === 'compact')) emit('change', { [key]: checked })
}
</script>

<template>
  <div class="pivot-config-fields" data-testid="pivot-table-config-fields">
    <section :aria-label="t('displaySection', '显示')">
      <h3>{{ t('displaySection', '显示') }}</h3>
      <FormItem :label="t('dateGroupingMode', '日期分组模式')" :html-for="`${id}-date`">
        <Select :id="`${id}-date`" :value="dateGroupingMode" :options="groupingOptions" :disabled="disabled" size="small" @change="setGrouping" />
      </FormItem>
      <FormItem :label="t('layout', '报表布局')" :html-for="`${id}-layout`">
        <Select :id="`${id}-layout`" :value="layout" :options="layoutOptions" :disabled="disabled" size="small" @change="setLayout" />
      </FormItem>
      <FormItem><Checkbox :checked="options.repeatRowLabels" :disabled="disabled || layout === 'compact'" @update:checked="value => setFlag('repeatRowLabels', value)">{{ t('repeatRowLabels', '重复行标签') }}</Checkbox></FormItem>
      <FormItem><Checkbox :checked="options.repeatColLabels === true" :disabled="disabled" @update:checked="value => setFlag('repeatColLabels', value)">{{ t('repeatColLabels', '重复列标签') }}</Checkbox></FormItem>
    </section>
    <section :aria-label="t('totalsSection', '小计与总计')">
      <h3>{{ t('totalsSection', '小计与总计') }}</h3>
      <FormItem><Checkbox :checked="options.showRowSubtotals" :disabled="disabled" @update:checked="value => setFlag('showRowSubtotals', value)">{{ t('showRowSubtotal', '显示行小计') }}</Checkbox></FormItem>
      <FormItem v-if="layout === 'outline'" :label="t('rowSubtotalPosition', '行小计位置')" :html-for="`${id}-subtotal`">
        <Select :id="`${id}-subtotal`" :value="options.rowSubtotalPosition ?? 'top'" :options="subtotalOptions" :disabled="disabled" size="small" @change="setSubtotal" />
      </FormItem>
      <FormItem><Checkbox :checked="options.showRowGrandTotal" :disabled="disabled" @update:checked="value => setFlag('showRowGrandTotal', value)">{{ t('showRowGrandTotal', '显示行总计') }}</Checkbox></FormItem>
      <FormItem><Checkbox :checked="options.showColSubtotals" :disabled="disabled" @update:checked="value => setFlag('showColSubtotals', value)">{{ t('showColSubtotal', '显示列小计') }}</Checkbox></FormItem>
      <FormItem><Checkbox :checked="options.showColGrandTotal" :disabled="disabled" @update:checked="value => setFlag('showColGrandTotal', value)">{{ t('showColGrandTotal', '显示列总计') }}</Checkbox></FormItem>
    </section>
    <section :aria-label="t('pageSection', '筛选字段布局')">
      <h3>{{ t('pageSection', '筛选字段布局') }}</h3>
      <FormItem :label="t('pageWrap', '报表筛选字段数量')" :html-for="`${id}-wrap`">
        <InputNumber :id="`${id}-wrap`" :value="options.pageWrap ?? 1" :min="1" :max="20" :precision="0" :controls="false" :disabled="disabled" size="small" @change="setWrap" />
      </FormItem>
      <p>{{ options.pageOverThenDown ? t('pageWrapOverThenDownHelp', '达到此字段数量后开始新行。') : t('pageWrapDownThenOverHelp', '达到此字段数量后开始新列。') }}</p>
      <FormItem :label="t('pageDirection', '排列字段')" :html-for="`${id}-direction`">
        <Select :id="`${id}-direction`" :value="options.pageOverThenDown ? 'over' : 'down'" :options="directionOptions" :disabled="disabled" size="small" @change="value => { if (!disabled && (value === 'over' || value === 'down')) emit('change', { pageOverThenDown: value === 'over' }) }" />
      </FormItem>
    </section>
  </div>
</template>

<style scoped>
.pivot-config-fields { display: flex; flex-direction: column; gap: 20px; padding: 16px 0; }
.pivot-config-fields section { display: flex; flex-direction: column; gap: 12px; min-width: 0; }
.pivot-config-fields h3 { margin: 0; color: var(--pivot-secondary); font-size: 14px; font-weight: 500; }
.pivot-config-fields :deep(.ant-select) { width: 100%; }
.pivot-config-fields :deep(.ant-input-number) { width: 96px; }
.pivot-config-fields p { margin: 0; color: var(--pivot-secondary); font-size: 12px; }
</style>
