<script setup lang="ts">
import { Checkbox, FormItem, InputNumber, Select } from 'antdv-next'
import { computed, inject, useId } from 'vue'
import type { PivotDateGroupingMode, PivotTableOptions } from '../../domain/model.ts'
import { sheetPivotTablePanelLocales } from '../../i18n/sheets/locales/pivot-table-panel.ts'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'

const props = defineProps<{ options: PivotTableOptions; dateGroupingMode: PivotDateGroupingMode; disabled: boolean }>()
const emit = defineEmits<{ change: [options: Partial<PivotTableOptions>]; 'date-grouping': [mode: PivotDateGroupingMode] }>()
const translate = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const defaultLabels = sheetPivotTablePanelLocales['zh-CN']
type ConfigKey<Key> = Key extends `sheets-pivot-ui.config.${infer Name}` ? Name : never
function t(key: ConfigKey<keyof typeof defaultLabels>) {
  const path = `sheets-pivot-ui.config.${key}` as const
  return translate(path, defaultLabels[path])
}
const id = `pivot-config-${useId()}`
const Layout = { Tabular: 'tabular', Outline: 'outline', Compact: 'compact' } as const
const DateGrouping = { Derived: 'derived', ExcelLike: 'excelLike' } as const
const Subtotal = { Top: 'top', Bottom: 'bottom' } as const
const Direction = { Down: 'down', Over: 'over' } as const

const Flag = {
  RepeatRowLabels: 'repeatRowLabels',
  RepeatColLabels: 'repeatColLabels',
  ShowRowSubtotals: 'showRowSubtotals',
  ShowRowGrandTotal: 'showRowGrandTotal',
  ShowColSubtotals: 'showColSubtotals',
  ShowColGrandTotal: 'showColGrandTotal',
} as const

const layout = computed(() => props.options.layout ?? Layout.Tabular)
const layoutOptions = computed(() => [
  { value: Layout.Tabular, label: t('layoutTabular') },
  { value: Layout.Outline, label: t('layoutOutline') },
  { value: Layout.Compact, label: t('layoutCompact') },
])
const groupingOptions = computed(() => [
  { value: DateGrouping.Derived, label: t('dateGroupingLegacy') },
  { value: DateGrouping.ExcelLike, label: t('dateGroupingExcelLike') },
])
const subtotalOptions = computed(() => [
  { value: Subtotal.Top, label: t('rowSubtotalTop') },
  { value: Subtotal.Bottom, label: t('rowSubtotalBottom') },
])
const directionOptions = computed(() => [
  { value: Direction.Down, label: t('pageDownThenOver') },
  { value: Direction.Over, label: t('pageOverThenDown') },
])
function isOption<T extends string>(options: readonly { value: T }[], value: unknown): value is T {
  return options.some(option => option.value === value)
}
function setLayout(value: unknown) {
  if (!props.disabled && isOption(layoutOptions.value, value)) emit('change', { layout: value })
}
function setGrouping(value: unknown) {
  if (!props.disabled && isOption(groupingOptions.value, value)) emit('date-grouping', value)
}
function setSubtotal(value: unknown) {
  if (!props.disabled && isOption(subtotalOptions.value, value)) emit('change', { rowSubtotalPosition: value })
}
function setDirection(value: unknown) {
  if (!props.disabled && isOption(directionOptions.value, value)) emit('change', { pageOverThenDown: value === Direction.Over })
}
function setWrap(value: unknown) {
  if (!props.disabled && typeof value === 'number' && Number.isSafeInteger(value) && value >= 1 && value <= 20) emit('change', { pageWrap: value })
}
function setFlag(key: typeof Flag[keyof typeof Flag], checked: unknown) {
  if (typeof checked === 'boolean' && !props.disabled && !(key === Flag.RepeatRowLabels && layout.value === Layout.Compact)) emit('change', { [key]: checked })
}
</script>

<template>
  <div class="pivot-config-fields" data-testid="pivot-table-config-fields">
    <section :aria-label="t('displaySection')">
      <h3>{{ t('displaySection') }}</h3>
      <FormItem :label="t('dateGroupingMode')" :html-for="`${id}-date`">
        <Select :id="`${id}-date`" :value="dateGroupingMode" :options="groupingOptions" :disabled="disabled" size="small" @change="setGrouping" />
      </FormItem>
      <FormItem :label="t('layout')" :html-for="`${id}-layout`">
        <Select :id="`${id}-layout`" :value="layout" :options="layoutOptions" :disabled="disabled" size="small" @change="setLayout" />
      </FormItem>
      <FormItem><Checkbox :checked="options.repeatRowLabels" :disabled="disabled || layout === Layout.Compact" @update:checked="value => setFlag(Flag.RepeatRowLabels, value)">{{ t('repeatRowLabels') }}</Checkbox></FormItem>
      <FormItem><Checkbox :checked="options.repeatColLabels === true" :disabled="disabled" @update:checked="value => setFlag(Flag.RepeatColLabels, value)">{{ t('repeatColLabels') }}</Checkbox></FormItem>
    </section>
    <section :aria-label="t('totalsSection')">
      <h3>{{ t('totalsSection') }}</h3>
      <FormItem><Checkbox :checked="options.showRowSubtotals" :disabled="disabled" @update:checked="value => setFlag(Flag.ShowRowSubtotals, value)">{{ t('showRowSubtotal') }}</Checkbox></FormItem>
      <FormItem v-if="layout === Layout.Outline" :label="t('rowSubtotalPosition')" :html-for="`${id}-subtotal`">
        <Select :id="`${id}-subtotal`" :value="options.rowSubtotalPosition ?? Subtotal.Top" :options="subtotalOptions" :disabled="disabled" size="small" @change="setSubtotal" />
      </FormItem>
      <FormItem><Checkbox :checked="options.showRowGrandTotal" :disabled="disabled" @update:checked="value => setFlag(Flag.ShowRowGrandTotal, value)">{{ t('showRowGrandTotal') }}</Checkbox></FormItem>
      <FormItem><Checkbox :checked="options.showColSubtotals" :disabled="disabled" @update:checked="value => setFlag(Flag.ShowColSubtotals, value)">{{ t('showColSubtotal') }}</Checkbox></FormItem>
      <FormItem><Checkbox :checked="options.showColGrandTotal" :disabled="disabled" @update:checked="value => setFlag(Flag.ShowColGrandTotal, value)">{{ t('showColGrandTotal') }}</Checkbox></FormItem>
    </section>
    <section :aria-label="t('pageSection')">
      <h3>{{ t('pageSection') }}</h3>
      <FormItem :label="t('pageWrap')" :html-for="`${id}-wrap`">
        <InputNumber :id="`${id}-wrap`" :value="options.pageWrap ?? 1" :min="1" :max="20" :precision="0" :controls="false" :disabled="disabled" size="small" @change="setWrap" />
      </FormItem>
      <p>{{ options.pageOverThenDown ? t('pageWrapOverThenDownHelp') : t('pageWrapDownThenOverHelp') }}</p>
      <FormItem :label="t('pageDirection')" :html-for="`${id}-direction`">
        <Select :id="`${id}-direction`" :value="options.pageOverThenDown ? Direction.Over : Direction.Down" :options="directionOptions" :disabled="disabled" size="small" @change="setDirection" />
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
