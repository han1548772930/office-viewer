<script setup lang="ts">
import { Button, Cascader, DatePicker, FormItem, Input, InputNumber, Select, theme } from 'antdv-next'
import { computed } from 'vue'
import { isSheetTableRankComparison, TABLE_CONDITION_LIMITS, TABLE_DATE_COMPARISONS, TABLE_NUMBER_COMPARISONS, TABLE_STRING_COMPARISONS } from '../../features/sheet-tables/sheet-table-condition.ts'
import SheetTableConditionNumber from './SheetTableConditionNumber.vue'
import { selectTableHeaderCondition, tableHeaderComparisons, tableHeaderConditionPath, changeTableConditionComparison, tableConditionComparison, sheetTableConditionDraft, tableConditionDraftIsRelative, type SheetTableConditionDraft } from '../../features/sheet-tables/sheet-table-condition-draft.ts'

const props = withDefaults(defineProps<{ draft: SheetTableConditionDraft; compact?: boolean; depth?: number; path?: string; disabled?: boolean; blocked?: boolean }>(),
  { depth: 0, path: '1', disabled: false, blocked: false })
const emit = defineEmits<{ 'update:draft': [draft: SheetTableConditionDraft] }>()
const { token } = theme.useToken()
const unavailable = computed(() => props.disabled || props.blocked)
const interval = computed(() => props.draft.compare === 'between' || props.draft.compare === 'notBetween')
const rank = computed(() => isSheetTableRankComparison(props.draft.compare))
const relative = computed(() => tableConditionDraftIsRelative(props.draft))
const noOperand = computed(() => props.draft.type === 'number' && ['above', 'below'].includes(props.draft.compare)
  || props.draft.type === 'date' && (relative.value || /^[qm]\d+$/.test(props.draft.compare)))
const labels: Record<string, string> = {
  equal: '等于', notEqual: '不等于', contains: '包含', notContains: '不包含',
  startsWith: '开头是', notStartsWith: '开头不是', endsWith: '结尾是', notEndsWith: '结尾不是',
  greaterThan: '大于', greaterThanOrEqual: '大于或等于', lessThan: '小于', lessThanOrEqual: '小于或等于', between: '介于', notBetween: '不介于',
  above: '高于平均值', below: '低于平均值', topN: '前 N 项（包含并列）', after: '晚于', afterOrEqual: '晚于或等于', before: '早于', beforeOrEqual: '早于或等于',
  bottomN: '后 N 项（包含并列）', topPercent: '前 N%（包含并列）', bottomPercent: '后 N%（包含并列）',
  today: '今天', yesterday: '昨天', tomorrow: '明天', thisWeek: '本周', lastWeek: '上周', nextWeek: '下周',
  thisMonth: '本月', lastMonth: '上月', nextMonth: '下月', thisQuarter: '本季度', lastQuarter: '上季度', nextQuarter: '下季度',
  thisYear: '本年', lastYear: '去年', nextYear: '明年', yearToDate: '年初至参考时刻', and: '并且（AND）', or: '或者（OR）',
}
const headerLabels: Record<string, string> = { ...labels, startsWith: '开始于', endsWith: '结束于', greaterThanOrEqual: '大于等于',
  lessThanOrEqual: '小于等于', afterOrEqual: '晚于等于', beforeOrEqual: '早于等于', thisYear: '今年', quarter: '按季度', month: '按月份' }
const headerOptions = (['string', 'number', 'date'] as const).map(type => ({
  value: type, label: { string: '文本', number: '数字', date: '日期' }[type],
  children: tableHeaderComparisons[type].map(value => ({ value, label: headerLabels[value] })),
}))
const headerPath = computed(() => tableHeaderConditionPath(props.draft))
function selectHeader(value: unknown): void {
  if (unavailable.value) return
  const next = selectTableHeaderCondition(value)
  if (next) patch(next)
}
const comparison = computed(() => tableConditionComparison(props.draft.compare))
const periodOptions = computed(() => {
  const quarter = comparison.value === 'quarter'
  const names = ['一', '二', '三', '四', '五', '六', '七', '八', '九', '十', '十一', '十二']
  return names.slice(0, quarter ? 4 : 12).map((name, index) => ({ value: `${quarter ? 'q' : 'm'}${index + 1}`,
    label: quarter ? `第${name}季度` : `${name}月` }))
})
const comparisons = computed(() => {
  const values = props.draft.type === 'string' ? TABLE_STRING_COMPARISONS : props.draft.type === 'number' ? TABLE_NUMBER_COMPARISONS
    : props.draft.type === 'date' ? TABLE_DATE_COMPARISONS : ['and', 'or']
  return [...new Set(values.map(tableConditionComparison))].map(value => ({ value,
    label: value === 'quarter' ? '按季度' : value === 'month' ? '按月份' : labels[value] }))
})
const types = computed(() => [{ label: '文本', value: 'string' }, { label: '数字', value: 'number' }, { label: '日期', value: 'date' },
  ...(props.depth < TABLE_CONDITION_LIMITS.depth ? [{ label: '逻辑组合', value: 'logic' }] : [])])
const calendarInterval = computed(() => props.compact && props.draft.type === 'date' && props.draft.dateInput === 'calendar' && interval.value)
const calendarRange = computed<[string, string] | null>(() => props.draft.first && props.draft.second ? [props.draft.first, props.draft.second] : null)
function changeCalendarRange(value: unknown): void {
  if (unavailable.value || !calendarInterval.value) return
  if (value == null) patch({ first: '', second: '' })
  else if (Array.isArray(value) && value.length === 2 && value.every(item => typeof item === 'string')) patch({ first: value[0], second: value[1] })
}
function patch(patch: Partial<SheetTableConditionDraft>): void { if (!props.disabled) emit('update:draft', { ...props.draft, ...patch }) }
function changeType(value: unknown): void {
  if (unavailable.value) return
  if (value !== 'string' && value !== 'number' && value !== 'date' && value !== 'logic') return
  const next = sheetTableConditionDraft()
  next.type = value; next.compare = value === 'logic' ? 'and' : ''
  if (value === 'logic') next.children = [sheetTableConditionDraft(), sheetTableConditionDraft()]
  patch(value === 'logic' ? next : changeTableConditionComparison(next, 'equal'))
}
function changeComparison(value: unknown): void {
  if (unavailable.value || typeof value !== 'string' || value === comparison.value) return
  patch(changeTableConditionComparison(props.draft, value))
}
function changePeriod(value: unknown): void {
  if (unavailable.value || typeof value !== 'string' || !periodOptions.value.some(option => option.value === value)) return
  patch({ compare: value })
}
function text(field: 'first' | 'second', value: unknown): void { patch({ [field]: value == null ? '' : String(value) }) }
function updateChild(index: number, draft: SheetTableConditionDraft): void { patch({ children: props.draft.children.map((child, i) => i === index ? draft : child) }) }
function removeChild(index: number): void { if (!unavailable.value && props.draft.children.length > 2) patch({ children: props.draft.children.filter((_child, i) => i !== index) }) }
</script>

<template>
  <div class="table-condition" :class="{ 'table-condition-compact': compact }" :style="{ '--condition-border': token.colorBorderSecondary }">
    <FormItem v-if="compact" :name="['table-condition', path, 'menu']">
      <Cascader :options="headerOptions" :value="headerPath ?? []" :allow-clear="false" :disabled="unavailable"
        :aria-label="`表格条件 ${path} 选择条件`" placeholder="高级条件" @change="selectHeader">
        <template #displayRender>{{ headerOptions.find(item => item.value === draft.type)?.label }} - {{ headerLabels[comparison] }}</template>
      </Cascader>
    </FormItem>
    <div class="condition-advanced">
    <FormItem :label="`表格条件 ${path} 类型`" :name="['table-condition', path, 'type']"><Select :value="draft.type" :aria-label="`表格条件 ${path} 类型`" :options="types" :disabled="unavailable" @change="changeType" /></FormItem>
    <FormItem :label="`表格条件 ${path} 比较`" :name="['table-condition', path, 'compare']"><Select :value="comparison" :aria-label="`表格条件 ${path} 比较`" :options="comparisons" :disabled="unavailable" @change="changeComparison" /></FormItem>
    </div>
    <FormItem v-if="draft.type === 'date' && (comparison === 'quarter' || comparison === 'month')" :label="comparison === 'quarter' ? '季度' : '月份'" :name="['table-condition', path, 'period']">
      <Select :aria-label="`表格条件 ${path} ${comparison === 'quarter' ? '季度' : '月份'}`" :options="periodOptions" :value="draft.compare" :disabled="unavailable" @change="changePeriod" />
    </FormItem>
    <template v-if="draft.type === 'logic'">
      <div v-for="(child, index) in draft.children" :key="index" class="table-condition-child">
        <SheetTableConditionFields :draft="child" :depth="depth + 1" :path="`${path}.${index + 1}`" :disabled="disabled" :blocked="blocked" @update:draft="value => updateChild(index, value)" />
        <Button :aria-label="`移除表格条件 ${path}.${index + 1}`" :disabled="unavailable || draft.children.length <= 2" @click="removeChild(index)">移除此条件</Button>
      </div>
      <Button :disabled="unavailable || draft.children.length >= TABLE_CONDITION_LIMITS.children" @click="patch({ children: [...draft.children, sheetTableConditionDraft()] })">添加子条件</Button>
    </template>
    <template v-else-if="!noOperand">
      <FormItem v-if="draft.type === 'date'" class="condition-date-input" :label="`表格条件 ${path} 日期输入方式`" :name="['table-condition', path, 'date-input']"><Select :value="draft.dateInput" :aria-label="`表格条件 ${path} 日期输入方式`" :disabled="unavailable"
        :options="[{ label: '日历选择', value: 'calendar' }, { label: 'ISO日期时间（含1900兼容日）', value: 'iso' }]" @change="value => (value === 'calendar' || value === 'iso') && patch({ dateInput: value })" /></FormItem>
      <FormItem v-if="calendarInterval" label="日期区间">
        <DatePicker.RangePicker :value="calendarRange" value-format="YYYY-MM-DD" :disabled="disabled"
          :aria-label="`表格条件 ${path} 日期区间`" @change="changeCalendarRange" />
      </FormItem>
      <div v-else class="condition-operands" :class="{ 'number-pair': compact && draft.type === 'number' && interval }">
      <FormItem :label="interval ? '起始值' : rank ? (draft.compare.endsWith('Percent') ? '百分比' : '项数 N') : '比较值'">
        <DatePicker v-if="draft.type === 'date' && draft.dateInput === 'calendar'" :value="draft.first || undefined" value-format="YYYY-MM-DD" :aria-label="`表格条件 ${path} 日期`" :disabled="disabled" @change="value => text('first', value)" />
        <SheetTableConditionNumber v-else-if="draft.type === 'number' && !rank" :key="`${path}-${draft.compare}-first`" :value="draft.first"
          :label="`表格条件 ${path} 数值`" :disabled="disabled" @change="value => text('first', value)" />
        <InputNumber v-else-if="draft.type === 'number'" string-mode :value="draft.first || null" :aria-label="`表格条件 ${path} 数值`" :disabled="disabled" @change="value => text('first', value)" />
        <Input v-else placeholder="请输入" :value="draft.first" :aria-label="`表格条件 ${path} 比较值`" :disabled="disabled" @update:value="value => text('first', value)" />
      </FormItem>
      <FormItem v-if="interval" label="结束值">
        <DatePicker v-if="draft.type === 'date' && draft.dateInput === 'calendar'" :value="draft.second || undefined" value-format="YYYY-MM-DD" :aria-label="`表格条件 ${path} 结束日期`" :disabled="disabled" @change="value => text('second', value)" />
        <SheetTableConditionNumber v-else-if="draft.type === 'number'" :key="`${path}-${draft.compare}-second`" :value="draft.second" :label="`表格条件 ${path} 结束数值`" :disabled="disabled" @change="value => text('second', value)" />
        <Input v-else :value="draft.second" :aria-label="`表格条件 ${path} 结束值`" :disabled="disabled" @update:value="value => text('second', value)" />
      </FormItem>
      </div>
    </template>
    <template v-if="relative">
      <FormItem :label="`表格条件 ${path} 参考时间`" :name="['table-condition', path, 'anchor']"><Select :value="draft.anchor" :aria-label="`表格条件 ${path} 参考时间`" :disabled="unavailable" :options="[{ label: '每次应用时的当前时间', value: 'current' }, { label: '固定参考时间', value: 'fixed' }]"
        @change="value => (value === 'current' || value === 'fixed') && patch({ anchor: value })" /></FormItem>
      <FormItem v-if="draft.anchor === 'fixed'" label="固定参考时间"><DatePicker show-time :value="draft.anchorInput || undefined" value-format="YYYY-MM-DDTHH:mm:ss.SSS" :aria-label="`表格条件 ${path} 固定参考时间`" :disabled="disabled"
        @change="value => patch({ anchorInput: value == null ? '' : String(value) })" /></FormItem>
    </template>
    <p v-if="draft.type === 'number' && (rank || ['above', 'below'].includes(draft.compare))">统计此表格的全部数据行；其他筛选条件和隐藏状态不缩小统计来源。</p>
    <p v-if="draft.type === 'date' && !relative && !noOperand">日期等于按完整序号比较；“今天”等相对条件按日历期间筛选。</p>
  </div>
</template>

<style scoped>
.table-condition { display: grid; gap: 10px; min-width: 0; }
.condition-advanced, .condition-operands { display: contents; }
.table-condition-compact { gap: 12px; }
.table-condition-compact > .condition-advanced { display: grid; order: 2; grid-template-columns: 1fr 1fr; gap: 8px; min-width: 0; }
.table-condition-compact > .condition-date-input { order: 1; }
.table-condition-compact > .condition-operands.number-pair { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; }
.table-condition-compact :deep(.ant-cascader) { width: 100%; }
.table-condition-child { display: grid; gap: 8px; padding: 10px; border: 1px solid var(--condition-border); border-radius: 4px; }
.table-condition :deep(.ant-picker), .table-condition :deep(.ant-input-number) { width: 100%; }
.table-condition p { margin: 0; font-size: 12px; }
</style>
