<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Alert, Button, Collapse, CollapsePanel, FormItem, InputNumber, Select } from 'antdv-next'
import type { ChartWaterfallStyleTarget } from '../../../domain/model'
import type { ChartConfig, ChartData } from '../chart-engine'
import { cloneChartDraftConfig, type ChartSettingsField } from '../chart-settings-draft'
import { chartSeriesSettingTargets } from '../chart-series-settings'
import { chartSeriesOverride } from '../chart-series-selector'
import { patchChartWaterfallStyle } from '../chart-waterfall'
import { CHART_WATERFALL_POINT_CHOICE_LIMIT, chartWaterfallConnectorControls, chartWaterfallLayoutControls, chartWaterfallPointControls,
  chartWaterfallPointRoleControls, chartWaterfallStyleControls, chartWaterfallStylePointIsActive, chartWaterfallStylePoints } from '../chart-waterfall-settings-controls'
import ChartOptionFields from './ChartOptionFields.vue'

const props = defineProps<{ config: ChartConfig; fields: ChartSettingsField[]; categories: string[]; data?: ChartData; routeSeriesTarget?: string; routeRole?: ChartWaterfallStyleTarget; routeKey?: number; disabled?: boolean }>()
const emit = defineEmits<{ 'update:config': [value: ChartConfig] }>()
const fieldId = `chart-waterfall-${useId()}`
const selectedTarget = ref('all'), selectedRole = ref<ChartWaterfallStyleTarget>(props.routeRole ?? 'positive'), selectedPoint = ref<number>()
const selectedSourceField = ref<number>(), selectedSourcePoint = ref<number>()
const routeError = ref<string>()
const routePending = ref(!!props.routeSeriesTarget)
let requestedTarget: string | undefined = props.routeSeriesTarget
const stacked = computed(() => props.config.options?.waterfall?.stackType === 'stacked')
const globalSubtotal = computed(() => stacked.value && selectedRole.value === 'subtotal')
const seriesTargets = computed(() => chartSeriesSettingTargets(props.config, props.fields, props.data))
const targets = computed(() => [{ value: 'all', label: globalSubtotal.value ? '全局合计共享样式' : '所有来源共享样式', disabled: false },
  ...seriesTargets.value.map(target => ({ ...target, disabled: globalSubtotal.value || target.disabled }))])
function chooseRequestedTarget(items: { value: string; disabled?: boolean; ambiguous?: boolean }[]): void {
  if (requestedTarget !== undefined) {
    const match = items.find(item => item.value === requestedTarget)
    if (!match || match.disabled || match.ambiguous) {
      routePending.value = true
      routeError.value = props.data ? '指定瀑布图系列不存在或不可单独编辑，请重新定位。' : undefined
      selectedTarget.value = requestedTarget
      return
    }
    selectedTarget.value = match.value; routePending.value = false; routeError.value = undefined
  } else { routePending.value = false; if (!items.some(item => item.value === selectedTarget.value)) selectedTarget.value = 'all' }
}
watch(targets, chooseRequestedTarget, { immediate: true })
watch([() => props.routeSeriesTarget, () => props.routeRole, () => props.routeKey], ([value, role]) => {
  if (role) selectedRole.value = role
  requestedTarget = value
  if (!value && role) selectedTarget.value = 'all'
  chooseRequestedTarget(targets.value)
})
watch(globalSubtotal, global => { if (global) selectedTarget.value = 'all' }, { immediate: true })
const target = computed(() => seriesTargets.value.find(item => item.value === selectedTarget.value))
const selector = computed(() => target.value?.selector)
const source = computed(() => {
  if (target.value?.source) return { ...target.value.source, sourceName: target.value.source.name }
  if (typeof selector.value !== 'number') return undefined
  const position = props.data?.series.findIndex(series => series.field === selector.value) ?? -1
  const series = position < 0 ? undefined : props.data?.series[position]
  return series ? { field: series.field, position, name: series.name, sourceName: series.sourceName ?? series.name } : undefined
})
const disabled = computed(() => props.disabled || routePending.value || !!routeError.value || target.value?.disabled || target.value?.ambiguous)
const controls = computed(() => chartWaterfallStyleControls(selectedRole.value, selector.value, source.value))
const points = computed(() => chartWaterfallStylePoints(props.config, selectedRole.value, selector.value, props.data))
const rowCount = computed(() => props.data?.categories.length ?? 0)
const largeSource = computed(() => rowCount.value > CHART_WATERFALL_POINT_CHOICE_LIMIT)
const pointActive = computed(() => selectedPoint.value !== undefined && chartWaterfallStylePointIsActive(props.config,
  selectedRole.value, selectedPoint.value, selector.value, props.data))
const pointControls = computed(() => selectedPoint.value === undefined || !pointActive.value ? []
  : chartWaterfallPointControls(selectedRole.value, selectedPoint.value, selector.value, source.value))
watch([selectedTarget, selectedRole], () => { selectedPoint.value = undefined })
watch(points, () => { if (selectedPoint.value !== undefined && !pointActive.value) selectedPoint.value = undefined })
const sourceTargets = computed(() => props.data?.series.map(series => ({ value: series.field, label: series.sourceName ?? series.name })) ?? [])
watch(sourceTargets, items => { if (!items.some(item => item.value === selectedSourceField.value)) selectedSourceField.value = items[0]?.value }, { immediate: true })
const sourcePoints = computed(() => (props.data?.categories ?? []).slice(0, CHART_WATERFALL_POINT_CHOICE_LIMIT).map((category, value) => ({ value, label: `${value + 1} · ${category}` })))
const sourcePointControls = computed(() => stacked.value || selectedSourceField.value === undefined || selectedSourcePoint.value === undefined
  ? [] : chartWaterfallPointRoleControls(selectedSourceField.value, selectedSourcePoint.value))
watch(selectedSourceField, () => { selectedSourcePoint.value = undefined })
watch(rowCount, count => { if (selectedSourcePoint.value !== undefined && selectedSourcePoint.value >= count) selectedSourcePoint.value = undefined })
const roles = [{ value: 'positive', label: '增加 / 正值' }, { value: 'negative', label: '减少 / 负值' }, { value: 'subtotal', label: '小计 / 合计' }]
function change(config: ChartConfig): void { emit('update:config', config) }
function selectSeries(): void { requestedTarget = undefined; routePending.value = false; routeError.value = undefined }
function role(value: unknown): void { if (value === 'positive' || value === 'negative' || value === 'subtotal') selectedRole.value = value }
function setPointIndex(value: unknown, sourcePoint: boolean): void {
  const maximum = rowCount.value + Number(!sourcePoint && selectedRole.value === 'subtotal' && props.config.options?.waterfall?.useSubtotal !== false)
  const point = typeof value === 'number' && Number.isSafeInteger(value) && value >= 1 && value <= maximum ? value - 1 : undefined
  if (sourcePoint) selectedSourcePoint.value = point
  else selectedPoint.value = point
}
function resetRole(): void {
  if (disabled.value) return
  const next = cloneChartDraftConfig(props.config), current = selector.value
  if (current === undefined) {
    const styles = next.options?.waterfall?.styles
    if (styles) styles[selectedRole.value] = undefined
  } else next.options = { ...next.options, ...patchChartWaterfallStyle(next.options, current, selectedRole.value, undefined) }
  change(next)
}
function resetPoint(): void {
  if (disabled.value || selectedPoint.value === undefined) return
  const next = cloneChartDraftConfig(props.config)
  const group = selector.value === undefined ? next.options?.waterfall?.styles?.[selectedRole.value]
    : chartSeriesOverride(next.options, selector.value)?.waterfallStyles?.[selectedRole.value]
  if (group?.dataPoints) delete group.dataPoints[selectedPoint.value]
  change(next)
}
</script>

<template>
  <div class="chart-waterfall-settings" :data-chart-waterfall-role="selectedRole">
    <ChartOptionFields :config="config" :controls="[...chartWaterfallLayoutControls(), ...chartWaterfallConnectorControls()]" :disabled="props.disabled" @update:config="change" />
    <div data-chart-route-series :data-chart-selected-series="selectedTarget"><FormItem label="瀑布图角色样式作用系列" :html-for="`${fieldId}-series`" :validate-status="routeError ? 'error' : undefined" :help="routeError"><Select :id="`${fieldId}-series`" v-model:value="selectedTarget" :options="targets" show-search option-filter-prop="label" aria-label="瀑布图角色样式作用系列" :disabled="props.disabled" @update:value="selectSeries" /></FormItem></div>
    <FormItem label="瀑布图角色" :html-for="`${fieldId}-role`"><Select :id="`${fieldId}-role`" :value="selectedRole" :options="roles" aria-label="瀑布图角色" :disabled="props.disabled" @update:value="role" /></FormItem>
    <ChartOptionFields :config="config" :controls="controls" :disabled="disabled" @update:config="change" />
    <Button :disabled="disabled" @click="resetRole">恢复该角色继承样式</Button>
    <Alert v-if="globalSubtotal" type="info" message="堆积瀑布图的自动合计使用全局共享样式。" show-icon />
    <Collapse>
      <CollapsePanel key="points" header="角色内的单个数据项目">
        <FormItem label="选择瀑布图角色数据项目" :html-for="`${fieldId}-point`" extra="自动合计由当前数据生成，使用合计角色样式。">
          <InputNumber v-if="largeSource && !globalSubtotal" :id="`${fieldId}-point`" :value="selectedPoint === undefined ? undefined : selectedPoint + 1" :min="1" :max="rowCount + Number(selectedRole === 'subtotal' && config.options?.waterfall?.useSubtotal !== false)" :precision="0" aria-label="瀑布图角色项目序号" placeholder="项目序号，从 1 开始" :disabled="disabled" @update:value="setPointIndex($event, false)" />
          <Select v-else :id="`${fieldId}-point`" v-model:value="selectedPoint" :options="points" allow-clear show-search option-filter-prop="label" aria-label="选择瀑布图角色数据项目" :disabled="disabled" />
        </FormItem>
        <Alert v-if="selectedPoint !== undefined && !pointActive" type="info" message="此项目当前属于其他角色，请切换角色或调整源项目含义。" show-icon />
        <ChartOptionFields :config="config" :controls="pointControls" :disabled="disabled" @update:config="change" />
        <Button v-if="pointActive" :disabled="disabled" @click="resetPoint">恢复角色项目继承样式</Button>
      </CollapsePanel>
      <CollapsePanel v-if="!stacked" key="roles" header="源项目的变化与合计">
        <FormItem label="瀑布图项目含义来源系列" :html-for="`${fieldId}-source-series`"><Select :id="`${fieldId}-source-series`" v-model:value="selectedSourceField" :options="sourceTargets" show-search option-filter-prop="label" aria-label="瀑布图项目含义来源系列" :disabled="props.disabled" /></FormItem>
        <FormItem label="瀑布图项目含义来源项目" :html-for="`${fieldId}-source-point`">
          <InputNumber v-if="largeSource" :id="`${fieldId}-source-point`" :value="selectedSourcePoint === undefined ? undefined : selectedSourcePoint + 1" :min="1" :max="rowCount" :precision="0" aria-label="瀑布图源项目序号" placeholder="项目序号，从 1 开始" :disabled="props.disabled" @update:value="setPointIndex($event, true)" />
          <Select v-else :id="`${fieldId}-source-point`" v-model:value="selectedSourcePoint" :options="sourcePoints" allow-clear show-search option-filter-prop="label" aria-label="瀑布图项目含义来源项目" :disabled="props.disabled" />
        </FormItem>
        <ChartOptionFields :config="config" :controls="sourcePointControls" :disabled="props.disabled" @update:config="change" />
      </CollapsePanel>
    </Collapse>
  </div>
</template>

<style scoped>
.chart-waterfall-settings { display: grid; gap: 10px; min-width: 0; }
</style>
