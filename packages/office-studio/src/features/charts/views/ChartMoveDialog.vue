<script setup lang="ts">
import { computed, nextTick, onDeactivated, ref, watch } from 'vue'
import { Alert, Form, FormItem, Input, Modal, Select } from 'antdv-next'
import type { OfficeStudio } from '../../../api/office-studio.ts'
import type { ChartObjectTarget } from '../chart-object-commands.ts'
import { CHART_SHEET_COMMANDS, type ChartMoveTarget } from '../chart-sheet-plan.ts'
import { canEditWorksheetProtection, canViewWorksheetProtection } from '../../sheet-protection/range-protection.ts'
import { primaryChartForSheet } from '../chart-sheet-model.ts'

const props = defineProps<{ studio: OfficeStudio; target?: ChartObjectTarget; current(target: ChartObjectTarget): boolean; active: boolean }>()
const emit = defineEmits<{ (event: 'close'): void; (event: 'closed', target?: ChartObjectTarget): void; (event: 'moved', chartId: string, sheetId: string): void }>()
const kind = ref<'new' | 'existing'>('new'), name = ref(''), destination = ref<string>()
const error = ref(''), busy = ref(false), composing = ref(false)
const input = ref<{ focus(): void }>(), lastTarget = ref<ChartObjectTarget>()
const primary = computed(() => {
  const target = props.target, workbook = target && props.studio.getWorkbookModel(target.unitId)
  return !!workbook && !!target && primaryChartForSheet(workbook, target.sheetId)?.id === target.chartId
})
const options = computed(() => (props.target ? props.studio.getWorkbookModel(props.target.unitId)?.sheets ?? [] : [])
  .filter(sheet => sheet.visible !== false
    && canViewWorksheetProtection(sheet, props.studio.currentUserId) && canEditWorksheetProtection(sheet, props.studio.currentUserId))
  .map(sheet => ({ value: sheet.id, label: sheet.name })))
const enabled = computed(() => !!props.target && props.active && props.current(props.target) && !composing.value
  && (kind.value === 'new' ? !!name.value.trim() : options.value.some(option => option.value === destination.value)))
watch(() => props.target, target => {
  if (!target) return
  lastTarget.value = target; error.value = ''; kind.value = primary.value ? 'new' : 'existing'; destination.value = target.sheetId
  if (primary.value) {
    name.value = props.studio.getWorkbookModel(target.unitId)?.sheets.find(sheet => sheet.id === target.sheetId)?.name ?? ''
    return
  }
  const names = new Set(props.studio.getWorkbookModel(target.unitId)?.sheets.map(sheet => sheet.name.toLocaleLowerCase()))
  let index = 1
  while (names.has(`图表${index}`)) index++
  name.value = `图表${index}`
}, { immediate: true })
watch(() => props.target && props.active && props.current(props.target), current => {
  if (props.target && !current && !busy.value) emit('close')
}, { flush: 'sync' })
async function apply(): Promise<void> {
  const target = props.target
  if (!target || busy.value || !enabled.value) return
  const targetSheet: ChartMoveTarget = kind.value === 'new' ? { type: 1, name: name.value.trim() } : { type: 2, subUnitId: destination.value! }
  busy.value = true; error.value = ''
  try {
    if (!props.current(target)) throw new Error('图表上下文已更新，请重新打开移动窗口。')
    const accepted = await props.studio.executeCommand(CHART_SHEET_COMMANDS.move,
      { ...target, subUnitId: target.sheetId, target: targetSheet })
    if (!accepted) throw new Error('图表未能移动。')
    const chart = props.studio.getWorkbookModel(target.unitId)?.charts?.find(chart => chart.id === target.chartId)
    if (chart) emit('moved', chart.id, chart.sheetId)
    emit('close')
  } catch (cause) { error.value = cause instanceof Error ? cause.message : '图表移动失败。' }
  finally { busy.value = false }
}
function cancel(): void { if (!busy.value && !composing.value) emit('close') }
onDeactivated(() => emit('close'))
</script>

<template>
  <Modal :open="!!target && active" title="移动图表" ok-text="移动" cancel-text="取消" :width="440" :confirm-loading="busy"
    :ok-button-props="{ disabled: !enabled }" :cancel-button-props="{ disabled: busy || composing }"
    :mask="{ closable: false }" :closable="{ disabled: busy || composing, afterClose: () => emit('closed', lastTarget) }" :keyboard="!busy && !composing" :focus-trigger-after-close="false"
    @ok="apply" @cancel="cancel"
    :after-open-change="open => { if (open) void nextTick(() => input?.focus()) }">
    <Form layout="vertical" :disabled="busy" @submit.prevent>
      <FormItem label="目标类型" name="kind"><Select v-model:value="kind" :options="[{ value: 'new', label: primary ? '图表工作表名称' : '新图表工作表' }, { value: 'existing', label: '已有工作表' }]" /></FormItem>
      <FormItem v-if="kind === 'new'" label="工作表名称" name="name" required>
        <Input ref="input" v-model:value="name" :maxlength="31" @compositionstart="composing = true" @compositionend="composing = false" @press-enter="apply" />
      </FormItem>
      <FormItem v-else label="工作表" name="destination" required><Select v-model:value="destination" :options="options" /></FormItem>
      <Alert v-if="error" type="error" show-icon :title="error" />
    </Form>
  </Modal>
</template>
