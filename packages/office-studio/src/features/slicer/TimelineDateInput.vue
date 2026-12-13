<script setup lang="ts">
import { Alert, Button, DatePicker, FormItem, Input, InputNumber } from 'antdv-next'
import dayjs, { type Dayjs } from 'dayjs'
import { computed, ref, useId } from 'vue'
import { timelinePanelDateCalendarInput, timelinePanelDateCompatibilityDay, timelinePanelDateFromCalendarInput } from './timeline-range-panel-state.ts'

const props = defineProps<{ value?: number; date1904: boolean; label: string; ariaLabel?: string; disabled: boolean;
  actionsDisabled: boolean; popupContainer?: (trigger: HTMLElement) => HTMLElement }>()
const emit = defineEmits<{ 'update:value': [value: number | undefined]; validity: [valid: boolean] }>()
const inputId = useId(), inputError = ref(false)
const compatibility = ref(timelinePanelDateCompatibilityDay(props.value, props.date1904))
const compatibilityText = ref(timelinePanelDateCalendarInput(props.value, props.date1904))
const numeric = ref(props.value !== undefined && !compatibilityText.value)
const pickerValue = computed<Dayjs | undefined>(() => {
  if (timelinePanelDateCompatibilityDay(props.value, props.date1904)) return undefined
  const text = timelinePanelDateCalendarInput(props.value, props.date1904), value = text ? dayjs(text) : undefined
  return value?.isValid() && value.format('YYYY-MM-DD HH:mm:ss.SSS') === text ? value : undefined
})
function chooseDate(value: Dayjs | Dayjs[] | null): void {
  if (props.disabled || Array.isArray(value)) return
  setValidity(true)
  emit('update:value', value?.isValid() ? timelinePanelDateFromCalendarInput(value.format('YYYY-MM-DD HH:mm:ss.SSS'), props.date1904) : undefined)
}
function calendarText(value: string): void {
  if (props.disabled) return
  compatibilityText.value = value
  const parsed = timelinePanelDateFromCalendarInput(value, props.date1904), valid = !value.trim() || parsed !== undefined
  setValidity(valid)
  if (valid) emit('update:value', parsed)
}
function setValidity(valid: boolean): void { inputError.value = !valid; emit('validity', valid) }
function inspectCalendarText(event: Event): void {
  const target = event.target
  if (target instanceof HTMLInputElement) setValidity(!target.value.trim() || timelinePanelDateFromCalendarInput(target.value, props.date1904) !== undefined)
}
function chooseCalendar(): void {
  if (props.actionsDisabled) return
  compatibilityText.value = timelinePanelDateCalendarInput(props.value, props.date1904)
  // Changing editor does not replace the operand. Only an actual selection can
  // replace a compatibility day that the native calendar cannot represent.
  compatibility.value = numeric.value && timelinePanelDateCompatibilityDay(props.value, props.date1904)
  numeric.value = false
  setValidity(true)
}
function serialValue(value: unknown): void { if (!props.disabled) { setValidity(true); emit('update:value', typeof value === 'number' ? value : undefined) } }
</script>

<template>
  <FormItem class="timeline-date-input" :label="label" :html-for="inputId">
    <InputNumber v-if="numeric" :id="inputId" :value="value" :aria-label="`${ariaLabel}精确日期值`" :disabled="disabled" @update:value="serialValue" />
    <template v-else-if="compatibility">
      <Input :id="inputId" :value="compatibilityText" :aria-label="ariaLabel" :aria-invalid="inputError" :disabled="disabled" placeholder="YYYY-MM-DD HH:mm:ss.SSS" @update:value="calendarText" />
      <span class="timeline-date-note">保留 Excel 1900-02-29 日期。</span>
    </template>
    <DatePicker v-else :id="inputId" :value="pickerValue" format="YYYY-MM-DD HH:mm:ss.SSS" :show-time="{ format: 'HH:mm:ss' }"
      :aria-label="ariaLabel" :disabled="disabled" :get-popup-container="popupContainer" :need-confirm="false" allow-clear @change="chooseDate" @input="inspectCalendarText" />
    <span v-if="!numeric && !compatibility && value !== undefined && !pickerValue" class="timeline-date-note">当前日期值：{{ timelinePanelDateCalendarInput(value, date1904) || value }}</span>
    <div class="timeline-date-actions">
      <Button v-if="!numeric" type="link" html-type="button" size="small" :disabled="actionsDisabled" @click="numeric = true; setValidity(true)">精确日期值</Button>
      <Button v-if="numeric || compatibility" type="link" html-type="button" size="small" :disabled="actionsDisabled" @click="chooseCalendar">{{ !numeric && compatibility ? '选择其他日期' : '日历输入' }}</Button>
    </div>
    <span v-if="numeric" class="timeline-date-note">日期值可保留一天内的精确时间，切换输入方式不会改写未修改的值。</span>
    <Alert v-if="inputError" title="请输入有效日期。" type="error" show-icon />
  </FormItem>
</template>

<style scoped>
.timeline-date-input :deep(.ant-picker), .timeline-date-input :deep(.ant-input-number) { width: 100%; }
.timeline-date-actions { display: flex; gap: 8px; }
.timeline-date-note { font-size: 12px; opacity: .75; }
</style>
