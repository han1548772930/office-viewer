<script setup lang="ts">
import { PdfFieldKind, PdfFieldValueKind } from '../../features/pdf/pdf-kinds.ts'
import { computed, ref, useId } from 'vue'
import { AutoComplete, Checkbox, Form, FormItem, Input, Radio, Select, theme } from 'antdv-next'
import type { PdfFormField, PdfFormValue } from '../../api/pdf-facade.ts'
import { usePdfFormControl } from './use-pdf-form-control.ts'

const props = defineProps<{ field: PdfFormField; value: PdfFormValue; width: number; height: number; focusRequest: number; error: string
  interactionOwner?: unknown; revision?: number; interactionCurrent?: (owner: unknown, revision: number, pageId: string) => boolean
  inputCurrent?: (owner: unknown, pageId: string, widgetId: string) => boolean }>()
const emit = defineEmits<{
  change: [value: PdfFormValue, immediate?: boolean]
  commit: []
  navigate: [direction: -1 | 1]
  cancel: []
  composition: [value: boolean]
}>()
const { token } = theme.useToken()
const choiceId = useId()
const host = ref<HTMLElement>()
const control = usePdfFormControl({ host: () => host.value, field: () => props.field, focusRequest: () => props.focusRequest,
  owner: () => props.interactionOwner, revision: () => props.revision,
  interactionCurrent: (owner, revision, pageId) => props.interactionCurrent?.(owner, revision, pageId) !== false,
  inputCurrent: (owner, pageId, widgetId) => props.inputCurrent?.(owner, pageId, widgetId)
    ?? (props.revision === undefined || props.interactionCurrent?.(owner, props.revision, pageId) !== false),
  composition: value => emit('composition', value), cancel: () => emit('cancel'), navigate: value => emit('navigate', value), commit: () => emit('commit') })
const label = computed(() => props.field.label || props.field.name || 'PDF 表单字段')
const text = computed(() => props.value.kind === PdfFieldValueKind.TEXT ? props.value.text : '')
const choice = computed(() => props.value.kind === PdfFieldValueKind.CHOICE ? props.value.values.slice() : [])
const selected = computed(() => props.value.kind === PdfFieldValueKind.BUTTON && props.value.name !== null && props.value.name === props.field.onValue)
const options = computed(() => props.field.options.map(value => ({ ...value })))
const position = computed(() => {
  const [left, top, right, bottom] = props.field.bounds
  return { left: `${left * 100}%`, top: `${top * 100}%`, width: `${(right - left) * 100}%`, height: `${(bottom - top) * 100}%` }
})
const textAlignment = computed(() => props.field.quadding === 2 ? 'right' : props.field.quadding === 1 ? 'center' : 'left')
const controlStyle = computed(() => {
  const [left, top, right, bottom] = props.field.bounds
  const width = (right - left) * props.width, height = (bottom - top) * props.height
  const rotation = (props.field.rotation - (props.field.widgetRotation ?? 0) + 360) % 360
  const sideways = rotation % 180 !== 0
  return { width: `${Math.max(1, sideways ? height : width)}px`, height: `${Math.max(1, sideways ? width : height)}px`,
    transform: `translate(-50%, -50%) rotate(${rotation}deg)` }
})

function updateText(value: unknown): void { if (control.current()) emit('change', { kind: 'text', text: String(value ?? '') }) }
function updateChoice(value: unknown, immediate = true): void {
  if (!control.current()) return
  const emptyOption = value === '' && props.field.options.some(option => option.value === '')
  const values = Array.isArray(value) ? value.map(String) : value == null || (value === '' && !emptyOption) ? [] : [String(value)]
  emit('change', { kind: 'choice', values }, immediate || !!props.field.commitOnSelection && props.field.options.some(option => option.value === values[0]))
}

function updateButton(checked: boolean): void {
  if (control.current()) emit('change', { kind: 'button', name: checked ? props.field.onValue : null }, true)
}
function commit(): void { if (control.current()) emit('commit') }
</script>

<template>
  <div ref="host" class="pdf-form-editor" :style="position" :data-pdf-widget="field.id" @pointerdown.stop @pointermove.stop @pointerup.stop @click.stop @contextmenu.stop>
    <Form :spellcheck="field.doNotSpellCheck ? false : undefined" class="pdf-form-control" :class="{ 'pdf-no-scroll': field.doNotScroll }" :style="controlStyle" :model="value" :disabled="field.readOnly" layout="vertical"
      @keydown="control.keydown" @submit.prevent="commit" @compositionstart="control.composition(true)" @compositionend="control.composition(false)">
      <label v-if="field.kind === PdfFieldKind.DROPDOWN || field.kind === PdfFieldKind.LIST" :for="choiceId" class="pdf-form-choice-label">{{ label }}</label>
      <FormItem :validate-status="error ? 'error' : undefined">
        <Input.TextArea v-if="field.kind === PdfFieldKind.TEXT && field.multiline" :value="text" :aria-label="label" :aria-required="field.required"
          :spellcheck="field.doNotSpellCheck ? false : undefined" :maxlength="65536" :rows="2" size="small" :change-on-composing="false" @update:value="updateText" @blur="commit" />
        <Input v-else-if="field.kind === PdfFieldKind.TEXT" :value="text" :type="field.password ? 'password' : 'text'" :aria-label="label" :aria-required="field.required"
          :spellcheck="field.doNotSpellCheck ? false : undefined" :maxlength="65536" autocomplete="off" size="small" :change-on-composing="false" @update:value="updateText" @blur="commit" />
        <Checkbox v-else-if="field.kind === PdfFieldKind.CHECKBOX" :checked="selected" :aria-label="label" :aria-required="field.required"
          :disabled="field.readOnly || !field.onValue" @update:checked="updateButton" />
        <Radio v-else-if="field.kind === PdfFieldKind.RADIO" :checked="selected" :aria-label="label" :aria-required="field.required"
          :disabled="field.readOnly || !field.onValue" @change="event => updateButton(event.target.checked)" />
        <AutoComplete v-else-if="field.editable && field.kind === PdfFieldKind.DROPDOWN" :id="choiceId" :value="choice[0] ?? ''" :options="options" :virtual="options.length > 80" :aria-required="field.required"
          size="small" @update:value="value => updateChoice(value, false)" @select="value => updateChoice(value)" @blur="commit" />
        <Select v-else :id="choiceId" :value="field.multiSelect ? choice : choice[0]" :options="options" :mode="field.multiSelect ? 'multiple' : undefined" :virtual="options.length > 80" :aria-required="field.required"
          size="small" allow-clear @update:value="value => updateChoice(value)" />
      </FormItem>
    </Form>
  </div>
</template>

<style scoped>
.pdf-form-editor { position: absolute; z-index: 2; overflow: visible; }
.pdf-form-control { display: flex; align-items: center; position: absolute; inset: 50% auto auto 50%; background: v-bind('token.colorBgContainer'); transform-origin: center; }
.pdf-form-control :deep(.ant-form-item) { width: 100%; height: 100%; margin: 0; }
.pdf-form-choice-label { position: absolute; width: 1px; height: 1px; padding: 0; margin: -1px; overflow: hidden; clip-path: inset(50%); white-space: nowrap; }
.pdf-form-control :deep(.ant-form-item-row), .pdf-form-control :deep(.ant-form-item-control), .pdf-form-control :deep(.ant-form-item-control-input), .pdf-form-control :deep(.ant-form-item-control-input-content) { height: 100%; min-height: 0; }
.pdf-form-control :deep(.ant-input), .pdf-form-control :deep(.ant-select) { width: 100%; height: 100%; min-width: 0; min-height: 0; }
.pdf-form-control :deep(input.ant-input), .pdf-form-control :deep(textarea) { text-align: v-bind('textAlignment'); }
.pdf-form-control :deep(textarea) { resize: none; }
.pdf-no-scroll :deep(textarea), .pdf-no-scroll :deep(input.ant-input) { overflow: hidden; }
.pdf-form-control :deep(.ant-form-item-control-input-content:has(input[type='checkbox'],input[type='radio'])) { display: flex; align-items: center; justify-content: center; }
.pdf-form-control :deep(.ant-radio-wrapper), .pdf-form-control :deep(.ant-checkbox-wrapper) { margin: 0; }
</style>
