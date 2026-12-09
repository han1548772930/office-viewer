<script setup lang="ts">
import { computed, nextTick, ref, useId, watch } from 'vue'
import { AutoComplete, Checkbox, Form, FormItem, Input, Radio, Select, theme } from 'antdv-next'
import type { PdfFormField, PdfFormValue } from '../../api/pdf-facade.ts'

const props = defineProps<{ field: PdfFormField; value: PdfFormValue; width: number; height: number; focusRequest: number; error: string }>()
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
const composing = ref(false)
const label = computed(() => props.field.label || props.field.name || 'PDF 表单字段')
const text = computed(() => props.value.kind === 'text' ? props.value.text : '')
const choice = computed(() => props.value.kind === 'choice' ? props.value.values.slice() : [])
const selected = computed(() => props.value.kind === 'button' && props.value.name !== null && props.value.name === props.field.onValue)
const options = computed(() => props.field.options.map(value => ({ ...value })))
const position = computed(() => {
  const [left, top, right, bottom] = props.field.bounds
  return { left: `${left * 100}%`, top: `${top * 100}%`, width: `${(right - left) * 100}%`, height: `${(bottom - top) * 100}%` }
})
const controlStyle = computed(() => {
  const [left, top, right, bottom] = props.field.bounds
  const width = (right - left) * props.width, height = (bottom - top) * props.height
  const sideways = props.field.rotation % 180 !== 0
  return { width: `${Math.max(1, sideways ? height : width)}px`, height: `${Math.max(1, sideways ? width : height)}px`,
    transform: `translate(-50%, -50%) rotate(${props.field.rotation}deg)` }
})

watch([() => props.field.id, () => props.focusRequest, () => props.field.readOnly], ([id, request], _before, onCleanup) => {
  let current = true
  onCleanup(() => { current = false })
  if (props.field.readOnly || composing.value) return
  void nextTick(() => {
    if (!current || !host.value?.isConnected || props.field.id !== id || props.focusRequest !== request || props.field.readOnly || composing.value) return
    host.value.querySelector<HTMLElement>('input:not([disabled]),textarea:not([disabled]),[tabindex="0"]:not([aria-disabled="true"])')?.focus({ preventScroll: true })
  })
}, { immediate: true, flush: 'post' })

function updateText(value: unknown): void { emit('change', { kind: 'text', text: String(value ?? '') }) }
function updateChoice(value: unknown, immediate = true): void {
  const emptyOption = value === '' && props.field.options.some(option => option.value === '')
  const values = Array.isArray(value) ? value.map(String) : value == null || (value === '' && !emptyOption) ? [] : [String(value)]
  emit('change', { kind: 'choice', values }, immediate)
}

function updateButton(checked: boolean): void {
  emit('change', { kind: 'button', name: checked ? props.field.onValue : null }, true)
}

function composition(value: boolean): void { composing.value = value; emit('composition', value) }

function onKeydown(event: KeyboardEvent): void {
  if (event.isComposing || event.keyCode === 229 || composing.value) {
    if (event.key === 'Tab') event.preventDefault()
    return
  }
  if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); emit('cancel'); return }
  if (event.key === 'Tab') { event.preventDefault(); event.stopPropagation(); emit('navigate', event.shiftKey ? -1 : 1); return }
  if (event.key === 'Enter' && props.field.kind === 'text' && !props.field.multiline) {
    event.preventDefault(); event.stopPropagation(); emit('commit')
  }
}
</script>

<template>
  <div ref="host" class="pdf-form-editor" :style="position" :data-pdf-widget="field.id" @pointerdown.stop @pointermove.stop @pointerup.stop @click.stop @contextmenu.stop>
    <Form class="pdf-form-control" :style="controlStyle" :model="value" :disabled="field.readOnly" layout="vertical"
      @keydown.capture="onKeydown" @submit.prevent="emit('commit')" @compositionstart="composition(true)" @compositionend="composition(false)">
      <label v-if="field.kind === 'dropdown' || field.kind === 'list'" :for="choiceId" class="pdf-form-choice-label">{{ label }}</label>
      <FormItem :validate-status="error ? 'error' : undefined">
        <Input.TextArea v-if="field.kind === 'text' && field.multiline" :value="text" :aria-label="label" :aria-required="field.required"
          :maxlength="65536" :rows="2" size="small" :change-on-composing="false" @update:value="updateText" @blur="emit('commit')" />
        <Input v-else-if="field.kind === 'text'" :value="text" :type="field.password ? 'password' : 'text'" :aria-label="label" :aria-required="field.required"
          :maxlength="65536" autocomplete="off" size="small" :change-on-composing="false" @update:value="updateText" @blur="emit('commit')" />
        <Checkbox v-else-if="field.kind === 'checkbox'" :checked="selected" :aria-label="label" :aria-required="field.required"
          :disabled="field.readOnly || !field.onValue" @update:checked="updateButton" />
        <Radio v-else-if="field.kind === 'radio'" :checked="selected" :aria-label="label" :aria-required="field.required"
          :disabled="field.readOnly || !field.onValue" @change="event => updateButton(event.target.checked)" />
        <AutoComplete v-else-if="field.editable && field.kind === 'dropdown'" :id="choiceId" :value="choice[0] ?? ''" :options="options" :virtual="options.length > 80" :aria-required="field.required"
          size="small" @update:value="value => updateChoice(value, false)" @select="value => updateChoice(value)" @blur="emit('commit')" />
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
.pdf-form-control :deep(textarea) { resize: none; }
.pdf-form-control :deep(.ant-form-item-control-input-content:has(input[type='checkbox'],input[type='radio'])) { display: flex; align-items: center; justify-content: center; }
.pdf-form-control :deep(.ant-radio-wrapper), .pdf-form-control :deep(.ant-checkbox-wrapper) { margin: 0; }
</style>
