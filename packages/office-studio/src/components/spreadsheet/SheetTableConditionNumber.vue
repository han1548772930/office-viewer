<script setup lang="ts">
import { Input } from 'antdv-next'
import { computed, ref, watch } from 'vue'
import { tableNumberInput } from '../../features/sheet-tables/sheet-table-condition-draft.ts'

const props = defineProps<{ value: string; label: string; disabled: boolean }>()
const emit = defineEmits<{ change: [value: string] }>()
const text = ref(props.value), composing = ref(false)
const parsed = computed(() => tableNumberInput(text.value))
watch(() => props.value, value => {
  if (parsed.value.value !== value) text.value = value
})
function input(value: string): void {
  if (props.disabled) return
  text.value = value
  if (!composing.value && parsed.value.value !== undefined && parsed.value.value !== props.value) emit('change', parsed.value.value)
}
function finishComposition(event: CompositionEvent): void {
  composing.value = false
  if (event.target instanceof HTMLInputElement) input(event.target.value)
}
</script>

<template>
  <Input inputmode="decimal" :aria-label="label" :value="text" :disabled="disabled" :aria-invalid="parsed.invalid"
    :status="parsed.invalid ? 'error' : undefined" @update:value="input" @compositionstart="composing = true"
    @compositionend="finishComposition" @blur="!composing && (text = value)" />
</template>
