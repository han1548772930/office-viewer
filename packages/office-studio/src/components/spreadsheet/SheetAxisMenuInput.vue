<script setup lang="ts">
import { ref, watch } from 'vue'
import { Form, FormItem, InputNumber } from 'antdv-next'
import { useSheetMenuComposition } from './use-sheet-menu-composition.ts'

const props = defineProps<{ label: string; size: number; disabled?: boolean }>()
const emit = defineEmits<{ submit: [size: number]; cancel: [] }>()
const ime = useSheetMenuComposition()
const value = ref(0)
let dirty = false
watch(() => props.size, size => {
  ime.reset()
  value.value = Math.min(1000, Math.max(0, Math.round(size)))
  dirty = false
}, { immediate: true })
function change(next: number | string | null) {
  value.value = Math.min(1000, Math.max(0, Math.round(Number(next) || 0)))
  dirty = true
}
function keydown(event: KeyboardEvent) {
  event.stopPropagation()
  if (ime.blocked(event) || props.disabled || !['Escape', 'Enter'].includes(event.key)) return
  event.preventDefault()
  // An untouched preview may be a rounded or clamped native size.
  if (event.key === 'Escape' || !dirty) emit('cancel')
  else emit('submit', value.value)
}
</script>

<template>
  <Form layout="inline" class="sheet-axis-menu-size" :model="{ size: value }" @submit.prevent
    @click.stop @keydown="keydown" @keydown.capture="(event: KeyboardEvent) => { if (ime.blocked(event)) event.stopPropagation() }" @compositionstart="ime.start" @compositionend="ime.end" @focusout="ime.reset">
    <FormItem name="size" :style="{ margin: 0 }">
      <InputNumber size="small" :aria-label="label" :value="value" :min="0" :max="1000" :precision="0"
        :disabled="disabled" :style="{ width: '64px' }" @update:value="change" />
    </FormItem>
  </Form>
</template>

<style scoped>
.sheet-axis-menu-size :deep(.ant-form-item-control-input) { min-height: 0; }
</style>
