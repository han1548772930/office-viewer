<script setup lang="ts">
import { FormItem, InputNumber } from 'antdv-next'

const props = withDefaults(defineProps<{
  horizontalScale?: number | null
  charSpacing?: number | null
  disabled?: boolean
  labelPrefix?: string
}>(), { labelPrefix: '' })
const emit = defineEmits<{
  'update:horizontalScale': [value: number | null]
  'update:charSpacing': [value: number | null]
}>()

function updateScale(value: unknown): void {
  if (!props.disabled) emit('update:horizontalScale', typeof value === 'number' && Number.isFinite(value) ? Math.min(400, Math.max(10, value)) : null)
}
function updateSpacing(value: unknown): void {
  if (!props.disabled) emit('update:charSpacing', typeof value === 'number' && Number.isFinite(value) ? value : null)
}
</script>

<template>
  <div class="pdf-text-spacing-fields">
    <FormItem label="水平缩放">
      <InputNumber :value="horizontalScale" :min="10" :max="400" :precision="0" suffix="%" size="small" :disabled="disabled"
        :aria-label="labelPrefix + '水平缩放'" @update:value="updateScale" />
    </FormItem>
    <FormItem label="字符间距">
      <InputNumber :value="charSpacing" :precision="2" suffix="pt" size="small" :disabled="disabled"
        :aria-label="labelPrefix + '字符间距'" @update:value="updateSpacing" />
    </FormItem>
  </div>
</template>

<style scoped>
.pdf-text-spacing-fields { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 5px; }
.pdf-text-spacing-fields :deep(.ant-input-number) { width: 100%; }
</style>
