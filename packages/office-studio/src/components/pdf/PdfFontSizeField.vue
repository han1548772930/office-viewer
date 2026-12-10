<script setup lang="ts">
import { computed } from 'vue'
import { Button, InputNumber, Tooltip } from 'antdv-next'
import { ArrowDown, ArrowUp } from 'lucide-vue-next'
import { stepPdfFontSize } from '../../features/pdf/pdf-font-controls.ts'

const props = withDefaults(defineProps<{
  value?: number | null
  inherited?: number | null
  disabled?: boolean
  label?: string
  placeholder?: string
}>(), { label: '字号' })
const emit = defineEmits<{ 'update:value': [value: number | null] }>()
const current = computed(() => props.value ?? props.inherited ?? 12)
const unavailable = computed(() => props.disabled || !Number.isFinite(current.value) || current.value < 1 || current.value > 288)

function update(value: unknown): void {
  if (!props.disabled) emit('update:value', typeof value === 'number' && Number.isFinite(value) ? value : null)
}
function step(delta: -1 | 1): void {
  if (unavailable.value) return
  const value = stepPdfFontSize(current.value, delta)
  if (value !== current.value) emit('update:value', value)
}
</script>

<template>
  <div class="pdf-font-size-field">
    <InputNumber :value="value" :min="1" :max="288" :precision="2" suffix="pt" size="small" :disabled="disabled"
      :placeholder="placeholder" :aria-label="label" @update:value="update" />
    <Tooltip :title="'增大' + label"><Button type="text" size="small" :aria-label="'增大' + label" :disabled="unavailable" @click="step(1)">
      <template #icon><ArrowUp :size="14" /></template>
    </Button></Tooltip>
    <Tooltip :title="'减小' + label"><Button type="text" size="small" :aria-label="'减小' + label" :disabled="unavailable" @click="step(-1)">
      <template #icon><ArrowDown :size="14" /></template>
    </Button></Tooltip>
  </div>
</template>

<style scoped>
.pdf-font-size-field { display: grid; grid-template-columns: minmax(0, 1fr) 32px 32px; align-items: center; gap: 4px; min-width: 0; }
.pdf-font-size-field :deep(.ant-input-number) { width: 100%; min-width: 0; }
</style>
