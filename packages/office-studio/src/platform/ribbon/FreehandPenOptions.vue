<script setup lang="ts">
import { ColorPicker, Form, FormItem, InputNumber } from 'antdv-next'
import { FREEHAND_MAX_WIDTH, FREEHAND_MIN_WIDTH, type FreehandStyle } from '../../features/drawing-groups/freehand-stroke.ts'

const props = defineProps<{ style: FreehandStyle; disabled?: boolean }>()
const emit = defineEmits<{ insert: [value: { tool: FreehandStyle['tool']; color?: string; width?: number }, options: { keepOpen: boolean }] }>()

const presets = [{ label: '颜色', colors: ['#202124', '#ef4444', '#f97316', '#facc15', '#22c55e', '#2563eb', '#9333ea', '#ffffff'] }]
function color(value: unknown): void {
  if (typeof value === 'string') emit('insert', { tool: props.style.tool, color: value }, { keepOpen: true })
}
function width(value: unknown): void {
  if (typeof value === 'number') emit('insert', { tool: props.style.tool, width: value }, { keepOpen: true })
}
</script>

<template>
  <Form layout="vertical">
    <FormItem label="颜色">
      <ColorPicker :value="style.color" :presets="presets" value-format="hex" disabled-alpha show-text
        :disabled="disabled" aria-label="笔迹颜色" @update:value="color" />
    </FormItem>
    <FormItem label="粗细（像素）">
      <InputNumber :value="style.width" :min="FREEHAND_MIN_WIDTH" :max="FREEHAND_MAX_WIDTH" :step="0.5"
        :disabled="disabled" aria-label="笔迹粗细" @update:value="width" />
    </FormItem>
  </Form>
</template>
