<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Button, Form, FormItem, InputNumber, Select, theme } from 'antdv-next'
import { ChevronLeft, ChevronRight, Minus, Plus } from 'lucide-vue-next'
import type { PdfZoom } from '../../features/pdf/pdf-workbench-actions.ts'

const props = defineProps<{ index: number; count: number; zoom: PdfZoom; percentage: number }>()
const emit = defineEmits<{ navigate: [index: number]; zoom: [value: unknown]; zoomStep: [delta: number] }>()
const { token } = theme.useToken()
const zoomId = useId()
const number = ref<number | string | null>(1)
watch(() => props.index, index => { number.value = index + 1 }, { immediate: true })

const presets = [
  { value: 'fit-page', label: '适合页面' }, { value: 'fit-width', label: '适合宽度' },
  ...[25, 50, 75, 100, 125, 150, 200, 300, 400].map(value => ({ value, label: `${value}%` })),
]
const options = computed(() => typeof props.zoom === 'number' && !presets.some(option => option.value === props.zoom)
  ? [...presets, { value: props.zoom, label: `${props.zoom}%` }] : presets)

function commit(event?: KeyboardEvent): void {
  if (event?.isComposing || event?.keyCode === 229) return
  event?.preventDefault()
  const index = Number(number.value) - 1
  if (Number.isInteger(index) && index >= 0 && index < props.count) emit('navigate', index)
  else number.value = props.index + 1
}
</script>

<template>
  <footer class="pdf-status" aria-label="PDF 状态栏">
    <Form layout="inline" class="pdf-status-pages" @finish="commit()">
      <Button type="text" size="small" title="上一页" aria-label="上一页" :disabled="index <= 0" @click="emit('navigate', index - 1)"><template #icon><ChevronLeft :size="16" /></template></Button>
      <FormItem><InputNumber v-model:value="number" size="small" :controls="false" :min="1" :max="count" :precision="0"
        aria-label="跳转页码" @press-enter="commit" @blur="commit()" /></FormItem>
      <span class="pdf-count">/ {{ count }}</span>
      <Button type="text" size="small" title="下一页" aria-label="下一页" :disabled="index >= count - 1" @click="emit('navigate', index + 1)"><template #icon><ChevronRight :size="16" /></template></Button>
    </Form>
    <Form layout="inline" class="pdf-status-zoom">
      <Button type="text" size="small" title="缩小" aria-label="缩小" :disabled="percentage <= 10" @click="emit('zoomStep', -10)"><template #icon><Minus :size="15" /></template></Button>
      <FormItem>
        <label :for="zoomId" class="pdf-zoom-label">PDF 缩放</label>
        <Select :id="zoomId" :value="zoom" size="small" :options="options" :virtual="false" @change="emit('zoom', $event)" />
      </FormItem>
      <Button type="text" size="small" title="放大" aria-label="放大" :disabled="percentage >= 400" @click="emit('zoomStep', 10)"><template #icon><Plus :size="15" /></template></Button>
    </Form>
  </footer>
</template>

<style scoped>
.pdf-status { display: flex; min-height: 33px; align-items: center; justify-content: space-between; gap: 2px 8px; flex-wrap: wrap; padding-inline: 8px; border-top: 1px solid v-bind('token.colorBorderSecondary'); }
.pdf-status-pages, .pdf-status-zoom { align-items: center; gap: 4px; }
.pdf-status :deep(.ant-form-item) { margin: 0; }
.pdf-status-pages :deep(.ant-input-number) { width: 60px; }
.pdf-status-zoom :deep(.ant-select) { width: 106px; }
.pdf-zoom-label { position: absolute; width: 1px; height: 1px; padding: 0; margin: -1px; overflow: hidden; clip-path: inset(50%); white-space: nowrap; }
.pdf-count { color: v-bind('token.colorTextSecondary'); font-size: 12px; white-space: nowrap; }
</style>
