<script setup lang="ts">
import { computed, useId } from 'vue'
import { FormItem, InputNumber, Select } from 'antdv-next'
import type { PdfDestination } from '../../features/pdf/pdf-destination.ts'

const props = defineProps<{ value?: PdfDestination }>()
const emit = defineEmits<{ change: [value: PdfDestination | undefined] }>()
const fieldsId = useId()
const options = [{ value: 'default', label: '保留默认目标' }, { value: 'fit', label: '适合页面' },
  { value: 'xyz', label: '指定位置与缩放' }, { value: 'fit-width', label: '适合页宽' },
  { value: 'fit-height', label: '适合页高' }, { value: 'fit-rectangle', label: '适合区域' },
  { value: 'fit-bounds', label: '适合内容' }, { value: 'fit-bounds-width', label: '适合内容宽度' },
  { value: 'fit-bounds-height', label: '适合内容高度' }]
const percent = (value: number | null | undefined) => value == null ? null : Math.round(value * 100_000) / 1000
const left = computed(() => props.value?.kind === 'xyz' || (props.value?.kind === 'fit-height' || props.value?.kind === 'fit-bounds-height') ? percent(props.value.left) : null)
const top = computed(() => props.value?.kind === 'xyz' || (props.value?.kind === 'fit-width' || props.value?.kind === 'fit-bounds-width')
  ? props.value.top === null ? null : percent(1 - props.value.top) : null)
const rectangle = computed(() => props.value?.kind === 'fit-rectangle' ? {
  left: percent(props.value.bounds[0]), top: percent(1 - props.value.bounds[3]),
  right: percent(props.value.bounds[2]), bottom: percent(1 - props.value.bounds[1]),
} : { left: 0, top: 0, right: 100, bottom: 100 })
const edges = [{ key: 'left', label: '区域左边' }, { key: 'top', label: '区域上边' },
  { key: 'right', label: '区域右边' }, { key: 'bottom', label: '区域下边' }] as const

function select(value: unknown): void {
  if (value === 'default') emit('change', undefined)
  else if (value === 'fit-bounds') emit('change', { kind: 'fit-bounds' })
  else if (value === 'fit-bounds-width') emit('change', { kind: 'fit-bounds-width', top: null })
  else if (value === 'fit-bounds-height') emit('change', { kind: 'fit-bounds-height', left: null })
  else if (value === 'fit') emit('change', { kind: 'fit' })
  else if (value === 'xyz') emit('change', { kind: 'xyz', left: null, top: null, zoom: null })
  else if (value === 'fit-width') emit('change', { kind: 'fit-width', top: null })
  else if (value === 'fit-height') emit('change', { kind: 'fit-height', left: null })
  else if (value === 'fit-rectangle') emit('change', { kind: 'fit-rectangle', bounds: [0, 0, 1, 1] })
}
function coordinate(key: 'left' | 'top' | 'zoom', value: number | string | null): void {
  const current = props.value
  if (!current || value !== null && (typeof value !== 'number' || !Number.isFinite(value))) return
  const number = value === null ? null : key === 'top' ? 1 - value / 100 : value / 100
  if (current.kind === 'xyz') emit('change', { ...current, [key]: number })
  else if ((current.kind === 'fit-width' || current.kind === 'fit-bounds-width') && key === 'top') emit('change', { ...current, top: number })
  else if ((current.kind === 'fit-height' || current.kind === 'fit-bounds-height') && key === 'left') emit('change', { ...current, left: number })
}
function edge(key: 'left' | 'top' | 'right' | 'bottom', value: number | string | null): void {
  if (typeof value !== 'number' || !Number.isFinite(value)) return
  const next = { ...rectangle.value, [key]: value }
  emit('change', { kind: 'fit-rectangle', bounds: [next.left! / 100, 1 - next.bottom! / 100, next.right! / 100, 1 - next.top! / 100] })
}
</script>

<template>
  <FormItem label="目标视图" :html-for="fieldsId"><Select :id="fieldsId" :value="value?.kind ?? 'default'" :options="options" :virtual="false" @update:value="select" /></FormItem>
  <div v-if="value && value.kind !== 'fit' && value.kind !== 'fit-bounds'" class="pdf-destination-fields" role="group" aria-label="目标页内位置">
    <FormItem v-if="value.kind === 'xyz' || (value.kind === 'fit-height' || value.kind === 'fit-bounds-height')" label="距左侧" extra="未旋转页面；留空保留当前位置">
      <InputNumber :value="left" aria-label="目标距左侧百分比" suffix="%" @update:value="coordinate('left', $event)" />
    </FormItem>
    <FormItem v-if="value.kind === 'xyz' || (value.kind === 'fit-width' || value.kind === 'fit-bounds-width')" label="距顶部" extra="未旋转页面；留空保留当前位置">
      <InputNumber :value="top" aria-label="目标距顶部百分比" suffix="%" @update:value="coordinate('top', $event)" />
    </FormItem>
    <FormItem v-if="value.kind === 'xyz'" label="目标缩放" extra="留空保留当前缩放">
      <InputNumber :value="percent(value.zoom)" aria-label="目标缩放百分比" :min="10" :max="400" suffix="%" @update:value="coordinate('zoom', $event)" />
    </FormItem>
    <template v-if="value.kind === 'fit-rectangle'">
      <FormItem v-for="item in edges" :key="item.key" :label="item.label">
        <InputNumber :value="rectangle[item.key]" :aria-label="`${item.label}百分比`" suffix="%" @update:value="edge(item.key, $event)" />
      </FormItem>
    </template>
  </div>
</template>

<style scoped>
.pdf-destination-fields { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 0 12px; }
.pdf-destination-fields :deep(.ant-input-number) { width: 100%; }
</style>
