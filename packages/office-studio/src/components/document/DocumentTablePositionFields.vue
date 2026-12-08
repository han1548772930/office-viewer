<script setup lang="ts">
import { Checkbox, FormItem, InputNumber, Select } from 'antdv-next'
import type { DocumentTableAnchorOffsets } from '../../features/document/layout/document-floating-table'
import type { DocumentTablePositioning } from '../../features/document/model/document-model'

const props = defineProps<{ value: DocumentTablePositioning; anchorOffsets?: DocumentTableAnchorOffsets }>()
const emit = defineEmits<{ 'update:value': [value: DocumentTablePositioning] }>()
const axes = ['horizontal', 'vertical'] as const
const sides = ['top', 'right', 'bottom', 'left'] as const
const names = { horizontal: '水平', vertical: '垂直', top: '上', right: '右', bottom: '下', left: '左' }
const anchors = [{ value: 'text', label: '文字' }, { value: 'margin', label: '页边距' }, { value: 'page', label: '页面' }] as const
const anchorOptions = [...anchors]
const common = [{ value: 'center', label: '居中' }, { value: 'inside', label: '内侧' }, { value: 'outside', label: '外侧' },
  { value: 'offset', label: '绝对偏移' }] as const
const options = {
  horizontal: [{ value: 'left', label: '左对齐' }, ...common, { value: 'right', label: '右对齐' }],
  vertical: [{ value: 'top', label: '顶端对齐' }, ...common, { value: 'bottom', label: '底端对齐' }],
}
type Axis = typeof axes[number]
type Anchor = DocumentTablePositioning['horizontal']['anchor']
const authoredOffsets: Partial<Record<Axis, number>> = {}
const coordinates = { horizontal: 'x', vertical: 'y' } as const

// ONLYOFFICE web-apps f79972a4, TableSettingsAdvanced.js:1544-1695.
// Measure the untouched offset in the selected frame and keep explicit input.
function offsetForAnchor(axis: Axis, anchor: Anchor) {
  const current = props.value[axis]
  return authoredOffsets[axis] ?? props.anchorOffsets?.[anchor]?.[coordinates[axis]]
    ?? ('offset' in current ? current.offset : 0)
}

function updateAnchor(axis: Axis, raw: unknown) {
  const anchor = anchors.find(option => option.value === raw)?.value
  const current = props.value[axis]
  if (!anchor || anchor === current.anchor) return
  const next = 'offset' in current ? { anchor, offset: offsetForAnchor(axis, anchor) } : { ...current, anchor }
  emit('update:value', { ...props.value, [axis]: next })
}
function updateAlignment(axis: Axis, raw: unknown) {
  const align = options[axis].find(option => option.value === raw)?.value
  const anchor = props.value[axis].anchor
  if (align) emit('update:value', { ...props.value, [axis]: align === 'offset' ? { anchor, offset: offsetForAnchor(axis, anchor) } : { anchor, align } })
}
function updateOffset(axis: Axis, raw: unknown) {
  const offset = typeof raw === 'number' ? raw : NaN
  authoredOffsets[axis] = offset
  emit('update:value', { ...props.value, [axis]: { anchor: props.value[axis].anchor, offset } })
}
function updateDistance(side: typeof sides[number], raw: unknown) {
  emit('update:value', { ...props.value, distances: { ...props.value.distances, [side]: typeof raw === 'number' ? raw : NaN } })
}
const numberValue = (value: unknown) => typeof value === 'number' && Number.isFinite(value) ? value : null
</script>

<template>
  <div class="table-position-fields">
    <template v-for="axis in axes" :key="axis">
      <FormItem :name="['positioning', axis, 'anchor']" :label="names[axis] + '参考位置'">
        <Select :value="value[axis].anchor" :options="anchorOptions" @update:value="updateAnchor(axis, $event)" />
      </FormItem>
      <FormItem :name="['positioning', axis, 'align']" :label="names[axis] + '定位方式'">
        <Select :value="'align' in value[axis] ? value[axis].align : 'offset'" :options="options[axis]" @update:value="updateAlignment(axis, $event)" />
      </FormItem>
      <FormItem v-if="'offset' in value[axis]" :name="['positioning', axis, 'offset']" :label="names[axis] + '偏移（px）'">
        <InputNumber :value="numberValue(value[axis].offset)" @update:value="updateOffset(axis, $event)" />
      </FormItem>
    </template>
    <FormItem v-for="side in sides" :key="side" :name="['positioning', 'distances', side]" :label="names[side] + '侧文字间距（px）'">
      <InputNumber :value="numberValue(value.distances[side])" :min="0" @update:value="updateDistance(side, $event)" />
    </FormItem>
  </div>
  <FormItem>
    <Checkbox :checked="value.vertical.anchor === 'text'" @update:checked="updateAnchor('vertical', $event ? 'text' : 'page')">随文字移动</Checkbox>
  </FormItem>
  <FormItem :name="['positioning', 'allowOverlap']">
    <Checkbox :checked="value.allowOverlap" @update:checked="emit('update:value', { ...value, allowOverlap: !!$event })">允许表格重叠</Checkbox>
  </FormItem>
</template>

<style scoped>
.table-position-fields { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 0 16px; }
.table-position-fields :deep(.ant-input-number) { width: 100%; }
@media (max-width: 480px) { .table-position-fields { grid-template-columns: minmax(0, 1fr); } }
</style>
