<script setup lang="ts">
import { computed } from 'vue'
import { Button, Checkbox, FormItem, InputNumber, Select } from 'antdv-next'
import type { DocumentWatermarkPlacement, DocumentWatermarkRule } from '../../domain/document-watermark'
import type { DocumentWatermarkDialogRequest } from './document-watermark-dialog-types'

const props = defineProps<{ rule: DocumentWatermarkRule; request: DocumentWatermarkDialogRequest; disabled: boolean }>()
const emit = defineEmits<{ change: [placement: DocumentWatermarkPlacement | undefined]; detach: [] }>()
const placement = computed(() => props.rule.placement)
const horizontalBases = [{ value: 'page', label: '纸张' }, { value: 'margin', label: '页边距内' }, { value: 'leftMargin', label: '左页边距' },
  { value: 'rightMargin', label: '右页边距' }, { value: 'insideMargin', label: '内侧页边距' }, { value: 'outsideMargin', label: '外侧页边距' },
  { value: 'column', label: '来源栏' }, { value: 'character', label: '来源字符' }]
const verticalBases = [{ value: 'page', label: '纸张' }, { value: 'margin', label: '页边距内' }, { value: 'topMargin', label: '上页边距' },
  { value: 'bottomMargin', label: '下页边距' }, { value: 'insideMargin', label: '内侧页边距' }, { value: 'outsideMargin', label: '外侧页边距' },
  { value: 'paragraph', label: '来源段落' }, { value: 'line', label: '来源行' }]
const alignments = [{ value: 'absolute', label: '指定偏移' }, { value: 'start', label: '起始边' }, { value: 'center', label: '居中' },
  { value: 'end', label: '结束边' }, { value: 'inside', label: '内侧' }, { value: 'outside', label: '外侧' }]
const sources = computed(() => {
  const scope = props.rule.scope
  const ids = new Set<string>()
  return (props.request.sources ?? []).filter(source => {
    if ((scope.kind === 'section' && source.sectionId !== scope.sectionId) || source.story !== (props.rule.headerStories?.[0] ?? 'header') || ids.has(source.blockId)) return false
    ids.add(source.blockId); return true
  })
})
const needsSource = computed(() => placement.value && [placement.value.horizontal.relativeTo, placement.value.vertical.relativeTo]
  .some(value => ['column', 'character', 'paragraph', 'line'].includes(value)))
const sourceLength = computed(() => {
  const blockId = placement.value?.source?.blockId
  return sources.value.find(source => source.blockId === blockId)?.length ?? 0
})
function enabled(value: unknown) {
  if (props.disabled || value !== true || placement.value) return
  const watermark = props.rule.watermark, profile = watermark.type === 'image' ? watermark.config.image! : watermark.type === 'text' ? watermark.config.text! : watermark.config.userInfo!
  const textProfile = watermark.type === 'text' ? watermark.config.text : watermark.type === 'userInfo' ? watermark.config.userInfo : undefined
  const width = watermark.type === 'image' ? watermark.config.image!.width : textProfile?.fitWidth ?? 240
  const height = watermark.type === 'image' ? watermark.config.image!.maintainAspectRatio ? width / watermark.config.image!.originRatio : watermark.config.image!.height : textProfile?.fitHeight ?? 72
  const radians = profile.rotate * Math.PI / 180, centreX = watermark.type === 'image' ? profile.x + width / 2 * Math.cos(radians) - height / 2 * Math.sin(radians) : profile.x,
    centreY = watermark.type === 'image' ? profile.y + width / 2 * Math.sin(radians) + height / 2 * Math.cos(radians) : profile.y
  emit('change', { width, height, baseX: profile.x, baseY: profile.y,
    horizontal: { relativeTo: 'page', align: 'absolute', offset: centreX - width / 2 },
    vertical: { relativeTo: 'page', align: 'absolute', offset: centreY - height / 2 },
    mirrorMargins: false, gutter: 0, gutterAtTop: false, bidi: false })
}
function patch(value: Partial<DocumentWatermarkPlacement>) {
  if (!props.disabled && placement.value) emit('change', { ...placement.value, ...value })
}
function axis(name: 'horizontal' | 'vertical', field: 'relativeTo' | 'align' | 'offset', value: unknown) {
  if (!placement.value || props.disabled) return
  const allowed = field === 'relativeTo' ? name === 'horizontal' ? horizontalBases : verticalBases : alignments
  if (field === 'offset' ? typeof value !== 'number' || !Number.isFinite(value) : typeof value !== 'string' || !allowed.some(option => option.value === value)) return
  const next = { ...placement.value, [name]: { ...placement.value[name], [field]: value } }
  if ([next.horizontal.relativeTo, next.vertical.relativeTo].some(value => ['column', 'character', 'paragraph', 'line'].includes(value))) {
    const source = sources.value.find(source => source.blockId === next.source?.blockId) ?? sources.value[0]
    if (source && !next.source) next.source = { paragraphIndex: source.paragraphIndex, blockId: source.blockId, offset: 0 }
  } else delete next.source
  emit('change', next)
}
function source(value: unknown) {
  const selected = sources.value.find(source => source.blockId === value)
  if (selected) patch({ source: { paragraphIndex: selected.paragraphIndex, blockId: selected.blockId, offset: 0 } })
}
function offset(value: unknown) {
  if (placement.value?.source && typeof value === 'number' && Number.isSafeInteger(value)) patch({ source: { ...placement.value.source, offset: value } })
}
function numeric(name: 'width' | 'height' | 'gutter', value: unknown) { if (typeof value === 'number' && Number.isFinite(value)) patch({ [name]: value }) }
function flag(name: 'mirrorMargins' | 'gutterAtTop' | 'bidi', value: unknown) { if (typeof value === 'boolean') patch({ [name]: value }) }
</script>
<template>
  <FormItem label="定位方式">
    <Checkbox v-if="!placement" :checked="false" :disabled="disabled" aria-label="启用水印相对定位" @update:checked="enabled">按页边距或来源定位</Checkbox>
    <Button v-else :disabled="disabled" @click="emit('detach')">固定到当前页坐标</Button>
  </FormItem>
  <template v-if="placement">
    <div class="watermark-position-grid">
      <FormItem label="定位框宽度"><InputNumber :value="placement.width" :min="1" :max="100000" :disabled="disabled" aria-label="水印定位宽度" @update:value="numeric('width', $event)" /></FormItem>
      <FormItem label="定位框高度"><InputNumber :value="placement.height" :min="1" :max="100000" :disabled="disabled" aria-label="水印定位高度" @update:value="numeric('height', $event)" /></FormItem>
    </div>
    <div v-for="name in (['horizontal', 'vertical'] as const)" :key="name" class="watermark-axis-grid">
      <FormItem :label="name === 'horizontal' ? '水平参考区域' : '垂直参考区域'"><Select :value="placement[name].relativeTo" :options="name === 'horizontal' ? horizontalBases : verticalBases" :disabled="disabled" @update:value="axis(name, 'relativeTo', $event)" /></FormItem>
      <FormItem label="对齐"><Select :value="placement[name].align" :options="alignments" :disabled="disabled" @update:value="axis(name, 'align', $event)" /></FormItem>
      <FormItem label="偏移"><InputNumber :value="placement[name].offset" :min="-100000" :max="100000" :disabled="disabled" @update:value="axis(name, 'offset', $event)" /></FormItem>
    </div>
    <template v-if="needsSource">
      <FormItem label="页眉来源段落"><Select :value="placement.source?.blockId" :options="sources.map(source => ({ value: source.blockId, label: source.label }))" :disabled="disabled" @update:value="source" /></FormItem>
      <FormItem label="来源字符偏移"><InputNumber :value="placement.source?.offset ?? 0" :min="0" :max="sourceLength" :precision="0" :disabled="disabled" @update:value="offset" /></FormItem>
    </template>
    <div class="watermark-position-grid">
      <FormItem label="装订线"><InputNumber :value="placement.gutter" :min="0" :max="100000" :disabled="disabled" @update:value="numeric('gutter', $event)" /></FormItem>
      <FormItem label="页边距布局"><Checkbox :checked="placement.mirrorMargins" :disabled="disabled" @update:checked="flag('mirrorMargins', $event)">镜像页边距</Checkbox></FormItem>
      <FormItem><Checkbox :checked="placement.gutterAtTop" :disabled="disabled" @update:checked="flag('gutterAtTop', $event)">顶部装订线</Checkbox></FormItem>
      <FormItem><Checkbox :checked="placement.bidi" :disabled="disabled" @update:checked="flag('bidi', $event)">从右侧装订</Checkbox></FormItem>
    </div>
  </template>
</template>
<style scoped>
.watermark-position-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; }
.watermark-axis-grid { display: grid; grid-template-columns: 1.4fr 1fr 1fr; gap: 12px; }
.watermark-position-grid :deep(.ant-input-number), .watermark-axis-grid :deep(.ant-input-number) { width: 100%; }
</style>
