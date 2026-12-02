<script setup lang="ts">
import { computed } from 'vue'
import { FormItem, InputNumber, Select } from 'antdv-next'
import type { SheetShapeTextWarp } from '../../domain/sheet-shapes.ts'
import { SHEET_SHAPE_TEXT_WARPS, SHEET_SHAPE_TEXT_WARP_PRESETS } from '../../features/sheet-shapes/sheet-shape-text-warp-model.ts'
const props = withDefaults(defineProps<{ value?: SheetShapeTextWarp; disabled?: boolean; namePrefix?: Array<string | number> }>(), { namePrefix: () => [] })
const emit = defineEmits<{ 'update:value': [value: SheetShapeTextWarp | undefined] }>()
const labels: Record<string, string> = { textNoShape: '无变形', textArchDown: '向下拱形', textArchDownPour: '向下拱形拉伸', textArchUp: '向上拱形', textArchUpPour: '向上拱形拉伸',
  textButton: '按钮形', textButtonPour: '按钮形拉伸', textCanDown: '下弯圆柱', textCanUp: '上弯圆柱', textCascadeDown: '向下阶梯', textCascadeUp: '向上阶梯',
  textChevron: '正 V 形', textChevronInverted: '倒 V 形', textCircle: '圆形路径', textCirclePour: '圆形拉伸', textCurveDown: '向下弯曲', textCurveUp: '向上弯曲',
  textDeflate: '收缩', textDeflateBottom: '下部收缩', textDeflateInflate: '先收缩后膨胀', textDeflateInflateDeflate: '收缩膨胀收缩', textDeflateTop: '上部收缩', textDoubleWave1: '双波浪',
  textFadeDown: '向下渐缩', textFadeLeft: '向左渐缩', textFadeRight: '向右渐缩', textFadeUp: '向上渐缩', textInflate: '膨胀', textInflateBottom: '下部膨胀', textInflateTop: '上部膨胀',
  textPlain: '平行拉伸', textRingInside: '环形内侧', textRingOutside: '环形外侧', textSlantDown: '向下倾斜', textSlantUp: '向上倾斜', textStop: '八角形',
  textTriangle: '正三角形', textTriangleInverted: '倒三角形', textWave1: '波浪', textWave2: '波浪二', textWave4: '波浪四' }
const options = SHEET_SHAPE_TEXT_WARP_PRESETS.map(value => ({ value, label: labels[value] ?? value }))
const adjustments = computed(() => props.value ? SHEET_SHAPE_TEXT_WARPS[props.value.preset]?.adjustments.map((guide, index) => ({ name: guide.name, label: `调整 ${index + 1}`,
  value: props.value?.adjustments?.[guide.name] ?? Number(guide.formula.replace(/^val\s+/u, '')) })) ?? [] : [])
function preset(value: unknown): void {
  if (props.disabled || typeof value !== 'string' || !SHEET_SHAPE_TEXT_WARP_PRESETS.includes(value)) return
  emit('update:value', value === 'textNoShape' ? undefined : props.value?.preset === value ? props.value : { preset: value })
}
function adjustment(name: string, value: unknown): void {
  if (props.disabled || !props.value || typeof value !== 'number' || !Number.isFinite(value)) return
  emit('update:value', { ...props.value, adjustments: { ...props.value.adjustments, [name]: value } })
}
</script>
<template>
  <FormItem label="艺术字变形" :name="[...namePrefix, 'preset']" :preserve="true"><Select :value="value?.preset ?? 'textNoShape'" :options="options" :disabled="disabled" show-search option-filter-prop="label" aria-label="艺术字变形" @update:value="preset" /></FormItem>
  <FormItem v-for="item in adjustments" :key="item.name" :label="item.label" :name="[...namePrefix, 'adjustments', item.name]" :preserve="true"><InputNumber :value="item.value" :min="-2147483647" :max="2147483647" :disabled="disabled" :aria-label="`艺术字${item.label}`" @change="adjustment(item.name, $event)" /></FormItem>
</template>
