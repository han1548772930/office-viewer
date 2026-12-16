<script setup lang="ts">
import { useId } from 'vue'
import { Checkbox, ColorPicker, Collapse, FormItem, InputNumber, Select } from 'antdv-next'
import type { PdfAnnotationColor } from '../../features/pdf/pdf-annotation-model.ts'
import { PDF_WORD_ART_PRESETS, normalizePdfWordArt, type PdfWordArtPreset, type PdfWordArtStyle } from '../../features/pdf/pdf-word-art.ts'
import { annotationHex, annotationRgb } from './pdf-annotation-tools.ts'

const presetId = useId()
const props = defineProps<{ appearance: PdfWordArtStyle }>()
const emit = defineEmits<{ update: [style: PdfWordArtStyle] }>()
const labels: Record<PdfWordArtPreset, string> = {
  textNoShape: '无变形', textArchUp: '向上拱形', textArchDown: '向下拱形', textWave1: '波浪',
  textChevron: '正 V 形', textChevronInverted: '倒 V 形', textSlantUp: '向上倾斜', textSlantDown: '向下倾斜',
}
const presets = PDF_WORD_ART_PRESETS.map(value => ({ value, label: labels[value] }))
const defaultEffects = normalizePdfWordArt({
  gradient: { endColor: [.9, .97, 1], angle: 0 },
  outline: { color: [.13, .23, .4], width: 1 },
  shadow: { color: [0, 0, 0], opacity: .32, distance: 4, angle: 45 },
  glow: { color: [.32, .63, .94], opacity: .65, radius: 5 },
})

function edit(patch: Partial<PdfWordArtStyle>): void {
  emit('update', normalizePdfWordArt({ ...props.appearance, ...patch }))
}

function setPreset(value: unknown): void {
  if (typeof value === 'string' && PDF_WORD_ART_PRESETS.includes(value as PdfWordArtPreset)) edit({ preset: value as PdfWordArtPreset })
}

function setNumber(value: unknown, apply: (number: number) => void): void {
  if (typeof value === 'number' && Number.isFinite(value)) apply(value)
}

function setColor(value: unknown, apply: (color: PdfAnnotationColor) => void): void {
  const color = typeof value === 'string' && annotationRgb(value)
  if (color) apply(color)
}
</script>

<template>
  <FormItem label="艺术字变形" :html-for="presetId">
    <Select :id="presetId" :value="appearance.preset" :options="presets" :virtual="false" size="small" aria-label="艺术字变形" @update:value="setPreset" />
  </FormItem>
  <div class="word-art-grid">
    <FormItem label="变形强度">
      <InputNumber :value="appearance.strength * 100" :disabled="appearance.preset === 'textNoShape'" :min="0" :max="100" suffix="%" size="small"
        aria-label="变形强度" @update:value="value => setNumber(value, number => edit({ strength: number / 100 }))" />
    </FormItem>
    <FormItem label="文字不透明度">
      <InputNumber :value="appearance.opacity * 100" :min="0" :max="100" suffix="%" size="small"
        aria-label="文字不透明度" @update:value="value => setNumber(value, number => edit({ opacity: number / 100 }))" />
    </FormItem>
  </div>
  <FormItem><Checkbox :checked="!!appearance.gradient" @update:checked="on => edit({ gradient: on ? defaultEffects.gradient : null })">线性文字渐变</Checkbox></FormItem>
  <div v-if="appearance.gradient" class="word-art-grid">
    <FormItem label="渐变结束色">
      <ColorPicker :value="annotationHex(appearance.gradient.endColor)" value-format="hex" disabled-alpha size="small" aria-label="渐变结束色"
        @update:value="value => setColor(value, endColor => edit({ gradient: { ...appearance.gradient!, endColor } }))" />
    </FormItem>
    <FormItem label="渐变角度">
      <InputNumber :value="appearance.gradient.angle" :step="5" suffix="°" size="small" aria-label="渐变角度"
        @update:value="value => setNumber(value, angle => edit({ gradient: { ...appearance.gradient!, angle } }))" />
    </FormItem>
  </div>
  <FormItem><Checkbox :checked="!!appearance.outline" @update:checked="on => edit({ outline: on ? defaultEffects.outline : null })">文字轮廓</Checkbox></FormItem>
  <div v-if="appearance.outline" class="word-art-grid">
    <FormItem label="轮廓颜色">
      <ColorPicker :value="annotationHex(appearance.outline.color)" value-format="hex" disabled-alpha size="small" aria-label="轮廓颜色"
        @update:value="value => setColor(value, color => edit({ outline: { ...appearance.outline!, color } }))" />
    </FormItem>
    <FormItem label="轮廓宽度">
      <InputNumber :value="appearance.outline.width" :min="0" :max="72" :step=".25" suffix="pt" size="small" aria-label="轮廓宽度"
        @update:value="value => setNumber(value, width => edit({ outline: { ...appearance.outline!, width } }))" />
    </FormItem>
  </div>
  <Collapse :items="[{ key: 'effects', label: '文字效果' }]" size="small" ghost>
    <template #contentRender>
      <FormItem><Checkbox :checked="!!appearance.shadow" @update:checked="on => edit({ shadow: on ? defaultEffects.shadow : null })">外部阴影</Checkbox></FormItem>
      <div v-if="appearance.shadow" class="word-art-grid">
        <FormItem label="阴影颜色">
          <ColorPicker :value="annotationHex(appearance.shadow.color)" value-format="hex" disabled-alpha size="small" aria-label="阴影颜色"
            @update:value="value => setColor(value, color => edit({ shadow: { ...appearance.shadow!, color } }))" />
        </FormItem>
        <FormItem label="阴影不透明度">
          <InputNumber :value="appearance.shadow.opacity * 100" :min="0" :max="100" suffix="%" size="small" aria-label="阴影不透明度"
            @update:value="value => setNumber(value, number => edit({ shadow: { ...appearance.shadow!, opacity: number / 100 } }))" />
        </FormItem>
        <FormItem label="阴影距离">
          <InputNumber :value="appearance.shadow.distance" :min="0" :max="144" suffix="pt" size="small" aria-label="阴影距离"
            @update:value="value => setNumber(value, distance => edit({ shadow: { ...appearance.shadow!, distance } }))" />
        </FormItem>
        <FormItem label="阴影角度">
          <InputNumber :value="appearance.shadow.angle" :step="5" suffix="°" size="small" aria-label="阴影角度"
            @update:value="value => setNumber(value, angle => edit({ shadow: { ...appearance.shadow!, angle } }))" />
        </FormItem>
      </div>
      <FormItem><Checkbox :checked="!!appearance.glow" @update:checked="on => edit({ glow: on ? defaultEffects.glow : null })">外部发光</Checkbox></FormItem>
      <div v-if="appearance.glow" class="word-art-grid">
        <FormItem label="发光颜色">
          <ColorPicker :value="annotationHex(appearance.glow.color)" value-format="hex" disabled-alpha size="small" aria-label="发光颜色"
            @update:value="value => setColor(value, color => edit({ glow: { ...appearance.glow!, color } }))" />
        </FormItem>
        <FormItem label="发光不透明度">
          <InputNumber :value="appearance.glow.opacity * 100" :min="0" :max="100" suffix="%" size="small" aria-label="发光不透明度"
            @update:value="value => setNumber(value, number => edit({ glow: { ...appearance.glow!, opacity: number / 100 } }))" />
        </FormItem>
        <FormItem label="发光半径">
          <InputNumber :value="appearance.glow.radius" :min="0" :max="72" suffix="pt" size="small" aria-label="发光半径"
            @update:value="value => setNumber(value, radius => edit({ glow: { ...appearance.glow!, radius } }))" />
        </FormItem>
      </div>
    </template>
  </Collapse>
</template>

<style scoped>
.word-art-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); column-gap: 5px; }
</style>
