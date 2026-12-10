<script setup lang="ts">
import { computed } from 'vue'
import { FormItem, InputNumber, Select } from 'antdv-next'
import type { PdfParagraphLineHeightMode, PdfParagraphStyle } from '../../features/pdf/pdf-structured-content.ts'
import { PDF_PARAGRAPH_CSS_PIXELS_PER_POINT, PDF_PARAGRAPH_DEFAULT_LINE_MULTIPLE, PDF_PARAGRAPH_DISTANCE_FIELDS,
  PDF_PARAGRAPH_MAX_POINTS, changePdfParagraphLineHeightMode, pdfParagraphDistanceCssPx, pdfParagraphDistancePatch,
  pdfParagraphLineHeightMode, pdfParagraphLineHeightPatch, type PdfParagraphDistanceField } from '../../features/pdf/pdf-paragraph-controls.ts'

const props = defineProps<{ paragraphStyle?: PdfParagraphStyle; fontSize?: number; disabled?: boolean }>()
const emit = defineEmits<{ update: [patch: Partial<PdfParagraphStyle>]; reject: [reason: string] }>()
const mode = computed(() => pdfParagraphLineHeightMode(props.paragraphStyle))
const lineValue = computed(() => props.paragraphStyle?.lineHeight ?? (mode.value === 'multiple' ? PDF_PARAGRAPH_DEFAULT_LINE_MULTIPLE : undefined))
const rules = [{ value: 'multiple', label: '倍数' }, { value: 'exact', label: '固定值' }]
const maxDistance = PDF_PARAGRAPH_MAX_POINTS * PDF_PARAGRAPH_CSS_PIXELS_PER_POINT

function updateRule(value: unknown): void {
  if (props.disabled || value !== 'multiple' && value !== 'exact' || value === mode.value) return
  try { emit('update', changePdfParagraphLineHeightMode(props.paragraphStyle, value as PdfParagraphLineHeightMode, props.fontSize ?? 12)) }
  catch { emit('reject', '当前行距无法换算为该规则的有效范围，请先调整行距。') }
}
function updateLineHeight(value: unknown): void {
  if (props.disabled) return
  try { emit('update', pdfParagraphLineHeightPatch(props.paragraphStyle, value)) }
  catch { emit('reject', '请输入有效行距：倍数为 0.5–4，固定值以 pt 为单位。') }
}
function updateDistance(field: PdfParagraphDistanceField, value: unknown): void {
  if (props.disabled) return
  try { emit('update', pdfParagraphDistancePatch(field, value, props.paragraphStyle?.[field])) }
  catch { emit('reject', '请输入有效的段落缩进或间距。') }
}
</script>

<template>
  <div class="pdf-structured-field-grid">
    <FormItem label="行距规则">
      <Select :value="mode" :options="rules" :virtual="false" :disabled="disabled" size="small" aria-label="行距规则" @update:value="updateRule" />
    </FormItem>
    <FormItem label="行距">
      <InputNumber :value="lineValue" :min="mode === 'multiple' ? .5 : .001" :max="mode === 'multiple' ? 4 : PDF_PARAGRAPH_MAX_POINTS"
        :step="mode === 'multiple' ? .1 : 1" :precision="2" :suffix="mode === 'exact' ? 'pt' : undefined" :disabled="disabled"
        placeholder="继承对象" size="small" aria-label="行距" @update:value="updateLineHeight" />
    </FormItem>
    <FormItem v-for="field in PDF_PARAGRAPH_DISTANCE_FIELDS" :key="field.key" :label="field.label">
      <InputNumber :value="pdfParagraphDistanceCssPx(paragraphStyle?.[field.key])" :min="-maxDistance" :max="maxDistance" :precision="2"
        suffix="px" :disabled="disabled" placeholder="继承对象" size="small" :aria-label="field.label" @update:value="value => updateDistance(field.key, value)" />
    </FormItem>
  </div>
</template>
