<script setup lang="ts">
import { computed } from 'vue'
import { Button, Form, FormItem, Input, InputNumber, Select, Space } from 'antdv-next'
import type { ShapeRenderInput, SheetShapeData, SheetShapeText } from '../../domain/sheet-shapes.ts'
import { SHEET_SHAPE_COMMANDS } from '../../api/sheet-shape-commands.ts'
import { SHEET_SHAPE_QUICK_STYLES } from '../../features/sheet-shapes/sheet-shape-quick-styles.ts'
import SheetShapeColor from './SheetShapeColor.vue'
const props = defineProps<{ shape?: ShapeRenderInput; mode: 'style' | 'text' | 'formula' | 'quick'; disabled?: boolean; commandIds?: { update: string; quickStyle: string; text?: string } }>()
const emit = defineEmits<{ (event: 'execute', id: string, params?: unknown): void }>()
const data = computed<SheetShapeData>(() => props.shape?.shapeData ?? { version: 1 }), text = computed<SheetShapeText>(() => data.value.text ?? { text: '' })
const commands = computed(() => props.commandIds ?? SHEET_SHAPE_COMMANDS)
function update(patch: Partial<SheetShapeData>) { if (!props.disabled && props.shape) emit('execute', commands.value.update, { shapeId: props.shape.id, patch: { shapeData: { ...data.value, ...patch } } }) }
function updateText(textPatch: Partial<SheetShapeText>) { if (!props.disabled && props.shape) emit('execute', commands.value.text ?? SHEET_SHAPE_COMMANDS.text, { shapeId: props.shape.id, textPatch }) }
const quick = computed(() => SHEET_SHAPE_QUICK_STYLES.filter(style => style.type === (data.value.connector || props.shape?.source.kind === 'preset' && /(?:^line|Connector)/.test(props.shape.source.preset) ? 'line' : 'shape')))
</script>
<template>
  <Form layout="inline" :disabled="disabled" class="shape-ribbon-control">
    <template v-if="mode === 'style'">
      <FormItem label="填充"><SheetShapeColor :color="data.fill?.color" :disabled="disabled" @select="color => update({ fill: {kind:'solid',color} })" /></FormItem>
      <FormItem label="轮廓"><SheetShapeColor :color="data.stroke?.fill.color" :disabled="disabled" @select="color => update({stroke:{...data.stroke,width:data.stroke?.width ?? 1,fill:{kind:'solid',color}}})" /></FormItem>
    </template>
    <template v-else-if="mode === 'text'">
      <FormItem label="字体"><Select :value="text.fontFamily ?? 'Arial'" :options="['Arial','Aptos','Calibri','宋体','微软雅黑'].map(value => ({value,label:value}))" @change="fontFamily => updateText({fontFamily})" /></FormItem>
      <FormItem label="字号"><InputNumber :value="text.fontSize ?? 14" :min="1" :max="400" @change="fontSize => { if(typeof fontSize === 'number') updateText({fontSize}) }" /></FormItem>
      <Space><Button v-for="field in ['bold','italic','underline','strike'] as const" :key="field" size="small" :type="text[field] ? 'primary' : 'text'" @click="updateText({[field]:!text[field]})">{{({bold:'B',italic:'I',underline:'U',strike:'S'})[field]}}</Button><SheetShapeColor :color="text.color" :disabled="disabled" @select="color => updateText({color})" /></Space>
    </template>
    <template v-else-if="mode === 'formula'">
      <FormItem label="公式"><Input :value="data.formulaBinding?.formula" @update:value="value => update({formulaBinding:{...data.formulaBinding,formula:String(value ?? '')}})" /></FormItem>
      <FormItem label="格式"><Input :value="data.formulaBinding?.numberFormat" @update:value="value => { if(data.formulaBinding) update({formulaBinding:{...data.formulaBinding,numberFormat:String(value ?? '')}}) }" /></FormItem>
    </template>
    <template v-else><Space wrap><Button v-for="style in quick" :key="style.id" :aria-label="style.label" :style="{ background:style.fill?.color, borderColor:style.stroke?.fill.color }" @click="emit('execute', commands.quickStyle, {shapeId:shape?.id,presetId:style.id})">{{style.label}}</Button></Space></template>
  </Form>
</template>
<style scoped>.shape-ribbon-control { display:flex; align-items:center; max-width:620px; gap:4px; padding:4px; }.shape-ribbon-control :deep(.ant-form-item) { margin:0; }.shape-ribbon-control :deep(.ant-input-number) { width:62px; }.shape-ribbon-control :deep(.ant-select) { min-width:100px; }</style>
