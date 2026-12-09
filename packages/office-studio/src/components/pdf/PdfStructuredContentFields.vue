<script setup lang="ts">
import { computed, nextTick, ref, useId } from 'vue'
import { Button, Checkbox, Collapse, ColorPicker, FormItem, Input, InputNumber, Select } from 'antdv-next'
import { ArrowDown, ArrowUp, Plus, Trash2 } from 'lucide-vue-next'
import { MAX_PDF_PARAGRAPH_BLOCKS, PDF_LIST_PRESETS, nextPdfRecordId, pdfStructuredRgb,
  type PdfBlockAlignment, type PdfBlockTextStyle, type PdfListContent, type PdfListPreset, type PdfParagraphBlock,
  type PdfParagraphContent, type PdfParagraphStyle } from '../../features/pdf/pdf-structured-content.ts'
import { insertPdfRecord, movePdfListItem, movePdfRecord, pdfListItemLevelRange, pdfListSibling, pdfListSubtreeEnd,
  removePdfListItem, setPdfListItemLevel, updatePdfRecord } from '../../features/pdf/pdf-structured-records.ts'
import { annotationHex } from './pdf-annotation-tools.ts'

const props = defineProps<{
  body: PdfParagraphContent | PdfListContent
  composing: boolean
  bold: boolean
  italic: boolean
}>()
const emit = defineEmits<{ update: [body: PdfParagraphContent | PdfListContent] }>()
const fieldsId = useId()
const activeId = ref('')
const editor = ref<{ nativeElement?: HTMLElement }>()
const records = computed(() => props.body.kind === 'paragraph' ? props.body.blocks : props.body.items)
const recordIndex = computed(() => Math.max(0, records.value.findIndex(record => record.id === activeId.value)))
const selected = computed(() => records.value[recordIndex.value])
const recordName = computed(() => props.body.kind === 'paragraph' ? '段落' : '列表项')
const recordOptions = computed(() => records.value.map((record, index) => ({
  value: record.id,
  label: recordName.value + ' ' + (index + 1) + (record.text.trim() ? ' · ' + record.text.trim().slice(0, 18) : ''),
})))
const list = computed(() => props.body.kind === 'list' ? props.body : undefined)
const levelLimits = computed(() => list.value && selected.value ? pdfListItemLevelRange(list.value.items, recordIndex.value) : { min: 0, max: 0 })
const alignments = [{ value: 'left', label: '居左' }, { value: 'center', label: '居中' }, { value: 'right', label: '居右' }, { value: 'justify', label: '两端对齐' }]
const presetPreview = ['●', '○', '▪', '◆', '✓', '➜', '1.', '1)', '1.1.', 'a.', '1. a.', '01.']
const presets = PDF_LIST_PRESETS.map((value, index) => ({ value, label: presetPreview[index] }))
const spacingFields = [
  { key: 'lineHeight', label: '行距', min: .001 },
  { key: 'indent', label: '左缩进', min: 0 },
  { key: 'firstLineIndent', label: '首行缩进', min: 0 },
  { key: 'rightIndent', label: '右缩进', min: 0 },
  { key: 'spacingBefore', label: '段前间距', min: 0 },
  { key: 'spacingAfter', label: '段后间距', min: 0 },
] as const

function select(value: unknown): void {
  if (!props.composing && typeof value === 'string') activeId.value = value
}

function add(): void {
  if (props.composing || records.value.length >= MAX_PDF_PARAGRAPH_BLOCKS) return
  const body = props.body, index = recordIndex.value
  const item = { id: nextPdfRecordId(body.kind === 'paragraph' ? 'paragraph' : 'item', records.value), text: '' }
  if (body.kind === 'paragraph') emit('update', { ...body, blocks: insertPdfRecord(body.blocks, selected.value ? index + 1 : 0, item) })
  else {
    const after = selected.value ? pdfListSubtreeEnd(body.items, index) : 0
    emit('update', { ...body, items: insertPdfRecord(body.items, after, { ...item, level: body.items[index]?.level ?? 0 }) })
  }
  activeId.value = item.id
  void nextTick(() => editor.value?.nativeElement?.focus())
}

function remove(): void {
  const record = selected.value
  if (!record || props.composing) return
  const body = props.body
  const updated = body.kind === 'paragraph'
    ? { ...body, blocks: updatePdfRecord(body.blocks, record.id, () => undefined) }
    : { ...body, items: removePdfListItem(body.items, record.id) }
  const remaining = updated.kind === 'paragraph' ? updated.blocks : updated.items
  activeId.value = remaining[Math.min(recordIndex.value, remaining.length - 1)]?.id ?? ''
  emit('update', updated)
}

function canMove(step: -1 | 1): boolean {
  if (!selected.value || props.composing) return false
  if (list.value) return pdfListSibling(list.value.items, recordIndex.value, step) !== undefined
  const index = recordIndex.value + step
  return index >= 0 && index < records.value.length
}

function move(step: -1 | 1): void {
  const body = props.body, record = selected.value
  if (!record || !canMove(step)) return
  activeId.value = record.id
  if (body.kind === 'paragraph') emit('update', { ...body, blocks: movePdfRecord(body.blocks, record.id, recordIndex.value + step) })
  else emit('update', { ...body, items: movePdfListItem(body.items, record.id, step) })
}

function updateRecord(change: Partial<Omit<PdfParagraphBlock, 'id'>>): void {
  const body = props.body, record = selected.value
  if (!record) return
  if (body.kind === 'paragraph') emit('update', { ...body, blocks: updatePdfRecord(body.blocks, record.id, value => ({ ...value, ...change })) })
  else emit('update', { ...body, items: updatePdfRecord(body.items, record.id, value => ({ ...value, ...change })) })
}

function updateStyle(change: Partial<PdfParagraphStyle>): void { updateRecord({ style: { ...selected.value?.style, ...change } }) }
function updateTextStyle(change: Partial<PdfBlockTextStyle>): void { updateRecord({ textStyle: { ...selected.value?.textStyle, ...change } }) }

function updatePreset(value: unknown): void {
  if (props.body.kind !== 'list' || typeof value !== 'string' || !PDF_LIST_PRESETS.includes(value as PdfListPreset)) return
  const preset = value as PdfListPreset, listKind = preset.startsWith('ordered') ? 'ordered' : 'unordered'
  emit('update', { ...props.body, preset, listKind, startNumber: listKind === 'ordered' ? props.body.startNumber : 1 })
}

function updateLevel(value: unknown): void {
  if (props.body.kind === 'list' && selected.value && typeof value === 'number'
    && Number.isInteger(value) && value >= levelLimits.value.min && value <= levelLimits.value.max) {
    emit('update', { ...props.body, items: setPdfListItemLevel(props.body.items, selected.value.id, value) })
  }
}

function updateStart(value: unknown): void {
  if (props.body.kind === 'list' && props.body.listKind === 'ordered' && typeof value === 'number'
    && Number.isInteger(value) && value >= 1 && value <= 1_000_000) emit('update', { ...props.body, startNumber: value })
}
</script>

<template>
  <template v-if="list">
    <div class="pdf-structured-field-grid">
      <FormItem label="列表样式" :html-for="fieldsId + '-preset'">
        <Select :id="fieldsId + '-preset'" :value="list.preset" :options="presets" :virtual="false" size="small" @update:value="updatePreset" />
      </FormItem>
      <FormItem v-if="list.listKind === 'ordered'" label="起始编号">
        <InputNumber :value="list.startNumber" :min="1" :max="1000000" :precision="0" size="small" aria-label="起始编号" @update:value="updateStart" />
      </FormItem>
    </div>
  </template>
  <FormItem v-if="selected" :label="recordName" :html-for="fieldsId + '-record'">
    <Select :id="fieldsId + '-record'" :value="selected.id" :options="recordOptions" :virtual="recordOptions.length > 80" :disabled="composing" size="small" @update:value="select" />
  </FormItem>
  <div class="pdf-structured-record-actions">
    <Button size="small" :disabled="composing || records.length >= MAX_PDF_PARAGRAPH_BLOCKS" @click="add"><template #icon><Plus :size="14" /></template>添加{{ recordName }}</Button>
    <Button size="small" type="text" :disabled="!canMove(-1)" :aria-label="'上移' + recordName" @click="move(-1)"><template #icon><ArrowUp :size="14" /></template></Button>
    <Button size="small" type="text" :disabled="!canMove(1)" :aria-label="'下移' + recordName" @click="move(1)"><template #icon><ArrowDown :size="14" /></template></Button>
    <Button size="small" type="text" danger :disabled="!selected || composing" :aria-label="'删除' + recordName" @click="remove"><template #icon><Trash2 :size="14" /></template></Button>
  </div>
  <template v-if="selected">
    <FormItem v-if="list" label="列表层级">
      <InputNumber :value="list.items[recordIndex]?.level" :min="levelLimits.min" :max="levelLimits.max" :precision="0" size="small" aria-label="列表层级" @update:value="updateLevel" />
    </FormItem>
    <FormItem :label="recordName + '文字'" :html-for="fieldsId + '-text'">
      <Input.TextArea :id="fieldsId + '-text'" :key="selected.id" ref="editor" :value="selected.text" :rows="4" :maxlength="65536"
        :change-on-composing="false" :aria-label="recordName + '文字'" @update:value="text => updateRecord({ text })" />
    </FormItem>
    <Collapse :items="[{ key: 'style', label: recordName + '格式' }]" ghost size="small">
      <template #contentRender>
        <FormItem label="对齐" :html-for="fieldsId + '-align'">
          <Select :id="fieldsId + '-align'" :value="selected.style?.align" :options="alignments" :virtual="false" allow-clear placeholder="继承对象" size="small"
            @update:value="align => updateStyle({ align: align as PdfBlockAlignment | undefined })" />
        </FormItem>
        <div class="pdf-structured-field-grid">
          <FormItem v-for="field in spacingFields" :key="field.key" :label="field.label">
            <InputNumber :value="selected.style?.[field.key]" :min="field.min" :max="14400" suffix="pt" size="small" :aria-label="field.label"
              @update:value="value => updateStyle({ [field.key]: typeof value === 'number' ? value : undefined })" />
          </FormItem>
        </div>
        <FormItem label="字体" :html-for="fieldsId + '-font'">
          <Input :id="fieldsId + '-font'" :value="selected.textStyle?.fontFamily" allow-clear placeholder="继承对象" :maxlength="1024" size="small"
            @update:value="fontFamily => updateTextStyle({ fontFamily: fontFamily.trim() ? fontFamily : undefined })" />
        </FormItem>
        <div class="pdf-structured-field-grid">
          <FormItem label="字号">
            <InputNumber :value="selected.textStyle?.fontSize" :min="1" :max="288" suffix="pt" size="small" aria-label="局部字号"
              @update:value="value => updateTextStyle({ fontSize: typeof value === 'number' ? value : undefined })" />
          </FormItem>
          <FormItem label="文字颜色">
            <ColorPicker :value="selected.textStyle?.fill ? annotationHex(pdfStructuredRgb(selected.textStyle.fill)) : undefined" value-format="hex" disabled-alpha allow-clear size="small" aria-label="局部文字颜色"
              @update:value="value => updateTextStyle({ fill: typeof value === 'string' && value ? value : undefined })"
              @clear="updateTextStyle({ fill: undefined })" />
          </FormItem>
        </div>
        <div class="pdf-structured-record-actions">
          <Checkbox :checked="selected.textStyle?.bold ?? bold" @update:checked="value => updateTextStyle({ bold: value })">粗体</Checkbox>
          <Checkbox :checked="selected.textStyle?.italic ?? italic" @update:checked="value => updateTextStyle({ italic: value })">斜体</Checkbox>
          <Checkbox :checked="selected.textStyle?.underline ?? false" @update:checked="value => updateTextStyle({ underline: value })">下划线</Checkbox>
          <Checkbox :checked="selected.textStyle?.strikeout ?? false" @update:checked="value => updateTextStyle({ strikeout: value })">删除线</Checkbox>
        </div>
        <Button size="small" type="text" :disabled="!selected.style && !selected.textStyle" @click="updateRecord({ style: undefined, textStyle: undefined })">清除局部格式</Button>
      </template>
    </Collapse>
  </template>
</template>

<style scoped>
.pdf-structured-field-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 5px; }
.pdf-structured-record-actions { display: flex; flex-wrap: wrap; gap: 4px; margin-block-end: 9px; align-items: center; }
</style>
