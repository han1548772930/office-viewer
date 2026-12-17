<script setup lang="ts">
import { PdfObjectKind } from '../../features/pdf/pdf-kinds.ts'
import { computed, nextTick, ref, useId, watch } from 'vue'
import { AutoComplete, Button, Checkbox, Collapse, ColorPicker, FormItem, Input, InputNumber, Select } from 'antdv-next'
import { ArrowDown, ArrowUp, Plus, Trash2 } from 'lucide-vue-next'
import { MAX_PDF_PARAGRAPH_BLOCKS, PDF_LIST_PRESETS, nextPdfRecordId, pdfStructuredRgb,
  type PdfBlockAlignment, type PdfBlockTextStyle, type PdfListContent, type PdfListPreset, type PdfParagraphBlock,
  type PdfParagraphContent, type PdfParagraphStyle } from '../../features/pdf/pdf-structured-content.ts'
import { deletePdfListItemBoundary, deletePdfTextRecordBoundary, enterPdfListItem, insertPdfRecord, movePdfListItem, movePdfRecord, pdfListItemLevelRange, pdfListSibling, pdfListSubtreeEnd,
  pdfTextRecordStyleAt, removePdfListItem, setPdfListItemLevel, setPdfListItemParagraph, setPdfTextRecordRangeStyle,
  setPdfTextRecordStyle, splitPdfTextRecord, updatePdfRecord, updatePdfTextRecord } from '../../features/pdf/pdf-structured-records.ts'
import { annotationHex } from './pdf-annotation-tools.ts'
import PdfTextSpacingFields from './PdfTextSpacingFields.vue'
import PdfFontSizeField from './PdfFontSizeField.vue'
import PdfParagraphSpacingFields from './PdfParagraphSpacingFields.vue'
import { pdfFontFamilyOptions } from '../../features/pdf/pdf-font-controls.ts'
import type { OfficeFontList } from '../../platform/ribbon/ribbon-fonts.ts'

const props = defineProps<{
  body: PdfParagraphContent | PdfListContent
  composing: boolean
  editable: boolean
  bold: boolean
  italic: boolean
  fontName?: string
  fontSize?: number | null
  fontList?: OfficeFontList
  horizontalScale?: number | null
  charSpacing?: number | null
}>()
const emit = defineEmits<{ update: [body: PdfParagraphContent | PdfListContent]; reject: [reason: string] }>()
const fieldsId = useId()
const activeId = ref('')
const editor = ref<{ nativeElement?: HTMLElement }>()
const records = computed(() => props.body.kind === PdfObjectKind.PARAGRAPH ? props.body.blocks : props.body.items)
const recordIndex = computed(() => Math.max(0, records.value.findIndex(record => record.id === activeId.value)))
const selected = computed(() => records.value[recordIndex.value])
const textSelection = ref<{ id: string; start: number; end: number }>()
watch(() => selected.value?.id, () => { textSelection.value = undefined })
watch(() => selected.value?.text, () => { textSelection.value = undefined })
const selectedTextRange = computed(() => {
  const selection = textSelection.value, record = selected.value
  if (!record || selection?.id !== record.id || selection.end > record.text.length) return undefined
  try {
    pdfTextRecordStyleAt(record, selection.start)
    pdfTextRecordStyleAt(record, selection.end)
    return selection
  } catch { return undefined }
})
const activeTextStyle = computed(() => selected.value
  ? pdfTextRecordStyleAt(selected.value, selectedTextRange.value?.start ?? 0) : undefined)
const fontOptions = computed(() => pdfFontFamilyOptions(activeTextStyle.value?.fontFamily ?? props.fontName, props.fontList))
const plainParagraph = computed(() => props.body.kind === PdfObjectKind.PARAGRAPH || !!props.body.items[recordIndex.value]?.paragraph)
const recordName = computed(() => plainParagraph.value ? '段落' : '列表项')
const recordOptions = computed(() => records.value.map((record, index) => ({
  value: record.id,
  label: (props.body.kind === PdfObjectKind.PARAGRAPH || props.body.items[index]?.paragraph ? '段落' : '列表项')
    + ' ' + (index + 1) + (record.text.trim() ? ' · ' + record.text.trim().slice(0, 18) : ''),
})))
const list = computed(() => props.body.kind === PdfObjectKind.LIST ? props.body : undefined)
const levelLimits = computed(() => list.value && selected.value ? pdfListItemLevelRange(list.value.items, recordIndex.value) : { min: 0, max: 0 })
const alignments = [{ value: 'left', label: '居左' }, { value: 'center', label: '居中' }, { value: 'right', label: '居右' }, { value: 'justify', label: '两端对齐' }]
const presetPreview = ['●', '○', '▪', '◆', '✓', '➜', '1.', '1)', '1.1.', 'a.', '1. a.', '01.']
const presets = PDF_LIST_PRESETS.map((value, index) => ({ value, label: presetPreview[index] }))
const paragraphFontSize = computed(() => selected.value?.textRuns?.length
  ? selected.value.textRuns[0]?.textStyle?.fontSize ?? props.fontSize ?? 12
  : selected.value?.textStyle?.fontSize ?? props.fontSize ?? 12)

function select(value: unknown): void {
  if (!props.composing && typeof value === 'string') activeId.value = value
}

function add(): void {
  if (props.composing || !props.editable || records.value.length >= MAX_PDF_PARAGRAPH_BLOCKS) return
  const body = props.body, index = recordIndex.value
  const item = { id: nextPdfRecordId(body.kind === PdfObjectKind.PARAGRAPH ? 'paragraph' : 'item', records.value), text: '',
    style: selected.value?.style, textStyle: selected.value?.textStyle }
  if (body.kind === PdfObjectKind.PARAGRAPH) emit('update', { ...body, blocks: insertPdfRecord(body.blocks, selected.value ? index + 1 : 0, item) })
  else {
    const after = selected.value ? pdfListSubtreeEnd(body.items, index) : 0
    emit('update', { ...body, items: insertPdfRecord(body.items, after, { ...item, level: body.items[index]?.level ?? 0,
      ...(body.items[index]?.paragraph ? { paragraph: true } : {}) }) })
  }
  activeId.value = item.id
  void nextTick(() => {
    if (activeId.value === item.id && selected.value?.id === item.id && !props.composing && props.editable) editor.value?.nativeElement?.focus()
  })
}

function recordKeydown(event: KeyboardEvent): void {
  if (event.ctrlKey || event.altKey || event.metaKey || event.isComposing || event.keyCode === 229
    || props.composing || !props.editable || !selected.value) return
  const target = event.target
  if (!(target instanceof HTMLTextAreaElement)) return
  const body = props.body
  if (!event.shiftKey && (event.key === 'Backspace' || event.key === 'Delete')
    && target.selectionStart === target.selectionEnd
    && target.selectionStart === (event.key === 'Backspace' ? 0 : selected.value.text.length)) {
    event.preventDefault()
    event.stopPropagation()
    try {
      const direction = event.key === 'Backspace' ? 'backward' : 'forward'
      if (body.kind === PdfObjectKind.PARAGRAPH) {
        const next = deletePdfTextRecordBoundary(body.blocks, selected.value.id, direction, target.selectionStart)
        if (!next) return
        emit('update', { ...body, blocks: next.records })
        restoreRecordCaret(next.id, next.offset)
      } else {
        const next = deletePdfListItemBoundary(body.items, selected.value.id, direction, target.selectionStart)
        if (!next) return
        emit('update', { ...body, items: next.records })
        restoreRecordCaret(next.id, next.offset)
      }
    } catch {
      emit('reject', '无法合并段落，请检查文字长度、格式数量和列表层级。')
    }
    return
  }
  if (event.key === 'Tab' && body.kind === PdfObjectKind.LIST && !plainParagraph.value && target.selectionStart === 0 && recordIndex.value > 0) {
    event.preventDefault()
    event.stopPropagation()
    const level = body.items[recordIndex.value]!.level + (event.shiftKey ? -1 : 1)
    updateLevel(level)
    return
  }
  if (event.key !== 'Enter' || event.shiftKey) return
  event.preventDefault()
  event.stopPropagation()
  try {
    const { selectionStart, selectionEnd } = target
    let nextId: string
    if (body.kind === PdfObjectKind.PARAGRAPH) {
      const next = splitPdfTextRecord(body.blocks, selected.value.id, selectionStart, selectionEnd)
      emit('update', { ...body, blocks: next.records })
      nextId = next.id
    } else {
      const next = enterPdfListItem(body.items, selected.value.id, selectionStart, selectionEnd)
      emit('update', { ...body, items: next.records })
      nextId = next.id
    }
    restoreRecordCaret(nextId, 0)
  } catch {
    emit('reject', '无法继续分段，请检查内容长度和段落数量。')
  }
}

function restoreRecordCaret(id: string, offset: number): void {
  activeId.value = id
  void nextTick(() => {
    if (activeId.value !== id || selected.value?.id !== id || props.composing || !props.editable) return
    const input = editor.value?.nativeElement
    input?.focus()
    if (input instanceof HTMLTextAreaElement) input.setSelectionRange(offset, offset)
  })
}

function remove(): void {
  const record = selected.value
  if (!record || props.composing || !props.editable) return
  const body = props.body
  const updated = body.kind === PdfObjectKind.PARAGRAPH
    ? { ...body, blocks: updatePdfRecord(body.blocks, record.id, () => undefined) }
    : { ...body, items: removePdfListItem(body.items, record.id) }
  const remaining = updated.kind === PdfObjectKind.PARAGRAPH ? updated.blocks : updated.items
  activeId.value = remaining[Math.min(recordIndex.value, remaining.length - 1)]?.id ?? ''
  emit('update', updated)
}

function canMove(step: -1 | 1): boolean {
  if (!selected.value || props.composing || !props.editable) return false
  if (list.value) return pdfListSibling(list.value.items, recordIndex.value, step) !== undefined
  const index = recordIndex.value + step
  return index >= 0 && index < records.value.length
}

function move(step: -1 | 1): void {
  const body = props.body, record = selected.value
  if (!record || !canMove(step)) return
  activeId.value = record.id
  if (body.kind === PdfObjectKind.PARAGRAPH) emit('update', { ...body, blocks: movePdfRecord(body.blocks, record.id, recordIndex.value + step) })
  else emit('update', { ...body, items: movePdfListItem(body.items, record.id, step) })
}

function updateRecord(change: Partial<Omit<PdfParagraphBlock, 'id'>>): void {
  const body = props.body, record = selected.value
  if (!record || !props.editable || props.composing) return
  if (body.kind === PdfObjectKind.PARAGRAPH) emit('update', { ...body, blocks: updatePdfRecord(body.blocks, record.id, value => ({ ...value, ...change })) })
  else emit('update', { ...body, items: updatePdfRecord(body.items, record.id, value => ({ ...value, ...change })) })
}

function updateStyle(change: Partial<PdfParagraphStyle>): void { updateRecord({ style: { ...selected.value?.style, ...change } }) }
function captureTextSelection(event: Event): void {
  if (props.composing || !selected.value || !(event.target instanceof HTMLTextAreaElement)) return
  const start = event.target.selectionStart, end = event.target.selectionEnd
  try {
    pdfTextRecordStyleAt(selected.value, start)
    pdfTextRecordStyleAt(selected.value, end)
    textSelection.value = { id: selected.value.id, start, end }
  } catch { textSelection.value = undefined }
}
function updateText(text: string): void {
  if (!selected.value || !props.editable) return
  textSelection.value = undefined
  try {
    const next = updatePdfTextRecord(selected.value, text)
    updateRecord({ text: next.text, textStyle: next.textStyle, textRuns: next.textRuns })
  } catch { emit('reject', '无法更新文字，请检查文字长度和格式范围。') }
}
function updateTextStyle(change: Partial<PdfBlockTextStyle>): void {
  if (!selected.value || !props.editable || props.composing) return
  try {
    const range = selectedTextRange.value
    const next = range && range.start < range.end
      ? setPdfTextRecordRangeStyle(selected.value, range.start, range.end, change)
      : setPdfTextRecordStyle(selected.value, change)
    updateRecord({ textStyle: next.textStyle, textRuns: next.textRuns })
  } catch { emit('reject', '无法更新文字格式，请重新选择完整文字。') }
}

function updatePreset(value: unknown): void {
  if (!props.editable || props.composing || props.body.kind !== PdfObjectKind.LIST || typeof value !== 'string' || !PDF_LIST_PRESETS.includes(value as PdfListPreset)) return
  const preset = value as PdfListPreset, listKind = preset.startsWith('ordered') ? 'ordered' : 'unordered'
  emit('update', { ...props.body, preset, listKind, startNumber: listKind === 'ordered' ? props.body.startNumber : 1 })
}

function updateLevel(value: unknown): void {
  if (props.editable && !props.composing && props.body.kind === PdfObjectKind.LIST && selected.value && typeof value === 'number'
    && Number.isInteger(value) && value >= levelLimits.value.min && value <= levelLimits.value.max) {
    emit('update', { ...props.body, items: setPdfListItemLevel(props.body.items, selected.value.id, value) })
  }
}

function updateParagraph(value: boolean): void {
  if (!props.editable || props.composing || props.body.kind !== PdfObjectKind.LIST || !selected.value
    || props.body.items[recordIndex.value]?.level !== 0) return
  emit('update', { ...props.body, items: setPdfListItemParagraph(props.body.items, selected.value.id, value) })
}

function updateStart(value: unknown): void {
  if (props.editable && !props.composing && props.body.kind === PdfObjectKind.LIST && props.body.listKind === 'ordered' && typeof value === 'number'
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
    <FormItem v-if="list" label="段落类型">
      <Checkbox :checked="plainParagraph" :disabled="composing || !editable || list.items[recordIndex]?.level !== 0"
        @update:checked="updateParagraph">普通段落</Checkbox>
    </FormItem>
    <FormItem v-if="list && !plainParagraph" label="列表层级">
      <InputNumber :value="list.items[recordIndex]?.level" :min="levelLimits.min" :max="levelLimits.max" :precision="0" size="small" aria-label="列表层级" @update:value="updateLevel" />
    </FormItem>
    <FormItem :label="recordName + '文字'" :html-for="fieldsId + '-text'">
      <Input.TextArea :id="fieldsId + '-text'" :key="selected.id" ref="editor" :value="selected.text" :rows="4" :maxlength="65536"
        :change-on-composing="false" :aria-label="recordName + '文字'" @update:value="value => updateText(String(value ?? ''))" @keydown="recordKeydown"
        @select="captureTextSelection" @keyup="captureTextSelection" @mouseup="captureTextSelection" />
    </FormItem>
    <Collapse :items="[{ key: 'style', label: recordName + '格式' }]" ghost size="small">
      <template #contentRender>
        <FormItem label="对齐" :html-for="fieldsId + '-align'">
          <Select :id="fieldsId + '-align'" :value="selected.style?.align" :options="alignments" :virtual="false" allow-clear placeholder="继承对象" size="small"
            @update:value="align => updateStyle({ align: align as PdfBlockAlignment | undefined })" />
        </FormItem>
        <PdfParagraphSpacingFields :paragraph-style="selected.style" :font-size="paragraphFontSize" :disabled="composing || !editable"
          @update="updateStyle" @reject="reason => emit('reject', reason)" />
        <FormItem label="字体" :html-for="fieldsId + '-font'">
          <AutoComplete :id="fieldsId + '-font'" :value="activeTextStyle?.fontFamily" :options="fontOptions" allow-clear placeholder="继承对象" size="small"
            :disabled="composing || !editable"
            @update:value="fontFamily => updateTextStyle({ fontFamily: typeof fontFamily === 'string' && fontFamily.trim() ? fontFamily : undefined })">
            <template #optionRender="{ option }"><span :style="option.data.preview">{{ option.data.label }}</span></template>
          </AutoComplete>
        </FormItem>
        <FormItem label="字号">
          <PdfFontSizeField :value="activeTextStyle?.fontSize" :inherited="fontSize" label="局部字号" :disabled="composing || !editable"
            @update:value="value => updateTextStyle({ fontSize: typeof value === 'number' ? value : undefined })" />
        </FormItem>
        <FormItem label="文字颜色">
          <ColorPicker :value="activeTextStyle?.fill ? annotationHex(pdfStructuredRgb(activeTextStyle.fill)) : undefined" value-format="hex" disabled-alpha allow-clear size="small" aria-label="局部文字颜色"
            @update:value="value => updateTextStyle({ fill: typeof value === 'string' && value ? value : undefined })"
            @clear="updateTextStyle({ fill: undefined })" />
        </FormItem>
        <PdfTextSpacingFields :horizontal-scale="activeTextStyle?.horizontalScale ?? horizontalScale ?? 100" :char-spacing="activeTextStyle?.charSpacing ?? charSpacing ?? 0"
          :disabled="composing || !editable" label-prefix="局部" @update:horizontal-scale="value => updateTextStyle({ horizontalScale: value ?? undefined })"
          @update:char-spacing="value => updateTextStyle({ charSpacing: value ?? undefined })" />
        <div class="pdf-structured-record-actions">
          <Checkbox :checked="activeTextStyle?.bold ?? bold" :disabled="composing" @update:checked="value => updateTextStyle({ bold: value })">粗体</Checkbox>
          <Checkbox :checked="activeTextStyle?.italic ?? italic" :disabled="composing" @update:checked="value => updateTextStyle({ italic: value })">斜体</Checkbox>
          <Checkbox :checked="activeTextStyle?.underline ?? false" :disabled="composing" @update:checked="value => updateTextStyle({ underline: value })">下划线</Checkbox>
          <Checkbox :checked="activeTextStyle?.strikeout ?? false" :disabled="composing" @update:checked="value => updateTextStyle({ strikeout: value })">删除线</Checkbox>
        </div>
        <span v-if="selectedTextRange && selectedTextRange.start < selectedTextRange.end">文字格式应用到当前选中的文字。</span>
        <Button size="small" type="text" :disabled="composing || (!selected.style && !selected.textStyle && !selected.textRuns)" @click="updateRecord({ style: undefined, textStyle: undefined, textRuns: undefined })">清除局部格式</Button>
      </template>
    </Collapse>
  </template>
</template>

<style scoped>
.pdf-structured-field-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 5px; }
.pdf-structured-record-actions { display: flex; flex-wrap: wrap; gap: 4px; margin-block-end: 9px; align-items: center; }
</style>
