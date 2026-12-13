<script setup lang="ts">
import { computed, nextTick, ref, useId, watch } from 'vue'
import { AutoComplete, Button, Checkbox, Collapse, ColorPicker, FormItem, Input, InputNumber, Select } from 'antdv-next'
import { patchPdfCellStyle } from '../../features/pdf/pdf-table-formatting.ts'
import { MAX_PDF_TABLE_CELLS, PDF_TABLE_THEMES, normalizePdfTableTheme, pdfStructuredRgb,
  type PdfBlockAlignment, type PdfTableCellStyle, type PdfTableContent, type PdfTextFill } from '../../features/pdf/pdf-structured-content.ts'
import { updatePdfRecord } from '../../features/pdf/pdf-structured-records.ts'
import { changePdfTableAxis, mergePdfTableCells, navigatePdfTableCell, pdfTableAxisSize, pdfTableRangeAtCell, setPdfTableAxisSize, splitPdfTableCell,
  type PdfTableCellPosition } from '../../features/pdf/pdf-table-structure.ts'
import { annotationHex } from './pdf-annotation-tools.ts'
import PdfTableThemeGallery from './PdfTableThemeGallery.vue'
import PdfTextSpacingFields from './PdfTextSpacingFields.vue'
import PdfFontSizeField from './PdfFontSizeField.vue'
import { pdfFontFamilyOptions } from '../../features/pdf/pdf-font-controls.ts'
import type { OfficeFontList } from '../../platform/ribbon/ribbon-fonts.ts'
import { DEFAULT_PDF_TABLE_STYLE_ID, DEFAULT_PDF_TABLE_STYLE_OPTIONS, buildDefaultPdfTableThemes, resolvePdfTableThemePalette } from '../../features/pdf/pdf-table-theme.ts'
import type { PdfTableTheme } from '../../features/pdf/pdf-structured-content.ts'
import { useWorkbenchThemeColorTokens } from '../../platform/workbench-theme-colors.ts'

type Axis = 'row' | 'column'
type Edge = 'top' | 'right' | 'bottom' | 'left'
const props = defineProps<{
  body: PdfTableContent
  savedBody: PdfTableContent
  selection?: PdfTableCellPosition
  width: number | null
  height: number | null
  composing: boolean
  editable: boolean
  fontName: string
  fontSize: number | null
  fontList?: OfficeFontList
  bold: boolean
  italic: boolean
  horizontalScale?: number | null
  charSpacing?: number | null
}>()
const emit = defineEmits<{
  update: [body: PdfTableContent]
  resize: [body: PdfTableContent, axis: Axis, extent: number]
  select: [id: string]
  reject: [reason: string]
  requestDeleteTable: [axis: Axis]
}>()
const fieldsId = useId()
const themeColors = useWorkbenchThemeColorTokens()
const defaultTheme = computed<PdfTableTheme>(() => ({ styleId: DEFAULT_PDF_TABLE_STYLE_ID, options: { ...DEFAULT_PDF_TABLE_STYLE_OPTIONS },
  ...(themeColors.value ? { snapshot: buildDefaultPdfTableThemes(resolvePdfTableThemePalette(path => themeColors.value?.[path]))[DEFAULT_PDF_TABLE_STYLE_ID] } : {}) }))
const hasDefaultTheme = computed(() => JSON.stringify(normalizePdfTableTheme(props.body.theme ?? {})) === JSON.stringify(normalizePdfTableTheme(defaultTheme.value)))
const activeId = ref('')
const editor = ref<{ nativeElement?: HTMLElement }>()
const anchor = computed(() => {
  const table = props.body, index = Math.max(0, table.cells.findIndex(cell => cell.id === activeId.value))
  return pdfTableRangeAtCell(table, { row: Math.floor(index / table.columnCount), column: index % table.columnCount })
})
const selected = computed(() => props.body.cells[anchor.value.top * props.body.columnCount + anchor.value.left]!)
const fontOptions = computed(() => pdfFontFamilyOptions(selected.value.style?.fontFamily ?? props.body.defaultCellStyle?.fontFamily ?? props.fontName, props.fontList))
const externalId = computed(() => {
  const table = props.savedBody, cell = props.selection
  return cell && table.cells[cell.row * table.columnCount + cell.column]?.id
})
let pendingExternalId: string | undefined
watch(externalId, id => {
  if (props.composing) { pendingExternalId = id; return }
  pendingExternalId = undefined
  if (id && props.body.cells.some(cell => cell.id === id)) activeId.value = id
}, { immediate: true })
watch(() => props.composing, composing => {
  if (composing || !pendingExternalId) return
  const id = pendingExternalId
  pendingExternalId = undefined
  void nextTick(() => {
    if (!props.composing && externalId.value === id && props.body.cells.some(cell => cell.id === id)) activeId.value = id
  })
})
defineExpose({ selectedId: () => selected.value.id })

const tailRow = ref<number | null>(null), tailColumn = ref<number | null>(null)
watch([() => selected.value.id, () => props.body.rowCount, () => props.body.columnCount], () => { tailRow.value = tailColumn.value = null })
const merged = computed(() => anchor.value.top !== anchor.value.bottom || anchor.value.left !== anchor.value.right)
const tail = computed(() => ({ row: (tailRow.value ?? anchor.value.top + 1) - 1, column: (tailColumn.value ?? anchor.value.left + 1) - 1 }))
const hasMergeRange = computed(() => tail.value.row !== anchor.value.top || tail.value.column !== anchor.value.left)
const rowExtent = computed(() => props.height === null ? null : pdfTableAxisSize(props.body.rowSizes, anchor.value.top, props.height))
const columnExtent = computed(() => props.width === null ? null : pdfTableAxisSize(props.body.columnSizes, anchor.value.left, props.width))
const themes = PDF_TABLE_THEMES.map((value, index) => ({ value, label: ['无强调', '浅色', '中等', '深色'][index] }))
const horizontal = [{ value: 'left', label: '居左' }, { value: 'center', label: '居中' }, { value: 'right', label: '居右' }, { value: 'justify', label: '两端对齐' }]
const vertical = [{ value: 'top', label: '顶部' }, { value: 'middle', label: '居中' }, { value: 'bottom', label: '底部' }]
const edges = [{ value: 'top', label: '上' }, { value: 'right', label: '右' }, { value: 'bottom', label: '下' }, { value: 'left', label: '左' }] as const
const edge = ref<Edge>('top')
const defaultPadding = { top: 3, right: 3, bottom: 3, left: 3 }
const border = computed(() => selected.value.style?.borders?.[edge.value])
const cellFill = computed(() => {
  const fill = selected.value.style?.fill
  return typeof fill === 'object' && 'color' in fill ? fill.color : fill
})

function colorHex(color?: PdfTextFill): string | undefined { return color ? annotationHex(pdfStructuredRgb(color)) : undefined }
function colorValue(value: unknown): string | undefined { return typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value) ? value : undefined }
function select(row: number, column: number, table = props.body): void {
  if (props.composing || !Number.isInteger(row) || !Number.isInteger(column) || row < 0 || column < 0 || row >= table.rowCount || column >= table.columnCount) return
  const range = pdfTableRangeAtCell(table, { row, column })
  activeId.value = table.cells[range.top * table.columnCount + range.left]!.id
  emit('select', activeId.value)
}

function selectAxis(axis: Axis, value: unknown): void {
  if (typeof value !== 'number') return
  select(axis === 'row' ? value - 1 : anchor.value.top, axis === 'column' ? value - 1 : anchor.value.left)
}

function selectAdjacent(event: KeyboardEvent): void {
  if (event.key !== 'Tab' || event.ctrlKey || event.altKey || event.metaKey || event.isComposing || event.keyCode === 229 || props.composing || !props.editable) return
  event.preventDefault()
  event.stopPropagation()
  try {
    const { top: row, left: column } = anchor.value
    const next = navigatePdfTableCell(props.body, { row, column }, event.shiftKey ? 'backward' : 'forward')
    if (next.table !== props.body) emit('update', next.table)
    select(next.cell.row, next.cell.column, next.table)
    const selectedId = activeId.value
    void nextTick(() => {
      if (activeId.value === selectedId && selected.value.id === selectedId && !props.composing && props.editable) editor.value?.nativeElement?.focus()
    })
  } catch {
    emit('reject', '表格不能继续添加行，请先减少表格单元格数量。')
  }
}

function setText(text: string): void {
  if (props.editable && text !== selected.value.text) emit('update', { ...props.body, cells: updatePdfRecord(props.body.cells, selected.value.id, cell => ({ ...cell, text })) })
}

function setStyle(style: PdfTableCellStyle | undefined): void {
  if (!props.editable || props.composing) return
  emit('update', { ...props.body, cells: updatePdfRecord(props.body.cells, selected.value.id, cell => ({ ...cell, style })) })
}
function updateStyle(change: Partial<PdfTableCellStyle>): void { setStyle(patchPdfCellStyle(selected.value.style, change)) }

function clearTextStyle(): void {
  const { fontFamily: _family, fontSize: _size, bold: _bold, italic: _italic,
    horizontalScale: _scale, charSpacing: _spacing, baseline: _baseline, textBackgroundColor: _background,
    underline: _underline, strikeout: _strikeout, ...style } = selected.value.style ?? {}
  setStyle(style)
}

function changeAxis(axis: Axis, action: 'insert' | 'remove', placement: 'before' | 'after' = 'after'): void {
  if (props.composing || !props.editable) return
  if (action === 'remove' && (axis === 'row' ? props.body.rowCount : props.body.columnCount) === 1) {
    emit('requestDeleteTable', axis)
    return
  }
  const { top, left, bottom, right } = anchor.value
  const after = action === 'insert' && placement === 'after'
  const index = axis === 'row' ? after ? bottom + 1 : top : after ? right + 1 : left
  const table = changePdfTableAxis(props.body, axis, index, action)
  emit('update', table)
  const row = axis === 'row' ? Math.min(index, table.rowCount - 1) : top
  const column = axis === 'column' ? Math.min(index, table.columnCount - 1) : left
  select(row, column, table)
}

function setTrackSize(axis: Axis, value: unknown): void {
  const extent = axis === 'row' ? props.height : props.width
  if (typeof value !== 'number' || value <= 0 || extent === null || extent <= 0 || props.composing || !props.editable) return
  const field = axis === 'row' ? 'rowSizes' : 'columnSizes'
  try {
    const next = setPdfTableAxisSize(props.body[field], axis === 'row' ? anchor.value.top : anchor.value.left, value, extent)
    emit('resize', { ...props.body, [field]: next.sizes }, axis, next.extent)
  } catch {
    emit('reject', '请输入有效的行高或列宽。')
  }
}

function merge(): void {
  if (props.composing || !props.editable || !hasMergeRange.value) return
  const { top, left, bottom, right } = anchor.value, { row, column } = tail.value
  try {
    const table = mergePdfTableCells(props.body, { top: Math.min(top, row), left: Math.min(left, column), bottom: Math.max(bottom, row), right: Math.max(right, column) })
    emit('update', table)
    select(top, left, table)
  } catch {
    emit('reject', '请完整选中相交的合并单元格。')
  }
}

function split(): void {
  if (props.composing || !props.editable || !merged.value) return
  const { top, left } = anchor.value
  emit('update', splitPdfTableCell(props.body, top, left))
}

function setTheme(value: unknown): void {
  if (props.editable && !props.composing && typeof value === 'string' && PDF_TABLE_THEMES.some(theme => theme === value)) {
    const { snapshot: _snapshot, ...theme } = props.body.theme ?? {}
    emit('update', { ...props.body, theme: { ...theme, styleId: value } })
  }
}

function setGalleryTheme(request: { tableTheme: PdfTableTheme }): void {
  if (props.editable && !props.composing) emit('update', { ...props.body, theme: request.tableTheme })
}

function clearTheme(): void {
  if (props.editable && !props.composing && !hasDefaultTheme.value) emit('update', { ...props.body, theme: defaultTheme.value })
}

function setPadding(side: Edge, value: unknown): void {
  if (typeof value === 'number') updateStyle({ padding: { ...(selected.value.style?.padding ?? defaultPadding), [side]: value } })
}

function setBorder(change: { color?: string; width?: number }): void {
  const next = { color: '#b0bacc', width: .6, ...border.value, ...change }
  updateStyle({ borders: { ...selected.value.style?.borders, [edge.value]: next } })
}
</script>

<template>
  <div class="pdf-cell-editor-grid">
    <FormItem label="表格行">
      <InputNumber :value="anchor.top + 1" :min="1" :max="body.rowCount" :precision="0" size="small" :disabled="composing" aria-label="表格行" @update:value="value => selectAxis('row', value)" />
    </FormItem>
    <FormItem label="表格列">
      <InputNumber :value="anchor.left + 1" :min="1" :max="body.columnCount" :precision="0" size="small" :disabled="composing" aria-label="表格列" @update:value="value => selectAxis('column', value)" />
    </FormItem>
  </div>
  <FormItem label="单元格文字" :html-for="fieldsId + '-text'">
    <Input.TextArea :id="fieldsId + '-text'" :key="selected.id" ref="editor" :value="selected.text" :rows="3" :maxlength="65536" size="small"
      :change-on-composing="false" aria-label="单元格文字" @update:value="value => setText(String(value ?? ''))" @keydown="selectAdjacent" />
  </FormItem>
  <Collapse :items="[{ key: 'grid', label: '表格结构' }, { key: 'theme', label: '表格样式' }, { key: 'cell', label: '单元格格式' }]" ghost size="small">
    <template #contentRender="{ item }">
      <template v-if="item.key === 'grid'">
        <div class="pdf-cell-editor-grid">
          <FormItem label="行高">
            <InputNumber :value="rowExtent" :min=".001" :max="14400" :precision="3" size="small" suffix="pt" aria-label="表格行高" @update:value="value => setTrackSize('row', value)" />
          </FormItem>
          <FormItem label="列宽">
            <InputNumber :value="columnExtent" :min=".001" :max="14400" :precision="3" size="small" suffix="pt" aria-label="表格列宽" @update:value="value => setTrackSize('column', value)" />
          </FormItem>
        </div>
        <div class="pdf-cell-editor-actions">
          <Button size="small" :disabled="composing || body.cells.length + body.columnCount > MAX_PDF_TABLE_CELLS" @click="changeAxis('row', 'insert', 'before')">在上方插入行</Button>
          <Button size="small" :disabled="composing || body.cells.length + body.columnCount > MAX_PDF_TABLE_CELLS" @click="changeAxis('row', 'insert')">在下方插入行</Button>
          <Button size="small" :disabled="composing || body.cells.length + body.rowCount > MAX_PDF_TABLE_CELLS" @click="changeAxis('column', 'insert', 'before')">在左侧插入列</Button>
          <Button size="small" :disabled="composing || body.cells.length + body.rowCount > MAX_PDF_TABLE_CELLS" @click="changeAxis('column', 'insert')">在右侧插入列</Button>
          <Button size="small" :disabled="composing" @click="changeAxis('row', 'remove')">删除行</Button>
          <Button size="small" :disabled="composing" @click="changeAxis('column', 'remove')">删除列</Button>
        </div>
        <div class="pdf-cell-editor-grid">
          <FormItem label="合并至行">
            <InputNumber :value="tailRow ?? anchor.top + 1" :min="1" :max="body.rowCount" :precision="0" size="small" aria-label="合并至行" @update:value="value => tailRow = typeof value === 'number' ? value : null" />
          </FormItem>
          <FormItem label="合并至列">
            <InputNumber :value="tailColumn ?? anchor.left + 1" :min="1" :max="body.columnCount" :precision="0" size="small" aria-label="合并至列" @update:value="value => tailColumn = typeof value === 'number' ? value : null" />
          </FormItem>
        </div>
        <div class="pdf-cell-editor-actions">
          <Button size="small" :disabled="composing || !hasMergeRange" @click="merge">合并单元格</Button>
          <Button size="small" :disabled="composing || !merged" @click="split">拆分单元格</Button>
        </div>
      </template>
      <template v-else-if="item.key === 'theme'">
        <PdfTableThemeGallery :table="body" :disabled="composing || !editable" @insert="setGalleryTheme" />
        <FormItem label="兼容主题" :html-for="fieldsId + '-theme'">
          <Select :id="fieldsId + '-theme'" :value="themes.some(entry => entry.value === body.theme?.styleId) ? body.theme?.styleId : undefined"
            :options="themes" :virtual="false" size="small" placeholder="保留旧文件的主题"
            :disabled="composing || !editable" @update:value="setTheme" />
        </FormItem>
        <div class="pdf-cell-editor-actions">
          <Button size="small" type="text" :disabled="composing || !editable || hasDefaultTheme" @click="clearTheme">恢复默认主题</Button>
        </div>
      </template>
      <template v-else>
        <FormItem label="单元格字体" :html-for="fieldsId + '-font'">
          <AutoComplete :id="fieldsId + '-font'" :value="selected.style?.fontFamily" :options="fontOptions" allow-clear :placeholder="'继承对象（' + (body.defaultCellStyle?.fontFamily ?? fontName) + '）'"
            size="small" :disabled="composing || !editable"
            @update:value="value => updateStyle({ fontFamily: typeof value === 'string' && value.trim() ? value : undefined })">
            <template #optionRender="{ option }"><span :style="option.data.preview">{{ option.data.label }}</span></template>
          </AutoComplete>
        </FormItem>
        <FormItem label="单元格字号">
          <PdfFontSizeField :value="selected.style?.fontSize" :inherited="body.defaultCellStyle?.fontSize ?? fontSize" label="单元格字号"
            :placeholder="'继承对象（' + (body.defaultCellStyle?.fontSize ?? fontSize) + '）'" :disabled="composing || !editable"
            @update:value="value => updateStyle({ fontSize: typeof value === 'number' ? value : undefined })" />
        </FormItem>
        <PdfTextSpacingFields :horizontal-scale="selected.style?.horizontalScale ?? body.defaultCellStyle?.horizontalScale ?? horizontalScale ?? 100"
          :char-spacing="selected.style?.charSpacing ?? body.defaultCellStyle?.charSpacing ?? charSpacing ?? 0" :disabled="composing || !editable" label-prefix="单元格"
          @update:horizontal-scale="value => updateStyle({ horizontalScale: value ?? undefined })" @update:char-spacing="value => updateStyle({ charSpacing: value ?? undefined })" />
        <div class="pdf-cell-editor-actions">
          <Checkbox :checked="selected.style?.bold ?? bold" :disabled="composing || !editable" aria-label="单元格粗体"
            @update:checked="value => updateStyle({ bold: value })">粗体</Checkbox>
          <Checkbox :checked="selected.style?.italic ?? italic" :disabled="composing || !editable" aria-label="单元格斜体"
            @update:checked="value => updateStyle({ italic: value })">斜体</Checkbox>
          <Checkbox :checked="selected.style?.underline ?? false" :disabled="composing || !editable" aria-label="单元格下划线"
            @update:checked="value => updateStyle({ underline: value })">下划线</Checkbox>
          <Checkbox :checked="selected.style?.strikeout ?? false" :disabled="composing || !editable" aria-label="单元格删除线"
            @update:checked="value => updateStyle({ strikeout: value })">删除线</Checkbox>
          <Button size="small" type="text" :disabled="composing || !editable" @click="clearTextStyle">恢复对象字体</Button>
        </div>
        <div class="pdf-cell-editor-grid">
          <FormItem label="填充">
            <ColorPicker :value="colorHex(cellFill)" value-format="hex" disabled-alpha allow-clear size="small" aria-label="单元格填充"
              @update:value="value => updateStyle({ fill: colorValue(value) })" @clear="updateStyle({ fill: undefined })" />
            <Checkbox :checked="selected.style?.noFill === true" :disabled="composing || !editable" aria-label="单元格无填充"
              @update:checked="value => updateStyle({ noFill: value || undefined })">无填充</Checkbox>
          </FormItem>
          <FormItem label="文字颜色">
            <ColorPicker :value="colorHex(selected.style?.fontColor)" value-format="hex" disabled-alpha allow-clear size="small" aria-label="单元格文字颜色"
              @update:value="value => updateStyle({ fontColor: colorValue(value) })" @clear="updateStyle({ fontColor: undefined })" />
          </FormItem>
          <FormItem label="水平对齐" :html-for="fieldsId + '-horizontal'">
            <Select :id="fieldsId + '-horizontal'" :value="selected.style?.horizontalAlignment" :options="horizontal" :virtual="false" allow-clear placeholder="继承对象" size="small"
              @update:value="value => updateStyle({ horizontalAlignment: value as PdfBlockAlignment | undefined })" />
          </FormItem>
          <FormItem label="垂直对齐" :html-for="fieldsId + '-vertical'">
            <Select :id="fieldsId + '-vertical'" :value="selected.style?.verticalAlign ?? 'top'" :options="vertical" :virtual="false" size="small"
              @update:value="value => updateStyle({ verticalAlign: value as PdfTableCellStyle['verticalAlign'] })" />
          </FormItem>
        </div>
        <div class="pdf-cell-editor-grid">
          <FormItem v-for="side in edges" :key="side.value" :label="side.label + '内边距'">
            <InputNumber :value="selected.style?.padding?.[side.value] ?? defaultPadding[side.value]" :min="0" :max="14400" suffix="pt" size="small"
              :aria-label="side.label + '内边距'" @update:value="value => setPadding(side.value, value)" />
          </FormItem>
        </div>
        <FormItem label="边框位置" :html-for="fieldsId + '-edge'">
          <Select :id="fieldsId + '-edge'" v-model:value="edge" :options="[...edges]" :virtual="false" size="small" />
        </FormItem>
        <div class="pdf-cell-editor-grid">
          <FormItem label="边框颜色">
            <ColorPicker :value="colorHex(border?.color) ?? '#b0bacc'" value-format="hex" disabled-alpha size="small" aria-label="单元格边框颜色"
              @update:value="value => { const color = colorValue(value); if (color) setBorder({ color }) }" />
          </FormItem>
          <FormItem label="边框宽度">
            <InputNumber :value="border?.width ?? .6" :min="0" :max="72" :step=".25" suffix="pt" size="small" aria-label="单元格边框宽度"
              @update:value="value => { if (typeof value === 'number') setBorder({ width: value }) }" />
          </FormItem>
        </div>
        <div class="pdf-cell-editor-actions">
          <Button size="small" type="text" :disabled="!border" @click="updateStyle({ borders: { ...selected.style?.borders, [edge]: undefined } })">恢复主题边框</Button>
          <Button size="small" type="text" :disabled="!selected.style" @click="setStyle(undefined)">清除单元格格式</Button>
        </div>
      </template>
    </template>
  </Collapse>
</template>

<style scoped>
.pdf-cell-editor-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 5px; }
.pdf-cell-editor-actions { display: flex; flex-wrap: wrap; gap: 5px; margin-block-end: 9px; }
</style>
