<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Alert, Button, Checkbox, Form, FormItem, Input, InputNumber, Select, Tabs } from 'antdv-next'
import type { SheetPrintLayoutConfig, SheetPrintRenderConfig, SheetPrintSettings, SheetPrintSheetSettings } from '../../domain/sheet-print.ts'
import { SHEET_PRINT_FIT_MAX_PAGES, SHEET_PRINT_HEADER_FOOTER_SYMBOLS } from '../../domain/sheet-print.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { normalizeSheetPrintSettings, sheetPrintFitPages, SHEET_PRINT_PAPER_SIZES } from '../../features/sheet-print/sheet-print-model.ts'
import { formatSheetPrintRanges, formatSheetPrintRepeat, parseSheetPrintBreaks, parseSheetPrintRanges, parseSheetPrintRepeat } from '../../features/sheet-print/sheet-print-ui.ts'
const props = defineProps<{ value: SheetPrintSettings; sheets: readonly { id: string; name: string; visible?: boolean }[]; activeSheetId: string; disabled?: boolean }>()
const emit = defineEmits<{ change: [value: SheetPrintSettings] }>()
const formId = useId()
const tab = ref('page'), sheetId = ref(props.activeSheetId), rangeText = ref(''), repeatRows = ref(''), repeatColumns = ref(''), rowBreaks = ref(''), columnBreaks = ref(''), localError = ref(''), footerTarget = ref<keyof SheetPrintRenderConfig['headerFooterSetting']>('bottomCenter')
const layout = computed(() => ({ ...props.value.layout, ...props.value.sheets?.[sheetId.value]?.layout })), render = computed(() => ({ ...props.value.render, ...props.value.sheets?.[sheetId.value]?.render })),
  fitPages = computed(() => sheetPrintFitPages(layout.value)),
  sheetOptions = computed(() => props.sheets.map(sheet => ({ value: sheet.id, label: sheet.name }))),
  chosenSheets = computed(() => layout.value.subUnitIds.map(target => typeof target === 'string' ? target : target.id)),
  local = computed(() => props.value.sheets?.[sheetId.value]),
  tabs = [{ key: 'page', label: '页面' }, { key: 'content', label: '内容' }, { key: 'titles', label: '区域与分页' }, { key: 'header', label: '页眉页脚' }],
  printErrorOptions = [{ value: 'displayed', label: '按显示内容' }, { value: 'blank', label: '空白' },
    { value: 'dash', label: '双短划线（--）' }, { value: 'NA', label: '#N/A' }],
  alignOptions = [{ value: 'Start', label: '起始' }, { value: 'Middle', label: '居中' }, { value: 'End', label: '末尾' }],
  headerFields: Array<{ value: keyof SheetPrintRenderConfig['headerFooterSetting']; label: string }> = [{ value: 'topLeft', label: '页眉左侧' }, { value: 'topCenter', label: '页眉中间' }, { value: 'topRight', label: '页眉右侧' }, { value: 'bottomLeft', label: '页脚左侧' }, { value: 'bottomCenter', label: '页脚中间' }, { value: 'bottomRight', label: '页脚右侧' }],
  symbolOptions = Object.entries(SHEET_PRINT_HEADER_FOOTER_SYMBOLS).map(([label, value]) => ({ value, label: `${label} (${value})` }))
function publish(value: SheetPrintSettings): void { try { const result = normalizeSheetPrintSettings(value); localError.value = ''; emit('change', result) } catch (error) { localError.value = error instanceof Error ? error.message : '打印设置无效。' } }
function setLayout<K extends keyof SheetPrintLayoutConfig>(key: K, value: SheetPrintLayoutConfig[K]): void {
  const next = cloneModel(props.value); next.layout[key] = value
  for (const override of Object.values(next.sheets ?? {})) if (override.layout) delete override.layout[key as keyof NonNullable<typeof override.layout>]
  publish(next)
}
function setRender<K extends keyof SheetPrintRenderConfig>(key: K, value: SheetPrintRenderConfig[K]): void {
  const next = cloneModel(props.value); if (key === 'watermark' && value === undefined) delete next.render.watermark; else next.render[key] = value
  for (const override of Object.values(next.sheets ?? {})) if (override.render) delete override.render[key]
  publish(next)
}
function setLocal(value: Partial<SheetPrintSheetSettings>): void { const next = cloneModel(props.value); next.sheets = { ...next.sheets, [sheetId.value]: { ...local.value, ...value } }; publish(next) }
function setLocalLayout(value: NonNullable<SheetPrintSheetSettings['layout']>): void {
  setLocal({ layout: { ...local.value?.layout, ...value } })
}
function syncLocal(): void {
  const value = local.value
  rangeText.value = formatSheetPrintRanges(value?.printAreas); repeatRows.value = formatSheetPrintRepeat(value?.repeatRows, 'row'); repeatColumns.value = formatSheetPrintRepeat(value?.repeatColumns, 'column')
  rowBreaks.value = value?.rowBreaks?.map(value => value + 1).join(', ') ?? ''; columnBreaks.value = value?.columnBreaks?.map(value => value + 1).join(', ') ?? ''
}
watch([sheetId, local], syncLocal, { immediate: true })
watch(() => props.activeSheetId, value => { sheetId.value = value })
function applyRanges(): void {
  try {
    const next = cloneModel(props.value); next.sheets ??= {}; const value: SheetPrintSheetSettings = { ...next.sheets[sheetId.value], printAreas: parseSheetPrintRanges(rangeText.value),
      rowBreaks: parseSheetPrintBreaks(rowBreaks.value, 'row'), columnBreaks: parseSheetPrintBreaks(columnBreaks.value, 'column') },
      rows = parseSheetPrintRepeat(repeatRows.value, 'row'), columns = parseSheetPrintRepeat(repeatColumns.value, 'column')
    if (rows) value.repeatRows = rows; else delete value.repeatRows
    if (columns) value.repeatColumns = columns; else delete value.repeatColumns
    if (!rangeText.value.trim()) delete value.printAreas
    next.sheets = { ...next.sheets, [sheetId.value]: value }; publish(next)
  } catch (error) { localError.value = error instanceof Error ? error.message : '区域设置无效。' }
}
function pageDimension(key: 'w' | 'h', value: number | null): void { if (value !== null) setLayout('pageSizeCustom', { ...(layout.value.pageSizeCustom ?? SHEET_PRINT_PAPER_SIZES[layout.value.paperSize]), [key]: value }) }
function setFitPages(axis: 'width' | 'height', value: number | null): void {
  const previous = fitPages.value
  if (!previous) return
  const fit = { ...previous, [axis]: value ?? 0 }
  if (fit.width || fit.height) setLocalLayout({ scale: 'FitPages', fitToPages: fit })
  else setLocalLayout({ scale: 'Custom' })
}
function clearCustomPaper(): void { const next = cloneModel(props.value); delete next.layout.pageSizeCustom; for (const local of Object.values(next.sheets ?? {})) if (local.layout) delete local.layout.pageSizeCustom; publish(next) }
function footer(key: keyof SheetPrintRenderConfig['headerFooterSetting'], value: string): void { setRender('headerFooterSetting', { ...render.value.headerFooterSetting, [key]: value }) }
</script>
<template>
  <div class="print-settings">
    <Tabs v-model:active-key="tab" :items="tabs" size="small" />
    <Alert v-if="localError" type="error" :title="localError" show-icon />
    <Form :model="value" layout="vertical" :disabled="disabled" size="small">
      <template v-if="tab === 'page'">
        <FormItem label="打印范围"><Select :value="layout.area" :options="[{ value: 'CurrentSheet', label: '当前工作表' }, { value: 'Workbook', label: '工作簿' }, { value: 'CurrentSelection', label: '当前选区' }, { value: 'AllSelection', label: '所有工作表的已选范围' }]" @change="setLayout('area', $event)" /></FormItem>
        <slot name="print-area-options" />
        <FormItem v-if="layout.area === 'Workbook'" label="选择工作表（留空为全部可见表）"><Select mode="multiple" :value="chosenSheets" :options="sheetOptions" @change="setLayout('subUnitIds', $event.map((id: string) => layout.subUnitIds.find(item => (typeof item === 'string' ? item : item.id) === id) ?? id))" /></FormItem>
        <div class="field-pair"><FormItem label="纸张大小"><Select :value="layout.paperSize" :options="Object.keys(SHEET_PRINT_PAPER_SIZES).map(value => ({ value, label: value }))" @change="setLayout('paperSize', $event)" /></FormItem>
          <FormItem label="页面方向"><Select :value="layout.direction" :options="[{value:'Portrait',label:'纵向'},{value:'Landscape',label:'横向'}]" @change="setLayout('direction', $event)" /></FormItem></div>
        <FormItem label="自定义纸张"><Checkbox :checked="!!layout.pageSizeCustom" @change="$event.target.checked ? pageDimension('w', SHEET_PRINT_PAPER_SIZES[layout.paperSize].w) : clearCustomPaper()">使用自定义尺寸（CSS像素）</Checkbox></FormItem>
        <div v-if="layout.pageSizeCustom" class="field-pair"><FormItem label="宽度"><InputNumber :value="layout.pageSizeCustom.w" :min="100" :max="10000" @change="pageDimension('w', $event)" /></FormItem><FormItem label="高度"><InputNumber :value="layout.pageSizeCustom.h" :min="100" :max="10000" @change="pageDimension('h', $event)" /></FormItem></div>
        <FormItem v-if="sheets.length > 1" label="缩放工作表" :html-for="`${formId}-sheet`"><Select :id="`${formId}-sheet`" v-model:value="sheetId" :options="sheetOptions" /></FormItem>
        <FormItem label="缩放" :html-for="`${formId}-scale`"><Select :id="`${formId}-scale`" :value="layout.scale" :options="[{value:'Origin',label:'原始大小 (100%)'},{value:'FitWidth',label:'适合宽度'},{value:'FitHeight',label:'适合高度'},{value:'FitPage',label:'适合一页'},{value:'FitPages',label:'指定页数'},{value:'Custom',label:'自定义'}]" @change="setLocalLayout({ scale: $event })" /></FormItem>
        <div v-if="layout.scale === 'FitPages' && fitPages" class="field-pair">
          <FormItem label="横向页数（0 为自动）" :html-for="`${formId}-fit-width`"><InputNumber :id="`${formId}-fit-width`" :value="fitPages.width" :min="0" :max="SHEET_PRINT_FIT_MAX_PAGES" :precision="0" @change="setFitPages('width', $event)" /></FormItem>
          <FormItem label="纵向页数（0 为自动）" :html-for="`${formId}-fit-height`"><InputNumber :id="`${formId}-fit-height`" :value="fitPages.height" :min="0" :max="SHEET_PRINT_FIT_MAX_PAGES" :precision="0" @change="setFitPages('height', $event)" /></FormItem>
        </div>
        <FormItem v-if="layout.scale === 'Custom'" label="自定义缩放（%）"><InputNumber :value="layout.customScale * 100" :min="1" :max="400" @change="$event !== null && setLocalLayout({ customScale: Number($event) / 100 })" /></FormItem>
        <FormItem label="页边距"><Select :value="layout.margin" :options="[{value:'Normal',label:'正常'},{value:'Narrow',label:'窄'},{value:'Wide',label:'宽'},{value:'None',label:'无'},{value:'Custom',label:'自定义'}]" @change="setLayout('margin', $event)" /></FormItem>
        <div v-if="layout.margin === 'Custom'" class="field-pair"><FormItem v-for="field in ([['top','上'],['right','右'],['bottom','下'],['left','左']] as const)" :key="field[0]" :label="`${field[1]}（CSS像素）`"><InputNumber :value="layout.marginCustom[field[0]]" :min="0" :max="5000" @change="$event !== null && setLayout('marginCustom', { ...layout.marginCustom, [field[0]]: Number($event) })" /></FormItem></div>
        <div class="field-pair"><FormItem label="每页最多行数（空为不限）"><InputNumber :value="layout.maxRowsEachPage" :min="1" :max="1048576" @change="setLayout('maxRowsEachPage', $event === null ? null : Number($event))" /></FormItem><FormItem label="每页最多列数（空为不限）"><InputNumber :value="layout.maxColumnsEachPage" :min="1" :max="16384" @change="setLayout('maxColumnsEachPage', $event === null ? null : Number($event))" /></FormItem></div>
        <FormItem label="页序"><Select :value="layout.pageOrder" :options="[{value:'overThenDown',label:'先向右，再向下'},{value:'downThenOver',label:'先向下，再向右'}]" @change="setLayout('pageOrder', $event)" /></FormItem>
      </template>
      <template v-else-if="tab === 'content'">
        <FormItem label="打印内容"><div class="checks"><Checkbox :checked="render.gridlines" @change="setRender('gridlines', $event.target.checked)">网格线</Checkbox><Checkbox :checked="render.rowColumnHeadings" @change="setRender('rowColumnHeadings', $event.target.checked)">行号与列标</Checkbox><Checkbox :checked="render.includeHiddenRows" @change="setRender('includeHiddenRows', $event.target.checked)">包含隐藏行</Checkbox><Checkbox :checked="render.includeHiddenColumns" @change="setRender('includeHiddenColumns', $event.target.checked)">包含隐藏列</Checkbox><Checkbox :checked="render.watermark !== null" @change="setRender('watermark', $event.target.checked ? undefined : null)">显示工作簿水印</Checkbox></div></FormItem>
        <div class="field-pair"><FormItem label="水平对齐"><Select :value="render.hAlign" :options="alignOptions" @change="setRender('hAlign', $event)" /></FormItem><FormItem label="垂直对齐"><Select :value="render.vAlign" :options="alignOptions" @change="setRender('vAlign', $event)" /></FormItem></div>
        <FormItem label="重复冻结标题"><div class="checks"><Checkbox :checked="layout.freeze.includes('Row')" @change="setLayout('freeze', $event.target.checked ? [...layout.freeze, 'Row'] : layout.freeze.filter(value => value !== 'Row'))">冻结行</Checkbox><Checkbox :checked="layout.freeze.includes('Column')" @change="setLayout('freeze', $event.target.checked ? [...layout.freeze, 'Column'] : layout.freeze.filter(value => value !== 'Column'))">冻结列</Checkbox></div></FormItem>
      </template>
      <template v-else-if="tab === 'titles'">
        <FormItem label="配置工作表"><Select v-model:value="sheetId" :options="sheetOptions" /></FormItem>
        <FormItem label="打印区域（留空为有效区域）"><Input.TextArea v-model:value="rangeText" :rows="2" placeholder="A1:D20; F1:H30" /></FormItem>
        <div class="field-pair"><FormItem label="重复行（优先于冻结行）"><Input v-model:value="repeatRows" placeholder="1:3" /></FormItem><FormItem label="重复列（优先于冻结列）"><Input v-model:value="repeatColumns" placeholder="A:C" /></FormItem></div>
        <FormItem label="手动分页：下一页首行序号"><Input v-model:value="rowBreaks" placeholder="21, 41" /></FormItem>
        <FormItem label="手动分页：下一页首列序号"><Input v-model:value="columnBreaks" placeholder="6, 11" /></FormItem>
        <FormItem><Button :disabled="disabled" @click="applyRanges">应用区域与分页</Button></FormItem>
        <FormItem label="错误值打印为" :html-for="formId + '-errors'"><Select :id="formId + '-errors'" aria-label="错误值打印为"
          :value="local?.printErrors ?? 'displayed'" :options="printErrorOptions" :disabled="disabled" @change="setLocal({ printErrors: $event })" /></FormItem>
        <FormItem label="起始页码"><InputNumber :value="local?.firstPageNumber ?? 1" :min="1" :max="32767" @change="$event !== null && setLocal({ firstPageNumber: Number($event) })" /></FormItem>
      </template>
      <template v-else>
        <FormItem label="预设页眉页脚"><Select mode="multiple" :value="render.headerFooter" :options="[{value:'PageSize',label:'页码'},{value:'WorkbookTitle',label:'工作簿标题'},{value:'WorksheetTitle',label:'工作表名称'},{value:'Date',label:'当前日期'},{value:'Time',label:'当前时间'}]" @change="setRender('headerFooter', $event)" /></FormItem>
        <FormItem><Checkbox :checked="render.isCustomHeaderFooter" @change="setRender('isCustomHeaderFooter', $event.target.checked)">使用自定义页眉页脚</Checkbox></FormItem>
        <template v-if="render.isCustomHeaderFooter">
          <FormItem v-for="field in headerFields" :key="field.value" :label="field.label"><Input.TextArea :value="render.headerFooterSetting[field.value]" :rows="2" @focus="footerTarget = field.value" @update:value="footer(field.value, String($event ?? ''))" /></FormItem>
          <FormItem label="插入字段至"><Select v-model:value="footerTarget" :options="headerFields" /></FormItem>
          <FormItem label="动态字段"><Select placeholder="选择字段" :options="symbolOptions" :value="undefined" @select="footer(footerTarget, render.headerFooterSetting[footerTarget] + $event)" /></FormItem>
        </template>
      </template>
    </Form>
  </div>
</template>
<style scoped>
.print-settings { min-width: 0; }
.field-pair { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 0 12px; }
.field-pair :deep(.ant-input-number) { width: 100%; }
.checks { display: flex; flex-direction: column; align-items: flex-start; gap: 8px; }
</style>
