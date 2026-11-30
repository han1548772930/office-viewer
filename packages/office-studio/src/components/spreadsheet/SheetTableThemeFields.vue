<script setup lang="ts">
import { computed, useId } from 'vue'
import { Button, ColorPicker, FormItem, Select, theme as antdTheme } from 'antdv-next'
import type { SheetRangeThemeStyle, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { SHEET_TABLE_BUILTIN_THEME_NAMES } from '../../features/sheet-tables/sheet-table-style.ts'
import { createSheetTableCustomTheme, setSheetTableThemeColor, sheetTableCustomThemeNames, SHEET_TABLE_CUSTOM_THEME_LIMIT,
  SHEET_TABLE_THEME_COLOR_SECTIONS, type SheetTableThemeColorSection } from '../../features/sheet-tables/sheet-table-theme.ts'

const props = defineProps<{ workbook: WorkbookModel; theme: string; definition?: SheetRangeThemeStyle; remove: boolean; disabled: boolean }>()
const emit = defineEmits<{ change: [value: { theme: string; definition?: SheetRangeThemeStyle; remove: boolean }]; error: [message: string] }>()
const { token } = antdTheme.useToken()
const controlId = `table-theme-${useId()}`
const custom = computed(() => sheetTableCustomThemeNames(props.workbook))
const catalog = computed(() => props.workbook.rangeThemes ?? {})
const themes = computed(() => [...new Set([props.theme, ...SHEET_TABLE_BUILTIN_THEME_NAMES, ...Object.keys(catalog.value)])]
  .filter(Boolean).map(name => ({ label: name, value: name })))
const editable = computed(() => !!props.definition || custom.value.includes(props.theme))
const saved = computed(() => custom.value.includes(props.theme))
const colors = { headerRowStyle: '标题行颜色', firstRowStyle: '第一条纹颜色', secondRowStyle: '第二条纹颜色', lastRowStyle: '末行颜色' }
function select(raw: unknown): void { if (typeof raw !== 'string') return; const value = raw; emit('change', { theme: value, remove: false }) }
function create(): void {
  if (props.disabled) return
  try { const definition = createSheetTableCustomTheme(props.workbook); emit('change', { theme: definition.name, definition, remove: false }); emit('error', '') }
  catch (failure) { emit('error', failure instanceof Error ? failure.message : String(failure)) }
}
function setColor(section: SheetTableThemeColorSection, value: string): void {
  if (props.disabled || props.remove) return
  try {
    const current = props.definition ?? catalog.value[props.theme]
    if (!current) throw new Error('自定义表格主题已更改，请重新选择。')
    emit('change', { theme: props.theme, definition: setSheetTableThemeColor(current, section, value), remove: false }); emit('error', '')
  } catch (failure) { emit('error', failure instanceof Error ? failure.message : String(failure)) }
}
function color(section: SheetTableThemeColorSection): string {
  return (props.definition ?? catalog.value[props.theme])?.[section]?.fill ?? '#ffffff'
}
</script>
<template>
  <div data-sheet-table-theme-fields>
    <FormItem label="表格样式" name="table-theme" :html-for="`${controlId}-name`"><Select :id="`${controlId}-name`" :value="theme" :options="themes" aria-label="表格样式" :disabled="disabled" @update:value="select" /></FormItem>
    <div :style="{ display: 'flex', flexWrap: 'wrap', gap: `${token.marginXS}px`, marginBottom: `${token.marginSM}px` }">
      <Button :disabled="disabled || custom.length >= SHEET_TABLE_CUSTOM_THEME_LIMIT" @click="create">新建自定义表格主题</Button>
      <Button v-if="saved" danger :disabled="disabled" @click="emit('change', { theme, definition: definition && cloneModel(definition), remove: !remove })">{{ remove ? '保留此自定义主题' : '删除此自定义主题' }}</Button>
    </div>
    <p :style="{ color: token.colorTextSecondary }">已保存 {{ custom.length }} / {{ SHEET_TABLE_CUSTOM_THEME_LIMIT }} 个自定义表格主题；应用后会同步更新引用此主题的表格。</p>
    <p v-if="remove" role="status">应用后删除此主题，相关表格切换到其它自定义主题或默认主题，相关范围主题规则同时移除。可通过一次撤销恢复。</p>
    <div v-else-if="editable" :style="{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: `0 ${token.marginSM}px` }">
      <FormItem v-for="section in SHEET_TABLE_THEME_COLOR_SECTIONS" :key="section" :label="colors[section]">
        <ColorPicker :value="color(section)" value-format="hex" format="hex" show-text :disabled="disabled" :aria-label="colors[section]" @update:value="setColor(section, String($event ?? ''))" />
      </FormItem>
    </div>
  </div>
</template>
