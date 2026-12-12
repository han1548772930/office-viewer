<script setup lang="ts">
import { computed, useId } from 'vue'
import { Button, ColorPicker, FormItem, Select, theme as antdTheme } from 'antdv-next'
import type { SheetRangeThemeStyle, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { SHEET_TABLE_BUILTIN_THEME_NAMES, sheetTableThemeByName } from '../../features/sheet-tables/sheet-table-style.ts'
import { createSheetTableCustomTheme, setSheetTableThemeColor, sheetTableCustomThemeNames, SHEET_TABLE_CUSTOM_THEME_LIMIT,
  SHEET_TABLE_CUSTOM_THEME_PREFIX, SHEET_TABLE_THEME_COLOR_SECTIONS, type SheetTableThemeColorSection } from '../../features/sheet-tables/sheet-table-theme.ts'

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
const galleries = computed(() => {
  const names = [...custom.value]
  if (props.definition && !names.includes(props.definition.name)) names.push(props.definition.name)
  return [
    { title: '默认样式', names: SHEET_TABLE_BUILTIN_THEME_NAMES, prefix: 'table-default-', custom: false },
    { title: '自定义样式', names, prefix: SHEET_TABLE_CUSTOM_THEME_PREFIX, custom: true },
  ].map(group => ({ ...group, previews: group.names.map(name => {
    const style = props.definition?.name === name ? props.definition : sheetTableThemeByName(name, { rangeThemes: catalog.value })
    const number = name.slice(group.prefix.length)
    return { name, number, label: `${group.title} ${number}`, rows: SHEET_TABLE_THEME_COLOR_SECTIONS.map(section =>
      style?.[section]?.fill || (group.custom ? undefined : '#ffffff')) }
  }) }))
})
function select(raw: unknown): void {
  if (props.disabled || typeof raw !== 'string' || raw === props.theme && !props.remove) return
  if (!themes.value.some(option => option.value === raw)) return
  emit('change', { theme: raw, definition: raw === props.definition?.name ? cloneModel(props.definition) : undefined, remove: false })
  emit('error', '')
}
function toggleRemove(name: string): void {
  if (props.disabled || !custom.value.includes(name)) return
  emit('change', { theme: name, definition: props.definition?.name === name ? cloneModel(props.definition) : undefined,
    remove: props.theme !== name || !props.remove })
  emit('error', '')
}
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
  <div data-sheet-table-theme-fields :style="{ '--table-active': token.colorPrimary, '--table-ring': token.colorPrimaryBg,
    '--table-edge': token.colorBorderSecondary, '--table-fill': token.colorFillTertiary, '--table-surface': token.colorBgContainer }">
    <template v-for="group in galleries" :key="group.title">
      <FormItem v-if="group.previews.length" :label="group.title">
        <div class="table-theme-grid" :class="{ 'is-custom': group.custom }" role="group" :aria-label="group.title">
          <div v-for="item in group.previews" :key="item.name" class="table-theme-tile">
            <Button class="table-theme-preview" :data-table-theme="item.name" :disabled="disabled" :title="item.label"
              :aria-label="item.label" :aria-pressed="theme === item.name && !remove" @click="select(item.name)">
              <span class="table-theme-rows" aria-hidden="true">
                <span v-for="(background, index) in item.rows" :key="index" :class="{ 'is-empty': !background }" :style="{ backgroundColor: background }" />
              </span>
            </Button>
            <Button v-if="group.custom && custom.includes(item.name)" class="table-theme-remove" size="small" danger :disabled="disabled"
              :aria-label="`${theme === item.name && remove ? '保留' : '删除'}自定义样式 ${item.number}`" @click="toggleRemove(item.name)">×</Button>
          </div>
        </div>
      </FormItem>
    </template>
    <FormItem label="表格样式" name="table-theme" :html-for="`${controlId}-name`"><Select :id="`${controlId}-name`" :value="theme" :options="themes" aria-label="表格样式" :disabled="disabled" @update:value="select" /></FormItem>
    <div :style="{ display: 'flex', flexWrap: 'wrap', gap: `${token.marginXS}px`, marginBottom: `${token.marginSM}px` }">
      <Button :disabled="disabled || custom.length >= SHEET_TABLE_CUSTOM_THEME_LIMIT" @click="create">新建自定义表格主题</Button>
      <Button v-if="saved" danger :disabled="disabled" @click="toggleRemove(theme)">{{ remove ? '保留此自定义主题' : '删除此自定义主题' }}</Button>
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

<style scoped>
.table-theme-grid { display: grid; grid-template-columns: repeat(6, minmax(0, 1fr)); gap: 8px; }
.table-theme-grid.is-custom { grid-template-columns: repeat(5, minmax(0, 1fr)); padding: 8px; border-radius: 8px; background: var(--table-fill); }
.table-theme-tile { position: relative; min-width: 0; }
.table-theme-tile .table-theme-preview { width: 100%; height: 48px; padding: 4px; overflow: hidden; border-radius: 8px; background: var(--table-surface); }
.table-theme-preview[aria-pressed=true], .table-theme-preview:focus-visible { border-color: var(--table-active); box-shadow: 0 0 0 2px var(--table-ring); }
.table-theme-rows { display: flex; flex-direction: column; width: 100%; height: 100%; }
.table-theme-rows > span { min-height: 0; flex: 1; }
.table-theme-rows .is-empty { border: 1px solid var(--table-edge); }
.table-theme-tile .table-theme-remove { position: absolute; inset-block-start: -6px; inset-inline-end: -6px; padding: 0; width: 20px; height: 20px; border-radius: 50%; opacity: 0; pointer-events: none; }
.table-theme-tile:hover .table-theme-remove, .table-theme-tile:focus-within .table-theme-remove { opacity: 1; pointer-events: auto; }
@media (hover: none) { .table-theme-tile .table-theme-remove { opacity: 1; pointer-events: auto; } }
</style>
