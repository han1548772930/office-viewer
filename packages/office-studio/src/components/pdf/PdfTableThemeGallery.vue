<script setup lang="ts">
import { computed, watch } from 'vue'
import { Button, Checkbox, theme } from 'antdv-next'
import { pdfStructuredRgb, type PdfTableContent, type PdfTableTheme } from '../../features/pdf/pdf-structured-content.ts'
import { DEFAULT_PDF_TABLE_THEME_PRESETS, PDF_TABLE_THEME_GROUPS, pdfTableThemeName,
  resolvePdfTableCellStyle, type PdfTableThemePresetGroup } from '../../features/pdf/pdf-table-theme.ts'

const props = defineProps<{ table?: PdfTableContent; open?: boolean; disabled?: boolean; pageId?: string; objectId?: string }>()
const emit = defineEmits<{
  insert: [request: { tableTheme: PdfTableTheme; pageId?: string; objectId?: string }, options?: { keepOpen?: boolean }]
  'update:open': [open: boolean]
}>()
const { token } = theme.useToken()
const groupNames: Record<PdfTableThemePresetGroup, string> = { bestMatch: '最佳匹配', light: '浅色', medium: '中等色', minimal: '极简' }
const options = [
  { key: 'firstRow', label: '标题行' }, { key: 'lastRow', label: '汇总行' }, { key: 'bandRow', label: '隔行底色' },
  { key: 'firstCol', label: '首列' }, { key: 'lastCol', label: '尾列' }, { key: 'bandCol', label: '隔列底色' },
] as const
watch([() => props.objectId, () => props.pageId], () => { if (props.open) emit('update:open', false) })
function apply(tableTheme: PdfTableTheme, keepOpen = false): void {
  if (!props.disabled && props.table) emit('insert', { tableTheme, pageId: props.pageId, objectId: props.objectId }, { keepOpen })
}
function select(id: string): void {
  const { snapshot: _snapshot, ...current } = props.table?.theme ?? {}
  apply({ ...current, styleId: id })
}
function changeOption(key: typeof options[number]['key'], checked: boolean): void {
  apply({ ...props.table?.theme, options: { ...props.table?.theme?.options, [key]: checked } }, true)
}
function cssColor(value: Parameters<typeof pdfStructuredRgb>[0]): string {
  return typeof value === 'string' ? value : `rgb(${pdfStructuredRgb(value).map(channel => Math.round(channel * 255)).join(' ')})`
}
// The fixed release previews four rows and five columns. These spans are decorative;
// every interactive choice remains an Ant button or checkbox.
const previews = computed(() => {
  if (props.open === false || !props.table) return []
  const preview: PdfTableContent = { kind: 'table', rowCount: 4, columnCount: 5, merges: [], rowSizes: [1, 1, 1, 1], columnSizes: [1, 1, 1, 1, 1],
    cells: Array.from({ length: 20 }, (_, index) => ({ id: String(index), text: '' })) }
  return PDF_TABLE_THEME_GROUPS.map(group => ({ group, name: groupNames[group], presets: DEFAULT_PDF_TABLE_THEME_PRESETS.filter(entry => entry.group === group).map((preset, index) => ({
    ...preset, label: `${groupNames[group]} ${index + 1}`, name: pdfTableThemeName(preset.id),
    cells: preview.cells.map((_, index) => {
      const style = resolvePdfTableCellStyle({ ...preview, theme: { styleId: preset.id, options: props.table?.theme?.options } }, Math.floor(index / 5), index % 5)
      const fill = style.fill && typeof style.fill === 'object' && 'color' in style.fill ? style.fill.color : style.fill
      const border = (side: 'top' | 'right' | 'bottom' | 'left') => {
        const stroke = style.borders?.[side]
        return stroke && stroke.width > 0 ? `1px solid ${cssColor(stroke.color)}` : '1px solid transparent'
      }
      return { background: fill ? cssColor(fill) : 'transparent', borderTop: index < 5 ? border('top') : undefined,
        borderInlineEnd: border('right'), borderBottom: border('bottom'), borderInlineStart: index % 5 === 0 ? border('left') : undefined }
    }),
  })) }))
})
</script>

<template>
  <div class="pdf-table-theme-gallery">
    <div class="pdf-table-theme-label">表格外观</div>
    <div class="pdf-table-theme-options">
      <Checkbox v-for="option in options" :key="option.key" :checked="table?.theme?.options?.[option.key] ?? false" :disabled="disabled || !table"
        @update:checked="checked => changeOption(option.key, checked === true)">{{ option.label }}</Checkbox>
    </div>
    <div class="pdf-table-theme-groups">
      <div v-for="group in previews" :key="group.group" class="pdf-table-theme-group">
        <div class="pdf-table-theme-label">{{ group.name }}</div>
        <div class="pdf-table-theme-presets" role="group" :aria-label="group.name">
          <Button v-for="preset in group.presets" :key="preset.id" size="small" class="pdf-table-theme-preset" :disabled="disabled || !table"
            :aria-label="preset.label" :aria-pressed="table?.theme?.styleId === preset.id" :title="preset.name"
            :style="table?.theme?.styleId === preset.id ? { borderColor: token.colorPrimary, boxShadow: `0 0 0 2px ${token.colorPrimaryBg}` } : undefined"
            @click="select(preset.id)">
            <span class="pdf-table-theme-preview" aria-hidden="true"><span v-for="(cell, index) in preset.cells" :key="index" :style="cell" /></span>
          </Button>
        </div>
      </div>
    </div>
  </div>
</template>

<style scoped>
.pdf-table-theme-gallery { display: flex; flex-direction: column; box-sizing: border-box; width: 300px; max-width: 100%; gap: 8px; padding: 8px; }
.pdf-table-theme-label { font-size: 12px; font-weight: 500; }
.pdf-table-theme-options { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; }
.pdf-table-theme-options :deep(.ant-checkbox-wrapper) { margin: 0; font-size: 12px; }
.pdf-table-theme-groups { display: flex; flex-direction: column; max-height: 420px; gap: 16px; overflow: auto; padding: 2px; }
.pdf-table-theme-group { display: flex; flex-direction: column; gap: 8px; }
.pdf-table-theme-presets { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 8px; }
.pdf-table-theme-preset { width: 100%; height: 46px; padding: 4px; }
.pdf-table-theme-preview { display: grid; width: 100%; height: 36px; grid-template-columns: repeat(5, minmax(0, 1fr)); overflow: hidden; border-radius: 2px; }
.pdf-table-theme-preview > span { box-sizing: border-box; }
</style>
