<script setup lang="ts">
import { Button, Form, FormItem, InputNumber, theme } from 'antdv-next'
import { computed, inject, reactive, ref, watch } from 'vue'
import { OfficeDirectionKey, OfficeTranslatorKey } from '../../i18n/office-i18n.ts'
import { DOCUMENT_TABLE_PICKER, normalizeDocumentTablePickerDimension } from '../../features/document/services/document-table-size-picker.ts'

const props = defineProps<{ open?: boolean; disabled?: boolean; advancedDisabled?: boolean; requestScope?: string; owner?: object }>()
const emit = defineEmits<{
  insert: [size: { rowCount: number; colCount: number }]
  execute: [commandId: string]
  'update:open': [open: boolean]
}>()
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const direction = inject(OfficeDirectionKey, ref<'ltr' | 'rtl'>('ltr'))
const { token } = theme.useToken()
const pickerStyle = computed(() => ({ '--table-picker-border': token.value.colorBorderSecondary, '--table-picker-secondary': token.value.colorTextSecondary }))
const form = reactive<{ rows: number; columns: number }>({ rows: DOCUMENT_TABLE_PICKER.defaultRows, columns: DOCUMENT_TABLE_PICKER.defaultColumns })
const hover = ref<{ rows: number; columns: number }>()
const selected = computed(() => hover.value ?? form)
const scopeChanged = ref(false)
const rowsComposing = ref(false), columnsComposing = ref(false)
const sizes = Array.from({ length: DOCUMENT_TABLE_PICKER.rows * DOCUMENT_TABLE_PICKER.columns }, (_, index) => ({
  rows: Math.floor(index / DOCUMENT_TABLE_PICKER.columns) + 1, columns: index % DOCUMENT_TABLE_PICKER.columns + 1,
}))
const unavailable = computed(() => props.disabled || props.open === false || scopeChanged.value)
const cannotSubmit = computed(() => unavailable.value || rowsComposing.value || columnsComposing.value)
const rowsLabel = computed(() => t('doc.table-insert.rows', '行数'))
const columnsLabel = computed(() => t('doc.table-insert.columns', '列数'))
watch(() => props.open, open => {
  hover.value = undefined
  rowsComposing.value = false; columnsComposing.value = false
  if (open) { scopeChanged.value = false; Object.assign(form, { rows: DOCUMENT_TABLE_PICKER.defaultRows, columns: DOCUMENT_TABLE_PICKER.defaultColumns }) }
})
watch(() => [props.requestScope, props.owner], () => {
  if (props.open) { scopeChanged.value = true; emit('update:open', false) }
}, { flush: 'sync' })
watch(unavailable, disabled => { if (disabled) hover.value = undefined })
function insert(rows: number, columns: number) {
  if (!cannotSubmit.value) emit('insert', { rowCount: rows, colCount: columns })
}
function updateDimension(field: 'rows' | 'columns', value: unknown) {
  if (field === 'rows' ? rowsComposing.value : columnsComposing.value) return
  form[field] = normalizeDocumentTablePickerDimension(value)
}
function onKeydown(event: KeyboardEvent) {
  if (event.key === 'Enter' && (event.isComposing || event.keyCode === 229 || rowsComposing.value || columnsComposing.value)) {
    event.preventDefault(); event.stopPropagation()
  }
}
</script>

<template>
  <section class="document-table-picker" :dir="direction" :style="pickerStyle" data-document-table-picker
    @click.stop @mousedown.stop @pointerleave="hover = undefined" @keydown="onKeydown">
    <div class="document-table-picker-grid" role="group" :aria-label="t('doc.table-insert.title', '插入表格')">
      <Button v-for="size in sizes" :key="`${size.rows}:${size.columns}`" size="small" :disabled="cannotSubmit"
        :aria-label="`${columnsLabel} ${size.columns}, ${rowsLabel} ${size.rows}`"
        :data-selected="size.rows <= selected.rows && size.columns <= selected.columns"
        :style="size.rows <= selected.rows && size.columns <= selected.columns ? { background: token.colorPrimaryBg, borderColor: token.colorPrimary } : undefined"
        @focus="hover = size" @pointerenter="hover = size" @click="insert(size.rows, size.columns)" />
    </div>
    <output dir="ltr">{{ selected.columns }} × {{ selected.rows }}</output>
    <div class="document-table-picker-custom">
      <span>{{ t('doc.table-insert.custom-size', '自定义尺寸') }}</span>
      <Form :model="form" :disabled="unavailable" layout="vertical" class="document-table-picker-form" @finish="insert(form.rows, form.columns)">
        <FormItem name="rows" :label="rowsLabel">
          <InputNumber :value="form.rows" :min="DOCUMENT_TABLE_PICKER.min" :max="DOCUMENT_TABLE_PICKER.max" :precision="0"
            @update:value="value => updateDimension('rows', value)" @compositionstart="rowsComposing = true" @compositionend="rowsComposing = false" />
        </FormItem>
        <FormItem name="columns" :label="columnsLabel">
          <InputNumber :value="form.columns" :min="DOCUMENT_TABLE_PICKER.min" :max="DOCUMENT_TABLE_PICKER.max" :precision="0"
            @update:value="value => updateDimension('columns', value)" @compositionstart="columnsComposing = true" @compositionend="columnsComposing = false" />
        </FormItem>
        <Button type="primary" html-type="submit" size="small" :disabled="cannotSubmit">{{ t('common.insert', '插入') }}</Button>
      </Form>
    </div>
    <Button type="link" size="small" :disabled="cannotSubmit || advancedDisabled" @click="emit('execute', 'doc.operation.create-table')">{{ t('doc.table-insert.extended', '扩展插入选项') }}</Button>
  </section>
</template>

<style scoped>
.document-table-picker { display: grid; box-sizing: border-box; width: 300px; max-width: 100%; gap: 8px; padding: 8px; }
.document-table-picker-grid { display: grid; grid-template-columns: repeat(14, minmax(0, 1fr)); gap: 2px; }
.document-table-picker-grid :deep(.ant-btn) { width: 16px; min-width: 16px; height: 16px; padding: 0; border-radius: 2px; }
.document-table-picker output { text-align: center; font-size: 14px; font-weight: 500; }
.document-table-picker-custom { border-top: 1px solid var(--table-picker-border); padding-top: 12px; }
.document-table-picker-custom > span { color: var(--table-picker-secondary); font-size: 12px; }
.document-table-picker-form { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; margin-top: 8px; }
.document-table-picker-form > :last-child { grid-column: 1 / -1; }
.document-table-picker-form :deep(.ant-form-item) { min-width: 0; margin: 0; }
.document-table-picker-form :deep(.ant-form-item-label) { padding-bottom: 4px; }
.document-table-picker-form :deep(.ant-input-number) { width: 100%; }
</style>
