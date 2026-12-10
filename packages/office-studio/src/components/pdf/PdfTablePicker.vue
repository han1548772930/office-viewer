<script setup lang="ts">
import { Button, Form, FormItem, InputNumber, theme } from 'antdv-next'
import { computed, reactive, ref, watch } from 'vue'

const props = defineProps<{ open?: boolean; disabled?: boolean }>()
const emit = defineEmits<{ insert: [size: { rows: number; columns: number }] }>()
const { token } = theme.useToken()
// pdfs-ui 1.6.3 nm + fixed-commit ui/TableSizePicker: hover previews keep numeric inputs.
const sizes = Array.from({ length: 80 }, (_, index) => ({ rows: Math.floor(index / 10) + 1, columns: index % 10 + 1 }))
const form = reactive({ rows: 3, columns: 4 })
const hover = ref<{ rows: number; columns: number }>()
const grid = computed(() => hover.value ?? form)
function dimension(value: unknown) {
  return typeof value === 'number' && Number.isFinite(value) ? Math.min(50, Math.max(1, Math.floor(value))) : 1
}
watch(() => props.open, open => { hover.value = undefined; if (open) Object.assign(form, { rows: 3, columns: 4 }) })

function insert(rows: number, columns: number): void {
  if (!props.disabled) emit('insert', { rows, columns })
}
</script>

<template>
  <div class="pdf-table-picker" @pointerleave="hover = undefined" @click.stop @mousedown.stop>
    <div class="pdf-table-picker-grid" role="group" aria-label="表格尺寸">
      <Button v-for="size in sizes" :key="`${size.rows}x${size.columns}`" size="small"
        :disabled="disabled" :aria-label="`${size.columns} 列，${size.rows} 行`"
        :style="size.rows <= grid.rows && size.columns <= grid.columns ? { background: token.colorPrimaryBg, borderColor: token.colorPrimary } : undefined"
        @focus="hover = size" @pointerenter="hover = size" @click="insert(size.rows, size.columns)" />
    </div>
    <output dir="ltr">{{ grid.columns }} × {{ grid.rows }}</output>
    <div class="pdf-table-picker-custom-label">自定义大小</div>
    <Form :model="form" :disabled="disabled" layout="vertical" class="pdf-table-picker-form" @finish="insert(form.rows, form.columns)">
      <FormItem name="rows" label="行数">
        <InputNumber aria-label="行数" :value="form.rows" @update:value="v => { form.rows = dimension(v) }" :min="1" :max="50" :precision="0" />
      </FormItem>
      <FormItem name="columns" label="列数">
        <InputNumber aria-label="列数" :value="form.columns" @update:value="v => { form.columns = dimension(v) }" :min="1" :max="50" :precision="0" />
      </FormItem>
      <Button type="primary" html-type="submit" size="small" :disabled="disabled">插入</Button>
    </Form>
  </div>
</template>

<style scoped>
.pdf-table-picker { display: grid; box-sizing: border-box; width: 300px; max-width: 100%; gap: 8px; padding: 8px; }
.pdf-table-picker-grid { display: grid; grid-template-columns: repeat(10, minmax(0, 1fr)); gap: 2px; }
.pdf-table-picker-grid :deep(.ant-btn) { width: 16px; height: 16px; padding: 0; border-radius: 2px; }
.pdf-table-picker output { text-align: center; }
.pdf-table-picker-custom-label { border-top: 1px solid var(--ant-color-border-secondary); padding-top: 12px; color: var(--ant-color-text-secondary); font-size: 12px; }
.pdf-table-picker-form { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; }
.pdf-table-picker-form > :last-child { grid-column: span 2; }
.pdf-table-picker-form :deep(.ant-form-item) { margin: 0; }
.pdf-table-picker-form :deep(.ant-input-number) { width: 100%; }
</style>
