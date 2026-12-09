<script setup lang="ts">
import { Button, Form, FormItem, InputNumber, theme } from 'antdv-next'
import { computed, reactive, watch } from 'vue'
import { MAX_PDF_TABLE_CELLS } from '../../features/pdf/pdf-structured-content.ts'

const props = defineProps<{ open?: boolean; disabled?: boolean }>()
const emit = defineEmits<{ insert: [size: { rows: number; columns: number }] }>()
const { token } = theme.useToken()
const sizes = Array.from({ length: 64 }, (_, index) => ({ rows: Math.floor(index / 8) + 1, columns: index % 8 + 1 }))
const grid = reactive({ rows: 2, columns: 2 })
const form = reactive({ rows: 2, columns: 2 })
const valid = computed(() => Number.isSafeInteger(form.rows) && Number.isSafeInteger(form.columns)
  && form.rows > 0 && form.columns > 0 && form.rows * form.columns <= MAX_PDF_TABLE_CELLS)

watch(() => props.open, open => { if (open) { Object.assign(grid, { rows: 2, columns: 2 }); Object.assign(form, grid) } })

function insert(rows: number, columns: number): void {
  if (!props.disabled) emit('insert', { rows, columns })
}
</script>

<template>
  <div class="pdf-table-picker">
    <output>{{ grid.rows }} 行 × {{ grid.columns }} 列</output>
    <div class="pdf-table-picker-grid" role="group" aria-label="表格尺寸">
      <Button v-for="size in sizes" :key="`${size.rows}x${size.columns}`" size="small"
        :disabled="disabled" :aria-label="`${size.rows} 行 ${size.columns} 列`"
        :style="size.rows <= grid.rows && size.columns <= grid.columns ? { background: token.colorPrimaryBg, borderColor: token.colorPrimary } : undefined"
        @focus="Object.assign(grid, size)" @pointerenter="Object.assign(grid, size)" @click="insert(size.rows, size.columns)" />
    </div>
    <Form :model="form" :disabled="disabled" layout="inline" class="pdf-table-picker-form" @finish="insert(form.rows, form.columns)">
      <FormItem name="rows" label="行">
        <InputNumber v-model:value="form.rows" :min="1" :max="MAX_PDF_TABLE_CELLS" :precision="0" />
      </FormItem>
      <FormItem name="columns" label="列">
        <InputNumber v-model:value="form.columns" :min="1" :max="MAX_PDF_TABLE_CELLS" :precision="0" />
      </FormItem>
      <Button type="primary" html-type="submit" size="small" :disabled="!valid || disabled">插入</Button>
    </Form>
  </div>
</template>

<style scoped>
.pdf-table-picker { display: grid; gap: 8px; padding: 4px; }
.pdf-table-picker-grid { display: grid; grid-template-columns: repeat(8, 24px); gap: 4px; }
.pdf-table-picker-grid :deep(.ant-btn) { width: 24px; padding: 0; }
.pdf-table-picker-form { gap: 8px; align-items: center; }
.pdf-table-picker-form :deep(.ant-form-item) { margin: 0; }
.pdf-table-picker-form :deep(.ant-input-number) { width: 64px; }
</style>
