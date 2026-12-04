<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Alert, Button, Checkbox, Form, FormItem, Modal, Progress, Radio, RadioGroup } from 'antdv-next'
import type { SheetRemoveDuplicatesRequest } from './use-sheet-remove-duplicates.ts'
import type { SheetRemoveDuplicatesOptions } from '../../features/sheet-workbench/sheet-remove-duplicates.ts'

const props = defineProps<{ request: SheetRemoveDuplicatesRequest; editable: boolean; busy: boolean; progress: number }>()
const emit = defineEmits<{ submit: [settings: SheetRemoveDuplicatesOptions, expand: boolean]; cancel: [] }>()
const expand = ref(!!props.request.expanded), hasHeader = ref(props.request.expanded ? props.request.expandedHasHeader : props.request.hasHeader), selected = ref<number[]>([])
watch(expand, value => { hasHeader.value = value ? props.request.expandedHasHeader : props.request.hasHeader })
const range = computed(() => expand.value && props.request.expanded ? props.request.expanded : props.request.range)
const columns = computed(() => Array.from({ length: range.value.endCol - range.value.startCol + 1 }, (_, i) => range.value.startCol + i))
watch(columns, value => { selected.value = [...value] }, { immediate: true })
const headers = computed(() => expand.value && props.request.expanded ? props.request.expandedHeaders : props.request.headers)
const disabled = computed(() => props.busy || !props.editable)
function label(column: number): string {
  let address = '', current = column + 1
  while (current > 0) { current--; address = String.fromCharCode(65 + current % 26) + address; current = Math.floor(current / 26) }
  return hasHeader.value && headers.value[column] ? `${address} · ${headers.value[column]}` : `列 ${address}`
}
function toggle(column: number, checked: boolean) { selected.value = checked ? [...selected.value, column] : selected.value.filter(value => value !== column) }
</script>

<template>
  <Modal :open="true" title="删除重复项" :footer="null" :mask-closable="false" @cancel="emit('cancel')">
    <Form layout="vertical">
      <FormItem v-if="request.expanded" label="数据范围" name="expand">
        <RadioGroup v-model:value="expand" :disabled="disabled">
          <Radio :value="true">扩展到相邻数据区域</Radio>
          <Radio :value="false">保持当前选区</Radio>
        </RadioGroup>
      </FormItem>
      <FormItem label="标题" name="hasHeader">
        <Checkbox v-model:checked="hasHeader" :disabled="disabled || request.table">数据包含标题行</Checkbox>
      </FormItem>
      <FormItem label="用于判断重复的列" name="columns">
        <Checkbox :checked="selected.length === columns.length" :indeterminate="selected.length > 0 && selected.length < columns.length"
          :disabled="disabled" @update:checked="value => selected = value ? [...columns] : []">全选</Checkbox>
        <div class="duplicate-columns">
          <Checkbox v-for="column in columns" :key="column" :checked="selected.includes(column)" :disabled="disabled"
            @update:checked="value => toggle(column, value)">{{ label(column) }}</Checkbox>
        </div>
      </FormItem>
      <Alert type="info" show-icon message="保留首次出现的记录，并将保留的数据移动到所选区域顶部。" />
      <Progress v-if="busy" :percent="Math.round(progress * 100)" size="small" />
      <div class="duplicate-actions">
        <Button @click="emit('cancel')">取消</Button>
        <Button type="primary" :loading="busy" :disabled="disabled || selected.length === 0"
          @click="emit('submit', { columns: [...selected], hasHeader }, expand)">确定</Button>
      </div>
    </Form>
  </Modal>
</template>

<style scoped>
.duplicate-columns { display: flex; flex-direction: column; max-height: 260px; overflow: auto; gap: 6px; margin-top: 12px; }
.duplicate-actions { display: flex; justify-content: flex-end; gap: 8px; margin-top: 18px; }
</style>
