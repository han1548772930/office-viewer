<script setup lang="ts">
import { Button, Form, FormItem, Modal, Select, Space } from 'antdv-next'
import { computed, ref, watch } from 'vue'
import type { SheetLegacyQueryTarget } from '../../features/sheet-workbench/sheet-legacy-queries.ts'
import { dataPanelAddress } from '../../features/sheet-sort-filter/sheet-data-panel-state.ts'

const props = defineProps<{ open: boolean; busy: boolean; error: string; status: string; options: SheetLegacyQueryTarget[] }>()
const emit = defineEmits<{ refresh: [name: string]; close: []; closed: [] }>()
const name = ref<string>(), selected = computed(() => props.options.find(item => item.name === name.value))
const choices = computed(() => props.options.map(item => ({ label: item.name, value: item.name })))
watch([() => props.open, choices], ([open, options]) => {
  if (!open) name.value = undefined
  else if (!options.some(item => item.value === name.value)) name.value = options[0]?.value
}, { immediate: true })
function submit(): void { if (!props.busy && selected.value?.range) emit('refresh', selected.value.name) }
</script>

<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="open" title="刷新旧版查询表" :footer="null" :mask="{ closable: !busy }" :keyboard="!busy" @cancel="emit('close')" >
    <Form layout="vertical" :disabled="busy" @finish="submit">
      <FormItem label="查询表" name="query"><Select v-model:value="name" aria-label="查询表" :options="choices" /></FormItem>
      <p v-if="selected?.range">将用宿主授权的数据源覆盖 {{ dataPanelAddress(selected.range) }} 的数据，不移动单元格。</p>
      <p v-if="error" role="alert">{{ error }}</p>
      <p v-if="status" role="status">{{ status }}</p>
      <FormItem>
        <Button type="primary" html-type="submit" :disabled="!selected?.range" :loading="busy">刷新</Button>
      </FormItem>
    </Form>
    <Space><Button @click="emit('close')">{{ busy ? '取消刷新' : '关闭' }}</Button></Space>
  </Modal>
</template>
