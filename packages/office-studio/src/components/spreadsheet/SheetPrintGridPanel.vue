<script setup lang="ts">
import { Alert, Button, Checkbox, Drawer, Form, FormItem, Spin } from 'antdv-next'
import type { SheetPrintSettings as Settings } from '../../domain/sheet-print.ts'
import SheetPrintSettings from './SheetPrintSettings.vue'
defineProps<{ open: boolean; visible: boolean; settings: Settings; pageCount: number; busy: boolean; error: string; canSave: boolean;
  sheets: readonly { id: string; name: string; visible?: boolean }[]; activeSheetId: string }>()
const emit = defineEmits<{ change: [settings: Settings]; close: []; closed: []; print: []; save: []; 'update:visible': [value: boolean] }>()
</script>
<template>
  <Drawer title="打印布局" :open="open" :size="370" :mask="false" :keyboard="true" :focusable="{ focusTriggerAfterClose: false }" :after-open-change="value => { if (!value) emit('closed') }" @close="emit('close')">
    <Form layout="vertical"><FormItem><Checkbox :checked="visible" @change="emit('update:visible', $event.target.checked)">显示分页辅助线</Checkbox></FormItem></Form>
    <p role="status">{{ busy ? '正在计算分页' : `共 ${pageCount} 页` }}</p><Spin v-if="busy" /><Alert v-if="error" type="error" :title="error" show-icon />
    <SheetPrintSettings :value="settings" :sheets="sheets" :active-sheet-id="activeSheetId" @change="emit('change', $event)" />
    <template #footer><div class="print-grid-actions"><Button @click="emit('close')">关闭并隐藏辅助线</Button><Button :disabled="busy || !canSave" @click="emit('save')">保存设置</Button><Button type="primary" @click="emit('print')">打印预览</Button></div></template>
  </Drawer>
</template>
<style scoped>
.print-grid-actions { display: flex; flex-wrap: wrap; gap: 8px; }
</style>
