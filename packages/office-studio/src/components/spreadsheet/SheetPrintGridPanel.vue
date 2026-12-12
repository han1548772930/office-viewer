<script setup lang="ts">
import { type PrintSheetOption } from '../../features/sheet-print/sheet-print-workbook-choice.ts'
import { ref, watch } from 'vue'
import { Alert, Button, Checkbox, Drawer, Form, FormItem, Spin } from 'antdv-next'
import type { SheetPrintSettings as Settings } from '../../domain/sheet-print.ts'
import SheetPrintSettings from './SheetPrintSettings.vue'
const props = defineProps<{ open: boolean; visible: boolean; printing: boolean; settings: Settings; pageCount: number; busy: boolean; error: string; canSave: boolean;
  sheets: readonly PrintSheetOption[]; activeSheetId: string }>()
const emit = defineEmits<{ pending: [value: boolean]; change: [settings: Settings]; close: []; closed: []; print: []; save: []; 'update:visible': [value: boolean] }>()
const pendingRanges = ref(false)
watch(pendingRanges, value => emit('pending', value), { flush: 'sync' })
watch(() => props.open, open => { if (!open) pendingRanges.value = false })
</script>
<template>
  <Drawer title="打印布局" :open="open" :size="312" :mask="false" :keyboard="true" :focusable="{ focusTriggerAfterClose: false }" :after-open-change="value => { if (!value) emit('closed') }" @close="emit('close')">
    <Form layout="vertical"><FormItem><Checkbox :checked="visible" @change="emit('update:visible', $event.target.checked)">显示分页辅助线</Checkbox></FormItem></Form>
    <p role="status">{{ busy ? '正在计算分页' : `共 ${pageCount} 页` }}</p><Spin v-if="busy" /><Alert v-if="error" type="error" :title="error" show-icon />
    <SheetPrintSettings v-if="open" :disabled="printing" @pending="pendingRanges = $event" :value="settings" :sheets="sheets" :active-sheet-id="activeSheetId" @change="emit('change', $event)" />
    <template #footer><div class="print-grid-actions"><Button @click="emit('close')">关闭并隐藏辅助线</Button><Button :disabled="printing || pendingRanges || busy || !canSave" @click="emit('save')">保存设置</Button><Button type="primary" :disabled="printing || pendingRanges" @click="emit('print')">打印预览</Button></div></template>
  </Drawer>
</template>
<style scoped>
.print-grid-actions { display: flex; flex-wrap: wrap; gap: 8px; }
</style>
