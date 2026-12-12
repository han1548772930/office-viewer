<script setup lang="ts">
import { type PrintSheetOption } from '../../features/sheet-print/sheet-print-workbook-choice.ts'
import { computed, ref, watch } from 'vue'
import { Alert, Button, Checkbox, Form, FormItem, InputNumber, Modal, Pagination, Progress, Spin, theme } from 'antdv-next'
import type { SheetPrintSettings as Settings } from '../../domain/sheet-print.ts'
import type { PreparedSheetPrint } from '../../features/sheet-print/sheet-print-preparation.ts'
import SheetPrintSettings from './SheetPrintSettings.vue'
import SheetPrintPagePreview from './SheetPrintPagePreview.vue'
const props = defineProps<{ open: boolean; settings: Settings; prepared?: PreparedSheetPrint; pageIndex: number; busy: boolean; printing: boolean; error: string;
  progress?: { stage: string; completed: number; total: number }; sheets: readonly PrintSheetOption[]; activeSheetId: string; canSave: boolean; ignorePrintArea?: boolean }>()
const emit = defineEmits<{ pending: [value: boolean]; change: [settings: Settings]; cancel: []; confirm: []; save: []; closed: []; 'update:pageIndex': [value: number]; 'update:ignorePrintArea': [value: boolean]; retry: [] }>()
const { token } = theme.useToken()
const zoom = ref(.65), current = computed(() => props.prepared?.plan.pages[props.pageIndex]), pages = computed(() => props.prepared?.plan.pages.length ?? 0),
  selectionOnly = computed(() => props.settings.layout.area === 'CurrentSelection' || props.settings.layout.area === 'AllSelection'),
  percent = computed(() => props.progress?.total ? Math.round(props.progress.completed * 100 / props.progress.total) : 0),
  stage = computed(() => props.progress?.stage === 'layout' ? '计算分页' : props.progress?.stage === 'media' ? '准备字体与媒体' : '绘制打印页面')
const pendingRanges = ref(false)
watch(pendingRanges, value => emit('pending', value), { flush: 'sync' })
watch(() => props.open, open => { if (!open) pendingRanges.value = false })
</script>
<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="open" title="打印设置" :width="1400" :mask="{ closable: false }" :keyboard="!printing" :focus-trigger-after-close="false" :styles="{ body: { padding: 0 } }" @cancel="emit('cancel')">
    <div class="sheet-print-dialog">
      <div class="print-preview-column">
        <div class="print-preview-toolbar"><span>{{ pages }} 页</span><Pagination :current="pageIndex + 1" :total="pages" :page-size="1" :show-size-changer="false" size="small" :disabled="busy || printing || !pages" @change="emit('update:pageIndex', $event - 1)" />
          <Form layout="inline"><FormItem label="预览缩放"><InputNumber :value="Math.round(zoom * 100)" :min="25" :max="200" :step="10" @change="$event !== null && (zoom = Number($event) / 100)" addon-after="%" /></FormItem></Form></div>
        <Alert v-if="error" type="error" :title="error" show-icon><template #action><Button size="small" :disabled="printing" @click="emit('retry')">重新准备</Button></template></Alert>
        <Progress v-if="busy || printing" :percent="percent" :status="'active'" :format="() => stage" />
        <div class="print-preview-scroll" :aria-busy="busy || printing"><Spin v-if="busy" tip="正在准备真实打印页面" /><SheetPrintPagePreview v-else-if="prepared && current" :prepared="prepared" :page="current" :zoom="zoom" /></div>
      </div>
      <aside class="print-options-column">
        <SheetPrintSettings v-if="open" @pending="pendingRanges = $event" :value="settings" :sheets="sheets" :active-sheet-id="activeSheetId" :disabled="printing" @change="emit('change', $event)">
          <template #print-area-options><FormItem>
            <Checkbox :checked="!selectionOnly && ignorePrintArea" :disabled="printing || selectionOnly" @change="emit('update:ignorePrintArea', $event.target.checked)">忽略打印区域</Checkbox>
          </FormItem></template>
        </SheetPrintSettings>
      </aside>
    </div>
    <template #footer><Button @click="emit('cancel')">取消</Button><Button :disabled="pendingRanges || !canSave || busy || printing" @click="emit('save')">保存页面设置</Button><Button type="primary" :loading="printing" :disabled="pendingRanges || busy || !pages || !!error" @click="emit('confirm')">打印 / 保存为 PDF</Button></template>
  </Modal>
</template>
<style scoped>
.sheet-print-dialog { display: grid; grid-template-columns: minmax(0, 1fr) 370px; height: min(78vh, 1000px); min-height: 380px; }
.print-preview-column { display: flex; flex-direction: column; min-width: 0; background: v-bind('token.colorFillTertiary'); }
.print-preview-toolbar { display: flex; flex-wrap: wrap; gap: 12px; align-items: center; padding: 12px; background: v-bind('token.colorBgContainer'); border-bottom: 1px solid v-bind('token.colorBorderSecondary'); }
.print-preview-scroll { flex: 1; min-height: 0; overflow: auto; padding: 0 16px; }
.print-preview-scroll :deep(.ant-spin) { display: block; margin: 80px auto; }
.print-options-column { overflow: auto; padding: 0 16px 16px; border-inline-start: 1px solid v-bind('token.colorBorderSecondary'); }
@media (max-width: 800px) { .sheet-print-dialog { grid-template-columns: minmax(0, 1fr) 300px; } }
</style>
