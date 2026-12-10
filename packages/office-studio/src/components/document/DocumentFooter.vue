<script setup lang="ts">
import WorkbenchZoomInput from '../WorkbenchZoomInput.vue'
import { handleZoomSliderKey } from '../../platform/dom/zoom-slider-key.ts'
import { ChartNoAxesColumn, ChevronLeft, ChevronRight, Maximize, Minus, Plus } from 'lucide-vue-next'
import { Button, Popover, Progress, Slider, Spin, Tooltip, theme } from 'antdv-next'
import { computed, onBeforeUnmount, ref, watch } from 'vue'
import type { DocumentPhysicalStatistics, DocumentTextStatistics } from '../../features/document/services/document-statistics'
import type { DocumentPreparationProgress } from '../../features/document/layout/document-text-preparation'
import { DOCUMENT_ZOOM_SHORTCUTS } from '../../features/document/services/document-zoom'

const props = defineProps<{
  activePage: number
  pageCount?: number
  showPages: boolean
  locale: string
  viewingSelection: boolean
  documentStatistics?: DocumentTextStatistics
  selectionStatistics?: DocumentTextStatistics
  physicalStatistics?: DocumentPhysicalStatistics
  statisticsPending: boolean
  layoutPending?: 'fonts' | 'layout'
  layoutProgress?: DocumentPreparationProgress
  getZoomOwner: () => unknown
  zoom: number
  zoomDisabled?: boolean
  modified: boolean
  focusMode: boolean
}>()
const emit = defineEmits<{ navigate: [direction: -1 | 1]; zoom: [value: number]; 'exit-focus': []; 'statistics-open': [open: boolean] }>()
const { token } = theme.useToken()
const footerStyle = computed(() => ({ '--document-footer-border': token.value.colorBorderSecondary,
  '--document-footer-text': token.value.colorTextSecondary, '--document-footer-background': token.value.colorBgContainer,
  '--document-footer-disabled': token.value.colorTextDisabled, '--document-footer-warning': token.value.colorWarningText }))
const statisticsOpen = ref(false), layoutProgressVisible = ref(false)
watch(statisticsOpen, open => emit('statistics-open', open))
onBeforeUnmount(() => { if (statisticsOpen.value) emit('statistics-open', false) })
watch(() => !!props.layoutPending, (pending, _, cleanup) => {
  layoutProgressVisible.value = false
  if (!pending) return
  const timer = globalThis.setTimeout(() => { layoutProgressVisible.value = true }, 2_000)
  cleanup(() => globalThis.clearTimeout(timer))
}, { immediate: true })
const numbers = computed(() => new Intl.NumberFormat(props.locale))
const format = (value?: number) => value === undefined ? '—' : numbers.value.format(value)
const layoutStageLabels = { fonts: '正在准备字体', math: '正在排版公式', bidi: '正在分析文字方向', shaping: '正在塑形文字',
  pagination: '正在排版正文', 'table-widths': '正在测量表格列宽', 'table-cells': '正在排版表格单元格',
  'paragraph-text': '正在测量段落文字', 'paragraph-lines': '正在排版段落行' }
const layoutStatusLabel = computed(() => props.layoutProgress ? layoutStageLabels[props.layoutProgress.phase]
  : props.layoutPending === 'fonts' ? layoutStageLabels.fonts : '正在排版')
const layoutPercent = computed(() => props.layoutProgress
  ? Math.floor(props.layoutProgress.completed / props.layoutProgress.total * 100) : 0)
const displayedStatistics = computed(() => props.viewingSelection ? props.selectionStatistics : props.documentStatistics)
const statisticsLabel = computed(() => props.viewingSelection
  ? `已选 ${format(props.selectionStatistics?.words)} / ${format(props.documentStatistics?.words)} 个字词`
  : `${format(props.documentStatistics?.words)} 个字词`)
const pageLabel = computed(() => props.showPages && props.pageCount
  ? `第 ${format(Math.min(props.activePage + 1, props.pageCount))} 页，共 ${format(props.pageCount)} 页` : undefined)
const statisticsRows = computed(() => {
  const statistics = displayedStatistics.value
  return [
    ...(props.showPages ? [{ label: '页数', value: props.physicalStatistics?.pages }] : []),
    { label: '字词数', value: statistics?.words },
    { label: '字符数（不含空格）', value: statistics?.charactersWithoutSpaces },
    { label: '字符数（含空格）', value: statistics?.charactersWithSpaces },
    { label: '段落数', value: statistics?.paragraphs },
    { label: '行数', value: props.physicalStatistics?.lines },
    { label: '非亚洲语言字词', value: statistics?.nonAsianWords },
    { label: '亚洲字符和韩文词', value: statistics?.asianCharactersAndKoreanWords },
  ]
})
function onZoomKey(event: KeyboardEvent): void {
  handleZoomSliderKey(event, props.zoom, props.zoomDisabled, value => emit('zoom', value))
}
</script>

<template>
  <footer class="document-statusbar" :style="footerStyle" aria-label="文档状态栏">
    <div class="status-left">
      <Popover v-model:open="statisticsOpen" trigger="click" placement="topLeft" destroy-on-hidden>
        <template #title>文档统计 · {{ viewingSelection ? '选区' : '全文' }}</template>
        <template #content>
          <dl class="document-statistics-rows" aria-label="文档统计" :aria-busy="statisticsPending">
            <div v-for="{ label, value } in statisticsRows" :key="label"><dt>{{ label }}</dt><dd>{{ format(value) }}</dd></div>
          </dl>
        </template>
        <Button type="text" size="small" class="statistics-trigger" aria-label="文档统计" aria-haspopup="dialog" :aria-expanded="statisticsOpen"
          :title="statisticsOpen ? undefined : '查看文档统计'" @mousedown.prevent>
          <ChartNoAxesColumn :size="14" aria-hidden="true" />
          <span v-if="pageLabel" class="page-status">{{ pageLabel }}</span>
          <span class="statistics-label">{{ statisticsLabel }}</span>
          <Spin v-if="statisticsPending" size="small" aria-hidden="true" />
        </Button>
      </Popover>
      <span class="status-divider" aria-hidden="true"></span>
      <span class="save-status" :class="{ modified }" role="status">{{ modified ? '未保存更改' : '无未保存更改' }}</span>
    </div>
    <div v-if="layoutProgressVisible && layoutPending" class="layout-progress" :data-layout-phase="layoutProgress?.phase">
      <Progress v-if="layoutProgress" size="small" :percent="layoutPercent" :show-info="false" class="layout-progress-meter"
        :aria-label="layoutStatusLabel" :aria-valuetext="`${format(layoutProgress.completed)} / ${format(layoutProgress.total)}`" />
      <Spin v-else size="small" aria-hidden="true" />
      <span role="status" aria-live="polite">{{ layoutStatusLabel }}</span>
      <span v-if="layoutProgress" aria-hidden="true">{{ format(layoutProgress.completed) }} / {{ format(layoutProgress.total) }}</span>
    </div>
    <div class="status-right" @keydown.capture="onZoomKey">
      <Tooltip v-if="focusMode" title="退出专注模式"><Button type="text" aria-label="退出专注模式" @click="emit('exit-focus')"><Maximize :size="15" /></Button></Tooltip>
      <Tooltip v-if="showPages" title="上一页"><Button type="text" aria-label="上一页" :disabled="!pageCount || activePage <= 0" @click="emit('navigate', -1)"><ChevronLeft :size="15" /></Button></Tooltip>
      <Tooltip v-if="showPages" title="下一页"><Button type="text" aria-label="下一页" :disabled="!pageCount || activePage >= pageCount - 1" @click="emit('navigate', 1)"><ChevronRight :size="15" /></Button></Tooltip>
      <span v-if="showPages" class="status-divider" aria-hidden="true"></span>
      <Tooltip title="缩小"><Button type="text" aria-label="缩小" :disabled="zoomDisabled || zoom <= 10" @click="emit('zoom', Math.max(10, zoom - 10))"><Minus :size="14" /></Button></Tooltip>
      <Slider class="status-zoom" :min="10" :max="400" :step="1" :value="zoom" :disabled="zoomDisabled" :tooltip="{ formatter: (value?: number) => `${value}%` }" aria-label="缩放比例" aria-label-for-handle="缩放比例" @change="value => { if (typeof value === 'number') emit('zoom', value) }" />
      <Tooltip title="放大"><Button type="text" aria-label="放大" :disabled="zoomDisabled || zoom >= 400" @click="emit('zoom', Math.min(400, zoom + 10))"><Plus :size="14" /></Button></Tooltip>
      <WorkbenchZoomInput :get-owner="getZoomOwner" :value="zoom" :presets="DOCUMENT_ZOOM_SHORTCUTS" :disabled="zoomDisabled"
        label="文档缩放" @change="value => emit('zoom', value)" />
    </div>
  </footer>
</template>

<style scoped>
.document-statusbar { box-sizing: border-box; flex: 0 0 36px; min-width: 0; height: 36px; display: flex; align-items: center; justify-content: space-between; gap: 10px; padding: 0 12px; border-top: 1px solid var(--document-footer-border); color: var(--document-footer-text); background: var(--document-footer-background); font-size: 12px; }
.status-left, .status-right { display: flex; align-items: center; gap: 8px; min-width: 0; }
.status-left { overflow: hidden; }
.page-status, .statistics-label, .save-status { white-space: nowrap; }
.statistics-trigger { min-width: 0; color: var(--document-footer-text); }
.statistics-trigger :deep(.ant-btn-content) { display: flex; align-items: center; gap: 6px; min-width: 0; }
.statistics-label { overflow: hidden; text-overflow: ellipsis; }
.document-statistics-rows { display: grid; gap: 6px; min-width: 225px; margin: 0; }
.document-statistics-rows div { display: flex; justify-content: space-between; gap: 18px; }
.document-statistics-rows dd { margin: 0; font-variant-numeric: tabular-nums; }
.layout-progress { display: flex; align-items: center; gap: 6px; min-width: 0; white-space: nowrap; pointer-events: none; }
.layout-progress-meter { flex: 0 0 38px; width: 38px; }
.status-divider { flex: 0 0 1px; width: 1px; height: 14px; background: var(--document-footer-border); }
.status-right { flex-shrink: 0; gap: 2px; }
.status-right :deep(.ant-btn) { display: grid; place-items: center; width: 24px; height: 24px; padding: 0; color: var(--document-footer-text); }
.status-right :deep(.ant-btn:disabled) { color: var(--document-footer-disabled); }
.status-right :deep(.status-zoom) { width: 90px; margin: 0 5px; }
.save-status { margin-left: 4px; color: var(--document-footer-text); }
.save-status.modified { color: var(--document-footer-warning); }
@media (max-width: 900px) { .save-status { display: none; } }
@media (max-width: 650px) { .document-statusbar { gap: 6px; padding: 0 6px; font-size: 11px; } .status-left { gap: 5px; } .status-zoom { display: none; } .status-right { gap: 0; } .layout-progress span { max-width: 65px; overflow: hidden; text-overflow: ellipsis; } }
</style>
