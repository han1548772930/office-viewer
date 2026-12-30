<script setup lang="ts">
import WorkbenchZoomInput from '../WorkbenchZoomInput.vue'
import WorkbenchZoomSlider from '../WorkbenchZoomSlider.vue'
import { ChartNoAxesColumn, ChevronLeft, ChevronRight, Maximize, Minus, Plus } from 'lucide-vue-next'
import { Button, Popover, Progress, Spin, Tooltip, theme } from 'antdv-next'
import { computed, inject, onBeforeUnmount, ref, watch } from 'vue'
import type { DocumentPhysicalStatistics, DocumentTextStatistics } from '../../features/document/services/document-statistics'
import type { DocumentPreparationProgress } from '../../features/document/layout/document-text-preparation'
import { DOCUMENT_ZOOM_SHORTCUTS } from '../../features/document/services/document-zoom'
import { documentFooterLocales } from '../../i18n/docs/locales/document-footer'
import { documentFooterExtensionLocales } from '../../i18n/docs/locales/document-footer-extensions'
import { OfficeDirectionKey, type OfficeTranslator } from '../../i18n/office-i18n'
import { officeLocaleDirection, type OfficeDirection, type OfficeLocale } from '../../i18n/regional-settings'

const props = defineProps<{
  activePage: number
  /** null means the viewport has not resolved an accurate physical page. */
  currentPage?: number | null
  pageCount?: number
  pageNavigationDisabled?: boolean
  showPages: boolean
  locale: string
  region?: string
  direction?: OfficeDirection
  translate?: OfficeTranslator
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
  focusDisabled?: boolean
}>()
const emit = defineEmits<{ navigate: [direction: -1 | 1]; zoom: [value: number]; 'exit-focus': []; 'statistics-open': [open: boolean] }>()
const { token } = theme.useToken()
const inheritedDirection = inject(OfficeDirectionKey, undefined)
const direction = computed(() => props.direction ?? inheritedDirection?.value
  ?? officeLocaleDirection(props.locale.replaceAll('_', '-') as OfficeLocale))
const footerStyle = computed(() => ({ '--document-footer-border': token.value.colorBorderSecondary,
  '--document-footer-text': token.value.colorTextSecondary, '--document-footer-background': token.value.colorBgContainer,
  '--document-footer-strong': token.value.colorText,
  '--document-footer-disabled': token.value.colorTextDisabled, '--document-footer-warning': token.value.colorWarningText }))
const statisticsPopupStyles = { root: { width: '320px', maxWidth: 'calc(100vw - 16px)' }, container: { padding: 0 } }
const statisticsOpen = ref(false), layoutProgressVisible = ref(false)
watch(() => props.getZoomOwner(), () => { statisticsOpen.value = false }, { flush: 'sync' })
watch(statisticsOpen, open => emit('statistics-open', open))
onBeforeUnmount(() => { if (statisticsOpen.value) emit('statistics-open', false) })
watch(() => !!props.layoutPending, (pending, _, cleanup) => {
  layoutProgressVisible.value = false
  if (!pending) return
  const timer = globalThis.setTimeout(() => { layoutProgressVisible.value = true }, 2_000)
  cleanup(() => globalThis.clearTimeout(timer))
}, { immediate: true })
const numbers = computed(() => new Intl.NumberFormat(props.region ?? props.locale))
const format = (value?: number) => value === undefined ? '—' : numbers.value.format(value)
function t(key: string, fallback: string): string {
  const locale = props.locale.replaceAll('_', '-') as OfficeLocale
  const localized = documentFooterLocales[locale]?.[key] ?? documentFooterExtensionLocales[locale]?.[key] ?? fallback
  return props.translate?.(key, localized) ?? localized
}
function message(key: string, fallback: string, ...values: string[]): string {
  return t(key, fallback).replace(/\{(\d+)\}/gu, (placeholder, index: string) => values[Number(index)] ?? placeholder)
}
const statisticsTitle = computed(() => t('docs-ui.statistics.title', '文档统计'))
const statisticsOpenLabel = computed(() => t('docs-ui.statistics.open', '查看文档统计'))
const statisticsScope = computed(() => props.viewingSelection
  ? t('docs-ui.statistics.selection', '当前选区') : t('docs-ui.statistics.document', '整个文档'))
const layoutStatusLabel = computed(() => t('docs-ui.layout.progress', '正在排版文档…'))
const layoutPercent = computed(() => props.layoutProgress
  ? Math.floor(props.layoutProgress.completed / props.layoutProgress.total * 100) : 0)
const displayedStatistics = computed(() => props.viewingSelection ? props.selectionStatistics : props.documentStatistics)
const statisticsLabel = computed(() => props.viewingSelection
  ? message('docs-ui.statistics.selectedWords', '已选 {0} / {1} 个字词', format(props.selectionStatistics?.words), format(props.documentStatistics?.words))
  : message('docs-ui.statistics.wordCount', '{0} 个字词', format(props.documentStatistics?.words)))
const pageLabel = computed(() => {
  const current = props.currentPage === undefined ? props.activePage : props.currentPage
  if (!props.showPages || current === null || !Number.isSafeInteger(current) || current < 0) return undefined
  const total = props.pageCount
  return total !== undefined && Number.isSafeInteger(total) && total > 0
    ? message('docs-ui.statistics.currentPageOfTotal', '第 {0} 页，共 {1} 页', format(Math.min(current + 1, total)), format(total))
    : message('docs-ui.statistics.currentPage', '第 {0} 页', format(current + 1))
})
const statisticsRows = computed(() => {
  const statistics = displayedStatistics.value
  return [
    [
      ...(props.showPages ? [{ label: t('docs-ui.statistics.pages', '页数'), value: props.physicalStatistics?.pages }] : []),
      { label: t('docs-ui.statistics.words', '字词数'), value: statistics?.words },
    ],
    [
      { label: t('docs-ui.statistics.charactersWithoutSpaces', '字符数（不含空格）'), value: statistics?.charactersWithoutSpaces },
      { label: t('docs-ui.statistics.charactersWithSpaces', '字符数（含空格）'), value: statistics?.charactersWithSpaces },
    ],
    [
      { label: t('docs-ui.statistics.paragraphs', '段落数'), value: statistics?.paragraphs },
      { label: t('docs-ui.statistics.lines', '行数'), value: props.physicalStatistics?.lines },
    ],
    [
      { label: t('docs-ui.statistics.nonAsianWords', '非亚洲语言字词'), value: statistics?.nonAsianWords },
      { label: t('docs-ui.statistics.asianCharactersAndKoreanWords', '亚洲字符和韩文词'), value: statistics?.asianCharactersAndKoreanWords },
    ],
  ]
})
const showLoadingPlaceholder = computed(() => props.statisticsPending
  && statisticsRows.value.flat().every(({ value }) => value === undefined || value === 0))
</script>

<template>
  <footer class="document-statusbar" :style="footerStyle" :dir="direction" :aria-label="t('doc.footer.statusbar', '文档状态栏')">
    <div class="status-left">
      <Popover v-model:open="statisticsOpen" trigger="click" :placement="direction === 'rtl' ? 'topRight' : 'topLeft'" :arrow="false"
        :styles="statisticsPopupStyles" :classes="{ root: 'document-statistics-popover' }" destroy-on-hidden>
        <template #content>
          <div class="document-statistics-popup" :style="footerStyle" :dir="direction" role="dialog" :aria-label="statisticsTitle" :aria-busy="statisticsPending">
            <header class="statistics-header">
              <div class="statistics-header-text"><div class="statistics-heading">{{ statisticsTitle }}</div><div class="statistics-scope">{{ statisticsScope }}</div></div>
              <Spin v-if="statisticsPending" size="small" aria-hidden="true" />
            </header>
            <dl class="document-statistics-rows">
              <div v-for="(rows, index) in statisticsRows" :key="index" class="document-statistics-group">
                <div v-for="{ label, value } in rows" :key="label" class="document-statistics-row"><dt>{{ label }}</dt><dd>{{ showLoadingPlaceholder ? '—' : format(value) }}</dd></div>
              </div>
            </dl>
          </div>
        </template>
        <Button type="text" size="small" class="statistics-trigger" :aria-label="statisticsOpenLabel" aria-haspopup="dialog" :aria-expanded="statisticsOpen"
          :title="statisticsOpen ? undefined : statisticsOpenLabel" @mousedown.prevent>
          <ChartNoAxesColumn :size="16" aria-hidden="true" />
          <span v-if="pageLabel" class="page-status">{{ pageLabel }}</span>
          <span class="statistics-label">{{ statisticsLabel }}</span>
          <Spin v-if="statisticsPending" size="small" aria-hidden="true" />
        </Button>
      </Popover>
      <span class="status-divider" aria-hidden="true"></span>
      <span class="save-status" :class="{ modified }" role="status">{{ modified ? t('doc.footer.unsaved', '未保存更改') : t('doc.footer.saved', '无未保存更改') }}</span>
    </div>
    <div v-if="layoutProgressVisible && layoutPending" class="layout-progress" :data-layout-phase="layoutProgress?.phase">
      <Progress v-if="layoutProgress" size="small" :percent="layoutPercent" :show-info="false" class="layout-progress-meter"
        :aria-label="layoutStatusLabel" :aria-valuetext="`${format(layoutProgress.completed)} / ${format(layoutProgress.total)}`" />
      <Spin v-else size="small" aria-hidden="true" />
      <span role="status" aria-live="polite">{{ layoutStatusLabel }}</span>
      <span v-if="layoutProgress" aria-hidden="true">{{ format(layoutProgress.completed) }} / {{ format(layoutProgress.total) }}</span>
    </div>
    <div class="status-right">
      <Tooltip v-if="focusMode" :title="t('doc.footer.exit-focus', '退出专注模式')"><Button type="text" :aria-label="t('doc.footer.exit-focus', '退出专注模式')" :disabled="focusDisabled" @mousedown.prevent @click="emit('exit-focus')"><Maximize :size="15" /></Button></Tooltip>
      <Tooltip v-if="showPages" :title="t('doc.footer.previous-page', '上一页')"><Button type="text" :aria-label="t('doc.footer.previous-page', '上一页')" :disabled="pageNavigationDisabled || !pageCount || activePage <= 0" @mousedown.prevent @click="emit('navigate', -1)"><component :is="direction === 'rtl' ? ChevronRight : ChevronLeft" :size="15" /></Button></Tooltip>
      <Tooltip v-if="showPages" :title="t('doc.footer.next-page', '下一页')"><Button type="text" :aria-label="t('doc.footer.next-page', '下一页')" :disabled="pageNavigationDisabled || !pageCount || activePage >= pageCount - 1" @mousedown.prevent @click="emit('navigate', 1)"><component :is="direction === 'rtl' ? ChevronLeft : ChevronRight" :size="15" /></Button></Tooltip>
      <span v-if="showPages" class="status-divider" aria-hidden="true"></span>
      <Tooltip :title="t('doc.footer.zoom-out', '缩小')"><Button type="text" :aria-label="t('doc.footer.zoom-out', '缩小')" :disabled="zoomDisabled || zoom <= 10" @mousedown.prevent @click="emit('zoom', Math.max(10, zoom - 10))"><Minus :size="14" /></Button></Tooltip>
      <WorkbenchZoomSlider class="status-zoom" :get-owner="getZoomOwner" :value="zoom" :disabled="zoomDisabled" :label="t('doc.footer.zoom-ratio', '缩放比例')"
        :reset-label="t('doc.footer.zoom-reset', '重置缩放 (100%)')" :reset-aria-label="t('doc.footer.zoom-reset-aria', '重置缩放为 100%')" @change="value => emit('zoom', value)" />
      <Tooltip :title="t('doc.footer.zoom-in', '放大')"><Button type="text" :aria-label="t('doc.footer.zoom-in', '放大')" :disabled="zoomDisabled || zoom >= 400" @mousedown.prevent @click="emit('zoom', Math.min(400, zoom + 10))"><Plus :size="14" /></Button></Tooltip>
      <WorkbenchZoomInput :get-owner="getZoomOwner" :value="zoom" :presets="DOCUMENT_ZOOM_SHORTCUTS" :disabled="zoomDisabled"
        :label="t('doc.footer.zoom', '文档缩放')" @change="value => emit('zoom', value)" />
    </div>
  </footer>
</template>

<style scoped>
.document-statusbar { box-sizing: border-box; flex: 0 0 36px; min-width: 0; height: 36px; display: flex; align-items: center; justify-content: space-between; gap: 10px; padding: 0 12px; border-top: 1px solid var(--document-footer-border); color: var(--document-footer-text); background: var(--document-footer-background); font-size: 12px; }
.status-left, .status-right { display: flex; align-items: center; gap: 8px; min-width: 0; }
.status-left { overflow: hidden; }
.page-status, .statistics-label, .save-status { white-space: nowrap; }
.statistics-trigger { min-width: 0; height: 28px; padding-inline: 8px; color: var(--document-footer-text); }
.statistics-trigger :deep(.ant-btn-content) { display: flex; align-items: center; gap: 6px; min-width: 0; }
.statistics-label { overflow: hidden; text-overflow: ellipsis; }
.document-statistics-popup { width: 100%; color: var(--document-footer-strong); }
.statistics-header { display: flex; align-items: center; gap: 12px; padding: 12px 16px; border-bottom: 1px solid var(--document-footer-border); }
.statistics-header-text { flex: 1; min-width: 0; text-align: start; }
.statistics-heading { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-size: 14px; font-weight: 600; line-height: 20px; }
.statistics-scope { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-size: 12px; font-weight: 400; line-height: 16px; color: var(--document-footer-text); }
.document-statistics-rows { display: grid; box-sizing: border-box; margin: 0; padding: 8px; }
.document-statistics-group + .document-statistics-group { margin-top: 4px; padding-top: 4px; border-top: 1px solid var(--document-footer-border); }
.document-statistics-row { display: flex; align-items: center; justify-content: space-between; gap: 16px; padding: 4px 8px; border-radius: 6px; font-size: 14px; line-height: 20px; }
.document-statistics-rows dt { flex: 1; min-width: 0; color: var(--document-footer-text); text-align: start; }
.document-statistics-rows dd { flex-shrink: 0; min-width: 48px; margin: 0; font-weight: 600; font-variant-numeric: tabular-nums; text-align: end; }
.layout-progress { display: flex; align-items: center; gap: 6px; min-width: 0; white-space: nowrap; pointer-events: none; }
.layout-progress-meter { flex: 0 0 38px; width: 38px; }
.status-divider { flex: 0 0 1px; width: 1px; height: 14px; background: var(--document-footer-border); }
.status-right { flex-shrink: 0; gap: 2px; }
.status-right :deep(.ant-btn) { display: grid; place-items: center; width: 24px; height: 24px; padding: 0; color: var(--document-footer-text); }
.status-right :deep(.ant-btn:disabled) { color: var(--document-footer-disabled); }
.status-right :deep(.status-zoom) { width: 90px; margin: 0 5px; }
.save-status { margin-inline-start: 4px; color: var(--document-footer-text); }
.save-status.modified { color: var(--document-footer-warning); }
@media (max-width: 900px) { .save-status { display: none; } }
@media (max-width: 650px) { .document-statusbar { gap: 6px; padding: 0 6px; font-size: 11px; } .status-left { gap: 5px; } .status-zoom { display: none; } .status-right { gap: 0; } .layout-progress span { max-width: 65px; overflow: hidden; text-overflow: ellipsis; } }
</style>
