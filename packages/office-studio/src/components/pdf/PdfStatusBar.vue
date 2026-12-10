<script setup lang="ts">
import WorkbenchZoomInput from '../WorkbenchZoomInput.vue'
import { PDF_MIN_VIEW_PERCENT, PDF_ZOOM_PRESETS, pdfInputPageIndex } from '../../features/pdf/pdf-view-input.ts'
import { handleZoomSliderKey } from '../../platform/dom/zoom-slider-key.ts'
import { nextTick, onBeforeUnmount, ref, watch } from 'vue'
import { Button, Form, FormItem, InputNumber, Select, Slider, Tooltip, theme } from 'antdv-next'
import { Minus, PanelLeft, Plus } from 'lucide-vue-next'

const props = defineProps<{ owner: unknown; getZoomOwner: () => unknown; labelChoices?: { label: string; value: string }[]; pageId?: string; index: number; count: number; percentage: number; zoomDisabled?: boolean; zoomInDisabled?: boolean; zoomOutDisabled?: boolean
  navigationDisabled?: boolean; sidebarDisabled?: boolean; sidebarOpen: boolean; sidebarVisible: boolean }>()
const emit = defineEmits<{ navigate: [index: number]; navigateLabel: [pageId: string]; zoom: [value: number]; zoomStep: [delta: number]; sidebar: [] }>()
const { token } = theme.useToken()
const number = ref<number | string | null>(1)
const composing = ref(false)
let pageTimer: ReturnType<typeof setTimeout> | undefined
let dirty = false
let editVersion = 0
function resetNumber(): void {
  clearTimeout(pageTimer)
  dirty = false
  editVersion++
  number.value = props.index + 1
}

watch([() => props.owner, () => props.index], resetNumber, { immediate: true, flush: 'sync' })
watch(() => props.owner, () => { composing.value = false }, { flush: 'sync' })

function editNumber(value: number | string | null): void {
  editVersion++
  dirty = true
  number.value = value
  schedulePageCommit()
}

function schedulePageCommit() {
  clearTimeout(pageTimer)
  if (dirty && !composing.value) pageTimer = setTimeout(commit, 500)
}
watch(composing, schedulePageCommit, { flush: 'sync' })
watch(() => props.navigationDisabled, resetNumber, { flush: 'sync' })
onBeforeUnmount(() => clearTimeout(pageTimer))
function commit(event?: KeyboardEvent): void {
  if (composing.value || event?.isComposing || event?.keyCode === 229) return
  event?.preventDefault()
  if (!dirty) return
  clearTimeout(pageTimer)
  const index = pdfInputPageIndex(number.value, props.count)
  // Consume before dispatch: listeners can blur the input synchronously.
  dirty = false
  const version = editVersion
  if (!props.navigationDisabled && index !== undefined && index !== props.index) emit('navigate', index)
  if (editVersion === version) void nextTick(() => {
    if (editVersion === version) resetNumber()
  })
}

function onZoomKey(event: KeyboardEvent): void {
  handleZoomSliderKey(event, props.percentage, props.zoomDisabled, value => emit('zoom', Math.max(PDF_MIN_VIEW_PERCENT, value)))
}
</script>

<template>
  <footer class="pdf-status" aria-label="PDF 状态栏">
    <Form layout="inline" class="pdf-status-pages" @finish="commit()" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem><InputNumber :value="number" @update:value="editNumber" size="small" :controls="false" :min="1" :max="count" :precision="0"
        aria-label="跳转页码" :disabled="navigationDisabled" @press-enter="commit" @blur="commit()" /></FormItem>
      <span class="pdf-count">/ {{ count }}</span>
      <FormItem v-if="labelChoices"><Select class="pdf-status-label" aria-label="按页面标签跳转" size="small" :value="pageId" :options="labelChoices"
        :virtual="labelChoices.length > 80" show-search option-filter-prop="label" :disabled="navigationDisabled"
        @update:value="id => { if (!navigationDisabled && typeof id === 'string' && labelChoices?.some(choice => choice.value === id)) emit('navigateLabel', id) }" /></FormItem>
    </Form>
    <div class="pdf-status-zoom" @keydown.capture="onZoomKey">
      <Button type="text" size="small" title="缩小" aria-label="缩小" :disabled="zoomDisabled || zoomOutDisabled || percentage <= PDF_MIN_VIEW_PERCENT" @click="emit('zoomStep', -10)"><template #icon><Minus :size="15" /></template></Button>
      <Tooltip title="重置缩放">
        <Button type="text" size="small" aria-label="重置缩放" :disabled="zoomDisabled" @click="emit('zoom', 100)">{{ percentage }}%</Button>
      </Tooltip>
      <Form layout="inline"><FormItem><Slider class="pdf-zoom-slider" :min="PDF_MIN_VIEW_PERCENT" :max="400" :step="1" :value="percentage" :disabled="zoomDisabled"
        aria-label-for-handle="PDF 缩放" :tooltip="{ formatter: (value?: number) => `${value}%` }"
        @change="value => { if (typeof value === 'number') emit('zoom', value) }" /></FormItem></Form>
      <Button type="text" size="small" title="放大" aria-label="放大" :disabled="zoomDisabled || zoomInDisabled || percentage >= 400" @click="emit('zoomStep', 10)"><template #icon><Plus :size="15" /></template></Button>
      <WorkbenchZoomInput :get-owner="getZoomOwner" :value="percentage" :presets="PDF_ZOOM_PRESETS" :disabled="zoomDisabled" label="PDF 缩放百分比" @change="value => emit('zoom', Math.max(PDF_MIN_VIEW_PERCENT, value))" />
      <Tooltip v-if="sidebarVisible" :title="sidebarOpen ? '隐藏页面导航' : '打开页面导航'">
        <Button type="text" size="small" aria-label="页面导航" :aria-pressed="sidebarOpen" :disabled="sidebarDisabled" @click="emit('sidebar')"><template #icon><PanelLeft :size="15" /></template></Button>
      </Tooltip>
    </div>
  </footer>
</template>

<style scoped>
.pdf-status { display: flex; min-height: 36px; align-items: center; justify-content: space-between; gap: 2px 8px; flex-wrap: wrap; padding-inline: 20px; border-top: 1px solid v-bind('token.colorBorderSecondary'); }
.pdf-status-zoom { display: flex; flex-wrap: wrap; }
.pdf-status-pages, .pdf-status-zoom { align-items: center; gap: 4px; }
.pdf-status :deep(.ant-form-item) { margin: 0; }
.pdf-status-pages :deep(.ant-input-number) { width: 40px; }
.pdf-status-label { width: clamp(90px, 12vw, 160px); }
.pdf-zoom-slider { width: clamp(60px, 12vw, 126px); }
.pdf-count { color: v-bind('token.colorTextSecondary'); font-size: 12px; white-space: nowrap; }
</style>
