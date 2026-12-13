<script setup lang="ts">
import { computed, defineAsyncComponent, nextTick, onDeactivated, onUnmounted, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Modal, Spin } from 'antdv-next'
import { Check } from 'lucide-vue-next'
import { applyDocumentChartEmbeddedWorkbook, documentChartSheetNames, openDocumentChartEmbeddedWorkbook } from '../../features/document/charts/document-chart-workbook-refresh'
import { createOfficeParserClient, type OfficeParserClient } from '../../services/wasmAdapter'
import { createOfficeWriterClient, type OfficeWriterClient } from '../../services/exportService'
import type { OfficeStudio } from '../../api/office-studio'
import type { DocumentDrawingChartDTO } from '../../domain/document-charts'
import type { DocumentPermissionAction } from '../../domain/model'
import type { OfficeDirection } from '../../i18n/regional-settings'
import type { RibbonVariant } from '../../platform/ribbon/ribbon-schema'
import type { WorkbenchThemeService } from '../../platform/workbench-theme-service'
import type { ExcelWorkbookView } from '../../services/excelViewAdapter'
import { assertDocumentChartGridSheet, createDocumentChartGridWorkbook, readDocumentChartGridWorkbook } from '../../features/document/charts/document-chart-grid'
import type { SheetClipboardPermissionEvaluator } from '../../features/sheet-workbench/sheet-clipboard-capabilities'

interface GridEditor {
  owner: OfficeStudio
  studio: OfficeStudio
  unitId: string
  sheetId: string
  chart: DocumentDrawingChartDTO
  originalSheets?: ReadonlyMap<string, string>
  assertCurrent(): void
}

const props = defineProps<{
  open: boolean
  embedded?: boolean
  unitId?: string
  parserFactory?: () => OfficeParserClient
  writerFactory?: () => OfficeWriterClient
  chart?: DocumentDrawingChartDTO
  disabled?: boolean
  userId: string
  locale?: string
  region?: string
  direction?: OfficeDirection
  themeService?: WorkbenchThemeService
  ribbonVariant?: RibbonVariant
  assertAccess(action: DocumentPermissionAction): void
}>()
const emit = defineEmits<{ 'update:open': [open: boolean]; apply: [chart: DocumentDrawingChartDTO]; closed: [] }>()
const ExcelWorkbench = defineAsyncComponent(() => import('../ExcelWorkbench.vue'))
const editor = ref<{ save(): Promise<void> }>()
const grid = shallowRef<GridEditor>()
const loading = ref(false), saving = ref(false), composing = ref(false), error = ref('')
const workbook = computed(() => grid.value?.studio.getWorkbookModel(grid.value.unitId))
let generation = 0
let pending: AbortController | undefined
let adopting: Promise<void> | undefined

function release(): void {
  const previous = grid.value
  grid.value = undefined
  if (previous) void nextTick(() => { previous.studio.dispose(); previous.owner.dispose() })
}

function stop(): void {
  generation++
  pending?.abort()
  pending = undefined
  adopting = undefined
  saving.value = false
  loading.value = false
  composing.value = false
  release()
}

function errorMessage(reason: unknown, fallback: string): string {
  return reason instanceof Error ? reason.message : fallback
}

async function openGrid(chart: DocumentDrawingChartDTO, userId: string): Promise<void> {
  const request = generation
  const assertCurrent = () => {
    if (request !== generation || !props.open || props.disabled || props.chart !== chart || props.userId !== userId) {
      throw new Error('图表数据来源或权限已变化。')
    }
    props.assertAccess('edit')
  }
  loading.value = true
  let owner: OfficeStudio | undefined
  try {
    assertCurrent()
    const { OfficeStudio: TemporaryStudio } = await import('../../api/office-studio')
    assertCurrent()
    const unitId = 'document-chart-data-' + crypto.randomUUID()
    const embedded = props.embedded
    const abort = pending = new AbortController()
    const source = embedded ? { ...await openDocumentChartEmbeddedWorkbook(chart, props.parserFactory ?? createOfficeParserClient,
      { assertCurrent, signal: abort.signal, unitId: props.unitId, baseRevision: chart.revision }), id: unitId }
      : createDocumentChartGridWorkbook(chart.data, unitId)
    assertCurrent()
    const originalSheets = embedded ? documentChartSheetNames(source) : undefined
    owner = new TemporaryStudio({ workbook: source, currentUserId: userId, locale: props.locale, region: props.region,
      theme: props.themeService?.currentTheme.value, darkMode: props.themeService?.darkMode.value })
    owner.regionalSettings.setDirection(props.direction)
    const sheetId = source.activeSheetId
    owner.registerContentReadGuard(unitId, assertCurrent)
    owner.registerContentWriteGuard(unitId, candidate => {
      assertCurrent()
      if (adopting) throw new Error('正在写入嵌入工作簿。')
      if (!embedded && candidate?.kind === 'workbook') assertDocumentChartGridSheet(candidate, sheetId)
    })
    owner.registerOutputPermissionGuard(unitId, action => { assertCurrent(); props.assertAccess(action) },
      () => { assertCurrent(); props.assertAccess('copy') })
    const studio = owner.createWorkbenchContext(unitId, { readOnly: () => {
      try { assertCurrent(); return false } catch { return true }
    } })
    grid.value = { owner, studio, unitId, sheetId, chart, assertCurrent, originalSheets }
  } catch (reason) {
    owner?.dispose()
    if (request === generation) error.value = errorMessage(reason, '打开图表数据失败。')
  } finally {
    if (request === generation) loading.value = false
  }
}

watch(() => [props.open, props.chart, props.userId, props.disabled, props.embedded, props.parserFactory, props.writerFactory, props.unitId] as const, ([open, chart, userId, disabled]) => {
  stop()
  error.value = ''
  if (!open || !chart) return
  if (disabled) emit('update:open', false)
  else void openGrid(chart, userId)
}, { immediate: true })

watch(() => [props.themeService?.currentTheme.value, props.themeService?.darkMode.value, props.locale, props.region, props.direction] as const,
  ([theme, dark, locale, region, direction]) => {
    const owner = grid.value?.owner
    if (!owner) return
    if (theme) owner.workbenchTheme.setTheme(theme)
    if (dark !== undefined) owner.workbenchTheme.toggleDarkMode(dark)
    if (locale) owner.regionalSettings.setLocale(locale)
    if (region) owner.regionalSettings.setRegion(region)
    owner.regionalSettings.setDirection(direction)
  })

const clipboardPermission: SheetClipboardPermissionEvaluator = request => {
  if (request.point !== 'copy') return true
  const target = grid.value
  if (!target) return false
  try { target.studio.assertCanCopyContent(target.unitId); return true } catch { return false }
}

function guardCopy(event: ClipboardEvent): void {
  const target = grid.value
  if (!target) return
  try { target.studio.assertCanCopyContent(target.unitId) }
  catch { event.preventDefault(); event.stopPropagation() }
}

function keydown(event: KeyboardEvent): void {
  if (event.defaultPrevented || event.isComposing || event.keyCode === 229 || event.altKey
    || !(event.ctrlKey || event.metaKey) || event.key.toLowerCase() !== 's') return
  event.preventDefault()
  void save()
}

function replaceFromView(next: ExcelWorkbookView): void {
  const target = grid.value
  if (!target) return
  try {
    target.assertCurrent()
    target.studio.editor.replaceWorkbookFromView(next, target.studio.regionalSettings.region.value)
  } catch (reason) { error.value = errorMessage(reason, '数据编辑未应用。') }
}

function acceptWorkbook(): void {
  if (adopting) return
  const target = grid.value
  if (!target) return
  if (!props.embedded) { void adoptWorkbook(target); return }
  saving.value = true
  const task = Promise.resolve().then(() => adoptWorkbook(target))
  adopting = task
  void task.finally(() => {
    if (adopting === task) { adopting = undefined; saving.value = false }
  })
}

async function adoptWorkbook(target: GridEditor): Promise<void> {
  try {
    target.assertCurrent()
    if (!target.studio.editor.history.isDirty(target.unitId)) { cancel(); return }
    const model = target.studio.getWorkbookModel(target.unitId)
    if (!model) throw new Error('图表数据工作簿已关闭。')
    const region = target.studio.regionalSettings.region.value
    const chart = props.embedded ? await applyDocumentChartEmbeddedWorkbook(target.chart, model,
      props.parserFactory ?? createOfficeParserClient, props.writerFactory ?? createOfficeWriterClient, region,
      { assertCurrent: target.assertCurrent, originalSheets: target.originalSheets, signal: pending?.signal, unitId: props.unitId, baseRevision: target.chart.revision })
      : readDocumentChartGridWorkbook(target.chart, model, target.sheetId, region)
    target.assertCurrent()
    emit('apply', chart)
    cancel()
  } catch (reason) { if (grid.value === target) error.value = errorMessage(reason, '图表数据未应用。') }
}

async function save(): Promise<void> {
  const target = grid.value, input = editor.value
  if (!target || !input || saving.value || composing.value) return
  error.value = ''
  saving.value = true
  try {
    target.assertCurrent()
    await input.save()
    await adopting
    if (grid.value === target && props.open && !error.value) error.value = '请先完成当前单元格编辑。'
  } catch (reason) { if (grid.value === target) error.value = errorMessage(reason, '图表数据未应用。') }
  finally { if (grid.value === target) saving.value = false }
}

function cancel(): void {
  stop()
  emit('update:open', false)
}

onDeactivated(cancel)
onUnmounted(stop)
</script>

<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="open" :title="embedded ? '编辑嵌入工作簿' : '编辑图表数据'" :width="'min(1200px, calc(100vw - 24px))'" centered :mask-closable="false" :keyboard="!composing"
    :destroy-on-hidden="true" :focus-trigger-after-close="false" :styles="{ body: { padding: 0 } }" @cancel="cancel">
    <div class="document-chart-data-grid" data-document-chart-data-grid data-office-embedding-boundary @keydown.capture="keydown" @keydown.stop
      @compositionstart.capture="composing = true" @compositionend.capture="composing = false" @copy.capture="guardCopy" @cut.capture="guardCopy">
      <Alert v-if="error" :message="error" type="error" show-icon />
      <Spin v-if="loading" class="document-chart-data-loading" />
      <ExcelWorkbench v-else-if="grid && workbook" :key="grid.unitId" ref="editor" class="document-chart-data-workbench"
        :studio-workbook-model="workbook" :studio="grid.studio" :ribbon-variant="ribbonVariant"
        :can-undo="grid.studio.editor.canUndo" :can-redo="grid.studio.editor.canRedo" :clipboard-permission="clipboardPermission"
        @update:model-value="replaceFromView" @save="acceptWorkbook" @undo="grid.studio.undo('workbook', grid.unitId)"
        @redo="grid.studio.redo('workbook', grid.unitId)" @notify="error = $event.message" />
    </div>
    <template #footer>
      <Button @click="cancel">取消</Button>
      <Button type="primary" :disabled="!editor || composing" :loading="saving" @click="save">
        <template #icon><Check :size="14" /></template>采用数据
      </Button>
    </template>
  </Modal>
</template>

<style scoped>
.document-chart-data-grid { display: flex; flex-direction: column; height: min(72dvh, 760px); min-height: 260px; overflow: hidden; }
.document-chart-data-loading { margin: auto; }
.document-chart-data-workbench { flex: 1; min-width: 0; min-height: 0; }
</style>
