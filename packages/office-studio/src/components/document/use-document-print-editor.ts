import { DocHostKind } from '../../domain/document-kinds'
import type { DocumentDrawingRef } from '../../domain/document-shapes'
import { documentPrintSelectionPlan } from '../../features/document/printing/document-print-selection'
import { captureDocumentPrintDialogInstances, documentPrintDrawings } from '../../features/document/printing/document-print-drawings'
import { computed, onActivated, onDeactivated, onMounted, onUnmounted, ref, shallowRef, watch } from 'vue'
import type { FDocument } from '../../api/facade'
import type { DocumentPrintEditorHandle } from '../../api/document-print-editors'
import type { DocumentModel } from '../../domain/model'
import type { SheetWatermarkModel, SheetWatermarkUser } from '../../domain/sheet-watermark'
import { selectionCollapsed, type DocumentSelection } from '../../features/document/model/document-model'
import type { DocumentAuxiliaryBlockHost } from '../../features/document/model/document-block-host'
import { cloneDocumentSelection } from '../../features/document/model/document-table-selection'
import { resolveDocumentPermission, permissionTargetsForSelection, type DocumentPermissionContext } from '../../features/document/permissions/document-permissions'
import { printDocumentModel, normalizeDocumentPrintSettings, type DocumentPrintSettings } from '../../features/document/services/document-print'
import type { DocumentPrintDialogRequest } from './document-print-dialog-types'
import type { ChartThemeRegistry } from '../../features/charts/chart-theme-registry'

type DrawingInstances = import('../../features/document/printing/document-print-task').DocumentPrintOptions['drawingInstances']
interface Pending { drawingInstances?: DrawingInstances; listSelectionRanges?: DocumentSelection[]; currentPage: number; drawingSelection?: DocumentDrawingRef[]; selectionHost?: DocumentAuxiliaryBlockHost; selection?: DocumentSelection; source: DocumentModel; api?: FDocument; revision?: number; history?: number; input?: number; output?: number; chartThemes?: ChartThemeRegistry; themeRevision: number; user: string; request: DocumentPrintDialogRequest }
export function useDocumentPrintEditor(context: { model(): DocumentModel; listSelectionRanges?(): readonly DocumentSelection[] | undefined; drawings?(): readonly DocumentDrawingRef[]; drawingInstances?(refs: readonly DocumentDrawingRef[]): DrawingInstances; selection?(): { model: DocumentModel; selection: DocumentSelection; host?: DocumentAuxiliaryBlockHost } | undefined; api(): FDocument | undefined; permission(): DocumentPermissionContext;
  composing(): boolean; user(): SheetWatermarkUser; instance(): SheetWatermarkModel | null | undefined; pageIndex(): number; pageCount(): number; focus(): void; chartThemes?(): ChartThemeRegistry | undefined }) {
  const pending = shallowRef<Pending>(), busy = ref(false), error = ref(''), progress = ref('')
  let controller: AbortController | undefined, binding: DocumentPrintEditorHandle | undefined, generation = 0, mounted = false
  const active = ref(true)
  let closedOwner: { api?: FDocument; id?: string } | undefined
  const permitted = () => {
    const source = context.model(), permission = context.permission()
    try { context.api()?.assertCanPrint() } catch { return false }
    return resolveDocumentPermission(source.permissionRules ?? [], permission, 'view').allowed && resolveDocumentPermission(source.permissionRules ?? [], permission, 'print').allowed
  }
  const current = (state: Pending) => pending.value === state && active.value && state.source === context.model() && state.api === context.api()
    && state.user === context.permission().userId && !context.composing() && permitted()
    && state.chartThemes === context.chartThemes?.() && state.themeRevision === (state.chartThemes?.revision.value ?? 0)
    && (!state.api || state.revision === state.api.getModelRevision() && state.history === state.api.getHistoryGeneration()
      && state.input === state.api.getInputState()?.generation && state.output === state.api.outputPermissionGeneration)
  const readonlyReason = computed(() => !pending.value || current(pending.value) ? '' : '文档、主题、权限或输入上下文已变化，请关闭后重新打开打印设置。')
  function cancel() {
    if (pending.value) closedOwner = { api: pending.value.api, id: pending.value.source.id }
    controller?.abort(); controller = undefined; pending.value = undefined; busy.value = false; error.value = ''; progress.value = ''
  }
  function closed() {
    const owner = closedOwner; closedOwner = undefined
    if (active.value && owner?.api === context.api() && owner?.id === context.model().id && !context.composing() && permitted()) context.focus()
  }
  const canOpen = () => active.value && !pending.value && !context.composing() && permitted()
  function open(settings?: Partial<DocumentPrintSettings>): boolean {
    if (!canOpen()) return false
    if (settings !== undefined) normalizeDocumentPrintSettings(settings)
    const copied = settings === undefined ? undefined : { ...settings }
    const source = context.model(), api = context.api(), chartThemes = context.chartThemes?.(), pageCount = Math.max(1, context.pageCount())
    let currentPage = Math.min(pageCount, context.pageIndex() + 1)
    const selected = context.selection?.(), range = selected?.selection
    let selection: DocumentSelection | undefined
    const objects = context.drawings?.(), members = context.listSelectionRanges?.()
    let listSelectionRanges: DocumentSelection[] | undefined
    let drawingSelection: DocumentDrawingRef[] | undefined
    let drawingInstances: DrawingInstances
    if (objects?.length) {
      try {
        const instances = captureDocumentPrintDialogInstances(objects, context.drawingInstances?.(objects), pageCount)
        const occurrence = instances?.values().next().value
        const targetPage = occurrence && selected?.host && selected.host.kind !== DocHostKind.Note ? occurrence.page + 1 : currentPage
        documentPrintDrawings(source, objects, selected?.host, instances, targetPage)
        currentPage = targetPage
        drawingInstances = instances
        drawingSelection = objects.map(({ kind, id }) => ({ kind, id }))
      } catch { /* Invalid object selection must not fall back to a text caret. */ }
    } else if (members && members.length > 1) {
      if (selected) {
        try {
          // Empty list items still own a printable marker. Validate full ranges
          // before allowing a dialog to outlive the input selection.
          documentPrintSelectionPlan(source, undefined, selected.host, currentPage, undefined, members)
          const targets = members.flatMap(member => permissionTargetsForSelection(selected.model, member))
          if ((['view', 'print'] as const).every(action => resolveDocumentPermission(source.permissionRules ?? [], context.permission(), action, targets).allowed)) {
            listSelectionRanges = members.map(member => cloneDocumentSelection(member))
          }
        } catch { /* Never fall through to printing only the active range. */ }
      }
    } else if (selected && range && !selectionCollapsed(range)) {
      try {
        const targets = permissionTargetsForSelection(selected.model, range)
        if (resolveDocumentPermission(source.permissionRules ?? [], context.permission(), 'view', targets).allowed) selection = cloneDocumentSelection(range)
      } catch { /* A stale table range cannot become a print request. */ }
    }
    if (copied?.scope === 'selection' && !selection && !drawingSelection && !listSelectionRanges) return false
    const request = { key: ++generation, name: source.name, pageCount, drawingSelection: !!drawingSelection, canPrintSelection: !!selection || !!drawingSelection || !!listSelectionRanges, auxiliarySelection: !!selected?.host, settings: normalizeDocumentPrintSettings({ startPage: 1, endPage: pageCount, currentPage, ...copied }) }
    pending.value = { source, api, currentPage, drawingInstances, drawingSelection, selection, listSelectionRanges, selectionHost: selected?.host && { ...selected.host }, revision: api?.getModelRevision(), history: api?.getHistoryGeneration(), input: api?.getInputState()?.generation,
      output: api?.outputPermissionGeneration, chartThemes, themeRevision: chartThemes?.revision.value ?? 0, user: context.permission().userId, request }
    error.value = ''; progress.value = ''; return true
  }
  async function print(settings: DocumentPrintSettings): Promise<void> {
    const state = pending.value
    if (!state || busy.value || !current(state)) return
    const task = controller = new AbortController(), user = { ...context.user() }, permission = { ...context.permission() }, instance = context.instance()
    busy.value = true; error.value = ''
    try {
      state.api?.assertCanPrint()
      if (settings.scope === 'selection' && !state.selection && !state.drawingSelection && !state.listSelectionRanges) throw new Error('当前选区不可打印。')
      if (settings.scope === 'selection') settings = { ...settings, currentPage: state.currentPage }
      await printDocumentModel(state.source, { ...(settings.scope === 'selection' ? { drawingSelection: state.drawingSelection, drawingInstances: state.drawingInstances, listSelectionRanges: state.listSelectionRanges, selection: state.selection, selectionHost: state.selectionHost } : {}), computeClientFactory: state.api && (() => state.api!.createComputeClient()), mathWorkerFactory: state.api && (() => state.api!.createAuxiliaryWorker('documentMath')), paginationWorkerFactory: state.api && (() => state.api!.createAuxiliaryWorker('documentPagination')), settings, signal: task.signal, user, permission, instanceWatermark: instance, chartThemes: state.chartThemes,
        isCurrent: () => !task.signal.aborted && current(state),
        onProgress(stage, completed, total) { if (pending.value === state) progress.value = `${({ fonts: '准备字体', layout: '分页', media: '准备图片', render: '绘制页面' })[stage]} ${completed}/${total}` },
        beforePrint() { state.api?.assertCanPrint(); if (pending.value === state) progress.value = '正在打开浏览器打印对话框…' } })
      if (pending.value === state) cancel()
    } catch (reason) { if (pending.value === state && !task.signal.aborted) error.value = reason instanceof Error ? reason.message : '文档打印失败。' }
    finally { if (controller === task) { controller = undefined; busy.value = false } }
  }
  function syncBinding() { binding?.dispose(); binding = mounted && active.value ? context.api()?.bindPrintEditor({ open, cancel }) : undefined }
  watch(context.api, syncBinding)
  watch([context.model, context.composing, context.permission, context.user, context.instance, () => context.chartThemes?.(), () => context.chartThemes?.()?.revision.value ?? 0], () => {
    if (!pending.value) return
    if (!permitted()) cancel()
    else if (!current(pending.value) || busy.value) controller?.abort()
  }, { deep: true })
  onMounted(() => { mounted = true; syncBinding() }); onActivated(() => { active.value = true; syncBinding() })
  onDeactivated(() => { active.value = false; binding?.dispose(); binding = undefined; cancel() })
  onUnmounted(() => { mounted = false; binding?.dispose(); binding = undefined; cancel() })
  return { canOpen, request: computed(() => pending.value?.request ?? null), readonlyReason, busy, error, progress, open, print, cancel, closed }
}
