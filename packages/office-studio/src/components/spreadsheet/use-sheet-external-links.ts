import { computed, onUnmounted, ref, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { bindExternalWorkbookLinkRuntime, parseExternalWorkbookBatch, parseExternalWorkbookFile, WORKBOOK_EXTERNAL_LINK_COMMANDS,
  type ExternalWorkbookLinkCommandInput } from '../../api/sheet-external-link-commands.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { registerExternalLinkEditor } from '../../api/sheet-external-link-editors.ts'
import { createBlankWorkbook, type WorkbookModel } from '../../domain/model.ts'
import { applyExternalWorkbookLinkChange, captureExternalWorkbookCache, externalWorkbookLinkSummaries, matchExternalWorkbookLinkSources,
  type ExternalWorkbookLinkChange } from '../../features/sheet-workbench/sheet-external-link-service.ts'
import { applyExcelWorkbookView, type ExcelWorkbookView } from '../../services/excelViewAdapter.ts'

interface ExternalLinksUiHost {
  studio(): OfficeStudio | undefined
  view(): ExcelWorkbookView
  userId(): string
  region(): string
  sheetId(): string
  allowed(): boolean
  active(): boolean
  finishEdit(): boolean
  refresh(model: WorkbookModel, studio: OfficeStudio): void
  publishStandalone(model: WorkbookModel, recalculate: boolean, current: () => void, signal: AbortSignal): Promise<void>
}

export function useSheetExternalLinks(context: ExternalLinksUiHost) {
  const open = ref(false), busy = ref(false), error = ref('')
  const links = computed(() => externalWorkbookLinkSummaries({ externalLinks: context.view().externalLinks ?? undefined }))
  const mode = computed(() => context.view().externalLinks?.updateMode ?? 'userSet')
  const canOpen = computed(() => context.active() && context.allowed())
  let controller: AbortController | undefined
  function close() { controller?.abort(); open.value = false }
  function show(): boolean {
    if (!canOpen.value || !context.finishEdit() || !canOpen.value) return false
    error.value = ''; open.value = true; return true
  }
  const workbookId = () => context.view().id
  watch([context.studio, workbookId, context.userId, context.sheetId, context.region, canOpen], close, { flush: 'sync' })
  watch([context.studio, workbookId], ([studio, unitId], _, cleanup) => {
    if (!studio || !unitId) return
    const host = registerExternalLinkEditor(studio, unitId, { open: show, close })
    cleanup(() => host.dispose())
  }, { immediate: true, flush: 'sync' })
  onUnmounted(close)
  async function run(request: ExternalWorkbookLinkChange | 'openSource' | 'refreshAllFiles', selection?: File | readonly File[]) {
    if (!open.value || !canOpen.value || busy.value) return
    const task = new AbortController(); controller = task
    const { signal } = task, studio = context.studio(), view = context.view(), unitId = view.id
    const author = unitId ? studio?.getWorkbookModel(unitId) : undefined, user = context.userId(), sheet = context.sheetId(), region = context.region()
    const currentTarget = () => controller === task && !signal.aborted && open.value && canOpen.value && context.studio() === studio
      && (!author || studio?.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook')
      && context.view().id === unitId && context.userId() === user && context.sheetId() === sheet && context.region() === region
    const current = () => {
      signal.throwIfAborted()
      if (!currentTarget() || (author && unitId ? studio?.getWorkbookModel(unitId) !== author : context.view() !== view)) throw new Error('工作簿内容或链接目标已改变，请重试。')
    }
    busy.value = true; error.value = ''
    try {
      current()
      const file = selection instanceof File ? selection : undefined, files = selection instanceof File || !selection ? [] : selection
      const change: ExternalWorkbookLinkChange | 'openSource' = request === 'refreshAllFiles'
        ? { kind: 'refreshAll', sources: matchExternalWorkbookLinkSources(links.value, files.map(file => file.name)) } : request
      if (change === 'openSource') {
        if (!file || !studio) throw new Error('请选择一个本地工作簿。')
        const source = await parseExternalWorkbookFile(file, { signal, isCurrent: () => { current(); return true } })
        current()
        studio.createWorkbook({ ...source, id: undefined })
        close()
      } else if (studio && unitId && author) {
        const input: ExternalWorkbookLinkCommandInput = { ...change, unitId, expectedRevision: studio.getWorkbookRevision(unitId) }
        const accepted = await studio.executeCommand<ExternalWorkbookLinkCommandInput, boolean>(WORKBOOK_EXTERNAL_LINK_COMMANDS.change,
          bindWorkbookCommandGuard(bindExternalWorkbookLinkRuntime(input, { file, files, signal }), current))
        const model = studio.getWorkbookModel(unitId)
        if (accepted && model && currentTarget()) context.refresh(model, studio)
      } else {
        const model = applyExcelWorkbookView(createBlankWorkbook(), view, region)
        const options = { signal, isCurrent: () => { current(); return true } }
        const cache = 'sourceName' in change && file ? await parseExternalWorkbookFile(file, options)
          .then(source => captureExternalWorkbookCache(source, user, current)) : undefined
        const batch = change.kind === 'refreshAll' ? await parseExternalWorkbookBatch(change.sources, files, user, options, current) : undefined
        current(); applyExternalWorkbookLinkChange(model, change, user, cache, batch)
        await context.publishStandalone(model, change.kind !== 'updateMode', current, signal)
      }
    } catch (reason) {
      if (!signal.aborted) error.value = reason instanceof Error ? reason.message : '外部工作簿链接操作未能完成。'
    } finally {
      if (controller === task) { controller = undefined; busy.value = false }
    }
  }
  return { open, canOpen, busy, error, links, mode, close, show, run }
}
