import { computed, onUnmounted, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { bindExternalWorkbookLinkRuntime, parseExternalWorkbookBatch, parseExternalWorkbookFile, WORKBOOK_EXTERNAL_LINK_COMMANDS,
  type ExternalWorkbookLinkCommandInput } from '../../api/sheet-external-link-commands.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { markWorkbookExternalLinkStartupSeen, registerExternalLinkEditor, workbookExternalLinkStartupSeen } from '../../api/sheet-external-link-editors.ts'
import { registerExternalLinkRefreshGuard } from '../../api/sheet-external-link-refresh.ts'
import { createBlankWorkbook, type WorkbookModel } from '../../domain/model.ts'
import { applyExternalWorkbookLinkChange, captureExternalWorkbookCache, externalWorkbookLinkSummaries, matchExternalWorkbookLinkSources, workbookExternalLinkStartup,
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
  startupReady(): boolean
  finishEdit(): boolean
  refresh(model: WorkbookModel, studio: OfficeStudio): void
  publishStandalone(model: WorkbookModel, recalculate: boolean, current: () => void, signal: AbortSignal): Promise<void>
}

export function useSheetExternalLinks(context: ExternalLinksUiHost) {
  const open = ref(false), busy = ref(false), error = ref(''), startup = ref(false)
  const backgroundError = ref('')
  const links = computed(() => externalWorkbookLinkSummaries({ externalLinks: context.view().externalLinks ?? undefined }))
  const mode = computed(() => context.view().externalLinks?.updateMode ?? 'userSet')
  const canOpen = computed(() => context.active() && context.allowed())
  const resolverAvailable = computed(() => Boolean(context.studio()?.workbookExternalLinkSourceResolver))
  let controller: AbortController | undefined
  function close() { controller?.abort(); open.value = false; startup.value = false }
  function show(fromStartup = false): boolean {
    if (!canOpen.value || !context.finishEdit() || !canOpen.value) return false
    error.value = ''; startup.value = fromStartup; open.value = true; return true
  }
  const workbookId = () => context.view().id
  watch([context.studio, workbookId, context.userId, context.sheetId, context.region, canOpen], close, { flush: 'sync' })
  watch([context.studio, workbookId], ([studio, unitId], _, cleanup) => {
    backgroundError.value = ''
    if (!studio || !unitId) return
    const host = registerExternalLinkEditor(studio, unitId, { open: show, close })
    const refreshGuard = registerExternalLinkRefreshGuard(studio, unitId,
      () => !context.startupReady() || !context.allowed() || busy.value || open.value)
    const refreshStatus = studio.authority.events.addEvent('WorkbookExternalLinkRefreshChanged', state => {
      if (state.unitId !== unitId) return
      backgroundError.value = state.status === 'failed' ? state.error ?? '外部链接自动更新失败，仍保留上次的值。' : ''
    })
    cleanup(() => { host.dispose(); refreshStatus.dispose(); refreshGuard.dispose() })
  }, { immediate: true, flush: 'sync' })
  const pendingStartup = shallowRef<{ studio?: OfficeStudio; unitId?: string }>()
  const standaloneSeen = new Set<string | undefined>()
  const seen = (studio?: OfficeStudio, id?: string) => studio && id ? workbookExternalLinkStartupSeen(studio, id) : standaloneSeen.has(id)
  function markSeen(studio?: OfficeStudio, id?: string) {
    if (studio && id) markWorkbookExternalLinkStartupSeen(studio, id)
    else standaloneSeen.add(id)
  }
  watch([context.studio, workbookId], ([studio, unitId]) => {
    pendingStartup.value = undefined
    if (seen(studio, unitId) || studio && (!unitId || !studio.getWorkbookModel(unitId))) return
    if (workbookExternalLinkStartup(mode.value, links.value, resolverAvailable.value) === 'skip') markSeen(studio, unitId)
    else pendingStartup.value = { studio, unitId }
  }, { immediate: true, flush: 'post' })
  watch([pendingStartup, canOpen, context.startupReady, open, busy], ([request, allowed, ready, opened, running]) => {
    if (!request || !allowed || !ready || opened || running) return
    const { studio, unitId } = request
    if (studio !== context.studio() || unitId !== workbookId() || seen(studio, unitId)) { pendingStartup.value = undefined; return }
    const action = workbookExternalLinkStartup(mode.value, links.value, resolverAvailable.value)
    if (action !== 'skip' && !show(true)) return
    markSeen(studio, unitId); pendingStartup.value = undefined
    if (action === 'resolve') void run({ kind: 'refreshResolved' })
  }, { immediate: true, flush: 'post' })
  onUnmounted(close)
  async function run(request: ExternalWorkbookLinkChange | 'openSource' | 'refreshAllFiles', selection?: File | readonly File[]) {
    if (!open.value || !canOpen.value || busy.value) return
    const task = new AbortController(); controller = task
    const { signal } = task, studio = context.studio(), view = context.view(), unitId = view.id
    const author = unitId ? studio?.getWorkbookModel(unitId) : undefined, user = context.userId(), sheet = context.sheetId(), region = context.region()
    const currentTarget = () => controller === task && !signal.aborted && open.value && canOpen.value && context.studio() === studio
      && (!author || studio?.activeWorkbookId === unitId && studio?.editor.state.activeKind === 'workbook')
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
        await studio.createWorkbookAsync({ ...source, id: undefined }, true, { signal, current: () => { current(); return true } })
        close()
      } else if (studio && unitId && author) {
        const input: ExternalWorkbookLinkCommandInput = { ...change, unitId, expectedRevision: studio.getWorkbookRevision(unitId) }
        const accepted = await studio.executeCommand<ExternalWorkbookLinkCommandInput, boolean>(WORKBOOK_EXTERNAL_LINK_COMMANDS.change,
          bindWorkbookCommandGuard(bindExternalWorkbookLinkRuntime(input, { file, files, signal }), current))
        const model = studio.getWorkbookModel(unitId)
        if (accepted && model && currentTarget()) context.refresh(model, studio)
        if (startup.value && wasStartupUpdate(change) && currentTarget()) close()
      } else {
        if (change.kind === 'refreshResolved') throw new Error('没有配置受信任的工作簿链接源，请选择本地文件。')
        const model = applyExcelWorkbookView(createBlankWorkbook(), view, region)
        const options = { signal, isCurrent: () => { current(); return true } }
        const cache = 'sourceName' in change && file ? await parseExternalWorkbookFile(file, options)
          .then(source => captureExternalWorkbookCache(source, user, current)) : undefined
        const batch = change.kind === 'refreshAll' ? await parseExternalWorkbookBatch(change.sources, files, user, options, current) : undefined
        current(); applyExternalWorkbookLinkChange(model, change, user, cache, batch)
        await context.publishStandalone(model, change.kind !== 'updateMode', current, signal)
        if (startup.value && wasStartupUpdate(change) && currentTarget()) close()
      }
    } catch (reason) {
      if (!signal.aborted) error.value = reason instanceof Error ? reason.message : '外部工作簿链接操作未能完成。'
    } finally {
      if (controller === task) { controller = undefined; busy.value = false }
    }
  }
  return { open, canOpen, busy, error: computed(() => error.value || backgroundError.value), links, mode, startup, resolverAvailable, close, show, run }
}

const wasStartupUpdate = (change: ExternalWorkbookLinkChange) => change.kind === 'refreshAll' || change.kind === 'refreshResolved' && !change.slots
