import { computed, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { canRefreshSheetLegacyQuery, listSheetLegacyQueries, SHEET_LEGACY_QUERY_COMMANDS, withLegacyQuerySignal,
  type SheetLegacyQueryRefreshInput } from '../../api/sheet-legacy-query-commands.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'

interface QueryWorkbenchState { studio?: OfficeStudio; unitId?: string; sheetId?: string; userId: string }
export function useSheetLegacyQueries(options: {
  state: () => QueryWorkbenchState; allowed: () => boolean; refresh: (studio: OfficeStudio, unitId: string) => void
}) {
  const request = shallowRef<{ studio: OfficeStudio; unitId: string; sheetId: string; userId: string; revision: number }>()
  const busy = ref(false), error = ref(''), status = ref('')
  let controller: AbortController | undefined
  const candidates = computed(() => {
    const { studio, unitId, sheetId } = options.state()
    if (!studio?.sheetLegacyQueryProvider || !unitId || !sheetId) return []
    try { return listSheetLegacyQueries(studio, { unitId, sheetId }).filter(query => canRefreshSheetLegacyQuery(studio, { unitId, sheetId, name: query.name })) }
    catch { return [] }
  })
  const visible = computed(() => candidates.value.length > 0)
  const canOpen = computed(() => visible.value && options.allowed() && !request.value)
  function open(): void {
    if (!canOpen.value) return
    const { studio, unitId, sheetId, userId } = options.state()
    if (studio && unitId && sheetId) request.value = { studio, unitId, sheetId, userId, revision: studio.getWorkbookRevision(unitId) }
    error.value = ''; status.value = ''
  }
  function close(): void { request.value = undefined; controller?.abort(); controller = undefined; busy.value = false }
  function current(owner: NonNullable<typeof request.value>): boolean {
    const state = options.state()
    return request.value === owner && state.studio === owner.studio && state.unitId === owner.unitId && state.sheetId === owner.sheetId
      && state.userId === owner.userId && options.allowed()
  }
  watch(() => request.value ? current(request.value) : true, value => { if (!value) close() }, { flush: 'sync' })
  async function run(name: string): Promise<void> {
    const owner = request.value
    if (!owner || busy.value || !current(owner) || !candidates.value.some(item => item.name === name)) return
    const { studio, unitId, sheetId, revision } = owner
    const signal = new AbortController(); controller = signal; busy.value = true; error.value = ''; status.value = ''
    try {
      const input = withLegacyQuerySignal({ unitId, sheetId, name, expectedRevision: revision }, signal.signal)
      const changed = await studio.executeCommand<SheetLegacyQueryRefreshInput, boolean>(SHEET_LEGACY_QUERY_COMMANDS.refresh,
        bindWorkbookCommandGuard(input, () => { if (!current(owner)) throw new Error('查询宿主已切换。') }))
      if (current(owner)) {
        if (changed) { close(); options.refresh(studio, unitId) }
        else status.value = '数据源没有提供新结果，或结果没有变化。'
      }
    } catch (failure) { if (current(owner) && !signal.signal.aborted) error.value = failure instanceof Error ? failure.message : String(failure) }
    finally { if (controller === signal) { controller = undefined; busy.value = false } }
  }
  onScopeDispose(close)
  return { request, busy, error, status, candidates, visible, canOpen, open, run, close }
}
