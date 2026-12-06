import { computed, onActivated, onDeactivated, onMounted, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { ExcelSheetView } from '../../services/excelViewAdapter.ts'
import { OfficeComputeClient, type ComputeClientOptions } from '../../compute/client.ts'
import { ComputeError } from '../../compute/errors.ts'
import { conditionalFormatReadsScope, type ConditionalFormatScopeReader } from '../../features/conditional-formatting/conditional-formatting.ts'
import { prepareConditionalFormatStatistics, type ConditionalFormatStatistics } from '../../features/conditional-formatting/conditional-format-statistics.ts'

interface Context {
  computeFactory?(): ((options?: ComputeClientOptions) => OfficeComputeClient) | undefined
  sheet(): ExcelSheetView
  documentId(): string
  modelRevision(): number
  historyGeneration(): number | undefined
  permissionGeneration(): number | undefined
  userId(): string
  canViewCell(row: number, column: number): boolean
}
const pendingReader: ConditionalFormatScopeReader = () => undefined

/** One owner per Canvas. Scroll, hover and caret changes do not invalidate data
 * statistics; model, calculated values, rules, history and ACL changes do. */
export function useSheetConditionalStatistics(context: Context) {
  const active = ref(false), pending = ref(false), error = ref(''), prepared = shallowRef<ConditionalFormatStatistics>()
  let generation = 0, disposed = false, controller: AbortController | undefined, client: OfficeComputeClient | undefined,
    request: Promise<void> | undefined, currentOwner: (() => void) | undefined, failure: unknown
  function clear() {
    generation++; controller?.abort(); controller = undefined; request = undefined; currentOwner = undefined
    prepared.value = undefined; pending.value = false; error.value = ''; failure = undefined
  }
  function sync() {
    clear()
    if (!active.value || disposed) return
    const factory = context.computeFactory?.()
    if (factory !== clientFactory) { client?.dispose(); client = undefined; clientFactory = factory }
    const sheet = context.sheet(), cells = sheet.cells, rules = sheet.conditionalFormats,
      documentId = context.documentId(), revision = context.modelRevision(), user = context.userId(),
      history = context.historyGeneration(), permission = context.permissionGeneration(), token = generation,
      task = controller = new AbortController()
    const assertCurrent = () => {
      if (disposed || !active.value || task.signal.aborted || token !== generation) throw new ComputeError('COMPUTE_CANCELLED', '条件格式画布准备已取消。')
      if (context.sheet() !== sheet || context.sheet().cells !== cells || context.sheet().conditionalFormats !== rules
        || context.documentId() !== documentId || context.modelRevision() !== revision || context.userId() !== user
        || context.historyGeneration() !== history || context.permissionGeneration() !== permission) {
        throw new ComputeError('COMPUTE_STALE_RESULT', '条件格式的来源、历史或权限已改变。')
      }
    }
    currentOwner = assertCurrent
    if (!rules?.some(conditionalFormatReadsScope)) return
    pending.value = true
    request = (async () => {
      try {
        const result = await prepareConditionalFormatStatistics(sheet, {
          documentId, modelRevision: revision, signal: task.signal, assertCurrent,
          canViewCell: context.canViewCell, compute: () => client ??= factory?.({ memoryBudgetBytes: 64 * 1024 * 1024 })
            ?? new OfficeComputeClient({ memoryBudgetBytes: 64 * 1024 * 1024 }),
        })
        assertCurrent(); prepared.value = result
      } catch (reason) {
        if (token !== generation || task.signal.aborted || disposed) return
        failure = reason; error.value = reason instanceof Error ? reason.message : '无法计算条件格式。'
      } finally { if (token === generation) pending.value = false }
    })()
  }
  function assertReady(): void {
    if (!active.value || disposed || !currentOwner) throw new ComputeError('COMPUTE_STALE_RESULT', '条件格式画布已离开原宿主。')
    currentOwner()
    if (failure) throw failure
    if (pending.value || context.sheet().conditionalFormats?.some(conditionalFormatReadsScope) && !prepared.value) {
      throw new ComputeError('COMPUTE_NOT_READY', '条件格式仍在计算，请等待完成后截图。')
    }
  }
  async function ensurePrepared(): Promise<void> {
    const token = generation, owner = currentOwner
    await request
    if (token !== generation || owner !== currentOwner) throw new ComputeError('COMPUTE_STALE_RESULT', '条件格式准备已被新的来源替代。')
    assertReady()
  }
  let clientFactory: ReturnType<NonNullable<Context['computeFactory']>>
  watch([() => context.computeFactory?.(), context.sheet, () => context.sheet().cells, () => context.sheet().conditionalFormats, context.documentId,
    context.modelRevision, context.historyGeneration, context.permissionGeneration, context.userId, active], sync, { flush: 'sync' })
  onMounted(() => { active.value = true })
  onActivated(() => { active.value = true })
  onDeactivated(() => { active.value = false; client?.dispose(); client = undefined })
  onScopeDispose(() => { disposed = true; clear(); client?.dispose(); client = undefined })
  // A defined pending reader prevents synchronous full-range work from being
  // reintroduced by painting. The host announces pending/error and blocks export.
  return { read: computed(() => prepared.value?.read ?? pendingReader), pending, error, prepared, assertReady, ensurePrepared, retry: sync }
}
