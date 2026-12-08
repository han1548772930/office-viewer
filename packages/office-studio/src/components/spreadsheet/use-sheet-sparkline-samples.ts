import { nextTick, onActivated, onDeactivated, onMounted, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { CellRange, SparklineSpec } from '../../domain/model.ts'
import type { ExcelSheetView } from '../../services/excelViewAdapter.ts'
import { parseCellKey } from '../../services/excelViewAdapter.ts'
import { OfficeComputeClient } from '../../compute/client.ts'
import { ComputeError } from '../../compute/errors.ts'
import type { ComputeProgress } from '../../compute/protocol.ts'
import { SparklineSamplesService } from '../../features/sparkline/sparkline-samples-service.ts'
import type { SparklinePreparedBatch, SparklineWorkbookContext } from '../../features/sparkline/sparkline-compute-types.ts'

interface Context {
  workbook(): SparklineWorkbookContext
  sheet(): ExcelSheetView
  service(): SparklineSamplesService | undefined
  documentId(): string
  modelRevision(): number
  historyGeneration(): number | undefined
  permissionGeneration(): number | undefined
  userId(): string
  assertCurrent(): void
  canReadSource(sheet: ExcelSheetView, range: CellRange, unitId?: string): boolean
}
/** Canvas owns discardable samples; the existing model and history remain authoritative. */
export function useSheetSparklineSamples(context: Context) {
  const active = ref(false), pending = ref(false), error = ref(''), progress = shallowRef<ComputeProgress>(),
    prepared = shallowRef<SparklinePreparedBatch>()
  let generation = 0, disposed = false, controller: AbortController | undefined, request: Promise<void> | undefined,
    currentOwner: (() => void) | undefined, failure: unknown, localClient: OfficeComputeClient | undefined,
    localService: SparklineSamplesService | undefined
  function clear(): void {
    generation++; controller?.abort(); controller = undefined; request = undefined; currentOwner = undefined
    prepared.value = undefined; pending.value = false; progress.value = undefined; error.value = ''; failure = undefined
  }
  function sync(): void {
    clear()
    if (!active.value || disposed) return
    const token = generation, task = controller = new AbortController()
    request = (async () => {
      try {
        // The worksheet and its source guard are separate props updated during one parent render.
        await nextTick()
        if (task.signal.aborted || generation !== token || !active.value || disposed) return
        const workbook = context.workbook(), sheet = context.sheet(), service = context.service(), documentId = context.documentId(),
          modelRevision = context.modelRevision(), history = context.historyGeneration(), permission = context.permissionGeneration(), userId = context.userId()
        const assertCurrent = () => {
          if (task.signal.aborted || disposed || !active.value || generation !== token) throw new ComputeError('COMPUTE_CANCELLED', '迷你图画布准备已取消。')
          if (context.workbook() !== workbook || context.sheet().cells !== sheet.cells || context.sheet().id !== sheet.id
            || context.service() !== service || context.documentId() !== documentId || context.modelRevision() !== modelRevision
            || context.historyGeneration() !== history || context.permissionGeneration() !== permission || context.userId() !== userId) {
            throw new ComputeError('COMPUTE_STALE_RESULT', '迷你图画布的来源、历史或权限上下文已改变。')
          }
          context.assertCurrent()
        }
        currentOwner = assertCurrent
        const specs: SparklineSpec[] = []
        for (const key in sheet.cells) { const spec = sheet.cells[key]?.sparkline; if (spec) specs.push(spec) }
        if (!specs.length) return
        pending.value = true
        assertCurrent()
        if (service && localClient) { localClient.dispose(); localClient = undefined; localService = undefined }
        if (!service && !localService) { localClient = new OfficeComputeClient(); localService = new SparklineSamplesService(localClient) }
        const batch = await (service ?? localService!).prepare(workbook, sheet.id, specs, {
          documentId, modelRevision, signal: task.signal, assertCurrent, maxPoints: 2048,
          canReadSource: (source, range, unitId) => { assertCurrent(); return context.canReadSource(source, range, unitId) },
          onProgress: value => { if (generation === token && !task.signal.aborted) progress.value = value },
        })
        assertCurrent(); prepared.value = batch
        error.value = [...new Set([...batch.samples.values()].flatMap(sample => sample.diagnostic ? [sample.diagnostic.message] : []))].join('；')
      } catch (reason) {
        if (generation !== token || task.signal.aborted || disposed) return
        failure = reason; error.value = reason instanceof Error ? reason.message : '无法准备迷你图来源。'
      } finally { if (generation === token) { pending.value = false; progress.value = undefined } }
    })()
  }
  function assertReady(range?: CellRange): void {
    if (!active.value || disposed) throw new ComputeError('COMPUTE_STALE_RESULT', '迷你图画布已离开原宿主。')
    currentOwner?.()
    const sheet = context.sheet()
    for (const key in sheet.cells) {
      const spec = sheet.cells[key]?.sparkline
      if (!spec) continue
      const position = parseCellKey(key)
      if (range && (!position || position.row < range.startRow || position.row > range.endRow || position.col < range.startCol || position.col > range.endCol)) continue
      const sample = prepared.value?.samples.get(spec)
      if (!sample) {
        if (failure) throw failure
        throw new ComputeError('COMPUTE_STALE_RESULT', '截图迷你图仍在准备，请等待来源计算完成。')
      }
      if (sample.sourceStatus !== 'ready') throw new ComputeError('COMPUTE_INVALID_INPUT', sample.diagnostic?.message ?? '无法读取截图迷你图的完整来源。')
      for (const area of sample.sources) if (!context.canReadSource(area.sheet, area.range, area.unitId)) {
        throw new ComputeError('COMPUTE_INVALID_INPUT', '没有读取截图迷你图完整来源的权限。')
      }
    }
  }
  async function ensurePrepared(range?: CellRange): Promise<void> {
    if (!request && active.value) sync()
    const token = generation
    await request
    if (generation !== token) throw new ComputeError('COMPUTE_STALE_RESULT', '截图迷你图的准备请求已被新的来源替代。')
    assertReady(range)
  }
  watch([context.workbook, context.sheet, context.service, context.documentId, context.modelRevision,
    context.historyGeneration, context.permissionGeneration, context.userId, active], sync, { flush: 'sync' })
  onMounted(() => { active.value = true })
  onActivated(() => { active.value = true })
  onDeactivated(() => { active.value = false })
  onScopeDispose(() => { disposed = true; clear(); localClient?.dispose(); localClient = undefined; localService = undefined })
  return { prepared, pending, error, progress, ensurePrepared, assertReady, retry: sync }
}
