import type { OfficeStudio } from './office-studio.ts'
import { createSparklineSamplesHostReader } from './sparkline-samples-context.ts'
import type { ComputeProgress } from '../compute/protocol.ts'
import { ComputeError } from '../compute/errors.ts'
import { parseCellKey, toExcelWorkbookView } from '../services/excelViewAdapter.ts'
import { SET_SPARKLINES_ASYNC_COMMAND, applySparklinePatches, prepareSparklineMutation, sparklineSourceRetained,
  type SparklineCommandParams, type SparklineMutationContext } from '../features/sparkline/sparkline-command.ts'
import { assertSparklineGroupConsistency } from '../features/sparkline/sparkline-model.ts'
import type { SparklinePreparedSamples } from '../features/sparkline/sparkline-compute-types.ts'
import { SparklineSourceAccessDenied } from '../features/sparkline/sparkline-source-errors.ts'

export interface SparklineAsyncMutationContext extends SparklineMutationContext {
  signal?: AbortSignal
  timeoutMs?: number
  memoryBudgetBytes?: number
  onProgress?: (progress: ComputeProgress) => void
  assertCurrent?(): void
}
export type SparklineAsyncCommandParams = SparklineCommandParams & SparklineAsyncMutationContext

/** Prepare real sources before one ordinary workbook publication. Synchronous API contracts stay intact. */
export function registerSparklineAsyncCommands(studio: OfficeStudio): void {
  const readHost = createSparklineSamplesHostReader()
  studio.registerCommand<SparklineAsyncCommandParams, boolean>(SET_SPARKLINES_ASYNC_COMMAND, async input => {
    const plan = prepareSparklineMutation(studio, input, { deferSources: true })
    const host = readHost({ studio, view: toExcelWorkbookView(plan.workbook), userId: plan.userId })
    let sourceFootprints: readonly SparklinePreparedSamples['sources'][] = []
    const assertCurrent = () => {
      input.assertCurrent?.(); plan.assertCurrent(); plan.scope.assertCurrent?.(); host.assertCurrent()
      if (input.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '迷你图编辑已取消。')
      for (const footprint of sourceFootprints) for (const area of footprint) {
        if (!host.canReadSource(area.sheet, area.range, area.unitId)) throw new SparklineSourceAccessDenied()
      }
    }
    assertCurrent()
    return studio.commitWorkbookWithValidation(input.unitId, '编辑迷你图', candidate => {
      plan.assertTargetPermission(candidate)
      const target = candidate.sheets.find(sheet => sheet.id === input.sheetId)!
      applySparklinePatches(target, plan.patches); assertSparklineGroupConsistency(target)
    }, async (candidate, task) => {
      const view = toExcelWorkbookView(candidate), target = view.sheets.find(sheet => sheet.id === input.sheetId)!
      const entries = Object.entries(plan.patches).flatMap(([address, patch]) => {
        if (!patch) return []
        const cell = parseCellKey(address)!
        return [{ spec: target.cells[address]!.sparkline!, previous: plan.sheet.cells[`${cell.row}:${cell.col}`]?.sparkline }]
      })
      if (!entries.length) return
      const check = () => { task.assertCurrent(); assertCurrent() }
      const prepared = await studio.sparklineSamplesService.prepare({ ...host.context, sheets: view.sheets,
        metadata: candidate.metadata, tables: candidate.tables, formulaWorkbook: candidate }, input.sheetId,
      entries.flatMap(entry => entry.previous ? [entry.spec, entry.previous] : [entry.spec]), {
        documentId: input.unitId, modelRevision: task.baseRevision, signal: task.signal, assertCurrent: check,
        canReadSource: host.canReadSource, timeoutMs: task.timeoutMs, memoryBudgetBytes: input.memoryBudgetBytes,
        maxPoints: 2048, strictSources: false, onProgress: input.onProgress,
      })
      check()
      for (const sample of prepared.samples.values()) {
        if (sample.sourceStatus === 'denied') throw new SparklineSourceAccessDenied()
      }
      for (const { spec, previous } of entries) {
        const sample = prepared.samples.get(spec)
        if (sample?.sourceStatus === 'ready') continue
        if (sample && (sample.sourceStatus === 'broken' || sample.sourceStatus === 'unresolved') && sparklineSourceRetained(previous, spec)) continue
        throw new ComputeError('COMPUTE_INVALID_INPUT', sample?.diagnostic?.message ?? '迷你图新数据来源尚未完成有效计算。')
      }
      sourceFootprints = [...new Set([...prepared.samples.values()].map(sample => sample.sources))]
      check()
    }, { expectedRevision: plan.revision, expectedHistoryGeneration: plan.generation,
      signal: input.signal, timeoutMs: input.timeoutMs, assertCurrent,
      prepareView: candidate => { plan.assertTargetPermission(candidate); assertCurrent() },
    })
  }, { asynchronous: true })
}
