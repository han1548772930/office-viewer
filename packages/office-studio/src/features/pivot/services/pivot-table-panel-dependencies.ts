import type { WorkbookModel } from '../../../domain/model.ts'
import { cloneModel } from '../../../domain/serialization.ts'
import type { OfficeComputeClient } from '../../../compute/client.ts'
import { ComputeError } from '../../../compute/errors.ts'
import type { ComputeProgress } from '../../../compute/protocol.ts'
import { copyWorkbookFormulaClock } from '../../formula/workbook-formula-clock.ts'
import { invalidateStaleOwnedPivotReports, pendingPivotReports, prepareCandidatePivotReports } from './pivot-computation.ts'

export interface PivotTablePanelDependencyContext {
  documentId: string
  modelRevision: number
  userId: string
  signal?: AbortSignal
  timeoutMs?: number
  assertCurrent(): void
  remainingTimeoutMs?(): number
  onProgress?(progress: ComputeProgress): void
  recalculate(workbook: WorkbookModel, previous: WorkbookModel, timeoutMs?: number): Promise<WorkbookModel>
}

/** Dependency preparation shares the canonical formula service and pivot
 * planner. No stage publishes cells; the host commits the final candidate. */
export async function preparePivotTablePanelDependencies(workbook: WorkbookModel, before: WorkbookModel,
  compute: Pick<OfficeComputeClient, 'submit' | 'memoryBudgetBytes'>,
  context: PivotTablePanelDependencyContext): Promise<WorkbookModel> {
  const check = () => {
    context.assertCurrent()
    if (context.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '透视表依赖准备已取消')
  }
  let candidate = workbook
  const hasFormulas = (model: WorkbookModel) => model.sheets.some(sheet => Object.values(sheet.cells)
    .some(cell => Boolean(cell.formula || cell.metadata?.formulaSpillOwner)))
  const calculate = async (previous: WorkbookModel) => {
    check()
    if (candidate.calculationMode === 'manual' || !hasFormulas(candidate) && !hasFormulas(previous)) return
    const result = await context.recalculate(candidate, previous, context.remainingTimeoutMs?.() ?? context.timeoutMs)
    check()
    if (result.id !== context.documentId) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式候选的透视表工作簿身份无效')
    candidate = result
    invalidateStaleOwnedPivotReports(previous, candidate)
  }
  check()
  await calculate(before)
  let previous = before
  const reportCount = (candidate.pivotTables?.length ?? 0) + (candidate.charts?.filter(chart => chart.ownedPivot).length ?? 0)
  for (let pass = 0; pass <= reportCount; pass++) {
    check()
    if (!pendingPivotReports(previous, candidate).length) break
    if (pass === reportCount) throw new ComputeError('COMPUTE_INVALID_INPUT', '透视报告与公式数据源存在未收敛的循环依赖')
    const sourceBefore = copyWorkbookFormulaClock(candidate, cloneModel(candidate))
    await prepareCandidatePivotReports(candidate, previous, compute, { documentId: context.documentId, modelRevision: context.modelRevision,
      userId: context.userId, assertCurrent: check, signal: context.signal,
      timeoutMs: context.remainingTimeoutMs?.() ?? context.timeoutMs, onProgress: context.onProgress })
    previous = sourceBefore
    await calculate(sourceBefore)
  }
  check()
  return candidate
}
