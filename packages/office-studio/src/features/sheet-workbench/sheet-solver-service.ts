import type { WorkbookModel } from '../../domain/model.ts'
import type { OfficeComputeClient } from '../../compute/client.ts'
import { ComputeError } from '../../compute/errors.ts'
import { encodeFormulaWorkbook } from '../../compute/formula-workbook-codec.ts'
import { defaultFormulaCalculatedCellBudget } from '../../compute/formula-memory-budget.ts'
import { createComputeDeadline } from '../../compute/deadline.ts'
import type { SolverAction, SolverOptions, SolverOutput, SolverProgress } from '../../compute/solver-protocol.ts'
import type { FormulaCustomFunctionSnapshot } from '../formula/formula-custom-functions.ts'
import type { WorkbookFormulaClock } from '../formula/workbook-formula-clock.ts'
import { solverCells, solverTrialWorkbook } from './sheet-solver-model.ts'

export interface SheetSolverRuntime {
  signal?: AbortSignal; timeoutMs?: number
  /** The parameter window persists its settings even when restoring input values. */
  saveSettingsOnDecline?: boolean
  onProgress?: (progress: SolverProgress) => void
  /** Providing controls enables continue/stop at iteration/time limits. */
  onControl?: (control: (action: SolverAction) => boolean) => void
  /** Defaults to accepting an optimal solution. Feasible partial results require explicit acceptance. */
  accept?: (result: SolverOutput) => boolean | Promise<boolean>
}
export interface SheetSolverResult extends SolverOutput { changed: boolean; accepted: boolean }
export async function acceptSheetSolver(output: SolverOutput, runtime: SheetSolverRuntime): Promise<boolean> {
  runtime.signal?.throwIfAborted()
  if (!runtime.accept) return output.state.status === 'optimal'
  return new Promise<boolean>((resolve, reject) => {
    const signal = runtime.signal, abort = () => reject(new ComputeError('COMPUTE_CANCELLED', '规划求解已取消。'))
    signal?.addEventListener('abort', abort, { once: true })
    Promise.resolve().then(() => { signal?.throwIfAborted(); return runtime.accept!(output) }).then(value => {
      signal?.removeEventListener('abort', abort); if (signal?.aborted) abort(); else resolve(value === true)
    }, error => { signal?.removeEventListener('abort', abort); reject(error) })
  })
}
export async function runSheetSolver(workbook: WorkbookModel, options: SolverOptions, runtime: SheetSolverRuntime,
  host: { client: OfficeComputeClient; unitId: string; revision: number; userId: string; locale: string;
    clock: WorkbookFormulaClock; custom: FormulaCustomFunctionSnapshot; assertCurrent(): void }) {
  const deadline = createComputeDeadline(runtime.timeoutMs ?? Math.max(120_000, options.maxTimeSeconds * 1000 + 30_000)), controller = new AbortController()
  const abort = () => controller.abort()
  runtime.signal?.addEventListener('abort', abort, { once: true }); if (runtime.signal?.aborted) abort()
  const invalidation = host.custom.onInvalidated(abort)
  const check = () => { deadline.check(); controller.signal.throwIfAborted(); host.assertCurrent(); host.custom.assertCurrent() }
  try {
    check(); solverCells(workbook, options)
    const budget = host.client.memoryBudgetBytes, snapshot = await encodeFormulaWorkbook(workbook, budget, check)
    const maxCalculatedCells = defaultFormulaCalculatedCellBudget(snapshot, undefined, budget)
    const job = host.client.submit({ kind: 'solver', snapshot, options, waitAtLimits: !!runtime.onControl,
      params: { sourceCells: snapshot.values.length, previousCells: 0, maxCalculatedCells, userId: host.userId,
        now: host.clock.nowMs, randomSeed: host.clock.randomSeed, numberFormatLocale: host.locale,
        customFunctions: host.custom.descriptors.map(entry => ({ ...entry })) } }, {
      documentId: host.unitId, modelRevision: host.revision, ownership: 'transfer', priority: 'interactive', signal: controller.signal,
      timeoutMs: deadline.remainingMs(), onProgress: event => { check(); if (event.solver) runtime.onProgress?.({ ...event.solver }); check() },
      onFormulaFunction: async (call, context) => {
        check()
        if (!Array.isArray(call.solverInputs) || call.solverInputs.length !== options.changingCells.length || !call.solverInputs.every(Number.isFinite)) {
          throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '自定义函数缺少有效的规划求解试值。')
        }
        const trial = solverTrialWorkbook(workbook, options, call.solverInputs)
        const customHost = host.custom.createHost(trial, { userId: host.userId, now: new Date(host.clock.nowMs), randomSeed: host.clock.randomSeed,
          numberFormatLocale: host.locale, maxCalculatedCells, maxBytes: budget, checkCurrent: check })
        const result = await customHost.invoke(call, context.signal); check(); return result
      },
    })
    try {
      void job.promise.catch(() => undefined)
      runtime.onControl?.(action => { check(); return job.controlSolver?.(action) ?? false })
      const result = await job.promise; check()
      if (result.output.kind !== 'solver') throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '规划求解结果类型不一致。')
      return result.output
    } finally { job.cancel() }
  } finally { invalidation.dispose(); runtime.signal?.removeEventListener('abort', abort) }
}
