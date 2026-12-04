import type { WorkbookModel } from '../../domain/model.ts'
import type { OfficeComputeClient } from '../../compute/client.ts'
import { ComputeError } from '../../compute/errors.ts'
import { encodeFormulaWorkbook } from '../../compute/formula-workbook-codec.ts'
import { defaultFormulaCalculatedCellBudget } from '../../compute/formula-memory-budget.ts'
import { createComputeDeadline } from '../../compute/deadline.ts'
import type { GoalSeekAction, GoalSeekOptions, GoalSeekOutput, GoalSeekProgress } from '../../compute/goal-seek-protocol.ts'
import type { FormulaCustomFunctionSnapshot } from '../formula/formula-custom-functions.ts'
import type { WorkbookFormulaClock } from '../formula/workbook-formula-clock.ts'
import { goalSeekCells, goalSeekTrialCell } from './sheet-goal-seek-model.ts'

export interface SheetGoalSeekRuntime {
  signal?: AbortSignal
  timeoutMs?: number
  onProgress?: (progress: GoalSeekProgress) => void
  onControl?: (control: (action: GoalSeekAction) => boolean) => void
  /** Without a callback the API accepts a converged result only. */
  accept?: (result: GoalSeekOutput) => boolean | Promise<boolean>
}
export interface SheetGoalSeekResult extends GoalSeekOutput { changed: boolean; accepted: boolean }
export async function acceptSheetGoalSeek(output: GoalSeekOutput, runtime: SheetGoalSeekRuntime): Promise<boolean> {
  runtime.signal?.throwIfAborted()
  if (!runtime.accept) return output.state.status === 'converged'
  return new Promise<boolean>((resolve, reject) => {
    const signal = runtime.signal
    const abort = () => reject(new ComputeError('COMPUTE_CANCELLED', '单变量求解已取消。'))
    signal?.addEventListener('abort', abort, { once: true })
    Promise.resolve().then(() => { signal?.throwIfAborted(); return runtime.accept!(output) }).then(value => {
      signal?.removeEventListener('abort', abort)
      if (signal?.aborted) abort(); else resolve(value === true)
    }, error => { signal?.removeEventListener('abort', abort); reject(error) })
  })
}
export async function runSheetGoalSeek(workbook: WorkbookModel, options: GoalSeekOptions, runtime: SheetGoalSeekRuntime,
  host: { client: OfficeComputeClient; unitId: string; revision: number; userId: string; locale: string;
    clock: WorkbookFormulaClock; custom: FormulaCustomFunctionSnapshot; assertCurrent(): void }) {
  const deadline = createComputeDeadline(runtime.timeoutMs ?? 120_000), controller = new AbortController()
  const abort = () => controller.abort()
  runtime.signal?.addEventListener('abort', abort, { once: true })
  if (runtime.signal?.aborted) abort()
  const invalidation = host.custom.onInvalidated(abort)
  const check = () => { deadline.check(); controller.signal.throwIfAborted(); host.assertCurrent(); host.custom.assertCurrent() }
  try {
    check(); goalSeekCells(workbook, options)
    const budget = host.client.memoryBudgetBytes
    const snapshot = await encodeFormulaWorkbook(workbook, budget, check), maxCalculatedCells = defaultFormulaCalculatedCellBudget(snapshot, undefined, budget)
    const job = host.client.submit({ kind: 'goalSeek', snapshot, options, params: { sourceCells: snapshot.values.length,
      previousCells: 0, maxCalculatedCells, userId: host.userId, now: host.clock.nowMs, randomSeed: host.clock.randomSeed,
      numberFormatLocale: host.locale, customFunctions: host.custom.descriptors.map(entry => ({ ...entry })) } }, {
      documentId: host.unitId, modelRevision: host.revision, ownership: 'transfer', priority: 'interactive', signal: controller.signal,
      timeoutMs: deadline.remainingMs(), onProgress: event => { check(); if (event.goalSeek) runtime.onProgress?.({ ...event.goalSeek }); check() },
      onFormulaFunction: async (call, context) => {
        check()
        const value = call.goalSeekInput
        if (typeof value !== 'number' || !Number.isFinite(value)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '自定义函数缺少求解试值。')
        const cells = goalSeekCells(workbook, options)
        // Fresh host per call prevents cached LAMBDAs from another trial seeing
        // old inputs. Only the changed cell is copied; the source is read-only.
        const trial = { ...workbook, sheets: workbook.sheets.map(sheet => sheet !== cells.changingSheet ? sheet : {
          ...sheet, cells: { ...sheet.cells, [cells.changingKey]: goalSeekTrialCell(cells.changing, options.changingCell, value) },
        }) }
        const customHost = host.custom.createHost(trial, { userId: host.userId, now: new Date(host.clock.nowMs), randomSeed: host.clock.randomSeed,
          numberFormatLocale: host.locale, maxCalculatedCells, maxBytes: budget, checkCurrent: check })
        const result = await customHost.invoke(call, context.signal); check(); return result
      },
    })
    try {
      // A caller may throw from onControl before we await the result.
      void job.promise.catch(() => undefined)
      runtime.onControl?.(action => { check(); return job.controlGoalSeek?.(action) ?? false })
      const result = await job.promise; check()
      if (result.output.kind !== 'goalSeek') throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '单变量求解返回了其他类型的结果。')
      return result.output
    } finally { job.cancel() }
  } finally { invalidation.dispose(); runtime.signal?.removeEventListener('abort', abort) }
}
