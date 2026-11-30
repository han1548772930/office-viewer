import { createFormulaRecalculationSession } from '../features/formula/formula-engine.ts'
import { sheetFormulaHostPolicy } from '../features/sheet-workbench/sheet-formula-policy.ts'
import { ComputeError } from './errors.ts'
import type { BoundaryCopyStats, WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { LoadedComputeWasm } from './wasm.worker.ts'
import { decodeFormulaWorkbook, encodeFormulaWorkbook } from './formula-workbook-codec.ts'
import { formulaWorkbookViews, type FormulaRecalculationTask, type FormulaRecalculationOutput } from './formula-workbook-protocol.ts'
import { estimateFormulaRecalculationMemory } from './formula-recalculation-tasks.ts'
import { FormulaKernelRunner, type FormulaFunctionInvoker } from './formula-kernel-runner.worker.ts'
import type { FormulaCalculationProgress } from './protocol.ts'
import type { FormulaCustomTransportMetrics } from './formula-custom-protocol.ts'

export async function calculateFormulaRecalculation(loaded: LoadedComputeWasm, task: FormulaRecalculationTask, context: WasmTaskControl,
  checkCancellation: () => void, progress: (ratio: number, formula?: FormulaCalculationProgress) => void,
  invoke?: FormulaFunctionInvoker): Promise<{ output: FormulaRecalculationOutput; boundary: BoundaryCopyStats; buffers: ArrayBuffer[]; formulaFunctions: FormulaCustomTransportMetrics }> {
  const yieldWorker = async () => { checkCancellation(); await loaded.module.compute_yield(); checkCancellation() }
  const workbook = await decodeFormulaWorkbook(task.snapshot, context.budget.maxInputBytes, checkCancellation, yieldWorker)
  const previous = task.previous ? await decodeFormulaWorkbook(task.previous, context.budget.maxInputBytes, checkCancellation, yieldWorker) : undefined
  if (workbook.id !== context.unitId || previous && previous.id !== context.unitId) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式快照与工作簿任务标识不一致')
  const memory = estimateFormulaRecalculationMemory(task)
  const runner = new FormulaKernelRunner(loaded, context, memory.estimatedPeakBytes, checkCancellation, invoke)
  const session = createFormulaRecalculationSession(workbook, previous, { ...sheetFormulaHostPolicy(task.params.userId),
    now: new Date(task.params.now), randomSeed: task.params.randomSeed, numberFormatLocale: task.params.numberFormatLocale,
    maxCalculatedCells: task.params.maxCalculatedCells, customFunctions: task.params.customFunctions,
    initialCalculation: task.params.initialCalculation, ...runner.options,
  })
  const report = (stage: number) => progress(session.total ? session.processed / session.total : 1, {
    totalFormulasToCalculate: session.total, completedFormulasCount: session.processed,
    totalArrayFormulasToCalculate: session.totalArrayFormulas, completedArrayFormulasCount: session.processedArrayFormulas,
    formulaCycleIndex: session.formulaCycleIndex, stage })
  try {
    report(2)
    let done = false
    while (!done) {
      checkCancellation()
      try { done = session.step(64) }
      catch (error) {
        await runner.continue(error)
      }
      report(4)
      await yieldWorker()
    }
    checkCancellation()
    while (!session.finishStep(256)) await yieldWorker()
    const result = session.finish()
    runner.dispose()
    const snapshot = await encodeFormulaWorkbook(result.workbook, context.budget.maxOutputBytes, checkCancellation, yieldWorker)
    const calculatedPositions = new Uint32Array(result.recalculatedCells.length * 3)
    const sheets = new Map(result.workbook.sheets.map((sheet, index) => [sheet.id, index]))
    for (let index = 0; index < result.recalculatedCells.length; index++) {
      const cell = result.recalculatedCells[index]!; calculatedPositions.set([sheets.get(cell.sheetId)!, cell.row, cell.column], index * 3)
      if (index % 4096 === 0) await yieldWorker()
    }
    const detailsBytes = new TextEncoder().encode(JSON.stringify({ diagnostics: result.diagnostics,
      dependencies: [...result.graph.dependencies], dependents: [...result.graph.dependents].map(([key, values]) => [key, [...values]]), graphDiagnostics: result.graph.diagnostics }))
    const views = [...formulaWorkbookViews(snapshot), calculatedPositions, detailsBytes]
    if (views.reduce((total, view) => total + view.byteLength, 0) > context.budget.maxOutputBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式候选与依赖图输出超过预算')
    checkCancellation(); report(8)
    return { output: { kind: 'formulaRecalculation', snapshot, calculatedPositions, detailsBytes, kernelCount: runner.kernelCount,
      envelopeJsonConversions: task.previous ? 4 : 3 }, boundary: runner.boundary, formulaFunctions: runner.formulaFunctions,
      buffers: views.map(view => view.buffer as ArrayBuffer) }
  } finally { runner.dispose() }
}
