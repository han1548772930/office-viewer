import { createFormulaExpressionSession } from '../features/formula/formula-engine.ts'
import { sheetFormulaHostPolicy } from '../features/sheet-workbench/sheet-formula-policy.ts'
import { goalSeekCells, goalSeekTrialCell } from '../features/sheet-workbench/sheet-goal-seek-model.ts'
import { ComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'
import { decodeFormulaWorkbook } from './formula-workbook-codec.ts'
import { FormulaKernelRunner, type FormulaFunctionInvoker } from './formula-kernel-runner.worker.ts'
import { goalSeekMemory, readGoalSeekState, type GoalSeekTask, type GoalSeekOutput, type GoalSeekProgress } from './goal-seek-protocol.ts'
import type { GoalSeekGate } from './goal-seek-gate.ts'
import type { LoadedComputeWasm } from './wasm.worker.ts'
import { readBoundaryCopyStats, requireMatchingWasmResult, type WasmTaskControl } from '../platform/wasm/task-protocol.ts'

export async function calculateGoalSeek(loaded: LoadedComputeWasm, task: GoalSeekTask, context: WasmTaskControl,
  gate: GoalSeekGate, check: () => void, progress: (state: GoalSeekProgress) => void, invoke?: FormulaFunctionInvoker) {
  let trial = 0
  const runner = new FormulaKernelRunner(loaded, context, goalSeekMemory(task).estimatedPeakBytes, check,
    invoke ? packet => invoke({ ...packet, goalSeekInput: trial }) : undefined)
  try {
    const workbook = await decodeFormulaWorkbook(task.snapshot, context.budget.maxInputBytes, check, runner.yield)
    if (workbook.id !== context.unitId) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '求解工作簿标识不一致。')
    const cells = goalSeekCells(workbook, task.options), policy = sheetFormulaHostPolicy(task.params.userId)
    for (const [sheet, address] of [[cells.formulaSheet, task.options.formulaCell], [cells.changingSheet, task.options.changingCell]] as const) {
      if (policy.canReadCell?.(sheet, address.row, address.column) === false) throw new ComputeError('COMPUTE_INVALID_INPUT', '没有求解单元格的读取权限。')
    }
    const owner = loaded.module.create_goal_seek({ context, params: { initialValue: cells.initialValue, targetValue: task.options.targetValue,
      tolerance: task.options.tolerance, maxIterations: task.options.maxIterations } })
    if (!isRecord(owner) || !['state', 'observe', 'stop', 'metadata', 'free'].every(key => typeof owner[key] === 'function')) {
      if (isRecord(owner) && typeof owner.free === 'function') owner.free()
      throw new ComputeError('COMPUTE_WASM_API_MISSING', '单变量求解缺少完整的状态所有权接口。')
    }
    try {
      const read = (raw: unknown) => {
        const state = readGoalSeekState(raw, task.options.maxIterations)
        if (!state) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '求解内核状态无效。')
        return state
      }
      let state = read(owner.state()), formulaError: string | undefined
      const report = () => { gate.update(state); progress({ ...state, paused: gate.paused && state.status === 'running' }) }
      gate.onChange = report
      report()
      while (state.status === 'running') {
        await gate.checkpoint(state, check)
        if (gate.stopped) { state = read(owner.stop()); report(); break }
        trial = state.nextValue!
        cells.changingSheet.cells[cells.changingKey] = goalSeekTrialCell(cells.changing, task.options.changingCell, trial)
        const session = createFormulaExpressionSession(workbook, { ...policy, ...runner.options,
          now: new Date(task.params.now), randomSeed: task.params.randomSeed, numberFormatLocale: task.params.numberFormatLocale,
          maxCalculatedCells: task.params.maxCalculatedCells, customFunctions: task.params.customFunctions })
        while (true) {
          check()
          try {
            const result = session.evaluateExpression(cells.formula, cells.formulaSheet.id, task.options.formulaCell, `goal/${state.evaluations}`, true)
            const numeric = typeof result === 'number' && Number.isFinite(result)
            if (!numeric) formulaError = result && typeof result === 'object' && result.kind === 'error' ? result.code : '公式没有返回有限数值。'
            state = read(owner.observe(numeric ? result : NaN))
            break
          } catch (error) { await runner.continue(error) }
        }
        report(); runner.dispose(); await runner.yield()
      }
      check()
      const metadata = requireMatchingWasmResult(owner.metadata(), context), boundary = readBoundaryCopyStats(metadata.transfer)
      for (const key of Object.keys(boundary) as Array<keyof typeof boundary>) boundary[key] += runner.boundary[key]
      const output: GoalSeekOutput = { kind: 'goalSeek', state, kernelCount: runner.kernelCount + 1, ...(formulaError ? { formulaError } : {}) }
      return { output, boundary, buffers: [] as ArrayBuffer[], formulaFunctions: runner.formulaFunctions }
    } finally { gate.onChange = undefined; owner.free() }
  } finally { runner.dispose() }
}
