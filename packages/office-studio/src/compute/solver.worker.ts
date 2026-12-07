import { createFormulaExpressionSession } from '../features/formula/formula-engine.ts'
import { sheetFormulaHostPolicy } from '../features/sheet-workbench/sheet-formula-policy.ts'
import { solverCells, solverReadAddresses } from '../features/sheet-workbench/sheet-solver-model.ts'
import { proveSolverAffinity } from '../features/sheet-workbench/sheet-solver-affinity.ts'
import { solverCoefficientResolved } from './solver-coefficient-resolution.ts'
import { goalSeekTrialCell } from '../features/sheet-workbench/sheet-goal-seek-model.ts'
import { ComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'
import { decodeFormulaWorkbook } from './formula-workbook-codec.ts'
import { FormulaKernelRunner, type FormulaFunctionInvoker } from './formula-kernel-runner.worker.ts'
import { solverAffinityWorkBudget, solverCellKey, solverMemory, solverRowCount, readSolverState, type SolverTask, type SolverOutput, type SolverProgress, type SolverState } from './solver-protocol.ts'
import type { GoalSeekGate } from './goal-seek-gate.ts'
import type { LoadedComputeWasm, WasmLinearProgramOwner } from './wasm.worker.ts'
import { readBoundaryCopyStats, requireIndependentOutput, requireMatchingWasmResult, type BoundaryCopyStats, type WasmTaskControl } from '../platform/wasm/task-protocol.ts'

class SolverTrialError extends Error {
  readonly status: 'invalidValue' | 'nonlinear' | 'linearityUnproven' | 'stopped' | 'timeLimit' | 'numericLimit'
  constructor(status: 'invalidValue' | 'nonlinear' | 'linearityUnproven' | 'stopped' | 'timeLimit' | 'numericLimit', message: string) { super(message)
    this.status = status
  }
}
export async function calculateSolver(loaded: LoadedComputeWasm, task: SolverTask, context: WasmTaskControl,
  gate: GoalSeekGate, check: () => void, progress: (state: SolverProgress) => void, invoke?: FormulaFunctionInvoker) {
  const options = task.options, n = options.changingCells.length, rows = solverRowCount(options), width = n + 1
  let trial = new Array<number>(n).fill(0), owner: WasmLinearProgramOwner | undefined, kernelCount = 0
  let state: SolverState = { status: 'building', iteration: 0, evaluations: 0, feasible: false, objective: null }
  let values: Float64Array = new Float64Array(0), diagnostic: string | undefined, boundary: BoundaryCopyStats | undefined
  let until = performance.now() + options.maxTimeSeconds * 1000, iterationLimit = options.maxIterations
  const runner = new FormulaKernelRunner(loaded, context, solverMemory(task).estimatedPeakBytes, check,
    invoke ? packet => invoke({ ...packet, solverInputs: [...trial] }) : undefined)
  const report = () => { gate.update(state); progress({ ...state, paused: gate.paused }) }
  const checkpoint = async () => {
    await gate.checkpoint(state, check)
    if (gate.stopped) throw new SolverTrialError('stopped', '求解已停止。')
    if (performance.now() >= until) {
      if (!task.waitAtLimits) throw new SolverTrialError('timeLimit', '已达到求解时间限额。')
      const previousStatus = state.status
      state.status = 'timeLimit'; gate.control('pause'); report(); await gate.checkpoint(state, check)
      if (gate.stopped) throw new SolverTrialError('stopped', '求解已停止。')
      until = performance.now() + options.maxTimeSeconds * 1000; state.status = previousStatus
    }
  }
  gate.onChange = report
  try {
    try {
      const workbook = await decodeFormulaWorkbook(task.snapshot, context.budget.maxInputBytes, check, runner.yield)
      if (workbook.id !== context.unitId) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '规划求解工作簿标识不一致。')
      const changing = solverCells(workbook, options), policy = sheetFormulaHostPolicy(task.params.userId)
      const addresses = solverReadAddresses(options), cells = addresses.map(address => {
        const sheet = workbook.sheets.find(sheet => sheet.id === address.sheetId)!
        if (policy.canReadCell?.(sheet, address.row, address.column) === false) throw new ComputeError('COMPUTE_INVALID_INPUT', '没有求解引用的读取权限。')
        return { address, sheet, key: `${address.row}:${address.column}` }
      })
      const indices = new Map(addresses.map((address, index) => [solverCellKey(address), index]))
      const objectiveIndex = indices.get(solverCellKey(options.objective))!
      const expressions = options.constraints.map(entry => ({ left: indices.get(solverCellKey(entry.left))!,
        right: typeof entry.right === 'number' ? { constant: entry.right } : { index: indices.get(solverCellKey(entry.right))! }, relation: entry.relation }))
      const evaluate = async (input: number[], final = false): Promise<Float64Array> => {
        if (final) check(); else await checkpoint()
        trial = input
        changing.forEach((cell, index) => { cell.changingSheet.cells[cell.changingKey] = goalSeekTrialCell(cell.changing, options.changingCells[index]!, input[index]!) })
        const session = createFormulaExpressionSession(workbook, { ...policy, ...runner.options,
          now: new Date(task.params.now), randomSeed: task.params.randomSeed, numberFormatLocale: task.params.numberFormatLocale,
          maxCalculatedCells: task.params.maxCalculatedCells, customFunctions: task.params.customFunctions })
        const evaluated = new Float64Array(cells.length)
        try {
          for (let index = 0; index < cells.length; index += 1) {
            const { address, sheet, key } = cells[index]!, cell = sheet.cells[key]
            while (true) {
              check()
              let result: unknown
              try { result = cell?.formula ? session.evaluateExpression(cell.formula, sheet.id, address, `solver/${state.evaluations}/${index}`, true) : cell?.value ?? 0 }
              catch (error) { await runner.continue(error); continue }
              if (result === '') result = 0
              if (typeof result !== 'number' || !Number.isFinite(result)) throw new SolverTrialError('invalidValue', `求解引用 ${sheet.name}!${key} 没有返回有限数值。`)
              evaluated[index] = result; break
            }
          }
          const output = new Float64Array(rows + 1); output[0] = evaluated[objectiveIndex]!
          let row = 1
          for (const entry of expressions) {
            const right = 'constant' in entry.right ? entry.right.constant! : evaluated[entry.right.index]!
            const value = evaluated[entry.left]! - right
            output[row++] = entry.relation === '>=' ? -value : value
            if (entry.relation === '=') output[row++] = -value
          }
          if (options.optimize === 'value') { output[row++] = output[0]! - options.targetValue; output[row] = options.targetValue - output[0]! }
          if (!output.every(Number.isFinite)) throw new SolverTrialError('invalidValue', '约束计算发生数值溢出。')
          state.evaluations += 1; report(); return output
        } finally { runner.dispose(); await runner.yield() }
      }
      const baseline = await evaluate(new Array(n).fill(0))
      const certificate = await proveSolverAffinity(workbook, options.changingCells, addresses, { ...policy,
        customFunctions: task.params.customFunctions, maxWork: solverAffinityWorkBudget(task),
        checkpoint: async () => { await runner.yield(); await checkpoint() } })
      if (!certificate.proven) throw new SolverTrialError('linearityUnproven', certificate.reason)
      const rowDependencies = [new Set(certificate.dependencies[objectiveIndex])]
      for (const entry of expressions) {
        const dependencies = 'index' in entry.right && entry.right.index === entry.left ? new Set<number>()
          : new Set([...certificate.dependencies[entry.left]!, ...('index' in entry.right ? certificate.dependencies[entry.right.index!]! : [])])
        rowDependencies.push(dependencies)
        if (entry.relation === '=') rowDependencies.push(dependencies)
      }
      if (options.optimize === 'value') rowDependencies.push(rowDependencies[0]!, rowDependencies[0]!)
      const matrix = new Float64Array((rows + 1) * width)
      for (let row = 0; row <= rows; row += 1) matrix[row * width + n] = baseline[row]!
      const equal = (actual: number, expected: number) => Number.isFinite(actual) && Number.isFinite(expected)
        && Math.abs(actual - expected) <= Math.max(options.precision, 1e-9) * Math.max(1, Math.abs(actual), Math.abs(expected))
      for (let column = 0; column < n; column += 1) {
        const input = new Array<number>(n).fill(0); input[column] = 1
        const first = await evaluate(input); input[column] = 2
        const second = await evaluate(input)
        for (let row = 0; row <= rows; row += 1) {
          const coefficient = first[row]! - baseline[row]!
          if (!solverCoefficientResolved(baseline[row]!, first[row]!, second[row]!, rowDependencies[row]!.has(column))) {
            throw new SolverTrialError('numericLimit', '目标或约束的常数吸收了变量变化，无法可靠恢复线性系数；请调整公式量级。')
          }
          if (!Number.isFinite(coefficient) || !equal(second[row]!, baseline[row]! + 2 * coefficient)) throw new SolverTrialError('nonlinear', '目标或约束不满足线性条件。')
          matrix[row * width + column] = coefficient
        }
      }
      // Mixed probes detect interactions (such as x*y) invisible to axis probes.
      for (const scale of [0.37, 1.73]) {
        const input = Array.from({ length: n }, (_, index) => scale * (1 + index % 7 / 10)), actual = await evaluate(input)
        for (let row = 0; row <= rows; row += 1) {
          let expected = baseline[row]!
          for (let column = 0; column < n; column += 1) expected += matrix[row * width + column]! * input[column]!
          if (!equal(actual[row]!, expected)) throw new SolverTrialError('nonlinear', '多个变量组合后，目标或约束不满足线性条件。')
        }
      }
      for (let row = 1; row <= rows; row += 1) matrix[row * width + n] *= -1
      // ONLYOFFICE SolverDlg's valueOf mode asks for feasibility at a target.
      // The two target inequalities already constrain the original objective.
      // Optimizing it again creates redundant reduced-cost cancellation in Phase II.
      if (options.optimize === 'value') {
        matrix.fill(0, 0, n)
        matrix[n] = options.targetValue
      }
      owner = loaded.module.create_linear_program(matrix, { context, params: { variables: n, constraints: rows,
        nonNegative: options.nonNegative, maximize: options.optimize !== 'min', precision: options.precision, automaticScaling: options.automaticScaling } })
      if (!isRecord(owner) || !['state', 'step', 'copy_solution', 'metadata', 'free'].every(key => typeof owner?.[key as keyof WasmLinearProgramOwner] === 'function')) {
        if (isRecord(owner) && typeof owner.free === 'function') owner.free()
        owner = undefined; throw new ComputeError('COMPUTE_WASM_API_MISSING', '规划求解缺少完整的 WASM 所有权接口。')
      }
      kernelCount = 1
      const read = (raw: unknown) => {
        if (!isRecord(raw) || !['running', 'optimal', 'infeasible', 'unbounded', 'numericLimit'].includes(String(raw.status))) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '线性内核状态无效。')
        const result = readSolverState({ ...raw, evaluations: state.evaluations })
        if (!result) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '线性内核状态无效。')
        return result
      }
      state = read(owner.state()); report()
      while (state.status === 'running') {
        await gate.checkpoint(state, check)
        if (gate.stopped) { state.status = 'stopped'; break }
        const timeLimit = performance.now() >= until
        if (timeLimit || state.iteration >= iterationLimit) {
          state.status = timeLimit ? 'timeLimit' : 'iterationLimit'
          if (!task.waitAtLimits || state.iteration >= 1_000_000) break
          gate.control('pause'); report(); await gate.checkpoint(state, check)
          if (gate.stopped) { state.status = 'stopped'; break }
          iterationLimit = Math.min(1_000_000, state.iteration + options.maxIterations)
          until = performance.now() + options.maxTimeSeconds * 1000; state.status = 'running'
        }
        state = read(owner.step(32_768)); report(); await runner.yield()
      }
      if (state.feasible) {
        values = owner.copy_solution()
        if (!(values instanceof Float64Array) || values.length !== n || !values.every(Number.isFinite)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '求解向量无效。')
        requireIndependentOutput(values, loaded.memory)
        // The structural certificate and probes do not remove floating-point
        // error. Re-evaluate every original formula at the returned basis.
        const finalStatus = state.status
        until = Infinity
        const final = await evaluate(Array.from(values), true), tolerance = options.precision
        let affine = true
        for (let row = options.optimize === 'value' ? 1 : 0; row <= rows; row += 1) {
          let expected = baseline[row]!
          for (let column = 0; column < n; column++) expected += matrix[row * width + column]! * values[column]!
          if (!equal(final[row]!, expected)) affine = false
        }
        if (!affine || !equal(final[0]!, state.objective!) || final.subarray(1).some(value => value > tolerance)
          || options.nonNegative && values.some(value => value < -tolerance)) {
          state = { ...state, status: affine ? 'numericLimit' : 'nonlinear', feasible: false, objective: null }; values = new Float64Array(0)
          diagnostic = affine ? '候选解超出原始约束精度，结果未应用。' : '候选解的实际公式值或约束与线性模型不一致，结果未应用。'
        } else { state = { ...state, status: finalStatus, objective: final[0]! } }
      }
    } catch (error) {
      if (!(error instanceof SolverTrialError)) throw error
      state = { ...state, status: error.status, feasible: false, objective: null }; values = new Float64Array(0); diagnostic = error.message
    }
    check(); report()
    boundary = owner ? readBoundaryCopyStats(requireMatchingWasmResult(owner.metadata(), context).transfer) : { ...runner.boundary,
      inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0, rustBufferClones: 0, controlDtoConversions: 0, jsonConversions: 0 }
    for (const key of Object.keys(boundary) as Array<keyof BoundaryCopyStats>) boundary[key] += runner.boundary[key]
    const output: SolverOutput = { kind: 'solver', state, values, kernelCount: kernelCount + runner.kernelCount, ...(diagnostic ? { diagnostic } : {}) }
    return { output, boundary, buffers: [requireIndependentOutput(values, loaded.memory)], formulaFunctions: runner.formulaFunctions }
  } finally { gate.onChange = undefined; owner?.free(); runner.dispose() }
}
