import type { FormulaCellAddress } from '../features/formula/formula-types.ts'
import type { FormulaRecalculationParams, FormulaWorkbookSnapshot } from './formula-workbook-protocol.ts'
import { estimateFormulaRecalculationMemory, validateFormulaRecalculationTask } from './formula-recalculation-tasks.ts'
import { ComputeError } from './errors.ts'
import { isLiveArrayBufferView } from '../platform/wasm/task-protocol.ts'

export interface SolverConstraint { left: FormulaCellAddress; relation: '<=' | '=' | '>='; right: number | FormulaCellAddress }
export interface SolverOptions {
  objective: FormulaCellAddress
  changingCells: FormulaCellAddress[]
  optimize: 'max' | 'min' | 'value'
  targetValue: number
  constraints: SolverConstraint[]
  nonNegative: boolean
  precision: number
  automaticScaling: boolean
  maxIterations: number
  maxTimeSeconds: number
}
export type SolverStatus = 'building' | 'running' | 'optimal' | 'infeasible' | 'unbounded' | 'nonlinear' | 'linearityUnproven'
  | 'invalidValue' | 'iterationLimit' | 'timeLimit' | 'stopped' | 'numericLimit'
export type SolverAction = 'pause' | 'resume' | 'step' | 'stop'
export interface SolverState { status: SolverStatus; iteration: number; evaluations: number; feasible: boolean; objective: number | null }
export interface SolverProgress extends SolverState { paused: boolean }
export interface SolverTask { kind: 'solver'; snapshot: FormulaWorkbookSnapshot; params: FormulaRecalculationParams; options: SolverOptions; waitAtLimits?: boolean }
export interface SolverOutput { kind: 'solver'; state: SolverState; values: Float64Array; kernelCount: number; diagnostic?: string }
const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)
const finite = (value: unknown): value is number => typeof value === 'number' && Number.isFinite(value)
export const solverCellKey = (cell: FormulaCellAddress) => JSON.stringify([cell.sheetId, cell.row, cell.column])
export function isSolverAddress(value: unknown): value is FormulaCellAddress {
  return record(value) && Object.keys(value).every(key => ['sheetId', 'row', 'column'].includes(key))
    && typeof value.sheetId === 'string' && !!value.sheetId.trim() && value.sheetId.length <= 4096
    && Number.isSafeInteger(value.row) && Number(value.row) >= 0 && Number(value.row) < 1_048_576
    && Number.isSafeInteger(value.column) && Number(value.column) >= 0 && Number(value.column) < 16_384
}
export function validateSolverOptions(value: unknown): asserts value is SolverOptions {
  if (!record(value) || Object.keys(value).some(key => !['objective', 'changingCells', 'optimize', 'targetValue', 'constraints',
    'nonNegative', 'precision', 'automaticScaling', 'maxIterations', 'maxTimeSeconds'].includes(key))
    || !isSolverAddress(value.objective) || !Array.isArray(value.changingCells) || !value.changingCells.length || value.changingCells.length > 200
    || !value.changingCells.every(isSolverAddress) || new Set(value.changingCells.map(solverCellKey)).size !== value.changingCells.length
    || !['max', 'min', 'value'].includes(String(value.optimize)) || !finite(value.targetValue)
    || !Array.isArray(value.constraints) || value.constraints.length > 10_000
    || typeof value.nonNegative !== 'boolean' || typeof value.automaticScaling !== 'boolean'
    || !finite(value.precision) || value.precision < 0 || value.precision >= 1
    || !Number.isSafeInteger(value.maxIterations) || Number(value.maxIterations) < 1 || Number(value.maxIterations) > 1_000_000
    || !Number.isSafeInteger(value.maxTimeSeconds) || Number(value.maxTimeSeconds) < 1 || Number(value.maxTimeSeconds) > 86_400) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '规划求解的目标、变量、精度或限额无效。')
  }
  for (const entry of value.constraints) {
    if (!record(entry) || Object.keys(entry).some(key => !['left', 'relation', 'right'].includes(key))
      || !isSolverAddress(entry.left) || !['<=', '=', '>='].includes(String(entry.relation))
      || !finite(entry.right) && !isSolverAddress(entry.right)) throw new ComputeError('COMPUTE_INVALID_INPUT', '规划求解约束无效。')
  }
}
export function solverRowCount(options: SolverOptions): number {
  return options.constraints.reduce((count, entry) => count + (entry.relation === '=' ? 2 : 1), options.optimize === 'value' ? 2 : 0)
}
export function solverAffinityWorkBudget(task: SolverTask): number {
  return Math.min(200_000, Math.max(4096, task.params.sourceCells * 32 + 4096))
}
export function solverMemory(task: SolverTask) {
  const base = estimateFormulaRecalculationMemory({ kind: 'formulaRecalculation', snapshot: task.snapshot, params: task.params })
  const n = task.options.changingCells.length, rows = solverRowCount(task.options), columns = n * (task.options.nonNegative ? 1 : 2)
  // JS coefficients + retained input + tableau + samples/result. Formula caches
  // are released between trials. This is a budget estimate, not a heap measure.
  const matrix = (rows + 1) * (n + 1) * 8
  return { inputBytes: base.inputBytes, estimatedPeakBytes: base.estimatedPeakBytes + matrix * 3 + solverAffinityWorkBudget(task) * 256 + 8 * 1024 * 1024
    + (rows + 2) * (columns + 2) * 8 + (rows + 1) * 128 + n * 128 + task.options.constraints.length * 512 }
}
export function validateSolverTask(value: unknown): asserts value is SolverTask {
  if (!record(value) || value.kind !== 'solver' || !record(value.params) || value.params.previousCells !== 0) throw new ComputeError('COMPUTE_INVALID_INPUT', '规划求解任务无效。')
  validateSolverOptions(value.options)
  if (value.waitAtLimits !== undefined && typeof value.waitAtLimits !== 'boolean') throw new ComputeError('COMPUTE_INVALID_INPUT', '求解限额控制无效。')
  validateFormulaRecalculationTask({ kind: 'formulaRecalculation', snapshot: value.snapshot, params: value.params })
}
export function readSolverState(value: unknown): SolverState | null {
  if (!record(value) || !['building', 'running', 'optimal', 'infeasible', 'unbounded', 'nonlinear', 'linearityUnproven', 'invalidValue', 'iterationLimit', 'timeLimit', 'stopped', 'numericLimit'].includes(String(value.status))
    || !Number.isSafeInteger(value.iteration) || Number(value.iteration) < 0 || Number(value.iteration) > 1_000_000
    || !Number.isSafeInteger(value.evaluations) || Number(value.evaluations) < 0 || Number(value.evaluations) > 1000
    || typeof value.feasible !== 'boolean' || value.objective !== null && !finite(value.objective)
    || value.feasible && value.objective === null || !value.feasible && value.objective !== null || value.status === 'optimal' && !value.feasible
    || ['building', 'infeasible', 'nonlinear', 'linearityUnproven', 'invalidValue', 'numericLimit'].includes(String(value.status)) && value.feasible) return null
  return { status: value.status as SolverStatus, iteration: Number(value.iteration), evaluations: Number(value.evaluations),
    feasible: value.feasible, objective: value.objective as number | null }
}
export function readSolverOutput(value: unknown, task: SolverTask): SolverOutput | null {
  if (!record(value) || value.kind !== 'solver' || !(value.values instanceof Float64Array) || !isLiveArrayBufferView(value.values)
    || !Number.isSafeInteger(value.kernelCount) || Number(value.kernelCount) < 0
    || value.diagnostic !== undefined && (typeof value.diagnostic !== 'string' || value.diagnostic.length > 4096)) return null
  const state = readSolverState(value.state)
  if (!state || ['building', 'running'].includes(state.status) || value.values.length !== (state.feasible ? task.options.changingCells.length : 0)
    || !value.values.every(Number.isFinite)) return null
  return { kind: 'solver', state, values: value.values, kernelCount: Number(value.kernelCount),
    ...(typeof value.diagnostic === 'string' ? { diagnostic: value.diagnostic } : {}) }
}
