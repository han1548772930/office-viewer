import type { FormulaCellAddress } from '../features/formula/formula-types.ts'
import type { FormulaRecalculationParams, FormulaWorkbookSnapshot } from './formula-workbook-protocol.ts'
import { ComputeError } from './errors.ts'
import { estimateFormulaRecalculationMemory, validateFormulaRecalculationTask } from './formula-recalculation-tasks.ts'

export type GoalSeekAction = 'pause' | 'resume' | 'step' | 'stop'
export type GoalSeekStatus = 'running' | 'converged' | 'iterationLimit' | 'numericLimit' | 'invalidValue' | 'stopped'
export interface GoalSeekOptions {
  formulaCell: FormulaCellAddress
  changingCell: FormulaCellAddress
  targetValue: number
  tolerance: number
  maxIterations: number
}
export interface GoalSeekState {
  status: GoalSeekStatus
  nextValue: number | null
  changingValue: number | null
  currentValue: number | null
  iteration: number
  evaluations: number
}
export interface GoalSeekProgress extends GoalSeekState { paused: boolean }
export interface GoalSeekTask {
  kind: 'goalSeek'
  snapshot: FormulaWorkbookSnapshot
  params: FormulaRecalculationParams
  options: GoalSeekOptions
}
export interface GoalSeekOutput { kind: 'goalSeek'; state: GoalSeekState; kernelCount: number; formulaError?: string }
const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)
const finite = (value: unknown): value is number => typeof value === 'number' && Number.isFinite(value)
export function isGoalSeekAction(value: unknown): value is GoalSeekAction { return typeof value === 'string' && ['pause', 'resume', 'step', 'stop'].includes(value) }
export function validateGoalSeekOptions(value: unknown): asserts value is GoalSeekOptions {
  if (!record(value) || Object.keys(value).some(key => !['formulaCell', 'changingCell', 'targetValue', 'tolerance', 'maxIterations'].includes(key))
    || !finite(value.targetValue) || !finite(value.tolerance) || value.tolerance <= 0
    || !Number.isSafeInteger(value.maxIterations) || Number(value.maxIterations) < 1 || Number(value.maxIterations) > 10_000) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '单变量求解的目标、容差或迭代次数无效。')
  }
  for (const address of [value.formulaCell, value.changingCell]) {
    if (!record(address) || typeof address.sheetId !== 'string' || !address.sheetId.trim() || address.sheetId.length > 4096
      || !Number.isSafeInteger(address.row) || Number(address.row) < 0 || Number(address.row) >= 1_048_576
      || !Number.isSafeInteger(address.column) || Number(address.column) < 0 || Number(address.column) >= 16_384
      || Object.keys(address).some(key => !['sheetId', 'row', 'column'].includes(key))) throw new ComputeError('COMPUTE_INVALID_INPUT', '单变量求解需要一个公式格和一个可变格。')
  }
}
export function validateGoalSeekTask(value: unknown): asserts value is GoalSeekTask {
  if (!record(value) || value.kind !== 'goalSeek' || !record(value.params) || value.params.previousCells !== 0) throw new ComputeError('COMPUTE_INVALID_INPUT', '单变量求解任务无效。')
  validateGoalSeekOptions(value.options)
  validateFormulaRecalculationTask({ kind: 'formulaRecalculation', snapshot: value.snapshot, params: value.params })
}
export function goalSeekMemory(task: GoalSeekTask) {
  return estimateFormulaRecalculationMemory({ kind: 'formulaRecalculation', snapshot: task.snapshot, params: task.params })
}
export function readGoalSeekState(value: unknown, maximum = 10_000): GoalSeekState | null {
  if (!record(value) || !['running', 'converged', 'iterationLimit', 'numericLimit', 'invalidValue', 'stopped'].includes(String(value.status))
    || !Number.isSafeInteger(value.iteration) || Number(value.iteration) < 0 || Number(value.iteration) > maximum
    || !Number.isSafeInteger(value.evaluations) || Number(value.evaluations) < Number(value.iteration) || Number(value.evaluations) > maximum * 3 + 2
    || ![value.nextValue, value.changingValue, value.currentValue].every(item => item === null || finite(item))
    || (value.changingValue === null) !== (value.currentValue === null)
    || (value.status === 'running') !== (value.nextValue !== null)) return null
  return { status: value.status as GoalSeekStatus, nextValue: value.nextValue as number | null,
    changingValue: value.changingValue as number | null, currentValue: value.currentValue as number | null,
    iteration: Number(value.iteration), evaluations: Number(value.evaluations) }
}
export function readGoalSeekOutput(value: unknown, task: GoalSeekTask): GoalSeekOutput | null {
  if (!record(value) || value.kind !== 'goalSeek' || !Number.isSafeInteger(value.kernelCount) || Number(value.kernelCount) < 1
    || value.formulaError !== undefined && (typeof value.formulaError !== 'string' || value.formulaError.length > 4096)) return null
  const state = readGoalSeekState(value.state, task.options.maxIterations)
  if (!state || state.status === 'running' || state.status === 'converged' && (state.currentValue === null
    || Math.abs(state.currentValue - task.options.targetValue) >= task.options.tolerance)) return null
  return { kind: 'goalSeek', state, kernelCount: Number(value.kernelCount), ...(typeof value.formulaError === 'string' ? { formulaError: value.formulaError } : {}) }
}
