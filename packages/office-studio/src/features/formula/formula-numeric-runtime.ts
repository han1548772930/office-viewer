import type { FormulaNumericOutput, FormulaNumericTask } from '../../compute/formula-numeric-protocol.ts'

export type FormulaNumericExecutor = (task: FormulaNumericTask) => FormulaNumericOutput
/** The synchronous AST evaluator unwinds to its resumable cell boundary. It
 * resumes with the same AST semantics after the Worker supplies this kernel. */
export class FormulaKernelPending extends Error {
  constructor(readonly task: FormulaNumericTask, readonly cacheKey: string) { super('Formula numeric kernel is pending'); this.name = 'FormulaKernelPending' }
}
export class FormulaEvaluationAborted extends Error {
  constructor(readonly code: string, message: string) { super(message); this.name = 'FormulaEvaluationAborted' }
}
