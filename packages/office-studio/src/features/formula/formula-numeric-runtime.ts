import type { FormulaNumericOutput, FormulaNumericTask } from '../../compute/formula-numeric-protocol.ts'

export type FormulaNumericExecutor = (task: FormulaNumericTask) => FormulaNumericOutput
/** The synchronous AST evaluator unwinds to its resumable cell boundary. It
 * resumes with the same AST semantics after the Worker supplies this kernel. */
export class FormulaKernelPending extends Error {
  readonly task: FormulaNumericTask;
  readonly cacheKey: string;
  constructor(task: FormulaNumericTask, cacheKey: string) { super('Formula numeric kernel is pending');
    this.task = task; this.cacheKey = cacheKey;
     this.name = 'FormulaKernelPending' }
}
export class FormulaEvaluationAborted extends Error {
  readonly code: string;
  constructor(code: string, message: string) { super(message);
    this.code = code;
     this.name = 'FormulaEvaluationAborted' }
}
