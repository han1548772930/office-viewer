import type { FormulaArrayResult, FormulaCellAddress, FormulaNode, FormulaRangeReference, FormulaValue } from './formula-types.ts'

export interface FormulaCustomFunctionDescriptor { id: number; name: string; asynchronous: boolean }
export type FormulaCustomResult = FormulaValue | FormulaArrayResult
export type FormulaCustomArgument = FormulaValue | FormulaArrayResult | FormulaCustomLambda
export interface FormulaCapturedArea { sheetId: string; reference: FormulaRangeReference; externalVersion?: string }
export type FormulaCustomCapture = FormulaCustomArgument | (FormulaCapturedArea & {
  kind: 'capturedReference'; additionalAreas?: FormulaCapturedArea[]
})
/** Bound computation AST and lexical values; no callback source code crosses the Worker boundary. */
export interface FormulaCustomLambda {
  kind: 'customLambda'
  externalCatalog?: { scope: string; version: string }
  externalBindings?: Array<{ slot: number; version: string }>
  sheetId?: string
  parameters: string[]
  body: FormulaNode
  captures: Array<{ name: string; value: FormulaCustomCapture }>
  depth: number
}
export interface FormulaCustomEvaluationState { address: FormulaCellAddress; value: FormulaCustomResult }
export interface FormulaCustomCall {
  functionId: number
  name: string
  callKey: string
  sheetId: string
  formulaCell?: Pick<FormulaCellAddress, 'row' | 'column'>
  arguments: FormulaCustomArgument[]
  /** Only included when a callback receives a lambda. The host seeds the same
   * evaluator with calculated values, preserving volatile/dependency results. */
  state?: FormulaCustomEvaluationState[]
}
export type FormulaCustomExecutor = (call: FormulaCustomCall) => FormulaCustomResult
export class FormulaCustomPending extends Error {
  readonly call: FormulaCustomCall;
  constructor(call: FormulaCustomCall) { super('A host custom function is pending');
    this.call = call;
     this.name = 'FormulaCustomPending' }
}
export interface FormulaCustomEvaluationOptions {
  customFunctions?: readonly FormulaCustomFunctionDescriptor[]
  customKernel?: FormulaCustomExecutor
}
export const isCustomLambda = (value: FormulaCustomCapture): value is FormulaCustomLambda =>
  value !== null && typeof value === 'object' && value.kind === 'customLambda'
