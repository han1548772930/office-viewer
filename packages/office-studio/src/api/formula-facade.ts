import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { ISetFormulaCalculationResultMutation } from './formula-results.ts'
import { cloneModel } from '../domain/serialization.ts'
import { FormulaLexerTreeBuilder } from '../features/formula/formula-lexer-facade.ts'
import { FormulaPublicQueryService } from './formula-public-queries.ts'
import { formulaPublicBatchService } from './formula-public-batch.ts'
import type { FormulaUnitRange, IExprTreeNode, ISequenceNode, IFormulaDependencyTreeJson, IFormulaDependencyTreeFullJson, IFormulaDependentsAndInRangeResults,
  IFormulaStringMap, IFormulaExecuteResultMap, CalculationMode } from './formula-public-contract.ts'
import type { IRegisterFunction, IRegisterAsyncFunction, FormulaCustomFunctionDescription } from '../features/formula/formula-custom-functions.ts'

/** Numeric values match the fixed v1.6.0 public runtime enum. */
export const FormulaExecutedStateType = Object.freeze({ INITIAL: 0, STOP_EXECUTION: 1, NOT_EXECUTED: 2, SUCCESS: 3 } as const)
export type FormulaExecutedStateType = typeof FormulaExecutedStateType[keyof typeof FormulaExecutedStateType]

export interface FormulaCalculationProcessingInfo {
  totalFormulasToCalculate: number
  completedFormulasCount: number
  totalArrayFormulasToCalculate: number
  completedArrayFormulasCount: number
  formulaCycleIndex: number
  stage: number
}

/** Public asynchronous calculation lifetime over the same command host used
 * by the Ribbon and editing APIs. Listener disposal also cancels queued delivery. */
export class FFormula {
  private readonly lexer = new FormulaLexerTreeBuilder()
  private readonly queries: FormulaPublicQueryService
  private readonly studio: OfficeStudio;
  constructor(studio: OfficeStudio) {
    this.studio = studio;
     this.queries = new FormulaPublicQueryService(studio) }
  executeCalculation(): void { this.studio.executeCommandSync('formula.command.calculate', undefined) }
  stopCalculation(): void { this.studio.executeCommandSync('formula.command.stop-calculation', undefined) }
  calculationStart(callback: (forceCalculation: boolean) => void): Disposable {
    return this.studio.events.addEvent('FormulaCalculationStarted', event => callback(event.forceCalculation))
  }
  calculationEnd(callback: (state: FormulaExecutedStateType) => void): Disposable {
    return this.studio.events.addEvent('FormulaCalculationEnded', event => callback(event.status === 'applied'
      ? FormulaExecutedStateType.SUCCESS : event.status === 'cancelled' ? FormulaExecutedStateType.STOP_EXECUTION : FormulaExecutedStateType.NOT_EXECUTED))
  }
  calculationProcessing(callback: (info: FormulaCalculationProcessingInfo) => void): Disposable {
    return this.studio.events.addEvent('FormulaCalculationProgress', ({ progress }) => {
      if (progress.formula) callback({ ...progress.formula })
    })
  }
  calculationResultApplied(callback: (result: ISetFormulaCalculationResultMutation) => void): Disposable {
    let released = false
    const subscription = this.studio.events.addEvent('FormulaCalculationResultApplied', event => {
      const result: ISetFormulaCalculationResultMutation = cloneModel({ unitData: event.unitData, unitOtherData: event.unitOtherData,
        ...(event.sourceFormulaData ? { sourceFormulaData: event.sourceFormulaData } : {}) })
      queueMicrotask(() => {
        if (released || this.studio.isDisposed) return
        try { callback(result) } catch (error) { this.studio.reportObserverError('FormulaCalculationResultApplied', error) }
      })
    })
    return { dispose: () => { released = true; subscription.dispose() } }
  }
  async onCalculationResultApplied(timeout?: number): Promise<void> {
    const ids = this.studio.getWorkbookIds()
    await Promise.all(ids.map(id => this.studio.waitForWorkbookFormulas(id, { timeoutMs: timeout })))
  }
  get lexerTreeBuilder(): FormulaLexerTreeBuilder { return this.lexer }
  moveFormulaRefOffset(formula: string, refOffsetX: number, refOffsetY: number, ignoreAbsolute?: boolean): string {
    return this.lexer.moveFormulaRefOffset(formula, refOffsetX, refOffsetY, ignoreAbsolute)
  }
  sequenceNodesBuilder(formula: string): Array<string | ISequenceNode> { return this.lexer.sequenceNodesBuilder(formula) }
  executeFormulas(formulas: IFormulaStringMap, timeout = 30_000): Promise<IFormulaExecuteResultMap> {
    return formulaPublicBatchService(this.studio).execute(formulas, timeout)
  }
  setInitialFormulaComputing(calculationMode: CalculationMode): void { this.studio.setInitialFormulaComputing(calculationMode) }
  setFormulaReturnDependencyTree(value: boolean): void { this.studio.setFormulaReturnDependencyTree(value) }
  registerFunction(name: string, func: IRegisterFunction, description?: FormulaCustomFunctionDescription): Disposable {
    return this.studio.registerFormulaFunction(name, func, description)
  }
  registerAsyncFunction(name: string, func: IRegisterAsyncFunction, description?: FormulaCustomFunctionDescription): Disposable {
    return this.studio.registerAsyncFormulaFunction(name, func, description)
  }
  getFormulaExpressTree(formula: string, unitId: string): IExprTreeNode | null { return this.lexer.getFormulaExprTree(formula, unitId) }
  getAllDependencyTrees(timeout = 30_000): Promise<IFormulaDependencyTreeJson[]> { return this.queries.all(timeout) }
  getCellDependencyTree(param: { unitId: string; sheetId: string; row: number; column: number }, timeout = 30_000): Promise<IFormulaDependencyTreeFullJson | undefined> {
    return this.queries.cell(param, timeout)
  }
  async getRangeDependents(unitRanges: FormulaUnitRange[], timeout = 30_000): Promise<IFormulaDependencyTreeJson[]> { return (await this.queries.range(unitRanges, timeout)).dependents }
  async getInRangeFormulas(unitRanges: FormulaUnitRange[], timeout = 30_000): Promise<IFormulaDependencyTreeJson[]> { return (await this.queries.range(unitRanges, timeout)).inRanges }
  getRangeDependentsAndInRangeFormulas(unitRanges: FormulaUnitRange[], timeout = 30_000): Promise<IFormulaDependentsAndInRangeResults> { return this.queries.range(unitRanges, timeout) }
}
