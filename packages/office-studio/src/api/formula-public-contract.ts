import type { FormulaResultMatrix } from './formula-results.ts'
export type FormulaPublicScalar = number | string | boolean | null
export type IFormulaStringMap = Record<string, Record<string, FormulaResultMatrix<string[]>> | null | undefined>
export interface IFormulaExecuteResultItem { formula: string; value: FormulaPublicScalar | FormulaPublicScalar[][] }
export type IFormulaExecuteResultMap = Record<string, Record<string, FormulaResultMatrix<IFormulaExecuteResultItem[]>> | null | undefined>
export interface FormulaUnitRange {
  unitId: string
  sheetId: string
  range: { startRow: number; endRow: number; startColumn: number; endColumn: number }
}
export const FormulaDependencyTreeType = Object.freeze({ NORMAL_FORMULA: 0, OTHER_FORMULA: 1, FEATURE_FORMULA: 2 } as const)
export interface IFormulaDependencyTreeJsonBase {
  treeId: number; formula: string; row: number; column: number; unitId: string; subUnitId: string
  refOffsetX: number; refOffsetY: number; rangeList: FormulaUnitRange[]
  refTreeId: number | undefined; formulaId: string | null | undefined; featureId: string | null | undefined; type: 0 | 1 | 2 | null | undefined
}
export interface IFormulaDependencyTreeJson extends IFormulaDependencyTreeJsonBase { children: number[]; parents: number[] }
export interface IFormulaDependencyTreeFullJson extends IFormulaDependencyTreeJsonBase { children: IFormulaDependencyTreeJson[]; parents: IFormulaDependencyTreeJson[] }
export interface IFormulaDependentsAndInRangeResults { dependents: IFormulaDependencyTreeJson[]; inRanges: IFormulaDependencyTreeJson[] }
export const sequenceNodeType = Object.freeze({ NORMAL: 0, NUMBER: 1, STRING: 2, FUNCTION: 3, REFERENCE: 4, ARRAY: 5, DEFINED_NAME: 6, TABLE: 7 } as const)
export type SequenceNodeType = typeof sequenceNodeType[keyof typeof sequenceNodeType]
export interface ISequenceNode { nodeType: SequenceNodeType; token: string; startIndex: number; endIndex: number }
export interface IExprTreeNode { value: string; children: IExprTreeNode[]; startIndex: number; type?: SequenceNodeType }
export const CalculationMode = Object.freeze({ FORCED: 0, WHEN_EMPTY: 1, NO_CALCULATION: 2 } as const)
export type CalculationMode = typeof CalculationMode[keyof typeof CalculationMode]
