import type { CellRange, CellScalar, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import type { FormulaNumericExecutor } from './formula-numeric-runtime.ts'
import type { FormulaRegexExecutor } from './formula-regex-runtime.ts'
import type { FormulaCustomEvaluationOptions, FormulaCustomEvaluationState, FormulaCustomResult } from './formula-custom-runtime.ts'

export interface FormulaReference {
  kind: 'cell'
  sheetName?: string
  row: number
  column: number
  absoluteRow: boolean
  absoluteColumn: boolean
}

export interface FormulaRangeReference {
  kind: 'range'
  sheetName?: string
  start: FormulaReference
  end: FormulaReference
}

export interface FormulaLiteralNode { kind: 'literal'; value: CellScalar }
export interface FormulaErrorNode { kind: 'error'; code: string }
export interface FormulaReferenceNode { kind: 'reference'; reference: FormulaReference }
export interface FormulaRangeNode { kind: 'range'; reference: FormulaRangeReference }
export interface FormulaNameNode { kind: 'name'; name: string; sheetName?: string }
export interface FormulaStructuredReferenceNode { kind: 'structured'; tableName?: string; sheetName?: string; specifier: string }
export interface FormulaUnaryNode { kind: 'unary'; operator: '+' | '-' | '@'; operand: FormulaNode }
export interface FormulaBinaryNode { kind: 'binary'; operator: string; left: FormulaNode; right: FormulaNode }
export interface FormulaFunctionNode { kind: 'function'; name: string; arguments: FormulaNode[] }
export interface FormulaArrayNode { kind: 'array'; rows: FormulaNode[][] }
export interface FormulaInvocationNode { kind: 'invocation'; callee: FormulaNode; arguments: FormulaNode[] }
export interface FormulaSpillNode { kind: 'spill'; operand: FormulaNode }
export type FormulaNode = FormulaLiteralNode | FormulaErrorNode | FormulaReferenceNode | FormulaRangeNode | FormulaNameNode | FormulaStructuredReferenceNode | FormulaUnaryNode | FormulaBinaryNode | FormulaFunctionNode | FormulaArrayNode | FormulaInvocationNode | FormulaSpillNode

export interface FormulaCellAddress { sheetId: string; row: number; column: number }
export interface FormulaEngineDiagnostic {
  code: string
  message: string
  cell: FormulaCellAddress
  formula: string
  iterations?: number
  converged?: boolean
  groupId?: string
}
export interface FormulaDependencyGraph {
  /** Sparse range-aware references; no million-cell expansion for whole-column ranges. */
  dependencies: Map<string, Array<FormulaReference | FormulaRangeReference>>
  dependents: Map<string, Set<string>>
  diagnostics: FormulaEngineDiagnostic[]
}
export interface FormulaRecalculationResult {
  workbook: WorkbookModel
  graph: FormulaDependencyGraph
  recalculatedCells: FormulaCellAddress[]
  diagnostics: FormulaEngineDiagnostic[]
}

export interface FormulaEvaluationOptions extends FormulaCustomEvaluationOptions {
  /** Initialization only: retain non-null author caches, including false/0/"". */
  initialCalculation?: 'forced' | 'whenEmpty'
  /** Host calculation service supplies a resumable Rust numeric boundary. */
  numericKernel?: FormulaNumericExecutor
  regexKernel?: FormulaRegexExecutor
  /** Cumulative workbook output budget, independent of each array's shape. */
  maxCalculatedCells?: number
  randomSeed?: number
  /** Display formatting uses the host region; scalar formula results are locale independent. */
  numberFormatLocale?: string
  /** A fixed clock value for deterministic evaluation and consistent recalculation. */
  now?: Date
  /** Cell whose formula is evaluated, including conditional formulas outside the stored cell map. */
  formulaCell?: Pick<FormulaCellAddress, 'row' | 'column'>
  /** Optional host policy, applied before actual reads and nested formula/cache access. */
  canReadCell?: (sheet: SpreadsheetSheet, row: number, column: number) => boolean
  /** Full ranges, including blank cells and intersecting merged regions. Supply
   * this for sparse/whole-axis queries rather than enumerating cell permissions. */
  canReadRange?: (sheet: SpreadsheetSheet, range: CellRange) => boolean
  /** A spill is an atomic calculated range; the host applies edit/permission policy. */
  canSpillRange?: (sheet: SpreadsheetSheet, range: CellRange) => boolean
}
export interface FormulaResolvedReference { kind: 'reference'; sheetId: string; sheetName: string; range: CellRange }
export type FormulaValueResolver = ((sheet: SpreadsheetSheet, row: number, column: number) => FormulaValue) & {
  numericKernel?: FormulaNumericExecutor
  regexKernel?: FormulaRegexExecutor
  customFunctions?: FormulaCustomEvaluationOptions['customFunctions']
  customKernel?: FormulaCustomEvaluationOptions['customKernel']
  customCallKey?: (name: string) => string
  customState?: () => FormulaCustomEvaluationState[]
  random?: () => number
  canReadRange?: (sheet: SpreadsheetSheet, range: CellRange) => boolean
  arrayAt?: (sheet: SpreadsheetSheet, row: number, column: number) => FormulaArrayResult | undefined
  /** Sparse calculated footprints intersecting a requested source range, including newly spilled blanks. */
  calculatedRanges?: (sheet: SpreadsheetSheet, range: CellRange) => Array<FormulaCellAddress & { rows: number; columns: number }>
  presentationAt?: (sheet: SpreadsheetSheet, row: number, column: number) => FormulaPresentation | undefined
}

export interface FormulaErrorValue { kind: 'error'; code: string }
export type FormulaValue = CellScalar | FormulaErrorValue
export type FormulaPresentation =
  | { version: 1; kind: 'hyperlink'; target: string; tooltip?: string }
  | { version: 1; kind: 'image'; source: string; alternateText: string; sizing: 0 | 1 | 2 | 3; width?: number; height?: number }
/** Calculated values only. These objects never become author cell values. */
export interface FormulaArrayResult { kind: 'array'; rows: number; columns: number; values: FormulaValue[]; presentations?: Record<number, FormulaPresentation> }

/** Read-only wizard observation of arguments the root function actually used.
 * Large ranges keep their real shape and a bounded row-major value sample. */
export interface FormulaExpressionArgumentValue {
  kind: 'value' | 'binding' | 'function'
  value: FormulaCustomResult
  rows?: number
  columns?: number
  truncated?: boolean
}
export interface FormulaExpressionArgumentPreview {
  maxSampleCells: number
  onValue(index: number, value: FormulaExpressionArgumentValue): void
}

export function formulaCellKey(address: FormulaCellAddress): string {
  return `${address.sheetId}!${address.row}:${address.column}`
}

export function isFormulaError(value: unknown): value is FormulaErrorValue {
  return Boolean(value && typeof value === 'object' && 'kind' in value && (value as { kind?: unknown }).kind === 'error')
}

export function formulaError(code: string): FormulaErrorValue {
  return { kind: 'error', code }
}

