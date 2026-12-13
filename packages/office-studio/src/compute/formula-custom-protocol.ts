import type { FormulaCapturedArea, FormulaCustomLambda } from '../features/formula/formula-custom-runtime.ts'
import type { FormulaNode } from '../features/formula/formula-types.ts'
import type { FormulaValueBuffer } from './formula-value-buffer.ts'

export interface FormulaCustomValueSlice { kind: 'value'; start: number; rows: number; columns: number; array: boolean }
export interface FormulaCustomLambdaPacket {
  externalCatalog?: FormulaCustomLambda['externalCatalog']
  externalBindings?: FormulaCustomLambda['externalBindings']
  kind: 'lambda'; sheetId?: string; parameters: string[]; body: FormulaNode; depth: number
  captures: Array<{ name: string; value: FormulaCustomCapturePacket }>
}
export type FormulaCustomCapturePacket = FormulaCustomValueSlice | FormulaCustomLambdaPacket
  | (FormulaCapturedArea & { kind: 'reference'; additionalAreas?: FormulaCapturedArea[] })
export interface FormulaCustomCallPacket {
  /** Goal seek supplies its isolated trial value for host-side custom LAMBDAs. */
  goalSeekInput?: number
  /** Bounded scalar control data for the Solver's isolated trial workbook. */
  solverInputs?: number[]
  functionId: number; name: string; callKey: string; sheetId: string
  formulaCell?: { row: number; column: number }
  arguments: Array<FormulaCustomValueSlice | FormulaCustomLambdaPacket>
  data: FormulaValueBuffer
  /** stride 7: sheet index, row, column, value start, rows, columns, array flag. */
  statePositions: Uint32Array
  stateSheetIds: string[]
}
export interface FormulaCustomResultPacket { value: FormulaCustomValueSlice; data: FormulaValueBuffer }
export interface FormulaCustomTransportMetrics {
  calls: number; inputBytes: number; outputBytes: number; inputTransfers: number; outputTransfers: number
  stateCells: number
}
