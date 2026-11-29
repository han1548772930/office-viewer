import { isRecord } from './protocol.ts'
import { formulaNumericLengths, type FormulaNumericOutput, type FormulaNumericParams } from './formula-numeric-protocol.ts'

export function readFormulaNumericOutput(value: unknown, params: FormulaNumericParams): FormulaNumericOutput | null {
  if (!isRecord(value) || value.kind !== 'formulaNumeric' || !(value.values instanceof Float64Array)
    || !(value.values.buffer instanceof ArrayBuffer) || value.values.byteOffset !== 0 || value.values.byteLength !== value.values.buffer.byteLength
    || (value.status !== 0 && value.status !== 1 && value.status !== 2)
    || value.values.length !== (value.status === 0 ? formulaNumericLengths(params).output : 0)) return null
  return { kind: 'formulaNumeric', values: value.values, status: value.status }
}
