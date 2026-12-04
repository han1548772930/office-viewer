import { ComputeError } from './errors.ts'
import { isCompleteArrayBufferView } from '../platform/wasm/task-protocol.ts'

export interface TextToColumnsParams {
  sourceRows: number
  textUnits: number
  delimiters: number[]
  qualifier: number
  collapse: boolean
  maxColumns: number
  maxOutputCells: number
  /** One text stream, with CR/LF records outside quotes. Omitted is cell-local. */
  recordRows?: number
}
export interface TextToColumnsTask {
  kind: 'textToColumns'
  /** UTF-16 code units, one u32 per unit; no Unicode replacement on transport. */
  text: Uint32Array
  offsets: Uint32Array
  params: TextToColumnsParams
}
export interface TextToColumnsOutput {
  kind: 'textToColumns'
  text: Uint32Array
  /** Half-open output text slices, including a final sentinel. */
  fields: Uint32Array
  /** Half-open field slices for each source cell, including a sentinel. */
  rows: Uint32Array
}
export function textToColumnsMemory(params: TextToColumnsParams): { inputBytes: number; outputBytes: number; estimatedPeakBytes: number } {
  const inputBytes = (params.textUnits + params.sourceRows + 1) * 4
  const outputBytes = (params.textUnits + params.maxOutputCells + Math.min(params.recordRows ?? params.sourceRows, params.maxOutputCells) + 2) * 4
  return { inputBytes, outputBytes, estimatedPeakBytes: inputBytes * 2 + outputBytes * 2 + 8 * 1024 * 1024 }
}
function record(value: unknown): value is Record<string, unknown> { return value !== null && typeof value === 'object' && !Array.isArray(value) }
export function validateTextToColumnsTask(value: unknown): asserts value is TextToColumnsTask {
  if (!record(value) || value.kind !== 'textToColumns' || !(value.text instanceof Uint32Array)
    || !(value.offsets instanceof Uint32Array) || !record(value.params)) throw new ComputeError('COMPUTE_INVALID_INPUT', '文本分列输入必须是类型化数据。')
  const p = value.params
  if (!['sourceRows', 'textUnits', 'maxColumns', 'maxOutputCells', 'qualifier'].every(key => typeof p[key] === 'number' && Number.isSafeInteger(p[key]) && Number(p[key]) >= 0)
    || Number(p.sourceRows) > 1_048_576 || Number(p.textUnits) > 64 * 1024 * 1024
    || Number(p.maxColumns) < 1 || Number(p.maxColumns) > 16_384
    || Number(p.maxOutputCells) < Number(p.sourceRows) || Number(p.maxOutputCells) > 16_000_000
    || ![0, 34, 39].includes(Number(p.qualifier)) || typeof p.collapse !== 'boolean'
    || !Array.isArray(p.delimiters) || p.delimiters.length > 6
    || !p.delimiters.every(unit => Number.isSafeInteger(unit) && unit >= 0 && unit <= 0xffff)
    || p.recordRows !== undefined && (typeof p.recordRows !== 'number' || !Number.isSafeInteger(p.recordRows)
      || p.recordRows < 1 || p.recordRows > 1_048_576 || p.sourceRows !== 1 || p.delimiters.some(unit => unit === 10 || unit === 13))
    || value.text.length !== p.textUnits || value.offsets.length !== Number(p.sourceRows) + 1
    || value.offsets[0] !== 0 || value.offsets[value.offsets.length - 1] !== p.textUnits) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '文本分列尺寸、分隔符或源切片无效。')
  }
  for (let index = 1; index < value.offsets.length; index++) if (value.offsets[index]! < value.offsets[index - 1]!) throw new ComputeError('COMPUTE_INVALID_INPUT', '文本分列源偏移未按顺序排列。')
  for (const unit of value.text) if (unit > 0xffff) throw new ComputeError('COMPUTE_INVALID_INPUT', '文本分列包含无效 UTF-16 码元。')
}
export function readTextToColumnsOutput(value: unknown, params: TextToColumnsParams): TextToColumnsOutput | null {
  if (!record(value) || value.kind !== 'textToColumns' || !(value.text instanceof Uint32Array)
    || !(value.fields instanceof Uint32Array) || !(value.rows instanceof Uint32Array)) return null
  const { text, fields, rows } = value
  const views = [text, fields, rows]
  if (views.some(view => !isCompleteArrayBufferView(view))
    || new Set(views.map(view => view.buffer)).size !== views.length) return null
  if (text.length > params.textUnits || fields.length > params.maxOutputCells + 1
    || (params.recordRows === undefined ? rows.length !== params.sourceRows + 1 : rows.length < 1 || rows.length > params.recordRows + 1)
    || fields[0] !== 0 || fields[fields.length - 1] !== text.length || rows[0] !== 0 || rows[rows.length - 1] !== fields.length - 1) return null
  for (let index = 1; index < fields.length; index++) if (fields[index]! < fields[index - 1]!) return null
  for (let index = 1; index < rows.length; index++) {
    const width = rows[index]! - rows[index - 1]!
    if (width < 1 || width > params.maxColumns) return null
  }
  for (const unit of text) if (unit > 0xffff) return null
  return { kind: 'textToColumns', text, fields, rows }
}
