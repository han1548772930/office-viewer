import type { FormulaValue } from '../features/formula/formula-types.ts'
import { formulaError, isFormulaError } from '../features/formula/formula-types.ts'
import { ComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'
import { isCompleteArrayBufferView } from '../platform/wasm/task-protocol.ts'

/** 0 null, 1 number, 2 text, 3 boolean, 4 formula error. Strings are UTF-8;
 * offsets have one entry per value plus a terminal sentinel. */
export interface FormulaValueBuffer {
  values: Float64Array
  states: Uint8Array
  stringOffsets: Uint32Array
  stringBytes: Uint8Array
}
export const formulaValueBufferViews = (buffer: FormulaValueBuffer) => [buffer.values, buffer.states, buffer.stringOffsets, buffer.stringBytes]
export const formulaValueBufferBytes = (buffer: FormulaValueBuffer) => formulaValueBufferViews(buffer).reduce((sum, view) => sum + view.byteLength, 0)
export type FormulaCodecYield = () => Promise<void>
export async function encodeFormulaValues(input: readonly FormulaValue[], maxBytes: number, check: () => void, yieldWork: FormulaCodecYield): Promise<FormulaValueBuffer> {
  if (input.length > 16_000_000 || input.length * 13 + 4 > maxBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式值缓冲区超过预算')
  const values = new Float64Array(input.length), states = new Uint8Array(input.length), stringOffsets = new Uint32Array(input.length + 1)
  const chunks: Uint8Array[] = [], encoder = new TextEncoder()
  let stringLength = 0
  for (let index = 0; index < input.length; index++) {
    check()
    const value = input[index]!
    if (value === null) states[index] = 0
    else if (typeof value === 'number') {
      if (!Number.isFinite(value)) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式值必须是有限数值')
      states[index] = 1; values[index] = value
    } else if (typeof value === 'boolean') { states[index] = 3; values[index] = Number(value) }
    else if (typeof value === 'string' || isFormulaError(value)) {
      states[index] = isFormulaError(value) ? 4 : 2
      const chunk = encoder.encode(isFormulaError(value) ? value.code : value)
      stringLength += chunk.byteLength
      if (stringLength > 0xffff_ffff || input.length * 13 + 4 + stringLength > maxBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式文本值超过预算')
      chunks.push(chunk)
    } else throw new ComputeError('COMPUTE_INVALID_INPUT', '公式值类型无效')
    stringOffsets[index + 1] = stringLength
    if (index % 4096 === 0) { await yieldWork(); check() }
  }
  const stringBytes = new Uint8Array(stringLength)
  let offset = 0
  for (let index = 0; index < chunks.length; index++) {
    const chunk = chunks[index]!; stringBytes.set(chunk, offset); offset += chunk.byteLength
    if (index % 1024 === 0) { await yieldWork(); check() }
  }
  check()
  return { values, states, stringOffsets, stringBytes }
}
export function readFormulaValueBuffer(value: unknown, maxBytes: number): FormulaValueBuffer | null {
  if (!isRecord(value) || !(value.values instanceof Float64Array) || !(value.states instanceof Uint8Array)
    || !(value.stringOffsets instanceof Uint32Array) || !(value.stringBytes instanceof Uint8Array)) return null
  const buffer = { values: value.values, states: value.states, stringOffsets: value.stringOffsets, stringBytes: value.stringBytes }
  const views = formulaValueBufferViews(buffer)
  if (views.some(view => !isCompleteArrayBufferView(view))
    || new Set(views.map(view => view.buffer)).size !== views.length || buffer.values.length > 16_000_000
    || buffer.states.length !== buffer.values.length || buffer.stringOffsets.length !== buffer.values.length + 1
    || buffer.stringOffsets[0] !== 0 || buffer.stringOffsets.at(-1) !== buffer.stringBytes.length || formulaValueBufferBytes(buffer) > maxBytes) return null
  return buffer
}
/** Full value validation is bounded and cancellable on both sides of RPC. */
export async function decodeFormulaValues(buffer: FormulaValueBuffer, check: () => void, yieldWork: FormulaCodecYield): Promise<FormulaValue[]> {
  const result: FormulaValue[] = [], decoder = new TextDecoder('utf-8', { fatal: true })
  for (let index = 0; index < buffer.values.length; index++) {
    check()
    const state = buffer.states[index]!, number = buffer.values[index]!, start = buffer.stringOffsets[index]!, end = buffer.stringOffsets[index + 1]!
    if (end < start || end > buffer.stringBytes.length || !Number.isFinite(number)
      || state > 4 || (state !== 2 && state !== 4 && end !== start)
      || (state !== 1 && state !== 3 && number !== 0) || state === 3 && number !== 0 && number !== 1) {
      throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式值缓冲区状态、偏移或数值无效')
    }
    const text = state === 2 || state === 4 ? decoder.decode(buffer.stringBytes.subarray(start, end)) : ''
    result.push(state === 0 ? null : state === 1 ? number : state === 3 ? number === 1 : state === 4 ? formulaError(text) : text)
    if (index % 4096 === 0) { await yieldWork(); check() }
  }
  check(); return result
}
