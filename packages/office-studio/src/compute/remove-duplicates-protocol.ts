import { ComputeError } from './errors.ts'
import { isCompleteArrayBufferView } from '../platform/wasm/task-protocol.ts'

export interface RemoveDuplicatesParams { rowCount: number; columnCount: number }
export interface RemoveDuplicatesTask { kind: 'removeDuplicates'; keys: Uint32Array; params: RemoveDuplicatesParams }
export interface RemoveDuplicatesOutput { kind: 'removeDuplicates'; indices: Uint32Array }
export function removeDuplicatesMemory(p: RemoveDuplicatesParams) {
  const inputBytes = p.rowCount * p.columnCount * 4, outputBytes = p.rowCount * 4
  return { inputBytes, outputBytes, estimatedPeakBytes: inputBytes * 2 + outputBytes * 2 + p.rowCount * 72 + 8 * 1024 * 1024 }
}
function record(value: unknown): value is Record<string, unknown> { return value !== null && typeof value === 'object' && !Array.isArray(value) }
export function validateRemoveDuplicatesTask(value: unknown): asserts value is RemoveDuplicatesTask {
  if (!record(value) || value.kind !== 'removeDuplicates' || !(value.keys instanceof Uint32Array) || !record(value.params)) throw new ComputeError('COMPUTE_INVALID_INPUT', '删除重复项输入必须是类型化键列。')
  const p = value.params
  if (typeof p.rowCount !== 'number' || !Number.isSafeInteger(p.rowCount) || p.rowCount < 0 || p.rowCount > 1_048_576
    || typeof p.columnCount !== 'number' || !Number.isSafeInteger(p.columnCount) || p.columnCount < 1 || p.columnCount > 16_384
    || p.rowCount * p.columnCount > 16_000_000 || value.keys.length !== p.rowCount * p.columnCount
    || !isCompleteArrayBufferView(value.keys)) throw new ComputeError('COMPUTE_INVALID_INPUT', '删除重复项的尺寸或缓冲区无效。')
}
export function readRemoveDuplicatesOutput(value: unknown, p: RemoveDuplicatesParams): RemoveDuplicatesOutput | null {
  if (!record(value) || value.kind !== 'removeDuplicates' || !(value.indices instanceof Uint32Array)
    || !isCompleteArrayBufferView(value.indices) || value.indices.length > p.rowCount
    || (p.rowCount > 0 && value.indices[0] !== 0) || (p.rowCount === 0 && value.indices.length !== 0)) return null
  let previous = -1
  for (const row of value.indices) { if (row <= previous || row >= p.rowCount) return null; previous = row }
  return { kind: 'removeDuplicates', indices: value.indices }
}
