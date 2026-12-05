import { WasmProtocolError } from './task-protocol.ts'
import type { WasmTaskControl } from './task-protocol.ts'

/** Reject oversized snapshots before sending strings or allocating UTF-8. */
export function writerSnapshotByteLimit(codeUnits: number, budget: WasmTaskControl['budget'], retainedCodeUnits = 0): number {
  // Bound UTF-16 storage, the encoded array and the retained WASM input.
  const strings = (codeUnits + retainedCodeUnits) * 2
  const maximum = Math.min(budget.maxInputBytes, Math.floor((budget.maxWorkingBytes - strings) / 2))
  if (codeUnits > maximum) throw new WasmProtocolError('WASM_MEMORY_LIMIT', 'Office 快照超过写出输入或字符串内存预算')
  return maximum
}

/** Match TextEncoder/wasm-bindgen UTF-8, including replacement of lone surrogates.
 * Count before allocating an encoded copy or parsing a JSON object graph. */
export function writerSnapshotBytes(text: string, budget: WasmTaskControl['budget'], retainedCodeUnits = 0): number {
  const maximum = writerSnapshotByteLimit(text.length, budget, retainedCodeUnits)
  let bytes = 0
  for (let index = 0; index < text.length; index++) {
    const code = text.charCodeAt(index)
    if (code < 0x80) bytes++
    else if (code < 0x800) bytes += 2
    else if (code >= 0xd800 && code <= 0xdbff && index + 1 < text.length
      && text.charCodeAt(index + 1) >= 0xdc00 && text.charCodeAt(index + 1) <= 0xdfff) { bytes += 4; index++ }
    else bytes += 3
    if (bytes > maximum) throw new WasmProtocolError('WASM_MEMORY_LIMIT', 'Office 快照 UTF-8 内容超过写出内存预算')
  }
  return bytes
}
