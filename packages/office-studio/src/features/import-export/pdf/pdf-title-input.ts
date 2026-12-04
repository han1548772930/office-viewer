import { pdfTitleByteLength } from './pdf-protocol.ts'
import { WasmProtocolError, type WasmTaskBudget } from '../../../platform/wasm/task-protocol.ts'

/** Admit the known JS string, encoded bytes and WASM input before encoding.
 * PDF stream allocations are admitted separately by its native owner. */
export function pdfTitleInputBytes(title: string, budget: WasmTaskBudget): number {
  const bytes = pdfTitleByteLength(title)
  if (bytes > budget.maxInputBytes || title.length * 2 + bytes * 2 > budget.maxWorkingBytes) {
    throw new WasmProtocolError('WASM_MEMORY_LIMIT', 'PDF 标题及输入副本超过内存预算。')
  }
  return bytes
}

export function encodePdfTitle(title: string, budget: WasmTaskBudget): Uint8Array {
  const bytes = pdfTitleInputBytes(title, budget)
  let encoded: Uint8Array
  try { encoded = new TextEncoder().encode(title) }
  catch { throw new WasmProtocolError('WASM_MEMORY_LIMIT', '无法分配 PDF 标题缓冲区。') }
  if (encoded.byteLength !== bytes) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'PDF 标题编码字节数不一致。')
  return encoded
}
