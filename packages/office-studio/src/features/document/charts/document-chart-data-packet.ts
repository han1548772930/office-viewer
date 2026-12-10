import { isWasmRecord, requireWasmTaskControl, WasmProtocolError, type WasmTaskControl, type WasmTaskMetrics } from '../../../platform/wasm/task-protocol.ts'
import { parseDocumentChartUiTableText } from './document-chart-ui.ts'

export interface DocumentChartDataRequest {
  type: 'prepare-document-chart-data'
  context: WasmTaskControl
  bytes: ArrayBuffer
}
export interface DocumentChartDataResponse {
  type: 'success'
  context: WasmTaskControl
  bytes: ArrayBuffer
  metrics: WasmTaskMetrics
}
/** This UI matrix parser uses the same normalization as small dialog input.
 * Its independently owned buffers never alias WASM linear memory. */
export function executeDocumentChartDataPacket(packet: unknown): DocumentChartDataResponse {
  const started = performance.now()
  if (!isWasmRecord(packet) || packet.type !== 'prepare-document-chart-data'
    || Object.keys(packet).some(key => !['type', 'context', 'bytes'].includes(key))) {
    throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', '图表数据 Worker 请求无效。')
  }
  const context = requireWasmTaskControl(packet.context, 'parse'), bytes = packet.bytes
  if (!(bytes instanceof ArrayBuffer)) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', '图表数据需要独立输入缓冲区。')
  const inputBytes = bytes.byteLength
  if (inputBytes > context.budget.maxInputBytes || inputBytes > context.budget.maxWorkingBytes) {
    throw new WasmProtocolError('WASM_MEMORY_LIMIT', '图表默认数据超过输入预算。')
  }
  const text = new TextDecoder('utf-8', { fatal: true }).decode(bytes)
  if (inputBytes + text.length * 2 > context.budget.maxWorkingBytes) {
    throw new WasmProtocolError('WASM_MEMORY_LIMIT', '图表默认数据超过工作缓冲区预算。')
  }
  const data = parseDocumentChartUiTableText(text), json = JSON.stringify(data)
  if (inputBytes + (text.length + json.length) * 2 > context.budget.maxWorkingBytes) {
    throw new WasmProtocolError('WASM_MEMORY_LIMIT', '图表解析结果超过工作缓冲区预算。')
  }
  const output = new TextEncoder().encode(json), outputBytes = output.byteLength
  if (outputBytes > context.budget.maxOutputBytes
    || inputBytes + outputBytes + (text.length + json.length) * 2 > context.budget.maxWorkingBytes) {
    throw new WasmProtocolError('WASM_MEMORY_LIMIT', '图表解析结果超过输出预算。')
  }
  return { type: 'success', context, bytes: output.buffer as ArrayBuffer, metrics: {
    elapsedMs: performance.now() - started,
    // JSON admission serializes once, normalization clones via JSON twice,
    // and transport serializes once. No JS/WASM binary boundary is involved.
    boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
      rustBufferClones: 0, controlDtoConversions: 0, jsonConversions: 4 },
    transport: { inputTransfers: 1, inputBytes, outputTransfers: 1, outputBytes, structuredResultMessages: 0 },
    encoding: { utf8Conversions: 3, utf8Bytes: inputBytes + outputBytes * 2 },
  } }
}
