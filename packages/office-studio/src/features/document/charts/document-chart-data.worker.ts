import { isWasmRecord, serializeWasmError } from '../../../platform/wasm/task-protocol.ts'
import { executeDocumentChartDataPacket } from './document-chart-data-packet.ts'

const scope = self as unknown as DedicatedWorkerGlobalScope
let running = false
scope.onmessage = event => {
  const packet: unknown = event.data
  try {
    if (running) throw new Error('图表数据 Worker 已有任务。')
    running = true
    const result = executeDocumentChartDataPacket(packet)
    scope.postMessage(result, [result.bytes])
  } catch (error) {
    scope.postMessage({ type: 'error', context: isWasmRecord(packet) ? packet.context : undefined,
      error: serializeWasmError(error, { code: 'DOCUMENT_CHART_DATA_PARSE_FAILED', message: '图表默认数据解析失败。' }) })
  }
}
