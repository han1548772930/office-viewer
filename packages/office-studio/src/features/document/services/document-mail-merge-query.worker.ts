import { isWasmRecord, serializeWasmError } from '../../../platform/wasm/task-protocol'
import { executeDocumentMailMergeQueryPacket } from './document-mail-merge-query-packet'
import { loadComputeWasm } from '../../../compute/wasm.worker'

const scope = self as unknown as DedicatedWorkerGlobalScope
let running = false
scope.onmessage = event => {
  const packet: unknown = event.data
  if (running || !isWasmRecord(packet)) return
  running = true
  void (async () => {
    if (typeof packet.wasmUrl !== 'string' || !packet.wasmUrl) throw new TypeError('邮件合并查询缺少计算模块地址。')
    return executeDocumentMailMergeQueryPacket(packet, () => {}, await loadComputeWasm(packet.wasmUrl))
  })().then(result => {
    scope.postMessage(result, [result.indices.buffer as ArrayBuffer])
  }, error => {
    scope.postMessage({ type: 'error', context: packet.context, error: serializeWasmError(error,
      { code: 'MAIL_MERGE_QUERY_FAILED', message: '邮件合并查询失败。' }) })
  })
}
