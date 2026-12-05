import { isWasmRecord, serializeWasmError } from '../../../platform/wasm/task-protocol'
import { executeDocumentMailMergeQueryPacket } from './document-mail-merge-query-packet'

const scope = self as unknown as DedicatedWorkerGlobalScope
let running = false
scope.onmessage = event => {
  const packet: unknown = event.data
  if (running || !isWasmRecord(packet)) return
  running = true
  void executeDocumentMailMergeQueryPacket(packet, () => {}).then(result => {
    scope.postMessage(result, [result.indices.buffer as ArrayBuffer])
  }, error => {
    scope.postMessage({ type: 'error', context: packet.context, error: serializeWasmError(error,
      { code: 'MAIL_MERGE_QUERY_FAILED', message: '邮件合并查询失败。' }) })
  })
}
