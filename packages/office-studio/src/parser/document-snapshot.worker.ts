import type { DocumentSnapshotRequest, DocumentSnapshotResponse } from './document-snapshot-contracts'
import { isInternalDocumentSnapshot } from './document-snapshot-contracts'
import { serializeParserError } from './errors'
import { loadParserWasm } from './wasm-modules'
import { isWasmRecord, readBoundaryCopyStats, requireMatchingWasmResult, requireWasmTaskControl, WasmProtocolError } from '../platform/wasm/task-protocol'
import type { WasmTaskControl } from '../platform/wasm/task-protocol'

const scope = self as unknown as { postMessage(message: DocumentSnapshotResponse): void; onmessage: ((event: MessageEvent<unknown>) => void) | null }
let active = false
async function normalize(request: DocumentSnapshotRequest): Promise<void> {
  const context = request.context, inputBytes = request.bytes.byteLength, started = performance.now()
  if (active) { scope.postMessage({ type: 'error', context, error: { code: 'PARSE_BUSY', message: '快照归一化正在执行其他任务。' } }); return }
  active = true
  try {
    scope.postMessage({ type: 'progress', context, progress: { stage: 'loading', message: '正在加载文档快照适配器' } })
    const parser = await loadParserWasm(request.moduleUrl)
    scope.postMessage({ type: 'progress', context, progress: { stage: 'normalizing', message: '正在恢复原生分节与逐栏设置' } })
    const raw = requireMatchingWasmResult(await parser.module.normalize_document_snapshot(new Uint8Array(request.bytes), context), context)
    const boundary = readBoundaryCopyStats(raw.transfer), result = raw.normalization
    if (!isWasmRecord(result) || !isInternalDocumentSnapshot(result.snapshot) || !Number.isSafeInteger(result.migratedSections) || Number(result.migratedSections) < 0
      || boundary.inputBytes !== inputBytes || boundary.inputCopies !== 1 || boundary.outputBytes !== 0 || boundary.outputCopies !== 0 || boundary.jsonConversions !== 1) {
      throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', '文档快照归一化结果或边界统计不匹配。')
    }
    result.snapshot.id = context.unitId
    scope.postMessage({ type: 'success', context, snapshot: result.snapshot, migratedSections: Number(result.migratedSections), metrics: {
      elapsedMs: performance.now() - started, boundary,
      transport: { inputTransfers: 1, inputBytes, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 1 },
    } })
  } catch (error) { scope.postMessage({ type: 'error', context, error: serializeParserError(error) }) }
  finally { active = false }
}
scope.onmessage = ({ data }) => {
  let context: WasmTaskControl | undefined
  try {
    if (!isWasmRecord(data) || data.type !== 'normalize-document-snapshot') throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', '快照请求必须使用协议 2。')
    context = requireWasmTaskControl(data.context, 'parse')
    if (!(data.bytes instanceof ArrayBuffer) || !data.bytes.byteLength || typeof data.moduleUrl !== 'string' || !data.moduleUrl.trim()) throw new WasmProtocolError('WASM_CONTROL_INVALID', '快照请求缺少缓冲区或模块地址。')
    if (data.bytes.byteLength > context.budget.maxInputBytes || data.bytes.byteLength > context.budget.maxWorkingBytes) throw new WasmProtocolError('WASM_MEMORY_LIMIT', '文档快照超过归一化预算。')
    void normalize({ type: 'normalize-document-snapshot', context, bytes: data.bytes, moduleUrl: data.moduleUrl })
  } catch (error) { scope.postMessage(context ? { type: 'error', context, error: serializeParserError(error) } : { type: 'protocol-error', error: serializeParserError(error) }) }
}
