import type { ComputeWorkerPort } from '../../../compute/client'
import { encodeFormulaValues, formulaValueBufferBytes, formulaValueBufferViews } from '../../../compute/formula-value-buffer'
import { createWasmTaskControl, isCompleteArrayBufferView, isWasmErrorData, isWasmRecord, isWasmTaskMetrics, matchesWasmTaskControl,
  WasmProtocolError, type WasmTaskMetrics } from '../../../platform/wasm/task-protocol'
import type { DocumentMailMergeData, DocumentMailMergeValue } from './document-mail-merge-data'
import { normalizeDocumentMailMergeQuery, type DocumentMailMergeQuery } from './document-mail-merge-query'
import { yieldMailMergeQuery } from './document-mail-merge-query-packet'

export interface DocumentMailMergeQueryWorkerOptions {
  unitId: string; baseRevision: number; signal?: AbortSignal; assertCurrent(): void
  memoryBudgetBytes?: number; timeoutMs?: number; workerFactory?: () => ComputeWorkerPort
  wasmModuleUrl?: string
  onMetrics?(metrics: WasmTaskMetrics): void
}
let sequence = 0

/** Each native import owns one bounded Worker. Abort, stale-document checks and
 * timeout terminate even a synchronous predicate, then release all listeners. */
export async function queryDocumentMailMergeDataInWorker(data: DocumentMailMergeData, rawQuery: DocumentMailMergeQuery,
  options: DocumentMailMergeQueryWorkerOptions): Promise<DocumentMailMergeData> {
  const check = () => { options.signal?.throwIfAborted(); options.assertCurrent() }
  check()
  const query = normalizeDocumentMailMergeQuery(rawQuery), budget = options.memoryBudgetBytes ?? 64 * 1024 * 1024
  const timeout = options.timeoutMs ?? 30_000
  if (!Number.isSafeInteger(budget) || budget <= 0 || budget > 0xffff_ffff || !Number.isFinite(timeout) || timeout <= 0 || timeout > 2_147_483_647) throw new TypeError('邮件合并查询预算或超时无效。')
  const fields = [...data.fields], sourceRows = [...data.records]
  if (data.version !== 1 || !fields.length || fields.length > 512 || sourceRows.length > 100_000) throw new TypeError('邮件合并查询来源无效。')
  const flat: DocumentMailMergeValue[] = []
  let units = fields.join('').length
  for (let row = 0; row < sourceRows.length; row++) {
    const values = sourceRows[row]!
    if (!Array.isArray(values) || values.length !== fields.length) throw new TypeError('邮件合并查询来源列数无效。')
    for (const value of values) {
      units += String(value ?? '').length + 8
      if (units > 2_000_000) throw new RangeError('邮件合并查询来源超过文档预算。')
      flat.push(value)
    }
    if (row % 256 === 255) { await yieldMailMergeQuery(); check() }
  }
  const values = await encodeFormulaValues(flat, budget, check, yieldMailMergeQuery), inputBytes = formulaValueBufferBytes(values)
  if (inputBytes * 3 + flat.length * 64 + sourceRows.length * 128 > budget) throw new RangeError('邮件合并查询超过工作内存预算。')
  const context = createWasmTaskControl('filter', `mail-merge-query-${++sequence}`, options.unitId, options.baseRevision,
    { maxInputBytes: budget, maxOutputBytes: sourceRows.length * 4, maxWorkingBytes: budget })
  check()
  const wasmUrl = options.wasmModuleUrl ?? new URL(`${import.meta.env?.BASE_URL ?? '/'}compute/office_compute.js`,
    typeof location === 'undefined' ? 'http://localhost/' : location.href).href
  const worker = options.workerFactory?.() ?? new Worker(new URL('./document-mail-merge-query.worker.ts', import.meta.url), { type: 'module', name: 'office-mail-merge-query' })
  return new Promise((resolve, reject) => {
    let settled = false, receiving = false
    const cleanup = () => { clearTimeout(deadline); clearInterval(guard); options.signal?.removeEventListener('abort', abort); worker.onmessage = null; worker.onerror = null; worker.onmessageerror = null; worker.terminate() }
    const fail = (error: unknown) => { if (settled) return; settled = true; cleanup(); reject(error) }
    const abort = () => fail(options.signal?.reason ?? new DOMException('邮件合并查询已取消。', 'AbortError'))
    const deadline = setTimeout(() => fail(new WasmProtocolError('MAIL_MERGE_QUERY_TIMEOUT', '邮件合并查询超时。')), timeout)
    const guard = setInterval(() => { try { check() } catch (error) { fail(error) } }, 50)
    worker.onerror = () => fail(new WasmProtocolError('MAIL_MERGE_QUERY_WORKER_FAILED', '邮件合并查询 Worker 已退出。'))
    worker.onmessageerror = () => fail(new WasmProtocolError('MAIL_MERGE_QUERY_PROTOCOL', '邮件合并查询消息无法解码。'))
    worker.onmessage = event => {
      if (settled || receiving) return
      receiving = true
      void (async () => {
        check()
        const packet: unknown = event.data
        if (!isWasmRecord(packet) || !matchesWasmTaskControl(packet.context, context)) throw new WasmProtocolError('MAIL_MERGE_QUERY_STALE', '邮件合并查询结果的文档或版本不匹配。')
        if (packet.type === 'error' && isWasmErrorData(packet.error)) throw new WasmProtocolError(packet.error.code, packet.error.message, packet.error.details ?? undefined)
        if (packet.type !== 'result' || packet.operation !== 'mailMergeQuery' || !(packet.indices instanceof Uint32Array)
          || !isCompleteArrayBufferView(packet.indices) || packet.indices.length > sourceRows.length || !isWasmTaskMetrics(packet.metrics)
          || packet.metrics.transport.inputBytes !== inputBytes || packet.metrics.transport.outputBytes !== packet.indices.byteLength) throw new WasmProtocolError('MAIL_MERGE_QUERY_PROTOCOL', '邮件合并查询结果无效。')
        const seen = new Set<number>(), records: DocumentMailMergeData['records'] = []
        for (const [index, position] of packet.indices.entries()) {
          if (position >= sourceRows.length || seen.has(position)) throw new WasmProtocolError('MAIL_MERGE_QUERY_PROTOCOL', '邮件合并查询返回越界或重复记录。')
          seen.add(position); records.push(sourceRows[position]!)
          if (index % 4096 === 4095) { await yieldMailMergeQuery(); check() }
        }
        check(); options.onMetrics?.(packet.metrics); check()
        if (settled) return
        settled = true; cleanup(); resolve({ ...data, fields, records })
      })().catch(fail)
    }
    options.signal?.addEventListener('abort', abort, { once: true })
    try { check(); worker.postMessage({ operation: 'mailMergeQuery', context, query, fields, rowCount: sourceRows.length, values, wasmUrl }, formulaValueBufferViews(values).map(view => view.buffer as ArrayBuffer)) }
    catch (error) { fail(error) }
  })
}
