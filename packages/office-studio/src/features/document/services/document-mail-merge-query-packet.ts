import { decodeFormulaValues, formulaValueBufferBytes, readFormulaValueBuffer } from '../../../compute/formula-value-buffer'
import type { LoadedComputeWasm, WasmIndexResult, WasmStepper } from '../../../compute/wasm.worker'
import { isWasmRecord, readBoundaryCopyStats, requireIndependentOutput, requireMatchingWasmResult, requireWasmTaskControl,
  type WasmTaskControl, type WasmTaskMetrics } from '../../../platform/wasm/task-protocol'
import { normalizeDocumentMailMergeQuery } from './document-mail-merge-query'
import type { DocumentMailMergeValue } from './document-mail-merge-data'
import { prepareMailMergeQueryPlatform } from './document-mail-merge-query-platform'

export interface DocumentMailMergeQueryResult {
  type: 'result'; operation: 'mailMergeQuery'; context: WasmTaskControl; indices: Uint32Array; metrics: WasmTaskMetrics
}
export const yieldMailMergeQuery = () => new Promise<void>(resolve => setTimeout(resolve, 0))

/** Platform preparation supplies locale ranks; the retained Rust owner alone
 * evaluates predicates and orders rows. Only independent indices leave Worker. */
export async function executeDocumentMailMergeQueryPacket(packet: unknown, check: () => void,
  loaded: LoadedComputeWasm): Promise<DocumentMailMergeQueryResult> {
  const started = performance.now()
  check()
  if (!isWasmRecord(packet) || packet.operation !== 'mailMergeQuery') throw new TypeError('邮件合并查询消息无效。')
  const context = requireWasmTaskControl(packet.context, 'filter'), query = normalizeDocumentMailMergeQuery(packet.query)
  const fields = packet.fields
  if (!Array.isArray(fields) || !fields.length || fields.length > 512 || fields.some(field => typeof field !== 'string' || !field.trim() || field.length > 256)
    || new Set(fields.map(field => field.toLocaleLowerCase('en-US'))).size !== fields.length
    || typeof packet.rowCount !== 'number' || !Number.isSafeInteger(packet.rowCount) || packet.rowCount < 0 || packet.rowCount > 100_000) throw new TypeError('邮件合并查询字段或记录数无效。')
  const values = readFormulaValueBuffer(packet.values, context.budget.maxInputBytes)
  if (!values || values.values.length !== fields.length * packet.rowCount) throw new TypeError('邮件合并查询值缓冲区无效。')
  const inputBytes = formulaValueBufferBytes(values)
  if (inputBytes * 3 + values.values.length * 64 + packet.rowCount * 128 > context.budget.maxWorkingBytes
    || packet.rowCount * 4 > context.budget.maxOutputBytes) throw new RangeError('邮件合并查询超过工作内存预算。')
  const yieldAndCheck = async () => { await loaded.module.compute_yield(); check() }
  const flat = await decodeFormulaValues(values, check, yieldAndCheck)
  let units = fields.join('').length
  for (let index = 0; index < flat.length; index++) {
    const value = flat[index]!
    if (value !== null && typeof value === 'object') throw new TypeError('邮件合并查询不接受公式错误值。')
    units += String(value ?? '').length + 8
    if (units > 2_000_000) throw new RangeError('邮件合并查询来源超过文档预算。')
    if (index % 4096 === 4095) await yieldAndCheck()
  }
  const prepared = await prepareMailMergeQueryPlatform(flat as DocumentMailMergeValue[], fields, packet.rowCount, query,
    inputBytes, context.budget.maxWorkingBytes, yieldAndCheck)
  const boundaryInputBytes = prepared.numbers.byteLength + prepared.states.byteLength + prepared.textIds.byteLength
    + prepared.offsets.byteLength + prepared.characters.byteLength + prepared.ranks.byteLength
  if (boundaryInputBytes > context.budget.maxInputBytes) throw new RangeError('邮件合并查询超过 WASM 输入预算。')
  let owner: WasmStepper | undefined, result: WasmIndexResult | undefined
  try {
    check()
    owner = loaded.module.create_mail_merge_query(prepared.numbers, prepared.states, prepared.textIds,
      prepared.offsets, prepared.characters, prepared.ranks, { context, params: prepared.params })
    while (!owner.step(8192)) await yieldAndCheck()
    check(); result = owner.finish()
    const indices = result.copy_indices()
    requireIndependentOutput(indices, loaded.memory)
    const metadata = requireMatchingWasmResult(result.metadata(), context), boundary = readBoundaryCopyStats(metadata.transfer)
    if (metadata.indexLength !== indices.length || metadata.byteLength !== indices.byteLength || indices.length > packet.rowCount
      || boundary.inputBytes !== boundaryInputBytes || boundary.outputBytes !== indices.byteLength
      || boundary.rustBufferClones !== 0 || boundary.jsonConversions !== 0) throw new TypeError('邮件合并 Rust 查询结果或复制统计无效。')
    check()
    return { type: 'result', operation: 'mailMergeQuery', context, indices, metrics: {
      elapsedMs: performance.now() - started, boundary,
      transport: { inputTransfers: 4, inputBytes, outputTransfers: 1, outputBytes: indices.byteLength, structuredResultMessages: 1 },
    } }
  } finally { result?.free(); owner?.free() }
}
