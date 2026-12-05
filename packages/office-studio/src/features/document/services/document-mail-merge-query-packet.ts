import { decodeFormulaValues, formulaValueBufferBytes, readFormulaValueBuffer } from '../../../compute/formula-value-buffer'
import { isWasmRecord, requireWasmTaskControl, type WasmTaskControl, type WasmTaskMetrics } from '../../../platform/wasm/task-protocol'
import { applyDocumentMailMergeQuery, normalizeDocumentMailMergeQuery } from './document-mail-merge-query'
import type { DocumentMailMergeData, DocumentMailMergeValue } from './document-mail-merge-data'

export interface DocumentMailMergeQueryResult {
  type: 'result'; operation: 'mailMergeQuery'; context: WasmTaskControl; indices: Uint32Array; metrics: WasmTaskMetrics
}
export const yieldMailMergeQuery = () => new Promise<void>(resolve => setTimeout(resolve, 0))

/** The file-query interpreter is shared with the unit-test entry. The Worker
 * owns decoded temporary rows; only source indices cross the output boundary. */
export async function executeDocumentMailMergeQueryPacket(packet: unknown, check: () => void): Promise<DocumentMailMergeQueryResult> {
  const started = performance.now()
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
  const flat = await decodeFormulaValues(values, check, yieldMailMergeQuery), records: DocumentMailMergeData['records'] = []
  let units = fields.join('').length
  for (let index = 0; index < flat.length; index++) {
    const value = flat[index]!
    if (value !== null && typeof value === 'object') throw new TypeError('邮件合并查询不接受公式错误值。')
    units += String(value ?? '').length + 8
    if (units > 2_000_000) throw new RangeError('邮件合并查询来源超过文档预算。')
    if (index % fields.length === 0) records.push([])
    records[records.length - 1]!.push(value as DocumentMailMergeValue)
    if (index % 4096 === 4095) { await yieldMailMergeQuery(); check() }
  }
  const data: DocumentMailMergeData = { version: 1, fields, records }, positions = new Map(records.map((row, index) => [row, index]))
  const selected = await applyDocumentMailMergeQuery(data, query, check), indices = new Uint32Array(selected.records.length)
  for (let index = 0; index < indices.length; index++) {
    const position = positions.get(selected.records[index]!)
    if (position === undefined) throw new Error('邮件合并查询返回了未知记录。')
    indices[index] = position
    if (index % 4096 === 4095) { await yieldMailMergeQuery(); check() }
  }
  check()
  return { type: 'result', operation: 'mailMergeQuery', context, indices, metrics: {
    elapsedMs: performance.now() - started,
    // No WASM call or JSON conversion occurs in this interpreter. Typed input
    // decoding creates JS scalars; it is not advertised as zero-copy parsing.
    boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0, rustBufferClones: 0, controlDtoConversions: 0, jsonConversions: 0 },
    transport: { inputTransfers: 4, inputBytes, outputTransfers: 1, outputBytes: indices.byteLength, structuredResultMessages: 1 },
  } }
}
