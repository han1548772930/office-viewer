import type { CellRange, SpreadsheetSheet } from '../../domain/model.ts'
import type { OfficeComputeClient } from '../../compute/client.ts'
import type { ComputeDeadline } from '../../compute/deadline.ts'
import { createComputeDeadline } from '../../compute/deadline.ts'
import { ComputeError } from '../../compute/errors.ts'
import { textToColumnsMemory, type TextToColumnsParams } from '../../compute/text-to-columns-protocol.ts'
import type { SheetTextToColumnsAsyncOptions } from './sheet-text-to-columns-async.ts'
import type { SheetDataQueryAccess } from './sheet-data-region.ts'
import { assertSheetCommandRanges, sheetRangeContainsCell } from './sheet-range-command.ts'
import { parseSheetAddress } from './sheet-workbench.ts'
import { detectSheetTextImportDelimiter } from './sheet-text-import-detection.ts'
import { createSheetTextDecoder, detectSheetTextEncoding, type SheetTextDecoder } from './sheet-text-decoder.ts'
import { normalizeSheetTextToColumnsOptions, sheetTextToColumnsDelimiters,
  sheetTextToColumnsPlanFromRows, sheetTextToColumnsValue, SheetSplitDelimiterType,
  type SheetTextToColumnsOptions, type SheetTextToColumnsPlan } from './sheet-text-to-columns.ts'

export const SHEET_TEXT_IMPORT_MAX_BYTES = 64 * 1024 * 1024
export interface SheetTextImportPreview { range?: CellRange; rowCount: number; columnCount: number; cellCount: number; overwriteCount: number; rows: string[][] }
export interface SheetTextImportResult { changed: boolean; range?: CellRange; rowCount: number; columnCount: number }
export interface SheetTextImportReadOptions { encoding?: string; signal?: AbortSignal; timeoutMs?: number; maxBytes?: number; assertCurrent?: () => void }

export function sheetTextImportDestination(address: string): CellRange {
  if (!/^\$?[A-Z]+\$?[1-9]\d*(?::\$?[A-Z]+\$?[1-9]\d*)?$/iu.test(address.trim())) throw new RangeError('请输入目标单元格，例如 A1。')
  const parsed = parseSheetAddress(address, { rowCount: 1_048_576, columnCount: 16_384 })
  if (!parsed || parsed.range.startRow !== parsed.range.endRow || parsed.range.startColumn !== parsed.range.endColumn) throw new RangeError('目标必须是工作表内的一个单元格。')
  return { startRow: parsed.range.startRow, endRow: parsed.range.endRow, startCol: parsed.range.startColumn, endCol: parsed.range.endColumn }
}

/** Streaming decoding preserves split multibyte characters, rejects malformed
 * data and bounds both response bytes and the decoded string before import. */
export async function readSheetTextImportSource(source: Blob | string, options: SheetTextImportReadOptions = {}): Promise<string> {
  const maxBytes = options.maxBytes ?? SHEET_TEXT_IMPORT_MAX_BYTES
  if (!Number.isSafeInteger(maxBytes) || maxBytes <= 0 || maxBytes > SHEET_TEXT_IMPORT_MAX_BYTES) throw new RangeError('文本读取预算无效。')
  const limitMessage = `文本文件或解码结果超过 ${maxBytes / 1024 / 1024} MiB。`
  const deadline = createComputeDeadline(options.timeoutMs), controller = new AbortController()
  const abort = () => controller.abort(options.signal?.reason)
  options.signal?.addEventListener('abort', abort, { once: true })
  const timer = setTimeout(() => controller.abort(new ComputeError('COMPUTE_TIMEOUT', '读取文本数据超时。')), deadline.remainingMs())
  let reader: ReadableStreamDefaultReader<Uint8Array> | undefined
  const check = () => { options.signal?.throwIfAborted(); controller.signal.throwIfAborted(); deadline.check(); options.assertCurrent?.();
    options.signal?.throwIfAborted(); controller.signal.throwIfAborted(); deadline.check() }
  try {
    check()
    let stream: ReadableStream<Uint8Array>
    if (typeof source === 'string') {
      const url = new URL(source)
      if (!['https:', 'http:'].includes(url.protocol) || url.username || url.password) throw new TypeError('文本来源必须是不含登录信息的 HTTP 或 HTTPS 地址。')
      const response = await fetch(url.href, { signal: controller.signal, credentials: 'omit', referrerPolicy: 'no-referrer' })
      try { check() } catch (error) { await response.body?.cancel(); throw error }
      if (!response.ok || !response.body) { await response.body?.cancel(); throw new Error(`无法读取文本数据（HTTP ${response.status}）。`) }
      const size = Number(response.headers.get('content-length'))
      if (Number.isFinite(size) && size > maxBytes) { await response.body.cancel(); throw new RangeError(limitMessage) }
      stream = response.body
    } else {
      if (source.size > maxBytes) throw new RangeError(limitMessage)
      stream = source.stream()
    }
    reader = stream.getReader()
    const cancelRead = () => { void reader?.cancel().catch(() => undefined) }
    controller.signal.addEventListener('abort', cancelRead, { once: true })
    let bytes = 0, text = '', prefix = new Uint8Array(0), decoder: SheetTextDecoder | undefined
    const decode = (chunk: Uint8Array, final = false) => {
      if (!decoder) {
        const combined = new Uint8Array(prefix.length + chunk.length); combined.set(prefix); combined.set(chunk, prefix.length)
        if (combined.length < 4 && !final) { prefix = combined; return }
        const encoding = options.encoding && options.encoding !== 'auto' ? options.encoding
          : detectSheetTextEncoding(combined)
        decoder = createSheetTextDecoder(encoding); chunk = combined; prefix = new Uint8Array(0)
      }
      const decoded = decoder.decode(chunk, { stream: !final })
      if ((text.length + decoded.length) * 2 > maxBytes) throw new RangeError(limitMessage)
      text += decoded
    }
    try {
      while (true) {
        check(); const item = await reader.read(); check()
        if (item.done) break
        bytes += item.value.byteLength
        if (bytes > maxBytes) throw new RangeError(limitMessage)
        decode(item.value)
        await new Promise<void>(resolve => setTimeout(resolve, 0))
      }
      decode(new Uint8Array(0), true); check(); return text
    } finally { controller.signal.removeEventListener('abort', cancelRead) }
  } finally {
    clearTimeout(timer); options.signal?.removeEventListener('abort', abort)
    if (reader) { try { await reader.cancel() } catch { /* Preserve the original read/decoder failure. */ } finally { reader.releaseLock() } }
  }
}

export function sheetTextImportSettings(text: string, options: SheetTextToColumnsOptions = {}): { text: string; settings: SheetTextToColumnsOptions } {
  if (typeof text !== 'string' || text.length * 2 > SHEET_TEXT_IMPORT_MAX_BYTES) throw new RangeError('导入文本必须在 64 MiB 以内。')
  let source = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text
  // ONLYOFFICE SDK 9.4.0 (onlyoffice-web-comp@99dbe255, cell/sdk-all-min.js,
  // urj) recognizes both sep=; and "sep=;" before delimiter detection. Require
  // a whole line so ordinary first-cell text is never silently discarded.
  // The interactive split contract currently accepts one UTF-16 code unit.
  const declaration = /^(?:sep=([^"\r\n\0\ud800-\udfff])|"sep=([^"\r\n\0\ud800-\udfff])")(?:\r\n|\r|\n|$)/iu.exec(source)
  let declared: SheetTextToColumnsOptions = {}
  if (declaration) {
    source = source.slice(declaration[0].length)
    if (options.delimiter === undefined) declared = { delimiter: SheetSplitDelimiterType.Custom, customDelimiter: declaration[1] ?? declaration[2] }
  }
  const settings = normalizeSheetTextToColumnsOptions({ ...options, ...declared,
    textQualifier: options.textQualifier ?? '"', detectNumbers: options.detectNumbers ?? true })
  if (settings.delimiter === undefined) Object.assign(settings, detectSheetTextImportDelimiter(source, settings.textQualifier ?? '"', settings.colonDelimiter))
  return { text: source, settings }
}

/** File records and cell-local splitting share the one Rust parser. Main-thread
 * materialization is cooperative; no author content is written during preview. */
export async function planSheetTextImport(sheet: SpreadsheetSheet, destination: CellRange, text: string, options: SheetTextToColumnsOptions,
  context: SheetTextToColumnsAsyncOptions & { unitId: string; revision: number; client: OfficeComputeClient; access: SheetDataQueryAccess; deadline?: ComputeDeadline }): Promise<SheetTextToColumnsPlan> {
  assertSheetCommandRanges([destination])
  const prepared = sheetTextImportSettings(text, options), settings = prepared.settings
  const source = { startRow: destination.startRow, endRow: destination.startRow, startCol: destination.startCol, endCol: destination.startCol }
  const deadline = context.deadline ?? createComputeDeadline(context.timeoutMs)
  const check = () => { context.signal?.throwIfAborted(); deadline.check(); context.access.assertCurrent?.(); deadline.check() }
  const yieldTask = async () => { await new Promise<void>(resolve => setTimeout(resolve, 0)); check() }
  check()
  const params: TextToColumnsParams = { sourceRows: 1, textUnits: prepared.text.length,
    delimiters: sheetTextToColumnsDelimiters(settings).map(value => value.charCodeAt(0)), qualifier: settings.textQualifier?.charCodeAt(0) || 0,
    collapse: settings.treatMultipleDelimitersAsOne ?? false, maxColumns: 16_384 - source.startCol,
    maxOutputCells: Math.min(16_000_000, prepared.text.length + 1), recordRows: 1_048_576 - source.startRow }
  if (textToColumnsMemory(params).estimatedPeakBytes + prepared.text.length * 2 > context.client.memoryBudgetBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '文本导入超过当前任务内存预算。')
  const units = new Uint32Array(params.textUnits)
  for (let i = 0; i < units.length; i++) { units[i] = prepared.text.charCodeAt(i); if (i % 65_536 === 65_535) await yieldTask() }
  const result = await context.client.submit({ kind: 'textToColumns', text: units, offsets: new Uint32Array([0, units.length]), params },
    { documentId: context.unitId, modelRevision: context.revision, ownership: 'transfer', priority: 'interactive',
      signal: context.signal, timeoutMs: deadline.remainingMs(), onProgress: context.onProgress }).promise
  check()
  if (result.output.kind !== 'textToColumns' || result.documentId !== context.unitId || result.modelRevision !== context.revision) throw new ComputeError('COMPUTE_STALE_RESULT', '文本导入结果不属于当前工作簿版本。')
  const output = result.output, rows: SheetTextToColumnsPlan['rows'] = []
  const maxCells = Math.min(16_000_000, Math.floor(context.client.memoryBudgetBytes / 256))
  if (output.fields.length - 1 > maxCells) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '文本导入单元格数量超过物化预算。')
  let batch = 0
  for (let row = 0; row < output.rows.length - 1; row++) {
    const values: SheetTextToColumnsPlan['rows'][number]['values'] = []
    for (let field = output.rows[row]!; field < output.rows[row + 1]!; field++) {
      let value = ''
      for (let start = output.fields[field]!; start < output.fields[field + 1]!; start += 4096) {
        const end = Math.min(start + 4096, output.fields[field + 1]!)
        value += String.fromCharCode(...output.text.subarray(start, end)); batch += end - start
        if (batch >= 65_536) { batch = 0; await yieldTask() }
      }
      values.push(sheetTextToColumnsValue(value, settings))
      if (field % 4096 === 4095) await yieldTask()
    }
    rows.push({ row: source.startRow + row, values, rewriteSource: true })
  }
  check()
  return sheetTextToColumnsPlanFromRows(sheet, source, settings.delimiter!, rows, output.fields.length - 1, context.access)
}

export async function sheetTextImportPreview(sheet: SpreadsheetSheet, plan: SheetTextToColumnsPlan, check: () => void): Promise<SheetTextImportPreview> {
  let overwriteCount = 0, work = 0
  check()
  if (plan.destination) for (const key in sheet.cells) {
    const cell = sheet.cells[key]!
    if (sheetRangeContainsCell(plan.destination, cell.row, cell.col)
      && (cell.formula || cell.value != null && cell.value !== '' || cell.richText?.some(run => run.text) || cell.image || cell.metadata?.publicBody)) overwriteCount++
    if (++work % 4096 === 0) { await new Promise<void>(resolve => setTimeout(resolve, 0)); check() }
  }
  check()
  return { range: plan.destination && { ...plan.destination }, rowCount: plan.rows.length,
    columnCount: plan.destination ? plan.destination.endCol - plan.destination.startCol + 1 : 0, cellCount: plan.outputCellCount, overwriteCount,
    rows: plan.rows.slice(0, 20).map(row => row.values.slice(0, 12).map(value => (typeof value === 'string' ? value : String(value.value)).slice(0, 4096))) }
}
