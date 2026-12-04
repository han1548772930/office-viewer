import type { CellRange, SpreadsheetSheet } from '../../domain/model.ts'
import type { OfficeComputeClient } from '../../compute/client.ts'
import type { ComputeProgress } from '../../compute/protocol.ts'
import type { TextToColumnsTask } from '../../compute/text-to-columns-protocol.ts'
import { textToColumnsMemory } from '../../compute/text-to-columns-protocol.ts'
import { ComputeError } from '../../compute/errors.ts'
import { createComputeDeadline, type ComputeDeadline } from '../../compute/deadline.ts'
import type { SheetDataQueryAccess } from './sheet-data-region.ts'
import { assertSheetCommandRanges } from './sheet-range-command.ts'
import { detectSheetTextToColumnsDelimiter, normalizeSheetTextToColumnsOptions, planSheetTextToColumns,
  sheetTextToColumnsCellText, sheetTextToColumnsDelimiters, sheetTextToColumnsPlanFromRows, sheetTextToColumnsValue,
  type SheetTextToColumnsOptions, type SheetTextToColumnsPlan } from './sheet-text-to-columns.ts'

export interface SheetTextToColumnsAsyncOptions {
  signal?: AbortSignal
  timeoutMs?: number
  onProgress?: (progress: ComputeProgress) => void
}
/** Sparse collection and result materialization yield between batches. The
 * delimiter parser is authoritative in Rust for large inputs; small requests
 * retain the synchronous fixed Facade semantics. */
export async function planSheetTextToColumnsAsync(sheet: SpreadsheetSheet, range: CellRange, options: SheetTextToColumnsOptions,
  context: SheetTextToColumnsAsyncOptions & { unitId: string; revision: number; client: OfficeComputeClient; access: SheetDataQueryAccess; deadline?: ComputeDeadline }): Promise<SheetTextToColumnsPlan> {
  assertSheetCommandRanges([range])
  if (range.startCol !== range.endCol) throw new RangeError('文本分列的源范围必须位于同一列。')
  const normalized = normalizeSheetTextToColumnsOptions(options)
  const deadline = context.deadline ?? createComputeDeadline(context.timeoutMs)
  const check = () => { context.signal?.throwIfAborted(); deadline.check(); context.access.assertCurrent?.(); deadline.check() }
  const yieldTask = async () => { await new Promise<void>(resolve => setTimeout(resolve, 0)); check() }
  check(); context.access.assertReadable?.(range); check()
  const sources: Array<{ row: number; text: string }> = []
  let textUnits = 0, visited = 0
  for (const key in sheet.cells) {
    const cell = sheet.cells[key]!
    if (++visited % 4096 === 0) await yieldTask()
    if (cell.col !== range.startCol || cell.row < range.startRow || cell.row > range.endRow) continue
    const text = sheetTextToColumnsCellText(cell)
    if (text === undefined) continue
    textUnits += text.length
    if (textUnits > 64 * 1024 * 1024) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '文本分列输入超过当前 64M UTF-16 码元预算。')
    sources.push({ row: cell.row, text })
  }
  check()
  const delimiter = normalized.delimiter ?? detectSheetTextToColumnsDelimiter(sources.map(source => source.text))
  if (textUnits + sources.length <= 4096) {
    const plan = planSheetTextToColumns(sheet, range, { ...normalized, delimiter }, context.access)
    check(); return plan
  }
  const params = { sourceRows: sources.length, textUnits, delimiters: sheetTextToColumnsDelimiters({ ...normalized, delimiter }).map(character => character.charCodeAt(0)),
    qualifier: normalized.textQualifier?.charCodeAt(0) || 0, collapse: normalized.treatMultipleDelimitersAsOne ?? false,
    maxColumns: 16_384 - range.startCol, maxOutputCells: Math.min(16_000_000, textUnits + sources.length) }
  if (textToColumnsMemory(params).estimatedPeakBytes > context.client.memoryBudgetBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '文本分列预计内存超过当前计算服务预算。')
  const text = new Uint32Array(textUnits), offsets = new Uint32Array(sources.length + 1)
  let position = 0, batch = 0
  for (const [index, source] of sources.entries()) {
    for (let unit = 0; unit < source.text.length; unit++) {
      text[position++] = source.text.charCodeAt(unit)
      if (++batch >= 65_536) { batch = 0; await yieldTask() }
    }
    offsets[index + 1] = position
  }
  check()
  const task: TextToColumnsTask = { kind: 'textToColumns', text, offsets, params }
  const result = await context.client.submit(task, { documentId: context.unitId, modelRevision: context.revision, ownership: 'transfer',
    signal: context.signal, timeoutMs: deadline.remainingMs(), onProgress: context.onProgress, priority: 'interactive' }).promise
  check()
  if (result.output.kind !== 'textToColumns' || result.modelRevision !== context.revision || result.documentId !== context.unitId) throw new ComputeError('COMPUTE_STALE_RESULT', '文本分列返回了不匹配的工作簿或版本。')
  const output = result.output, rows: SheetTextToColumnsPlan['rows'] = []
  let decodedUnits = 0
  for (const [index, source] of sources.entries()) {
    const values: SheetTextToColumnsPlan['rows'][number]['values'] = []
    for (let field = output.rows[index]!; field < output.rows[index + 1]!; field++) {
      let value = ''
      for (let start = output.fields[field]!; start < output.fields[field + 1]!; start += 4096) {
        const units = output.text.subarray(start, Math.min(start + 4096, output.fields[field + 1]!))
        value += String.fromCharCode(...units)
        decodedUnits += units.length
        if (decodedUnits >= 65_536) { decodedUnits = 0; await yieldTask() }
      }
      values.push(sheetTextToColumnsValue(value, normalized))
      if (field % 4096 === 4095) await yieldTask()
    }
    rows.push({ row: source.row, values, ...(values.length === 1 && values[0] !== source.text ? { rewriteSource: true } : {}) })
    if (index % 4096 === 4095) await yieldTask()
  }
  check()
  const plan = sheetTextToColumnsPlanFromRows(sheet, range, delimiter, rows, output.fields.length - 1, context.access)
  check(); return plan
}
