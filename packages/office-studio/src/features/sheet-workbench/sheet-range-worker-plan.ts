import type { WorkbookModel } from '../../domain/model.ts'
import type { OfficeComputeClient } from '../../compute/client.ts'
import { ComputeError } from '../../compute/errors.ts'
import { COMPUTE_LIMITS, type ComputeMetrics, type ComputeProgress } from '../../compute/protocol.ts'
import { encodeFormulaWorkbook, decodeFormulaWorkbook, yieldFormulaHost } from '../../compute/formula-workbook-codec.ts'
import { estimateSheetRangeMemory, readSheetRangeDetails } from '../../compute/sheet-range-tasks.ts'
import { clipboardCellsWorkbook } from '../../compute/sheet-range-codec.ts'
import { sheetRangeTaskViews, type SheetRangeDetails, type SheetRangeRequest, type SheetRangeCommandRequest, type SheetRangeTask } from '../../compute/sheet-range-protocol.ts'
import { encodeSheetNumberFormatCells } from '../../compute/sheet-number-format-cells-codec.ts'
import { encodeSheetFormatPainterSource } from '../../compute/sheet-format-painter-source-codec.ts'
import type { SheetClipboardSnapshot } from './sheet-clipboard-types.ts'
import { copyWorkbookFormulaClock, workbookFormulaClock } from '../formula/workbook-formula-clock.ts'
import { measureSheetClipboardText } from './sheet-clipboard-text-measure.ts'

export interface SheetRangeAsyncOptions {
  signal?: AbortSignal; timeoutMs?: number; memoryBudgetBytes?: number
  onProgress?: (progress: ComputeProgress) => void
}
export function sheetRangeAsyncOptions(value: Record<string, unknown>): SheetRangeAsyncOptions {
  const signal = value.signal as AbortSignal | undefined
  if (signal !== undefined && (typeof signal.aborted !== 'boolean' || typeof signal.addEventListener !== 'function'
    || typeof signal.removeEventListener !== 'function')) throw new TypeError('范围取消信号无效。')
  for (const key of ['timeoutMs', 'memoryBudgetBytes'] as const) if (value[key] !== undefined
    && (!Number.isSafeInteger(value[key]) || Number(value[key]) < 1 || Number(value[key]) > (key === 'timeoutMs' ? 2_147_483_647 : 0xffff_ffff))) throw new RangeError('范围任务超时或内存预算无效。')
  if (value.onProgress !== undefined && typeof value.onProgress !== 'function') throw new TypeError('范围任务进度回调无效。')
  return { ...(signal ? { signal } : {}), ...(value.timeoutMs === undefined ? {} : { timeoutMs: Number(value.timeoutMs) }),
    ...(value.memoryBudgetBytes === undefined ? {} : { memoryBudgetBytes: Number(value.memoryBudgetBytes) }),
    ...(value.onProgress === undefined ? {} : { onProgress: value.onProgress as SheetRangeAsyncOptions['onProgress'] }) }
}
export interface SheetRangeAsyncContext extends SheetRangeAsyncOptions {
  compute: Pick<OfficeComputeClient, 'submit'> & Partial<Pick<OfficeComputeClient, 'memoryBudgetBytes'>>
  revision: number; userId: string; region?: string; assertCurrent(): void
  visitedCells: number; maxNewCells: number
}
export interface SheetRangePlanOutcome {
  workbook: WorkbookModel; cutSource?: WorkbookModel; details: SheetRangeDetails; clipboard?: SheetClipboardSnapshot; metrics: ComputeMetrics
}
/** Preparation and reconstruction yield on the main thread; all author planning
 * executes in the shared bounded Worker. Publication belongs to one command. */
export async function planSheetRangeInWorker(workbook: WorkbookModel, commandRequest: SheetRangeCommandRequest, context: SheetRangeAsyncContext,
  clipboard?: SheetClipboardSnapshot | string, comparison?: WorkbookModel, cutSource?: WorkbookModel): Promise<SheetRangePlanOutcome> {
  const budget = context.memoryBudgetBytes ?? context.compute.memoryBudgetBytes ?? COMPUTE_LIMITS.defaultMemoryBudget
  if (context.compute.memoryBudgetBytes !== undefined && budget > context.compute.memoryBudgetBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '范围任务预算不能超过共享计算服务预算')
  const check = () => {
    if (context.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '范围操作已取消')
    context.assertCurrent()
  }
  check()
  const numberFormatCells = commandRequest.operation === 'numberFormat' && commandRequest.action.kind === 'cells'
    ? await encodeSheetNumberFormatCells(commandRequest.action.values, budget, check) : undefined
  const formatPainterSource = commandRequest.operation === 'formatPainter'
    ? await encodeSheetFormatPainterSource(commandRequest.source, budget, check) : undefined
  let request: SheetRangeRequest = commandRequest.operation === 'numberFormat' ? { ...commandRequest,
    ...(numberFormatCells ? { ranges: [] } : {}), action: commandRequest.action.kind === 'cells' ? { kind: 'cells' } : commandRequest.action }
    : commandRequest.operation === 'formatPainter' ? { operation: 'formatPainter', sheetId: commandRequest.sheetId, ranges: commandRequest.ranges,
      ...(commandRequest.mergeConfirmed === undefined ? {} : { mergeConfirmed: commandRequest.mergeConfirmed }) } : commandRequest
  let maxNewCells = context.maxNewCells, visitedCells = context.visitedCells
  const textSize = typeof clipboard === 'string' ? await measureSheetClipboardText(clipboard, check) : undefined
  if (typeof clipboard === 'string') {
    if (request.operation !== 'paste' || !textSize) throw new ComputeError('COMPUTE_INVALID_INPUT', '文本粘贴需要非空 TSV 数据')
    request = { ...request, textSize }
    const area = Math.max(textSize.rows, request.target.range.endRow - request.target.range.startRow + 1)
      * Math.max(textSize.columns, request.target.range.endCol - request.target.range.startCol + 1)
    maxNewCells = Math.max(maxNewCells, area); visitedCells = Math.max(visitedCells, area)
  }
  const snapshot = await encodeFormulaWorkbook(workbook, budget, check)
  const previous = comparison ? await encodeFormulaWorkbook(comparison, budget, check) : undefined
  const cutSnapshot = cutSource ? await encodeFormulaWorkbook(cutSource, budget, check) : undefined
  const source = clipboard && typeof clipboard !== 'string' ? await encodeFormulaWorkbook(clipboardCellsWorkbook(clipboard), budget, check) : undefined
  const control = clipboard && typeof clipboard !== 'string' ? (() => { const { cells: _cells, ...envelope } = clipboard; return new TextEncoder().encode(JSON.stringify(envelope)) })() : undefined
  const text = typeof clipboard === 'string' ? new TextEncoder().encode(clipboard) : undefined
  const task: SheetRangeTask = { kind: 'sheetRange', snapshot, ...(previous ? { comparison: previous } : {}), ...(source ? { clipboard: source, clipboardControl: control } : {}),
    ...(cutSnapshot ? { cutSource: cutSnapshot } : {}),
    ...(numberFormatCells ? { numberFormatCells } : {}),
    ...(formatPainterSource ? { formatPainterSource } : {}),
    ...(text ? { clipboardText: text } : {}), params: { sourceCells: snapshot.values.length, maxNewCells, visitedCells,
      userId: context.userId, region: context.region, ...workbookFormulaClock(workbook), request } }
  if (estimateSheetRangeMemory(task).estimatedPeakBytes > budget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '范围操作的候选、历史和输出预计内存超过配置预算')
  check()
  const preparedInputBytes = sheetRangeTaskViews(task).reduce((bytes, view) => bytes + view.byteLength, 0)
  const result = await context.compute.submit(task, { documentId: workbook.id!, modelRevision: context.revision, ownership: 'transfer',
    priority: 'interactive', signal: context.signal, timeoutMs: context.timeoutMs ?? 120_000, memoryBudgetBytes: budget, onProgress: context.onProgress }).promise
  check()
  if (result.output.kind !== 'sheetRange' || result.documentId !== workbook.id || result.modelRevision !== context.revision) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '范围计算结果与请求不匹配')
  const candidate = copyWorkbookFormulaClock(workbook, await decodeFormulaWorkbook(result.output.snapshot, budget, check))
  const sourceCandidate = result.output.cutSource ? await decodeFormulaWorkbook(result.output.cutSource, budget, check) : undefined
  if (request.operation === 'crossCut' && (!cutSource || sourceCandidate?.id !== request.sourceUnitId)
    || request.operation !== 'crossCut' && sourceCandidate) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '跨簿剪切结果的源工作簿无效')
  if (sourceCandidate && cutSource) copyWorkbookFormulaClock(cutSource, sourceCandidate)
  const details = readSheetRangeDetails(result.output.detailsBytes, request)
  if (candidate.id !== workbook.id || details.operation !== request.operation
    || request.operation === 'fill' && !details.fill || request.operation === 'border' && !details.border
    || request.operation === 'font' && !details.font || request.operation === 'layout' && !details.layout || request.operation === 'numberFormat' && !details.numberFormat
    || request.operation === 'textToNumber' && !details.textToNumber
    || request.operation === 'formatPainter' && !details.formatPainter
    || request.operation === 'crossCut' && !details.crossCut
    || request.operation === 'copy' && !details.copy || request.operation === 'paste' && !details.paste) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '范围候选标识或操作结果无效')
  const clipboardBook = result.output.clipboard ? await decodeFormulaWorkbook(result.output.clipboard, budget, check) : undefined
  const envelope = details.copy?.envelope ?? details.paste?.envelope
  if (envelope && (!clipboardBook || clipboardBook.id !== 'sheet-range-clipboard' || clipboardBook.sheets.length !== 1
    || clipboardBook.sheets[0]?.id !== 'clipboard' || clipboardBook.sheets[0]?.rowCount !== envelope.rows.length
    || clipboardBook.sheets[0]?.columnCount !== envelope.columns.length)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '剪贴板结果的单元格所有者或几何无效')
  if (clipboardBook && envelope) {
    let count = 0
    for (const cell of Object.values(clipboardBook.sheets[0]!.cells)) {
      if (cell.row >= envelope.rows.length || cell.col >= envelope.columns.length) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '剪贴板单元格超出源几何')
      if (++count % 512 === 0) { await yieldFormulaHost(); check() }
    }
  }
  const copied = envelope && clipboardBook?.sheets[0] ? { ...envelope, cells: clipboardBook.sheets[0].cells } as SheetClipboardSnapshot : undefined
  await yieldFormulaHost(); check()
  return { workbook: candidate, ...(sourceCandidate ? { cutSource: sourceCandidate } : {}), details, ...(copied ? { clipboard: copied } : {}), metrics: { ...result.metrics,
    preparedInputBytes, preparedInputCopies: sheetRangeTaskViews(task).length } }
}
