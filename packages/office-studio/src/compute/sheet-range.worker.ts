import { ComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'
import type { LoadedComputeWasm, WasmSheetRangeCursor } from './wasm.worker.ts'
import { decodeFormulaWorkbook, encodeFormulaWorkbook } from './formula-workbook-codec.ts'
import { sheetRangeOutputViews, type SheetRangeTask, type SheetRangeDetails, type SheetRangeOutput } from './sheet-range-protocol.ts'
import { iterateSheetAutoFillPlan } from '../features/sheet-workbench/sheet-auto-fill.ts'
import { iterateSheetBorderFormatCommand } from '../features/sheet-workbench/sheet-border-format-command.ts'
import { iterateSheetFontFormatCommand } from '../features/sheet-workbench/sheet-font-format-command.ts'
import { iterateSheetLayoutFormatCommand } from '../features/sheet-workbench/sheet-layout-format-command.ts'
import { iterateSheetNumberFormatCommand } from '../features/sheet-workbench/sheet-number-format-command.ts'
import { decodeSheetNumberFormatCells } from './sheet-number-format-cells-codec.ts'
import { decodeSheetFormatPainterSource } from './sheet-format-painter-source-codec.ts'
import { iterateSheetFormatPainterCommand, iterateSheetFormatPainterPlan } from '../features/sheet-workbench/sheet-format-painter.ts'
import { iterateCaptureSheetClipboard, assertSheetClipboardSnapshot, applySheetClipboardPastePlan, iterateSheetClipboardPastePlan,
  assertSheetClipboardWorkbookChangesEditable, equivalentSheetClipboardWorkbooks, sheetClipboardChangedValueRanges,
  sheetClipboardChangedColumnWidthRanges } from '../features/sheet-workbench/sheet-clipboard.ts'
import { sheetClipboardChangedSheetRanges } from '../features/sheet-workbench/sheet-clipboard-changes.ts'
import { cloneModel } from '../domain/serialization.ts'
import { iterateSheetTextToNumberCommand } from '../features/sheet-workbench/sheet-text-to-number-command.ts'
import { iterateSheetClipboardContent, iterateSheetClipboardText } from '../features/sheet-workbench/sheet-clipboard-content.ts'
import type { SheetClipboardSnapshot } from '../features/sheet-workbench/sheet-clipboard-types.ts'
import { withSheetRangeWorkerExecution, type SheetRangeAxes, type SheetRangePosition } from '../features/sheet-workbench/sheet-range-execution.ts'
import { setWorkbookFormulaClock } from '../features/formula/workbook-formula-clock.ts'
import { requireMatchingWasmResult, requireIndependentOutput, readBoundaryCopyStats } from '../platform/wasm/task-protocol.ts'
import type { WasmTaskControl, BoundaryCopyStats } from '../platform/wasm/task-protocol.ts'
import { clipboardCellsWorkbook } from './sheet-range-codec.ts'
import { validateSheetRangeChangedValues, assertSheetRangeChangedValuesValid } from '../features/sheet-workbench/sheet-range-editor-validation.ts'
import { equivalentModelData } from '../platform/commands/model-equivalence.ts'
import { iterateCrossWorkbookCutPlan } from '../features/sheet-workbench/sheet-clipboard-cross-workbook.ts'
import { isSheetClipboardObjectDataSheet } from '../features/sheet-workbench/sheet-clipboard-object-data.ts'
import { projectSheetClipboardCellMetadata } from './sheet-cell-metadata-projection.worker.ts'
import { estimateSheetRangeMemory } from './sheet-range-tasks.ts'
export async function calculateSheetRange(loaded: LoadedComputeWasm, task: SheetRangeTask, context: WasmTaskControl,
  check: () => void, progress: (ratio: number) => void): Promise<{ output: SheetRangeOutput; boundary: BoundaryCopyStats; buffers: ArrayBuffer[] }> {
  const boundary: BoundaryCopyStats = { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
    rustBufferClones: 0, controlDtoConversions: 0, jsonConversions: 0 }
  let kernelCount = 0, visitedCells = 0, metadataJsonConversions = 0
  const yieldWorker = async () => { check(); await loaded.module.compute_yield(); check() }
  const positions = function* (rows: readonly number[], columns: readonly number[], axes: SheetRangeAxes): Generator<SheetRangePosition> {
    check()
    const cursor: WasmSheetRangeCursor = loaded.module.create_sheet_range_cursor(Uint32Array.from(rows), Uint32Array.from(columns),
      { context, params: { ...axes, rowCount: rows.length, columnCount: columns.length } })
    if (!cursor || !['next_batch', 'metadata', 'free'].every(key => typeof (cursor as unknown as Record<string, unknown>)[key] === 'function')) {
      throw new ComputeError('COMPUTE_WASM_API_MISSING', '范围计算缺少协议 2 分块坐标接口')
    }
    kernelCount++
    try {
      let expectedPosition = 0
      const vertical = axes.direction === 'up' || axes.direction === 'down'
      const mod = (value: number, size: number) => (value % size + size) % size
      const total = axes.paired ? rows.length : rows.length * columns.length
      for (;;) {
        check(); const batch = cursor.next_batch(1024)
        if (!(batch instanceof Uint32Array) || batch.length % 7) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '范围坐标批次无效')
        requireIndependentOutput(batch, loaded.memory)
        if (!batch.length) break
        for (let offset = 0; offset < batch.length; offset += 7) {
          const rowOffset = batch[offset + 2]!, colOffset = batch[offset + 3]!
          const ordinal = vertical ? axes.direction === 'up' ? rowOffset - rows.length : axes.sourceRows + rowOffset
            : axes.direction === 'left' ? colOffset - columns.length : axes.direction === 'right' ? axes.sourceColumns + colOffset : rowOffset
          const sourceRow = axes.direction === 'copy' ? rowOffset % axes.sourceRows : vertical ? mod(ordinal, axes.sourceRows) : rowOffset
          const sourceColumn = axes.direction === 'copy' ? colOffset % axes.sourceColumns : vertical ? colOffset : mod(ordinal, axes.sourceColumns)
          if (rowOffset !== (axes.paired ? expectedPosition : Math.floor(expectedPosition / columns.length))
            || colOffset !== (axes.paired ? expectedPosition : expectedPosition % columns.length)
            || rows[rowOffset] !== batch[offset] || columns[colOffset] !== batch[offset + 1]
            || batch[offset + 4] !== sourceRow || batch[offset + 5] !== sourceColumn || (batch[offset + 6]! | 0) !== ordinal) {
            throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '范围坐标与源轴不匹配')
          }
          visitedCells++; expectedPosition++
          yield { row: batch[offset]!, col: batch[offset + 1]!, rowOffset, colOffset,
            sourceRowOffset: batch[offset + 4]!, sourceColOffset: batch[offset + 5]!, ordinal: batch[offset + 6]! | 0 }
        }
      }
      const metadata = requireMatchingWasmResult(cursor.metadata(), context)
      if (expectedPosition !== total || metadata.processed !== expectedPosition || metadata.total !== metadata.processed) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '范围游标未完整执行')
      const copies = readBoundaryCopyStats(metadata.transfer)
      for (const key of Object.keys(boundary) as Array<keyof BoundaryCopyStats>) boundary[key] += copies[key]
    } finally { cursor.free() }
  }
  return withSheetRangeWorkerExecution({ maxCells: Math.floor(context.budget.maxWorkingBytes / 8),
    maxEntries: Math.floor(context.budget.maxWorkingBytes / 768), maxBytes: context.budget.maxOutputBytes, positions }, async () => {
    const workbook = await decodeFormulaWorkbook(task.snapshot, context.budget.maxInputBytes, check, yieldWorker)
    if (workbook.id !== context.unitId) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '范围快照与任务工作簿不一致')
    setWorkbookFormulaClock(workbook, { nowMs: task.params.nowMs, randomSeed: task.params.randomSeed })
    const comparisonWorkbook = task.comparison ? await decodeFormulaWorkbook(task.comparison, context.budget.maxInputBytes, check, yieldWorker) : undefined
    if (comparisonWorkbook && (comparisonWorkbook.id !== workbook.id
      || workbook.sheets.some(sheet => !comparisonWorkbook.sheets.some(original => original.id === sheet.id)))) {
      throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '粘贴恢复基线的工作簿结构无效')
    }
    if (comparisonWorkbook) setWorkbookFormulaClock(comparisonWorkbook, { nowMs: task.params.nowMs, randomSeed: task.params.randomSeed })
    const request = task.params.request, details: SheetRangeDetails = { operation: request.operation }
    const cutSource = task.cutSource ? await decodeFormulaWorkbook(task.cutSource, context.budget.maxInputBytes, check, yieldWorker) : undefined
    if (request.operation === 'crossCut' && (!cutSource || cutSource.id !== request.sourceUnitId || cutSource.id === workbook.id)) {
      throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '跨簿剪切的源快照与请求不一致')
    }
    if (cutSource) setWorkbookFormulaClock(cutSource, { nowMs: task.params.nowMs, randomSeed: task.params.randomSeed })
    let reportedProgress = 0
    const drain = async <T>(iterator: Generator<number, T>): Promise<T> => {
      try {
        for (;;) {
          check(); const step = iterator.next()
          if (step.done) return step.value
          reportedProgress = Math.max(reportedProgress, Math.min(.85, task.params.visitedCells ? step.value / task.params.visitedCells * .85 : 0))
          progress(reportedProgress)
          await yieldWorker()
        }
      } finally { iterator.return?.(undefined as never) }
    }
    const readClipboard = async () => {
      if (task.clipboardText && request.operation === 'paste' && request.textSize) {
        const incoming = await drain(iterateSheetClipboardText(new TextDecoder('utf-8', { fatal: true }).decode(task.clipboardText)))
        if (!incoming || incoming.rows.length !== request.textSize.rows || incoming.columns.length !== request.textSize.columns) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', 'TSV 几何与内存估算不一致')
        assertSheetClipboardSnapshot(incoming); return incoming
      }
      if (!task.clipboard || !task.clipboardControl) throw new ComputeError('COMPUTE_INVALID_INPUT', '缺少剪贴板源快照')
      const source = await decodeFormulaWorkbook(task.clipboard, context.budget.maxInputBytes, check, yieldWorker)
      const envelope: unknown = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(task.clipboardControl))
      if (!isRecord(envelope) || source.sheets.length !== 1) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '剪贴板控制或单元格无效')
      const incoming = { ...envelope, cells: source.sheets[0]!.cells } as unknown as SheetClipboardSnapshot
      assertSheetClipboardSnapshot(incoming)
      return incoming
    }
    let candidate = workbook, clipboard: SheetClipboardSnapshot | undefined
    let sourceCandidate = cutSource
    if (request.operation === 'fill') {
      const plan = await drain(iterateSheetAutoFillPlan(workbook, request.sheetId, request.source, request.selection,
        { applyType: request.applyType, allowClear: request.allowClear, userId: task.params.userId, region: task.params.region }))
      details.fill = { result: plan.result, target: plan.target }
      if (plan.sheet) candidate = { ...workbook, sheets: workbook.sheets.map(sheet => sheet.id === request.sheetId ? plan.sheet! : sheet) }
    } else if (request.operation === 'border') {
      const sheet = workbook.sheets.find(sheet => sheet.id === request.sheetId)
      if (!sheet) throw new ComputeError('COMPUTE_STALE_RESULT', '边框工作表已移除')
      const before = cloneModel(sheet)
      details.border = { changed: await drain(iterateSheetBorderFormatCommand(sheet, request.ranges, request.action, task.params.userId, workbook)),
        ranges: request.ranges, affectedRanges: sheetClipboardChangedSheetRanges(before, sheet) }
    } else if (request.operation === 'formatPainter') {
      const sheet = workbook.sheets.find(sheet => sheet.id === request.sheetId)
      if (!sheet || !task.formatPainterSource) throw new ComputeError('COMPUTE_STALE_RESULT', '格式刷工作表或源快照已移除')
      const source = await decodeSheetFormatPainterSource(task.formatPainterSource, check, yieldWorker)
      const plan = await drain(iterateSheetFormatPainterPlan(sheet.mergedRanges, source, request.ranges))
      const before = cloneModel(sheet)
      const result = await drain(iterateSheetFormatPainterCommand(sheet, source, request.ranges, { mergeConfirmed: request.mergeConfirmed,
        userId: task.params.userId, region: task.params.region, date1904: workbook.date1904, styleContext: workbook }, false, plan))
      if (result.contentChanged) { assertSheetRangeChangedValuesValid(before, workbook, sheet.id, { userId: task.params.userId, region: task.params.region }); await yieldWorker() }
      details.formatPainter = { result, permissionRanges: plan.permissionRanges }
    } else if (request.operation === 'textToNumber') {
      const sheet = workbook.sheets.find(sheet => sheet.id === request.sheetId)
      if (!sheet) throw new ComputeError('COMPUTE_STALE_RESULT', '文本转换工作表已移除')
      details.textToNumber = { changed: await drain(iterateSheetTextToNumberCommand(sheet, request.ranges, task.params.region,
        workbook.date1904, task.params.userId, workbook, new Date(task.params.nowMs).getFullYear())) }
    } else if (request.operation === 'font' || request.operation === 'layout' || request.operation === 'numberFormat') {
      const sheet = workbook.sheets.find(sheet => sheet.id === request.sheetId)
      if (!sheet) throw new ComputeError('COMPUTE_STALE_RESULT', '格式工作表已移除')
      const filteredRows = [...(sheet.autoFilter?.filteredRows ?? []), ...(workbook.tables ?? []).filter(table => table.sheetId === sheet.id).flatMap(table => table.autoFilter?.filteredRows ?? [])]
      if (request.operation === 'font') details.font = { changed: await drain(iterateSheetFontFormatCommand(sheet, request.ranges,
        request.action, task.params.userId, filteredRows, request.primary, workbook)) }
      else if (request.operation === 'layout') details.layout = { changed: await drain(iterateSheetLayoutFormatCommand(sheet, request.ranges,
        request.action, task.params.userId, filteredRows, workbook, request.primary)) }
      else {
        const action = request.action.kind === 'cells' ? { kind: 'cells' as const,
          values: await decodeSheetNumberFormatCells(task.numberFormatCells!, check, yieldWorker) } : request.action
        details.numberFormat = { changed: await drain(iterateSheetNumberFormatCommand(sheet, request.ranges, action,
          task.params.region, workbook.date1904, task.params.userId, workbook)) }
      }
    } else if (request.operation === 'copy') {
      clipboard = request.serializationOnly ? await readClipboard() : await drain(iterateCaptureSheetClipboard(workbook, request.target,
        { id: request.id, copyType: request.copyType, formulaOnly: request.formulaOnly, userId: task.params.userId,
          revision: context.baseRevision, historyGeneration: request.historyGeneration }))
      if (clipboard.id !== request.id || clipboard.copyType !== request.copyType || clipboard.formulaOnly !== request.formulaOnly
        || clipboard.source?.unitId !== request.target.unitId || clipboard.source?.sheetId !== request.target.sheetId) {
        throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '复制快照身份与请求不一致')
      }
      if (!request.serializationOnly && clipboard.nativeCellMetadata) {
        const projected = await projectSheetClipboardCellMetadata(loaded, clipboard, context, boundary,
          context.budget.maxWorkingBytes - estimateSheetRangeMemory(task).estimatedPeakBytes, check, yieldWorker)
        kernelCount += projected.kernels; metadataJsonConversions += projected.jsonConversions
        assertSheetClipboardSnapshot(clipboard)
      }
      const content = await drain(iterateSheetClipboardContent(clipboard)), { cells: _cells, ...envelope } = clipboard
      details.copy = { envelope, ...content }
    } else if (request.operation === 'crossCut') {
      const incoming = await readClipboard()
      const plan = await drain(iterateCrossWorkbookCutPlan(cutSource!, workbook, request.target, incoming,
        { userId: task.params.userId, region: task.params.region, sourceHistoryGeneration: request.sourceHistoryGeneration }))
      candidate = plan.target; sourceCandidate = plan.source
      details.crossCut = { result: plan.result, sourceRanges: plan.sourceRanges, targetRanges: plan.targetRanges,
        sourceUnitId: request.sourceUnitId, sourceRevision: request.sourceRevision, sourceHistoryGeneration: request.sourceHistoryGeneration }
    } else {
      const incoming = await readClipboard()
      const restored = comparisonWorkbook?.sheets.filter(sheet => !workbook.sheets.some(original => original.id === sheet.id)) ?? []
      if (restored.some(sheet => !isSheetClipboardObjectDataSheet(sheet, incoming.id))) {
        throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '粘贴恢复包含非本次粘贴的数据工作表')
      }
      const plan = await drain(iterateSheetClipboardPastePlan(workbook, request.target, incoming, request.mode,
        { userId: task.params.userId, region: task.params.region, sourceHistoryGeneration: request.sourceHistoryGeneration, linkSourceName: request.linkSourceName }))
      details.paste = { result: plan.result, affectedRanges: {}, valueRanges: {}, columnWidthRanges: {}, originalSheetIds: [],
        metadataChanged: plan.metadataChanged, resourcesChanged: !!plan.workbookResources, stylesChanged: false }
      if (task.clipboardText) { clipboard = incoming; const { cells: _cells, ...envelope } = incoming; details.paste.envelope = envelope }
      if (plan.result.accepted) {
        const before = comparisonWorkbook ?? workbook
        // Permission and observer diffs are computed against the current author
        // model; optional paste first restores the preceding transaction model.
        candidate = { ...workbook, sheets: [...workbook.sheets] }
        applySheetClipboardPastePlan(candidate, plan)
        const removed = new Set(restored.map(sheet => sheet.id))
        const affected = assertSheetClipboardWorkbookChangesEditable(before, candidate, task.params.userId,
          new Set(plan.addedSheets?.map(sheet => sheet.id)), removed)
        if (request.validateRestoration) {
          const validations = []
          for (const sheet of before.sheets) {
            if (removed.has(sheet.id)) continue
            check(); validations.push(validateSheetRangeChangedValues(sheet, candidate, sheet.id, { userId: task.params.userId, region: task.params.region })); await yieldWorker()
          }
          plan.result.issues = [...new Map([...plan.result.issues, ...validations.flatMap(result => result.issues)].map(issue => [JSON.stringify(issue), issue])).values()]
          if (validations.some(result => result.blocked)) {
            details.paste.result = { ...plan.result, accepted: false, changed: false, reason: 'validation' }
            candidate = workbook
          }
        }
        if (details.paste.result.accepted) {
          details.paste.affectedRanges = affected
          details.paste.result.changed = !equivalentSheetClipboardWorkbooks(before, candidate)
          details.paste.stylesChanged = JSON.stringify(workbook.styles) !== JSON.stringify(candidate.styles)
          for (const sheet of candidate.sheets) {
            check()
            const original = workbook.sheets.find(value => value.id === sheet.id)
            if (original && !equivalentModelData(original, sheet)) details.paste.originalSheetIds.push(sheet.id)
            const previous = before.sheets.find(value => value.id === sheet.id)
            if (!previous) continue
            const values = sheetClipboardChangedValueRanges(previous, sheet), columns = sheetClipboardChangedColumnWidthRanges(previous, sheet)
            if (values.length) details.paste.valueRanges[sheet.id] = values
            if (columns.length) details.paste.columnWidthRanges[sheet.id] = columns
            await yieldWorker()
          }
        }
      }
    }
    check(); progress(.9)
    const snapshot = await encodeFormulaWorkbook(candidate, context.budget.maxOutputBytes, check, yieldWorker)
    if (snapshot.values.length > task.params.sourceCells + task.params.maxNewCells) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '范围候选物化单元格超过预计内存预算')
    const clipboardSnapshot = clipboard ? await encodeFormulaWorkbook(clipboardCellsWorkbook(clipboard), context.budget.maxOutputBytes, check, yieldWorker) : undefined
    const sourceSnapshot = sourceCandidate ? await encodeFormulaWorkbook(sourceCandidate, context.budget.maxOutputBytes, check, yieldWorker) : undefined
    const sourceGrowth = sourceSnapshot ? Math.max(0, sourceSnapshot.values.length - task.cutSource!.values.length) : 0
    if (sourceGrowth + Math.max(0, snapshot.values.length - task.params.sourceCells) > task.params.maxNewCells) {
      throw new ComputeError('COMPUTE_MEMORY_LIMIT', '范围双候选物化单元格超过预计内存预算')
    }
    const detailsBytes = new TextEncoder().encode(JSON.stringify(details))
    const output: SheetRangeOutput = { kind: 'sheetRange', snapshot, ...(clipboardSnapshot ? { clipboard: clipboardSnapshot } : {}),
      ...(sourceSnapshot ? { cutSource: sourceSnapshot } : {}),
      detailsBytes, kernelCount, visitedCells, envelopeJsonConversions: 3 + (task.clipboard ? 2 : 0) + (clipboard ? 1 : 0) + (task.comparison ? 1 : 0)
        + (task.cutSource ? 2 : 0)
        + (task.formatPainterSource ? task.formatPainterSource.styleCount + 1 : 0) + metadataJsonConversions }
    const views = sheetRangeOutputViews(output)
    if (views.reduce((bytes, view) => bytes + view.byteLength, 0) > context.budget.maxOutputBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '范围候选和剪贴板输出超过任务预算')
    check(); progress(1)
    return { output, boundary, buffers: views.map(view => view.buffer as ArrayBuffer) }
  })
}
