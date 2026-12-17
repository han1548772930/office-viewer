import { SheetCopyTypes, SheetPasteModes, isSheetCopyType, isSheetPasteMode } from '../domain/sheet-clipboard-modes.ts'
import { isSheetDataValidationType } from '../domain/sheet-validation-types.ts'
import { ComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'
import { isCompleteArrayBufferView } from '../platform/wasm/task-protocol.ts'
import { validateFormulaSnapshot } from './formula-workbook-codec.ts'
import { assertSheetCommandRanges } from '../features/sheet-workbench/sheet-range-command.ts'
import type { CellRange } from '../domain/model.ts'
import { normalizeSheetBorderColor, normalizeSheetBorderPreset, normalizeSheetBorderStyle } from '../features/sheet-workbench/sheet-cell-border.ts'
import { sheetRangeTaskViews, sheetRangeOutputViews, type SheetRangeTask, type SheetRangeOutput, type SheetRangeRequest, type SheetRangeDetails } from './sheet-range-protocol.ts'
import { validateSheetNumberFormatCells } from './sheet-number-format-cells-codec.ts'
import { validateSheetFormatPainterSourceBytes } from './sheet-format-painter-source-codec.ts'

const fillTypes = ['COPY', 'SERIES', 'ONLY_FORMAT', 'NO_FORMAT']
function identity(value: unknown): value is string { return typeof value === 'string' && !!value.trim() && value.length <= 4096 }
function fields(value: Record<string, unknown>, allowed: readonly string[]): void {
  if (Object.keys(value).some(key => !allowed.includes(key))) throw new ComputeError('COMPUTE_INVALID_INPUT', '范围任务包含未知控制字段')
}
function ranges(value: unknown): asserts value is CellRange[] {
  if (!Array.isArray(value) || value.some(range => !isRecord(range)
    || ['startRow', 'endRow', 'startCol', 'endCol'].some(key => !Number.isSafeInteger(range[key])))) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '范围任务的行列坐标无效')
  }
  for (const range of value) fields(range, ['startRow', 'endRow', 'startCol', 'endCol'])
  assertSheetCommandRanges(value)
}
function location(value: unknown): void {
  if (!isRecord(value) || !identity(value.unitId) || !identity(value.sheetId)) throw new ComputeError('COMPUTE_INVALID_INPUT', '范围目标标识无效')
  fields(value, ['unitId', 'sheetId', 'range']); ranges([value.range])
}
function issues(value: unknown): void {
  if (!Array.isArray(value) || value.some(issue => !isRecord(issue) || !Number.isSafeInteger(issue.row) || Number(issue.row) < 0 || Number(issue.row) > 1_048_575
    || !Number.isSafeInteger(issue.column) || Number(issue.column) < 0 || Number(issue.column) > 16_383 || !identity(issue.ruleId)
    || !isSheetDataValidationType(issue.type)
    || !['stop', 'warning', 'information'].includes(String(issue.severity)) || typeof issue.title !== 'string' || typeof issue.message !== 'string')) {
    throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '范围验证结果无效')
  }
}
function rangeMap(value: unknown): void {
  if (!isRecord(value) || Object.keys(value).some(key => !identity(key))) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '范围改动清单无效')
  for (const entries of Object.values(value)) ranges(entries)
}
function formatAction(operation: string, value: unknown): void {
  if (!isRecord(value) || typeof value.kind !== 'string') throw new ComputeError('COMPUTE_INVALID_INPUT', '格式计算动作无效')
  const invalid = () => { throw new ComputeError('COMPUTE_INVALID_INPUT', '格式计算参数无效') }
  if (operation === 'font') {
    fields(value, value.kind === 'mark' || value.kind === 'color' ? ['kind', 'field', 'value'] : value.kind === 'size-step' ? ['kind', 'direction'] : ['kind', 'value'])
    if (value.kind === 'mark') {
      if (!['bold', 'italic', 'underline', 'strike'].includes(String(value.field)) || value.value !== undefined && value.value !== null && typeof value.value !== 'boolean') invalid()
    } else if (value.kind === 'color') {
      if (!['color', 'background'].includes(String(value.field)) || value.value !== null && (typeof value.value !== 'string' || !value.value)) invalid()
    } else if (value.kind === 'family') {
      if (value.value !== null && (typeof value.value !== 'string' || !value.value.trim())) invalid()
    } else if (value.kind === 'size') {
      if (value.value !== null && (typeof value.value !== 'number' || !Number.isFinite(value.value) || value.value <= 0)) invalid()
    } else if (value.kind === 'size-step') { if (value.direction !== -1 && value.direction !== 1) invalid() }
    else if (value.kind === 'script') { if (value.value !== null && !['baseline', 'subscript', 'superscript'].includes(String(value.value))) invalid() }
    else if (value.kind === 'script-toggle') { if (!['subscript', 'superscript'].includes(String(value.value))) invalid() }
    else invalid()
  } else if (operation === 'layout') {
    fields(value, value.kind === 'toggle-wrap' ? ['kind'] : ['kind', 'value'])
    if (value.kind === 'horizontal') { if (!['general', 'left', 'center', 'right', 'justify'].includes(String(value.value))) invalid() }
    else if (value.kind === 'vertical') { if (!['top', 'middle', 'bottom'].includes(String(value.value))) invalid() }
    else if (value.kind === 'wrap') { if (!['overflow', 'clip', 'wrap'].includes(String(value.value))) invalid() }
    else if (value.kind === 'protection') { if (!isRecord(value.value) || !Object.keys(value.value).length || Object.entries(value.value).some(([key, flag]) => !['locked', 'hidden'].includes(key) || typeof flag !== 'boolean')) invalid() }
    else if (value.kind === 'shrink') { if (value.value !== undefined && typeof value.value !== 'boolean') invalid() }
    else if (value.kind === 'rotation') { if (value.value !== 'v' && (typeof value.value !== 'number' || !Number.isFinite(value.value) || value.value < -90 || value.value > 90)) invalid() }
    else if (value.kind !== 'toggle-wrap') invalid()
  } else {
    fields(value, value.kind === 'set' ? ['kind', 'pattern'] : value.kind === 'decimals' ? ['kind', 'delta'] : ['kind'])
    if (value.kind === 'set') { if (value.pattern !== null && typeof value.pattern !== 'string') invalid() }
    else if (value.kind === 'decimals') { if (value.delta !== -1 && value.delta !== 1) invalid() }
    else if (!['currency', 'percent', 'cells'].includes(value.kind)) invalid()
  }
}

export function estimateSheetRangeMemory(task: SheetRangeTask) {
  const inputBytes = sheetRangeTaskViews(task).reduce((bytes, view) => bytes + view.byteLength, 0)
  const textCells = task.params.request.operation === 'paste' && task.params.request.textSize ? task.params.request.textSize.rows * task.params.request.textSize.columns : 0
  const objects = (task.params.sourceCells * 2 + (task.cutSource?.values.length ?? 0) * 3 + task.params.maxNewCells + (task.comparison?.values.length ?? 0) + (task.clipboard?.values.length ?? 0) + textCells) * 768
  const textAllowance = task.params.request.operation === 'copy' ? task.params.visitedCells * 32 : 0
  const sparseFormats = (task.numberFormatCells?.rows.length ?? 0) * 128
  const painterSource = (task.formatPainterSource?.rows.length ?? 0) * 128
  return { inputBytes, estimatedPeakBytes: inputBytes * 3 + objects + sparseFormats + painterSource + textAllowance + 32 * 1024 * 1024 }
}
export function validateSheetRangeTask(value: unknown): asserts value is SheetRangeTask {
  if (!isRecord(value) || value.kind !== 'sheetRange' || !isRecord(value.params)) throw new ComputeError('COMPUTE_INVALID_INPUT', '范围计算任务无效')
  fields(value, ['kind', 'snapshot', 'comparison', 'cutSource', 'clipboard', 'clipboardControl', 'clipboardText', 'numberFormatCells', 'formatPainterSource', 'params'])
  validateFormulaSnapshot(value.snapshot)
  if (value.comparison !== undefined) validateFormulaSnapshot(value.comparison)
  if (value.cutSource !== undefined) validateFormulaSnapshot(value.cutSource)
  if (value.clipboard !== undefined) validateFormulaSnapshot(value.clipboard)
  if (value.clipboardControl !== undefined && !(value.clipboardControl instanceof Uint8Array)) throw new ComputeError('COMPUTE_INVALID_INPUT', '剪贴板控制必须使用 UTF-8 字节块')
  if (value.clipboardText !== undefined && !(value.clipboardText instanceof Uint8Array)) throw new ComputeError('COMPUTE_INVALID_INPUT', '外部 TSV 必须使用 UTF-8 字节块')
  if (value.numberFormatCells !== undefined) validateSheetNumberFormatCells(value.numberFormatCells)
  if (value.formatPainterSource !== undefined) validateSheetFormatPainterSourceBytes(value.formatPainterSource)
  const params = value.params
  fields(params, ['sourceCells', 'maxNewCells', 'visitedCells', 'userId', 'region', 'nowMs', 'randomSeed', 'request'])
  for (const key of ['sourceCells', 'maxNewCells', 'visitedCells']) if (!Number.isSafeInteger(params[key]) || Number(params[key]) < 0 || Number(params[key]) > 0xffff_ffff) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '范围计算规模或单元格预算无效')
  }
  if (params.sourceCells !== value.snapshot.values.length || typeof params.userId !== 'string' || !params.userId.trim() || params.userId.length > 4096
    || params.region !== undefined && (typeof params.region !== 'string' || params.region.length > 128)
    || !Number.isSafeInteger(params.randomSeed) || Number(params.randomSeed) < 0 || Number(params.randomSeed) > 0xffff_ffff
    || typeof params.nowMs !== 'number' || !Number.isFinite(new Date(params.nowMs).getTime())
    || !isRecord(params.request) || !['fill', 'border', 'font', 'layout', 'numberFormat', 'textToNumber', 'formatPainter', 'copy', 'paste', 'crossCut'].includes(String(params.request.operation))) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '范围计算上下文或操作无效')
  }
  const request = params.request
  if (request.operation === 'fill') fields(request, ['operation', 'sheetId', 'source', 'selection', 'applyType', 'allowClear'])
  else if (request.operation === 'border') fields(request, ['operation', 'sheetId', 'ranges', 'action'])
  else if (request.operation === 'font' || request.operation === 'layout') fields(request, ['operation', 'sheetId', 'ranges', 'action', 'primary'])
  else if (request.operation === 'numberFormat') fields(request, ['operation', 'sheetId', 'ranges', 'action'])
  else if (request.operation === 'textToNumber') fields(request, ['operation', 'sheetId', 'ranges'])
  else if (request.operation === 'formatPainter') fields(request, ['operation', 'sheetId', 'ranges', 'mergeConfirmed'])
  else if (request.operation === 'copy') fields(request, ['operation', 'target', 'id', 'copyType', 'formulaOnly', 'historyGeneration', 'serializationOnly'])
  else if (request.operation === 'crossCut') fields(request, ['operation', 'target', 'sourceUnitId', 'sourceRevision', 'sourceHistoryGeneration'])
  else fields(request, ['operation', 'target', 'mode', 'sourceHistoryGeneration', 'validateRestoration', 'textSize', 'linkSourceName'])
  const hasText = request.operation === 'paste' && request.textSize !== undefined
  if (hasText) {
    const size = request.textSize
    if (!isRecord(size) || !Number.isSafeInteger(size.rows) || Number(size.rows) < 1 || Number(size.rows) > 1_048_576
      || !Number.isSafeInteger(size.columns) || Number(size.columns) < 1 || Number(size.columns) > 16_384
      || Number(size.rows) * Number(size.columns) > Number(params.maxNewCells)) throw new ComputeError('COMPUTE_INVALID_INPUT', '外部 TSV 的几何或候选预算无效')
    fields(size, ['rows', 'columns'])
  }
  const needsClipboard = request.operation === 'crossCut' || request.operation === 'paste' && !hasText || request.operation === 'copy' && request.serializationOnly === true
  const needsNumberFormats = request.operation === 'numberFormat' && isRecord(request.action) && request.action.kind === 'cells'
  if ((request.operation === 'formatPainter') !== (value.formatPainterSource !== undefined)) throw new ComputeError('COMPUTE_INVALID_INPUT', '格式刷必须带独立的 typed 源样式快照')
  if (needsClipboard !== (value.clipboard !== undefined) || needsClipboard !== (value.clipboardControl !== undefined)
    || (request.operation === 'crossCut') !== (value.cutSource !== undefined)
    || needsNumberFormats !== (value.numberFormatCells !== undefined)
    || hasText !== (value.clipboardText !== undefined)
    || (request.operation !== 'paste' && value.comparison !== undefined)
    || request.operation === 'paste' && (request.validateRestoration === true) !== (value.comparison !== undefined)) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '范围操作的源快照或恢复基线不一致')
  }
  if (request.operation === 'fill' || request.operation === 'border' || request.operation === 'font' || request.operation === 'layout' || request.operation === 'numberFormat' || request.operation === 'textToNumber' || request.operation === 'formatPainter') {
    if (!identity(request.sheetId)) throw new ComputeError('COMPUTE_INVALID_INPUT', '范围计算工作表标识无效')
    if (request.operation === 'fill') {
      ranges([request.source, request.selection])
      if (request.applyType !== undefined && !fillTypes.includes(String(request.applyType))
        || request.allowClear !== undefined && typeof request.allowClear !== 'boolean') throw new ComputeError('COMPUTE_INVALID_INPUT', '填充类型无效')
    } else if (request.operation === 'border') {
      if (!Array.isArray(request.ranges) || !isRecord(request.action) || !isRecord(request.action.state)
        || typeof request.action.apply !== 'boolean' || typeof request.action.state.active !== 'boolean') throw new ComputeError('COMPUTE_INVALID_INPUT', '边框计算选区或动作无效')
      fields(request.action, ['state', 'apply']); fields(request.action.state, ['type', 'style', 'color', 'active'])
      normalizeSheetBorderPreset(request.action.state.type); normalizeSheetBorderStyle(request.action.state.style); normalizeSheetBorderColor(request.action.state.color)
      ranges(request.ranges)
    } else if (request.operation === 'textToNumber') {
      ranges(request.ranges)
      if (params.maxNewCells !== 0) throw new ComputeError('COMPUTE_INVALID_INPUT', '文本转换不得物化空白单元格')
    } else if (request.operation === 'formatPainter') {
      ranges(request.ranges)
      if (request.mergeConfirmed !== undefined && typeof request.mergeConfirmed !== 'boolean') throw new ComputeError('COMPUTE_INVALID_INPUT', '格式刷合并确认必须是布尔值')
    } else {
      ranges(request.ranges); formatAction(request.operation, request.action)
      if (needsNumberFormats && ((request.ranges as CellRange[]).length || (value.numberFormatCells as SheetRangeTask['numberFormatCells'])!.rows.length > Number(params.maxNewCells))) {
        throw new ComputeError('COMPUTE_INVALID_INPUT', '逐格数字格式的范围或物化预算无效')
      }
      if (request.primary !== undefined) {
        if (!isRecord(request.primary)) throw new ComputeError('COMPUTE_INVALID_INPUT', '格式计算的主单元格无效')
        fields(request.primary, ['row', 'col']); ranges([{ startRow: request.primary.row, endRow: request.primary.row, startCol: request.primary.col, endCol: request.primary.col }])
      }
    }
  } else {
    location(request.target)
    if (request.operation === 'crossCut' && (!identity(request.sourceUnitId) || request.sourceUnitId === (request.target as Record<string, unknown>).unitId
      || !Number.isSafeInteger(request.sourceRevision) || Number(request.sourceRevision) < 0
      || !Number.isSafeInteger(request.sourceHistoryGeneration) || Number(request.sourceHistoryGeneration) < 1)) {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '跨簿剪切的源身份或历史版本无效')
    }
    if (request.operation === 'copy' && (!identity(request.id) || !isSheetCopyType(request.copyType)
      || typeof request.formulaOnly !== 'boolean' || !Number.isSafeInteger(request.historyGeneration) || Number(request.historyGeneration) < 1
      || request.serializationOnly !== undefined && typeof request.serializationOnly !== 'boolean')) {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '复制控制无效')
    }
    if (request.operation === 'paste' && ((!hasText && (!value.clipboard || !value.clipboardControl))
      || !isSheetPasteMode(request.mode)
      || request.linkSourceName !== undefined && (request.mode !== SheetPasteModes.Link || typeof request.linkSourceName !== 'string' || request.linkSourceName.length > 255 || !request.linkSourceName.trim())
      || !Number.isSafeInteger(request.sourceHistoryGeneration) || Number(request.sourceHistoryGeneration) < 1
      || request.validateRestoration !== undefined && typeof request.validateRestoration !== 'boolean')) {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '粘贴控制或源快照无效')
    }
  }
  const views = sheetRangeTaskViews(value as unknown as SheetRangeTask)
  if (new Set(views.map(view => view.buffer)).size !== views.length) throw new ComputeError('COMPUTE_INVALID_INPUT', '范围计算缓冲区不能别名')
  for (const view of views) {
    if (!(view.buffer instanceof ArrayBuffer) || view.byteOffset !== 0 || view.byteLength !== view.buffer.byteLength) throw new ComputeError('COMPUTE_INVALID_INPUT', '范围计算 TypedArray 必须独占完整缓冲区')
  }
}
export function readSheetRangeDetails(bytes: Uint8Array, request: SheetRangeRequest): SheetRangeDetails {
  try {
    const value: unknown = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes))
    if (!isRecord(value) || value.operation !== request.operation || !isRecord(value[request.operation])) throw new Error('operation')
    fields(value, ['operation', request.operation])
    const details = value[request.operation] as Record<string, unknown>
    fields(details, request.operation === 'fill' ? ['result', 'target'] : request.operation === 'border' ? ['changed', 'ranges', 'affectedRanges']
      : request.operation === 'formatPainter' ? ['result', 'permissionRanges']
      : request.operation === 'font' || request.operation === 'layout' || request.operation === 'numberFormat' || request.operation === 'textToNumber' ? ['changed']
      : request.operation === 'crossCut' ? ['result', 'sourceRanges', 'targetRanges', 'sourceUnitId', 'sourceRevision', 'sourceHistoryGeneration']
      : request.operation === 'copy' ? ['envelope', 'plain', 'html'] : ['result', 'affectedRanges', 'valueRanges', 'columnWidthRanges', 'originalSheetIds', 'metadataChanged', 'resourcesChanged', 'stylesChanged', 'envelope'])
    if (request.operation === 'crossCut') {
      const result = details.result
      if (!isRecord(result) || typeof result.accepted !== 'boolean' || typeof result.changed !== 'boolean' || result.changed && !result.accepted
        || details.sourceUnitId !== request.sourceUnitId || details.sourceRevision !== request.sourceRevision
        || details.sourceHistoryGeneration !== request.sourceHistoryGeneration) throw new Error('cross cut')
      fields(result, ['accepted', 'changed', 'ranges', 'issues', 'reason'])
      ranges(result.ranges); issues(result.issues); rangeMap(details.sourceRanges); rangeMap(details.targetRanges)
    } else if (request.operation === 'formatPainter') {
      const result = details.result
      if (!isRecord(result) || ['applied', 'changed', 'contentChanged', 'requiresConfirmation'].some(key => typeof result[key] !== 'boolean')
        || !Number.isSafeInteger(result.discardedContentCount) || Number(result.discardedContentCount) < 0
        || result.requiresConfirmation && (result.applied || result.changed || result.contentChanged)
        || result.changed && !result.applied || result.contentChanged && !result.changed) throw new Error('painter')
      fields(result, ['applied', 'changed', 'contentChanged', 'requiresConfirmation', 'discardedContentCount', 'ranges', 'added', 'removed'])
      ranges(result.ranges); ranges(result.added); ranges(result.removed); ranges(details.permissionRanges)
    } else if (request.operation === 'fill' || request.operation === 'paste') {
      if (!isRecord(details.result) || typeof details.result.accepted !== 'boolean' || typeof details.result.changed !== 'boolean') throw new Error('result')
      const result = details.result
      ranges(result.ranges); issues(result.issues)
      if (request.operation === 'fill') {
        if (!fillTypes.includes(String(result.applyType)) || typeof result.supportsSeries !== 'boolean') throw new Error('fill')
        if (result.selection !== undefined) ranges([result.selection])
        if (details.target !== undefined) {
          if (!isRecord(details.target) || typeof details.target.clear !== 'boolean' || !['up', 'down', 'left', 'right'].includes(String(details.target.direction))) throw new Error('target')
          ranges([details.target.selection, details.target.destination])
        }
      } else {
        for (const key of ['affectedRanges', 'valueRanges', 'columnWidthRanges']) rangeMap(details[key])
        if (!Array.isArray(details.originalSheetIds) || details.originalSheetIds.some(id => !identity(id)) || new Set(details.originalSheetIds).size !== details.originalSheetIds.length
          || ['metadataChanged', 'resourcesChanged', 'stylesChanged'].some(key => typeof details[key] !== 'boolean')) throw new Error('paste')
        if (request.textSize) {
          const envelope = details.envelope
          if (!isRecord(envelope) || envelope.version !== 1 || !identity(envelope.id) || envelope.copyType !== SheetCopyTypes.Copy || envelope.formulaOnly !== false
            || envelope.externalFormat !== 'text' || !Array.isArray(envelope.rows) || envelope.rows.length !== request.textSize.rows
            || !Array.isArray(envelope.columns) || envelope.columns.length !== request.textSize.columns
            || envelope.rows.some((entry, index) => entry !== index) || envelope.columns.some((entry, index) => entry !== index)) throw new Error('text')
          ranges(envelope.merges)
          if (!Array.isArray(envelope.columnWidths) || envelope.columnWidths.length !== envelope.columns.length
            || envelope.columnWidths.some(width => typeof width !== 'number' || !Number.isFinite(width) || width < 0)
            || envelope.source !== undefined || (envelope.merges as CellRange[]).some(range => range.endRow >= (envelope.rows as unknown[]).length
              || range.endCol >= (envelope.columns as unknown[]).length)) throw new Error('text geometry')
        } else if (details.envelope !== undefined) throw new Error('unexpected text envelope')
      }
    } else if (request.operation === 'font' || request.operation === 'layout' || request.operation === 'numberFormat' || request.operation === 'textToNumber') {
      if (typeof details.changed !== 'boolean') throw new Error('format')
    } else if (request.operation === 'border') {
      if (typeof details.changed !== 'boolean') throw new Error('border')
      ranges(details.ranges); ranges(details.affectedRanges)
    } else {
      const envelope = details.envelope
      if (!isRecord(envelope) || envelope.version !== 1 || envelope.id !== request.id || envelope.copyType !== request.copyType
        || envelope.formulaOnly !== request.formulaOnly || typeof details.plain !== 'string' || typeof details.html !== 'string'
        || !Array.isArray(envelope.rows) || !envelope.rows.length || !Array.isArray(envelope.columns) || !envelope.columns.length) throw new Error('copy')
      for (const [axis, limit] of [[envelope.rows, 1_048_575], [envelope.columns, 16_383]] as const) {
        if (axis.some((entry, index) => !Number.isSafeInteger(entry) || entry < 0 || entry > limit || index > 0 && entry <= axis[index - 1])) throw new Error('axis')
      }
      ranges(envelope.merges)
      if (!Array.isArray(envelope.columnWidths) || envelope.columnWidths.length !== envelope.columns.length
        || envelope.columnWidths.some(width => typeof width !== 'number' || !Number.isFinite(width) || width < 0)
        || !isRecord(envelope.source) || envelope.source.unitId !== request.target.unitId || envelope.source.sheetId !== request.target.sheetId) throw new Error('source')
      ranges([envelope.source.range])
      if (!identity(envelope.source.sheetName) || typeof envelope.source.fingerprint !== 'string' || !envelope.source.fingerprint
        || envelope.source.historyGeneration !== request.historyGeneration
        || (envelope.merges as CellRange[]).some(range => range.endRow >= (envelope.rows as unknown[]).length || range.endCol >= (envelope.columns as unknown[]).length)) throw new Error('copy geometry')
    }
    return value as unknown as SheetRangeDetails
  } catch (error) { throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '范围结果控制、选区或操作契约无效', String(error)) }
}
export function readSheetRangeOutput(value: unknown, task: SheetRangeTask): SheetRangeOutput | null {
  if (!isRecord(value) || value.kind !== 'sheetRange' || !(value.detailsBytes instanceof Uint8Array)
    || !Number.isSafeInteger(value.kernelCount) || Number(value.kernelCount) < 0
    || !Number.isSafeInteger(value.visitedCells) || Number(value.visitedCells) < 0
    || !Number.isSafeInteger(value.envelopeJsonConversions) || value.envelopeJsonConversions !== 3 + (task.clipboard ? 2 : 0)
      + (task.params.request.operation === 'copy' || task.params.request.operation === 'paste' && task.params.request.textSize ? 1 : 0) + (task.comparison ? 1 : 0)
      + (task.cutSource ? 2 : 0)
      + (task.formatPainterSource ? task.formatPainterSource.styleCount + 1 : 0)) return null
  try {
    validateFormulaSnapshot(value.snapshot)
    if (value.clipboard !== undefined) validateFormulaSnapshot(value.clipboard)
    if (value.cutSource !== undefined) validateFormulaSnapshot(value.cutSource)
  } catch { return null }
  if ((task.params.request.operation === 'crossCut') !== (value.cutSource !== undefined) || value.cutSource && !task.cutSource) return null
  const sourceGrowth = value.cutSource ? Math.max(0, (value.cutSource as SheetRangeTask['snapshot']).values.length - task.cutSource!.values.length) : 0
  if (sourceGrowth + Math.max(0, value.snapshot.values.length - task.params.sourceCells) > task.params.maxNewCells) return null
  if (value.snapshot.values.length > task.params.sourceCells + task.params.maxNewCells) return null
  if ((task.params.request.operation === 'copy' || task.params.request.operation === 'paste' && !!task.params.request.textSize) !== (value.clipboard !== undefined)) return null
  try {
    const details = readSheetRangeDetails(value.detailsBytes, task.params.request), envelope = details.copy?.envelope ?? details.paste?.envelope
    if (envelope && (!value.clipboard || (value.clipboard as SheetRangeTask['snapshot']).values.length > envelope.rows.length * envelope.columns.length)) return null
  } catch { return null }
  const views = sheetRangeOutputViews(value as unknown as SheetRangeOutput)
  if (new Set(views.map(view => view.buffer)).size !== views.length || views.some(view => !isCompleteArrayBufferView(view))) return null
  return value as unknown as SheetRangeOutput
}
