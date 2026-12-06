import { officePasswordMemory, validateOfficePasswordTask } from './office-password-protocol.ts'
import { ComputeError } from './errors.ts'
import { COMPUTE_LIMITS, isRecord } from './protocol.ts'
import type { ComputeTask } from './protocol.ts'
import { estimateChartTaskMemory, validateChartTask } from './chart-tasks.ts'
import { estimateSlicerMembersMemory, validateSlicerMembersTask } from './slicer-member-tasks.ts'
import { estimateCheckboxCellsMemory, validateCheckboxCellsTask } from './checkbox-cell-tasks.ts'
import { estimateValidationListQueryMemory, validateValidationListQueryTask } from './validation-list-query-tasks.ts'
import { estimateFormulaNumericMemory, validateFormulaNumericTask } from './formula-numeric-tasks.ts'
import { estimateFormulaRecalculationMemory, validateFormulaRecalculationTask } from './formula-recalculation-tasks.ts'
import { formulaWorkbookViews } from './formula-workbook-protocol.ts'
import { cloneFormulaSnapshot } from './formula-workbook-codec.ts'
import { estimateDocumentBidiMemory, estimateDocumentShapingMemory, validateDocumentBidiTask, validateDocumentShapingTask } from './document-text-tasks.ts'
import { estimateFormulaBatchMemory, validateFormulaBatchTask } from './formula-batch-tasks.ts'
import { formulaValueBufferViews } from './formula-value-buffer.ts'
import { sheetRangeTaskViews } from './sheet-range-protocol.ts'
import { pivotTaskViews } from './pivot-protocol.ts'
import { estimatePivotMemory, validatePivotTask } from './pivot-tasks.ts'
import { estimateSheetRangeMemory, validateSheetRangeTask } from './sheet-range-tasks.ts'
import { estimateDrawingMLEffectMemory, validateDrawingMLEffectTask } from './drawingml-effect-tasks'
import { estimateSparklineSamplesMemory, validateSparklineSamplesTask } from './sparkline-samples-tasks'
import { sparklineSamplesTaskViews } from './sparkline-samples-protocol'
import { textToColumnsMemory, validateTextToColumnsTask } from './text-to-columns-protocol.ts'
import { removeDuplicatesMemory, validateRemoveDuplicatesTask } from './remove-duplicates-protocol.ts'
import { goalSeekMemory, validateGoalSeekTask } from './goal-seek-protocol.ts'
import { solverMemory, validateSolverTask } from './solver-protocol.ts'
import { isCompleteArrayBufferView, isLiveArrayBufferView } from '../platform/wasm/task-protocol.ts'

export function taskViews(task: ComputeTask): Array<Float64Array | Uint8Array | Uint16Array | Uint32Array> {
  if (task.kind === 'officePassword') return [task.input]
  if (task.kind === 'goalSeek' || task.kind === 'solver') return formulaWorkbookViews(task.snapshot)
  if (task.kind === 'removeDuplicates') return [task.keys]
  if (task.kind === 'textToColumns') return [task.text, task.offsets]
  if (task.kind === 'sparklineSamples') return sparklineSamplesTaskViews(task)
  if (task.kind === 'drawingmlEffects') return [task.layers]
  if (task.kind === 'pivotReport') return pivotTaskViews(task)
  if (task.kind === 'sheetRange') return sheetRangeTaskViews(task)
  if (task.kind === 'formulaBatch') return [...formulaWorkbookViews(task.snapshot), ...formulaValueBufferViews(task.formulas), task.positions]
  if (task.kind === 'documentBidi') return [task.text, task.paragraphs, task.directions]
  if (task.kind === 'documentShaping') return [task.text, task.segments, task.fontBytes]
  if (task.kind === 'formulaRecalculation') return [...formulaWorkbookViews(task.snapshot), ...(task.previous ? formulaWorkbookViews(task.previous) : [])]
  if (task.kind === 'formulaNumeric') return [task.left, task.right]
  if (task.kind === 'validationListQuery') return [task.offsets, task.textBytes, task.queryBytes]
  if (task.kind === 'checkboxCells') return [task.ranges, task.merges, task.positions, task.actions]
  if (task.kind === 'slicerMembers') return [task.values, task.states, task.textIds, task.availability, task.textOffsets, task.textBytes, task.textRanks]
  if (task.kind === 'chartStatistics') return [task.values, task.states, task.categoryIds]
  if (task.kind === 'sort') return [task.values, task.states, task.directions]
  if (task.kind === 'filter') return [task.values, task.states, task.operators, task.lower, task.upper]
  return [task.values, task.states]
}

export function estimateTaskMemory(task: ComputeTask): { inputBytes: number; estimatedPeakBytes: number } {
  if (task.kind === 'officePassword') return officePasswordMemory(task.params)
  if (task.kind === 'solver') return solverMemory(task)
  if (task.kind === 'goalSeek') return goalSeekMemory(task)
  if (task.kind === 'removeDuplicates') return removeDuplicatesMemory(task.params)
  if (task.kind === 'textToColumns') return textToColumnsMemory(task.params)
  if (task.kind === 'sparklineSamples') return estimateSparklineSamplesMemory(task.params)
  if (task.kind === 'drawingmlEffects') return estimateDrawingMLEffectMemory(task.params)
  if (task.kind === 'pivotReport') return estimatePivotMemory(task)
  if (task.kind === 'sheetRange') return estimateSheetRangeMemory(task)
  if (task.kind === 'formulaBatch') return estimateFormulaBatchMemory(task)
  if (task.kind === 'documentBidi') return estimateDocumentBidiMemory(task.params)
  if (task.kind === 'documentShaping') return estimateDocumentShapingMemory(task.params)
  if (task.kind === 'formulaRecalculation') return estimateFormulaRecalculationMemory(task)
  if (task.kind === 'formulaNumeric') return estimateFormulaNumericMemory(task.params)
  if (task.kind === 'validationListQuery') {
    const { inputBytes, estimatedPeakBytes } = estimateValidationListQueryMemory(task.params)
    return { inputBytes, estimatedPeakBytes }
  }
  if (task.kind === 'checkboxCells') {
    const { inputBytes, estimatedPeakBytes } = estimateCheckboxCellsMemory(task.params)
    return { inputBytes, estimatedPeakBytes }
  }
  if (task.kind === 'slicerMembers') {
    const { inputBytes, estimatedPeakBytes } = estimateSlicerMembersMemory(task.params)
    return { inputBytes, estimatedPeakBytes }
  }
  if (task.kind === 'chartStatistics') {
    const { inputBytes, estimatedPeakBytes } = estimateChartTaskMemory(task.params)
    return { inputBytes, estimatedPeakBytes }
  }
  const inputBytes = taskViews(task).reduce((sum, view) => sum + view.byteLength, 0)
  // JS input + linear-memory input copy + merge/filter index buffers + a returned
  // JS index array, with a fixed allowance for module/runtime and binding copies.
  const indexBytes = task.kind === 'aggregate' ? 0 : task.rowCount * (task.kind === 'sort' ? 12 : 8)
  const wasmInput = inputBytes
  return { inputBytes, estimatedPeakBytes: inputBytes + wasmInput + indexBytes + 8 * 1024 * 1024 }
}

export function validateTask(task: unknown, memoryBudgetBytes: number = COMPUTE_LIMITS.defaultMemoryBudget): asserts task is ComputeTask {
  validateTaskShape(task, memoryBudgetBytes)
  for (const view of taskViews(task)) {
    if (!isLiveArrayBufferView(view)) throw new ComputeError('COMPUTE_INVALID_INPUT', '计算输入缓冲区已转移、共享或超出范围。')
  }
}
function validateTaskShape(task: unknown, memoryBudgetBytes: number): asserts task is ComputeTask {
  if (isRecord(task) && task.kind === 'officePassword') {
    validateOfficePasswordTask(task)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes < 65536 || memoryBudgetBytes > 0xffff_ffff) throw new ComputeError('COMPUTE_MEMORY_LIMIT', 'Office 密码计算预算不足。')
    return
  }
  if (isRecord(task) && task.kind === 'solver') {
    validateSolverTask(task)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes < 1 || memoryBudgetBytes > 0xffff_ffff
      || solverMemory(task).estimatedPeakBytes > memoryBudgetBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '规划求解预计内存超过配置预算。')
    return
  }
  if (isRecord(task) && task.kind === 'goalSeek') {
    validateGoalSeekTask(task)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes < 1 || memoryBudgetBytes > 0xffff_ffff
      || goalSeekMemory(task).estimatedPeakBytes > memoryBudgetBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '单变量求解预计内存超过配置预算。')
    return
  }
  if (isRecord(task) && task.kind === 'removeDuplicates') {
    validateRemoveDuplicatesTask(task)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes < 1 || memoryBudgetBytes > 0xffff_ffff
      || removeDuplicatesMemory(task.params).estimatedPeakBytes > memoryBudgetBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '删除重复项预计内存超过配置预算。')
    return
  }
  if (isRecord(task) && task.kind === 'textToColumns') {
    validateTextToColumnsTask(task)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes < 1 || memoryBudgetBytes > 0xffff_ffff
      || textToColumnsMemory(task.params).estimatedPeakBytes > memoryBudgetBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '文本分列预计内存超过配置预算。')
    return
  }
  if (isRecord(task) && task.kind === 'sparklineSamples') {
    validateSparklineSamplesTask(task)
    const memory = estimateSparklineSamplesMemory(task.params)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes < 1 || memoryBudgetBytes > 0xffff_ffff
      || !Number.isSafeInteger(memory.estimatedPeakBytes) || memory.estimatedPeakBytes > memoryBudgetBytes) {
      throw new ComputeError('COMPUTE_MEMORY_LIMIT', '迷你图计算预计内存超过配置预算。')
    }
    return
  }
  if (isRecord(task) && task.kind === 'drawingmlEffects') {
    validateDrawingMLEffectTask(task)
    const memory = estimateDrawingMLEffectMemory(task.params)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes < 1 || memoryBudgetBytes > 0xffff_ffff
      || !Number.isSafeInteger(memory.estimatedPeakBytes) || memory.estimatedPeakBytes > memoryBudgetBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', 'DrawingML 效果工作内存超过配置预算。')
    return
  }
  if (isRecord(task) && task.kind === 'pivotReport') {
    validatePivotTask(task)
    const memory = estimatePivotMemory(task)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes < 1 || memoryBudgetBytes > 0xffff_ffff
      || !Number.isSafeInteger(memory.estimatedPeakBytes) || memory.estimatedPeakBytes > memoryBudgetBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '透视计算预计内存超过配置预算')
    return
  }
  if (isRecord(task) && task.kind === 'sheetRange') {
    validateSheetRangeTask(task)
    const memory = estimateSheetRangeMemory(task)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes <= 0 || memoryBudgetBytes > 0xffff_ffff
      || !Number.isSafeInteger(memory.estimatedPeakBytes) || memory.estimatedPeakBytes > memoryBudgetBytes) {
      throw new ComputeError('COMPUTE_MEMORY_LIMIT', '范围计算预计内存超过配置预算')
    }
    return
  }
  if (isRecord(task) && task.kind === 'formulaBatch') {
    validateFormulaBatchTask(task)
    const memory = estimateFormulaBatchMemory(task)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes <= 0 || memoryBudgetBytes > 0xffff_ffff
      || !Number.isSafeInteger(memory.estimatedPeakBytes) || memory.estimatedPeakBytes > memoryBudgetBytes) {
      throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式字符串批次预计内存超过配置预算')
    }
    return
  }
  if (isRecord(task) && (task.kind === 'documentBidi' || task.kind === 'documentShaping')) {
    if (task.kind === 'documentBidi') validateDocumentBidiTask(task)
    else validateDocumentShapingTask(task)
    const memory = estimateTaskMemory(task)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes <= 0 || memoryBudgetBytes > 0xffff_ffff
      || !Number.isSafeInteger(memory.estimatedPeakBytes) || memory.estimatedPeakBytes > memoryBudgetBytes) {
      throw new ComputeError('COMPUTE_MEMORY_LIMIT', '文档文字计算预计内存超过配置预算')
    }
    return
  }
  if (isRecord(task) && task.kind === 'formulaRecalculation') {
    validateFormulaRecalculationTask(task)
    const memory = estimateFormulaRecalculationMemory(task)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes <= 0 || memoryBudgetBytes > 0xffff_ffff
      || !Number.isSafeInteger(memory.estimatedPeakBytes) || memory.estimatedPeakBytes > memoryBudgetBytes) {
      throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式重算预计内存超过配置预算')
    }
    return
  }
  if (isRecord(task) && task.kind === 'formulaNumeric') {
    validateFormulaNumericTask(task)
    for (const view of taskViews(task)) {
      if (!(view.buffer instanceof ArrayBuffer)) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式数值块必须使用独立 ArrayBuffer')
      try { new Uint8Array(view.buffer) } catch { throw new ComputeError('COMPUTE_INVALID_INPUT', '公式数值块已被转移') }
    }
    const memory = estimateFormulaNumericMemory(task.params)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes <= 0 || memoryBudgetBytes > 0xffff_ffff
      || !Number.isSafeInteger(memory.estimatedPeakBytes) || memory.estimatedPeakBytes > memoryBudgetBytes) {
      throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式数值计算预计内存超过配置预算')
    }
    return
  }
  if (isRecord(task) && task.kind === 'validationListQuery') {
    validateValidationListQueryTask(task)
    for (const view of taskViews(task)) {
      if (!(view.buffer instanceof ArrayBuffer)) throw new ComputeError('COMPUTE_INVALID_INPUT', '列表查询输入必须使用独立的 ArrayBuffer')
      try { new Uint8Array(view.buffer) } catch { throw new ComputeError('COMPUTE_INVALID_INPUT', '列表查询输入缓冲区已被转移') }
    }
    const memory = estimateValidationListQueryMemory(task.params)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes <= 0 || memoryBudgetBytes > 0xffff_ffff
      || !Number.isSafeInteger(memory.estimatedPeakBytes) || memory.estimatedPeakBytes > memoryBudgetBytes) {
      throw new ComputeError('COMPUTE_MEMORY_LIMIT', '列表查询预计内存超过配置预算')
    }
    return
  }
  if (isRecord(task) && task.kind === 'checkboxCells') {
    validateCheckboxCellsTask(task)
    for (const view of taskViews(task)) {
      if (!(view.buffer instanceof ArrayBuffer)) throw new ComputeError('COMPUTE_INVALID_INPUT', '复选框输入必须使用独立的 ArrayBuffer')
      try { new Uint8Array(view.buffer) } catch { throw new ComputeError('COMPUTE_INVALID_INPUT', '复选框输入缓冲区已被转移') }
    }
    const memory = estimateCheckboxCellsMemory(task.params)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes <= 0 || memoryBudgetBytes > 0xffff_ffff
      || !Number.isSafeInteger(memory.estimatedPeakBytes) || memory.estimatedPeakBytes > memoryBudgetBytes) {
      throw new ComputeError('COMPUTE_MEMORY_LIMIT', '复选框批量计划预计内存超过配置预算')
    }
    return
  }
  if (!isRecord(task) || (task.kind !== 'aggregate' && task.kind !== 'sort' && task.kind !== 'filter' && task.kind !== 'chartStatistics' && task.kind !== 'slicerMembers')
    || !(task.values instanceof Float64Array) || !(task.states instanceof Uint8Array)) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '计算任务必须提供数值及状态 TypedArray')
  }
  if (task.kind === 'slicerMembers') {
    validateSlicerMembersTask(task)
    for (const view of taskViews(task)) {
      if (!(view.buffer instanceof ArrayBuffer)) throw new ComputeError('COMPUTE_INVALID_INPUT', '切片器输入必须使用独立的 ArrayBuffer')
      try { new Uint8Array(view.buffer) } catch { throw new ComputeError('COMPUTE_INVALID_INPUT', '切片器输入缓冲区已被转移') }
    }
    const memory = estimateSlicerMembersMemory(task.params)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes <= 0 || memoryBudgetBytes > 0xffff_ffff
      || !Number.isSafeInteger(memory.estimatedPeakBytes) || memory.estimatedPeakBytes > memoryBudgetBytes) {
      throw new ComputeError('COMPUTE_MEMORY_LIMIT', '切片器成员查询预计内存超过配置预算')
    }
    return
  }
  if (task.kind === 'chartStatistics') {
    validateChartTask(task)
    for (const view of taskViews(task)) {
      if (!(view.buffer instanceof ArrayBuffer)) throw new ComputeError('COMPUTE_INVALID_INPUT', '图表输入必须使用独立的 ArrayBuffer')
      try { new Uint8Array(view.buffer) } catch { throw new ComputeError('COMPUTE_INVALID_INPUT', '图表输入缓冲区已被转移') }
    }
    const memory = estimateChartTaskMemory(task.params)
    if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes <= 0 || memoryBudgetBytes > 0xffff_ffff
      || !Number.isSafeInteger(memory.estimatedPeakBytes) || memory.estimatedPeakBytes > memoryBudgetBytes) {
      throw new ComputeError('COMPUTE_MEMORY_LIMIT', '图表统计预计内存超过配置预算')
    }
    return
  }
  const views: Array<Float64Array | Uint8Array> = [task.values, task.states]
  if (task.kind !== 'aggregate') {
    const keys = task.kind === 'sort' ? task.directions : task.operators
    if (!(keys instanceof Uint8Array) || typeof task.rowCount !== 'number' || !Number.isSafeInteger(task.rowCount) || task.rowCount < 0
      || task.rowCount > COMPUTE_LIMITS.maxRows || keys.length === 0 || keys.length > COMPUTE_LIMITS.maxKeys
      || task.rowCount * keys.length !== task.values.length) {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '列主序表格维度或关键字不合法')
    }
    views.push(keys)
    if (task.kind === 'filter' && (!(task.lower instanceof Float64Array) || !(task.upper instanceof Float64Array)
      || task.lower.length !== keys.length || task.upper.length !== keys.length || (task.match !== 'all' && task.match !== 'any'))) {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '筛选操作数或组合方式不合法')
    }
    if (task.kind === 'filter' && task.lower instanceof Float64Array && task.upper instanceof Float64Array) views.push(task.lower, task.upper)
    if (task.kind === 'sort' && typeof task.nullsLast !== 'boolean') throw new ComputeError('COMPUTE_INVALID_INPUT', '必须明确空值排序位置')
  }
  for (const view of views) {
    if (!(view.buffer instanceof ArrayBuffer)) throw new ComputeError('COMPUTE_INVALID_INPUT', '输入必须使用可转移的 ArrayBuffer；当前不依赖 SharedArrayBuffer')
    try { new Uint8Array(view.buffer) } catch { throw new ComputeError('COMPUTE_INVALID_INPUT', '输入缓冲区已被转移') }
  }
  if (task.values.length !== task.states.length) throw new ComputeError('COMPUTE_INVALID_INPUT', '数值与状态数组长度不一致')
  if (task.values.length > COMPUTE_LIMITS.maxElements) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '输入元素超过计算内核上限')
  const inputBytes = views.reduce((sum, view) => sum + view.byteLength, 0)
  const indexBytes = task.kind === 'aggregate' ? 0 : Number(task.rowCount) * (task.kind === 'sort' ? 12 : 8)
  const wasmInput = inputBytes
  if (!Number.isSafeInteger(memoryBudgetBytes) || memoryBudgetBytes <= 0 || memoryBudgetBytes > 0xffff_ffff
    || inputBytes + wasmInput + indexBytes + 8 * 1024 * 1024 > memoryBudgetBytes) {
    throw new ComputeError('COMPUTE_MEMORY_LIMIT', '任务预计内存超过配置预算')
  }
}

export function cloneTask(task: ComputeTask): ComputeTask {
  if (task.kind === 'officePassword') return { kind: task.kind, input: task.input.slice(), params: { ...task.params } }
  if (task.kind === 'solver') return { kind: task.kind, snapshot: cloneFormulaSnapshot(task.snapshot), params: structuredClone(task.params),
    options: structuredClone(task.options), waitAtLimits: task.waitAtLimits }
  if (task.kind === 'goalSeek') return { kind: task.kind, snapshot: cloneFormulaSnapshot(task.snapshot), params: { ...task.params,
    ...(task.params.customFunctions ? { customFunctions: task.params.customFunctions.map(entry => ({ ...entry })) } : {}) },
    options: { ...task.options, formulaCell: { ...task.options.formulaCell }, changingCell: { ...task.options.changingCell } } }
  if (task.kind === 'removeDuplicates') return { kind: task.kind, keys: task.keys.slice(), params: { ...task.params } }
  if (task.kind === 'textToColumns') return { kind: task.kind, text: task.text.slice(), offsets: task.offsets.slice(), params: { ...task.params, delimiters: [...task.params.delimiters] } }
  if (task.kind === 'sparklineSamples') return { kind: task.kind, values: task.values.slice(), states: task.states.slice(),
    dates: task.dates.slice(), offsets: task.offsets.slice(), params: structuredClone(task.params) }
  if (task.kind === 'drawingmlEffects') return { kind: task.kind, layers: task.layers.slice(), params: structuredClone(task.params) }
  if (task.kind === 'pivotReport') return { kind: 'pivotReport', snapshot: cloneFormulaSnapshot(task.snapshot), params: structuredClone(task.params) }
  if (task.kind === 'sheetRange') return { kind: 'sheetRange', snapshot: cloneFormulaSnapshot(task.snapshot),
    ...(task.cutSource ? { cutSource: cloneFormulaSnapshot(task.cutSource) } : {}),
    ...(task.comparison ? { comparison: cloneFormulaSnapshot(task.comparison) } : {}),
    ...(task.numberFormatCells ? { numberFormatCells: { rows: task.numberFormatCells.rows.slice(), columns: task.numberFormatCells.columns.slice(),
      patternIndices: task.numberFormatCells.patternIndices.slice(), patternOffsets: task.numberFormatCells.patternOffsets.slice(), patternBytes: task.numberFormatCells.patternBytes.slice() } } : {}),
    ...(task.formatPainterSource ? { formatPainterSource: { styleCount: task.formatPainterSource.styleCount, rows: task.formatPainterSource.rows.slice(),
      columns: task.formatPainterSource.columns.slice(), styleIndices: task.formatPainterSource.styleIndices.slice(), styleOffsets: task.formatPainterSource.styleOffsets.slice(),
      styleBytes: task.formatPainterSource.styleBytes.slice(), controlBytes: task.formatPainterSource.controlBytes.slice() } } : {}),
    ...(task.clipboardText ? { clipboardText: task.clipboardText.slice() } : {}),
    ...(task.clipboard ? { clipboard: cloneFormulaSnapshot(task.clipboard), clipboardControl: task.clipboardControl?.slice() } : {}), params: structuredClone(task.params) }
  if (task.kind === 'formulaBatch') return { kind: 'formulaBatch', snapshot: cloneFormulaSnapshot(task.snapshot),
    positions: task.positions.slice(), formulas: { values: task.formulas.values.slice(), states: task.formulas.states.slice(),
      stringOffsets: task.formulas.stringOffsets.slice(), stringBytes: task.formulas.stringBytes.slice() },
    params: { ...task.params, ...(task.params.customFunctions ? { customFunctions: task.params.customFunctions.map(entry => ({ ...entry })) } : {}),
      ...(task.params.argumentPreview ? { argumentPreview: { ...task.params.argumentPreview,
        arguments: task.params.argumentPreview.arguments.map(argument => ({ ...argument })) } } : {}) } }
  if (task.kind === 'documentBidi') return { kind: 'documentBidi', text: task.text.slice(), paragraphs: task.paragraphs.slice(),
    directions: task.directions.slice(), params: { ...task.params } }
  if (task.kind === 'documentShaping') return { kind: 'documentShaping', text: task.text.slice(), segments: task.segments.slice(),
    fontBytes: task.fontBytes.slice(), params: { ...task.params, ...(task.params.features ? { features: [...task.params.features] } : {}),
      ...(task.params.variations ? { variations: task.params.variations.map(variation => ({ ...variation })) } : {}) } }
  if (task.kind === 'formulaRecalculation') return { kind: 'formulaRecalculation', snapshot: cloneFormulaSnapshot(task.snapshot),
    ...(task.previous ? { previous: cloneFormulaSnapshot(task.previous) } : {}), params: { ...task.params,
      ...(task.params.customFunctions ? { customFunctions: task.params.customFunctions.map(entry => ({ ...entry })) } : {}) } }
  if (task.kind === 'formulaNumeric') return { kind: 'formulaNumeric', left: task.left.slice(), right: task.right.slice(), params: { ...task.params } }
  if (task.kind === 'validationListQuery') return { kind: 'validationListQuery', offsets: task.offsets.slice(),
    textBytes: task.textBytes.slice(), queryBytes: task.queryBytes.slice(), params: { ...task.params } }
  if (task.kind === 'checkboxCells') return { kind: 'checkboxCells', ranges: task.ranges.slice(), merges: task.merges.slice(),
    positions: task.positions.slice(), actions: task.actions.slice(), params: { ...task.params } }
  const common = { values: task.values.slice(), states: task.states.slice() }
  if (task.kind === 'slicerMembers') return { kind: 'slicerMembers', ...common, textIds: task.textIds.slice(),
    availability: task.availability.slice(), textOffsets: task.textOffsets.slice(), textBytes: task.textBytes.slice(),
    textRanks: task.textRanks.slice(), params: { ...task.params } }
  if (task.kind === 'chartStatistics') return { kind: 'chartStatistics', ...common,
    categoryIds: task.categoryIds.slice(), params: structuredClone(task.params) }
  if (task.kind === 'sort') return { kind: 'sort', ...common, rowCount: task.rowCount, nullsLast: task.nullsLast, directions: task.directions.slice() }
  if (task.kind === 'filter') return { kind: 'filter', ...common, rowCount: task.rowCount, match: task.match, operators: task.operators.slice(), lower: task.lower.slice(), upper: task.upper.slice() }
  return { kind: 'aggregate', ...common }
}

export function transferTaskBuffers(task: ComputeTask): ArrayBuffer[] {
  const buffers = new Set<ArrayBuffer>()
  for (const view of taskViews(task)) {
    const buffer = view.buffer
    if (!(buffer instanceof ArrayBuffer) || !isCompleteArrayBufferView(view)) {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '转移输入要求各 TypedArray 独占完整 ArrayBuffer；切片请使用 copy 模式')
    }
    if (buffers.has(buffer)) throw new ComputeError('COMPUTE_INVALID_INPUT', '转移输入不能在多个列数组间共享缓冲区')
    buffers.add(buffer)
  }
  return Array.from(buffers)
}

