import { createFormulaRecalculationSession } from '../features/formula/formula-engine.ts'
import { FormulaKernelPending, FormulaEvaluationAborted } from '../features/formula/formula-numeric-runtime.ts'
import { createFormulaRegexSession, estimateFormulaRegexBytes, FormulaRegexPending, type FormulaRegexResult, type FormulaRegexTask } from '../features/formula/formula-regex-runtime.ts'
import { FormulaFunctionFailure } from '../features/formula/formula-function-context.ts'
import { formulaError } from '../features/formula/formula-types.ts'
import { sheetFormulaHostPolicy } from '../features/sheet-workbench/sheet-formula-policy.ts'
import { ComputeError } from './errors.ts'
import { createWasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { BoundaryCopyStats, WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { LoadedComputeWasm } from './wasm.worker.ts'
import type { FormulaNumericTask, FormulaNumericOutput } from './formula-numeric-protocol.ts'
import { estimateFormulaNumericMemory } from './formula-numeric-tasks.ts'
import { calculateFormulaNumeric } from './formula-numeric.worker.ts'
import { decodeFormulaWorkbook, encodeFormulaWorkbook } from './formula-workbook-codec.ts'
import { formulaWorkbookViews, type FormulaRecalculationTask, type FormulaRecalculationOutput } from './formula-workbook-protocol.ts'
import { estimateFormulaRecalculationMemory } from './formula-recalculation-tasks.ts'

interface CachedKernel { task: FormulaNumericTask; output: FormulaNumericOutput }
interface CachedRegex { task: FormulaRegexTask; output: FormulaRegexResult }
function equalRegex(first: FormulaRegexTask, second: FormulaRegexTask): boolean {
  return first.operation === second.operation && first.mode === second.mode && first.insensitive === second.insensitive
    && first.occurrence === second.occurrence && first.replacement === second.replacement
}
function kernelKey(task: FormulaNumericTask): string {
  let first = 2166136261, second = 0x9e3779b9
  for (const values of [task.left, task.right]) {
    const bits = new Uint32Array(values.buffer, values.byteOffset, values.length * 2)
    for (const value of bits) { first = Math.imul(first ^ value, 16777619); second = Math.imul(second ^ value, 0x85ebca6b) }
  }
  return JSON.stringify(task.params) + ':' + (first >>> 0) + ':' + (second >>> 0)
}
function equalKernel(first: FormulaNumericTask, second: FormulaNumericTask): boolean {
  return first.left.length === second.left.length && first.right.length === second.right.length
    && first.left.every((value, index) => Object.is(value, second.left[index])) && first.right.every((value, index) => Object.is(value, second.right[index]))
}
export async function calculateFormulaRecalculation(loaded: LoadedComputeWasm, task: FormulaRecalculationTask, context: WasmTaskControl,
  checkCancellation: () => void, progress: (ratio: number) => void): Promise<{ output: FormulaRecalculationOutput; boundary: BoundaryCopyStats; buffers: ArrayBuffer[] }> {
  const yieldWorker = async () => { checkCancellation(); await loaded.module.compute_yield(); checkCancellation() }
  const workbook = await decodeFormulaWorkbook(task.snapshot, context.budget.maxInputBytes, checkCancellation, yieldWorker)
  const previous = task.previous ? await decodeFormulaWorkbook(task.previous, context.budget.maxInputBytes, checkCancellation, yieldWorker) : undefined
  if (workbook.id !== context.unitId || previous && previous.id !== context.unitId) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式快照与工作簿任务标识不一致')
  const cache = new Map<string, CachedKernel[]>(), regexCache = new Map<string, Map<string, CachedRegex[]>>()
  const boundary: BoundaryCopyStats = { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
    rustBufferClones: 0, controlDtoConversions: 0, jsonConversions: 0 }
  const memory = estimateFormulaRecalculationMemory(task)
  let cacheBytes = 0, kernelCount = 0
  const session = createFormulaRecalculationSession(workbook, previous, { ...sheetFormulaHostPolicy(task.params.userId),
    now: new Date(task.params.now), randomSeed: task.params.randomSeed, numberFormatLocale: task.params.numberFormatLocale,
    maxCalculatedCells: task.params.maxCalculatedCells,
    numericKernel: request => {
      const key = kernelKey(request), found = cache.get(key)?.find(entry => equalKernel(entry.task, request))
      if (found) return found.output
      throw new FormulaKernelPending(request, key)
    },
    regexKernel: request => {
      const found = regexCache.get(request.pattern)?.get(request.text)?.find(entry => equalRegex(entry.task, request))
      if (found) return found.output
      throw new FormulaRegexPending(request)
    },
  })
  try {
    let done = false
    while (!done) {
      checkCancellation()
      try { done = session.step(64) }
      catch (error) {
        if (error instanceof FormulaEvaluationAborted) throw new ComputeError(error.code as 'COMPUTE_MEMORY_LIMIT', error.message)
        if (error instanceof FormulaRegexPending) {
          const request = error.task, available = context.budget.maxWorkingBytes - memory.estimatedPeakBytes - cacheBytes - estimateFormulaRegexBytes(request)
          if (available < 64) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '正则输入与累计公式缓存超过内存预算')
          let output: FormulaRegexResult
          try {
            const regex = createFormulaRegexSession(request, { maxOutputCodeUnits: Math.min(16 * 1024 * 1024, Math.floor(available / 4)),
              maxMatches: Math.min(1_000_000, Math.floor(available / 48)), checkCancellation })
            while (!regex.step(64)) await yieldWorker()
            output = regex.finish()
          } catch (failure) {
            if (!(failure instanceof FormulaFunctionFailure)) throw failure
            output = formulaError(failure.code)
          }
          // Only Rust numeric invocations contribute to the boundary kernel count.
          cacheBytes += estimateFormulaRegexBytes(request, output)
          if (memory.estimatedPeakBytes + cacheBytes > context.budget.maxWorkingBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '正则结果与累计公式缓存超过内存预算')
          const texts = regexCache.get(request.pattern) ?? new Map<string, CachedRegex[]>()
          const entries = texts.get(request.text) ?? []; entries.push({ task: request, output }); texts.set(request.text, entries); regexCache.set(request.pattern, texts)
        } else if (error instanceof FormulaKernelPending) {
          const request = error.task, estimate = estimateFormulaNumericMemory(request.params)
          if (memory.estimatedPeakBytes + cacheBytes + estimate.estimatedPeakBytes > context.budget.maxWorkingBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式内核与累计缓存超过工作簿内存预算')
          const control = createWasmTaskControl('formulaNumeric', context.requestId + '/kernel/' + (++kernelCount), context.unitId, context.baseRevision,
            { ...context.budget, maxWorkingBytes: context.budget.maxWorkingBytes - memory.estimatedPeakBytes - cacheBytes })
          const calculated = await calculateFormulaNumeric(loaded, request, control, checkCancellation)
          cacheBytes += estimate.inputBytes + calculated.output.values.byteLength
          const entries = cache.get(error.cacheKey) ?? []; entries.push({ task: request, output: calculated.output }); cache.set(error.cacheKey, entries)
          for (const key of Object.keys(boundary) as Array<keyof BoundaryCopyStats>) boundary[key] += calculated.boundary[key]
        } else throw error
      }
      progress(session.total ? session.processed / session.total : 1)
      await yieldWorker()
    }
    checkCancellation()
    while (!session.finishStep(256)) await yieldWorker()
    const result = session.finish()
    cache.clear(); regexCache.clear()
    const snapshot = await encodeFormulaWorkbook(result.workbook, context.budget.maxOutputBytes, checkCancellation, yieldWorker)
    const calculatedPositions = new Uint32Array(result.recalculatedCells.length * 3)
    const sheets = new Map(result.workbook.sheets.map((sheet, index) => [sheet.id, index]))
    for (let index = 0; index < result.recalculatedCells.length; index++) {
      const cell = result.recalculatedCells[index]!; calculatedPositions.set([sheets.get(cell.sheetId)!, cell.row, cell.column], index * 3)
      if (index % 4096 === 0) await yieldWorker()
    }
    const detailsBytes = new TextEncoder().encode(JSON.stringify({ diagnostics: result.diagnostics,
      dependencies: [...result.graph.dependencies], dependents: [...result.graph.dependents].map(([key, values]) => [key, [...values]]), graphDiagnostics: result.graph.diagnostics }))
    const views = [...formulaWorkbookViews(snapshot), calculatedPositions, detailsBytes]
    if (views.reduce((total, view) => total + view.byteLength, 0) > context.budget.maxOutputBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式候选与依赖图输出超过预算')
    checkCancellation()
    return { output: { kind: 'formulaRecalculation', snapshot, calculatedPositions, detailsBytes, kernelCount,
      envelopeJsonConversions: task.previous ? 4 : 3 }, boundary, buffers: views.map(view => view.buffer as ArrayBuffer) }
  } finally { cache.clear(); regexCache.clear() }
}
