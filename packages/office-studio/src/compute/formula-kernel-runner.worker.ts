import { FormulaKernelPending, FormulaEvaluationAborted } from '../features/formula/formula-numeric-runtime.ts'
import { createFormulaRegexSession, estimateFormulaRegexBytes, FormulaRegexPending, type FormulaRegexResult, type FormulaRegexTask } from '../features/formula/formula-regex-runtime.ts'
import { FormulaCustomPending, type FormulaCustomResult } from '../features/formula/formula-custom-runtime.ts'
import { FormulaFunctionFailure } from '../features/formula/formula-function-context.ts'
import { formulaError, type FormulaEvaluationOptions } from '../features/formula/formula-types.ts'
import { ComputeError } from './errors.ts'
import { createWasmTaskControl, type BoundaryCopyStats, type WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { LoadedComputeWasm } from './wasm.worker.ts'
import type { FormulaNumericTask, FormulaNumericOutput } from './formula-numeric-protocol.ts'
import { estimateFormulaNumericMemory } from './formula-numeric-tasks.ts'
import { calculateFormulaNumeric } from './formula-numeric.worker.ts'
import { customCallBytes, customCallViews, customResultBytes, customResultViews, decodeCustomResult, encodeCustomCall } from './formula-custom-codec.ts'
import type { FormulaCustomCallPacket, FormulaCustomResultPacket, FormulaCustomTransportMetrics } from './formula-custom-protocol.ts'
import { readFormulaValueBuffer } from './formula-value-buffer.ts'
import { FormulaIterationPending } from '../features/formula/formula-iteration.ts'

export type FormulaFunctionInvoker = (call: FormulaCustomCallPacket) => Promise<FormulaCustomResultPacket>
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
function resultBytes(result: FormulaCustomResult): number {
  if (typeof result === 'string') return result.length * 2 + 32
  if (result !== null && typeof result === 'object' && result.kind === 'array') return result.values.reduce<number>((sum, value) => sum + resultBytes(value), 64)
  return 32
}
/** Recalculation and string batches share one evaluator and one set of real
 * numeric/regex/host-call continuations. No callbacks are serialized as code. */
export class FormulaKernelRunner {
  private readonly kernels = new Map<string, CachedKernel[]>()
  private readonly regex = new Map<string, Map<string, CachedRegex[]>>()
  private readonly custom = new Map<string, { functionId: number; result: FormulaCustomResult }>()
  private cacheBytes = 0
  kernelCount = 0
  readonly boundary: BoundaryCopyStats = { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
    rustBufferClones: 0, controlDtoConversions: 0, jsonConversions: 0 }
  readonly formulaFunctions: FormulaCustomTransportMetrics = { calls: 0, inputBytes: 0, outputBytes: 0, inputTransfers: 0, outputTransfers: 0, stateCells: 0 }
  private readonly loaded: LoadedComputeWasm;
  private readonly context: WasmTaskControl;
  private readonly basePeakBytes: number;
  private readonly check: () => void;
  private readonly invoke?: FormulaFunctionInvoker;
  constructor(loaded: LoadedComputeWasm, context: WasmTaskControl,
    basePeakBytes: number, check: () => void, invoke?: FormulaFunctionInvoker) {
    this.loaded = loaded; this.context = context; this.basePeakBytes = basePeakBytes; this.check = check; this.invoke = invoke;
    }
  readonly yield = async (): Promise<void> => { this.check(); await this.loaded.module.compute_yield(); this.check() }
  readonly options: Pick<FormulaEvaluationOptions, 'numericKernel' | 'regexKernel' | 'customKernel'> = {
    numericKernel: request => {
      const key = kernelKey(request), found = this.kernels.get(key)?.find(entry => equalKernel(entry.task, request))
      if (found) return found.output
      throw new FormulaKernelPending(request, key)
    },
    regexKernel: request => {
      const found = this.regex.get(request.pattern)?.get(request.text)?.find(entry => equalRegex(entry.task, request))
      if (found) return found.output
      throw new FormulaRegexPending(request)
    },
    customKernel: call => {
      const found = this.custom.get(call.callKey)
      if (found?.functionId === call.functionId) return found.result
      throw new FormulaCustomPending(call)
    },
  }
  private available(): number { return this.context.budget.maxWorkingBytes - this.basePeakBytes - this.cacheBytes }
  private retain(bytes: number): void {
    this.cacheBytes += bytes
    if (this.available() < 0) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式继续计算的累计缓存超过内存预算')
  }
  async continue(error: unknown): Promise<void> {
    this.check()
    if (error instanceof FormulaIterationPending) { await this.yield(); return }
    if (error instanceof FormulaEvaluationAborted) throw new ComputeError(error.code as 'COMPUTE_MEMORY_LIMIT', error.message)
    if (error instanceof FormulaCustomPending) {
      if (!this.invoke) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式任务没有绑定自定义函数执行器')
      const available = this.available()
      if (available < 64) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '自定义函数参数没有可用内存预算')
      const packet = await encodeCustomCall(error.call, available, this.check, this.yield)
      const inputBytes = customCallBytes(packet), inputTransfers = customCallViews(packet).length, stateCells = packet.statePositions.length / 7
      const response = await this.invoke(packet); this.check()
      if (!readFormulaValueBuffer(response.data, available - inputBytes)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '自定义公式返回缓冲区无效')
      const outputBytes = customResultBytes(response)
      if (inputBytes + outputBytes > available) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '自定义函数往返数据超过内存预算')
      const result = await decodeCustomResult(response, available - inputBytes, this.check, this.yield)
      this.retain(error.call.callKey.length * 2 + resultBytes(result))
      this.custom.set(error.call.callKey, { functionId: error.call.functionId, result })
      this.formulaFunctions.calls++; this.formulaFunctions.inputBytes += inputBytes; this.formulaFunctions.outputBytes += outputBytes
      this.formulaFunctions.inputTransfers += inputTransfers; this.formulaFunctions.outputTransfers += customResultViews(response).length
      this.formulaFunctions.stateCells += stateCells
      return
    }
    if (error instanceof FormulaRegexPending) {
      const request = error.task, available = this.available() - estimateFormulaRegexBytes(request)
      if (available < 64) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '正则输入与累计公式缓存超过内存预算')
      let output: FormulaRegexResult
      try {
        const regex = createFormulaRegexSession(request, { maxOutputCodeUnits: Math.min(16 * 1024 * 1024, Math.floor(available / 4)),
          maxMatches: Math.min(1_000_000, Math.floor(available / 48)), checkCancellation: this.check })
        while (!regex.step(64)) await this.yield()
        output = regex.finish()
      } catch (failure) { if (!(failure instanceof FormulaFunctionFailure)) throw failure; output = formulaError(failure.code) }
      this.retain(estimateFormulaRegexBytes(request, output))
      const texts = this.regex.get(request.pattern) ?? new Map<string, CachedRegex[]>(), entries = texts.get(request.text) ?? []
      entries.push({ task: request, output }); texts.set(request.text, entries); this.regex.set(request.pattern, texts)
      return
    }
    if (!(error instanceof FormulaKernelPending)) throw error
    const request = error.task, estimate = estimateFormulaNumericMemory(request.params)
    if (estimate.estimatedPeakBytes > this.available()) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式数值内核与累计缓存超过内存预算')
    const control = createWasmTaskControl('formulaNumeric', this.context.requestId + '/kernel/' + (++this.kernelCount), this.context.unitId, this.context.baseRevision,
      { ...this.context.budget, maxWorkingBytes: this.available() })
    const calculated = await calculateFormulaNumeric(this.loaded, request, control, this.check)
    this.retain(estimate.inputBytes + calculated.output.values.byteLength)
    const entries = this.kernels.get(error.cacheKey) ?? []; entries.push({ task: request, output: calculated.output }); this.kernels.set(error.cacheKey, entries)
    for (const key of Object.keys(this.boundary) as Array<keyof BoundaryCopyStats>) this.boundary[key] += calculated.boundary[key]
  }
  dispose(): void { this.kernels.clear(); this.regex.clear(); this.custom.clear(); this.cacheBytes = 0 }
}
