import { ComputeError, normalizeComputeError } from './errors.ts'
import { isRecord, type ComputeWorkerEvent } from './protocol.ts'
import { loadComputeWasm, type LoadedComputeWasm } from './wasm.worker.ts'
import { decodeFormulaWorkbook, validateFormulaSnapshot } from './formula-workbook-codec.ts'
import { formulaWorkbookByteLength, type FormulaWorkbookSnapshot } from './formula-workbook-protocol.ts'
import { validateFormulaBatchTask, estimateFormulaBatchMemory } from './formula-batch-tasks.ts'
import { formulaValueBufferBytes } from './formula-value-buffer.ts'
import { calculateFormulaBatch } from './formula-batch.worker.ts'
import { FormulaFunctionBroker } from './formula-function-broker.worker.ts'
import { matchesWasmTaskControl, requireWasmTaskControl, type WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { WorkbookModel } from '../domain/model.ts'

// A source belongs to exactly one Canvas/print revision. Its encoded buffers and
// decoded model stay in this Worker; scrolling transfers only new expressions.
let source: { snapshot: FormulaWorkbookSnapshot; workbook: WorkbookModel; context: WasmTaskControl; wasm: LoadedComputeWasm } | undefined
let busy = false, broker: FormulaFunctionBroker | undefined
const post = (message: unknown, transfer: ArrayBuffer[] = []) => globalThis.postMessage(message, { transfer })

globalThis.addEventListener('message', async (event: MessageEvent<unknown>) => {
  const data = event.data
  if (!isRecord(data)) return
  if (data.type === 'formula-function-result' || data.type === 'formula-function-error') { broker?.receive(data); return }
  // Rejected overlapping messages must not dispose the running task's broker.
  if (busy) { post({ type: 'error', context: data.context, error: new ComputeError('COMPUTE_NOT_READY', '公式准备正在处理其他批次。').toJSON() }); return }
  let context: WasmTaskControl | undefined
  try {
    context = requireWasmTaskControl(data.context, 'formulaBatch')
    busy = true
    if (data.type === 'source') {
      if (source || typeof data.moduleUrl !== 'string') throw new ComputeError('COMPUTE_INVALID_INPUT', '公式准备来源无效。')
      validateFormulaSnapshot(data.snapshot)
      const snapshot = data.snapshot
      if (formulaWorkbookByteLength(snapshot) > context.budget.maxInputBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式准备来源超过预算。')
      if (formulaWorkbookByteLength(snapshot) * 2 + snapshot.values.length * 1077 + 32 * 1024 * 1024 > context.budget.maxWorkingBytes) {
        throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式准备解码超过工作内存预算。')
      }
      const wasm = await loadComputeWasm(data.moduleUrl)
      const workbook = await decodeFormulaWorkbook(snapshot, context.budget.maxInputBytes, () => {}, () => wasm.module.compute_yield())
      if (workbook.id !== context.unitId) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式准备工作簿不匹配。')
      source = { snapshot, workbook, context, wasm }
      post({ type: 'ready', context }); return
    }
    if (data.type !== 'expressions' || !source || !matchesWasmTaskControl({ ...context, requestId: source.context.requestId }, source.context)) {
      throw new ComputeError('COMPUTE_STALE_RESULT', '公式准备来源或协议已改变。')
    }
    const task = { kind: 'formulaBatch' as const, snapshot: source.snapshot, positions: data.positions, formulas: data.formulas, params: data.params }
    validateFormulaBatchTask(task)
    const memory = estimateFormulaBatchMemory(task)
    if (memory.estimatedPeakBytes > context.budget.maxWorkingBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式准备超过工作内存预算。')
    broker = new FormulaFunctionBroker(context, () => {}, (message: ComputeWorkerEvent, transfer) => post(message, transfer))
    const started = performance.now()
    const result = await calculateFormulaBatch(source.wasm, task, context, () => {}, () => {}, broker.invoke, { workbook: source.workbook, stored: true })
    const inputBytes = task.positions.byteLength + formulaValueBufferBytes(task.formulas)
    post({ type: 'result', context, output: result.output, wasmMemoryBytes: source.wasm.memory.buffer.byteLength, metrics: {
      elapsedMs: performance.now() - started, inputBytes, estimatedPeakBytes: memory.estimatedPeakBytes,
      boundary: result.boundary, formulaFunctions: result.formulaFunctions,
      transport: { inputBytes, inputTransfers: 5, outputBytes: result.buffers.reduce((sum, buffer) => sum + buffer.byteLength, 0),
        outputTransfers: result.buffers.length, structuredResultMessages: 1 },
    } }, result.buffers)
  } catch (error) { post({ type: 'error', context, error: normalizeComputeError(error).toJSON() }) }
  finally { broker?.dispose(); broker = undefined; busy = false }
})
