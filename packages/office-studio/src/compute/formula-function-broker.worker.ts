import { ComputeError, isErrorData, normalizeComputeError } from './errors.ts'
import { isRecord, type ComputeWorkerEvent } from './protocol.ts'
import { customCallViews } from './formula-custom-codec.ts'
import type { FormulaCustomCallPacket, FormulaCustomResultPacket } from './formula-custom-protocol.ts'
import { matchesWasmTaskControl, type WasmTaskControl } from '../platform/wasm/task-protocol.ts'
interface Pending { resolve(packet: FormulaCustomResultPacket): void; reject(error: ComputeError): void }
/** A broker belongs to one accepted task; no request can resolve a callback
 * belonging to another workbook, revision, task or disposed Worker owner. */
export class FormulaFunctionBroker {
  private readonly pending = new Map<number, Pending>()
  private sequence = 0
  private disposed = false
  private readonly context: WasmTaskControl;
  private readonly check: () => void;
  private readonly post: (message: ComputeWorkerEvent, transfer: ArrayBuffer[]) => void;
  constructor(context: WasmTaskControl, check: () => void,
    post: (message: ComputeWorkerEvent, transfer: ArrayBuffer[]) => void) {
    this.context = context; this.check = check; this.post = post;
    }
  readonly invoke = (call: FormulaCustomCallPacket): Promise<FormulaCustomResultPacket> => {
    this.check()
    if (this.disposed) return Promise.reject(new ComputeError('COMPUTE_CANCELLED', '自定义函数任务已释放'))
    const callId = ++this.sequence
    return new Promise((resolve, reject) => {
      this.pending.set(callId, { resolve, reject })
      try { this.post({ type: 'formula-function', context: this.context, callId, call }, customCallViews(call).map(view => view.buffer as ArrayBuffer)) }
      catch (error) { this.pending.delete(callId); reject(normalizeComputeError(error, 'COMPUTE_WORKER_FAILED')) }
    })
  }
  receive(value: Record<string, unknown>): void {
    if (this.disposed || !matchesWasmTaskControl(value.context, this.context)) return
    const entry = Number.isSafeInteger(value.callId) ? this.pending.get(Number(value.callId)) : undefined
    if (!entry) return
    this.pending.delete(Number(value.callId))
    try {
      this.check()
      if (value.type === 'formula-function-error') {
        if (!isErrorData(value.error)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '自定义函数错误响应无效')
        entry.reject(normalizeComputeError(value.error)); return
      }
      if (value.type !== 'formula-function-result' || !isRecord(value.result)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '自定义函数响应无效')
      // The typed codec validates all slices, values and budgets before use.
      entry.resolve(value.result as unknown as FormulaCustomResultPacket)
    } catch (error) { entry.reject(normalizeComputeError(error)) }
  }
  dispose(): void {
    if (this.disposed) return; this.disposed = true
    for (const entry of this.pending.values()) entry.reject(new ComputeError('COMPUTE_CANCELLED', '自定义函数任务已取消'))
    this.pending.clear()
  }
}
