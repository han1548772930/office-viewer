import {
  isWasmRecord, readBoundaryCopyStats, requireIndependentOutput, requireMatchingWasmResult,
  requireWasmMemory, requireWasmTaskControl, serializeWasmError, WasmProtocolError,
} from '../../platform/wasm/task-protocol.ts'
import type { WasmTaskControl } from '../../platform/wasm/task-protocol.ts'

const scope = self as unknown as {
  onmessage: ((event: MessageEvent<unknown>) => void) | null
  postMessage(message: unknown, transfer?: Transferable[]): void
}

interface NativePdfWasm {
  default(): Promise<unknown>
  inspect_native_pdf(context: WasmTaskControl, bytes: Uint8Array): Promise<unknown>
  write_native_pdf(context: WasmTaskControl, bytes: Uint8Array | undefined, plan: unknown): Promise<unknown>
}

scope.onmessage = ({ data }) => {
  // One input and one WASM result per transport. Termination cancels the whole job.
  scope.onmessage = null
  let context: WasmTaskControl | undefined
  void (async () => {
    if (!isWasmRecord(data) || (data.type !== 'inspect' && data.type !== 'write')
      || typeof data.moduleUrl !== 'string') throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF Worker request.')
    const request = requireWasmTaskControl(data.context, data.type === 'inspect' ? 'parse' : 'export')
    context = request
    const source = data.source
    if ((source !== null && !(source instanceof Blob)) || (data.type === 'inspect' && source === null)) {
      throw new WasmProtocolError('PDF_INVALID', 'Invalid source PDF.')
    }
    const started = performance.now()
    const inputLimit = Math.min(request.budget.maxInputBytes, Math.floor(request.budget.maxWorkingBytes / 6))
    if (source !== null && (!source.size || source.size > inputLimit)) {
      throw new WasmProtocolError('WASM_MEMORY_LIMIT', 'Source PDF exceeds the job budget.')
    }
    if (data.type === 'write' && (!Array.isArray(data.plan) || data.plan.length < 1 || data.plan.length > 4000)) {
      throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF page plan.')
    }
    const wasm = await import(/* @vite-ignore */ data.moduleUrl) as NativePdfWasm
    if (typeof wasm.inspect_native_pdf !== 'function' || typeof wasm.write_native_pdf !== 'function') {
      throw new WasmProtocolError('WASM_API_MISSING', 'The native PDF module is incompatible.')
    }
    const memory = requireWasmMemory(await wasm.default())
    const sourceBytes = source === null ? undefined : new Uint8Array(await source.arrayBuffer())
    const reply = requireMatchingWasmResult(data.type === 'inspect'
      ? await wasm.inspect_native_pdf(request, sourceBytes!)
      : await wasm.write_native_pdf(request, sourceBytes, data.plan), request)
    const boundary = readBoundaryCopyStats(reply.transfer)
    const output = reply.bytes
    let buffer: ArrayBuffer | undefined
    if (data.type === 'write') {
      if (!(output instanceof Uint8Array) || !output.byteLength || output.byteLength > request.budget.maxOutputBytes
        || boundary.outputCopies !== 1 || boundary.outputBytes !== output.byteLength) {
        throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF output bytes.')
      }
      buffer = requireIndependentOutput(output, memory)
    } else if (!Array.isArray(reply.pages) || boundary.outputCopies !== 0 || boundary.outputBytes !== 0) {
      throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF page information.')
    }
    if (boundary.inputCopies !== (sourceBytes ? 1 : 0) || boundary.inputBytes !== (sourceBytes?.byteLength ?? 0)) {
      throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF input copy count.')
    }
    const metrics = {
      elapsedMs: performance.now() - started,
      boundary,
      // A Blob reference crosses the input boundary. Only the output has a byte transfer.
      transport: { inputTransfers: 0, inputBytes: 0, outputTransfers: buffer ? 1 : 0,
        outputBytes: buffer?.byteLength ?? 0, structuredResultMessages: 1 },
    }
    scope.postMessage({ context, pages: reply.pages, bytes: output, metrics }, buffer ? [buffer] : [])
  })().catch(error => {
    scope.postMessage({ context, error: serializeWasmError(error, { code: 'PDF_FAILED', message: 'PDF processing failed.' }) })
  })
}
