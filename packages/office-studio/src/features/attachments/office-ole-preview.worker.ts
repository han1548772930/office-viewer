import { isWriterWasmResult, loadWriterWasm } from '../../parser/wasm-modules.ts'
import { isCompleteArrayBufferView, isWasmRecord, readBoundaryCopyStats, requireIndependentOutput, requireMatchingWasmResult,
  requireWasmTaskControl, serializeWasmError, type WasmTaskControl } from '../../platform/wasm/task-protocol.ts'
import { isOleRasterType, OLE_RASTER_BUDGET, olePngSize, validOleRaster, validOleRasterMetrics } from './office-ole-preview-contract.ts'

const scope = self as unknown as { onmessage: (event: MessageEvent<unknown>) => void; postMessage(data: unknown, transfer?: Transferable[]): void }
let started = false
scope.onmessage = async ({ data }) => {
  let context: WasmTaskControl | undefined
  try {
    if (started || !isWasmRecord(data) || data.type !== 'olePreview') throw new Error('无效的附件预览请求。')
    started = true
    const start = performance.now()
    context = requireWasmTaskControl(data.context, 'export')
    const { input, mime, moduleUrl } = data
    if (!(input instanceof Uint8Array) || !isCompleteArrayBufferView(input) || !input.length || input.length > context.budget.maxInputBytes
      || context.budget.maxInputBytes > OLE_RASTER_BUDGET.maxInputBytes || context.budget.maxOutputBytes > OLE_RASTER_BUDGET.maxOutputBytes
      || context.budget.maxWorkingBytes !== OLE_RASTER_BUDGET.maxWorkingBytes || !isOleRasterType(mime)
      || typeof moduleUrl !== 'string' || !moduleUrl.trim()) throw new Error('附件预览参数无效。')
    const size = olePngSize(input)
    const writer = await loadWriterWasm(moduleUrl)
    if (!writer.module.write_ole_preview) throw new Error('写出器未提供附件预览接口。')
    const inputBytes = input.length
    const result = await writer.module.write_ole_preview(input, mime, context)
    if (!isWriterWasmResult(result)) throw new Error('附件预览返回类型无效。')
    try {
      const bytes = result.copy_bytes()
      const buffer = requireIndependentOutput(bytes, writer.memory)
      const metadata = requireMatchingWasmResult(result.metadata(), context)
      const metrics = { elapsedMs: performance.now() - start, boundary: readBoundaryCopyStats(metadata.transfer),
        transport: { inputBytes, inputTransfers: 1, outputBytes: bytes.length, outputTransfers: 1, structuredResultMessages: 0 } }
      if (!validOleRaster(bytes, mime, size) || bytes.length !== metadata.byteLength || bytes.length > context.budget.maxOutputBytes
        || !validOleRasterMetrics(metrics, inputBytes, bytes.length)) throw new Error('附件预览格式、长度或传输计量错误。')
      scope.postMessage({ type: 'success', context, bytes, metrics, mime }, [buffer])
    } finally { result.free() }
  } catch (error) {
    scope.postMessage({ type: 'error', context, error: serializeWasmError(error, { code: 'OLE_PREVIEW_FAILED', message: '附件预览转换失败。' }) })
  }
}
