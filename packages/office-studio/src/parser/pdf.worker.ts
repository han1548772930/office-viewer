import { isPdfPageGeometry, isPdfPlainRecord, isPdfWriterProgress, pdfTitleByteLength, type PdfWriterRequest, type PdfWriterResponse } from '../features/import-export/pdf/pdf-protocol.ts'
import { loadWriterWasm, isWriterWasmResult, type PdfWriterWasmOwner } from './wasm-modules.ts'
import { encodePdfTitle } from '../features/import-export/pdf/pdf-title-input.ts'
import { isWasmRecord, requireWasmTaskControl, matchesWasmTaskControl, requireIndependentOutput, readBoundaryCopyStats,
  requireMatchingWasmResult, serializeWasmError, WasmProtocolError, type WasmTaskControl } from '../platform/wasm/task-protocol.ts'

function isPdfOwner(value: unknown): value is PdfWriterWasmOwner {
  return isWasmRecord(value) && typeof value.progress === 'function' && typeof value.append_page === 'function'
    && typeof value.finish === 'function' && typeof value.free === 'function'
}
const scope = self as unknown as { onmessage: ((event: MessageEvent<unknown>) => void) | null; postMessage(value: PdfWriterResponse, transfer?: Transferable[]): void }
let context: WasmTaskControl | undefined, owner: PdfWriterWasmOwner | undefined, memory: WebAssembly.Memory | undefined
let busy = false, pages = 0, inputBytes = 0, titleBytes = 0, peak = 0, started = 0
const dispose = () => { const releasing = owner; owner = undefined; memory = undefined; releasing?.free() }

async function handle(request: PdfWriterRequest): Promise<void> {
  if (busy) throw new WasmProtocolError('EXPORT_BUSY', 'PDF 写出器仍在准备上一页。')
  busy = true
  try {
    if (request.type === 'begin') {
      if (context || owner) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'PDF 写出器不能重用另一个任务身份。')
      context = request.context; started = performance.now(); titleBytes = pdfTitleByteLength(request.title)
      if (titleBytes > context.budget.maxInputBytes) throw new WasmProtocolError('WASM_MEMORY_LIMIT', 'PDF 标题超过输入预算。')
      const loaded = await loadWriterWasm(request.moduleUrl)
      const title = encodePdfTitle(request.title, context.budget)
      const value: unknown = loaded.module.create_pdf_writer_utf8(context, title)
      if (!isPdfOwner(value)) throw new WasmProtocolError('WASM_API_MISSING', 'PDF 写出器没有返回可释放的页流所有者。')
      owner = value; memory = loaded.memory
      const progress = owner.progress()
      if (!isPdfWriterProgress(progress, context.budget.maxWorkingBytes) || progress.pages !== 0 || progress.inputBytes !== titleBytes) {
        throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'PDF 初始页流计量无效。')
      }
      inputBytes = titleBytes; peak = progress.peakWorkingBytes
      scope.postMessage({ type: 'ready', context, progress }); return
    }
    if (!context || !owner || !memory || !matchesWasmTaskControl(request.context, context)) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'PDF 页任务缺少匹配的所有者。')
    if (request.type === 'page') {
      if (!isPdfPageGeometry(request.page) || request.page.index !== pages || !(request.bytes instanceof Uint8Array)
        || !(request.bytes.buffer instanceof ArrayBuffer) || request.bytes.byteOffset !== 0 || request.bytes.byteLength !== request.bytes.buffer.byteLength
        || !request.bytes.byteLength || inputBytes + request.bytes.byteLength > context.budget.maxInputBytes) throw new WasmProtocolError('WASM_CONTROL_INVALID', 'PDF 页序号、尺寸或转交缓冲区无效。')
      const value = owner.append_page(request.page, request.bytes), nextBytes = inputBytes + request.bytes.byteLength
      if (!isPdfWriterProgress(value, context.budget.maxWorkingBytes) || value.pages !== pages + 1
        || value.inputBytes !== nextBytes || value.peakWorkingBytes < peak) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'PDF 页写出进度与实际缓冲区不一致。')
      inputBytes = nextBytes; pages++; peak = value.peakWorkingBytes
      scope.postMessage({ type: 'page', context, progress: value }); return
    }
    const result: unknown = owner.finish()
    if (!isWriterWasmResult(result)) throw new WasmProtocolError('WASM_API_MISSING', 'PDF 结果缺少协议 2 所有权接口。')
    try {
      const bytes = result.copy_bytes(), buffer = requireIndependentOutput(bytes, memory)
      const metadata = requireMatchingWasmResult(result.metadata(), context), boundary = readBoundaryCopyStats(metadata.transfer)
      if (metadata.byteLength !== bytes.byteLength || bytes.byteLength > context.budget.maxOutputBytes || boundary.inputCopies !== pages + (titleBytes > 0 ? 1 : 0)
        || boundary.inputBytes !== inputBytes || boundary.outputCopies !== 1 || boundary.outputBytes !== bytes.byteLength || boundary.jsonConversions !== 0) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'PDF 结果或实际复制计量无效。')
      scope.postMessage({ type: 'success', context, bytes, metrics: { elapsedMs: performance.now() - started, boundary,
        encoding: { utf8Conversions: 1, utf8Bytes: titleBytes },
        transport: { inputTransfers: pages, inputBytes: inputBytes - titleBytes, outputTransfers: 1, outputBytes: bytes.byteLength, structuredResultMessages: pages + 1 } } }, [buffer])
    } finally { try { result.free() } finally { dispose() } }
  } finally { busy = false }
}

scope.onmessage = ({ data }) => {
  let requestContext: WasmTaskControl | undefined
  try {
    if (!isPdfPlainRecord(data) || !['begin', 'page', 'finish'].includes(String(data.type))
      || Object.keys(data).some(key => !(data.type === 'begin' ? ['type', 'context', 'moduleUrl', 'title']
        : data.type === 'page' ? ['type', 'context', 'page', 'bytes'] : ['type', 'context']).includes(key))) {
      throw new WasmProtocolError('WASM_CONTROL_INVALID', 'PDF 请求类型或字段无效。')
    }
    requestContext = requireWasmTaskControl(data.context, 'export')
    let request: PdfWriterRequest
    if (data.type === 'begin') {
      if (typeof data.moduleUrl !== 'string' || !data.moduleUrl.trim() || typeof data.title !== 'string') throw new WasmProtocolError('WASM_CONTROL_INVALID', 'PDF 模块或标题无效。')
      pdfTitleByteLength(data.title)
      request = { type: 'begin', context: requestContext, moduleUrl: data.moduleUrl, title: data.title }
    } else if (data.type === 'page') {
      if (!isPdfPageGeometry(data.page) || !(data.bytes instanceof Uint8Array)) throw new WasmProtocolError('WASM_CONTROL_INVALID', 'PDF 页数据无效。')
      request = { type: 'page', context: requestContext, page: data.page, bytes: data.bytes }
    } else request = { type: 'finish', context: requestContext }
    void handle(request).catch(error => { dispose(); scope.postMessage({ type: 'error', context: requestContext,
      error: serializeWasmError(error, { code: 'EXPORT_FAILED', message: 'PDF 写出失败。' }) }) })
  } catch (error) { dispose(); scope.postMessage({ type: 'error', context: requestContext,
    error: serializeWasmError(error, { code: 'EXPORT_FAILED', message: 'PDF 写出失败。' }) }) }
}
