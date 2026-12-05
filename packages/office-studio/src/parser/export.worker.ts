import { isExportWarnings } from './export-contracts.ts'
import type { ExportRequest, ExportResponse } from './export-contracts.ts'
import { isWriterWasmResult, loadWriterWasm } from './wasm-modules.ts'
import {
  isWasmRecord, readBoundaryCopyStats, requireIndependentOutput, requireMatchingWasmResult,
  requireWasmTaskControl, serializeWasmError, WasmProtocolError,
} from '../platform/wasm/task-protocol.ts'
import type { WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import { workbookWithOfficeShapeGeometry } from '../features/sheet-drawings/sheet-shape-office-export.ts'
import type { WorkbookModel } from '../domain/model.ts'
import type { DocumentModel } from '../domain/model.ts'
import { documentWithOfficeShapeGeometry } from '../features/document/shapes/document-shape-office-export.ts'
import { workbookWithNativePivotCharts } from '../features/pivot/services/pivot-chart-native-export.ts'
import { writerSnapshotBytes } from '../platform/wasm/snapshot-budget.ts'

const scope = self as unknown as {
  postMessage(message: ExportResponse, transfer?: Transferable[]): void
  onmessage: ((event: MessageEvent<unknown>) => void) | null
}
let loading: ReturnType<typeof loadWriterWasm> | undefined
let moduleUrl: string | undefined
let active: WasmTaskControl | undefined
const failure = (error: unknown) => serializeWasmError(error, { code: 'EXPORT_FAILED', message: 'Office 文件写出失败' })

async function write(request: ExportRequest): Promise<void> {
  const context = request.context
  if (active) {
    scope.postMessage({ context, type: 'error', error: { code: 'EXPORT_BUSY', message: '写出器正在执行其他任务' } })
    return
  }
  active = context
  const started = performance.now()
  const progress = (stage: 'loading' | 'writing', message: string) =>
    scope.postMessage({ context, type: 'progress', progress: { stage, message } })
  try {
    const originalUtf8Bytes = writerSnapshotBytes(request.data, context.budget)
    progress('loading', '正在加载 Office 写出器')
    if (moduleUrl !== undefined && moduleUrl !== request.moduleUrl) {
      throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', '同一写出 Worker 不能切换 WASM 模块')
    }
    moduleUrl = request.moduleUrl
    loading ??= loadWriterWasm(request.moduleUrl).catch((error: unknown) => { loading = undefined; throw error })
    const writer = await loading
    progress('writing', '正在生成 ' + request.options.format.toUpperCase() + ' 文件')
    // Geometry evaluation runs in this cancellable writer Worker. It shares the
    // editor's one preset/SVG evaluator; Rust only maps the numeric native DTO.
    let data = request.data, preparationConversions = 0
    if (request.prepareNativeSnapshot) {
      preparationConversions++
      if (request.kind === 'workbook') {
        const model = JSON.parse(request.data) as WorkbookModel
        const pivots = workbookWithNativePivotCharts(model)
        const output = model.sheets.some(sheet => sheet.shapes?.length || sheet.images?.length) ? workbookWithOfficeShapeGeometry(pivots) : pivots
        if (output !== model) {
          data = JSON.stringify(output)
          preparationConversions++
        }
      } else {
        const model = JSON.parse(request.data) as DocumentModel
        const output = documentWithOfficeShapeGeometry(model)
        if (output !== model) {
          data = JSON.stringify(output)
          preparationConversions++
        }
      }
    }
    // Native geometry adaptation may enlarge the snapshot. Budget the JS
    // encoding and retained WASM copy before allocating either buffer.
    const inputBytes = data === request.data ? originalUtf8Bytes : writerSnapshotBytes(data, context.budget, request.data.length)
    let encoded: Uint8Array
    try { encoded = new TextEncoder().encode(data) }
    catch (error) { throw new WasmProtocolError('WASM_MEMORY_LIMIT', '无法分配 Office 快照 UTF-8 输入', String(error)) }
    if (encoded.byteLength !== inputBytes) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Office 快照 UTF-8 长度与预算不符')
    const result: unknown = await writer.module.write_office_utf8(request.kind, encoded, context, request.options)
    if (!isWriterWasmResult(result)) throw new WasmProtocolError('WASM_API_MISSING', '写出器返回的结果缺少协议 2 所有权接口')
    try {
      const bytes = result.copy_bytes()
      if (!(bytes instanceof Uint8Array) || !bytes.byteLength) throw new WasmProtocolError('EXPORT_EMPTY_RESULT', '写出器没有生成文件内容')
      const buffer = requireIndependentOutput(bytes, writer.memory)
      // copy_bytes owns its temporary view internally. Metadata may allocate
      // safely because only an independent JS buffer remains here.
      const metadata = requireMatchingWasmResult(result.metadata(), context)
      const boundary = readBoundaryCopyStats(metadata.transfer)
      if (metadata.byteLength !== bytes.byteLength || bytes.byteLength > context.budget.maxOutputBytes
        || boundary.inputCopies !== Number(inputBytes > 0) || boundary.inputBytes !== inputBytes
        || boundary.outputCopies !== 1 || boundary.outputBytes !== bytes.byteLength
        || boundary.jsonConversions !== 1 || !isExportWarnings(metadata.warnings)) {
        throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', '写出结果的长度、警告或复制统计不匹配')
      }
      scope.postMessage({ context, type: 'success', bytes, warnings: metadata.warnings, metrics: {
        elapsedMs: performance.now() - started, boundary: { ...boundary, jsonConversions: boundary.jsonConversions + preparationConversions },
        encoding: { utf8Conversions: 1, utf8Bytes: inputBytes },
        transport: { inputTransfers: 0, inputBytes: 0, outputTransfers: 1,
          outputBytes: bytes.byteLength, structuredResultMessages: 0 },
      } }, [buffer])
    } finally { result.free() }
  } catch (error: unknown) {
    scope.postMessage({ context, type: 'error', error: failure(error) })
  } finally { active = undefined }
}

scope.onmessage = ({ data }) => {
  let context: WasmTaskControl | undefined
  try {
    if (!isWasmRecord(data) || data.type !== 'export') throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', '写出请求必须使用协议 2')
    context = requireWasmTaskControl(data.context, 'export')
    if ((data.kind !== 'workbook' && data.kind !== 'document') || typeof data.data !== 'string'
      || typeof data.prepareNativeSnapshot !== 'boolean' || typeof data.moduleUrl !== 'string' || !data.moduleUrl.trim() || !isWasmRecord(data.options)
      || data.options.sheetId !== undefined && (data.kind !== 'workbook' || typeof data.options.sheetId !== 'string' || !data.options.sheetId)) {
      throw new WasmProtocolError('WASM_CONTROL_INVALID', '写出请求的模型或模块地址无效')
    }
    const format = data.options.format
    if (format !== 'xlsx' && format !== 'csv' && format !== 'tsv' && format !== 'docx'
      || (data.kind === 'document') !== (format === 'docx')
      || data.prepareNativeSnapshot && format !== 'xlsx' && format !== 'docx') {
      throw new WasmProtocolError('WASM_CONTROL_INVALID', '写出格式无效')
    }
    void write({ type: 'export', context, kind: data.kind, data: data.data, prepareNativeSnapshot: data.prepareNativeSnapshot,
      moduleUrl: data.moduleUrl, options: { format, ...(typeof data.options.sheetId === 'string' ? { sheetId: data.options.sheetId } : {}) } })
  } catch (error) {
    const errorData = failure(error)
    scope.postMessage(context ? { type: 'error', context, error: errorData } : { type: 'protocol-error', error: errorData })
  }
}
