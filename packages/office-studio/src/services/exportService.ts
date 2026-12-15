import type { DocumentModel, OfficeKind, WorkbookModel } from '../domain/model.ts'
import { isExportWarnings, needsNativeWriterSnapshot } from '../parser/export-contracts.ts'
import type { ExportOutcome, ExportProgress, ExportRequest, OfficeExportFormat } from '../parser/export-contracts.ts'
import { assertWorkbookConditionalFormatBudget } from '../features/conditional-formatting/conditional-format-workbook-budget.ts'
import {
  createWasmTaskControl, isWasmErrorData, isWasmRecord, isWasmTaskMetrics, matchesWasmTaskControl, serializeWasmError,
} from '../platform/wasm/task-protocol.ts'
import type { WasmTaskBudget, WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import { writerSnapshotByteLimit } from '../platform/wasm/snapshot-budget.ts'
import { workbookTableThemeExportContext } from '../features/sheet-tables/sheet-table-export-context.ts'
import { prepareDocumentCodeTabExport } from '../features/document/services/document-code-tab-export.ts'
import { prepareDocumentTocTabExport } from '../features/document/services/document-toc-tab-export.ts'
import { prepareDocumentMathExportSources } from '../features/document/latex/latex-math-export.ts'
import { cloneModel } from '../domain/serialization.ts'
import type { SheetWatermarkUser } from '../domain/sheet-watermark.ts'
import { prepareSheetWatermarkExport, type SheetWatermarkExportWorkbook } from '../features/sheet-watermark/sheet-watermark-export.ts'
import { normalizeSheetWatermarkUser } from '../features/sheet-watermark/sheet-watermark-model.ts'
import { prepareDocumentWatermarkExport, type DocumentWatermarkExportModel } from '../features/document/watermark/document-watermark-export.ts'
import type { ChartThemeRegistry } from '../features/charts/chart-theme-registry'
import { materializeOfficeChartThemes } from './office-chart-theme-export'
import { prepareSheetCellImageExport } from './office-sheet-cell-images-export.ts'
import { exportOfficePdf, type OfficePdfOptions } from './office-pdf-export.ts'
import { prepareOfficeOleModel, type OfficeOleAttachmentIo } from '../features/attachments/office-ole-io'

export interface ExportOptions {
  computeClientFactory?: () => import('../compute/client.ts').OfficeComputeClient
  auxiliaryWorkers?: (kind: import('../api/office-platform-services.ts').OfficeAuxiliaryWorkerKind) => Worker
  format?: OfficeExportFormat
  sheetId?: string
  oleAttachmentSource?: 'original' | 'online'
  attachmentIo?: OfficeOleAttachmentIo
  defaultNoteSize?: import('../features/sheet-workbench/sheet-note-options.ts').SheetNoteSize
  chartThemes?: ChartThemeRegistry
  onProgress?: (progress: ExportProgress) => void
  timeoutMs?: number
  signal?: AbortSignal
  modelRevision?: number
  budget?: Partial<WasmTaskBudget>
  isCurrent?: (context: WasmTaskControl) => boolean
  /** The same real user fields used by the editor watermark renderer. */
  watermarkUser?: SheetWatermarkUser
  userId?: string
  locale?: string
  pdf?: OfficePdfOptions
  instanceDocumentWatermark?: import('../domain/sheet-watermark.ts').SheetWatermarkModel | null
}
export class OfficeExportError extends Error {
  readonly code: string
  readonly details?: string
  constructor(code: string, message: string, details?: string) {
    super(message); this.code = code; this.details = details; this.name = 'OfficeExportError'
  }
}
interface PendingExport {
  context: WasmTaskControl
  options: ExportOptions
  startedAt: number
  resolve(outcome: ExportOutcome): void
  reject(error: OfficeExportError): void
  release(): void
}
export interface OfficeWriterClient {
  exportModel(kind: OfficeKind, model: WorkbookModel | DocumentModel, options?: ExportOptions): Promise<ExportOutcome>
  dispose(): void
}
/** An owner contains both preparation and Worker state. Closing one document
 * or instance must not interrupt another owner's PDF or Office export. */
export function createOfficeWriterClient(): OfficeWriterClient {
let disposed = false
let worker: Worker | undefined
let pending: PendingExport | undefined
let exportGeneration = 0
let exportPreparation: AbortController | undefined

function exportFailure(error: unknown): OfficeExportError {
  if (error instanceof OfficeExportError) return error
  const data = serializeWasmError(error, { code: 'EXPORT_FAILED', message: 'Office 文件导出失败' })
  return new OfficeExportError(data.code, data.message, data.details ?? undefined)
}
function fail(error: OfficeExportError, expected?: PendingExport): void {
  if (expected && pending !== expected) return
  const task = pending
  pending = undefined
  if (worker) { worker.onmessage = null; worker.onerror = null; worker.onmessageerror = null; worker.terminate() }
  worker = undefined
  task?.release(); task?.reject(error)
}
function current(task: PendingExport): boolean {
  return pending === task && !task.options.signal?.aborted && (task.options.isCurrent?.(task.context) ?? true)
}
function acceptMessage(data: unknown): void {
  const task = pending
  if (!task) return
  try {
    if (!isWasmRecord(data)) throw new OfficeExportError('WASM_PROTOCOL_MISMATCH', '写出 Worker 消息结构无效')
    if (data.type === 'protocol-error') {
      if (!isWasmErrorData(data.error)) throw new OfficeExportError('WASM_PROTOCOL_MISMATCH', '写出错误结构无效')
      fail(exportFailure(data.error), task); return
    }
    if (isWasmRecord(data.context) && typeof data.context.requestId === 'string'
      && data.context.requestId !== task.context.requestId) return
    if (!matchesWasmTaskControl(data.context, task.context)) throw new OfficeExportError('WASM_PROTOCOL_MISMATCH', '写出任务身份或版本不匹配')
    if (!current(task)) { fail(new OfficeExportError('EXPORT_STALE_RESULT', '文档已变化，旧导出结果已丢弃'), task); return }
    if (data.type === 'progress') {
      if (!isWasmRecord(data.progress) || (data.progress.stage !== 'loading' && data.progress.stage !== 'writing')
        || typeof data.progress.message !== 'string') throw new OfficeExportError('WASM_PROTOCOL_MISMATCH', '写出阶段消息无效')
      task.options.onProgress?.({ stage: data.progress.stage, message: data.progress.message }); return
    }
    if (data.type === 'error') {
      if (!isWasmErrorData(data.error)) throw new OfficeExportError('WASM_PROTOCOL_MISMATCH', '写出错误结构无效')
      const error = exportFailure(data.error)
      if (error.code === 'WASM_TRAP') { fail(error, task); return }
      pending = undefined; task.release(); task.reject(error); return
    }
    if (data.type !== 'success' || !(data.bytes instanceof Uint8Array) || !data.bytes.byteLength
      || !(data.bytes.buffer instanceof ArrayBuffer) || data.bytes.byteOffset !== 0
      || data.bytes.byteLength !== data.bytes.buffer.byteLength || data.bytes.byteLength > task.context.budget.maxOutputBytes
      || !isExportWarnings(data.warnings) || !isWasmTaskMetrics(data.metrics)
      || data.metrics.boundary.outputCopies !== 1 || data.metrics.boundary.outputBytes !== data.bytes.byteLength
      || data.metrics.transport.outputTransfers !== 1 || data.metrics.transport.outputBytes !== data.bytes.byteLength
      || data.metrics.transport.inputTransfers !== 0) {
      throw new OfficeExportError('WASM_PROTOCOL_MISMATCH', '写出结果、警告或任务计量不匹配')
    }
    const outcome: ExportOutcome = { bytes: data.bytes, warnings: data.warnings, context: task.context,
      metrics: { ...data.metrics, totalMs: performance.now() - task.startedAt } }
    pending = undefined; task.release(); task.resolve(outcome)
  } catch (error) { fail(exportFailure(error), task) }
}
function ensureWorker(): Worker {
  if (worker) return worker
  const instance = new Worker(new URL('../parser/export.worker.ts', import.meta.url), { type: 'module', name: 'office-writer' })
  worker = instance
  instance.onmessage = ({ data }: MessageEvent<unknown>) => { if (worker === instance) acceptMessage(data) }
  instance.onerror = (event) => { if (worker === instance) fail(new OfficeExportError('EXPORT_WORKER_FAILED', 'Office 写出任务异常：' + event.message)) }
  instance.onmessageerror = () => { if (worker === instance) fail(new OfficeExportError('EXPORT_MESSAGE_FAILED', 'Office 写出结果无法传输')) }
  return instance
}

async function exportModel(kind: OfficeKind, model: WorkbookModel | DocumentModel, options: ExportOptions = {}): Promise<ExportOutcome> {
  if (disposed) throw new OfficeExportError('DISPOSED', 'Office 写出器已释放')
  if (model.kind !== kind) throw new OfficeExportError('EXPORT_INVALID_INPUT', '导出类型与当前模型不一致')
  const format = options.format ?? (kind === 'workbook' ? 'xlsx' : 'docx')
  if (kind === 'workbook' ? !['xlsx', 'csv', 'tsv', 'pdf'].includes(format) : !['docx', 'pdf'].includes(format)) throw new OfficeExportError('EXPORT_INVALID_INPUT', '导出格式与当前模型不一致')
  if (options.sheetId !== undefined && (model.kind !== 'workbook' || !model.sheets.some(sheet => sheet.id === options.sheetId))) throw new OfficeExportError('EXPORT_INVALID_INPUT', '导出工作表不存在')
  if (options.oleAttachmentSource !== undefined && options.oleAttachmentSource !== 'original' && options.oleAttachmentSource !== 'online') throw new OfficeExportError('EXPORT_INVALID_INPUT', '嵌入附件导出来源无效')
  const themeRevision = options.chartThemes?.revision.value, callerCurrent = options.isCurrent
  options = { ...options, isCurrent: context => options.chartThemes?.revision.value === themeRevision && (callerCurrent?.(context) ?? true) }
  if (options.signal?.aborted) throw new OfficeExportError('CANCELLED', 'Office 文件导出已取消')
  const timeoutMs = options.timeoutMs ?? 120_000
  if (!Number.isFinite(timeoutMs) || timeoutMs <= 0 || timeoutMs > 2_147_483_647) throw new OfficeExportError('EXPORT_INVALID_TIMEOUT', '写出超时时间无效')
  if (model.kind === 'workbook') assertWorkbookConditionalFormatBudget(model.sheets)
  const requestId = crypto.randomUUID()
  let context: WasmTaskControl
  try { context = createWasmTaskControl('export', requestId, model.id ?? requestId, options.modelRevision ?? 0, options.budget) }
  catch (error) { throw exportFailure(error) }
  if (options.isCurrent && !options.isCurrent(context)) throw new OfficeExportError('EXPORT_STALE_RESULT', '文档版本已失效')
  const startedAt = performance.now()
  const generation = ++exportGeneration
  exportPreparation?.abort(); exportPreparation = undefined
  if (pending) fail(new OfficeExportError('CANCELLED', '已被新的导出任务替代'))
  if (format === 'pdf') {
    const controller = new AbortController(), abort = () => controller.abort()
    exportPreparation = controller
    let timedOut = false, preparationFailure: OfficeExportError | undefined
    const check = () => {
      if (preparationFailure) throw preparationFailure
      if (generation !== exportGeneration) throw new OfficeExportError('CANCELLED', '已被新的导出任务替代')
      if (timedOut || performance.now() - startedAt >= timeoutMs) throw new OfficeExportError('EXPORT_TIMEOUT', 'PDF 导出超过整体截止时间')
      if (options.signal?.aborted || controller.signal.aborted) throw new OfficeExportError('CANCELLED', 'PDF 导出已取消')
      if (options.isCurrent?.(context) === false) throw new OfficeExportError('EXPORT_STALE_RESULT', 'PDF 来源内容、主题或权限已变化')
    }
    options.signal?.addEventListener('abort', abort, { once: true })
    const timeout = setTimeout(() => { timedOut = true; controller.abort() }, timeoutMs)
    const validity = setInterval(() => { try { check() } catch (error) { preparationFailure = exportFailure(error); controller.abort() } }, 50)
    try {
      check()
      const detached = cloneModel(model); check()
      return await exportOfficePdf(detached, { ...options, signal: controller.signal }, context, startedAt + timeoutMs, check)
    } catch (error) { check(); throw exportFailure(error) }
    finally { clearTimeout(timeout); clearInterval(validity); options.signal?.removeEventListener('abort', abort); if (exportPreparation === controller) exportPreparation = undefined }
  }
  let candidate: WorkbookModel | DocumentModel = model
  if (model.kind === 'workbook') {
    const { officeSheetWatermarkTile: _old, ...author } = model as SheetWatermarkExportWorkbook
    candidate = author
  } else {
    const { officeDocumentWatermarkTiles: _old, ...author } = model as DocumentWatermarkExportModel
    candidate = author
  }
  if (format === 'docx' || format === 'xlsx') {
    const controller = new AbortController(), abort = () => controller.abort()
    let timedOut = false
    let preparationFailure: OfficeExportError | undefined
    exportPreparation = controller
    options.signal?.addEventListener('abort', abort, { once: true })
    const timeout = setTimeout(() => { timedOut = true; controller.abort() }, timeoutMs)
    const checkPreparation = (): void => {
      if (preparationFailure) throw preparationFailure
      if (generation !== exportGeneration) throw new OfficeExportError('CANCELLED', '已被新的导出任务替代')
      if (timedOut || performance.now() - startedAt >= timeoutMs) throw new OfficeExportError('EXPORT_TIMEOUT', 'Office 文件导出准备超时')
      if (options.signal?.aborted || controller.signal.aborted) throw new OfficeExportError('CANCELLED', 'Office 文件导出已取消')
      if (options.isCurrent?.(context) === false) throw new OfficeExportError('EXPORT_STALE_RESULT', '准备快照期间文档已变化')
    }
    const validity = setInterval(() => {
      try { checkPreparation() }
      catch (error) { preparationFailure = exportFailure(error); controller.abort() }
    }, 50)
    try {
      checkPreparation()
      const watermarkUser = options.watermarkUser === undefined ? undefined : normalizeSheetWatermarkUser(options.watermarkUser)
      // Capture all content before yielding for fonts/network/raster work.
      // The caller may retain and edit its live model while preparation awaits.
      const detached = await prepareOfficeOleModel(candidate, 'native', options.attachmentIo, undefined, controller.signal)
      checkPreparation()
      options.onProgress?.({ stage: 'loading', message: detached.kind === 'workbook' ? '正在准备工作表图片与水印' : '正在准备文档字体' })
      checkPreparation()
      const preparationOptions = { computeClientFactory: options.computeClientFactory,
        mathWorkerFactory: options.auxiliaryWorkers && (() => options.auxiliaryWorkers!('documentMath')),
        paginationWorkerFactory: options.auxiliaryWorkers && (() => options.auxiliaryWorkers!('documentPagination')),
        signal: controller.signal, deadline: startedAt + timeoutMs,
        isCurrent: () => { checkPreparation(); return true }, maxWorkingBytes: context.budget.maxWorkingBytes }
      if (detached.kind === 'document') {
        const measured = await prepareDocumentCodeTabExport(detached, { ...preparationOptions, requestId })
        checkPreparation()
        const withTocTabs = await prepareDocumentTocTabExport(measured, { ...preparationOptions, requestId,
          documentId: context.unitId, modelRevision: context.baseRevision })
        checkPreparation()
        await prepareDocumentMathExportSources(withTocTabs, { ...preparationOptions, documentId: context.unitId, modelRevision: context.baseRevision })
        checkPreparation()
        candidate = await prepareDocumentWatermarkExport(withTocTabs, { ...preparationOptions, user: watermarkUser })
      } else {
        const watermarked = await prepareSheetWatermarkExport(detached, { ...preparationOptions, user: watermarkUser })
        checkPreparation()
        candidate = await prepareSheetCellImageExport(watermarked, preparationOptions)
      }
      checkPreparation()
    } catch (error) { checkPreparation(); throw exportFailure(error) }
    finally {
      clearTimeout(timeout); clearInterval(validity); options.signal?.removeEventListener('abort', abort)
      if (exportPreparation === controller) exportPreparation = undefined
    }
  }
  if (generation !== exportGeneration) throw new OfficeExportError('CANCELLED', '已被新的导出任务替代')
  if (options.chartThemes && (format === 'xlsx' || format === 'docx')) candidate = materializeOfficeChartThemes(candidate, options.chartThemes)
  const writerModel = candidate.kind === 'workbook' ? workbookTableThemeExportContext(candidate) : candidate
  const prepareNativeSnapshot = needsNativeWriterSnapshot(writerModel, format)
  const snapshot = JSON.stringify(writerModel)
  // The worker performs the exact UTF-8 budget check before allocating bytes.
  try { writerSnapshotByteLimit(snapshot.length, context.budget) }
  catch (error) { throw exportFailure(error) }
  if (options.isCurrent && !options.isCurrent(context)) throw new OfficeExportError('EXPORT_STALE_RESULT', '准备快照期间文档已变化')
  if (options.signal?.aborted) throw new OfficeExportError('CANCELLED', 'Office 文件导出已取消')
  if (pending) fail(new OfficeExportError('CANCELLED', '已被新的导出任务替代'))
  return new Promise<ExportOutcome>((resolve, reject) => {
    const task: PendingExport = { context, options: { ...options }, startedAt, resolve, reject, release: () => {
      clearTimeout(timeout); options.signal?.removeEventListener('abort', abort)
    } }
    const abort = () => fail(new OfficeExportError('CANCELLED', 'Office 文件导出已取消'), task)
    const remaining = timeoutMs - (performance.now() - startedAt)
    const timeout = setTimeout(() => fail(new OfficeExportError('EXPORT_TIMEOUT', 'Office 文件导出超时'), task), Math.max(0, remaining))
    pending = task
    options.signal?.addEventListener('abort', abort, { once: true })
    if (options.signal?.aborted) { abort(); return }
    if (remaining <= 0) { fail(new OfficeExportError('EXPORT_TIMEOUT', 'Office 文件导出超时'), task); return }
    try {
      const request: ExportRequest = { type: 'export', context, kind, data: snapshot, prepareNativeSnapshot,
        options: { format, ...(options.sheetId === undefined ? {} : { sheetId: options.sheetId }) },
        moduleUrl: new URL(import.meta.env.BASE_URL + 'wasm-writer/office_writer.js', window.location.href).href }
      ensureWorker().postMessage(request)
    } catch (error) { fail(exportFailure(error), task) }
  })
}
return { exportModel, dispose() {
  if (disposed) return
  disposed = true
  exportGeneration++; exportPreparation?.abort(); exportPreparation = undefined
  fail(new OfficeExportError('CANCELLED', 'Office 写出器已关闭'))
} }
}
// Standalone exports retain the established reset/supersede contract. Instance
// commands bind their own factory and never use this owner.
let applicationWriter = createOfficeWriterClient()
export function exportOfficeModel(kind: OfficeKind, model: WorkbookModel | DocumentModel, options: ExportOptions = {}): Promise<ExportOutcome> {
  return applicationWriter.exportModel(kind, model, options)
}
export function resetOfficeWriter(): void { applicationWriter.dispose(); applicationWriter = createOfficeWriterClient() }

export function officeDownloadName(model: WorkbookModel | DocumentModel, kind: OfficeKind): string {
  const base = model.name.replace(/\.[^.]+$/, '') || (kind === 'workbook' ? '未命名工作簿' : '未命名文档')
  return base + (kind === 'workbook' ? '.xlsx' : '.docx')
}
export function downloadOfficeBytes(bytes: Uint8Array, fileName: string, kind: OfficeKind, format?: OfficeExportFormat): void {
  const mime = format === 'pdf' ? 'application/pdf' : kind === 'workbook'
    ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  let buffer: ArrayBuffer
  if (bytes.buffer instanceof ArrayBuffer && bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength) buffer = bytes.buffer
  else { const owned = new Uint8Array(bytes.byteLength); owned.set(bytes); buffer = owned.buffer }
  // Blob takes its own immutable snapshot; it is a separate browser boundary.
  const blob = new Blob([buffer], { type: mime })
  const url = URL.createObjectURL(blob)
  const anchor = document.createElement('a')
  anchor.href = url; anchor.download = fileName; anchor.click()
  window.setTimeout(() => URL.revokeObjectURL(url), 1000)
}
