import type { OfficeStudio } from './office-studio'
import type { DocumentModel, WorkbookModel } from '../domain/model'
import type { UniverDocumentData } from './document-snapshot-types'
import type { UniverWorkbookData } from '../features/sheet-images/sheet-image-public'
import { documentFromInput, workbookFromInput, type DocumentInput, type WorkbookInput } from './model-utils'
import { documentToPublicSnapshot } from './document-output'
import { workbookToPublicSnapshot } from './workbook-snapshot'
import { prepareDocumentSnapshotInput } from '../features/document/services/document-snapshot-preparation'
import { prepareWorkbookSheetImageInput } from '../features/sheet-images/sheet-image-input-preparation'
import type { ImportOptions, OfficeParserClient } from '../services/wasmAdapter'
import { DEFAULT_WASM_TASK_BUDGET } from '../platform/wasm/task-protocol'
import { OFFICE_EXPORT_COMMANDS, type OfficeExportCommandInput } from './office-export-commands'
import type { ExportOutcome } from '../parser/export-contracts'
import { captureOfficeEmbedSnapshot } from '../features/embedding/office-embed-runtime'
import { officeServerPluginForUnit } from '../features/collaboration/office-server-plugin'
import { assertDocumentSnapshotViewPermission } from './document-snapshot-permissions'
import { assertDocumentPermission } from '../features/document/permissions/document-permissions'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../features/sheet-protection/range-protection'
import { cloneModel } from '../domain/serialization'
import { documentDataToSnapshotJson, snapshotJsonToDocumentData, snapshotJsonToWorkbookData, workbookDataToSnapshotJson } from './office-snapshot-json'
import type { ExchangeFormat, IExchangeDocImportOption, IExchangeOleExportOption, ISnapshotBlockJson, ISnapshotBlockJsonResponse } from './office-conversion-types'
import { prepareOfficeOleModel } from '../features/attachments/office-ole-io'
import { officeOleServerIo } from '../features/attachments/office-ole-online'

export class OfficeConversionError extends Error {
  readonly code: string
  constructor(code: string, message: string, options?: ErrorOptions) { super(message, options); this.code = code; this.name = 'OfficeConversionError' }
}
interface ConversionTask { signal: AbortSignal; deadline: number; current(): void; remaining(): number }
const conversions = new WeakMap<OfficeStudio, OfficeConversionService>()
export function officeConversionFor(studio: OfficeStudio): OfficeConversionService {
  const owner = studio.authority
  let service = conversions.get(owner)
  if (!service) { service = new OfficeConversionService(owner); conversions.set(owner, service) }
  return service
}
function fileNameFromUrl(url: string, kind: 'workbook' | 'document', type: string): string {
  const encoded = new URL(url, typeof location === 'undefined' ? 'http://localhost/' : location.href).pathname.split('/').at(-1) ?? ''
  let name = encoded
  try { name = decodeURIComponent(encoded) } catch { /* A literal percent in a server filename does not invalidate its bytes. */ }
  name = name.replace(/[\\/\u0000-\u001f]/g, '_')
  if (/\.(xlsx|xls|xlsb|ods|csv|tsv|docx|doc|odt)$/i.test(name)) return name
  return kind === 'document' ? 'import.docx' : /tab-separated/i.test(type) ? 'import.tsv' : /csv/i.test(type) ? 'import.csv' : 'import.xlsx'
}
export async function readRemoteSource(source: string, task: Pick<ConversionTask, 'signal' | 'current'>,
  maximum: number): Promise<{ bytes: ArrayBuffer; type: string }> {
  task.current()
  const response = await fetch(source, { signal: task.signal })
  try { task.current() }
  catch (error) {
    await response.body?.cancel().catch(() => {})
    throw error
  }
  if (!response.ok) throw new OfficeConversionError('IMPORT_FETCH_FAILED', '无法读取 Office 文件（HTTP ' + response.status + '）。')
  const sizeLimit = () => new OfficeConversionError('WASM_MEMORY_LIMIT', '远程 Office 文件超过导入预算。')
  if (Number(response.headers.get('content-length') ?? 0) > maximum) {
    await response.body?.cancel().catch(() => {})
    throw sizeLimit()
  }
  const type = response.headers.get('content-type') ?? 'application/octet-stream'
  if (!response.body) {
    const bytes = await response.arrayBuffer()
    task.current()
    if (bytes.byteLength > maximum) throw sizeLimit()
    return { bytes, type }
  }
  const chunks: Uint8Array[] = []
  let size = 0
  const reader = response.body.getReader()
  try {
    while (true) {
      const next = await reader.read()
      task.current()
      if (next.done) break
      if (!next.value.byteLength) continue
      size += next.value.byteLength
      if (size > maximum) throw sizeLimit()
      chunks.push(next.value)
    }
  } catch (error) {
    await reader.cancel().catch(() => {})
    throw error
  } finally { reader.releaseLock() }
  const first = chunks[0]
  if (chunks.length === 1 && first && first.buffer instanceof ArrayBuffer && first.byteOffset === 0 && first.buffer.byteLength === size) {
    return { bytes: first.buffer, type }
  }
  const bytes = new Uint8Array(size)
  let offset = 0
  for (const chunk of chunks) {
    bytes.set(chunk, offset)
    offset += chunk.byteLength
  }
  return { bytes: bytes.buffer, type }
}

async function parseConversionSource(source: File | string, kind: 'workbook' | 'document', task: ConversionTask, options: ImportOptions, parser: OfficeParserClient) {
  task.current()
  const parseOptions = (): ImportOptions => ({ ...options, timeoutMs: task.remaining(), signal: task.signal,
    isCurrent: context => { task.current(); return options.isCurrent?.(context) ?? true } })
  if (typeof source !== 'string') {
    if (!(source instanceof File)) throw new TypeError('导入源必须是 File 或可读取的 URL。')
    return parser.parse(source, parseOptions())
  }
  const maximum = Math.min(options.budget?.maxInputBytes ?? DEFAULT_WASM_TASK_BUDGET.maxInputBytes,
    options.budget?.maxWorkingBytes ?? DEFAULT_WASM_TASK_BUDGET.maxWorkingBytes)
  if (!Number.isSafeInteger(maximum) || maximum < 1) throw new OfficeConversionError('WASM_MEMORY_LIMIT', '远程 Office 文件超过导入预算。')
  const { bytes, type } = await readRemoteSource(source, task, maximum)
  return parser.parse({ name: fileNameFromUrl(source, kind, type), size: bytes.byteLength, arrayBuffer: async () => bytes }, parseOptions())
}

/** Local Facade conversion owns cancellation and output permissions while
 * retaining the project's parser, normalizers and writer as the only engines. */
export class OfficeConversionService {
  private readonly tasks = new Set<AbortController>()
  private readonly subscription: { dispose(): void }
  private readonly studio: OfficeStudio
  constructor(studio: OfficeStudio) {
    this.studio = studio
    this.subscription = studio.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') this.dispose() })
  }
  private async run<T>(options: { signal?: AbortSignal; timeoutMs?: number }, operation: (task: ConversionTask) => Promise<T>, unitId?: string): Promise<T> {
    const timeoutMs = options.timeoutMs ?? 120_000
    if (!Number.isFinite(timeoutMs) || timeoutMs <= 0 || timeoutMs > 2_147_483_647) throw new OfficeConversionError('CONVERSION_INVALID_TIMEOUT', '转换超时时间无效。')
    const deadline = performance.now() + timeoutMs
    const controller = new AbortController(), userId = this.studio.currentUserId, abort = () => controller.abort()
    const initialUnit = unitId ? this.studio.getWorkbookModel(unitId) ?? this.studio.getDocumentModel(unitId) : undefined
    if (unitId && !initialUnit) throw new OfficeConversionError('UNIT_NOT_FOUND', '转换文档不存在。')
    const historyGeneration = unitId ? this.studio.editor.history.captureSavepoint(unitId).generation : undefined
    const historyOwner = unitId ? this.studio.editor.history.units[unitId] : undefined
    let stale: OfficeConversionError | undefined, timedOut = false
    const task: ConversionTask = { signal: controller.signal, deadline, remaining: () => Math.max(1, deadline - performance.now()), current: () => {
      if (timedOut || performance.now() >= deadline) throw new OfficeConversionError('CONVERSION_TIMEOUT', 'Office 转换超时。')
      if (stale) throw stale
      if (this.studio.isDisposed) throw new OfficeConversionError('DISPOSED', '转换工作台已释放。')
      if (controller.signal.aborted) throw new OfficeConversionError('CANCELLED', 'Office 转换已取消。')
      if (this.studio.currentUserId !== userId) throw new OfficeConversionError('CONVERSION_STALE', 'Office 转换的用户已变化。')
      if (unitId) {
        const live = this.studio.getWorkbookModel(unitId) ?? this.studio.getDocumentModel(unitId)
        if (!live || live.kind !== initialUnit?.kind || this.studio.editor.history.units[unitId] !== historyOwner
          || this.studio.editor.history.captureSavepoint(unitId).generation !== historyGeneration) throw new OfficeConversionError('CONVERSION_STALE', '转换文档已关闭或替换。')
      }
    } }
    const timeout = setTimeout(() => { timedOut = true; controller.abort() }, timeoutMs)
    const validity = setInterval(() => { try { task.current() } catch (error) { stale = error instanceof OfficeConversionError ? error : new OfficeConversionError('CONVERSION_STALE', '转换上下文失效。', { cause: error }); controller.abort() } }, 50)
    this.tasks.add(controller); options.signal?.addEventListener('abort', abort, { once: true })
    if (options.signal?.aborted) controller.abort()
    try {
      task.current()
      const result = await new Promise<T>((resolve, reject) => {
        const cancel = () => { try { task.current() } catch (error) { reject(error) } }
        controller.signal.addEventListener('abort', cancel, { once: true })
        Promise.resolve().then(() => operation(task)).then(resolve, reject).finally(() => controller.signal.removeEventListener('abort', cancel))
        if (controller.signal.aborted) cancel()
      })
      task.current(); return result
    } finally { clearTimeout(timeout); clearInterval(validity); options.signal?.removeEventListener('abort', abort); this.tasks.delete(controller) }
  }
  private assertOutput(model: WorkbookModel | DocumentModel): void {
    const id = model.id!
    this.studio.assertContentReadAllowed(id)
    if (model.kind === 'document') {
      assertDocumentSnapshotViewPermission(model, this.studio.currentUserId)
      assertDocumentPermission(model.permissionRules ?? [], { documentId: id, userId: this.studio.currentUserId }, 'export')
      if (this.studio.getDocumentModel(id)) this.studio.assertCanExportDocument(id)
    } else {
      for (const sheet of model.sheets) if (!canViewWorksheetProtection(sheet, this.studio.currentUserId)
        || !canViewProtectedRanges(sheet, [{ startRow: 0, endRow: 1048575, startCol: 0, endCol: 16383 }], this.studio.currentUserId)) throw new OfficeConversionError('PERMISSION_DENIED', '无法导出完整的受保护工作表。')
      if (this.studio.getWorkbookModel(id)) this.studio.assertCanExportWorkbook(id)
    }
  }
  async importSheetToSnapshot(source: File | string, options: ImportOptions = {}): Promise<UniverWorkbookData> {
    return this.run(options, async task => {
      const parser = this.studio.createParserClient()
      let result
      try { result = await parseConversionSource(source, 'workbook', task, options, parser) }
      finally { parser.dispose() }
      task.current()
      if (result.kind !== 'workbook') throw new OfficeConversionError('IMPORT_KIND_MISMATCH', '导入文件不是工作簿。')
      return workbookToPublicSnapshot(result.model)
    })
  }
  async importDocToSnapshot(source: File | string, options: IExchangeDocImportOption = {}): Promise<UniverDocumentData> {
    if (options.docType !== undefined && !['modern', 'traditional'].includes(options.docType)) throw new TypeError('文档导入模式无效。')
    return this.run(options, async task => {
      const parser = this.studio.createParserClient()
      let result
      try { result = await parseConversionSource(source, 'document', task, options, parser) }
      finally { parser.dispose() }
      task.current()
      if (result.kind !== 'document') throw new OfficeConversionError('IMPORT_KIND_MISMATCH', '导入文件不是文档。')
      if (options.docType !== undefined) result.model.metadata = { ...result.model.metadata, documentFlavor: options.docType === 'modern' ? 2 : 1, documentFlavorContract: 'univer' }
      return documentToPublicSnapshot(result.model, 0)
    })
  }
  async importSheetToUnitId(source: File | string): Promise<string> {
    return this.run({}, async task => {
      const snapshot = await this.importSheetToSnapshot(source, { signal: task.signal, timeoutMs: task.remaining() }); task.current()
      return (await this.studio.createWorkbookAsync(snapshot, true, { signal: task.signal, current: () => { task.current(); return true } })).id!
    })
  }
  async importDocToUnitId(source: File | string, options: IExchangeDocImportOption = {}): Promise<string> {
    return this.run(options, async task => {
      const snapshot = await this.importDocToSnapshot(source, { ...options, signal: task.signal, timeoutMs: task.remaining() }); task.current()
      return (await this.studio.createDocumentAsync(snapshot, true, { signal: task.signal, current: () => { task.current(); return true } })).id!
    })
  }
  private async exportModel(model: WorkbookModel | DocumentModel, format: 'xlsx' | 'xlsb' | 'csv' | 'tsv' | 'docx' | 'pdf', sheetId: string | undefined,
    options: IExchangeOleExportOption, task: ConversionTask, current: () => boolean): Promise<File> {
    if (options.oleAttachmentSource !== undefined && !['original', 'online'].includes(options.oleAttachmentSource)) throw new TypeError('嵌入附件导出来源无效。')
    task.current(); this.assertOutput(model)
    const author = model.kind === 'workbook' && model.nativeSignature?.format !== format
      ? this.studio.applyInstanceSheetWatermark(cloneModel(model)) : cloneModel(model)
    if (sheetId !== undefined) {
      if (author.kind !== 'workbook' || !author.sheets.some(sheet => sheet.id === sheetId)) throw new OfficeConversionError('SHEET_NOT_FOUND', '导出工作表不存在。')
      author.activeSheetId = sheetId
    }
    const instanceGeneration = this.studio.instanceSheetWatermarkGeneration, region = this.studio.regionalSettings.region.value
    const attachment = captureOfficeEmbedSnapshot(this.studio, author, 'export', undefined, options.oleAttachmentSource ?? 'original')
    attachment.assertAllowed()
    const outcome = await this.studio.executeCommand<OfficeExportCommandInput, ExportOutcome>(
      format === 'pdf' ? OFFICE_EXPORT_COMMANDS.pdf : OFFICE_EXPORT_COMMANDS.model, { model: attachment.model, options: { ...options, format, sheetId, chartThemes: this.studio.chartThemes,
      userId: this.studio.currentUserId, locale: region,
      watermarkUser: options.watermarkUser ?? { name: this.studio.currentUserId, uid: this.studio.currentUserId },
      ...(format === 'pdf' && author.kind === 'document' ? { instanceDocumentWatermark: this.studio.getInstanceSheetWatermark() } : {}),
      timeoutMs: task.remaining(), oleAttachmentSource: options.oleAttachmentSource ?? 'original', signal: task.signal,
      isCurrent: context => { task.current(); this.assertOutput(model); attachment.assertAllowed(); return current() && attachment.isCurrent()
        && this.studio.instanceSheetWatermarkGeneration === instanceGeneration && this.studio.regionalSettings.region.value === region && (options.isCurrent?.(context) ?? true) } } })
    task.current(); this.assertOutput(model); attachment.assertAllowed()
    if (!current() || !attachment.isCurrent() || this.studio.instanceSheetWatermarkGeneration !== instanceGeneration
      || this.studio.regionalSettings.region.value !== region) throw new OfficeConversionError('CONVERSION_STALE', '导出来源版本已变化。')
    const name = (author.name.replace(/\.[^.]+$/, '') || (author.kind === 'workbook' ? '工作簿' : '文档')) + '.' + format
    const type = format === 'xlsx' ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      : format === 'xlsb' ? 'application/vnd.ms-excel.sheet.binary.macroEnabled.12'
      : format === 'docx' ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' : format === 'pdf' ? 'application/pdf'
        : format === 'csv' ? 'text/csv;charset=utf-8' : 'text/tab-separated-values;charset=utf-8'
    // File/Blob takes one immutable browser snapshot of the writer-owned bytes.
    if (!(outcome.bytes.buffer instanceof ArrayBuffer)) throw new OfficeConversionError('EXPORT_INVALID_BUFFER', '写出文件未取得独立缓冲区。')
    const bytes = new Uint8Array(outcome.bytes.buffer, outcome.bytes.byteOffset, outcome.bytes.byteLength)
    return new File([bytes], name, { type })
  }
  private async confirmedCapture(unitId: string, task: ConversionTask, attachmentSource: 'original' | 'online') {
    const read = () => this.studio.getWorkbookModel(unitId) ?? this.studio.getDocumentModel(unitId)
    let model = read()
    if (!model) throw new OfficeConversionError('UNIT_NOT_FOUND', '导出文档不存在。')
    for (let attempt = 0; attempt < 8; attempt++) {
      task.current(); const initial = captureOfficeEmbedSnapshot(this.studio, model, 'export', undefined, attachmentSource)
      const sessions = initial.unitIds.map(id => ({ id, owner: officeServerPluginForUnit(this.studio, id) }))
        .map(item => ({ ...item, session: item.owner?.session(item.id) })).filter(item => item.session !== undefined)
      for (const item of sessions) { await item.session!.synchronize(); task.current(); if (item.owner?.session(item.id) !== item.session) throw new OfficeConversionError('CONVERSION_STALE', '导出协作连接已更换。') }
      model = read()
      if (!model) throw new OfficeConversionError('UNIT_NOT_FOUND', '导出文档已关闭。')
      const capture = captureOfficeEmbedSnapshot(this.studio, model, 'export', undefined, attachmentSource)
      if (capture.unitIds.some(id => { const state = officeServerPluginForUnit(this.studio, id)?.session(id)?.state; return state && (state.status !== 'ready' || state.pendingCount > 0) })) continue
      return capture
    }
    throw new OfficeConversionError('CONVERSION_STALE', '导出依赖在确认协作版本期间持续变化。')
  }
  async exportSheetByUnitId(unitId: string, format: ExchangeFormat = 'xlsx', sheetId?: string, options: IExchangeOleExportOption = {}): Promise<File> {
    if (!['xlsx', 'xlsb', 'csv', 'tsv', 'pdf'].includes(format)) throw new OfficeConversionError('EXPORT_FORMAT_UNSUPPORTED', '工作簿导出格式无效。')
    return this.run(options, async task => {
      const capture = await this.confirmedCapture(unitId, task, options.oleAttachmentSource ?? 'original')
      if (capture.model.kind !== 'workbook') throw new OfficeConversionError('EXPORT_KIND_MISMATCH', '文档不是工作簿。')
      return this.exportModel(capture.model, format as 'xlsx' | 'xlsb' | 'csv' | 'tsv' | 'pdf', sheetId, options, task, () => { capture.assertAllowed(); return capture.isCurrent() })
    }, unitId)
  }
  async exportDocByUnitId(unitId: string, options: IExchangeOleExportOption = {}): Promise<File> {
    if (options.format !== undefined && !['docx', 'pdf'].includes(options.format)) throw new OfficeConversionError('EXPORT_FORMAT_UNSUPPORTED', '文档导出格式无效。')
    return this.run(options, async task => {
      const capture = await this.confirmedCapture(unitId, task, options.oleAttachmentSource ?? 'original')
      if (capture.model.kind !== 'document') throw new OfficeConversionError('EXPORT_KIND_MISMATCH', '文档不是文本文件。')
      return this.exportModel(capture.model, options.format === 'pdf' ? 'pdf' : 'docx', undefined, options, task, () => { capture.assertAllowed(); return capture.isCurrent() })
    }, unitId)
  }
  async exportSheetBySnapshot(input: WorkbookInput, format: ExchangeFormat = 'xlsx', sheetId?: string, options: IExchangeOleExportOption = {}): Promise<File> {
    if (!['xlsx', 'xlsb', 'csv', 'tsv', 'pdf'].includes(format)) throw new OfficeConversionError('EXPORT_FORMAT_UNSUPPORTED', '工作簿导出格式无效。')
    return this.run(options, async task => {
      const prepared = await prepareWorkbookSheetImageInput({ ...input }, { signal: task.signal, current: () => { task.current(); return true } })
      task.current(); const model = workbookFromInput(prepared)
      return this.exportModel(model, format as 'xlsx' | 'xlsb' | 'csv' | 'tsv' | 'pdf', sheetId, options, task, () => !this.studio.isDisposed)
    })
  }
  async exportDocBySnapshot(input: DocumentInput, options: IExchangeOleExportOption = {}): Promise<File> {
    if (options.format !== undefined && !['docx', 'pdf'].includes(options.format)) throw new OfficeConversionError('EXPORT_FORMAT_UNSUPPORTED', '文档导出格式无效。')
    return this.run(options, async task => {
      const prepared = await prepareDocumentSnapshotInput(input, { owner: task, workerFactory: () => this.studio.createAuxiliaryWorker('documentSnapshot', input.id), signal: task.signal, current: () => { task.current(); return true } })
      task.current(); return this.exportModel(documentFromInput(prepared), options.format === 'pdf' ? 'pdf' : 'docx', undefined, options, task, () => !this.studio.isDisposed)
    })
  }
  async transformWorkbookDataToSnapshotJson(input: WorkbookInput): Promise<ISnapshotBlockJson> {
    return this.run({}, async task => {
      const prepared = await prepareWorkbookSheetImageInput({ ...input }, { signal: task.signal, current: () => { task.current(); return true } })
      task.current()
      const model = workbookFromInput(prepared), portable = await prepareOfficeOleModel(model, 'json',
        this.studio.oleOptions.attachmentIo ?? officeOleServerIo(this.studio, model.id!), undefined, task.signal)
      task.current(); return workbookDataToSnapshotJson(workbookToPublicSnapshot(portable))
    })
  }
  async transformSnapshotJsonToWorkbookData(input: ISnapshotBlockJsonResponse): Promise<UniverWorkbookData> {
    return this.run({}, async task => {
      const data = snapshotJsonToWorkbookData(input), prepared = await prepareWorkbookSheetImageInput(data, { signal: task.signal, current: () => { task.current(); return true } })
      task.current(); workbookFromInput(prepared); return prepared
    })
  }
  async transformDocumentDataToSnapshotJson(input: DocumentInput): Promise<ISnapshotBlockJson> {
    return this.run({}, async task => {
      const prepared = await prepareDocumentSnapshotInput(input, { owner: task, workerFactory: () => this.studio.createAuxiliaryWorker('documentSnapshot', input.id), signal: task.signal, current: () => { task.current(); return true } })
      task.current()
      const model = documentFromInput(prepared), portable = await prepareOfficeOleModel(model, 'json',
        this.studio.oleOptions.attachmentIo ?? officeOleServerIo(this.studio, model.id!), undefined, task.signal)
      task.current(); return documentDataToSnapshotJson(documentToPublicSnapshot(portable, 0))
    })
  }
  async transformSnapshotJsonToDocumentData(input: ISnapshotBlockJsonResponse): Promise<UniverDocumentData> {
    return this.run({}, async task => {
      const data = snapshotJsonToDocumentData(input), prepared = await prepareDocumentSnapshotInput(data, { owner: task, workerFactory: () => this.studio.createAuxiliaryWorker('documentSnapshot', data.id), signal: task.signal, current: () => { task.current(); return true } })
      task.current(); documentFromInput(prepared); return prepared as UniverDocumentData
    })
  }
  downloadFile(file: File | Blob, filename: string, fileExt: string): void {
    if (this.studio.isDisposed) throw new OfficeConversionError('DISPOSED', '转换工作台已释放。')
    if (!(file instanceof Blob) || typeof filename !== 'string' || !filename.trim() || !/^\.?[a-z0-9]+$/i.test(fileExt)) throw new TypeError('下载文件或文件名无效。')
    const extension = fileExt.replace(/^\./, ''), name = filename.toLowerCase().endsWith('.' + extension.toLowerCase()) ? filename : filename + '.' + extension
    const url = URL.createObjectURL(file), anchor = document.createElement('a')
    try { anchor.href = url; anchor.download = name; anchor.click() }
    finally { setTimeout(() => URL.revokeObjectURL(url), 1000) }
  }
  dispose(): void { for (const task of this.tasks) task.abort(); this.tasks.clear(); this.subscription.dispose() }
}
