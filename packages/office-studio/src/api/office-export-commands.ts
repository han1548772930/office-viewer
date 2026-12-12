import { sameDocumentInputLocation } from '../features/document/model/document-input-session.ts'
import { getActiveDocumentListSelection } from './document-workbench-ui-commands.ts'
import type { OfficeStudio } from './office-studio'
import type { DocumentModel, WorkbookModel } from '../domain/model'
import { OfficeExportError, type ExportOptions } from '../services/exportService'
import type { ExportOutcome } from '../parser/export-contracts'
import { assertDocumentSnapshotViewPermission } from './document-snapshot-permissions'
import { assertDocumentPermission } from '../features/document/permissions/document-permissions'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../features/sheet-protection/range-protection'
import { captureOfficeEmbedSnapshot } from '../features/embedding/office-embed-runtime'
import type { OfficeEmbedSnapshotCapture } from '../features/embedding/office-embed-storage'
import { cloneModel } from '../domain/serialization'
import { officeOleServerIo } from '../features/attachments/office-ole-online'
import { exportOfficeSignaturePackage } from '../features/signatures/office-signature-package.ts'
import { hasOfficeSignatures, officeSignatureContentEquivalent } from '../features/signatures/office-signature-source.ts'

export const OFFICE_EXPORT_COMMANDS = Object.freeze({ model: 'office.command.export-model', pdf: 'office.command.export-pdf' })
export interface OfficeExportCommandInput { model: WorkbookModel | DocumentModel; options?: ExportOptions }
interface PreparedExport {
  capture: OfficeEmbedSnapshotCapture
  options: ExportOptions
  seal(): void
  assertCurrent(): void
  release(): void
}
const preparedExports = new WeakMap<object, PreparedExport>()
const isExport = (id: string): boolean => Object.values(OFFICE_EXPORT_COMMANDS).some(command => command === id)
function optionData(options: ExportOptions = {}): Omit<ExportOptions, 'signal' | 'chartThemes' | 'onProgress' | 'isCurrent' | 'attachmentIo'> {
  const { signal: _signal, chartThemes: _themes, onProgress: _progress, isCurrent: _current, attachmentIo: _io, ...data } = options
  return data
}

/** Runtime callbacks and registry owners never enter observer/DTO snapshots. */
export function officeExportCommandData(input: unknown): unknown {
  if (!input || typeof input !== 'object' || !('options' in input) || !input.options) return input
  return { ...input, options: optionData(input.options as ExportOptions) }
}

/** Freeze the source before command hooks. Owner checks remain active through
 * fonts, embedded children, the writer Worker and final publication. */
export function captureOfficeExportCommandTarget(studio: OfficeStudio, id: string, raw: unknown): { unitId: string; assertCurrent(): void; release(): void } | undefined {
  if (!isExport(id)) return undefined
  if (!raw || typeof raw !== 'object' || !('model' in raw) || !raw.model || typeof raw.model !== 'object'
    || !('kind' in raw.model) || raw.model.kind !== 'workbook' && raw.model.kind !== 'document')
    throw new OfficeExportError('EXPORT_INVALID_INPUT', 'Office 导出命令缺少领域快照。')
  const input = raw as OfficeExportCommandInput, model = input.model, originalOptions = input.options
  if (preparedExports.has(input)) throw new OfficeExportError('EXPORT_INVALID_INPUT', '同一导出参数对象已有未结束的任务。')
  if (originalOptions !== undefined && (!originalOptions || typeof originalOptions !== 'object' || Array.isArray(originalOptions)))
    throw new OfficeExportError('EXPORT_INVALID_INPUT', 'Office 导出选项无效。')
  const user = studio.currentUserId, region = studio.regionalSettings.region.value
  const instanceGeneration = studio.instanceSheetWatermarkGeneration
  if (originalOptions?.userId !== undefined && originalOptions.userId !== user)
    throw new OfficeExportError('EXPORT_INVALID_INPUT', '导出用户必须与当前工作台身份一致。')
  const { signal, chartThemes = studio.chartThemes, onProgress, isCurrent } = originalOptions ?? {}
  const originalIo = originalOptions?.attachmentIo, configuredIo = studio.oleOptions.attachmentIo
  const attachmentIo = originalIo ?? configuredIo ?? (model.id ? officeOleServerIo(studio, model.id) : undefined)
  const data = optionData(originalOptions), optionSignature = JSON.stringify(data)
  let modelSignature: string | undefined = JSON.stringify(model)
  const maximum = originalOptions?.budget?.maxWorkingBytes ?? 512 * 1024 * 1024
  if (!Number.isSafeInteger(maximum) || maximum < 1 || modelSignature.length * 2 > maximum || optionSignature.length > 1024 * 1024)
    throw new OfficeExportError('WASM_MEMORY_LIMIT', '导出命令快照超过结构预算。')
  const options: ExportOptions = { ...cloneModel(data), signal, chartThemes, onProgress, isCurrent, attachmentIo, userId: user, locale: data.locale ?? region }
  const source = model.id ? model : { ...model, id: `snapshot-${model.kind}` }
  const format = id === OFFICE_EXPORT_COMMANDS.pdf ? 'pdf' : options.format ?? (model.kind === 'workbook' ? 'xlsx' : 'docx')
  if (format === 'pdf' && source.kind === 'workbook') options.defaultNoteSize ??= studio.defaultNoteSize
  const preserveNative = source.nativeSignature?.format === format
  if (hasOfficeSignatures(source) && (format === 'xlsx' || format === 'xlsb' || format === 'docx') && !preserveNative)
    throw new OfficeExportError('SIGNATURE_FORMAT_CHANGE', '请先移除数字签名，再转换 Office 文件格式；也可按原始格式保存。')
  if (format === 'xlsb' && !preserveNative) throw new OfficeExportError('EXPORT_INVALID_INPUT', 'XLSB 原包已改变，请选择 XLSX 保存。')
  if (preserveNative && (options.sheetId !== undefined || options.oleAttachmentSource === 'online'))
    throw new OfficeExportError('SIGNATURE_CONTENT_LOCKED', '保留数字签名需要保存完整原始文件，请先移除签名再改变工作表或附件来源。')
  const effective = !preserveNative && source.kind === 'workbook' && (format === 'xlsx' || format === 'pdf')
    ? studio.applyInstanceSheetWatermark(studio.workbookWithSheetZoom(source)) : source
  const capture = captureOfficeEmbedSnapshot(studio, effective, 'export', undefined, options.oleAttachmentSource ?? 'original')
  if (preserveNative && !officeSignatureContentEquivalent(source, capture.model))
    throw new OfficeExportError('SIGNATURE_CONTENT_LOCKED', '嵌入文档已改变，请移除签名后保存更新内容。')
  const live = model.kind === 'workbook' ? studio.getWorkbookModel(capture.model.id!) : studio.getDocumentModel(capture.model.id!)
  const revision = live ? model.kind === 'workbook' ? studio.getWorkbookRevision(live.id!) : studio.getDocumentRevision(live.id!) : undefined
  if (revision !== undefined && options.modelRevision !== undefined && revision !== options.modelRevision)
    throw new OfficeExportError('EXPORT_STALE_RESULT', '导出请求的内容版本已失效。')
  options.modelRevision ??= revision ?? 0
  if (format === 'pdf' && model.kind === 'document' && options.instanceDocumentWatermark === undefined)
    options.instanceDocumentWatermark = studio.getInstanceSheetWatermark()
  let selectionGeneration: number | undefined, listSignature: string | undefined
  const pdf = options.pdf
  if (format === 'pdf' && model.kind === 'document' && pdf?.documentSettings?.scope === 'selection'
    && pdf.documentSelection === undefined && pdf.listSelectionRanges === undefined && pdf.drawingSelection === undefined && pdf.selectionHost === undefined) {
    const session = model.id && live && studio.getDocumentInputState(model.id)
    if (!session || !session.valid || session.modelRevision !== revision || session.location.kind !== 'body'
      || session.location.stored || live !== model && JSON.stringify(live) !== modelSignature) {
      throw new OfficeExportError('EXPORT_INVALID_INPUT', '请选择当前文档内容或传入与快照匹配的选区。')
    }
    const { selection, host } = session.location
    selectionGeneration = session.generation
    const list = getActiveDocumentListSelection(studio, model.id)
    listSignature = JSON.stringify(list)
    const active = list?.ranges[list.activeIndex]
    if (list && (!active || !sameDocumentInputLocation(session.location, { kind: 'body', host: list.host, selection: active }))) {
      throw new OfficeExportError('EXPORT_STALE_RESULT', '列表选区和活动输入位置不一致。')
    }
    options.pdf = { ...pdf, ...(list ? { listSelectionRanges: list.ranges } : { documentSelection: cloneModel(selection) }),
      ...(host && { selectionHost: { ...host } }) }
  }
  const themeGeneration = chartThemes.revision.value
  const assertCurrent = (): void => {
    if (studio.isDisposed || signal?.aborted) throw new OfficeExportError('EXPORT_CANCELLED', 'Office 导出命令已取消。')
    if (studio.currentUserId !== user || studio.regionalSettings.region.value !== region
      || studio.instanceSheetWatermarkGeneration !== instanceGeneration || chartThemes.revision.value !== themeGeneration
      || selectionGeneration !== undefined && (studio.getDocumentInputState(model.id!)?.generation !== selectionGeneration
        || studio.getDocumentRevision(model.id!) !== revision
        || listSignature !== JSON.stringify(getActiveDocumentListSelection(studio, model.id)))
      || !capture.isCurrent()) throw new OfficeExportError('EXPORT_STALE_RESULT', '导出来源、用户、区域、主题或水印已改变。')
    if (input.model !== model || input.options !== originalOptions || modelSignature !== undefined && JSON.stringify(model) !== modelSignature
      || JSON.stringify(optionData(input.options)) !== optionSignature)
      throw new OfficeExportError('EXPORT_STALE_RESULT', '导出快照或选项已改变。')
    if (originalOptions && (originalOptions.signal !== signal || originalOptions.chartThemes !== undefined && originalOptions.chartThemes !== chartThemes
      || originalOptions.onProgress !== onProgress || originalOptions.isCurrent !== isCurrent || originalOptions.attachmentIo !== originalIo)
      || studio.oleOptions.attachmentIo !== configuredIo)
      throw new OfficeExportError('EXPORT_STALE_RESULT', '导出任务的回调或运行时宿主已改变。')
    capture.assertAllowed(); assertOfficeExportPermission(studio, capture.model)
  }
  const prepared: PreparedExport = { capture, options, assertCurrent, seal: () => { assertCurrent(); modelSignature = undefined },
    release: () => { if (preparedExports.get(input) === prepared) preparedExports.delete(input) } }
  preparedExports.set(input, prepared)
  return { unitId: capture.model.id!, assertCurrent, release: prepared.release }
}

/** Output commands share snapshot/live-unit permissions and no content history. */
export function assertOfficeExportPermission(studio: OfficeStudio, model: WorkbookModel | DocumentModel): void {
  const id = model.id ?? (model.kind === 'workbook' ? 'snapshot-workbook' : 'snapshot-document')
  studio.assertContentReadAllowed(id)
  if (model.kind === 'document') {
    assertDocumentSnapshotViewPermission(model, studio.currentUserId)
    assertDocumentPermission(model.permissionRules ?? [], { documentId: id, userId: studio.currentUserId }, 'export')
    if (studio.getDocumentModel(id)) studio.assertCanExportDocument(id)
  } else {
    for (const sheet of model.sheets) if (!canViewWorksheetProtection(sheet, studio.currentUserId)
      || !canViewProtectedRanges(sheet, [{ startRow: 0, endRow: 1048575, startCol: 0, endCol: 16383 }], studio.currentUserId))
      throw new OfficeExportError('PERMISSION_DENIED', '无法导出完整的受保护工作表。')
    if (studio.getWorkbookModel(id)) studio.assertCanExportWorkbook(id)
  }
}
export function registerOfficeExportCommands(studio: OfficeStudio): { dispose(): void } {
  const registrations = Object.values(OFFICE_EXPORT_COMMANDS).map(id => studio.registerCommand<OfficeExportCommandInput, ExportOutcome>(id, async input => {
    if (!input || typeof input !== 'object')
      throw new OfficeExportError('EXPORT_INVALID_INPUT', 'Office 导出命令缺少领域快照。')
    if (!preparedExports.has(input)) captureOfficeExportCommandTarget(studio, id, input)
    const prepared = preparedExports.get(input)!
    try {
      prepared.seal()
      const model = prepared.capture.model, options = prepared.options, check = prepared.assertCurrent
      const format = id === OFFICE_EXPORT_COMMANDS.pdf ? 'pdf' : options.format ?? (model.kind === 'workbook' ? 'xlsx' : 'docx')
      if (model.nativeSignature?.format === format) return await exportOfficeSignaturePackage(studio, model, options, check)
      const writer = studio.createWriterClient()
      let result: ExportOutcome
      try {
        result = await writer.exportModel(model.kind, model, { ...options,
          ...(id === OFFICE_EXPORT_COMMANDS.pdf ? { format: 'pdf' as const } : {}),
          isCurrent: context => { check(); return options.isCurrent?.(context) ?? true },
        })
      } catch (error) { check(); throw error }
      finally { writer.dispose() }
      check()
      if (options.isCurrent?.(result.context) === false) throw new OfficeExportError('EXPORT_STALE_RESULT', 'Office 导出来源已改变。')
      return result
    } finally { prepared.release() }
  }, { asynchronous: true }))
  return { dispose: () => { for (const registration of registrations) registration.dispose() } }
}
