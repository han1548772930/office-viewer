import { shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio'
import type { Disposable } from '../../api/events'
import type { DocumentModel, WorkbookModel } from '../../domain/model'
import type { ImportedOfficeModel } from '../../parser/contracts'
import type { ImportOptions, OfficeParserClient } from '../../services/wasmAdapter'
import { OfficeOleError, officeOleOfficeType, normalizeOfficeOleFile, normalizeOfficeOleOnlineUnit, type OfficeOleFile,
  type OfficeOleOnlineUnit, type OfficeOleStage } from '../../domain/office-ole-attachment'
import { officeServerPluginForUnit } from '../collaboration/office-server-plugin'
import { captureOfficeEmbedSnapshot } from '../embedding/office-embed-runtime'
import { requestSheetPrintScreenshot } from '../../api/sheet-print-editors'
import { officeOleBase64, officeOleDigest, readOfficeOleFile, type OfficeOleAttachmentIo } from './office-ole-io'
import { isOleRasterType } from './office-ole-preview-contract'
import { officeOleEditablePart, officeOlePresentationTypes, officeOleRetainedFile, type BrowserPresentationType, type OfficeOleEditableKind, type OfficeOleEditablePart } from './office-ole-native'
import { readOfficeOleResource } from './office-ole-resource'
import { assertOfficeOleAccess, commitOfficeOleEditable, requireOfficeOleCarrier, OFFICE_OLE_COMMANDS } from './office-ole-commands'
import type { OfficeOleTarget } from './office-ole-carriers'
import { convertOfficeOleToOnline, officeOleServerIo, releaseOfficeOleCreations } from './office-ole-online'

export interface OfficeOleConversionInput extends OfficeOleTarget { attachmentId: string; file: OfficeOleFile; fileName: string }
export interface OfficeOleConversionOptions { signal: AbortSignal; onStage(stage: OfficeOleStage): void }
export interface OfficeOleConfig {
  attachmentIo?: OfficeOleAttachmentIo
  /** Application route; resolved on each explicit Open and never saved. */
  getLink?: (unitId: string, type: 1 | 2) => string
  isCollaborative?: (unitId: string) => boolean
  convertOffice?: (file: File, options: ImportOptions) => Promise<ImportedOfficeModel>
  convertToOnline?: (input: OfficeOleConversionInput, options: OfficeOleConversionOptions) => Promise<OfficeOleOnlineUnit>
}
export type OfficeOlePreview = { target: OfficeOleTarget; name: string; canCopy: boolean } & (
  { kind: 'office'; model: WorkbookModel | DocumentModel; studio: OfficeStudio }
  | { kind: 'edit-workbook' | 'edit-document'; unitId: string; studio: OfficeStudio; part: OfficeOleEditablePart }
  | { kind: 'image' | 'pdf'; url: string })
export interface OfficeOleTask extends OfficeOleTarget {
  name: string; stage: OfficeOleStage; status: 'running' | 'complete' | 'failed'; error?: string; onlineUnit?: OfficeOleOnlineUnit
}
interface Pending {
  target: OfficeOleTarget; operation: string; attachmentId: string; controller: AbortController; assertCurrent(): void
}
const runtimes = new WeakMap<OfficeStudio, OfficeOleRuntime>()
const key = (target: OfficeOleTarget): string => JSON.stringify([target.unitId, target.carrierId])
const imageTypes = new Set(['image/png', 'image/jpeg', 'image/gif', 'image/webp', 'image/bmp'])
const MAX_EMBEDDED_OFFICE_BYTES = 16 * 1024 * 1024 // Rust native drawing part and embedded child budgets.

async function workbookPresentation(child: OfficeStudio, model: WorkbookModel, mimeType: BrowserPresentationType): Promise<OfficeOleFile | undefined> {
  const sheet = model.sheets.find(item => item.id === model.activeSheetId)
  if (!model.id || !sheet) return
  const url = requestSheetPrintScreenshot(child, model.id, { sheetId: sheet.id, presentationType: mimeType, includeHeaders: false, range: {
    startRow: 0, endRow: Math.min(11, (sheet.rowCount ?? 12) - 1),
    startCol: 0, endCol: Math.min(7, (sheet.columnCount ?? 8) - 1),
  } })
  const prefix = `data:${mimeType};base64,`
  if (!url || !url.startsWith(prefix) || url.length > 4 * 1024 * 1024) return
  const dataBase64 = url.slice(prefix.length), bytes = Uint8Array.from(atob(dataBase64), value => value.charCodeAt(0))
  return normalizeOfficeOleFile({ name: mimeType === 'image/jpeg' ? 'workbook-preview.jpg' : mimeType === 'image/webp' ? 'workbook-preview.webp' : 'workbook-preview.png', mimeType, size: bytes.byteLength,
    sha256: await officeOleDigest(bytes), dataBase64 })
}
export function officeOleFor(studio: OfficeStudio): OfficeOleRuntime {
  let runtime = runtimes.get(studio)
  if (!runtime) { runtime = new OfficeOleRuntime(studio, studio.oleOptions); runtimes.set(studio, runtime) }
  return runtime
}
export function disposeOfficeOleFor(studio: OfficeStudio): void { runtimes.get(studio)?.dispose(); runtimes.delete(studio) }

/** Temporary workbenches have a cancellable owner and publish only through the host's history. */
export class OfficeOleRuntime implements Disposable {
  readonly previewState = shallowRef<OfficeOlePreview>()
  readonly previewLoading = shallowRef<{ target: OfficeOleTarget; name: string; editing?: boolean }>()
  readonly previewSaving = shallowRef(false)
  readonly tasks = shallowRef<readonly OfficeOleTask[]>([])
  private readonly pending = new Map<string, Pending>()
  private readonly created = new Map<string, { attachmentId: string; unit: OfficeOleOnlineUnit }>()
  private readonly subscriptions: Disposable[] = []
  private previewRelease?: () => void
  private previewOwner?: Pending
  private readonly parsers = new Set<OfficeParserClient>()
  private disposed = false
  private readonly studio: OfficeStudio
  readonly config: OfficeOleConfig
  constructor(studio: OfficeStudio, config: OfficeOleConfig) {
    this.studio = studio; this.config = config
    this.subscriptions.push(
      studio.events.addEvent('ContentChanged', () => this.reconcile()),
      studio.events.addEvent('ContentReadPermissionChanged', () => this.reconcile()),
      studio.events.addEvent('WorkbookDisposed', () => this.reconcile()),
      studio.events.addEvent('DocDisposed', () => this.reconcile()),
      studio.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') this.dispose() }),
      { dispose: studio.editor.history.onSettled(() => this.reconcile(), error => studio.reportObserverError('ContentChanged', error)) },
      { dispose: watch(() => [studio.currentUserId, studio.isReadOnly], () => this.reconcile(), { flush: 'sync' }) },
    )
  }
  private source(target: OfficeOleTarget, action: 'view' | 'edit' | 'export') {
    if (this.disposed || this.studio.isDisposed) throw new OfficeOleError('OLE_HOST_CLOSED', '附件工作台已关闭。')
    assertOfficeOleAccess(this.studio, target, action)
    const { model, carrier } = requireOfficeOleCarrier(this.studio, target), id = carrier.occurrence.attachmentId
    if (carrier.nativeSource?.nativePackageOnly === true && action !== 'edit') {
      const file = officeOleRetainedFile(carrier.nativeSource)
      if (file) return { carrier, file, attachmentId: file.sha256, name: carrier.occurrence.fileName ?? file.name }
    }
    const file = id && readOfficeOleResource(model).files[id]
    if (!id || !file) throw new OfficeOleError('OLE_FILE_UNAVAILABLE', carrier.occurrence.status === 'external-unavailable'
      ? '链接附件的原文件不可用。' : '附件缺少保留的原文件。')
    return { carrier, file, attachmentId: id, name: carrier.occurrence.fileName ?? file.name }
  }
  capabilities(target: OfficeOleTarget): { preview: boolean; download: boolean; edit: boolean; editWorkbook: boolean; editDocument: boolean; convert: boolean; open: boolean; reason?: string } {
    let preview = false, download = false, edit = false, convert = false, open = false, reason: string | undefined
    let editable: OfficeOleEditableKind | undefined
    try {
      assertOfficeOleAccess(this.studio, target, 'view')
      const { carrier } = requireOfficeOleCarrier(this.studio, target)
      open = !!carrier.occurrence.onlineUnit && !!this.config.getLink
      try { assertOfficeOleAccess(this.studio, target, 'edit'); edit = true } catch { /* Object editing does not require a readable original file. */ }
      const source = this.source(target, 'view')
      preview = officeOleOfficeType(source.file.mimeType) !== undefined || source.file.mimeType === 'application/pdf' || imageTypes.has(source.file.mimeType)
      if (!preview) reason = '此附件类型尚无可用预览，请下载原文件。'
      try { this.source(target, 'export'); download = true } catch { /* View and export are independent capabilities. */ }
      const collaborative = this.config.isCollaborative?.(target.unitId)
        ?? !!officeServerPluginForUnit(this.studio.authority, target.unitId)
      convert = edit && source.carrier.nativeSource?.nativePackageOnly !== true && !!this.config.getLink && collaborative && officeOleOfficeType(source.file.mimeType) !== undefined && !source.carrier.occurrence.onlineUnit
      if (edit) editable = officeOleEditablePart(source.carrier, source.file)?.kind
    } catch (error) { reason = error instanceof Error ? error.message : '附件不可用。' }
    return { preview, download, edit, editWorkbook: editable === 'workbook', editDocument: editable === 'document', convert, open, reason }
  }
  private begin(target: OfficeOleTarget, action: 'view' | 'edit' | 'export', operation: string): Pending {
    const source = this.source(target, action), history = this.studio.editor.history.units[target.unitId], user = this.studio.currentUserId
    const owner: Pending = { target: { ...target }, operation, attachmentId: source.attachmentId, controller: new AbortController(), assertCurrent: () => {
      owner.controller.signal.throwIfAborted()
      const latest = this.source(target, action)
      if (this.studio.currentUserId !== user || this.studio.editor.history.units[target.unitId] !== history || latest.attachmentId !== owner.attachmentId)
        throw new OfficeOleError('OLE_SOURCE_CHANGED', '附件来源或权限已变化。')
    } }
    const pendingKey = key(target) + ':' + operation
    this.pending.get(pendingKey)?.controller.abort()
    this.pending.set(pendingKey, owner)
    return owner
  }
  private end(owner: Pending): void {
    const pendingKey = key(owner.target) + ':' + owner.operation
    if (this.pending.get(pendingKey) === owner) this.pending.delete(pendingKey)
  }
  private io(target: OfficeOleTarget): OfficeOleAttachmentIo | undefined {
    return this.config.attachmentIo ?? officeOleServerIo(this.studio, target.unitId)
  }
  private canCopy(target: OfficeOleTarget): boolean {
    try { assertOfficeOleAccess(this.studio, target, 'copy'); return true } catch { return false }
  }
  private async parse(file: File, options: ImportOptions): Promise<ImportedOfficeModel> {
    if (this.config.convertOffice) return this.config.convertOffice(file, options)
    const parser = this.studio.createParserClient()
    this.parsers.add(parser)
    try { return await parser.parse(file, options) }
    finally { this.parsers.delete(parser); parser.dispose() }
  }

  // The frame owns an editable Office model until it sends the saved data back to the host.
  editWorkbook(target: OfficeOleTarget): Promise<boolean> { return this.editEmbedded(target, 'workbook') }
  editDocument(target: OfficeOleTarget): Promise<boolean> { return this.editEmbedded(target, 'document') }

  private async editEmbedded(target: OfficeOleTarget, kind: OfficeOleEditableKind): Promise<boolean> {
    this.assertPreviewCanBeReplaced()
    const source = this.source(target, 'edit'), part = officeOleEditablePart(source.carrier, source.file)
    if (!part || part.kind !== kind) throw new OfficeOleError('OLE_EDIT_UNAVAILABLE', `当前附件没有可编辑的嵌入 ${kind === 'document' ? 'DOCX' : 'XLSX'} 部件。`)
    this.closePreview()
    const owner = this.begin(target, 'edit', `edit-${kind}`), signal = owner.controller.signal
    this.previewOwner = owner
    this.previewLoading.value = { target: owner.target, name: source.name, editing: true }
    try {
      if (part.wrapped) {
        const raw = readOfficeOleResource(requireOfficeOleCarrier(this.studio, target).model).files[part.rawFileId]
        const wrapper = raw && await readOfficeOleFile(raw, this.io(target), signal)
        if (!wrapper || ![208, 207, 17, 224, 161, 177, 26, 225].every((byte, index) => wrapper[index] === byte))
          throw new OfficeOleError('OLE_INVALID_BYTES', '附件的 OLE 封装无效。')
      }
      const bytes = await readOfficeOleFile(source.file, this.io(target), signal)
      owner.assertCurrent()
      const unitId = 'ole-edit-' + crypto.randomUUID()
      const imported = await this.parse(new File([bytes], source.file.name, { type: source.file.mimeType }), {
        unitId, signal, isCurrent: () => this.isCurrent(owner),
      })
      if (imported.kind !== kind || imported.model.id !== unitId)
        throw new OfficeOleError('OLE_PREVIEW_TYPE_MISMATCH', '附件解析结果的文档类型不一致。')
      const { createEmbeddedOfficeStudio } = await import('../../api/office-studio')
      owner.assertCurrent()
      const temporary = createEmbeddedOfficeStudio(this.studio, {
        ...(imported.kind === 'workbook' ? { workbook: imported.model } : { document: imported.model }),
        region: this.studio.regionalSettings.region.value })
      try {
        temporary.registerContentReadGuard(unitId, () => owner.assertCurrent())
        temporary.registerContentWriteGuard(unitId, () => {
          owner.assertCurrent()
          if (this.previewSaving.value) throw new OfficeOleError('OLE_SAVE_PENDING', '附件正在保存。')
        })
        temporary.registerOutputPermissionGuard(unitId, action => assertOfficeOleAccess(this.studio, target, action),
          () => assertOfficeOleAccess(this.studio, target, 'copy'))
        const context = temporary.createWorkbenchContext(unitId, { readOnly: () => this.previewSaving.value })
        this.previewRelease = () => { context.dispose(); temporary.dispose() }
        this.previewState.value = { target: owner.target, name: source.name, canCopy: this.canCopy(target),
          kind: kind === 'workbook' ? 'edit-workbook' : 'edit-document', unitId, studio: context, part }
        this.previewLoading.value = undefined
      } catch (error) { temporary.dispose(); throw error }
      return true
    } catch (error) {
      if (this.previewOwner === owner) this.closePreview()
      throw error
    } finally { this.end(owner) }
  }

  private isCurrent(owner: Pending): boolean {
    try { owner.assertCurrent(); return true } catch { return false }
  }

  saveWorkbook(target: OfficeOleTarget): Promise<boolean> { return this.saveEmbedded(target, 'workbook') }
  saveDocument(target: OfficeOleTarget): Promise<boolean> { return this.saveEmbedded(target, 'document') }

  private async saveEmbedded(target: OfficeOleTarget, kind: OfficeOleEditableKind): Promise<boolean> {
    const editor = this.previewState.value, owner = this.previewOwner
    if ((editor?.kind !== 'edit-workbook' && editor?.kind !== 'edit-document') || editor.part.kind !== kind
      || !owner || key(target) !== key(owner.target) || this.previewSaving.value)
      throw new OfficeOleError('OLE_EDIT_UNAVAILABLE', '附件编辑器未打开或正在保存。')
    owner.assertCurrent()
    const child = editor.studio, unitId = editor.unitId, signal = owner.controller.signal
    if (!child.editor.history.isDirty(unitId)) { this.closePreview(); return false }
    this.previewSaving.value = true
    try {
      if (kind === 'workbook') await child.waitForWorkbookFormulas(unitId, { signal })
      owner.assertCurrent()
      const saved = child.editor.history.captureSavepoint(unitId)
      const check = () => {
        owner.assertCurrent()
        const latest = child.editor.history.captureSavepoint(unitId)
        if (latest.revision !== saved.revision || latest.generation !== saved.generation)
          throw new OfficeOleError('OLE_SOURCE_CHANGED', '附件内容已变化，请重新保存。')
      }
      const isCurrent = () => { try { check(); return true } catch { return false } }
      const model = kind === 'workbook' ? child.getWorkbookModel(unitId) : child.getDocumentModel(unitId)
      if (!model) throw new OfficeOleError('OLE_PREVIEW_HOST_MISSING', '附件编辑器已关闭。')
      const current = this.source(target, 'edit')
      const previews: OfficeOleFile[] = []
      const render = async (type: BrowserPresentationType) => {
        if (model.kind === 'workbook') return workbookPresentation(child, model, type)
        const { documentOlePngPresentation } = await import('./office-ole-document-preview')
        check()
        return documentOlePngPresentation(child, model, signal, isCurrent, type)
      }
      let png: Promise<OfficeOleFile | undefined> | undefined, projection: OfficeOleFile | undefined
      for (const mimeType of officeOlePresentationTypes(current.carrier)) {
        check()
        try {
          const convert = isOleRasterType(mimeType)
          let preview = await (convert || mimeType === 'image/png' ? png ??= render('image/png') : render(mimeType))
          check()
          if (preview && convert) {
            const { convertOlePresentation } = await import('./office-ole-preview')
            check()
            if (mimeType.endsWith('mf')) projection = preview
            preview = await convertOlePresentation(this.studio, target.unitId, saved.revision, preview, mimeType, signal)
            check()
          }
          if (preview) previews.push(preview)
        } catch { check() } // Optional encoding failures retain the original media part.
      }
      check()
      const snapshot = captureOfficeEmbedSnapshot(child, model).model
      const { file: original } = current, writer = this.studio.createWriterClient()
      let bytes: Uint8Array<ArrayBuffer>
      try {
        const result = await writer.exportModel(kind, snapshot, { format: kind === 'workbook' ? 'xlsx' : 'docx', signal, attachmentIo: this.io(target),
          budget: { maxOutputBytes: MAX_EMBEDDED_OFFICE_BYTES }, isCurrent })
        bytes = result.bytes.buffer instanceof ArrayBuffer
          ? new Uint8Array(result.bytes.buffer, result.bytes.byteOffset, result.bytes.byteLength) : new Uint8Array(result.bytes)
      } finally { writer.dispose() }
      check()
      if (bytes.length > MAX_EMBEDDED_OFFICE_BYTES || bytes[0] !== 0x50 || bytes[1] !== 0x4b || bytes[2] !== 3 || bytes[3] !== 4)
        throw new OfficeOleError('OLE_INVALID_BYTES', '写出的附件格式或大小无效。')
      const sha256 = await officeOleDigest(bytes)
      check()
      if (sha256 === owner.attachmentId) { this.closePreview(); return false }
      const replacement = normalizeOfficeOleFile({ name: original.name, mimeType: original.mimeType, size: bytes.length,
        sha256, dataBase64: officeOleBase64(bytes) })
      const committed = commitOfficeOleEditable(this.studio, target, owner.attachmentId, editor.part, replacement, previews, projection)
      if (!committed) throw new OfficeOleError('OLE_SAVE_FAILED', '编辑后的附件尚未保存。')
      if (this.previewOwner === owner) this.closePreview()
      return true
    } finally { if (this.previewOwner === owner) this.previewSaving.value = false }
  }
  async preview(target: OfficeOleTarget): Promise<void> {
    this.assertPreviewCanBeReplaced()
    if (!this.capabilities(target).preview) throw new OfficeOleError('OLE_PREVIEW_UNAVAILABLE', this.capabilities(target).reason ?? '附件预览不可用。')
    this.closePreview()
    const owner = this.begin(target, 'view', 'preview'), source = this.source(target, 'view')
    this.previewOwner = owner
    this.previewLoading.value = { target: { ...target }, name: source.name }
    try {
      const bytes = await readOfficeOleFile(source.file, this.io(target), owner.controller.signal)
      owner.assertCurrent()
      if (officeOleOfficeType(source.file.mimeType) !== undefined) {
        const unitId = 'ole-preview-' + crypto.randomUUID()
        const imported = await this.parse(new File([bytes], source.file.name, { type: source.file.mimeType }), {
          unitId, signal: owner.controller.signal, isCurrent: () => { try { owner.assertCurrent(); return true } catch { return false } },
        })
        owner.assertCurrent()
        if (imported.kind !== (officeOleOfficeType(source.file.mimeType) === 1 ? 'document' : 'workbook'))
          throw new OfficeOleError('OLE_PREVIEW_TYPE_MISMATCH', '附件解析结果的文档类型不一致。')
        const { createEmbeddedOfficeStudio } = await import('../../api/office-studio')
        owner.assertCurrent()
        const temporary = createEmbeddedOfficeStudio(this.studio, {
          ...(imported.kind === 'workbook' ? { workbook: imported.model } : { document: imported.model }) })
        let context: OfficeStudio
        try { context = temporary.createWorkbenchContext(imported.model.id!, { readOnly: true }) }
        catch (error) { temporary.dispose(); throw error }
        const model = imported.kind === 'workbook' ? context.getWorkbookModel(imported.model.id!) : context.getDocumentModel(imported.model.id!)
        if (!model) { context.dispose(); temporary.dispose(); throw new OfficeOleError('OLE_PREVIEW_HOST_MISSING', '附件预览模型未注册。') }
        this.previewRelease = () => { context.dispose(); temporary.dispose() }
        this.previewState.value = { target: { ...target }, name: source.name, canCopy: this.canCopy(target), kind: 'office', model, studio: context }
      } else {
        const url = URL.createObjectURL(new Blob([bytes], { type: source.file.mimeType }))
        this.previewRelease = () => URL.revokeObjectURL(url)
        this.previewState.value = { target: { ...target }, name: source.name, canCopy: this.canCopy(target), kind: source.file.mimeType === 'application/pdf' ? 'pdf' : 'image', url }
      }
      if (this.previewOwner === owner) this.previewLoading.value = undefined
    } catch (error) {
      if (this.previewOwner === owner) this.closePreview()
      throw error
    } finally { this.end(owner) }
  }
  private assertPreviewCanBeReplaced(): void {
    const editor = this.previewState.value
    if ((editor?.kind === 'edit-workbook' || editor?.kind === 'edit-document') && editor.studio.editor.history.isDirty(editor.unitId))
      throw new OfficeOleError('OLE_EDIT_PENDING', '请先保存或关闭正在编辑的附件。')
  }

  closePreview(): void {
    this.previewOwner?.controller.abort(); this.previewOwner = undefined
    this.previewLoading.value = undefined
    this.previewState.value = undefined
    this.previewSaving.value = false
    this.previewRelease?.(); this.previewRelease = undefined
  }
  async download(target: OfficeOleTarget): Promise<void> {
    const owner = this.begin(target, 'export', 'download')
    try {
      const source = this.source(target, 'export'), bytes = await readOfficeOleFile(source.file, this.io(target), owner.controller.signal)
      owner.assertCurrent()
      const name = this.source(target, 'export').name, url = URL.createObjectURL(new Blob([bytes], { type: source.file.mimeType }))
      const anchor = document.createElement('a')
      try { anchor.href = url; anchor.download = name; anchor.style.display = 'none'; document.body.append(anchor); anchor.click() }
      finally { anchor.remove(); setTimeout(() => URL.revokeObjectURL(url), 1000) }
    } finally { this.end(owner) }
  }
  private task(target: OfficeOleTarget, patch: Partial<OfficeOleTask>): void {
    const existing = this.tasks.value.find(item => key(item) === key(target))
    const entry: OfficeOleTask = { ...target, name: this.source(target, 'view').name, stage: 'reading', status: 'running', ...existing, ...patch }
    this.tasks.value = [...this.tasks.value.filter(item => key(item) !== key(target)), entry]
  }
  async convert(target: OfficeOleTarget): Promise<OfficeOleOnlineUnit> {
    if (!this.capabilities(target).convert) throw new OfficeOleError('OLE_CONVERSION_UNAVAILABLE', '当前附件不能转换为在线文档。')
    const owner = this.begin(target, 'edit', 'convert'), source = this.source(target, 'edit'), taskKey = key(target)
    this.task(target, { status: 'running', stage: 'reading', error: undefined })
    try {
      let result = this.created.get(taskKey)
      if (!result || result.attachmentId !== source.attachmentId) {
        const input: OfficeOleConversionInput = { ...target, attachmentId: source.attachmentId, file: source.file, fileName: source.name }
        const options: OfficeOleConversionOptions = { signal: owner.controller.signal,
          onStage: stage => { owner.assertCurrent(); this.task(target, { stage }) } }
        const unit = normalizeOfficeOleOnlineUnit(await (this.config.convertToOnline
          ? this.config.convertToOnline(input, options)
          : convertOfficeOleToOnline(this.studio, input, options, this.io(target), (file, parseOptions) => this.parse(file, parseOptions))))
        if (unit.unitId === target.unitId || unit.type !== officeOleOfficeType(source.file.mimeType))
          throw new OfficeOleError('OLE_INVALID_UNIT', '转换结果必须为类型匹配的独立文档。')
        // Retain a completed server result before persistence. Retrying a failed
        // host command never repeats the import or deletes the independent Unit.
        result = { attachmentId: source.attachmentId, unit }; this.created.set(taskKey, result)
      }
      owner.assertCurrent(); this.task(target, { stage: 'saving', onlineUnit: result.unit })
      await this.studio.executeCommand(OFFICE_OLE_COMMANDS.setOnlineUnit, { ...target, attachmentId: source.attachmentId, onlineUnit: result.unit })
      owner.assertCurrent()
      const saved = requireOfficeOleCarrier(this.studio, target).carrier.occurrence.onlineUnit
      if (saved?.unitId !== result.unit.unitId || saved.type !== result.unit.type) throw new OfficeOleError('OLE_SAVE_FAILED', '在线文档已创建，引用尚未保存，请重试。')
      this.task(target, { status: 'complete', stage: 'saving', error: undefined, onlineUnit: result.unit })
      releaseOfficeOleCreations(this.studio, target)
      return result.unit
    } catch (error) {
      if (!owner.controller.signal.aborted) {
        try { this.task(target, { status: 'failed', error: error instanceof Error ? error.message : '附件转换失败。' }) } catch { /* Removed hosts own no conversion UI. */ }
      }
      throw error
    } finally { this.end(owner) }
  }
  open(target: OfficeOleTarget): void {
    assertOfficeOleAccess(this.studio, target, 'view')
    const unit = requireOfficeOleCarrier(this.studio, target).carrier.occurrence.onlineUnit, resolver = this.config.getLink
    if (!unit || !resolver) throw new OfficeOleError('OLE_LINK_UNAVAILABLE', '在线文档引用或应用打开地址不可用。')
    const link = resolver(unit.unitId, unit.type)
    if (typeof link !== 'string' || !link.trim()) throw new OfficeOleError('OLE_INVALID_LINK', '应用未返回有效的在线文档地址。')
    const url = new URL(link, window.location.href)
    if (!['http:', 'https:'].includes(url.protocol) || url.username || url.password) throw new OfficeOleError('OLE_INVALID_LINK', '在线文档地址必须为 HTTP(S)。')
    // Navigation is always an explicit user action; blocked tabs retain the ref.
    window.open(url.href, '_blank', 'noopener,noreferrer')
  }
  dismissTask(target: OfficeOleTarget): void { this.tasks.value = this.tasks.value.filter(item => key(item) !== key(target)) }
  cancel(target: OfficeOleTarget): void {
    for (const owner of this.pending.values()) if (key(owner.target) === key(target)) owner.controller.abort()
    if (this.previewOwner && key(this.previewOwner.target) === key(target)) this.closePreview()
    this.dismissTask(target); this.created.delete(key(target)); releaseOfficeOleCreations(this.studio, target)
  }
  deactivate(unitId: string): void {
    for (const owner of [...this.pending.values()]) if (owner.target.unitId === unitId) this.cancel(owner.target)
    if (this.previewOwner?.target.unitId === unitId) this.closePreview()
    this.tasks.value = this.tasks.value.filter(item => item.unitId !== unitId)
    for (const id of this.created.keys()) if ((JSON.parse(id) as [string, string])[0] === unitId) this.created.delete(id)
    releaseOfficeOleCreations(this.studio, { unitId })
  }
  private reconcile(): void {
    for (const [id, owner] of this.pending) try { owner.assertCurrent() } catch {
      owner.controller.abort(); this.pending.delete(id); this.tasks.value = this.tasks.value.filter(item => key(item) !== key(owner.target))
      releaseOfficeOleCreations(this.studio, owner.target)
    }
    if (this.previewOwner) try { this.previewOwner.assertCurrent() } catch { this.closePreview() }
    if (this.previewState.value) {
      const state = this.previewState.value, canCopy = this.canCopy(state.target)
      if (state.canCopy !== canCopy) this.previewState.value = { ...state, canCopy }
    }
    this.tasks.value = this.tasks.value.filter(item => { try { this.source(item, 'view'); return true } catch { return false } })
    for (const [id, result] of this.created) {
      const [unitId, carrierId] = JSON.parse(id) as [string, string]
      try { if (this.source({ unitId, carrierId }, 'view').attachmentId === result.attachmentId) continue } catch { /* Disposed or unreadable source. */ }
      this.created.delete(id); releaseOfficeOleCreations(this.studio, { unitId, carrierId })
    }
  }
  dispose(): void {
    if (this.disposed) return
    this.disposed = true
    for (const owner of this.pending.values()) owner.controller.abort()
    this.pending.clear(); this.created.clear(); this.tasks.value = []
    releaseOfficeOleCreations(this.studio)
    this.closePreview()
    for (const parser of this.parsers) parser.dispose()
    this.parsers.clear()
    for (const subscription of this.subscriptions.splice(0)) subscription.dispose()
  }
}
