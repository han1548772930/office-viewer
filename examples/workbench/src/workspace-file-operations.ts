export type OfficeWorkspaceKind = 'workbook' | 'document'
export type WorkspaceKind = OfficeWorkspaceKind | 'pdf'
export type FileAction = 'save' | 'export' | 'export-pdf' | 'export-pdf-searchable' | 'export-pdf-archive'
export type NoticeType = 'success' | 'error' | 'info' | 'warning'

export function workspaceFileNameError(value: string): string | undefined {
  const name = value.trim()
  if (!name) return '文件名不能为空'
  if (/^\.+$/u.test(name)) return '文件名不能只包含句点'
  if (name.length > 255 || /[\u0000-\u001f<>:"/\\|?*]/u.test(name)) return '文件名不能超过255个字符，且不能包含 <>:"/\\|?* 或控制字符'
  return undefined
}

export interface FileSavepoint {
  kind: OfficeWorkspaceKind
  unitId: string
  revision: number
  generation: number
}

export interface FileSnapshot<Model> {
  kind: OfficeWorkspaceKind
  model: Model
  /** Monotonic model version, separate from the content-history savepoint. */
  modelRevision: number
  fileName: string
  format?: 'pdf'
  searchablePdf?: boolean
  archivePdf?: boolean
  savepoint: FileSavepoint
}

export interface ExportTask {
  action: FileAction
  fileName: string
  message: string
  pdfUnitId?: string
}

interface ExportResult {
  bytes: Uint8Array
  warnings: ReadonlyArray<{ code: string; message: string }>
}

interface FileTaskOptions {
  signal: AbortSignal
  onProgress: (progress: { message: string; fileName?: string }) => void
}

export interface WorkspacePdfOutput {
  unitId: string
  fileName: string
  assertCurrent(): void
  write(signal: AbortSignal): Promise<File>
  download(file: File): void
  markSaved(): void
}

export interface WorkspaceFileServices<Model, FileInput extends { name: string }> {
  importFile: (file: FileInput, signal: AbortSignal) => Promise<boolean>
  cancelImport: () => void
  capture: (kind?: OfficeWorkspaceKind, options?: FileTaskOptions) => FileSnapshot<Model> | Promise<FileSnapshot<Model>>
  capturePdf?: (action: FileAction) => WorkspacePdfOutput
  isCurrent: (snapshot: FileSnapshot<Model>) => boolean
  write: (snapshot: FileSnapshot<Model>, options: {
    signal: AbortSignal
    onProgress: (progress: { message: string }) => void
  }) => Promise<ExportResult>
  download: (bytes: Uint8Array, snapshot: FileSnapshot<Model>) => void
  markSaved: (savepoint: FileSavepoint) => boolean
  onExportTask: (task: ExportTask | null) => void
  notify: (type: NoticeType, message: string) => void
}

/** Coordinate file operations without owning a second document or history model. */
export function createWorkspaceFileOperations<Model, FileInput extends { name: string }>(services: WorkspaceFileServices<Model, FileInput>) {
  let importGeneration = 0
  let importController: AbortController | undefined
  let exportGeneration = 0
  let exportController: AbortController | undefined
  let disposed = false

  async function importFile(file: FileInput): Promise<boolean> {
    if (disposed) return false
    const generation = ++importGeneration
    importController?.abort()
    const controller = importController = new AbortController()
    try {
      const applied = await services.importFile(file, controller.signal)
      if (controller.signal.aborted || generation !== importGeneration || !applied) return false
      services.notify('success', `${file.name} 已解析并载入`)
      return true
    } catch (error: unknown) {
      if (!disposed && generation === importGeneration) services.notify('error', error instanceof Error ? error.message : '文件解析失败')
      return false
    } finally { if (importController === controller) importController = undefined }
  }

  function cancelImport(): void {
    importGeneration++
    importController?.abort()
    importController = undefined
    services.cancelImport()
  }

  async function exportFile(action: FileAction = 'save', kind?: WorkspaceKind): Promise<boolean> {
    if (disposed) return false
    const generation = ++exportGeneration
    exportController?.abort()
    const controller = new AbortController()
    exportController = controller
    const current = () => !disposed && !controller.signal.aborted && generation === exportGeneration
    try {
      if (kind === 'pdf') {
        const snapshot = services.capturePdf?.(action)
        if (!snapshot) return false
        services.onExportTask({ action, fileName: snapshot.fileName, message: '正在准备 PDF', pdfUnitId: snapshot.unitId })
        if (!current()) return false
        snapshot.assertCurrent()
        const file = await snapshot.write(controller.signal)
        if (!current()) return false
        snapshot.assertCurrent()
        snapshot.download(file)
        if (action === 'save' && current()) snapshot.markSaved()
        if (current()) services.notify('success', `${file.name} ${action === 'save' ? '保存副本' : '导出文件'}已下载`)
        return true
      }
      const snapshot = await services.capture(kind, { signal: controller.signal, onProgress: progress => {
        if (current()) {
          services.onExportTask({ action, fileName: progress.fileName ?? '', message: progress.message })
        }
      } })
      if (action === 'export-pdf' || action === 'export-pdf-searchable' || action === 'export-pdf-archive') {
        if (action === 'export-pdf-archive') snapshot.archivePdf = true
        if (action === 'export-pdf-searchable') snapshot.searchablePdf = true
        snapshot.format = 'pdf'
        snapshot.fileName = snapshot.fileName.replace(/\.[^.]+$/, '') + (snapshot.archivePdf ? '-pdfa.pdf' : '.pdf')
      }
      if (!current()) return false
      services.onExportTask({ action, fileName: snapshot.fileName, message: '正在准备文件' })
      if (!services.isCurrent(snapshot)) throw new Error('文档版本已变化，请重新导出')
      const result = await services.write(snapshot, {
        signal: controller.signal,
        onProgress: ({ message }) => {
          if (!disposed && generation === exportGeneration) services.onExportTask({ action, fileName: snapshot.fileName, message })
        },
      })
      if (!current()) return false
      if (!services.isCurrent(snapshot)) throw new Error('文档已变化，旧导出结果已丢弃')
      services.download(result.bytes, snapshot)
      // A lossy Office export must not clear the original document's dirty state.
      if (action === 'save' && result.warnings.length === 0) services.markSaved(snapshot.savepoint)
      const format = snapshot.format === 'pdf' ? 'PDF' : snapshot.kind === 'workbook' ? 'XLSX' : 'DOCX'
      if (result.warnings.length) {
        services.notify('info', `${format} 已下载，有 ${result.warnings.length} 项内容未完整保留：${result.warnings[0]!.message}。请保留原文件。`)
      } else {
        services.notify('success', `${snapshot.fileName} ${action === 'save' ? '保存副本' : '导出文件'}已下载`)
      }
      return true
    } catch (error: unknown) {
      if (!disposed && generation === exportGeneration && !controller.signal.aborted) services.notify('error', error instanceof Error ? error.message : 'Office 文件导出失败')
      return false
    } finally {
      if (!disposed && generation === exportGeneration) {
        exportController = undefined
        services.onExportTask(null)
      }
    }
  }

  function cancelExport(): boolean {
    if (!exportController) return false
    exportGeneration++
    exportController.abort()
    exportController = undefined
    services.onExportTask(null)
    if (!disposed) services.notify('info', '导出任务已取消')
    return true
  }

  function dispose(): void {
    if (disposed) return
    disposed = true
    cancelImport()
    exportGeneration++
    exportController?.abort()
    exportController = undefined
  }

  return { importFile, cancelImport, exportFile, cancelExport, dispose }
}
