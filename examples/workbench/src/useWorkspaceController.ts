import { computed, onMounted, onUnmounted, ref, watch } from 'vue'
import {
  captureOfficeEmbedSnapshot,
  ContentHistoryCanceledError,
  downloadOfficeBytes,
  OFFICE_EXPORT_COMMANDS,
  officeDownloadName,
  useEditorStore,
  type DocumentModel,
  type ExcelWorkbookView,
  type WorkbookModel,
  type ExportOutcome,
  type OfficeExportCommandInput,
} from '@office-studio/office-studio'
import { studio, officeAPI } from './runtime'
import { createWorkspaceFileOperations, workspaceFileNameError, type ExportTask, type FileAction, type FileSnapshot, type NoticeType, type OfficeWorkspaceKind, type WorkspaceKind } from './workspace-file-operations'
import { createWorkspaceHistoryOperations } from './workspace-history-operations'
import { createWorkspaceUnitKey } from './workspace-unit-key'
import { useWorkspacePdf } from './use-workspace-pdf'

export function useWorkspaceController() {
  const editor = useEditorStore(studio.pinia)
  const workspaceActive = ref(!studio.isDisposed)
  const notice = ref<{ type: NoticeType; message: string } | null>(null)
  const exportTask = ref<ExportTask | null>(null)
  const diagnosticsOpen = ref(false)
  const renameOpen = ref(false)
  const renameValue = ref('')
  const renameError = ref('')
  let renameTarget: { kind: OfficeWorkspaceKind; unitId: string } | undefined
  const pendingNewKind = ref<OfficeWorkspaceKind | null>(null)
  let noticeTimer: ReturnType<typeof setTimeout> | undefined

  const pdf = useWorkspacePdf(showNotice)
  const activeKind = computed<WorkspaceKind>(() => pdf.visible.value ? 'pdf' : editor.state.activeKind)
  const activeModel = computed(() => editor.state.activeKind === 'workbook' ? editor.state.workbook : editor.state.document)
  const activeFileName = computed(() => activeKind.value === 'pdf' ? pdf.name.value : activeModel.value.name)
  const unitKey = createWorkspaceUnitKey()
  const workbookKey = computed(() => {
    const id = editor.state.workbook.id
    return unitKey('workbook', id, id ? editor.history.units[id] : undefined)
  })
  let documentFacade: ReturnType<typeof officeAPI.getDocument> | undefined
  let documentFacadeId: string | undefined
  let documentFacadeOwner: object | undefined
  const documentApi = computed(() => {
    const id = editor.state.document.id, owner = id ? editor.history.units[id] : undefined
    // Content snapshots change on every edit. The Canvas host must retain its
    // facade and input subscriptions for the lifetime of the same open unit.
    if (id === documentFacadeId && owner === documentFacadeOwner) return documentFacade ?? undefined
    documentFacadeId = id; documentFacadeOwner = owner
    documentFacade = id ? officeAPI.getDocument(id) ?? undefined : undefined
    return documentFacade
  })
  const modified = computed(() => activeKind.value === 'pdf' ? pdf.modified.value : activeModel.value.modified)
  const workbookExportPresentations = new WeakMap<WorkbookModel | DocumentModel, {
    generation: number; userId: string; permissionGeneration: number; historyOwner: object; childrenCurrent(): boolean
  }>()

  function showNotice(type: NoticeType, message: string): void {
    notice.value = { type, message }
    if (noticeTimer) clearTimeout(noticeTimer)
    noticeTimer = setTimeout(() => { notice.value = null }, type === 'error' ? 8000 : 5000)
  }

  const contentHistory = createWorkspaceHistoryOperations({
    captureTarget: () => {
      const kind = activeKind.value, unitId = kind === 'pdf' ? pdf.activePdf.value?.getId() : activeModel.value.id
      return unitId ? { kind, unitId } : undefined
    },
    replay: (direction, { kind, unitId }) => kind === 'pdf' ? pdf.activePdf.value?.[direction]() ?? false : studio[direction](kind, unitId),
    onError: (direction, error) => {
      const action = direction === 'undo' ? '撤销' : '重做'
      if (error instanceof ContentHistoryCanceledError) showNotice('info', `${action}已取消`)
      else showNotice('error', error instanceof Error ? error.message : `${action}失败`)
    },
  })
  const undoContent = contentHistory.undo, redoContent = contentHistory.redo

  function fileSnapshotCurrent(snapshot: FileSnapshot<WorkbookModel | DocumentModel>): boolean {
    const id = snapshot.savepoint.unitId
    const model = snapshot.kind === 'workbook' ? studio.getWorkbookModel(id) : studio.getDocumentModel(id)
    if (!model || model.id !== snapshot.model.id || !editor.history.units[id]) return false
    const revision = snapshot.kind === 'workbook' ? studio.getWorkbookRevision(id) : studio.getDocumentRevision(id)
    const presentation = workbookExportPresentations.get(snapshot.model)
    return (!presentation || presentation.childrenCurrent() && presentation.historyOwner === editor.history.units[id]
      && presentation.generation === studio.instanceSheetWatermarkGeneration && presentation.userId === studio.currentUserId
      && presentation.permissionGeneration === (snapshot.kind === 'workbook' ? studio.getWorkbookOutputPermissionGeneration(id) : studio.getDocumentOutputPermissionGeneration(id)))
      && !!model && model.id === snapshot.model.id && revision === snapshot.modelRevision
      && editor.history.units[id]?.generation === snapshot.savepoint.generation
  }

  const files = createWorkspaceFileOperations<WorkbookModel | DocumentModel, File>({
    async importFile(file, signal) {
      if (!/\.pdf$/i.test(file.name) && file.type.toLowerCase() !== 'application/pdf') {
        const applied = await editor.importFile(file)
        if (applied && !signal.aborted) pdf.visible.value = false
        return applied
      }
      editor.parser.cancel()
      editor.state.parserStatus = 'loading'
      editor.state.parserMessage = `正在读取 ${file.name}`
      editor.state.diagnostics = []
      try {
        const applied = await pdf.open(file, signal)
        if (applied && !signal.aborted) {
          editor.state.parserStatus = 'ready'
          editor.state.parserMessage = '解析完成'
        } else if (!signal.aborted) {
          editor.state.parserStatus = 'idle'
          editor.state.parserMessage = ''
        }
        return applied
      } catch (error) {
        if (signal.aborted) return false
        editor.state.parserStatus = 'error'
        editor.state.parserMessage = error instanceof Error ? error.message : 'PDF 解析失败。'
        throw error
      }
    },
    cancelImport: () => editor.parser.cancel(),
    capturePdf: pdf.captureOutput,
    capture: async (kind = editor.state.activeKind, options) => {
      const initial = kind === 'workbook' ? editor.state.workbook : editor.state.document
      const id = initial.id!
      const savepoint = editor.captureSavepoint(kind), historyOwner = editor.history.units[id]!
      const userId = studio.currentUserId
      const permissionGeneration = kind === 'workbook' ? studio.getWorkbookOutputPermissionGeneration(id) : studio.getDocumentOutputPermissionGeneration(id)
      const assertTarget = () => {
        if (options?.signal.aborted) throw new Error('文件准备已取消')
        const live = kind === 'workbook' ? studio.getWorkbookModel(id) : studio.getDocumentModel(id)
        if (!live || editor.history.units[id] !== historyOwner || historyOwner.generation !== savepoint.generation
          || studio.currentUserId !== userId) throw new Error('文件准备期间文档宿主或用户已变化')
        if (kind === 'workbook') studio.assertCanExportWorkbook(id)
        else studio.assertCanExportDocument(id)
        const currentPermissionGeneration = kind === 'workbook' ? studio.getWorkbookOutputPermissionGeneration(id) : studio.getDocumentOutputPermissionGeneration(id)
        if (currentPermissionGeneration !== permissionGeneration) throw new Error('文件准备期间导出权限已变化')
        return live
      }
      assertTarget()
      if (kind === 'workbook') {
        options?.onProgress({ message: '正在等待最新公式结果', fileName: officeDownloadName(initial, kind) })
        await studio.waitForWorkbookFormulas(id, { signal: options?.signal })
      }
      const captured = captureOfficeEmbedSnapshot(studio, assertTarget(), 'export'), author = captured.model
      const model = author.kind === 'workbook' ? studio.applyInstanceSheetWatermark(author) : author
      workbookExportPresentations.set(model, { generation: studio.instanceSheetWatermarkGeneration, userId, permissionGeneration, historyOwner, childrenCurrent: captured.isCurrent })
      const modelRevision = kind === 'workbook' ? studio.getWorkbookRevision(id) : studio.getDocumentRevision(id)
      return { kind, model, modelRevision, fileName: officeDownloadName(model, kind),
        savepoint: { kind, ...studio.editor.history.captureSavepoint(id) } }
    },
    isCurrent: fileSnapshotCurrent,
    write: (snapshot, options) => studio.executeCommand<OfficeExportCommandInput, ExportOutcome>(
      snapshot.format === 'pdf' ? OFFICE_EXPORT_COMMANDS.pdf : OFFICE_EXPORT_COMMANDS.model, { model: snapshot.model, options: {
      ...options,
      format: snapshot.format,
      ...(snapshot.archivePdf ? { pdf: { searchableText: true, archive: true } }
        : snapshot.searchablePdf ? { pdf: { searchableText: true, hyperlinks: true } } : {}),
      chartThemes: studio.chartThemes,
      userId: studio.currentUserId,
      locale: studio.regionalSettings.region.value,
      ...(snapshot.format === 'pdf' && snapshot.kind === 'document' ? { instanceDocumentWatermark: studio.getInstanceSheetWatermark() } : {}),
      watermarkUser: { name: workbookExportPresentations.get(snapshot.model)?.userId ?? studio.currentUserId,
        uid: workbookExportPresentations.get(snapshot.model)?.userId ?? studio.currentUserId },
      modelRevision: snapshot.modelRevision,
      isCurrent: context => context.unitId === snapshot.savepoint.unitId && context.baseRevision === snapshot.modelRevision
        && fileSnapshotCurrent(snapshot),
    } }),
    download: (bytes, snapshot) => {
      if (!fileSnapshotCurrent(snapshot)) throw new Error('文档或嵌入内容在写出期间已变化，请重新保存。')
      if (snapshot.kind === 'workbook') studio.assertCanExportWorkbook(snapshot.savepoint.unitId)
      else studio.assertCanExportDocument(snapshot.savepoint.unitId)
      downloadOfficeBytes(bytes, snapshot.fileName, snapshot.kind, snapshot.format)
    },
    markSaved: (savepoint) => editor.markSaved(savepoint),
    onExportTask: (task) => { exportTask.value = task },
    notify: showNotice,
  })

  function cancelImport(): void {
    if (editor.state.parserStatus !== 'loading') return
    files.cancelImport()
    showNotice('info', '文件导入已取消')
  }

  function switchWorkspace(kind: WorkspaceKind): void {
    if (kind === activeKind.value) return
    cancelImport()
    pdf.pendingClose.value = undefined
    if (kind === 'pdf') {
      try { pdf.show() } catch (error) { pdf.report(error) }
    } else {
      officeAPI.setActiveKind(kind)
      pdf.visible.value = false
    }
  }

  function createNew(kind: WorkspaceKind): void {
    cancelImport()
    if (kind === 'pdf') {
      try { pdf.create() } catch (error) { pdf.report(error) }
      return
    }
    if (kind === 'workbook') officeAPI.createWorkbook({ name: '未命名工作簿' })
    else officeAPI.createDocument({ name: '未命名文档' })
    pdf.visible.value = false
    pendingNewKind.value = null
  }

  function requestNew(kind: WorkspaceKind): void {
    if (kind === 'pdf') { createNew(kind); return }
    const replaced = kind === 'workbook' ? editor.state.workbook : editor.state.document
    if (replaced.modified) pendingNewKind.value = kind
    else createNew(kind)
  }

  function requestRename(): void {
    if (activeKind.value === 'pdf') return
    const savepoint = editor.captureSavepoint()
    renameTarget = { kind: savepoint.kind, unitId: savepoint.unitId }
    renameValue.value = activeFileName.value
    renameError.value = ''
    renameOpen.value = true
  }

  function renameFile(): void {
    const name = renameValue.value.trim()
    const error = workspaceFileNameError(name)
    if (error) { renameError.value = error; return }
    try {
      const unit = renameTarget?.kind === 'workbook'
        ? officeAPI.getWorkbook(renameTarget.unitId)
        : renameTarget ? officeAPI.getDocument(renameTarget.unitId) : undefined
      if (!unit) throw new Error('当前文件已切换，请重新打开重命名窗口')
      unit.setName(name)
      renameOpen.value = false
    } catch (error: unknown) {
      renameError.value = error instanceof Error ? error.message : '文件重命名失败'
    }
  }

  function onExcelChange(view: ExcelWorkbookView): void { editor.replaceWorkbookFromView(view, studio.regionalSettings.region.value) }
  function onDocumentChange(model: DocumentModel): void { editor.replaceDocumentFromView(model) }

  function saveWorkbook(view: ExcelWorkbookView, action: FileAction = 'save'): void {
    onExcelChange(view)
    void files.exportFile(action, 'workbook')
  }

  function saveDocument(payload: { model: DocumentModel }, action: FileAction = 'save'): void {
    onDocumentChange(payload.model)
    void files.exportFile(action, 'document')
  }

  function selectPdf(id: string): void {
    cancelImport()
    pdf.pendingClose.value = undefined
    try { pdf.show(id, true) } catch (error) { pdf.report(error) }
  }

  function closePdf(id = pdf.pendingClose.value): void {
    if (!id) return
    if (exportTask.value?.pdfUnitId === id) files.cancelExport()
    try { pdf.close(id) } catch (error) { pdf.report(error) }
  }

  function requestClosePdf(): void {
    if (activeKind.value !== 'pdf') return
    try { const target = pdf.requestClose(); if (target) closePdf(target) }
    catch (error) { pdf.report(error) }
  }

  function onDragOver(event: DragEvent): void {
    if (!event.dataTransfer?.types.includes('Files')) return
    event.preventDefault()
    event.dataTransfer.dropEffect = 'copy'
  }

  function onDrop(event: DragEvent): void {
    if (event.defaultPrevented) return
    const file = event.dataTransfer?.files[0]
    if (!file) return
    event.preventDefault()
    void files.importFile(file)
  }

  function onPageHide(event: PageTransitionEvent): void {
    if (event.persisted) return
    workspaceActive.value = false
    files.dispose()
    pdf.dispose()
  }
  watch(activeFileName, (name) => { document.title = `${name} · Office Studio` }, { immediate: true })
  const routeHash = (kind: WorkspaceKind) => kind === 'pdf' ? '#pdf' : kind === 'document' ? '#docs' : '#sheets'
  function readProductRoute() {
    if (!workspaceActive.value) return
    const kind = location.hash === '#pdf' ? 'pdf' : location.hash === '#docs' ? 'document' : 'workbook'
    if (location.hash !== routeHash(kind)) history.replaceState(history.state, '', routeHash(kind))
    switchWorkspace(kind)
  }
  watch(activeKind, kind => {
    if (!workspaceActive.value) return
    if (location.hash !== routeHash(kind)) history.pushState(null, '', routeHash(kind))
  }, { flush: 'sync' })
  const lifecycle = studio.events.addEvent('LifeCycleChanged', event => {
    if (event.stage !== 'disposed') return
    // Retire the cached editor hosts before the Studio releases their models
    // and history owners. A replacement empty model is not a new open unit.
    workspaceActive.value = false
    files.dispose()
    pdf.dispose()
    if (noticeTimer) clearTimeout(noticeTimer)
  })
  onMounted(() => {
    readProductRoute()
    window.addEventListener('hashchange', readProductRoute)
    window.addEventListener('pagehide', onPageHide)
  })
  onUnmounted(() => {
    lifecycle.dispose()
    workspaceActive.value = false
    files.dispose()
    pdf.dispose()
    window.removeEventListener('hashchange', readProductRoute)
    window.removeEventListener('pagehide', onPageHide)
    if (noticeTimer) clearTimeout(noticeTimer)
  })

  return {
    editor, studio, workspaceActive, notice, activeFileName, workbookKey, documentApi, modified, activeKind, pdf,
    exportTask, diagnosticsOpen, renameOpen, renameValue, renameError, pendingNewKind,
    files, showNotice, undoContent, redoContent, cancelImport, switchWorkspace, requestNew, createNew,
    requestRename, renameFile, onExcelChange, onDocumentChange, saveWorkbook,
    saveDocument, selectPdf, requestClosePdf, closePdf, onDragOver, onDrop,
  }
}
