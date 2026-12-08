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
import { createWorkspaceFileOperations, workspaceFileNameError, type ExportTask, type FileAction, type FileSnapshot, type NoticeType, type WorkspaceKind } from './workspace-file-operations'
import { createWorkspaceHistoryOperations } from './workspace-history-operations'
import { createWorkspaceUnitKey } from './workspace-unit-key'

export function useWorkspaceController() {
  const editor = useEditorStore(studio.pinia)
  const workspaceActive = ref(!studio.isDisposed)
  const notice = ref<{ type: NoticeType; message: string } | null>(null)
  const exportTask = ref<ExportTask | null>(null)
  const diagnosticsOpen = ref(false)
  const renameOpen = ref(false)
  const renameValue = ref('')
  const renameError = ref('')
  let renameTarget: { kind: WorkspaceKind; unitId: string } | undefined
  const pendingNewKind = ref<WorkspaceKind | null>(null)
  let noticeTimer: ReturnType<typeof setTimeout> | undefined

  const activeModel = computed(() => editor.state.activeKind === 'workbook' ? editor.state.workbook : editor.state.document)
  const activeFileName = computed(() => activeModel.value.name)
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
  const modified = computed(() => activeModel.value.modified)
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
      const kind = editor.state.activeKind, unitId = activeModel.value.id
      return unitId ? { kind, unitId } : undefined
    },
    replay: (direction, { kind, unitId }) => studio[direction](kind, unitId),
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
    importFile: (file) => editor.importFile(file),
    cancelImport: () => editor.parser.cancel(),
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
    if (kind === editor.state.activeKind) return
    cancelImport()
    officeAPI.setActiveKind(kind)
  }

  function createNew(kind: WorkspaceKind): void {
    cancelImport()
    if (kind === 'workbook') officeAPI.createWorkbook({ name: '未命名工作簿' })
    else officeAPI.createDocument({ name: '未命名文档' })
    pendingNewKind.value = null
  }

  function requestNew(kind: WorkspaceKind): void {
    const replaced = kind === 'workbook' ? editor.state.workbook : editor.state.document
    if (replaced.modified) pendingNewKind.value = kind
    else createNew(kind)
  }

  function requestRename(): void {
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

  function onPageHide(event: PageTransitionEvent): void { if (!event.persisted) files.dispose() }
  watch(activeFileName, (name) => { document.title = `${name} · Office Studio` }, { immediate: true })
  const routeHash = (kind: WorkspaceKind) => kind === 'document' ? '#docs' : '#sheets'
  function readProductRoute() {
    if (!workspaceActive.value) return
    const kind = location.hash === '#docs' ? 'document' : 'workbook'
    if (location.hash !== routeHash(kind)) history.replaceState(history.state, '', routeHash(kind))
    switchWorkspace(kind)
  }
  watch(() => editor.state.activeKind, kind => {
    if (!workspaceActive.value) return
    if (location.hash !== routeHash(kind)) history.pushState(null, '', routeHash(kind))
  }, { flush: 'sync' })
  const lifecycle = studio.events.addEvent('LifeCycleChanged', event => {
    if (event.stage !== 'disposed') return
    // Retire the cached editor hosts before the Studio releases their models
    // and history owners. A replacement empty model is not a new open unit.
    workspaceActive.value = false
    files.dispose()
    if (noticeTimer) clearTimeout(noticeTimer)
  })
  onMounted(() => {
    readProductRoute()
    window.addEventListener('hashchange', readProductRoute)
    window.addEventListener('pagehide', onPageHide)
  })
  onUnmounted(() => {
    lifecycle.dispose()
    files.dispose()
    window.removeEventListener('hashchange', readProductRoute)
    window.removeEventListener('pagehide', onPageHide)
    if (noticeTimer) clearTimeout(noticeTimer)
  })

  return {
    editor, studio, workspaceActive, notice, activeFileName, workbookKey, documentApi, modified,
    exportTask, diagnosticsOpen, renameOpen, renameValue, renameError, pendingNewKind,
    files, showNotice, undoContent, redoContent, cancelImport, switchWorkspace, requestNew, createNew,
    requestRename, renameFile, onExcelChange, onDocumentChange, saveWorkbook,
    saveDocument, onDragOver, onDrop,
  }
}
