import { computed, ref, shallowReactive, shallowRef } from 'vue'
import type { FPdf, PdfPage } from '@office-studio/office-studio'
import { officeAPI, studio } from './runtime'
import type { FileAction, NoticeType, WorkspacePdfOutput } from './workspace-file-operations'

interface PdfSession {
  pdf: FPdf
  savedPages?: readonly PdfPage[]
  subscription: ReturnType<FPdf['subscribe']>
}
interface PdfPasswordRequest {
  readonly name: string
  readonly incorrect: boolean
  resolve(value: string | null): void
}

export function useWorkspacePdf(notify: (type: NoticeType, message: string) => void) {
  const sessions = shallowReactive(new Map<string, PdfSession>())
  const visible = ref(false)
  const selectedId = ref<string>()
  const stateVersion = ref(0)
  const focusRequest = ref(0)
  const pendingClose = ref<string>()
  const passwordRequest = shallowRef<PdfPasswordRequest>()
  const activePdf = computed(() => selectedId.value ? sessions.get(selectedId.value)?.pdf : undefined)
  const canView = computed(() => { void stateVersion.value; return activePdf.value?.can('view') ?? false })
  const canSave = computed(() => {
    void stateVersion.value
    const pdf = activePdf.value
    return pdf?.can(officeAPI.getPdfSyncState(pdf.getId()) ? 'view' : 'save') ?? false
  })
  const canExport = computed(() => { void stateVersion.value; return activePdf.value?.can('export') ?? false })
  function readableName(pdf: FPdf | undefined): string {
    try { return pdf?.getName() ?? 'PDF' } catch { return 'PDF' }
  }
  const name = computed(() => { void stateVersion.value; return readableName(activePdf.value) })
  const documents = computed(() => {
    void stateVersion.value
    return Array.from(sessions, ([id, { pdf }]) => ({ id, label: readableName(pdf), selected: id === selectedId.value }))
  })

  function isModified(session: PdfSession): boolean {
    const sync = officeAPI.getPdfSyncState(session.pdf.getId())
    if (sync) return !sync.durable || sync.pendingCount > 0
    try { return session.pdf.getPages() !== session.savedPages } catch { return true }
  }

  const modified = computed(() => {
    void stateVersion.value
    const session = selectedId.value ? sessions.get(selectedId.value) : undefined
    return session ? isModified(session) : false
  })

  const contentPermissions = studio.events.addEvent('ContentReadPermissionChanged', ({ unitId }) => {
    if (sessions.has(unitId)) stateVersion.value++
  })

  function show(id = selectedId.value, focus = false): void {
    if (!id) { create(); return }
    const session = id ? sessions.get(id) : undefined
    if (!session) throw new Error('该 PDF 已关闭。')
    if (session?.pdf.can('view')) officeAPI.setActivePdf(session.pdf.getId())
    selectedId.value = id
    visible.value = true
    if (focus && session) focusRequest.value++
  }

  function adopt(pdf: FPdf, imported: boolean): void {
    const id = pdf.getId()
    try {
      const pages = pdf.getPages()
      const subscription = pdf.subscribe(() => {
        stateVersion.value++
        if (studio.isDisposed || !sessions.has(id)) return
        try { if (officeAPI.getPdf(id) === null) remove(id) }
        catch { /* A permission change does not close the unit. */ }
      })
      sessions.set(id, { pdf, subscription, ...(imported ? { savedPages: pages } : {}) })
      pendingClose.value = undefined
      show(id, true)
    } catch (error) {
      sessions.get(id)?.subscription.dispose()
      sessions.delete(id)
      if (!studio.isDisposed) officeAPI.closePdf(id)
      throw error
    }
  }

  async function open(file: File, signal: AbortSignal): Promise<boolean> {
    let password: string | undefined
    while (!signal.aborted && !studio.isDisposed) {
      try {
        const pdf = await officeAPI.openPdf(file, { signal, password, makeCurrent: false })
        if (signal.aborted || studio.isDisposed) {
          if (!studio.isDisposed) officeAPI.closePdf(pdf.getId())
          return false
        }
        adopt(pdf, true)
        return true
      } catch (error) {
        if (signal.aborted || studio.isDisposed) return false
        const code = error instanceof Error && 'code' in error ? error.code : undefined
        if (code !== 'PDF_PASSWORD_REQUIRED' && code !== 'PDF_PASSWORD_INCORRECT') throw error
        password = undefined
        const value = await requestPassword(file.name, code === 'PDF_PASSWORD_INCORRECT', signal)
        if (value === null) return false
        password = value
      }
    }
    return false
  }

  function requestPassword(name: string, incorrect: boolean, signal: AbortSignal): Promise<string | null> {
    if (signal.aborted) return Promise.resolve(null)
    passwordRequest.value?.resolve(null)
    return new Promise(resolve => {
      const request: PdfPasswordRequest = {
        name, incorrect,
        resolve(value) {
          signal.removeEventListener('abort', abort)
          if (passwordRequest.value === request) passwordRequest.value = undefined
          resolve(value)
        },
      }
      const abort = () => request.resolve(null)
      passwordRequest.value = request
      signal.addEventListener('abort', abort, { once: true })
    })
  }

  function submitPassword(value: string): void { passwordRequest.value?.resolve(value) }
  function cancelPassword(): void { passwordRequest.value?.resolve(null) }

  function create(): void { adopt(officeAPI.createPdf({ name: '未命名 PDF', makeCurrent: false }), false) }

  function requestClose(): string | undefined {
    const id = selectedId.value, session = id ? sessions.get(id) : undefined
    if (!id || !session) return
    if (isModified(session)) { pendingClose.value = id; return }
    return id
  }

  function remove(id: string): void {
    const session = sessions.get(id)
    if (!session) return
    session.subscription.dispose()
    sessions.delete(id)
    if (pendingClose.value === id) pendingClose.value = undefined
    if (selectedId.value !== id) return
    const next = Array.from(sessions.keys()).at(-1)
    selectedId.value = next
    if (visible.value && next) show(next, true)
    else if (visible.value) {
      visible.value = false
      focusRequest.value++
    }
  }

  function close(id: string): void {
    if (!sessions.has(id)) return
    officeAPI.closePdf(id)
    remove(id)
  }

  function captureOutput(action: FileAction): WorkspacePdfOutput {
    const pdf = activePdf.value
    const copy = action !== 'save', capability = copy ? 'export' : 'save'
    if (!pdf?.can(capability)) throw new Error(copy ? '当前用户没有 PDF 导出权限。' : '当前用户没有 PDF 保存权限。')
    const unitId = pdf.getId(), revision = pdf.getRevision(), pages = pdf.getPages(), user = studio.currentUserId
    const originalName = pdf.getName()
    const fileName = /\.pdf$/i.test(originalName) ? originalName : `${originalName}.pdf`
    const assertCurrent = () => {
      if (sessions.get(unitId)?.pdf !== pdf || studio.isDisposed || studio.currentUserId !== user || !pdf.can(capability)
        || pdf.getRevision() !== revision) throw new Error('PDF 或导出权限已变化，请重新保存。')
    }
    return {
      unitId, fileName, assertCurrent,
      write: signal => pdf.exportPdf({ signal, fileName, asCopy: copy }),
      download: file => officeAPI.downloadFile(file, file.name, 'pdf'),
      markSaved() {
        assertCurrent()
        const session = sessions.get(unitId)!
        sessions.set(unitId, { ...session, savedPages: pages })
      },
    }
  }

  function report(error: unknown): void { notify('error', error instanceof Error ? error.message : 'PDF 操作失败。') }

  function dispose(): void {
    cancelPassword()
    contentPermissions.dispose()
    for (const session of sessions.values()) session.subscription.dispose()
    if (!studio.isDisposed) for (const id of sessions.keys()) officeAPI.closePdf(id)
    sessions.clear()
    visible.value = false
  }

  return { activePdf, visible, documents, canView, canSave, canExport, name, modified, focusRequest, pendingClose,
    passwordRequest, submitPassword, cancelPassword, open, create, show, adopt, requestClose, close, captureOutput, report, dispose }
}
