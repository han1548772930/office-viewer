import { computed, onActivated, onDeactivated, onUnmounted, ref, shallowRef, watch } from 'vue'
import type { FDocument } from '../../api/facade'
import type { OfficeStudio } from '../../api/office-studio'
import { officeConversionFor } from '../../api/office-conversion'
import type { DocumentModel } from '../../domain/model'
import { cloneModel } from '../../domain/serialization'
import { textTargets, type DocumentSelection } from '../../features/document/model/document-model'
import type { DocumentAuxiliaryBlockHost } from '../../features/document/model/document-block-host'
import { sameDocumentBlockHost } from '../../features/document/model/document-block-host'
import { sameDocumentInputLocation } from '../../features/document/model/document-input-session'
import { assertDocumentPermission, type DocumentPermissionContext } from '../../features/document/permissions/document-permissions'
import { assertDocumentMailMergeReadable, type DocumentMailMergeOutput } from '../../features/document/services/document-mail-merge'

export type DocumentMailMergeOutputFormat = 'docx' | 'pdf'
export interface DocumentMailMergeDownload { name: string; recordIndex: number }
interface Source {
  studio: OfficeStudio; api: FDocument; model: DocumentModel; revision: number; history: number;
  input?: number; output: number; user: string
  selection: DocumentSelection; host?: DocumentAuxiliaryBlockHost
}
interface PreparedFile extends DocumentMailMergeDownload { file: File; format: DocumentMailMergeOutputFormat }
interface ClosedSource {
  owner: Source; root: HTMLElement; input: Element | null; focused: Element | null; panelFocused: boolean; epoch: number
  session: ReturnType<FDocument['getInputState']>
}

/** The Workbench routes its existing command owner to open(). Detached preview
 * models never bind a live document editor or publish content history. */
export function useDocumentMailMerge(context: {
  studio(): OfficeStudio | undefined; api(): FDocument | undefined; model(): DocumentModel;
  selection(): DocumentSelection; host(): DocumentAuxiliaryBlockHost | undefined;
  root(): HTMLElement | null | undefined; panelRoot(): HTMLElement | null | undefined; inputEpoch(): number;
  permission?(): DocumentPermissionContext;
  composing(): boolean; panelComposing?(): boolean; focus(): void; select(selection: DocumentSelection, host?: DocumentAuxiliaryBlockHost): void
}) {
  const panelOpen = ref(false), selection = shallowRef<DocumentSelection>(), host = shallowRef<DocumentAuxiliaryBlockHost>()
  const previewModel = shallowRef<DocumentModel>(), previewSelection = shallowRef<DocumentSelection>()
  const busy = ref(false), progress = ref(''), error = ref(''), files = shallowRef<PreparedFile[]>([])
  const source = shallowRef<Source>()
  let active = true, task: AbortController | undefined, closedOwner: ClosedSource | undefined
  const capture = (): Source => {
    const studio = context.studio(), api = context.api()
    if (!studio || studio.isDisposed || !api || api.isDisposed || api.id !== context.model().id) throw new Error('当前文档工作台不可用。')
    return { studio, api, model: context.model(), revision: api.getModelRevision(), history: api.getHistoryGeneration(),
      input: api.getInputState()?.generation, output: api.outputPermissionGeneration, user: api.getCurrentUserId(),
      selection: cloneModel(context.selection()), ...(context.host() ? { host: cloneModel(context.host()!) } : {}) }
  }
  function assertOwnerCurrent(state: Source): void {
    if (!active || state.studio !== context.studio() || state.studio.isDisposed || state.api.isDisposed
      || state.api !== context.api() || state.model !== context.model() || context.composing() || context.permission?.().readOnly
      || state.user !== state.api.getCurrentUserId() || state.revision !== state.api.getModelRevision()
      || state.history !== state.api.getHistoryGeneration() || state.input !== state.api.getInputState()?.generation
      || state.output !== state.api.outputPermissionGeneration || !sameDocumentBlockHost(state.host, context.host())
      || JSON.stringify(state.selection) !== JSON.stringify(context.selection())) throw new Error('邮件合并模板、权限或输入状态已变化，请重新打开面板。')
  }
  function assertCurrent(state: Source, output = false): void {
    if (!panelOpen.value || source.value !== state) throw new Error('邮件合并界面宿主已改变。')
    assertOwnerCurrent(state)
    assertDocumentMailMergeReadable(state.model, { documentId: state.api.id, userId: state.user }, output)
    if (output) state.api.assertCanExport()
  }
  const disabled = computed(() => {
    try {
      const state = capture()
      if (!active || context.composing()) return true
      const permission = { ...context.permission?.(), documentId: state.api.id, userId: state.user }
      assertDocumentMailMergeReadable(state.model, permission)
      assertDocumentPermission(state.model.permissionRules ?? [], permission, 'edit')
      return false
    } catch { return true }
  })
  const readOnly = computed(() => { try { if (!source.value) return true; assertCurrent(source.value); return false } catch { return true } })
  const downloads = computed<DocumentMailMergeDownload[]>(() => files.value.map(({ name, recordIndex }) => ({ name, recordIndex })))
  function cancelOutput(): void { task?.abort(); task = undefined; busy.value = false; progress.value = '' }
  function closePreview(): void { previewModel.value = undefined; previewSelection.value = undefined }
  function close(): void {
    if (panelOpen.value && source.value) {
      closedOwner = undefined
      try {
        const root = context.root(), focused = root?.ownerDocument.activeElement ?? null
        closedOwner = root ? { owner: source.value, root, input: root.querySelector('[aria-label="文档文字输入"]'), focused,
          panelFocused: !!focused && context.panelRoot()?.contains(focused) === true,
          epoch: context.inputEpoch(), session: source.value.api.getInputState() } : undefined
      } catch { /* A retired source can close without restoring its focus. */ }
    }
    cancelOutput(); closePreview(); files.value = []; source.value = undefined; panelOpen.value = false; error.value = ''
  }
  function closed(): void {
    const state = closedOwner; closedOwner = undefined
    if (!state || panelOpen.value || context.panelComposing?.()) return
    try {
      const { owner, root, input, focused, panelFocused, epoch, session } = state
      assertOwnerCurrent(owner)
      assertDocumentMailMergeReadable(owner.model, { documentId: owner.api.id, userId: owner.user })
      assertOwnerCurrent(owner)
      const latest = owner.api.getInputState(), currentFocus = root.ownerDocument.activeElement
      if (root !== context.root() || !root.isConnected || epoch !== context.inputEpoch() || !input?.isConnected
        || input !== root.querySelector('[aria-label="文档文字输入"]')
        || (!session ? !!latest : !latest || session.valid !== latest.valid || session.generation !== latest.generation
          || session.modelRevision !== latest.modelRevision || !sameDocumentInputLocation(session.location, latest.location))
        || currentFocus && currentFocus !== root.ownerDocument.body && currentFocus !== input
          && !(panelFocused && currentFocus === focused)) return
      context.focus()
    }
    catch { /* A closing dialog cannot focus another template or input owner. */ }
  }
  function open(): boolean {
    if (context.panelComposing?.()) return false
    if (panelOpen.value) {
      try { if (!source.value) return false; assertCurrent(source.value); return true }
      catch { return false }
    }
    if (disabled.value) return false
    closedOwner = undefined
    cancelOutput(); closePreview(); files.value = []; error.value = ''; source.value = capture()
    selection.value = cloneModel(context.selection()); host.value = context.host() ? { ...context.host()! } : undefined
    panelOpen.value = true; return true
  }
  /** Called only after this panel's own synchronous save/insert transaction. */
  function saved(): void {
    const before = source.value
    if (!before || before.api !== context.api() || before.studio !== context.studio() || before.user !== before.api.getCurrentUserId()) { close(); return }
    cancelOutput(); closePreview(); files.value = []; source.value = capture()
  }
  function inserted(next: DocumentSelection): void {
    if (!source.value) return
    context.select(next, host.value); selection.value = cloneModel(next); saved()
  }
  function preview(result: DocumentMailMergeOutput): void {
    try {
      if (!source.value) return
      assertCurrent(source.value)
      const point = textTargets(result.model)[0]
      if (!point) throw new Error('邮件合并预览缺少可显示的文本段落。')
      previewModel.value = result.model; previewSelection.value = { anchor: { ...point, offset: 0 }, focus: { ...point, offset: 0 } }
    } catch (cause) { error.value = cause instanceof Error ? cause.message : String(cause) }
  }
  async function output(results: DocumentMailMergeOutput[], format: DocumentMailMergeOutputFormat): Promise<void> {
    const state = source.value
    if (!state || busy.value) return
    const controller = task = new AbortController(), prepared: PreparedFile[] = []
    let bytes = 0
    busy.value = true; error.value = ''; files.value = []
    const check = () => { controller.signal.throwIfAborted(); assertCurrent(state, true) }
    try {
      if (format !== 'docx' && format !== 'pdf') throw new TypeError('邮件合并输出格式无效。')
      for (const [index, result] of results.entries()) {
        check(); progress.value = `输出 ${index + 1} / ${results.length}`
        const file = await officeConversionFor(state.studio).exportDocBySnapshot(result.model, {
          format, signal: controller.signal, userId: state.user, modelRevision: state.revision,
          isCurrent: () => { check(); return true },
          onProgress: event => { if (task === controller) progress.value = `${index + 1} / ${results.length} · ${event.message}` },
        })
        check(); bytes += file.size
        if (bytes > 128 * 1024 * 1024) throw new RangeError('邮件合并文件超过内存预算，请缩小输出范围。')
        prepared.push({ name: file.name, recordIndex: result.recordIndex, file, format })
      }
      check(); files.value = prepared
    } catch (cause) {
      if (task === controller && source.value === state && panelOpen.value && !controller.signal.aborted) error.value = cause instanceof Error ? cause.message : String(cause)
    }
    finally { if (task === controller) { task = undefined; busy.value = false; progress.value = '' } }
  }
  function download(index: number): void {
    try {
      if (!source.value) return
      assertCurrent(source.value, true)
      const item = files.value[index]
      if (!item) throw new RangeError('邮件合并输出文件已不存在。')
      officeConversionFor(source.value.studio).downloadFile(item.file, item.name, item.format)
    } catch (cause) { error.value = cause instanceof Error ? cause.message : String(cause) }
  }
  watch([context.model, context.api, context.composing, () => context.api()?.getModelRevision(), () => context.api()?.getHistoryGeneration(),
    () => context.api()?.getCurrentUserId(), () => context.api()?.getInputState()?.generation, () => context.api()?.outputPermissionGeneration,
    context.selection, context.host, () => context.permission?.().readOnly], () => {
    if (!source.value) return
    try { assertCurrent(source.value) } catch { cancelOutput(); closePreview(); files.value = [] }
  }, { flush: 'sync' })
  onActivated(() => { active = true })
  onDeactivated(() => { active = false; close() })
  onUnmounted(() => { active = false; close() })
  return { panelOpen, selection, host, previewModel, previewSelection, disabled, readOnly, busy, progress, error, downloads,
    open, close, closed, saved, inserted, preview, closePreview, output, cancelOutput, download }
}
