import { onScopeDispose, ref, shallowRef, watch, type Ref } from 'vue'
import { PDF_COMMANDS, type FPdf, type PdfOutlineChange } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { PdfOutlineEntry } from '../../features/pdf/pdf-native-client.ts'
import type { PdfOutlineEditRequest } from './PdfOutlineEditDialog.vue'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'
import { snapshotPdfOutlineChange } from '../../features/pdf/pdf-outline-model.ts'

interface Context { pdf: FPdf; studio: OfficeStudio; revision: number; user: string; pageId: string }

export function usePdfOutlineEdit(options: {
  pdf: () => FPdf; studio: () => OfficeStudio; revision: Ref<number>; enabled: Ref<boolean>
  entries: () => readonly PdfOutlineEntry[]; pageId: Ref<string>; queue: PdfRasterQueue
  captureFocus: () => () => void; report: (reason: unknown) => void
}) {
  const request = shallowRef<PdfOutlineEditRequest>()
  const selected = ref<string>()
  const busy = ref(false), error = ref('')
  let owner: Context | undefined, focusContext: (() => void) | undefined, task: AbortController | undefined
  let disposed = false

  function capture(): Context {
    const studio = options.studio()
    return { studio, pdf: options.pdf(), revision: options.revision.value, user: studio.currentUserId, pageId: options.pageId.value }
  }

  function sameView(context: Context): boolean {
    try { return !disposed && options.enabled.value && context.studio === options.studio() && !context.studio.isDisposed && context.pdf === options.pdf()
      && context.user === context.studio.currentUserId && context.pageId === options.pageId.value && context.pdf.can('view') && context.pdf.can('assemble') } catch { return false }
  }

  function available(context: Context): boolean {
    try { return sameView(context) && !context.studio.getCommandDisabledReasons(PDF_COMMANDS.editOutline, context.pdf.getId()).length } catch { return false }
  }

  function unchanged(context: Context): boolean {
    try { return sameView(context) && context.revision === options.revision.value && context.pdf.getRevision() === context.revision } catch { return false }
  }

  const current = (context: Context) => unchanged(context) && available(context)

  function select(id: string | undefined): void { if (!disposed) selected.value = id }

  function open(mode: PdfOutlineEditRequest['mode'], useSelectedParent = false, target = selected.value): boolean {
    const context = capture(), entry = options.entries().find(entry => entry.id === target)
    if (!current(context) || busy.value || request.value || (mode !== 'add' || useSelectedParent) && !entry) return false
    focusContext = undefined
    error.value = ''
    owner = context
    request.value = mode === 'add'
      ? { mode, id: `office-outline-${globalThis.crypto.randomUUID()}`, parentId: useSelectedParent ? entry?.id : null, pageId: options.pageId.value }
      : { mode, id: entry!.id, entry }
    if (entry && (mode !== 'add' || useSelectedParent)) selected.value = entry.id
    return true
  }

  function close(focus = true): void {
    const context = owner, pending = task
    focusContext = focus && request.value && context && available(context) ? options.captureFocus() : undefined
    request.value = undefined
    owner = undefined
    task = undefined
    busy.value = false
    error.value = ''
    pending?.abort()
  }

  function closed(): void {
    const restoreFocus = focusContext
    focusContext = undefined
    if (!request.value) restoreFocus?.()
  }

  async function apply(change: PdfOutlineChange): Promise<void> {
    const context = owner ?? capture(), beforeRequest = request.value, beforeSelection = selected.value
    if (!current(context) || task || request.value && request.value.id !== change.id) return
    owner = context
    const execution = new AbortController(), { signal } = execution
    task = execution
    busy.value = true
    error.value = ''
    try {
      const submitted = snapshotPdfOutlineChange(change, context.pdf.getPages())
      if (!current(context)) return
      const changed = await options.queue.run(() => {
        if (signal.aborted || !current(context)) throw new DOMException('PDF 目录已变化。', 'AbortError')
        return context.pdf.editOutline([submitted], { signal })
      }, signal, false)
      if (task !== execution || owner !== context || !available(context) || request.value !== beforeRequest) return
      if (!changed) {
        if (request.value) error.value = '书签设置未更改。'
        return
      }
      // Native publication callbacks may perform another edit or select a new bookmark.
      // Keep the committed content while leaving their newer interaction intact.
      if (context.pdf.getRevision() !== context.revision + 1 || options.revision.value !== context.revision + 1
        || selected.value !== beforeSelection) return
      if (submitted.kind !== 'delete') selected.value = submitted.id
      if (submitted.kind === 'delete' && selected.value === submitted.id) selected.value = undefined
      close()
    } catch (reason) {
      if (task === execution && current(context) && !(reason instanceof DOMException && reason.name === 'AbortError')) {
        if (request.value) error.value = reason instanceof Error ? reason.message : '无法编辑 PDF 书签。'
        else options.report(reason)
      }
    } finally {
      if (task === execution) {
        task = undefined
        busy.value = false
        if (owner === context && request.value === beforeRequest && (!request.value || !unchanged(context))) close(false)
      }
    }
  }

  function remove(id = selected.value): boolean {
    if (!id || !current(capture()) || task || request.value || !options.entries().some(entry => entry.id === id)) return false
    void apply({ kind: 'delete', id })
    return true
  }

  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.enabled, options.revision], () => {
    if (owner && (!sameView(owner) || !task && !unchanged(owner))) close(false)
    if (selected.value && !options.entries().some(entry => entry.id === selected.value)) selected.value = undefined
  })
  watch([options.pdf, options.studio, () => options.studio().currentUserId], () => {
    selected.value = undefined
    close(false)
  }, { flush: 'sync' })
  watch(options.pageId, pageId => {
    if (owner && owner.pageId !== pageId) close(false)
    if (options.entries().find(entry => entry.id === selected.value)?.pageId !== pageId) selected.value = undefined
  }, { flush: 'sync' })
  onScopeDispose(() => { disposed = true; selected.value = undefined; close(false) })
  return { request, selected, busy, error, open, select, apply, remove, close, closed }
}
