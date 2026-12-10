import { onBeforeUnmount, ref, shallowRef, watch, type Ref } from 'vue'
import { PDF_COMMANDS, type FPdf, type PdfPageFrameChange } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'

export interface PdfPageFrameRequest {
  readonly mode: PdfPageFrameChange['type']; readonly page: PdfPage; readonly pdf: FPdf; readonly revision: number
}
interface Owner { pdf: FPdf; studio: OfficeStudio; user: string; revision: number; mode: PdfPageFrameRequest['mode'] }

export function usePdfPageFrame(options: {
  pdf: () => FPdf; studio: () => OfficeStudio; revision: Ref<number>; enabled: Ref<boolean>
  visible: () => boolean; modeAllowed: (mode: PdfPageFrameRequest['mode']) => boolean; readingPage: () => string; queue: PdfRasterQueue; captureFocus: () => () => void; navigate: (pageId: string) => void
}) {
  const request = shallowRef<PdfPageFrameRequest>()
  const busy = ref(false), error = ref('')
  let owner: Owner | undefined, restore: (() => void) | undefined
  let task: AbortController | undefined

  function capture(mode: Owner['mode']): Owner {
    const studio = options.studio()
    return { studio, mode, pdf: options.pdf(), user: studio.currentUserId, revision: options.revision.value }
  }

  function sameView(context: Owner): boolean {
    return options.visible() && !context.studio.isDisposed && context.pdf === options.pdf() && context.studio === options.studio()
      && context.user === context.studio.currentUserId && context.pdf.can('view')
  }

  function permitted(context: Owner): boolean {
    return options.enabled.value && options.modeAllowed(context.mode) && sameView(context) && context.pdf.can('edit')
      && !context.studio.getCommandDisabledReasons(PDF_COMMANDS.changePageFrame, context.pdf.getId()).length
  }

  function current(context: Owner): boolean {
    return permitted(context) && options.revision.value === context.revision && context.pdf.getRevision() === context.revision
  }

  function open(mode: PdfPageFrameRequest['mode'], pageId: string): boolean {
    const context = capture(mode)
    if (request.value || !current(context)) return false
    const page = context.pdf.getPages().find(page => page.id === pageId)
    if (!page) return false
    error.value = ''
    restore = undefined
    owner = context
    request.value = { mode, page, pdf: context.pdf, revision: context.revision }
    return true
  }

  function close(restoreFocus = true): void {
    const context = owner, pending = task
    restore = restoreFocus && context && sameView(context) ? options.captureFocus() : undefined
    owner = undefined
    request.value = undefined
    task = undefined
    busy.value = false
    error.value = ''
    pending?.abort()
  }

  function closed(): void {
    const restoreFocus = restore
    restore = undefined
    if (!request.value) restoreFocus?.()
  }

  async function submit(change: PdfPageFrameChange): Promise<void> {
    const context = owner
    if (!context || task || request.value?.page.id !== change.pageId || request.value.mode !== change.type || !current(context)) return
    const reading = options.readingPage(), execution = new AbortController()
    const { signal } = execution
    task = execution
    busy.value = true
    error.value = ''
    try {
      const changed = await options.queue.run(() => {
        if (!current(context)) throw new DOMException('PDF 页面状态已变化。', 'AbortError')
        return context.pdf.changePageFrame(change, { signal })
      }, signal, false)
      if (task !== execution || !permitted(context)) return
      if (!changed) { error.value = '页面设置未更改。'; return }
      const follow = context.pdf.getRevision() === context.revision + 1 && options.readingPage() === reading
      // The modal must relinquish ownership before navigation listeners run.
      close(false)
      if (follow) {
        if (reading !== change.pageId) options.navigate(change.pageId)
        if (!request.value && sameView(context) && context.pdf.getRevision() === context.revision + 1) restore = options.captureFocus()
      }
    } catch (reason) {
      if (task === execution && current(context) && !(reason instanceof DOMException && reason.name === 'AbortError')) {
        error.value = reason instanceof Error ? reason.message : '无法设置 PDF 页面。'
      }
    } finally {
      if (task === execution) {
        task = undefined
        busy.value = false
        if (!current(context)) close(false)
      }
    }
  }

  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.revision, options.enabled, options.visible, () => !request.value || options.modeAllowed(request.value.mode)], () => {
    if (owner && (!permitted(owner) || (!task && !current(owner)))) close(false)
  }, { flush: 'sync' })
  onBeforeUnmount(() => close(false))
  return { request, busy, error, open, close, closed, submit }
}
