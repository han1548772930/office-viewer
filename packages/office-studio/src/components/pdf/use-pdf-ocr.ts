import { computed, onBeforeUnmount, ref, shallowRef, watch, type Ref } from 'vue'
import { PDF_COMMANDS, type FPdf } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'

export interface PdfOcrSelection {
  readonly pageIds: readonly string[]
  readonly languages: readonly string[]
  readonly dpi: number
}
interface Context {
  readonly pdf: FPdf
  readonly studio: OfficeStudio
  readonly user: string
  readonly revision: number
  readonly pages: readonly PdfPage[]
  readonly pageId: string
}

export function usePdfOcr(options: {
  pdf: () => FPdf
  studio: () => OfficeStudio
  revision: Ref<number>
  pages: Ref<readonly PdfPage[]>
  pageId: Ref<string>
  canEdit: Ref<boolean>
  visible: () => boolean
  queue: PdfRasterQueue
  focus: () => void
}) {
  const request = shallowRef<Context>()
  const busy = ref(false)
  const error = ref('')
  const progress = shallowRef<{ completed: number; total: number }>()
  let task: AbortController | undefined
  let restore: Context | undefined

  const enabled = computed(() => {
    void options.revision.value
    const pdf = options.pdf(), studio = options.studio()
    return !studio.isDisposed && options.visible() && options.canEdit.value && !!options.pages.value.length && pdf.canRecognizeText()
      && !studio.getCommandDisabledReasons(PDF_COMMANDS.recognizeText, pdf.getId()).length
  })

  function sameView(context: Context): boolean {
    return options.visible() && !context.studio.isDisposed && context.studio === options.studio() && context.pdf === options.pdf()
      && context.user === context.studio.currentUserId && context.pdf.can('view')
  }

  function allowed(context: Context): boolean {
    return sameView(context) && enabled.value && context.pdf.canRecognizeText()
      && !context.studio.getCommandDisabledReasons(PDF_COMMANDS.recognizeText, context.pdf.getId()).length
  }

  function current(context: Context): boolean {
    return allowed(context) && context.revision === options.revision.value && context.pdf.getRevision() === context.revision
  }

  function open(): void {
    if (!enabled.value || request.value) return
    const studio = options.studio()
    const context = { pdf: options.pdf(), studio, user: studio.currentUserId, revision: options.revision.value,
      pages: options.pages.value, pageId: options.pageId.value }
    if (!current(context)) return
    restore = undefined
    error.value = ''
    request.value = context
  }

  function close(focus = true): void {
    const context = request.value, pending = task
    restore = focus && context && sameView(context) ? context : undefined
    task = undefined
    request.value = undefined
    busy.value = false
    error.value = ''
    progress.value = undefined
    pending?.abort()
  }

  function closed(): void {
    const context = restore
    restore = undefined
    if (context && !request.value && sameView(context)) options.focus()
  }

  async function recognize(selection: PdfOcrSelection): Promise<void> {
    const context = request.value
    if (!context || !current(context) || task) return
    const execution = new AbortController(), { signal } = execution
    task = execution
    busy.value = true
    error.value = ''
    progress.value = { completed: 0, total: selection.pageIds.length }
    try {
      const changed = await options.queue.run(() => {
        if (!current(context)) throw new DOMException('PDF 文字识别任务已过期。', 'AbortError')
        return context.pdf.recognizeText({ ...selection, mode: 'searchable', signal,
          onProgress(completed, total) { if (task === execution && current(context)) progress.value = { completed, total } },
        })
      }, signal, false)
      if (task !== execution || !allowed(context)) return
      if (!changed) { error.value = '所选页面未生成新的文字层。'; return }
      close()
    } catch (reason) {
      if (task === execution && current(context) && !(reason instanceof DOMException && reason.name === 'AbortError')) {
        error.value = reason instanceof Error ? reason.message : '无法识别 PDF 页面文字。'
      }
    } finally {
      if (task === execution) {
        task = undefined
        busy.value = false
        progress.value = undefined
        if (!current(context)) close(false)
      }
    }
  }

  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.revision, enabled], () => {
    const context = request.value
    if (context && (!allowed(context) || !task && !current(context))) close(false)
  })
  onBeforeUnmount(() => close(false))
  return { enabled, request, busy, error, progress, open, close, closed, recognize }
}
