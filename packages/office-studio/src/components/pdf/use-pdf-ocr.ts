import { computed, onBeforeUnmount, ref, shallowRef, watch, type Ref } from 'vue'
import type { FPdf } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'
import { officeConversionFor } from '../../api/office-conversion.ts'

export interface PdfOcrSelection {
  readonly pageIds: readonly string[]
  readonly languages: readonly string[]
  readonly dpi: number
  readonly mode?: 'searchable' | 'editable'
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
  captureFocus: () => () => void
}) {
  const request = shallowRef<Context>()
  const busy = ref(false)
  const error = ref('')
  const progress = shallowRef<{ completed: number; total: number }>()
  let task: AbortController | undefined
  let taskMode: 'editable' | 'searchable' | undefined
  let restore: (() => void) | undefined

  const modes = computed(() => {
    void options.revision.value
    const pdf = options.pdf(), studio = options.studio()
    if (studio.isDisposed || !options.visible() || !options.pages.value.length) return { searchable: false, editable: false }
    return {
      searchable: options.canEdit.value && pdf.canRecognizeText(),
      editable: pdf.canExportEditableOcr(),
    }
  })
  const enabled = computed(() => modes.value.searchable || modes.value.editable)

  function sameView(context: Context): boolean {
    return options.visible() && !context.studio.isDisposed && context.studio === options.studio() && context.pdf === options.pdf()
      && context.user === context.studio.currentUserId && context.pdf.can('view')
  }

  function allowed(context: Context): boolean {
    return sameView(context) && enabled.value
  }

  function current(context: Context): boolean {
    return allowed(context) && context.revision === options.revision.value && context.pdf.getRevision() === context.revision
  }

  function open(): boolean {
    if (!enabled.value || request.value) return false
    const studio = options.studio()
    const context = { pdf: options.pdf(), studio, user: studio.currentUserId, revision: options.revision.value,
      pages: options.pages.value, pageId: options.pageId.value }
    if (!current(context)) return false
    restore = undefined
    error.value = ''
    request.value = context
    return true
  }

  function close(focus = true): void {
    const context = request.value, pending = task
    restore = focus && context && sameView(context) ? options.captureFocus() : undefined
    task = undefined
    taskMode = undefined
    request.value = undefined
    busy.value = false
    error.value = ''
    progress.value = undefined
    pending?.abort()
  }

  function closed(): void {
    const after = restore
    restore = undefined
    if (!request.value) after?.()
  }

  async function recognize(selection: PdfOcrSelection): Promise<void> {
    const context = request.value
    const { mode = 'searchable', ...settings } = selection
    if (!context || !current(context) || !modes.value[mode] || task) return
    const execution = new AbortController(), { signal } = execution
    taskMode = mode
    task = execution
    busy.value = true
    error.value = ''
    progress.value = { completed: 0, total: selection.pageIds.length }
    try {
      const output = await options.queue.run<boolean | File | null>(() => {
        if (!current(context) || !modes.value[mode]) throw new DOMException('PDF 文字识别任务已过期。', 'AbortError')
        const options = { ...settings, signal,
          onProgress(completed: number, total: number) { if (task === execution && current(context)) progress.value = { completed, total } },
        }
        return mode === 'editable' ? context.pdf.exportEditableOcrAsync(options) : context.pdf.recognizeText(options)
      }, signal, false)
      if (task !== execution || !allowed(context) || !modes.value[mode]) return
      if (!output) { error.value = '所选页面未识别到可用文字。'; return }
      if (output instanceof File) officeConversionFor(context.studio).downloadFile(output, output.name, 'pdf')
      close()
    } catch (reason) {
      if (task === execution && current(context) && !(reason instanceof DOMException && reason.name === 'AbortError')) {
        error.value = reason instanceof Error ? reason.message : '无法识别 PDF 页面文字。'
      }
    } finally {
      if (task === execution) {
        task = undefined
        taskMode = undefined
        busy.value = false
        progress.value = undefined
        if (!current(context)) close(false)
      }
    }
  }

  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.revision, modes], () => {
    const context = request.value
    if (context && (!allowed(context) || taskMode && !modes.value[taskMode] || !task && !current(context))) close(false)
  }, { flush: 'sync' })
  onBeforeUnmount(() => close(false))
  return { enabled, modes, request, busy, error, progress, open, close, closed, recognize }
}
