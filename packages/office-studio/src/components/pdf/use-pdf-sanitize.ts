import { onBeforeUnmount, ref, shallowRef, watch, type Ref } from 'vue'
import { officeConversionFor } from '../../api/office-conversion.ts'
import { PDF_COMMANDS, type FPdf } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'

export interface PdfSanitizeSelection { metadata: boolean; attachments: boolean; annotations: boolean; forms: boolean; croppedContent?: boolean; croppedImagePixels?: boolean; nativeCroppedImagePixels?: boolean; hiddenLayers?: boolean }
interface Context { pdf: FPdf; studio: OfficeStudio; user: string; revision: number }

export function usePdfSanitize(options: {
  pdf: () => FPdf
  studio: () => OfficeStudio
  revision: Ref<number>
  enabled: Ref<boolean>
  visible: () => boolean
  queue: PdfRasterQueue
  captureFocus: () => () => void
}) {
  const request = shallowRef<Context>()
  const busy = ref(false)
  const error = ref('')
  let task: AbortController | undefined
  let restore: (() => void) | undefined

  function current(context: Context): boolean {
    return options.visible() && !context.studio.isDisposed && context.pdf === options.pdf() && context.studio === options.studio()
      && context.user === context.studio.currentUserId && context.revision === options.revision.value
      && context.pdf.can('view') && context.pdf.getRevision() === context.revision
  }

  function allowed(context: Context): boolean {
    return options.enabled.value && current(context) && context.pdf.can('export')
      && !context.studio.getCommandDisabledReasons(PDF_COMMANDS.sanitize, context.pdf.getId()).length
  }

  function open(): boolean {
    if (request.value) return false
    const studio = options.studio()
    const context = { studio, pdf: options.pdf(), user: studio.currentUserId, revision: options.revision.value }
    if (!allowed(context)) return false
    restore = undefined
    error.value = ''
    request.value = context
    return true
  }

  function close(focus = true): void {
    const context = request.value, pending = task
    restore = focus && context && current(context) ? options.captureFocus() : undefined
    request.value = undefined
    task = undefined
    busy.value = false
    error.value = ''
    pending?.abort()
  }

  function closed(): void {
    const after = restore
    restore = undefined
    if (!request.value) after?.()
  }

  async function sanitize(selection: PdfSanitizeSelection): Promise<void> {
    const context = request.value
    if (!context || task || !allowed(context) || !Object.values(selection).some(Boolean)) return
    const execution = new AbortController()
    const { signal } = execution
    task = execution
    busy.value = true
    error.value = ''
    try {
      const base = context.pdf.getName().replace(/\.pdf$/i, '') || 'PDF'
      const file = await options.queue.run(() => {
        if (!allowed(context)) throw new DOMException('PDF 清理任务已取消。', 'AbortError')
        return context.pdf.sanitizePdf({ ...selection, signal, fileName: `${base}-清理副本.pdf` })
      }, signal, false)
      if (task !== execution || !allowed(context)) return
      officeConversionFor(context.studio).downloadFile(file, file.name, 'pdf')
      close()
    } catch (reason) {
      if (task === execution && allowed(context) && !(reason instanceof DOMException && reason.name === 'AbortError')) {
        error.value = reason instanceof Error ? reason.message : '无法生成清理后的 PDF。'
      }
    } finally { if (task === execution) { task = undefined; busy.value = false } }
  }

  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.revision, options.enabled, options.visible], () => {
    if (request.value && !allowed(request.value)) close(false)
  })
  onBeforeUnmount(() => close(false))
  return { request, busy, error, open, close, closed, sanitize }
}
