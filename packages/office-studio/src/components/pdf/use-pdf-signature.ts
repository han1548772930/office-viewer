import { computed, onBeforeUnmount, ref, shallowRef, watch, type Ref } from 'vue'
import { PDF_COMMANDS, type FPdf, type PdfPoint } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'
import { pdfSignatureBounds, type PdfSignatureImage } from './pdf-signature-artwork.ts'

interface Context {
  readonly pdf: FPdf
  readonly studio: OfficeStudio
  readonly user: string
  readonly page: PdfPage
  readonly revision: number
  readonly center: PdfPoint
}

export function usePdfSignature(options: {
  pdf: () => FPdf
  studio: () => OfficeStudio
  page: () => PdfPage | undefined
  revision: Ref<number>
  editable: Ref<boolean>
  visible: () => boolean
  queue: PdfRasterQueue
  focus: () => void
  select: (id: string) => void
}) {
  const request = shallowRef<Context>()
  const busy = ref(false)
  const error = ref('')
  let task: AbortController | undefined
  let restore: { context: Context; revision: number; created?: string } | undefined

  const enabled = computed(() => options.editable.value && options.visible() && !!options.page() && !options.studio().isDisposed
    && !options.studio().getCommandDisabledReasons(PDF_COMMANDS.addVisualSignature, options.pdf().getId()).length)

  function samePage(context: Context): boolean {
    return options.visible() && !context.studio.isDisposed && context.studio === options.studio() && context.pdf === options.pdf()
      && context.user === context.studio.currentUserId && context.page.id === options.page()?.id && context.pdf.can('view')
  }

  function allowed(context: Context): boolean {
    return enabled.value && samePage(context) && context.pdf.can('edit')
      && !context.studio.getCommandDisabledReasons(PDF_COMMANDS.addVisualSignature, context.pdf.getId()).length
  }

  function current(context: Context): boolean {
    return allowed(context) && options.page() === context.page && options.revision.value === context.revision
      && context.pdf.getRevision() === context.revision
  }

  function open(center: PdfPoint): void {
    const page = options.page(), studio = options.studio()
    if (!page || request.value) return
    const context = { pdf: options.pdf(), studio, user: studio.currentUserId, page, revision: options.revision.value, center }
    if (!current(context)) return
    restore = undefined
    error.value = ''
    request.value = context
  }

  function close(focus = true, created?: string): void {
    const context = request.value
    restore = focus && context && samePage(context) ? { context, revision: options.revision.value, created } : undefined
    const pending = task
    task = undefined
    request.value = undefined
    busy.value = false
    error.value = ''
    pending?.abort()
  }

  function closed(): void {
    const after = restore
    restore = undefined
    if (!after || request.value || after.revision !== options.revision.value || !samePage(after.context)) return
    if (after.created && allowed(after.context)) options.select(after.created)
    else options.focus()
  }

  async function submit(image: PdfSignatureImage): Promise<void> {
    const context = request.value
    if (!context || task || !current(context)) return
    const execution = new AbortController(), { signal } = execution
    task = execution
    busy.value = true
    error.value = ''
    try {
      const bounds = pdfSignatureBounds(context.center, image, context.page)
      const id = await options.queue.run(() => {
        if (!current(context)) throw new DOMException('签名所属 PDF 页面已变化。', 'AbortError')
        return context.pdf.addVisualSignature(context.page.id, image.file, bounds, image.method, { signal })
      }, signal, false)
      if (task !== execution || !allowed(context)) return
      if (!id) { error.value = '签名未写入 PDF。'; return }
      if (options.revision.value === context.revision + 1) close(true, id)
      else close(false)
    } catch (reason) {
      if (task === execution && current(context) && !(reason instanceof DOMException && reason.name === 'AbortError')) {
        error.value = reason instanceof Error ? reason.message : '无法插入签名。'
      }
    } finally {
      if (task === execution) {
        task = undefined
        busy.value = false
        if (!current(context)) close(false)
      }
    }
  }

  watch([options.pdf, options.studio, () => options.studio().currentUserId, () => options.page()?.id, options.revision, enabled], () => {
    const context = request.value
    if (context && (!allowed(context) || !task && !current(context))) close(false)
  })
  onBeforeUnmount(() => close(false))
  return { request, busy, enabled, error, open, close, closed, submit }
}
