import { computed, onBeforeUnmount, ref, shallowRef, watch, type Ref } from 'vue'
import { officeConversionFor } from '../../api/office-conversion.ts'
import { PDF_COMMANDS, type FPdf, type PdfProtectionOptions } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'

export type PdfProtectionMode = 'protect' | 'remove'
interface Context {
  pdf: FPdf
  studio: OfficeStudio
  user: string
  revision: number
  mode: PdfProtectionMode
}

export function usePdfProtection(options: {
  pdf: () => FPdf
  studio: () => OfficeStudio
  revision: Ref<number>
  source: Readonly<Ref<ReturnType<FPdf['getInformation']>['source']>>
  canExport: Ref<boolean>
  visible: () => boolean
  queue: PdfRasterQueue
  captureFocus: () => () => void
}) {
  const request = shallowRef<Context>()
  const busy = ref(false)
  const error = ref('')
  let task: AbortController | undefined
  let restore: (() => void) | undefined

  function canApply(mode: PdfProtectionMode, studio: OfficeStudio, pdf: FPdf, source: typeof options.source.value): boolean {
    const command = mode === 'protect' ? PDF_COMMANDS.protect : PDF_COMMANDS.removeProtection
    const permission = source?.permissions
    return !source?.signed && (mode === 'protect' ? !permission || permission.owner : permission?.owner === true)
      && !studio.getCommandDisabledReasons(command, pdf.getId()).length
  }

  const canProtect = computed(() => options.visible() && options.canExport.value
    && canApply('protect', options.studio(), options.pdf(), options.source.value))
  const canRemove = computed(() => options.visible() && options.canExport.value
    && canApply('remove', options.studio(), options.pdf(), options.source.value))

  function current(context: Context): boolean {
    return options.visible() && !context.studio.isDisposed && context.studio === options.studio() && context.pdf === options.pdf()
      && context.user === context.studio.currentUserId && context.revision === options.revision.value
      && context.pdf.can('view') && context.pdf.getRevision() === context.revision
  }

  function allowed(context: Context): boolean {
    return current(context) && context.pdf.can('export')
      && canApply(context.mode, context.studio, context.pdf, context.pdf.getInformation().source)
  }

  function open(mode: PdfProtectionMode): boolean {
    if (request.value) return false
    const studio = options.studio()
    const context = { studio, pdf: options.pdf(), user: studio.currentUserId, revision: options.revision.value, mode }
    if (!allowed(context)) return false
    restore = undefined
    error.value = ''
    request.value = context
    return true
  }

  function close(focus = true): void {
    const context = request.value
    restore = focus && context && current(context) ? options.captureFocus() : undefined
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
    if (!request.value) after?.()
  }

  async function submit(input?: PdfProtectionOptions): Promise<void> {
    const context = request.value
    if (!context || task || !allowed(context) || context.mode === 'protect' && !input) return
    const execution = new AbortController()
    const { signal } = execution
    const base = context.pdf.getName().replace(/\.pdf$/i, '') || 'PDF'
    task = execution
    busy.value = true
    error.value = ''
    try {
      const file = await options.queue.run(() => {
        if (!allowed(context)) throw new DOMException('PDF 保护任务已过期。', 'AbortError')
        if (context.mode === 'protect' && input) {
          return context.pdf.protectPdf({ ...input, signal, fileName: `${base}-受保护.pdf` })
        }
        return context.pdf.removePdfProtection({ signal, fileName: `${base}-已解除保护.pdf` })
      }, signal, false)
      if (task !== execution || !allowed(context)) return
      officeConversionFor(context.studio).downloadFile(file, file.name, 'pdf')
      close()
    } catch (reason) {
      if (task === execution && allowed(context) && !(reason instanceof DOMException && reason.name === 'AbortError')) {
        error.value = reason instanceof Error ? reason.message : '无法生成 PDF 副本。'
      }
    } finally {
      if (task === execution) { task = undefined; busy.value = false }
    }
  }

  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.revision, canProtect, canRemove], () => {
    if (request.value && !allowed(request.value)) close(false)
  })
  onBeforeUnmount(() => close(false))
  return { canProtect, canRemove, request, busy, error, open, close, closed, submit }
}
