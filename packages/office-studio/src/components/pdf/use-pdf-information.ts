import { onBeforeUnmount, ref, shallowRef, watch, type Ref } from 'vue'
import { PDF_COMMANDS, type FPdf, type PdfMetadataPatch } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'

interface Owner { pdf: FPdf; studio: OfficeStudio; user: string; revision: number }

export function usePdfInformation(options: {
  pdf: () => FPdf; studio: () => OfficeStudio; revision: Ref<number>; editable: Ref<boolean>
  visible: () => boolean; queue: PdfRasterQueue; captureFocus: () => () => void
}) {
  const open = ref(false), busy = ref(false), error = ref('')
  const information = shallowRef<ReturnType<FPdf['getInformation']>>()
  let owner: Owner | undefined, restore: (() => void) | undefined, task: AbortController | undefined

  function capture(): Owner {
    const studio = options.studio()
    return { studio, pdf: options.pdf(), user: studio.currentUserId, revision: options.revision.value }
  }

  function sameView(context: Owner): boolean {
    return options.visible() && !context.studio.isDisposed && context.pdf === options.pdf() && context.studio === options.studio()
      && context.user === context.studio.currentUserId && context.pdf.can('view')
  }

  function canEdit(context: Owner): boolean {
    return options.editable.value && sameView(context) && context.pdf.can('edit')
      && !context.studio.getCommandDisabledReasons(PDF_COMMANDS.updateMetadata, context.pdf.getId()).length
  }

  function current(context: Owner): boolean {
    return canEdit(context) && context.revision === options.revision.value && context.pdf.getRevision() === context.revision
  }

  function cancelTask(): void {
    const prior = task
    task = undefined
    busy.value = false
    prior?.abort()
  }

  function show(): boolean {
    const context = capture()
    if (open.value || !sameView(context)) return false
    owner = context
    information.value = context.pdf.getInformation()
    restore = undefined
    error.value = ''
    open.value = true
    return true
  }

  function close(shouldRestore = true): void {
    const context = owner
    restore = shouldRestore && context && sameView(context) ? options.captureFocus() : undefined
    cancelTask()
    error.value = ''
    open.value = false
    information.value = undefined
    owner = undefined
  }

  function closed(): void {
    const after = restore
    restore = undefined
    if (!open.value) after?.()
  }

  function refresh(): void {
    const context = owner
    if (!context) return
    if (!sameView(context)) { close(false); return }
    owner = capture()
    information.value = context.pdf.getInformation()
    error.value = ''
  }

  async function submit(patch: PdfMetadataPatch): Promise<void> {
    const context = owner
    if (!context || !open.value || task || !current(context)) return
    const execution = new AbortController(), { signal } = execution
    task = execution
    busy.value = true
    error.value = ''
    try {
      const changed = await options.queue.run(() => {
        if (!current(context)) throw new DOMException('PDF 属性状态已变化。', 'AbortError')
        return context.pdf.updateMetadata(patch, { signal })
      }, signal, false)
      if (task === execution && canEdit(context)) {
        if (changed) refresh()
        else if (current(context)) error.value = '文档属性未更改。'
      }
    } catch (reason) {
      if (task === execution && current(context) && !(reason instanceof DOMException && reason.name === 'AbortError')) {
        error.value = reason instanceof Error ? reason.message : '无法修改 PDF 属性。'
      }
    } finally {
      if (task === execution) {
        task = undefined
        busy.value = false
        if (owner && owner.revision !== options.revision.value) refresh()
      }
    }
  }

  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.revision, options.editable, options.visible], () => {
    const context = owner
    if (!context) return
    if (!sameView(context)) { close(false); return }
    if (task && !canEdit(context)) { cancelTask(); refresh(); return }
    if (!task && context.revision !== options.revision.value) refresh()
  })
  onBeforeUnmount(() => close(false))
  return { open, busy, error, information, show, close, closed, submit }
}
