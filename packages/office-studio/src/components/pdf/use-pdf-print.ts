import { nextTick, onBeforeUnmount, ref, shallowRef, watch, type Ref } from 'vue'
import type { FPdf } from '../../api/pdf-facade.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfPrintOptions } from '../../features/pdf/pdf-print.ts'
import { pdfPointerElement } from './pdf-pointer-lifetime.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'

export interface PdfPrintDialogRequest {
  readonly pdf: FPdf
  readonly pages: readonly PdfPage[]
  readonly currentPageId: string
  readonly revision: number
}

export function usePdfPrint(
  pdf: () => FPdf, user: () => string, canPrint: Ref<boolean>, revision: Ref<number>, currentPage: Ref<string>,
  queue: PdfRasterQueue, root: Ref<HTMLElement | undefined>, focus: () => void, report: (error: unknown) => void,
) {
  const request = shallowRef<PdfPrintDialogRequest | null>(null)
  const busy = ref(false)
  const error = ref('')
  let controller: AbortController | undefined
  let restoreFocus: (() => void) | undefined

  function captureFocus(owner: FPdf, userId: string, sourceRevision: number): () => void {
    const element = root.value, document = element?.ownerDocument, page = currentPage.value
    const previous = pdfPointerElement(document?.activeElement ?? null)
    const external = previous && previous !== document?.body && previous !== document?.documentElement && !element?.contains(previous)
    return () => {
      if (!element?.isConnected || root.value !== element || !document || document !== element.ownerDocument
        || document.visibilityState === 'hidden' || currentPage.value !== page || owner !== pdf() || userId !== user()
        || sourceRevision !== revision.value || !owner.can('view') || owner.getRevision() !== sourceRevision) return
      const active = document.activeElement
      if (active && active !== previous && active !== document.body && active !== document.documentElement) return
      // A command can be invoked without focus in this workbench. It must not
      // claim the external caller's focus when printing completes.
      if (external) return
      if (previous && element.contains(previous) && !previous.matches(':disabled')) {
        previous.focus({ preventScroll: true })
        if (document.activeElement === previous || document.activeElement !== active) return
      }
      focus()
    }
  }

  function ready(): boolean {
    const owner = pdf()
    return !request.value && !busy.value && canPrint.value && owner.can('print') && owner.getRevision() === revision.value
  }

  function open(): boolean {
    if (!ready()) return false
    const owner = pdf()
    const sourceRevision = owner.getRevision()
    request.value = { pdf: owner, pages: owner.getPages(), currentPageId: currentPage.value, revision: sourceRevision }
    restoreFocus = captureFocus(owner, user(), sourceRevision)
    error.value = ''
    return true
  }

  function cancel(): void {
    const pending = controller
    controller = undefined
    request.value = null
    busy.value = false
    error.value = ''
    pending?.abort()
  }

  function closed(): void {
    if (request.value) return
    const restore = restoreFocus
    restoreFocus = undefined
    restore?.()
  }

  async function start(options: PdfPrintOptions, configured: boolean): Promise<void> {
    const owner = pdf(), ownerUser = user(), sourceRevision = revision.value
    if (busy.value || !canPrint.value || !owner.can('print')) return
    if (configured ? request.value?.pdf !== owner || request.value.revision !== sourceRevision : request.value !== null) return
    const restoreQuickFocus = configured ? undefined : captureFocus(owner, ownerUser, sourceRevision)
    controller?.abort()
    const task = new AbortController()
    const { signal } = task
    controller = task
    busy.value = true
    error.value = ''
    const current = () => controller === task && owner === pdf() && ownerUser === user() && sourceRevision === revision.value
    let printStarted = false
    try {
      printStarted = await queue.run(() => {
        if (!current() || !canPrint.value || !owner.can('print') || owner.getRevision() !== sourceRevision) throw new DOMException('PDF 打印请求已过期。', 'AbortError')
        return owner.print({ ...options, signal })
      }, signal, false)
      if (current() && configured && printStarted) request.value = null
    } catch (reason) {
      if (current() && !(reason instanceof DOMException && reason.name === 'AbortError')) {
        if (configured) error.value = reason instanceof Error ? reason.message : '无法打印 PDF。'
        else report(reason)
      }
    } finally {
      if (current()) {
        busy.value = false
        // Some browsers release the isolated frame asynchronously after print() returns.
        if (!printStarted) controller = undefined
        if (restoreQuickFocus) void nextTick(restoreQuickFocus)
      }
    }
  }

  watch([pdf, user, canPrint, revision], cancel, { flush: 'sync' })
  onBeforeUnmount(() => { restoreFocus = undefined; cancel() })

  return { request, busy, error, ready, open, cancel, closed,
    print: (options: PdfPrintOptions) => { void start(options, true) },
    quickPrint: () => {
      if (!ready()) return false
      void start({ scope: 'all', currentPageId: currentPage.value }, false)
      return true
    },
  }
}
