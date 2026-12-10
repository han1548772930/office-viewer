import { nextTick, onScopeDispose, watch } from 'vue'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { bindPdfPointerLifetime, type PdfPointerLifetime } from './pdf-pointer-lifetime.ts'

export interface PdfThumbnailNavigationContext {
  owner: unknown
  revision: number
  pages: readonly PdfPage[]
  currentId: string
}

/** Keep navigation in the page command and focus only its accepted, mounted row. */
export function usePdfThumbnailNavigation(options: {
  context: () => PdfThumbnailNavigationContext
  element: () => HTMLElement | undefined
  revision: () => number
  disabled: (id: string) => boolean
  revealActive: () => void
  navigate: (id: string) => boolean
}) {
  let pending: { lifetime: PdfPointerLifetime } | undefined

  function cancel(): void {
    const before = pending
    pending = undefined
    before?.lifetime.release()
  }

  function revision(): number | undefined {
    try { return options.revision() } catch { return undefined }
  }

  async function key(event: KeyboardEvent, index: number): Promise<void> {
    if (event.defaultPrevented || event.isComposing || event.keyCode === 229 || event.altKey || event.ctrlKey || event.metaKey) return
    const step = event.key === 'ArrowUp' ? -1 : event.key === 'ArrowDown' ? 1 : 0
    if (!step && event.key !== 'Home' && event.key !== 'End') return
    event.preventDefault()
    cancel()
    const context = options.context(), element = options.element()
    const target = context.pages[event.key === 'Home' ? 0 : event.key === 'End' ? context.pages.length - 1 : index + step]
    if (!element || !target || context.revision !== revision() || options.disabled(target.id)) return
    const document = element.ownerDocument, sourceFocus = document.activeElement
    const request = { lifetime: bindPdfPointerLifetime(element, cancel) }
    if (!request.lifetime.current()) { request.lifetime.release(); return }
    pending = request
    try {
      if (!options.navigate(target.id)) return
      // A successful jump can first commit the active content draft. Capture
      // that accepted revision, rather than rejecting the jump's own commit.
      const acceptedRevision = revision()
      if (acceptedRevision === undefined) return
      const stillAccepted = () => {
        const next = options.context(), active = document.activeElement
        return pending === request && next.owner === context.owner && next.revision === acceptedRevision
          && next.currentId === target.id && options.element() === element && request.lifetime.current()
          && (!active || active === sourceFocus || active === document.body || active === document.documentElement)
          && revision() === acceptedRevision && !options.disabled(target.id)
      }
      await nextTick()
      if (!stillAccepted()) return
      // With an independent sidebar scroll the active row can be unmounted.
      // A jump to that same page doesn't trigger the current-page watcher.
      if (context.currentId === target.id) {
        options.revealActive()
        await nextTick()
        if (!stillAccepted()) return
      }
      element.querySelector<HTMLElement>('[aria-current="page"]')?.focus({ preventScroll: true })
    } finally {
      request.lifetime.release()
      if (pending === request) pending = undefined
    }
  }

  watch(() => options.context().owner, cancel, { flush: 'sync' })
  onScopeDispose(cancel)
  return { key, cancel }
}
