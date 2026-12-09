import { nextTick, onScopeDispose } from 'vue'
import { bindPdfPointerLifetime, type PdfPointerLifetime } from './pdf-pointer-lifetime.ts'

/** Reveal a selected item only inside its own panel scroller. */
export function revealPdfPanelItem(element: HTMLElement, item: HTMLElement): void {
  const viewport = element.getBoundingClientRect(), bounds = item.getBoundingClientRect()
  const top = viewport.top + element.clientTop, bottom = top + element.clientHeight
  if (![top, bottom, bounds.top, bounds.bottom, element.scrollHeight].every(Number.isFinite)
    || element.clientHeight <= 0 || bounds.top >= top && bounds.bottom <= bottom) return
  const center = element.scrollTop + (bounds.top + bounds.bottom - top - bottom) / 2
  element.scrollTop = Math.max(0, Math.min(element.scrollHeight - element.clientHeight, center))
}

/** A DOM update may mount a remote selection. New input or a retired owner must
 * cancel that deferred reveal without moving focus or scrolling the document. */
export function usePdfPanelReveal(element: () => HTMLElement | undefined) {
  let pending: { lifetime: PdfPointerLifetime; release(): void } | undefined

  function cancel(): void {
    const before = pending
    pending = undefined
    before?.release()
  }

  async function reveal(current: () => boolean, apply: (element: HTMLElement) => void): Promise<void> {
    cancel()
    const host = element()
    if (!host) return
    const document = host.ownerDocument, sourceFocus = document.activeElement
    const lifetime = bindPdfPointerLifetime(host, cancel)
    let released = false
    const release = () => {
      if (released) return
      released = true
      lifetime.release()
      host.removeEventListener('wheel', cancel)
      host.removeEventListener('pointerdown', cancel)
      host.removeEventListener('keydown', cancel)
    }
    if (!lifetime.current()) { release(); return }
    const request = { lifetime, release }
    pending = request
    host.addEventListener('wheel', cancel, { passive: true })
    host.addEventListener('pointerdown', cancel)
    host.addEventListener('keydown', cancel)
    const nativeCurrent = () => {
      const active = document.activeElement
      return pending === request && element() === host && lifetime.current()
        && (!active || active === sourceFocus || active === document.body || active === document.documentElement)
    }
    try {
      await nextTick()
      if (!nativeCurrent()) return
      let accepted = false
      try { accepted = current() } catch { return }
      if (accepted && nativeCurrent()) apply(host)
    } finally {
      release()
      if (pending === request) pending = undefined
    }
  }

  onScopeDispose(cancel)
  return { reveal, cancel }
}
