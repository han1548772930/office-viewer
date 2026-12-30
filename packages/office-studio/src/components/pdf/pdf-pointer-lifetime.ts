export interface PdfPointerLifetime {
  current(): boolean
  release(): void
}

export function pdfPointerElement(target: EventTarget | null): HTMLElement | undefined {
  if (!target || !('ownerDocument' in target)) return
  const element = target as HTMLElement
  const constructor = (element.ownerDocument.defaultView as (Window & typeof globalThis) | null)?.HTMLElement
  return constructor && element instanceof constructor ? element : undefined
}

/** Native input belongs to the connected element and the Window that received it. */
export function bindPdfPointerLifetime(element: HTMLElement, cancel: () => void, pointerId?: number): PdfPointerLifetime {
  const document = element.ownerDocument, window = document.defaultView
  let released = false
  const release = () => {
    if (released) return
    released = true
    window?.removeEventListener('blur', expire)
    window?.removeEventListener('pagehide', expire)
    document.removeEventListener('visibilitychange', visibility)
    document.removeEventListener('keydown', escape, true)
    document.removeEventListener('pointerup', finish)
    document.removeEventListener('pointercancel', finish, true)
  }
  const expire = () => { release(); cancel() }
  const visibility = () => { if (document.visibilityState === 'hidden') expire() }
  const escape = (event: KeyboardEvent) => {
    if (event.key === 'Escape' && !event.isComposing && event.keyCode !== 229) {
      event.preventDefault?.()
      event.stopPropagation?.()
      expire()
    }
  }
  // A parent hand/pan controller can take capture from a non-capturing click.
  // Bubble runs after the normal target's final commit and listener release.
  const finish = (event: PointerEvent) => { if (pointerId === event.pointerId) expire() }
  window?.addEventListener('blur', expire)
  window?.addEventListener('pagehide', expire)
  document.addEventListener('visibilitychange', visibility)
  document.addEventListener('keydown', escape, true)
  if (pointerId !== undefined) {
    document.addEventListener('pointerup', finish)
    document.addEventListener('pointercancel', finish, true)
  }
  return {
    current: () => !released && element.isConnected && element.ownerDocument === document
      && document.defaultView === window && document.visibilityState !== 'hidden',
    release,
  }
}

export function capturePdfPointer(element: HTMLElement, id: number): boolean {
  try { element.setPointerCapture(id); return element.hasPointerCapture(id) } catch { return false }
}

export function releasePdfPointer(element: HTMLElement, id: number): void {
  // A pointer can end or its host can detach before the cancellation callback runs.
  try { if (element.hasPointerCapture(id)) element.releasePointerCapture(id) } catch { /* Capture already ended. */ }
}
