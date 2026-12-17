import { PdfFieldKind } from '../../features/pdf/pdf-kinds.ts'
import { nextTick, onScopeDispose, ref, watch } from 'vue'
import type { PdfFormField } from '../../api/pdf-facade.ts'
import { bindPdfPointerLifetime } from './pdf-pointer-lifetime.ts'

/** The Ant widget owns input; the PDF session owns its commands and focus. */
export function usePdfFormControl(options: {
  host: () => HTMLElement | undefined; field: () => PdfFormField; focusRequest: () => number
  owner: () => unknown; revision: () => number | undefined
  interactionCurrent?: (owner: unknown, revision: number, pageId: string) => boolean
  inputCurrent?: (owner: unknown, pageId: string, widgetId: string) => boolean
  composition: (active: boolean) => void; cancel: () => void; navigate: (direction: -1 | 1) => void; commit: () => void
}) {
  const composing = ref(false)
  let disposed = false
  let native: { host: HTMLElement; document: Document; window: Window | null } | undefined
  watch(options.host, host => {
    native = host && { host, document: host.ownerDocument, window: host.ownerDocument.defaultView }
  }, { immediate: true, flush: 'sync' })
  watch(options.owner, () => { composing.value = false }, { flush: 'sync' })

  function current(checkRevision = false): boolean {
    const source = native, field = options.field(), revision = options.revision(), owner = options.owner()
    const nativeCurrent = () => !disposed && !!source && native === source && options.host() === source.host && source.host.isConnected
      && source.host.ownerDocument === source.document && source.document.defaultView === source.window
      && source.document.visibilityState !== 'hidden' && !options.field().readOnly
      && options.field().id === field.id && options.field().pageId === field.pageId && options.owner() === owner && options.revision() === revision
    if (!nativeCurrent() || field.readOnly) return false
    try {
      // Conflicting field values keep the last IME/input event in the draft;
      // only focus and commits require the exact accepted content revision.
      const accepted = !checkRevision && options.inputCurrent
        ? options.inputCurrent(owner, field.pageId, field.id)
        : revision === undefined || options.interactionCurrent?.(owner, revision, field.pageId) !== false
      return accepted && nativeCurrent()
    } catch { return false }
  }

  watch([() => options.field().id, options.focusRequest, () => options.field().readOnly, options.owner, options.host],
    (_value, _previous, onCleanup) => {
      const host = options.host()
      if (!host || composing.value || !current(true)) return
      const { id, pageId } = options.field(), owner = options.owner(), revision = options.revision(), request = options.focusRequest()
      const document = host.ownerDocument, focus = document.activeElement
      let pending = true, released = false
      const cancel = () => { pending = false }
      const lifetime = bindPdfPointerLifetime(host, cancel)
      const release = () => {
        if (released) return
        released = true
        pending = false
        lifetime.release()
        host.removeEventListener('wheel', cancel)
        host.removeEventListener('pointerdown', cancel)
        host.removeEventListener('keydown', cancel)
      }
      host.addEventListener('wheel', cancel, { passive: true })
      host.addEventListener('pointerdown', cancel)
      host.addEventListener('keydown', cancel)
      onCleanup(release)
      void nextTick(() => {
        try {
          if (!current(true) || !pending || !lifetime.current() || options.host() !== host || composing.value
            || options.field().id !== id || options.field().pageId !== pageId || options.field().readOnly
            || options.owner() !== owner || options.revision() !== revision || options.focusRequest() !== request) return
          const active = document.activeElement
          if (active && active !== focus && active !== document.body && active !== document.documentElement) return
          host.querySelector<HTMLElement>('input:not([disabled]),textarea:not([disabled]),[tabindex="0"]:not([aria-disabled="true"])')?.focus({ preventScroll: true })
        } finally { release() }
      })
    }, { immediate: true, flush: 'post' })

  function composition(value: boolean): void {
    if (!current()) return
    composing.value = value
    options.composition(value)
  }

  function keydown(event: KeyboardEvent): void {
    if (event.defaultPrevented || event.ctrlKey || event.metaKey || event.altKey || !current()) return
    if (event.isComposing || event.keyCode === 229 || composing.value) {
      if (event.key === 'Tab') event.preventDefault()
      return
    }
    const field = options.field()
    if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); options.cancel() }
    else if (event.key === 'Tab') { event.preventDefault(); event.stopPropagation(); options.navigate(event.shiftKey ? -1 : 1) }
    else if (event.key === 'Enter' && field.kind === PdfFieldKind.TEXT && !field.multiline) {
      event.preventDefault(); event.stopPropagation(); options.commit()
    }
  }

  onScopeDispose(() => { disposed = true; native = undefined })
  return { current, composition, keydown }
}
