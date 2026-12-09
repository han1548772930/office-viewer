import { vi } from 'vitest'

export function pdfPointerFixture(size = () => ({ width: 400, height: 500 })) {
  const captures = new Set<number>()
  const document = Object.assign(new EventTarget(), { visibilityState: 'visible', defaultView: undefined as unknown as Window })
  class Host extends EventTarget {
    ownerDocument = document as unknown as Document
    isConnected = true
    scrollLeft = 30
    scrollTop = 50
    setPointerCapture = vi.fn((id: number) => { captures.add(id) })
    hasPointerCapture = (id: number) => captures.has(id)
    releasePointerCapture = vi.fn((id: number) => { captures.delete(id) })
    scrollTo = vi.fn(({ left, top }: ScrollToOptions) => {
      if (left !== undefined) this.scrollLeft = left
      if (top !== undefined) this.scrollTop = top
    })
    getBoundingClientRect = () => ({ left: 10, top: 20, ...size() })
  }
  const window = Object.assign(new EventTarget(), { HTMLElement: Host })
  document.defaultView = window as unknown as Window
  const host = new Host(), element = host as unknown as HTMLElement
  const event = (x: number, y: number, id = 7) => ({
    currentTarget: element, pointerId: id, pointerType: 'mouse', isPrimary: true, button: 0, shiftKey: false,
    clientX: 10 + x * size().width, clientY: 20 + y * size().height, defaultPrevented: false,
    preventDefault: vi.fn(),
  }) as unknown as PointerEvent
  const escape = (composing = false) => {
    const key = Object.assign(new Event('keydown'), { key: 'Escape', isComposing: composing })
    document.dispatchEvent(key)
  }
  const hide = () => { document.visibilityState = 'hidden'; document.dispatchEvent(new Event('visibilitychange')) }
  return { host, element, document, window, event, escape, hide, captures }
}
