import { vi } from 'vitest'
import { pdfPointerFixture } from './pdf-pointer-fixture.ts'

export function pdfThumbnailPointerFixture() {
  const native = pdfPointerFixture(), frames = new Map<number, FrameRequestCallback>()
  let serial = 0
  const rectangle = { left: 10, top: 20, width: 120, height: 160 }
  const parent = { isConnected: true, ownerDocument: native.document, getBoundingClientRect: () => ({ ...rectangle }) }
  Object.assign(native.host, { parentElement: parent, getClientRects: () => [{ ...rectangle }] })
  Object.assign(native.window, { AbortController,
    requestAnimationFrame: vi.fn((callback: FrameRequestCallback) => { const id = ++serial; frames.set(id, callback); return id }),
    cancelAnimationFrame: vi.fn((id: number) => { frames.delete(id) }),
  })
  const start = (x = 46, y = 84, extra: Partial<PointerEvent> = {}) => ({
    currentTarget: native.element, pointerId: 7, isPrimary: true, button: 0, defaultPrevented: false,
    clientX: x, clientY: y, preventDefault: vi.fn(), stopPropagation: vi.fn(), ...extra,
  }) as unknown as PointerEvent
  const send = (type: string, x = 46, y = 84, pointerId = 7) => {
    const event = Object.assign(new Event(type, { bubbles: true, cancelable: true }), { clientX: x, clientY: y, pointerId })
    native.host.dispatchEvent(event)
    return event
  }
  const frame = () => { const next = [...frames.values()]; frames.clear(); next.forEach(callback => callback(0)) }
  return { ...native, parent, rectangle, frames, start, send, frame }
}
