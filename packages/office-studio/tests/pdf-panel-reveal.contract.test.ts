import { effectScope } from 'vue'
import { describe, expect, it, vi } from 'vitest'
import { pdfNearestEdge, pdfRangeScrollDelta, revealPdfPanelItem, usePdfPanelReveal } from '../src/components/pdf/use-pdf-panel-reveal.ts'
import { pdfPointerFixture } from './helpers/pdf-pointer-fixture.ts'

function fixture() {
  const native = pdfPointerFixture()
  const scope = effectScope()
  let element: HTMLElement | undefined = native.element
  const controller = scope.run(() => usePdfPanelReveal(() => element))!
  const apply = vi.fn(), current = vi.fn(() => true)
  return { native, scope, controller, apply, current, replace: () => { element = pdfPointerFixture().element } }
}

describe('PDF side panel selection reveal', () => {
  it('waits for the selected row to mount and reveals only the latest request', async () => {
    const h = fixture()
    try {
      const stale = vi.fn()
      const first = h.controller.reveal(h.current, stale)
      const second = h.controller.reveal(h.current, h.apply)
      expect(h.apply).not.toHaveBeenCalled()
      await Promise.all([first, second])
      expect(stale).not.toHaveBeenCalled()
      expect(h.apply).toHaveBeenCalledExactlyOnceWith(h.native.element)
    } finally { h.scope.stop() }
  })

  it.each(['owner', 'closed', 'wheel', 'pointer', 'key', 'escape', 'blur', 'hidden', 'detached', 'adopted', 'replaced', 'input', 'scope'] as const)(
    'cancels a deferred reveal after %s', async reason => {
      const h = fixture()
      try {
        const pending = h.controller.reveal(h.current, h.apply)
        if (reason === 'owner') h.current.mockReturnValue(false)
        else if (reason === 'closed') h.current.mockImplementation(() => { throw new Error('Unit closed') })
        else if (reason === 'wheel') h.native.host.dispatchEvent(new Event('wheel'))
        else if (reason === 'pointer') h.native.host.dispatchEvent(new Event('pointerdown'))
        else if (reason === 'key') h.native.host.dispatchEvent(new Event('keydown'))
        else if (reason === 'escape') h.native.escape()
        else if (reason === 'blur') h.native.window.dispatchEvent(new Event('blur'))
        else if (reason === 'hidden') h.native.hide()
        else if (reason === 'detached') h.native.host.isConnected = false
        else if (reason === 'adopted') h.native.host.ownerDocument = pdfPointerFixture().element.ownerDocument
        else if (reason === 'replaced') h.replace()
        else if (reason === 'input') Object.assign(h.native.document, { activeElement: {} })
        else h.scope.stop()
        await pending
        expect(h.apply).not.toHaveBeenCalled()
      } finally { h.scope.stop() }
    },
  )

  it('rechecks cancellation after a current-owner callback reenters', async () => {
    const h = fixture()
    try {
      h.current.mockImplementation(() => { h.controller.cancel(); return true })
      await h.controller.reveal(h.current, h.apply)
      expect(h.apply).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })

  it('releases native listeners after a completed or cancelled reveal', async () => {
    const h = fixture()
    const remove = vi.spyOn(h.native.host, 'removeEventListener')
    try {
      await h.controller.reveal(h.current, h.apply)
      expect(remove.mock.calls.map(([type]) => type)).toEqual(['wheel', 'pointerdown', 'keydown'])
      const pending = h.controller.reveal(h.current, h.apply)
      h.controller.cancel()
      await pending
      expect(h.apply).toHaveBeenCalledOnce()
    } finally { h.scope.stop() }
  })

  it('moves keyboard link focus to the nearest edge without scrolling an enclosing workbench', () => {
    expect(pdfNearestEdge(110, 150, 100, 200)).toBe(0)
    expect(pdfNearestEdge(60, 210, 100, 200)).toBe(0)
    expect(pdfNearestEdge(180, 220, 100, 200)).toBe(20)
    expect(pdfNearestEdge(80, 120, 100, 200)).toBe(-20)
    expect(pdfNearestEdge(80, 195, 100, 200)).toBe(-5)
    expect(pdfNearestEdge(110, 225, 100, 200)).toBe(10)
  })

  it('reveals all match fragments that fit, otherwise reveals the first on the overflowing axis', () => {
    const paper = { left: -100, top: -100, width: 1000, height: 1000 }
    const view = { left: 1, top: 2, width: 200, height: 200 }
    const first = { x: .20, y: .05, width: .05, height: .02 }
    const second = { x: .27, y: .16, width: .06, height: .02 }
    expect(pdfRangeScrollDelta(paper, view, [first, second])).toEqual({ left: 29, top: -52 })
    expect(pdfRangeScrollDelta(paper, view, [first, { ...second, y: .8 }])).toEqual({ left: 29, top: -52 })
    expect(pdfRangeScrollDelta(paper, view, [])).toEqual({ left: 0, top: 0 })
  })

  it('centers an offscreen item in its own scroller without moving a visible item', () => {
    const h = fixture()
    try {
      Object.assign(h.native.host, { clientTop: 1, clientHeight: 100, scrollHeight: 600, scrollTop: 50 })
      const item = { getBoundingClientRect: () => ({ top: 160, bottom: 200 }) } as unknown as HTMLElement
      revealPdfPanelItem(h.native.element, item)
      expect(h.native.host.scrollTop).toBe(159)
      Object.assign(item, { getBoundingClientRect: () => ({ top: 35, bottom: 70 }) })
      revealPdfPanelItem(h.native.element, item)
      expect(h.native.host.scrollTop).toBe(159)
      Object.assign(item, { getBoundingClientRect: () => ({ top: 900, bottom: 980 }) })
      revealPdfPanelItem(h.native.element, item)
      expect(h.native.host.scrollTop).toBe(500)
      Object.assign(item, { getBoundingClientRect: () => ({ top: -900, bottom: -800 }) })
      revealPdfPanelItem(h.native.element, item)
      expect(h.native.host.scrollTop).toBe(0)
      Object.assign(item, { getBoundingClientRect: () => ({ top: NaN, bottom: 90 }) })
      revealPdfPanelItem(h.native.element, item)
      expect(h.native.host.scrollTop).toBe(0)
    } finally { h.scope.stop() }
  })
})
