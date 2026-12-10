import { effectScope, shallowRef } from 'vue'
import { describe, expect, it, vi } from 'vitest'
import { usePdfThumbnailNavigation, type PdfThumbnailNavigationContext } from '../src/components/pdf/use-pdf-thumbnail-navigation.ts'
import { pdfPointerFixture } from './helpers/pdf-pointer-fixture.ts'

function fixture() {
  const native = pdfPointerFixture()
  const focus = vi.fn(), revealActive = vi.fn()
  Object.assign(native.host, { querySelector: () => ({ focus }) })
  const context = shallowRef<PdfThumbnailNavigationContext>({ owner: {}, revision: 4, currentId: '0',
    pages: Array.from({ length: 24 }, (_, index) => ({ id: String(index), width: 400, height: 500, rotation: 0, sourceIndex: index })) })
  const allowed = shallowRef(true), actual = shallowRef<number | undefined>(4)
  const navigate = vi.fn((id: string) => { context.value = { ...context.value, currentId: id }; return true })
  const scope = effectScope()
  const controller = scope.run(() => usePdfThumbnailNavigation({
    context: () => context.value, element: () => native.element,
    revision: () => { if (actual.value === undefined) throw new Error('Unit closed'); return actual.value },
    disabled: () => !allowed.value, revealActive, navigate,
  }))!
  const key = (name: string, init: Partial<KeyboardEvent> = {}) => ({ key: name, preventDefault: vi.fn(), ...init }) as unknown as KeyboardEvent
  return { native, context, allowed, actual, navigate, revealActive, focus, scope, controller, key }
}

describe('PDF thumbnail keyboard navigation and accepted focus', () => {
  it('navigates virtual remote rows and focuses only after their page command accepts', async () => {
    const h = fixture()
    try {
      await h.controller.key(h.key('End'), 0)
      expect(h.navigate).toHaveBeenLastCalledWith('23')
      expect(h.focus).toHaveBeenCalledExactlyOnceWith({ preventScroll: true })
      await h.controller.key(h.key('Home'), 23)
      expect(h.navigate).toHaveBeenLastCalledWith('0')
      await h.controller.key(h.key('ArrowDown'), 0)
      expect(h.navigate).toHaveBeenLastCalledWith('1')
      await h.controller.key(h.key('ArrowUp'), 1)
      expect(h.navigate).toHaveBeenLastCalledWith('0')
    } finally { h.scope.stop() }
  })

  it('accepts the jump command own committed content revision before restoring focus', async () => {
    const h = fixture()
    try {
      h.navigate.mockImplementationOnce(id => {
        h.actual.value = 5
        h.context.value = { ...h.context.value, revision: 5, currentId: id }
        return true
      })
      await h.controller.key(h.key('ArrowDown'), 0)
      expect(h.focus).toHaveBeenCalledOnce()
    } finally { h.scope.stop() }
  })

  it('remounts a virtualized current page after accepting a same-page jump', async () => {
    const h = fixture()
    try {
      let mounted = false
      Object.assign(h.native.host, { querySelector: () => mounted ? { focus: h.focus } : null })
      h.revealActive.mockImplementation(() => { mounted = true })
      await h.controller.key(h.key('Home'), 12)
      expect(h.revealActive).toHaveBeenCalledOnce()
      expect(h.focus).toHaveBeenCalledOnce()
    } finally { h.scope.stop() }
  })

  it('rechecks the revision between revealing a virtual row and focusing it', async () => {
    const h = fixture()
    try {
      h.revealActive.mockImplementation(() => { h.actual.value = 5 })
      await h.controller.key(h.key('Home'), 12)
      expect(h.revealActive).toHaveBeenCalledOnce()
      expect(h.focus).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })

  it('keeps focus on command refusal even when Home points at the already active page', async () => {
    const h = fixture()
    try {
      h.navigate.mockReturnValue(false)
      await h.controller.key(h.key('Home'), 0)
      await h.controller.key(h.key('ArrowDown'), 0)
      expect(h.focus).not.toHaveBeenCalled()
      expect(h.context.value.currentId).toBe('0')
      expect(h.revealActive).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })

  it.each(['owner', 'revision', 'model-revision', 'closed', 'locked', 'blur', 'hidden', 'escape', 'detached', 'adopted', 'new-input', 'scope'] as const)(
    'refuses a late focus after %s', async reason => {
      const h = fixture()
      try {
        const pending = h.controller.key(h.key('End'), 0)
        if (reason === 'owner') h.context.value = { ...h.context.value, owner: {} }
        else if (reason === 'revision') h.context.value = { ...h.context.value, revision: 5 }
        else if (reason === 'model-revision') h.actual.value = 5
        else if (reason === 'closed') h.actual.value = undefined
        else if (reason === 'locked') h.allowed.value = false
        else if (reason === 'blur') h.native.window.dispatchEvent(new Event('blur'))
        else if (reason === 'hidden') h.native.hide()
        else if (reason === 'escape') h.native.escape()
        else if (reason === 'detached') h.native.host.isConnected = false
        else if (reason === 'adopted') h.native.host.ownerDocument = pdfPointerFixture().element.ownerDocument
        else if (reason === 'new-input') Object.assign(h.native.document, { activeElement: {} })
        else h.scope.stop()
        await pending
        expect(h.focus).not.toHaveBeenCalled()
      } finally { h.scope.stop() }
    },
  )

  it('ignores IME, consumed or modified keys and rejects stale models before issuing a command', async () => {
    const h = fixture()
    try {
      for (const init of [{ isComposing: true }, { keyCode: 229 }, { defaultPrevented: true }, { ctrlKey: true }, { metaKey: true }, { altKey: true }]) {
        const event = h.key('ArrowDown', init)
        await h.controller.key(event, 0)
        expect(event.preventDefault).not.toHaveBeenCalled()
      }
      h.actual.value = undefined
      await h.controller.key(h.key('End'), 0)
      h.actual.value = 5
      await h.controller.key(h.key('ArrowDown'), 0)
      expect(h.navigate).not.toHaveBeenCalled()
      expect(h.focus).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })

  it('lets a newer accepted navigation retire an older queued focus', async () => {
    const h = fixture()
    try {
      const first = h.controller.key(h.key('End'), 0)
      const second = h.controller.key(h.key('Home'), 23)
      await Promise.all([first, second])
      expect(h.focus).toHaveBeenCalledOnce()
      expect(h.context.value.currentId).toBe('0')
    } finally { h.scope.stop() }
  })
})
