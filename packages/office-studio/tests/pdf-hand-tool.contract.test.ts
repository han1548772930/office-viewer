import { effectScope, ref, shallowRef } from 'vue'
import { describe, expect, it } from 'vitest'
import { usePdfHandTool } from '../src/components/pdf/use-pdf-hand-tool.ts'
import { pdfPointerFixture } from './helpers/pdf-pointer-fixture.ts'

function fixture() {
  const native = pdfPointerFixture(), enabled = ref(true), page = shallowRef({ id: 'page' }), owner = shallowRef({ user: 'author' })
  const scope = effectScope()
  const hand = scope.run(() => usePdfHandTool(() => enabled.value, () => page.value, () => owner.value))!
  return { native, enabled, page, owner, scope, hand }
}

describe('PDF Hand tool owner and native cancellation', () => {
  it('waits for movement slop, pans from the original scroll, and ignores another pointer', () => {
    const h = fixture()
    try {
      h.hand.down(h.native.event(.5, .5))
      h.hand.move(h.native.event(.505, .505))
      expect(h.native.host.scrollTo).not.toHaveBeenCalled()
      h.hand.move(h.native.event(.7, .7, 8))
      expect(h.hand.grabbing.value).toBe(false)
      h.hand.move(h.native.event(.4, .3))
      expect(h.hand.grabbing.value).toBe(true)
      expect(h.native.host.scrollTo).toHaveBeenLastCalledWith({ left: 70, top: 150 })
      h.hand.end(h.native.event(.4, .3, 8))
      expect(h.hand.grabbing.value).toBe(true)
      h.hand.end(h.native.event(.4, .3))
      expect(h.hand.grabbing.value).toBe(false)
      expect(h.native.captures.size).toBe(0)
    } finally { h.scope.stop() }
  })

  it.each(['enabled', 'page', 'owner', 'blur', 'hidden', 'escape', 'detached', 'adopted', 'capture-failed', 'scope'] as const)(
    'does not resume panning after %s invalidates the press', reason => {
      const h = fixture()
      try {
        if (reason === 'capture-failed') h.native.host.setPointerCapture.mockImplementationOnce(() => { throw new Error('Pointer ended') })
        h.hand.down(h.native.event(.5, .5))
        h.hand.move(h.native.event(.4, .4))
        if (reason === 'enabled') h.enabled.value = false
        else if (reason === 'page') h.page.value = { id: 'second' }
        else if (reason === 'owner') h.owner.value = { user: 'other' }
        else if (reason === 'blur') h.native.window.dispatchEvent(new Event('blur'))
        else if (reason === 'hidden') h.native.hide()
        else if (reason === 'escape') h.native.escape()
        else if (reason === 'detached') h.native.host.isConnected = false
        else if (reason === 'adopted') h.native.host.ownerDocument = pdfPointerFixture().element.ownerDocument
        else if (reason === 'scope') h.scope.stop()
        const calls = h.native.host.scrollTo.mock.calls.length
        h.hand.move(h.native.event(.2, .2))
        expect(h.native.host.scrollTo).toHaveBeenCalledTimes(calls)
        expect(h.hand.grabbing.value).toBe(false)
        expect(h.native.captures.size).toBe(0)
      } finally { h.scope.stop() }
    },
  )
})
