import { effectScope } from 'vue'
import { describe, expect, it, vi } from 'vitest'
import { usePdfThumbnailPan } from '../src/components/pdf/use-pdf-thumbnail-pan.ts'
import { pdfThumbnailPointerFixture } from './helpers/pdf-thumbnail-pointer-fixture.ts'

function fixture() {
  const native = pdfThumbnailPointerFixture(), scope = effectScope(), state = { current: true }
  const apply = vi.fn().mockReturnValue(true), begin = vi.fn(() => ({ current: () => state.current, apply }))
  const controller = scope.run(() => usePdfThumbnailPan(begin))!
  const region = { x: .2, y: .3, width: .4, height: .5 }
  return { native, scope, state, apply, begin, controller, region }
}

describe('PDF thumbnail pan frame and owner contract', () => {
  it('combines pending moves, keeps the grab offset and applies the actual release once', () => {
    const h = fixture()
    try {
      h.controller.start(h.native.start(), 'paper', h.region)
      h.native.send('pointermove', 58, 100); h.native.send('pointermove', 70, 116)
      expect(h.native.frames.size).toBe(1); expect(h.apply).not.toHaveBeenCalled()
      h.native.frame()
      expect(h.apply).toHaveBeenCalledExactlyOnceWith(.4, .5)
      h.native.send('pointermove', 82, 116)
      h.native.send('pointerup', 94, 116)
      expect(h.apply).toHaveBeenLastCalledWith(.6, .5)
      expect(h.apply).toHaveBeenCalledTimes(2); expect(h.native.frames.size).toBe(0)
      expect(h.native.captures.size).toBe(0)
      h.native.frame(); h.native.send('pointerup', 94, 116)
      expect(h.apply).toHaveBeenCalledTimes(2)
    } finally { h.scope.stop() }
  })

  it('ignores foreign pointers and a press with no movement', () => {
    const h = fixture()
    try {
      h.controller.start(h.native.start(), 'paper', h.region)
      h.native.send('pointermove', 70, 116, 99); h.native.send('pointerup')
      expect(h.apply).not.toHaveBeenCalled(); expect(h.native.captures.size).toBe(0)
    } finally { h.scope.stop() }
  })

  it.each(['NaN', 'outside', 'zero-size', 'bad-region', 'secondary', 'non-primary', 'prevented'] as const)('refuses an invalid %s press before beginning', kind => {
    const h = fixture()
    try {
      if (kind === 'zero-size') h.native.rectangle.width = 0
      h.controller.start(h.native.start(kind === 'NaN' ? NaN : kind === 'outside' ? 5 : 46, 84,
        kind === 'secondary' ? { button: 2 } : kind === 'non-primary' ? { isPrimary: false } : kind === 'prevented' ? { defaultPrevented: true } : {}),
      'paper', kind === 'bad-region' ? { ...h.region, width: 0 } : h.region)
      expect(h.begin).not.toHaveBeenCalled(); expect(h.native.captures.size).toBe(0)
    } finally { h.scope.stop() }
  })

  it.each(['blur', 'pagehide', 'hidden', 'escape', 'scope', 'capture', 'owner', 'detached', 'adopted', 'parent', 'geometry', 'nonfinite', 'refused'] as const)(
    'cancels a pending %s move and permits no late publication', kind => {
      const h = fixture()
      try {
        h.controller.start(h.native.start(), 'paper', h.region)
        h.native.send('pointermove', 70, 116)
        if (kind === 'blur' || kind === 'pagehide') h.native.window.dispatchEvent(new Event(kind))
        else if (kind === 'hidden') h.native.hide()
        else if (kind === 'escape') h.native.escape()
        else if (kind === 'scope') h.scope.stop()
        else if (kind === 'capture') h.native.send('lostpointercapture')
        else if (kind === 'owner') h.state.current = false
        else if (kind === 'detached') h.native.host.isConnected = false
        else if (kind === 'adopted') h.native.host.ownerDocument = new EventTarget() as unknown as Document
        else if (kind === 'parent') h.native.parent.isConnected = false
        else if (kind === 'geometry') h.native.rectangle.left++
        else if (kind === 'nonfinite') h.native.send('pointermove', NaN, 116)
        else h.apply.mockReturnValue(false)
        h.native.frame(); h.native.send('pointerup', 94, 116)
        expect(h.apply).toHaveBeenCalledTimes(kind === 'refused' ? 1 : 0)
        expect(h.native.frames.size).toBe(0); expect(h.native.captures.size).toBe(0)
      } finally { h.scope.stop() }
    })

  it('stops on reentrant owner changes without publishing another sample', () => {
    const h = fixture()
    try {
      h.apply.mockImplementationOnce(() => { h.state.current = false; return true })
      h.controller.start(h.native.start(), 'paper', h.region)
      h.native.send('pointermove', 70, 116); h.native.frame(); h.native.send('pointerup', 94, 116)
      expect(h.apply).toHaveBeenCalledOnce(); expect(h.native.captures.size).toBe(0)
    } finally { h.scope.stop() }
  })
})
