import { effectScope } from 'vue'
import { describe, expect, it, vi } from 'vitest'
import { usePdfThumbnailResize } from '../src/components/pdf/use-pdf-thumbnail-resize.ts'
import { pdfThumbnailPointerFixture } from './helpers/pdf-thumbnail-pointer-fixture.ts'

function fixture() {
  const native = pdfThumbnailPointerFixture(), scope = effectScope(), state = { current: true }
  const apply = vi.fn().mockReturnValue(true), preview = vi.fn()
  const geometry = { page: { width: 900, height: 1200 }, viewport: { width: 450, height: 600 }, start: 200 }
  const begin = vi.fn(() => ({ ...geometry, current: () => state.current, apply, preview }))
  const controller = scope.run(() => usePdfThumbnailResize(begin))!
  const region = { x: .2, y: .3, width: .5, height: .5 }
  return { native, scope, state, apply, preview, geometry, begin, controller, region }
}

describe('PDF thumbnail resize final geometry and lifetime contract', () => {
  it('combines moves and applies the final release with no delayed duplicate', () => {
    const h = fixture()
    try {
      h.controller.start(h.native.start(94, 148), 'paper', h.region)
      h.native.send('pointermove', 100, 150); h.native.send('pointermove', 106, 164)
      expect(h.native.frames.size).toBe(1); expect(h.apply).not.toHaveBeenCalled()
      h.native.frame()
      expect(h.apply).toHaveBeenCalledExactlyOnceWith(200 / 1.2)
      h.native.send('pointermove', 118, 170); h.native.send('pointerup', 124, 188)
      expect(h.apply).toHaveBeenLastCalledWith(200 / 1.5)
      expect(h.controller.preview.value).toBeUndefined()
      expect(h.preview.mock.calls.map(call => call[0])).toEqual([true, false])
      h.native.frame(); expect(h.apply).toHaveBeenCalledTimes(2)
      expect(h.native.captures.size).toBe(0)
    } finally { h.scope.stop() }
  })

  it('ends a zero-movement press without a zoom command', () => {
    const h = fixture()
    try {
      h.controller.start(h.native.start(), 'paper', h.region); h.native.send('pointerup')
      expect(h.apply).not.toHaveBeenCalled(); expect(h.preview.mock.calls.map(call => call[0])).toEqual([true, false])
    } finally { h.scope.stop() }
  })

  it.each(['pointer', 'region', 'rect', 'page', 'viewport', 'start'] as const)('rejects invalid %s geometry without beginning a preview', kind => {
    const h = fixture()
    try {
      if (kind === 'rect') h.native.rectangle.width = 0
      if (kind === 'page') h.geometry.page.width = 0
      if (kind === 'viewport') h.geometry.viewport.height = NaN
      if (kind === 'start') h.geometry.start = 0
      h.controller.start(h.native.start(kind === 'pointer' ? NaN : 46), 'paper', kind === 'region' ? { ...h.region, width: 0 } : h.region)
      expect(h.preview).not.toHaveBeenCalled(); expect(h.apply).not.toHaveBeenCalled()
      expect(h.native.captures.size).toBe(0)
    } finally { h.scope.stop() }
  })

  it.each(['blur', 'pagehide', 'hidden', 'escape', 'scope', 'owner', 'geometry', 'nonfinite', 'refused'] as const)(
    'clears an invalid %s preview and pending zoom', kind => {
      const h = fixture()
      try {
        h.controller.start(h.native.start(), 'paper', h.region); h.native.send('pointermove', 70, 116)
        if (kind === 'blur' || kind === 'pagehide') h.native.window.dispatchEvent(new Event(kind))
        else if (kind === 'hidden') h.native.hide()
        else if (kind === 'escape') h.native.escape()
        else if (kind === 'scope') h.scope.stop()
        else if (kind === 'owner') h.state.current = false
        else if (kind === 'geometry') h.native.rectangle.height = 0
        else if (kind === 'nonfinite') h.native.send('pointermove', NaN, 116)
        else h.apply.mockReturnValue(false)
        h.native.frame(); h.native.send('pointerup', 94, 116)
        expect(h.apply).toHaveBeenCalledTimes(kind === 'refused' ? 1 : 0)
        expect(h.preview.mock.calls.map(call => call[0])).toEqual([true, false])
        expect(h.controller.preview.value).toBeUndefined(); expect(h.native.frames.size).toBe(0)
        expect(h.native.captures.size).toBe(0)
      } finally { h.scope.stop() }
    })
})
