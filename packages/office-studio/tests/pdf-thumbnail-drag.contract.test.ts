import { effectScope, shallowRef } from 'vue'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { pdfThumbnailDropAt, pdfThumbnailEdgeDelta, pdfThumbnailFinalIndex } from '../src/features/pdf/pdf-thumbnail-drag.ts'
import { usePdfThumbnailDrag, type PdfThumbnailDragContext } from '../src/components/pdf/use-pdf-thumbnail-drag.ts'
import { pdfPointerFixture } from './helpers/pdf-pointer-fixture.ts'

function fixture() {
  const native = pdfPointerFixture(() => ({ width: 180, height: 420 }))
  Object.assign(native.host, { offsetWidth: 180, offsetHeight: 420, clientWidth: 180, clientHeight: 420,
    clientLeft: 0, clientTop: 0, scrollHeight: 2520, scrollTop: 0 })
  const element = native.host as unknown as HTMLElement
  const frames = new Map<number, FrameRequestCallback>()
  let frame = 0
  Object.assign(native.window, {
    requestAnimationFrame: (callback: FrameRequestCallback) => { frames.set(++frame, callback); return frame },
    cancelAnimationFrame: (id: number) => frames.delete(id),
  })
  const context = shallowRef<PdfThumbnailDragContext>({ owner: {}, revision: 7, enabled: true,
    pages: Array.from({ length: 12 }, (_, index) => ({ id: String(index), width: 400, height: 500, rotation: 0, sourceIndex: index })) })
  const allowed = shallowRef(true), current = shallowRef(true)
  const moved = vi.fn(), group = vi.fn(), scrolled = vi.fn(), scope = effectScope()
  const drag = scope.run(() => usePdfThumbnailDrag({ context: () => context.value, valid: () => current.value,
    element: () => element, rowHeight: 210, canMove: () => allowed.value, scrolled, moveGroup: group, move: moved }))!
  const data = new Map<string, string>()
  const transfer = { effectAllowed: '', dropEffect: '', setData: (type: string, id: string) => data.set(type, id), getData: (type: string) => data.get(type) ?? '' }
  const event = (offset: number) => ({ clientX: 100, clientY: 20 + offset, dataTransfer: transfer, preventDefault: vi.fn() }) as unknown as DragEvent
  const flush = (time = 0) => { const pending = [...frames.values()]; frames.clear(); for (const callback of pending) callback(time) }
  return { native, element, context, allowed, current, moved, group, scrolled, scope, drag, event, frames, flush }
}

afterEach(() => vi.restoreAllMocks())

describe('PDF thumbnail drag geometry', () => {
  it('shares row halves between the marker and final source-removal index', () => {
    expect(pdfThumbnailDropAt(12, 210, 630, 210)).toEqual({ index: 4, after: false })
    expect(pdfThumbnailDropAt(12, 210, 630, 315)).toEqual({ index: 4, after: true })
    expect(pdfThumbnailFinalIndex(0, { index: 4, after: true })).toBe(4)
    expect(pdfThumbnailFinalIndex(6, { index: 4, after: false })).toBe(4)
    expect(pdfThumbnailDropAt(12, 210, 2500, 500)).toEqual({ index: 11, after: true })
    expect(pdfThumbnailDropAt(0, 210, 0, 0)).toBeUndefined()
    expect(pdfThumbnailDropAt(12, 210, 0, NaN)).toBeUndefined()
  })

  it('uses bounded symmetric edge distance and stops outside the sidebar', () => {
    expect(pdfThumbnailEdgeDelta(5, 420)).toBe(-10)
    expect(pdfThumbnailEdgeDelta(415, 420)).toBe(10)
    expect(pdfThumbnailEdgeDelta(210, 420)).toBe(0)
    expect(pdfThumbnailEdgeDelta(-1, 420)).toBe(0)
    expect(pdfThumbnailEdgeDelta(421, 420)).toBe(0)
    expect(pdfThumbnailEdgeDelta(Infinity, 420)).toBe(0)
  })
})

describe('PDF virtual thumbnail drag ownership', () => {
  it('scrolls successive virtual rows without moving the active document until one final drop', () => {
    const h = fixture()
    try {
      h.drag.start(h.event(100), '0'); h.drag.over(h.event(415))
      h.flush(0); h.flush(1000 / 60)
      expect(h.element.scrollTop).toBe(20)
      expect(h.scrolled).toHaveBeenCalledTimes(2)
      expect(h.moved).not.toHaveBeenCalled()
      h.element.scrollTop = 840
      h.drag.finish(h.event(415))
      expect(h.moved).toHaveBeenCalledExactlyOnceWith('0', 5)
      expect(h.drag.dragId.value).toBe('')
      expect(h.drag.drop.value).toBeUndefined()
      expect(h.frames.size).toBe(0)
      h.drag.finish(h.event(415))
      expect(h.moved).toHaveBeenCalledOnce()
    } finally { h.scope.stop() }
  })

  it('drops disjoint pages in document order, ignores the selection itself and rejects a changed selection', () => {
    const h = fixture()
    try {
      h.context.value = { ...h.context.value, selection: new Set(['2', '0']) }
      h.drag.start(h.event(80), '0'); h.drag.over(h.event(90))
      expect(h.drag.drop.value).toBeUndefined()
      h.element.scrollTop = 630; h.drag.finish(h.event(160))
      expect(h.group).toHaveBeenCalledExactlyOnceWith(['1', '3', '0', '2', '4', '5', '6', '7', '8', '9', '10', '11'])
      h.drag.start(h.event(80), '0')
      h.context.value = { ...h.context.value, selection: new Set(['0']) }
      h.drag.finish(h.event(160))
      expect(h.group).toHaveBeenCalledOnce()
      expect(h.moved).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })

  it('maps CSS-scaled hosts back to their scroll-space rows', () => {
    const h = fixture()
    try {
      h.native.host.getBoundingClientRect = () => ({ left: 10, top: 20, width: 360, height: 840 })
      h.drag.start(h.event(100), '0')
      h.drag.finish(h.event(700))
      expect(h.moved).toHaveBeenCalledExactlyOnceWith('0', 1)
    } finally { h.scope.stop() }
  })

  it.each(['owner', 'revision', 'pages', 'enabled', 'lock', 'parent-revision', 'blur', 'hidden', 'escape', 'detached', 'adopted', 'scope'] as const)(
    'releases edge frames and rejects a late drop after %s', reason => {
      const h = fixture()
      try {
        h.drag.start(h.event(100), '0'); h.drag.over(h.event(415))
        if (reason === 'owner') h.context.value = { ...h.context.value, owner: {} }
        else if (reason === 'revision') h.context.value = { ...h.context.value, revision: 8 }
        else if (reason === 'pages') h.context.value = { ...h.context.value, pages: [...h.context.value.pages].reverse() }
        else if (reason === 'enabled') h.context.value = { ...h.context.value, enabled: false }
        else if (reason === 'lock') h.allowed.value = false
        else if (reason === 'parent-revision') h.current.value = false
        else if (reason === 'blur') h.native.window.dispatchEvent(new Event('blur'))
        else if (reason === 'hidden') h.native.hide()
        else if (reason === 'escape') h.native.escape()
        else if (reason === 'detached') h.native.host.isConnected = false
        else if (reason === 'adopted') h.native.host.ownerDocument = pdfPointerFixture().element.ownerDocument
        else h.scope.stop()
        h.flush(); h.drag.finish(h.event(415))
        expect(h.moved).not.toHaveBeenCalled()
        expect(h.frames.size).toBe(0)
        expect(h.drag.drop.value).toBeUndefined()
        expect(h.drag.dragId.value).toBe('')
      } finally { h.scope.stop() }
    },
  )

  it('stops frames on leaving, resumes on entry, and cleans a document-level drop', () => {
    const h = fixture()
    try {
      h.drag.start(h.event(100), '0'); h.drag.over(h.event(415))
      h.drag.leave(h.event(421))
      expect(h.frames.size).toBe(0)
      expect(h.drag.drop.value).toBeUndefined()
      h.drag.over(h.event(415))
      expect(h.frames.size).toBe(1)
      h.native.document.dispatchEvent(new Event('drop'))
      expect(h.frames.size).toBe(0)
      h.drag.finish(h.event(415))
      expect(h.moved).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })

  it('does not schedule frames at a scroll boundary or accept a foreign transfer', () => {
    const h = fixture()
    try {
      h.drag.start(h.event(100), '0'); h.drag.over(h.event(5)); h.flush()
      expect(h.frames.size).toBe(0)
      const foreign = h.event(415)
      Object.assign(foreign, { dataTransfer: { getData: () => 'other-page' } })
      h.drag.finish(foreign)
      expect(h.moved).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })
})
