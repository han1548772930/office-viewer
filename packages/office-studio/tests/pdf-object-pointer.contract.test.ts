import { effectScope, ref, shallowRef } from 'vue'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { normalizeContentObject, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { objectControlLayout, type PdfObjectBounds, type PdfObjectTool } from '../src/components/pdf/pdf-content-interaction.ts'
import { usePdfObjectPointer } from '../src/components/pdf/use-pdf-object-pointer.ts'
import { pdfPointerFixture } from './helpers/pdf-pointer-fixture.ts'

const frames = new Map<number, FrameRequestCallback>()
let nextFrame = 0
beforeEach(() => {
  frames.clear()
  vi.stubGlobal('requestAnimationFrame', (callback: FrameRequestCallback) => { frames.set(++nextFrame, callback); return nextFrame })
  vi.stubGlobal('cancelAnimationFrame', (id: number) => frames.delete(id))
})
afterEach(() => vi.unstubAllGlobals())

function fixture(links = false) {
  const object = shallowRef<PdfContentObject>({ ...normalizeContentObject({ kind: 'rectangle', bounds: [.25, .25, .75, .75] }), id: 'object', basisRotation: 0 })
  const selected = ref('object'), revision = ref(3), pageId = ref('page'), rotation = ref(0), locked = ref(false)
  const width = ref(400), height = ref(500), owner = shallowRef<unknown>({ unitId: 'pdf', userId: 'author' })
  const pageSize = shallowRef({ width: 400, height: 500 })
  const tool = ref<PdfObjectTool>('select-object')
  const native = pdfPointerFixture(() => ({ width: width.value, height: height.value }))
  const element = native.element
  const select = vi.fn((id: string) => { selected.value = id; return true })
  const transform = vi.fn((_id: string, _bounds: PdfObjectBounds, _revision: number, _angle: number, _owner: unknown) => {})
  const create = vi.fn()
  const scope = effectScope()
  const valid = vi.fn(() => true)
  const moveLink = vi.fn(), selectedLink = ref<string>(), linkEnabled = ref(links)
  const pointer = scope.run(() => usePdfObjectPointer({
    linkEnabled: () => linkEnabled.value, selectedLink: () => selectedLink.value, moveLink,
    selectLink: id => { selected.value = ''; selectedLink.value = id; return true },
    linkAt: () => ({ id: 'url', rectangle: { x: 0, y: 0, width: .2, height: .2 }, target: { kind: 'uri', url: 'https://example.test/' } }),
    tool: () => tool.value, transformLocked: () => locked.value, objects: () => [object.value],
    selected: () => selected.value === object.value.id ? object.value : undefined,
    controls: () => objectControlLayout(object.value.bounds, object.value.angle, width.value, height.value),
    owner: () => owner.value, pageId: () => pageId.value, revision: () => revision.value, rotation: () => rotation.value,
    width: () => width.value, height: () => height.value, pageSize: () => pageSize.value, select, transform, create, valid,
  }))!
  const event = (x: number, y: number, pointerId = 7) => ({
    clientX: 10 + x * width.value, clientY: 20 + y * height.value, pointerId, pointerType: 'mouse', preventDefault: vi.fn(),
  }) as unknown as PointerEvent
  const start = (x: number, y: number) => pointer.start(event(x, y), element, { x, y })
  const flush = () => { const pending = [...frames.values()]; frames.clear(); for (const callback of pending) callback(0) }
  return { scope, pointer, object, selected, revision, pageId, rotation, locked, width, height, pageSize, owner, tool, native,
    element, select, transform, create, event, start, flush, valid, moveLink, selectedLink, linkEnabled }
}

describe('PDF object pointer transactions', () => {
  it('clears active grip feedback when the owner loses edit permission', () => {
    const h = fixture()
    try {
      h.start(97 / 400, 122 / 500)
      expect(h.pointer.activeHandle.value).toBe('top-left')
      h.locked.value = true
      expect(h.pointer.activeHandle.value).toBeUndefined()
      expect(h.pointer.end(h.event(.6, .6))).toBe(false)
      expect(h.transform).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })

  it('locks the native corner ratio and submits one final resize without mutating the object during preview', () => {
    const h = fixture(), before = h.object.value
    try {
      const control = objectControlLayout(before.bounds, 0, 400, 500).resize.find(item => item.handle === 'top-left')!
      h.start(control.x / 400, control.y / 500)
      const end = h.event(control.x / 400 + .1, control.y / 500)
      h.pointer.move(end); h.flush()
      const bounds = h.pointer.preview.value!.bounds
      expect(bounds[2] - bounds[0]).toBeCloseTo(.4)
      expect(bounds[3] - bounds[1]).toBeCloseTo(.4)
      expect(h.object.value).toBe(before)
      expect(h.revision.value).toBe(3)
      expect(h.transform).not.toHaveBeenCalled()
      h.pointer.end(end)
      expect(h.transform).toHaveBeenCalledExactlyOnceWith('object', bounds, 3, 0, h.owner.value)
    } finally { h.scope.stop() }
  })

  it.each([.5, 1, 2])('the side minimum is in page units at display scale %s', scale => {
    const h = fixture()
    try {
      h.width.value *= scale; h.height.value *= scale
      const control = objectControlLayout(h.object.value.bounds, 0, h.width.value, h.height.value).resize.find(item => item.handle === 'right')!
      h.start(control.x / h.width.value, control.y / h.height.value)
      h.pointer.end(h.event(control.x / h.width.value - 1, control.y / h.height.value))
      const bounds = h.transform.mock.calls[0]![1]
      expect((bounds[2] - bounds[0]) * h.pageSize.value.width).toBeCloseTo(20)
      expect(bounds[3] - bounds[1]).toBeCloseTo(.5)
    } finally { h.scope.stop() }
  })

  it('does not capture or edit when the selection command reenters content history', () => {
    const h = fixture()
    try {
      h.select.mockImplementationOnce(() => { h.revision.value++; return true })
      expect(h.start(.5, .5)).toBe(true)
      expect(h.element.setPointerCapture).not.toHaveBeenCalled()
      expect(h.pointer.move(h.event(.6, .6))).toBe(false)
      expect(h.pointer.end(h.event(.6, .6))).toBe(false)
      expect(h.transform).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })

  it('rejects a parent owner change before Vue has published a new selected prop', () => {
    const h = fixture()
    try {
      h.select.mockImplementationOnce(() => { h.valid.mockReturnValue(false); return true })
      h.start(.5, .5)
      expect(h.element.setPointerCapture).not.toHaveBeenCalled()
      expect(h.pointer.end(h.event(.6, .6))).toBe(false)
      expect(h.transform).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })

  it('previews continuous rotation and submits geometry and angle together exactly once', () => {
    const h = fixture()
    try {
      const { center } = objectControlLayout(h.object.value.bounds, 0, 400, 500).rotation!
      h.start(center.x / 400, center.y / 500)
      const end = h.event(.5 + (center.y - 250) / 400, .5)
      h.pointer.move(end); h.flush()
      expect(h.pointer.preview.value).toMatchObject({ bounds: h.object.value.bounds, angle: 270, moving: true })
      expect(h.transform).not.toHaveBeenCalled()
      expect(h.pointer.end(end)).toBe(true)
      expect(h.transform).toHaveBeenCalledExactlyOnceWith('object', h.object.value.bounds, 3, 270, h.owner.value)
      expect(h.pointer.end(end)).toBe(false)
      expect(h.pointer.preview.value).toBeUndefined()
      expect(h.pointer.cursor.value).toBeUndefined()
      expect(h.element.releasePointerCapture).toHaveBeenCalledExactlyOnceWith(7)
    } finally { h.scope.stop() }
  })

  it('resizes a side only along its own axis and commits the last pointer coordinates before RAF', () => {
    const h = fixture()
    try {
      const control = objectControlLayout(h.object.value.bounds, 0, 400, 500).resize.find(item => item.handle === 'top')!
      h.start(control.x / 400, control.y / 500)
      expect(h.pointer.cursor.value).toBe('ns-resize')
      h.pointer.move(h.event(control.x / 400 + .1, control.y / 500 + .05))
      h.pointer.end(h.event(control.x / 400 + .2, control.y / 500 + .1))
      expect(h.transform).toHaveBeenCalledExactlyOnceWith('object', [.25, .35, .75, .75], 3, 0, h.owner.value)
      expect(frames.size).toBe(0)
      expect(h.create).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })

  it.each(['owner', 'pageId', 'revision', 'rotation', 'width', 'height', 'pageSize', 'selected', 'tool', 'locked'] as const)(
    'cancels a captured gesture when %s changes and rejects the stale pointerup', field => {
      const h = fixture()
      try {
        h.start(.5, .5); h.pointer.move(h.event(.6, .6)); h.flush()
        expect(h.pointer.preview.value?.moving).toBe(true)
        if (field === 'owner') h.owner.value = {}
        else if (field === 'pageId') h.pageId.value = 'other-page'
        else if (field === 'revision') h.revision.value++
        else if (field === 'rotation') h.rotation.value = 90
        else if (field === 'width') h.width.value++
        else if (field === 'height') h.height.value++
        else if (field === 'pageSize') h.pageSize.value = { ...h.pageSize.value, width: 420 }
        else if (field === 'selected') h.selected.value = ''
        else if (field === 'tool') h.tool.value = 'rectangle'
        else h.locked.value = true
        expect(h.pointer.preview.value).toBeUndefined()
        expect(h.pointer.cursor.value).toBeUndefined()
        expect(h.pointer.end(h.event(.65, .65))).toBe(false)
        expect(h.transform).not.toHaveBeenCalled()
      } finally { h.scope.stop() }
    },
  )

  it('ignores another pointer cancellation and capture loss while preserving the original gesture', () => {
    const h = fixture()
    try {
      h.start(.5, .5); h.pointer.move(h.event(.6, .6)); h.flush()
      const preview = h.pointer.preview.value
      h.pointer.cancel(8); h.pointer.lost(h.event(.7, .7, 8))
      expect(h.pointer.preview.value).toBe(preview)
      expect(h.pointer.cursor.value).toBe('move')
      expect(h.pointer.move(h.event(.7, .7, 8))).toBe(false)
      h.pointer.end(h.event(.6, .6))
      expect(h.transform).toHaveBeenCalledTimes(1)
    } finally { h.scope.stop() }
  })

  it('keeps a gesture that started locked non-transforming after the lock is released', () => {
    const h = fixture()
    try {
      h.locked.value = true
      h.start(.5, .5)
      expect(h.pointer.cursor.value).toBe('pointer')
      h.locked.value = false
      h.pointer.move(h.event(.6, .6)); h.flush(); h.pointer.end(h.event(.6, .6))
      expect(h.pointer.preview.value).toBeUndefined()
      expect(h.transform).not.toHaveBeenCalled()
      expect(h.create).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })

  it('allows Vue to publish the newly selected prop after pointerdown', () => {
    const h = fixture()
    try {
      h.selected.value = ''
      h.select.mockImplementationOnce(() => true)
      h.start(.5, .5)
      expect(h.element.setPointerCapture).toHaveBeenCalledWith(7)
      h.selected.value = 'object'
      h.pointer.end(h.event(.6, .6))
      expect(h.transform).toHaveBeenCalledTimes(1)
    } finally { h.scope.stop() }
  })

  it('does not reselect after a transform callback switches the selected object', () => {
    const h = fixture()
    try {
      h.transform.mockImplementation(() => { h.selected.value = 'different-object' })
      h.start(.5, .5); h.pointer.end(h.event(.6, .6))
      expect(h.select).toHaveBeenCalledTimes(1)
      expect(h.selected.value).toBe('different-object')
    } finally { h.scope.stop() }
  })

  it('releases pending frames and native capture when its owner scope stops', () => {
    const h = fixture()
    h.start(.5, .5); h.pointer.move(h.event(.6, .6))
    h.scope.stop()
    expect(frames.size).toBe(0)
    expect(h.element.releasePointerCapture).toHaveBeenCalledExactlyOnceWith(7)
    expect(h.pointer.end(h.event(.7, .7))).toBe(false)
    expect(h.transform).not.toHaveBeenCalled()
  })

  it.each(['empty-host', 'non-finite-host', 'non-finite-pointer'] as const)(
    'discards the previous preview when the final sample has %s geometry', reason => {
      const h = fixture()
      try {
        h.start(.5, .5); h.pointer.move(h.event(.6, .6)); h.flush()
        expect(h.pointer.preview.value).toBeDefined()
        const end = h.event(.7, .7)
        if (reason === 'non-finite-pointer') Object.assign(end, { clientX: NaN })
        else h.native.host.getBoundingClientRect = () => ({ left: 10, top: 20, width: reason === 'empty-host' ? 0 : Infinity, height: 500 })
        h.pointer.end(end)
        expect(h.transform).not.toHaveBeenCalled()
        expect(h.create).not.toHaveBeenCalled()
        expect(h.pointer.preview.value).toBeUndefined()
        expect(h.native.captures.size).toBe(0)
      } finally { h.scope.stop() }
    },
  )

  it.each(['blur', 'hidden', 'escape', 'detached', 'adopted', 'capture-failed'] as const)(
    'rejects an object gesture after native input becomes %s', reason => {
      const h = fixture()
      try {
        if (reason === 'capture-failed') h.native.host.setPointerCapture.mockImplementation(() => { throw new Error('Pointer ended') })
        h.start(.5, .5); h.pointer.move(h.event(.6, .6)); h.flush()
        if (reason === 'blur') h.native.window.dispatchEvent(new Event('blur'))
        else if (reason === 'hidden') h.native.hide()
        else if (reason === 'escape') h.native.escape()
        else if (reason === 'detached') h.native.host.isConnected = false
        else if (reason === 'adopted') h.native.host.ownerDocument = pdfPointerFixture().element.ownerDocument
        h.pointer.end(h.event(.7, .7))
        expect(h.transform).not.toHaveBeenCalled()
        expect(h.pointer.preview.value).toBeUndefined()
        expect(h.native.captures.size).toBe(0)
      } finally { h.scope.stop() }
    },
  )
})


describe('PDF move-only link pointer', () => {
  it('keeps the touch threshold separate from mouse and uses the release point once', () => {
    const h = fixture(true)
    try {
      const touch = Object.assign(h.event(.1, .1), { pointerType: 'touch' })
      h.pointer.start(touch, h.element, { x: .1, y: .1 })
      h.pointer.move(h.event(.11, .1)); h.flush()
      expect(h.pointer.linkPreview.value).toBeUndefined()
      h.pointer.move(h.event(.2, .3)); h.flush()
      expect(h.pointer.linkPreview.value?.x).toBeCloseTo(.1)
      expect(h.moveLink).not.toHaveBeenCalled()
      h.pointer.end(h.event(1.2, -.2))
      expect(h.moveLink).toHaveBeenCalledExactlyOnceWith('url', expect.objectContaining({ x: .8, y: 0 }), 3, h.owner.value)
      expect(h.pointer.linkPreview.value).toBeUndefined()
      h.start(.1, .1); h.pointer.end(h.event(.101, .1))
      expect(h.moveLink).toHaveBeenCalledTimes(2)
    } finally { h.scope.stop() }
  })
  it.each(['permission', 'revision', 'selection', 'owner', 'lost'] as const)('cancels a queued link move on %s change', reason => {
    const h = fixture(true)
    try {
      h.start(.1, .1); h.pointer.move(h.event(.4, .5))
      if (reason === 'permission') h.linkEnabled.value = false
      if (reason === 'selection') h.selectedLink.value = 'another'
      if (reason === 'revision') h.revision.value++
      if (reason === 'owner') h.owner.value = {}
      if (reason === 'lost') h.pointer.lost(h.event(.4, .5))
      h.flush(); h.pointer.end(h.event(.4, .5))
      expect(h.moveLink).not.toHaveBeenCalled()
      expect(h.pointer.linkPreview.value).toBeUndefined()
    } finally { h.scope.stop() }
  })
})
