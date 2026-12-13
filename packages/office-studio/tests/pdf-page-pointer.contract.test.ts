import { effectScope, shallowRef } from 'vue'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { PdfAnnotation } from '../src/features/pdf/pdf-annotation-model.ts'
import { pdfAnnotationStyle } from '../src/components/pdf/pdf-annotation-tools.ts'
import { projectAnnotationGesture, usePdfPagePointer, type PdfPagePointerContext } from '../src/components/pdf/use-pdf-page-pointer.ts'
import { pdfPointerFixture } from './helpers/pdf-pointer-fixture.ts'

const stampFixture: PdfAnnotation = { id: 'stamp', kind: 'stamp', bounds: [.2, .2, .4, .4],
  author: '', content: '', quads: [], strokes: [], color: [0, 0, 0], lineWidth: 1, opacity: 1 }

const frames = new Map<number, FrameRequestCallback>()
let nextFrame = 0
beforeEach(() => {
  frames.clear()
  vi.stubGlobal('requestAnimationFrame', (callback: FrameRequestCallback) => { frames.set(++nextFrame, callback); return nextFrame })
  vi.stubGlobal('cancelAnimationFrame', (id: number) => frames.delete(id))
})
afterEach(() => vi.unstubAllGlobals())

function fixture(kind: 'region' | 'text' | 'ink' | 'note' | 'stamp' | 'transform' | 'click' = 'region') {
  const native = pdfPointerFixture()
  const startText = vi.fn(() => kind === 'text')
  const context = shallowRef<PdfPagePointerContext>({
    owner: {}, page: { id: 'page', width: 400, height: 500, rotation: 0, sourceIndex: 0 },
    revision: 4, width: 400, height: 500, enabled: true, marking: false, filling: false, stampMovable: kind === 'stamp', annotationTransformable: kind === 'transform',
    region: kind === 'region' ? 'link' : undefined, annotation: kind === 'ink' ? 'ink' : kind === 'note' ? 'text' : undefined,
    style: pdfAnnotationStyle('ink'), startText,
  })
  const stamp = { ...stampFixture }
  const selected = shallowRef<string | undefined>(kind === 'transform' ? 'mark' : undefined)
  const mark = { ...stamp, id: 'mark', kind: 'highlight' as const }
  const callbacks = { applyAnnotation: vi.fn(), annotationHit: () => kind === 'transform' ? { item: mark } : undefined,
    selectStamp: vi.fn((id: string) => { selected.value = id; return true }),
    placeRegion: vi.fn((_region: import('../src/features/pdf/pdf-link-model.ts').PdfRectangle) => {}),
    moveStamp: vi.fn((_id: string, _bounds: readonly number[], _revision: number) => {}),
    moveText: vi.fn((_point: { x: number; y: number }) => {}), textSettled: vi.fn(),
    drawInk: vi.fn((_points: readonly (readonly [number, number])[]) => {}), placeNote: vi.fn((_point: readonly [number, number]) => {}) }
  const scope = effectScope()
  const valid = vi.fn(() => true)
  const pointer = scope.run(() => usePdfPagePointer({ context: () => context.value, selectedAnnotation: () => selected.value,
    valid, stampAt: () => kind === 'stamp' ? stamp : undefined, ...callbacks }))!
  const start = () => pointer.start(native.event(.25, .25), native.element, { x: .25, y: .25 })
  const flush = () => { const pending = [...frames.values()]; frames.clear(); for (const callback of pending) callback(0) }
  return { native, context, selected, callbacks, pointer, scope, start, flush, startText, valid }
}

describe('PDF page input ownership', () => {
  it.each(['owner', 'page', 'revision', 'width', 'height', 'region', 'annotation', 'style', 'marking', 'filling', 'objectTool', 'stampMovable', 'startText', 'enabled'] as const)(
    'cancels the region preview synchronously after %s changes', field => {
      const h = fixture()
      try {
        h.start(); h.pointer.move(h.native.event(.6, .7)); h.flush()
        expect(h.pointer.draggedRegion.value).toBeDefined()
        const next = { ...h.context.value }
        if (field === 'owner') next.owner = {}
        else if (field === 'page') next.page = { ...next.page, id: 'other-page' }
        else if (field === 'revision' || field === 'width' || field === 'height') next[field]++
        else if (field === 'region') next.region = 'redact'
        else if (field === 'annotation') next.annotation = 'text'
        else if (field === 'style') next.style = pdfAnnotationStyle('text')
        else if (field === 'objectTool') next.objectTool = 'rectangle'
        else if (field === 'startText') next.startText = () => true
        else next[field] = !next[field]
        h.context.value = next
        expect(h.pointer.draggedRegion.value).toBeUndefined()
        expect(h.pointer.end(h.native.event(.7, .8))).toBe(false)
        expect(h.callbacks.placeRegion).not.toHaveBeenCalled()
        expect(h.native.captures.size).toBe(0)
      } finally { h.scope.stop() }
    },
  )

  it.each(['region', 'text', 'ink', 'note', 'stamp'] as const)('commits the last %s coordinates once before its queued frame', kind => {
    const h = fixture(kind)
    try {
      h.start(); h.pointer.move(h.native.event(.4, .5)); h.pointer.end(h.native.event(.5, .6))
      expect(frames.size).toBe(0)
      expect(h.pointer.end(h.native.event(.7, .8))).toBe(false)
      if (kind === 'region') expect(h.callbacks.placeRegion).toHaveBeenCalledExactlyOnceWith({ x: .25, y: .25, width: .25, height: .35 })
      else if (kind === 'text') { expect(h.callbacks.moveText).toHaveBeenCalledExactlyOnceWith({ x: .5, y: .6 }); expect(h.callbacks.textSettled).toHaveBeenCalledOnce() }
      else if (kind === 'ink') { expect(h.callbacks.drawInk).toHaveBeenCalledOnce(); expect(h.callbacks.drawInk.mock.calls[0]![0].at(-1)).toEqual([.5, .6]) }
      else if (kind === 'note') expect(h.callbacks.placeNote).toHaveBeenCalledExactlyOnceWith([.5, .6])
      else {
        expect(h.callbacks.moveStamp).toHaveBeenCalledOnce()
        expect(h.callbacks.moveStamp.mock.calls[0]![0]).toBe('stamp')
        expect(h.callbacks.moveStamp.mock.calls[0]![2]).toBe(4)
        h.callbacks.moveStamp.mock.calls[0]![1].forEach((value, index) => expect(value).toBeCloseTo([.45, .55, .65, .75][index]!))
      }
    } finally { h.scope.stop() }
  })

  it('does not acquire a stamp drag when the selection command refuses an already-selected stamp', () => {
    const h = fixture('stamp')
    try {
      h.selected.value = 'stamp'
      h.callbacks.selectStamp.mockReturnValueOnce(false)
      expect(h.start()).toBe(true)
      expect(h.native.captures.size).toBe(0)
      expect(h.pointer.end(h.native.event(.8, .8))).toBe(false)
      expect(h.callbacks.moveStamp).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })

  it.each(['text', 'stamp'] as const)('does not capture after a %s selection callback reenters history', kind => {
    const h = fixture(kind)
    try {
      const reenter = () => { h.context.value = { ...h.context.value, revision: 5 }; return true }
      if (kind === 'text') h.startText.mockImplementationOnce(reenter)
      else h.callbacks.selectStamp.mockImplementationOnce(reenter)
      h.start()
      expect(h.native.host.setPointerCapture).not.toHaveBeenCalled()
      expect(h.pointer.end(h.native.event(.6, .6))).toBe(false)
      expect(h.callbacks.moveStamp).not.toHaveBeenCalled()
      expect(h.callbacks.textSettled).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })

  it('does not apply a marker to a different owner selected by the final text callback', () => {
    const h = fixture('text')
    try {
      h.callbacks.moveText.mockImplementationOnce(() => { h.context.value = { ...h.context.value, owner: {} } })
      h.start(); h.pointer.end(h.native.event(.6, .6))
      expect(h.callbacks.textSettled).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })

  it('rejects parent history changes before Vue publishes new props', () => {
    const h = fixture('text')
    try {
      h.startText.mockImplementationOnce(() => { h.valid.mockReturnValue(false); return true })
      h.start()
      expect(h.native.host.setPointerCapture).not.toHaveBeenCalled()
      expect(h.pointer.end(h.native.event(.6, .6))).toBe(false)
      expect(h.callbacks.textSettled).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })

  it('forgets a click if its ancestor takes capture and handles pointerup', () => {
    const h = fixture('click')
    try {
      h.start()
      h.native.document.dispatchEvent(Object.assign(new Event('pointerup'), { pointerId: 7 }))
      expect(h.pointer.end(h.native.event(.25, .25))).toBe(false)
      expect(h.pointer.acceptClick({ ...h.native.event(.25, .25), isTrusted: true } as unknown as MouseEvent)).toBe(false)
    } finally { h.scope.stop() }
  })

  it.each(['blur', 'hidden', 'escape', 'detached', 'adopted', 'capture-failed'] as const)('rejects native %s after ink starts', reason => {
    const h = fixture('ink')
    try {
      if (reason === 'capture-failed') h.native.host.setPointerCapture.mockImplementationOnce(() => { throw new Error('Pointer ended') })
      h.start(); h.pointer.move(h.native.event(.5, .5))
      if (reason === 'blur') h.native.window.dispatchEvent(new Event('blur'))
      else if (reason === 'hidden') h.native.hide()
      else if (reason === 'escape') h.native.escape()
      else if (reason === 'detached') h.native.host.isConnected = false
      else if (reason === 'adopted') h.native.host.ownerDocument = pdfPointerFixture().element.ownerDocument
      h.flush(); h.pointer.end(h.native.event(.6, .6))
      expect(h.callbacks.drawInk).not.toHaveBeenCalled()
      expect(h.pointer.inkPreview.value).toBeUndefined()
      expect(h.native.captures.size).toBe(0)
    } finally { h.scope.stop() }
  })

  it('ignores a foreign pointer and IME Escape, then releases frames/listeners on scope disposal', () => {
    const h = fixture()
    h.start(); h.pointer.move(h.native.event(.6, .6)); h.pointer.cancel(8); h.native.escape(true); h.flush()
    expect(h.pointer.draggedRegion.value).toBeDefined()
    expect(h.pointer.end(h.native.event(.6, .6, 8))).toBe(false)
    h.pointer.move(h.native.event(.7, .7)); h.scope.stop()
    expect(frames.size).toBe(0)
    expect(h.native.captures.size).toBe(0)
    h.native.window.dispatchEvent(new Event('blur'))
    expect(h.callbacks.placeRegion).not.toHaveBeenCalled()
  })
})

describe('active PDF annotation controls', () => {
  it('moves only the selected annotation and commits the release coordinates once', () => {
    const h = fixture('transform')
    try {
      h.start(); h.pointer.move(h.native.event(.45, .45)); h.flush()
      expect(h.pointer.annotationPreview.value?.bounds[0]).toBeCloseTo(.4)
      h.pointer.end(h.native.event(.5, .5)); h.pointer.end(h.native.event(.6, .6))
      expect(h.callbacks.applyAnnotation).toHaveBeenCalledTimes(1)
      const [id, frame, revision] = h.callbacks.applyAnnotation.mock.calls[0]!
      expect([id, revision]).toEqual(['mark', 4])
      expect(frame.bounds[0]).toBeCloseTo(.45)
      expect(h.callbacks.moveStamp).not.toHaveBeenCalled()
      expect(h.startText).not.toHaveBeenCalled()
      h.start(); h.selected.value = 'other'; h.pointer.end(h.native.event(.7, .7))
      expect(h.callbacks.applyAnnotation).toHaveBeenCalledTimes(1)
    } finally { h.scope.stop() }
  })
  it('drops a pending frame if update permission disappears', () => {
    const h = fixture('transform')
    try {
      h.start(); h.pointer.move(h.native.event(.5, .5))
      h.context.value = { ...h.context.value, annotationTransformable: false }
      h.flush(); h.pointer.end(h.native.event(.75, .75))
      expect(h.pointer.annotationPreview.value).toBeUndefined()
      expect(h.callbacks.applyAnnotation).not.toHaveBeenCalled()
    } finally { h.scope.stop() }
  })
  it('rotates about the physical center and limits motion to the projected page bounds', () => {
    const item: PdfAnnotation = { ...stampFixture, bounds: [.2, .1, .8, .9],
      frame: { bounds: [.25, .25, .75, .75], angle: 30, flipX: false, flipY: false } }
    const projected = projectAnnotationGesture(item, 'rotate', { x: .5, y: 0 }, { x: 1, y: .5 }, 500, 200)
    expect(projected.angle).toBeCloseTo(120)
    const moved = projectAnnotationGesture(item, undefined, { x: 0, y: 0 }, { x: 1, y: 1 }, 500, 200)
    expect(moved.bounds[0]).toBeCloseTo(.45)
    expect(moved.bounds[1]).toBeCloseTo(.35)
  })
})
