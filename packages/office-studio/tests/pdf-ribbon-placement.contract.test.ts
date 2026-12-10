// Deferred geometry and native-listener contracts; browser/native cases remain separate.
import { afterEach, expect, test, vi } from 'vitest'
import { bindPdfRibbonPlacementDrag, pdfRibbonPlacementPoint } from '../src/components/pdf/pdf-ribbon-text-drag.ts'
import { pdfPointerFixture } from './helpers/pdf-pointer-fixture.ts'

afterEach(() => { vi.useRealTimers(); vi.restoreAllMocks() })

test('palette drop coordinates share the displayed page bounds and preserve CSS scaling', () => {
  const rect = { left: 20, top: 40, width: 600, height: 800 }
  expect(pdfRibbonPlacementPoint(rect, 200, 280)).toEqual({ x: .3, y: .3 })
  expect(pdfRibbonPlacementPoint(rect, 20, 40)).toEqual({ x: 0, y: 0 })
  expect(pdfRibbonPlacementPoint(rect, 620, 840)).toEqual({ x: 1, y: 1 })
  for (const [x, y] of [[19, 40], [621, 40], [20, 39], [20, 841], [NaN, 280], [200, Infinity]]) {
    expect(pdfRibbonPlacementPoint(rect, x, y)).toBeUndefined()
  }
  for (const change of [{ width: 0 }, { height: -1 }, { top: NaN }, { left: Infinity }]) {
    expect(pdfRibbonPlacementPoint({ ...rect, ...change }, 200, 280)).toBeUndefined()
  }
})

function fixture(cleanup: (callback: () => void) => void) {
  vi.useFakeTimers()
  const native = pdfPointerFixture(), Element = native.host.constructor as new () => typeof native.host
  const button = new Element(), paper = new Element()
  const state = { current: true, owned: true, active: false, revision: 7 }
  const classes = new Set<string>(), item = { dataset: { ribbonItem: 'pdf.ui.insert-text-box', ribbonEditorOwner: 'palette-owner' } }
  Object.assign(button, { disabled: false, classList: { contains: (value: string) => classes.has(value) },
    closest: (selector: string) => selector === 'button' ? button : selector === '[data-ribbon-item]' ? item : null })
  Object.assign(paper, { contains: (target: unknown) => target === paper })
  const hit = vi.fn().mockReturnValue(paper)
  Object.assign(native.document, { elementFromPoint: hit })
  class Pointer extends Event {
    pointerId = 7; pointerType = 'mouse'; isPrimary = true; button = 0; clientX = 15; clientY = 10; relatedTarget = null
    constructor(type: string, init: Record<string, unknown> = {}) { super(type, { cancelable: true }); Object.assign(this, init) }
  }
  Object.assign(native.window, { Element, PointerEvent: Pointer, AbortController,
    setTimeout: globalThis.setTimeout.bind(globalThis), clearTimeout: globalThis.clearTimeout.bind(globalThis) })
  const hover = vi.fn(), place = vi.fn().mockReturnValue(true), cancel = vi.fn(() => { state.active = false })
  const begin = vi.fn(() => { state.active = true; return true })
  const stop = bindPdfRibbonPlacementDrag(native.element, {
    owner: 'palette-owner', paper: () => paper as unknown as HTMLElement,
    target: action => action === item.dataset.ribbonItem ? { owns: () => state.owned, current: () => state.current,
      active: () => state.active, begin } : undefined,
    revision: () => state.revision, hover, place, cancel,
  })
  cleanup(stop)
  const send = (type: string, init: Record<string, unknown> = {}) => {
    const event = new Pointer(type, init)
    Object.defineProperty(event, 'target', { value: button })
    native.window.dispatchEvent(event)
    return event
  }
  const arm = () => { send('pointerdown'); send('pointermove', { clientX: 130, clientY: 170 }) }
  return { native, button, paper, state, classes, item, hit, hover, place, cancel, begin, send, arm, stop }
}

test('palette placement consumes only an armed drag and uses the last release point exactly once', context => {
  const f = fixture(context.onTestFinished)
  f.arm()
  expect(f.begin).toHaveBeenCalledTimes(1)
  expect(f.hover).toHaveBeenLastCalledWith({ x: .3, y: .3 })
  f.send('pointerup', { clientX: 210, clientY: 220 })
  expect(f.place).toHaveBeenCalledExactlyOnceWith({ x: .5, y: .4 }, 7)
  expect(f.cancel).not.toHaveBeenCalled()
  f.send('pointerup', { clientX: 250, clientY: 320 })
  expect(f.place).toHaveBeenCalledTimes(1)
  const click = f.send('click', { detail: 1 })
  expect(click.defaultPrevented).toBe(true)
  expect(f.send('click', { detail: 0 }).defaultPrevented).toBe(false)
  vi.runOnlyPendingTimers()
  expect(f.send('click', { detail: 1 }).defaultPrevented).toBe(false)
})

test.each(['small-move', 'touch', 'split-arrow', 'other-owner'] as const)('ordinary %s keeps its click or scrolling path', (change, context) => {
  const f = fixture(context.onTestFinished)
  if (change === 'split-arrow') f.classes.add('ribbon-split-arrow')
  if (change === 'other-owner') f.item.dataset.ribbonEditorOwner = 'other-owner'
  f.send('pointerdown', { pointerType: change === 'touch' ? 'touch' : 'mouse' })
  f.send('pointermove', { clientX: change === 'small-move' ? 17 : 130, clientY: change === 'small-move' ? 10 : 170 })
  expect(f.send('pointerup', { clientX: 210, clientY: 220 }).defaultPrevented).toBe(false)
  expect(f.begin).not.toHaveBeenCalled(); expect(f.place).not.toHaveBeenCalled()
  expect(f.send('click', { detail: 1 }).defaultPrevented).toBe(false)
})

test('a revision change before arming rejects the old press but permits a new gesture', context => {
  const f = fixture(context.onTestFinished)
  f.send('pointerdown'); f.state.revision++
  f.send('pointermove', { clientX: 130, clientY: 170 })
  f.send('pointerup', { clientX: 210, clientY: 220 })
  expect(f.begin).not.toHaveBeenCalled(); expect(f.place).not.toHaveBeenCalled()
  f.arm(); f.send('pointerup', { clientX: 210, clientY: 220 })
  expect(f.place).toHaveBeenCalledExactlyOnceWith({ x: .5, y: .4 }, 8)
})

test('arming may commit the current input and uses its resulting revision', context => {
  const f = fixture(context.onTestFinished)
  f.begin.mockImplementationOnce(() => { f.state.active = true; f.state.revision++; return true })
  f.arm(); f.send('pointerup', { clientX: 210, clientY: 220 })
  expect(f.place).toHaveBeenCalledExactlyOnceWith({ x: .5, y: .4 }, 8)
  expect(f.cancel).not.toHaveBeenCalled()
})

test('leaving the window clears the preview and release computes a fresh page point', context => {
  const f = fixture(context.onTestFinished)
  f.arm(); f.send('pointerout')
  expect(f.hover).toHaveBeenLastCalledWith(undefined)
  expect(f.place).not.toHaveBeenCalled()
  f.send('pointerup', { clientX: 210, clientY: 220 })
  expect(f.place).toHaveBeenCalledExactlyOnceWith({ x: .5, y: .4 }, 7)
})

test.each(['hidden', 'pagehide', 'blur', 'disconnected', 'button-disconnected', 'button-disabled', 'revision', 'permission', 'invalid-point', 'zero-size', 'overlay', 'dispose'] as const)
('an armed %s gesture cancels without publishing a stale point', (change, context) => {
  const f = fixture(context.onTestFinished)
  f.arm()
  if (change === 'hidden') f.native.hide()
  else if (change === 'pagehide' || change === 'blur') f.native.window.dispatchEvent(new Event(change))
  else if (change === 'disconnected') f.native.host.isConnected = false
  else if (change === 'button-disconnected') f.button.isConnected = false
  else if (change === 'button-disabled') Object.assign(f.button, { disabled: true })
  else if (change === 'revision') f.state.revision++
  else if (change === 'permission') f.state.current = false
  else if (change === 'zero-size') f.paper.getBoundingClientRect = () => ({ left: 10, top: 20, width: 0, height: 500 })
  else if (change === 'overlay') f.hit.mockReturnValue(f.button)
  else if (change === 'dispose') f.stop()
  f.send('pointerup', { clientX: change === 'invalid-point' ? NaN : 210, clientY: 220 })
  expect(f.place).not.toHaveBeenCalled()
  expect(f.hover).toHaveBeenLastCalledWith(undefined)
  expect(f.cancel).toHaveBeenCalledTimes(1)
})

test('owner changes clear the old preview without cancelling another owner tool', context => {
  const f = fixture(context.onTestFinished)
  f.arm(); f.state.owned = false; f.state.current = false
  f.send('pointerup', { clientX: 210, clientY: 220 })
  expect(f.place).not.toHaveBeenCalled(); expect(f.cancel).not.toHaveBeenCalled()
  expect(f.hover).toHaveBeenLastCalledWith(undefined)
})
