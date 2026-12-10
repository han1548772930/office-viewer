import assert from 'node:assert/strict'
import { afterEach, test, vi } from 'vitest'
import { effectScope, ref, shallowRef } from 'vue'
import { createBlankDocument } from '../src/domain/model.ts'
import { useDocumentScrollbar } from '../src/components/document/use-document-scrollbar.ts'

// Unrun final-queue drafts. The fake host supplies DOM metrics; no reference code runs.
const scopes = []
function fixture() {
  vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] })
  const frames = new Map(), captures = new Set(), phases = []
  let frameId = 0
  vi.stubGlobal('requestAnimationFrame', callback => { frames.set(++frameId, callback); return frameId })
  vi.stubGlobal('cancelAnimationFrame', id => frames.delete(id))
  const style = { width: '800px', height: '600px', boxSizing: 'border-box', transform: 'none', scale: 'none', rotate: 'none',
    getPropertyValue: () => '' }
  const root = { isConnected: true, offsetWidth: 800, offsetHeight: 600, scrollWidth: 800, scrollHeight: 4000,
    scrollLeft: 0, scrollTop: 0, parentElement: null, getBoundingClientRect: () => ({ left: 100, top: 200 }),
    ownerDocument: { defaultView: { getComputedStyle: () => style } },
    setPointerCapture: id => captures.add(id), hasPointerCapture: id => captures.has(id), releasePointerCapture: id => captures.delete(id) }
  const model = shallowRef(createBlankDocument()), user = ref('viewer'), host = shallowRef(), active = ref(true), config = ref({})
  const viewport = shallowRef({ width: 800, height: 600, zoom: 100, scrollLeft: 0, scrollTop: 0 })
  const scope = effectScope(); scopes.push(scope)
  const owner = scope.run(() => useDocumentScrollbar({ model: () => model.value, root: () => root, viewport: () => viewport.value,
    config: () => config.value, user: () => user.value, host: () => host.value, active: () => active.value,
    page: () => Math.min(3, Math.floor((root.scrollTop + 300) / 1000)),
    changed: phase => { viewport.value = { ...viewport.value, scrollLeft: root.scrollLeft, scrollTop: root.scrollTop }; phases.push(phase) },
    redraw: vi.fn() }))
  const event = (type, x, y, pointerId = 7) => ({ type, button: 0, clientX: 100 + x, clientY: 200 + y, pointerId, preventDefault: vi.fn() })
  const press = () => {
    const thumb = owner.geometry().vertical.thumb
    assert.equal(owner.pointerDown(event('pointerdown', thumb.x + thumb.width / 2, thumb.y + thumb.height / 2)), true)
    return thumb
  }
  const flush = () => { for (const [id, callback] of [...frames]) { frames.delete(id); callback(0) } }
  return { owner, root, model, user, host, active, config, viewport, scope, event, press, flush, phases, frames, captures }
}
afterEach(() => {
  for (const scope of scopes.splice(0)) scope.stop()
  vi.useRealTimers(); vi.unstubAllGlobals()
})

test('thumb motion coalesces into one frame and release flushes the final physical position', async () => {
  const state = fixture(), thumb = state.press()
  assert.ok(state.captures.has(7)); assert.equal(state.owner.tooltip.value, undefined)
  state.owner.pointerMove(state.event('pointermove', 795, 150))
  state.owner.pointerMove(state.event('pointermove', 795, 250))
  assert.equal(state.frames.size, 1); assert.equal(state.root.scrollTop, 0)
  state.flush()
  assert.deepEqual(state.phases, ['dragging']); assert.ok(state.root.scrollTop > 0)
  assert.ok(state.owner.tooltip.value)
  state.owner.pointerMove(state.event('pointermove', 795, 450))
  state.owner.pointerUp(state.event('pointerup', 795, 600))
  assert.equal(state.root.scrollTop, 3400); assert.deepEqual(state.phases, ['dragging', 'end'])
  assert.equal(state.frames.size, 0); assert.equal(state.captures.size, 0)
  assert.equal(state.owner.tooltip.value.page, 3)
  await vi.advanceTimersByTimeAsync(499)
  assert.equal(state.owner.tooltip.value.page, 3)
  await vi.advanceTimersByTimeAsync(1)
  assert.equal(state.owner.tooltip.value, undefined)
  assert.equal(thumb.width, 6)
})

test('release without a delta still publishes one final event and a transient page hint', async () => {
  const state = fixture(), thumb = state.press()
  state.owner.pointerUp(state.event('pointerup', 795, thumb.height / 2))
  assert.deepEqual(state.phases, ['end']); assert.equal(state.root.scrollTop, 0)
  assert.equal(state.owner.tooltip.value.page, 0)
  await vi.advanceTimersByTimeAsync(500)
  assert.equal(state.owner.tooltip.value, undefined)
})

for (const replacement of ['model', 'user', 'host', 'active', 'config', 'zoom', 'size']) {
  test(`${replacement} invalidation cancels pending drag work and releases only the old capture`, () => {
    const state = fixture(); state.press()
    state.owner.pointerMove(state.event('pointermove', 795, 500))
    if (replacement === 'model') state.model.value = createBlankDocument()
    else if (replacement === 'user') state.user.value = 'new-viewer'
    else if (replacement === 'host') state.host.value = { kind: 'note', noteId: 'orphan' }
    else if (replacement === 'active') state.active.value = false
    else if (replacement === 'config') state.config.value.barSize = 14
    else if (replacement === 'zoom') state.viewport.value = { ...state.viewport.value, zoom: 150 }
    else state.viewport.value = { ...state.viewport.value, width: 600 }
    state.flush()
    assert.equal(state.frames.size, 0); assert.equal(state.captures.size, 0)
    assert.deepEqual(state.phases, []); assert.equal(state.root.scrollTop, 0)
    assert.equal(state.owner.tooltip.value, undefined)
  })
}

test('a secondary pointer cannot replace the captured scrollbar gesture', () => {
  const state = fixture(); state.press()
  state.owner.pointerDown(state.event('pointerdown', 795, 300, 9))
  state.owner.pointerMove(state.event('pointermove', 795, 500, 9))
  assert.deepEqual([...state.captures], [7]); assert.equal(state.frames.size, 0)
  assert.equal(state.owner.pointerUp(state.event('pointerup', 795, 500, 9)), false)
  state.owner.pointerUp(state.event('pointerup', 795, 600))
  assert.equal(state.root.scrollTop, 3400)
})

test('capture loss and scope disposal clear hints and prevent late work', async () => {
  const state = fixture(); state.press()
  state.owner.pointerMove(state.event('pointermove', 795, 300)); state.flush()
  assert.ok(state.owner.tooltip.value)
  state.owner.lostCapture(state.event('lostpointercapture', 795, 300))
  assert.equal(state.owner.tooltip.value, undefined); assert.equal(state.captures.size, 0)
  state.press(); state.owner.pointerUp(state.event('pointerup', 795, 600))
  assert.ok(state.owner.tooltip.value)
  state.scope.stop()
  await vi.advanceTimersByTimeAsync(500)
  assert.equal(state.owner.tooltip.value, undefined)
  assert.equal(state.owner.pointerDown(state.event('pointerdown', 795, 100)), false)
})

test('track clicks center the existing thumb without creating a drag or a hint', () => {
  const state = fixture()
  assert.equal(state.owner.pointerDown(state.event('pointerdown', 795, 500)), true)
  assert.ok(state.root.scrollTop > 2500); assert.equal(state.captures.size, 0)
  assert.deepEqual(state.phases, []); assert.equal(state.owner.tooltip.value, undefined)
  assert.equal(state.owner.pointerDown(state.event('pointerdown', 300, 300)), false)
})
