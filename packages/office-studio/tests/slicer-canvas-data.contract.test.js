import { describe, afterEach, test, vi } from 'vitest'
import assert from 'node:assert/strict'
import { getRecordValueKey } from '../src/domain/record-value.ts'
import { SlicerCanvasDataCache, sameSlicerCanvasDataOwner } from '../src/features/slicer/slicer-canvas-data.ts'
import { assertSlicerCanvasWindow, readSlicerCanvasWindow, readSlicerCanvasMetadata, copySlicerCanvasMetadata } from '../src/features/slicer/slicer-canvas-data-validation.ts'
import { drawingAffinePoint } from '../src/domain/drawing-affine.ts'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { slicerObjectLayouts, timelineSerialAtOffset } from '../src/features/slicer/slicer-renderer.ts'
import { captureSlicerCanvasGesture, canResumeSlicerCanvasGesture, slicerCanvasScrollOffset } from '../src/features/slicer/slicer-canvas-gesture.ts'
import { updateSlicerPresentation } from '../src/features/slicer/slicer-engine.ts'
import { slicerDrawingControls, slicerDrawingWorkbook } from './fixtures/slicer-drawing-model-fixture.js'

describe('slicer canvas data', () => {
  // Deferred boundary/ownership contracts. Controlled loader promises test the cache,
  // not membership algorithms or WASM; real service/browser drafts are separate.
  const caches = new Set()
  afterEach(() => { for (const cache of caches) cache.dispose(); caches.clear(); vi.useRealTimers() })
  const flush = async () => { for (let index = 0; index < 8; index++) await Promise.resolve() }
  const member = (index, caption = String(index)) => {
    const value = { type: 'number', value: index }
    return { key: getRecordValueKey(value), value, label: caption, hasData: true, selected: true, partial: false }
  }
  const window = (start, count, total = 40, prefix = '') => ({ total,
    items: Array.from({ length: Math.max(0, Math.min(count, total - start)) }, (_, index) => member(start + index, prefix + (start + index))) })
  const metadata = (name = 'Date') => ({ fieldId: 'date-source', name, ready: true,
    dateGroup: { type: 3, dateType: 'month', excelLike: { unit: 'month', autoStart: true, autoEnd: false } },
    timeline: { minDate: -2.25, maxDate: 45000.75, interactive: true } })
  function pendingLoader() {
    const calls = []
    const add = (kind, start, count, signal) => new Promise((resolve, reject) => calls.push({ kind, start, count, signal, resolve, reject }))
    return { calls, members: (start, count, signal) => add('members', start, count, signal),
      metadata: signal => add('metadata', undefined, undefined, signal), assertCurrent() {} }
  }
  function fixture(options = {}) {
    const live = { instance: {}, model: {}, unitId: 'unit', sheetId: 'host', revision: 7, historyGeneration: 2, userId: 'owner', locale: 'en-US' }
    function owner() {
      const captured = { ...live }
      return { ...captured, assertCurrent() {
        if (Object.keys(captured).some(key => captured[key] !== live[key])) throw new Error('owner invalidated')
      } }
    }
    const cache = new SlicerCanvasDataCache({ pageSize: 2, maxCachedMembers: 8, ...options })
    caches.add(cache); cache.reset(owner())
    return { cache, live, owner }
  }

  test.each(['instance', 'model', 'unitId', 'sheetId', 'revision', 'historyGeneration', 'userId', 'locale'])(
    'changing %s rejects the old result and immediately admits a new owner', async key => {
      const f = fixture({ maxConcurrent: 1 }), loader = pendingLoader()
      f.cache.bind('s', 'slicer', loader); f.cache.request('s', 0, 2)
      const old = loader.calls[0]
      f.live[key] = typeof f.live[key] === 'number' ? f.live[key] + 1 : typeof f.live[key] === 'string' ? 'changed' : {}
      f.cache.reset(f.owner()); f.cache.bind('s', 'slicer', loader); f.cache.request('s', 0, 2)
      assert.equal(old.signal.aborted, true); assert.equal(loader.calls.length, 2)
      old.resolve(window(0, 2, 10, 'old')); await flush()
      assert.equal(f.cache.state('s').pending, true); assert.equal(f.cache.read('s', 0, 2), undefined)
      loader.calls[1].resolve(window(0, 2, 10, 'new')); await flush()
      assert.deepEqual(f.cache.read('s', 0, 2).items.map(item => item.label), ['new0', 'new1'])
    })

  test('owner equality includes the complete tuple and reset snapshots a caller-owned object', async () => {
    const f = fixture({ maxConcurrent: 1 }), loader = pendingLoader(), captured = { ...f.live, assertCurrent() {} }
    assert.equal(sameSlicerCanvasDataOwner(captured, { ...captured }), true)
    assert.equal(sameSlicerCanvasDataOwner(captured, { ...captured, historyGeneration: 3 }), false)
    f.cache.reset(captured); f.cache.bind('s', 'slicer', loader); f.cache.request('s', 0, 2)
    captured.historyGeneration++
    f.cache.reset(captured); f.cache.bind('s', 'slicer', loader); f.cache.request('s', 0, 2)
    assert.equal(loader.calls[0].signal.aborted, true); assert.equal(loader.calls.length, 2)
    loader.calls[0].resolve(window(0, 2, 10, 'old')); loader.calls[1].resolve(window(0, 2, 10, 'new')); await flush()
    assert.equal(f.cache.read('s', 0, 2).items[0].label, 'new0')
  })

  test('same-id loader replacement cancels an abort-ignoring promise without blocking the next loader', async () => {
    const f = fixture({ maxConcurrent: 1 }), old = pendingLoader(), current = pendingLoader()
    f.cache.bind('s', 'slicer', old); f.cache.request('s', 6, 2)
    f.cache.bind('s', 'slicer', current); f.cache.request('s', 6, 2)
    assert.equal(old.calls[0].signal.aborted, true); assert.equal(current.calls.length, 1)
    current.calls[0].resolve(window(6, 2, 20, 'new')); await flush()
    old.calls[0].resolve(window(6, 2, 20, 'old')); await flush()
    assert.deepEqual(f.cache.read('s', 6, 2).items.map(item => item.label), ['new6', 'new7'])
    assert.equal(f.cache.state('s').error, undefined)
  })

  test('repeated stable bind/request does not replace in-flight work or generate an update loop', async () => {
    let changes = 0
    const f = fixture({ onChange: () => changes++ }), loader = pendingLoader()
    f.cache.bind('s', 'slicer', loader); f.cache.request('s', 0, 2)
    f.cache.bind('s', 'slicer', loader); f.cache.request('s', 0, 2)
    assert.equal(loader.calls.length, 1); assert.equal(loader.calls[0].signal.aborted, false)
    loader.calls[0].resolve(window(0, 2)); await flush()
    const settled = changes
    for (let index = 0; index < 20; index++) { f.cache.bind('s', 'slicer', loader); f.cache.request('s', 0, 2) }
    assert.equal(changes, settled); assert.equal(loader.calls.length, 1)
  })

  test('retry retains an explicit scroll window and a stale finally cannot clear the replacement page token', async () => {
    const f = fixture({ maxConcurrent: 1 }), loader = pendingLoader()
    f.cache.bind('s', 'slicer', loader); f.cache.request('s', 8, 2)
    f.cache.retry('s')
    assert.deepEqual(loader.calls.map(call => call.start), [8, 8]); assert.equal(loader.calls[0].signal.aborted, true)
    loader.calls[0].resolve(window(8, 2, 20, 'old')); await flush()
    assert.equal(f.cache.state('s').pending, true)
    loader.calls[1].resolve(window(8, 2, 20, 'new')); await flush()
    assert.equal(f.cache.state('s').pending, false); assert.equal(f.cache.read('s', 8, 2).items[0].label, 'new8')
  })

  test('a replacement scroll cancels obsolete running and queued pages and loads only the new window', async () => {
    const f = fixture({ maxConcurrent: 1 }), loader = pendingLoader()
    f.cache.bind('s', 'slicer', loader); f.cache.request('s', 0, 6); f.cache.request('s', 10, 2)
    assert.deepEqual(loader.calls.map(call => call.start), [0, 10]); assert.equal(loader.calls[0].signal.aborted, true)
    loader.calls[1].resolve(window(10, 2)); loader.calls[0].resolve(window(0, 2)); await flush()
    assert.deepEqual(loader.calls.map(call => call.start), [0, 10])
    assert.equal(f.cache.read('s', 0, 2), undefined); assert.equal(f.cache.read('s', 10, 2).items[0].label, '10')
  })

  test('overlapping scroll preserves useful queued pages while removing the page outside the window', async () => {
    const f = fixture({ maxConcurrent: 1 }), loader = pendingLoader()
    f.cache.bind('s', 'slicer', loader); f.cache.request('s', 0, 6); f.cache.request('s', 2, 4)
    assert.deepEqual(loader.calls.map(call => call.start), [0, 2])
    loader.calls[1].resolve(window(2, 2)); await flush()
    assert.deepEqual(loader.calls.map(call => call.start), [0, 2, 4])
    loader.calls[2].resolve(window(4, 2)); await flush()
    assert.deepEqual(f.cache.read('s', 2, 4).items.map(item => item.label), ['2', '3', '4', '5'])
  })

  test('retain removal releases a slot and never allows a removed control to publish', async () => {
    const f = fixture({ maxConcurrent: 1 }), first = pendingLoader(), second = pendingLoader()
    f.cache.bind('a', 'slicer', first); f.cache.bind('b', 'slicer', second)
    f.cache.request('a', 0, 2); f.cache.request('b', 0, 2); assert.equal(second.calls.length, 0)
    f.cache.retain(new Set(['b'])); assert.equal(first.calls[0].signal.aborted, true); assert.equal(second.calls.length, 1)
    first.calls[0].resolve(window(0, 2)); second.calls[0].resolve(window(0, 2)); await flush()
    assert.deepEqual(f.cache.state('a'), { pending: false }); assert.equal(f.cache.read('b', 0, 2).items.length, 2)
  })

  test('scope disposal clears timers, cancels metadata and rejects late pages and rebind attempts', async () => {
    vi.useFakeTimers()
    const f = fixture(), loader = pendingLoader()
    f.cache.bind('s', 'slicer', loader); f.cache.bind('t', 'timeline', loader)
    f.cache.request('s', 0, 2); f.cache.request('t')
    f.cache.dispose(); f.cache.dispose()
    assert.equal(vi.getTimerCount(), 0); assert.equal(loader.calls.every(call => call.signal.aborted), true)
    for (const call of loader.calls) call.resolve(call.kind === 'metadata' ? metadata() : window(0, 2))
    await flush(); f.cache.reset(f.owner()); f.cache.bind('s', 'slicer', loader); f.cache.request('s')
    assert.deepEqual(f.cache.state('s'), { pending: false }); assert.equal(loader.calls.length, 2)
  })

  test('an owner guard failure on read cancels and drops data even before the host explicitly resets', async () => {
    const f = fixture(), loader = pendingLoader()
    f.cache.bind('s', 'slicer', loader); f.cache.request('s', 0, 2)
    f.live.historyGeneration++
    assert.deepEqual(f.cache.state('s'), { pending: false }); assert.equal(loader.calls[0].signal.aborted, true)
    loader.calls[0].resolve(window(0, 2)); await flush(); assert.equal(f.cache.read('s', 0, 2), undefined)
  })

  test('revoked read permission cancels queries, clears cached captions and requires an explicit retry', async () => {
    const f = fixture(), loader = pendingLoader(); let allowed = true
    loader.assertCurrent = () => { if (!allowed) throw Object.assign(new Error('read permission revoked'), { code: 'permission-denied' }) }
    f.cache.bind('s', 'slicer', loader); f.cache.request('s', 0, 2)
    allowed = false; assert.equal(f.cache.state('s').errorCode, 'permission-denied')
    assert.equal(loader.calls[0].signal.aborted, true); assert.equal(f.cache.read('s', 0, 2), undefined)
    loader.calls[0].resolve(window(0, 2)); await flush()
    allowed = true; f.cache.request('s', 0, 2); assert.equal(loader.calls.length, 1)
    f.cache.retry('s'); loader.calls[1].resolve(window(0, 2)); await flush()
    assert.equal(f.cache.state('s').error, undefined); assert.equal(f.cache.read('s', 0, 2).items.length, 2)
  })

  test('a failed sibling page cancels other work and cannot expose a partial successful window', async () => {
    const f = fixture(), loader = pendingLoader()
    f.cache.bind('s', 'slicer', loader); f.cache.request('s', 0, 4)
    loader.calls[0].resolve(window(0, 2)); await flush()
    loader.calls[1].reject(new Error('query crashed')); await flush()
    assert.equal(f.cache.state('s').error, 'query crashed'); assert.equal(f.cache.state('s').total, undefined)
    assert.equal(f.cache.read('s', 0, 2), undefined)
    f.cache.retry('s'); assert.deepEqual(loader.calls.slice(2).map(call => call.start), [0, 2])
  })

  test.each(['total', 'caption'])('inconsistent %s between pages fails the entire entry', async kind => {
    const f = fixture(), loader = pendingLoader()
    f.cache.bind('s', 'slicer', loader); f.cache.request('s', 0, 4)
    loader.calls[0].resolve(window(0, 2, 10)); await flush()
    const result = window(2, 2, kind === 'total' ? 11 : 10)
    if (kind === 'caption') result.items[0].label = '0'
    loader.calls[1].resolve(result); await flush()
    assert.equal(f.cache.state('s').errorCode, 'SLICER_CANVAS_INVALID_RESULT'); assert.equal(f.cache.read('s', 0, 2), undefined)
  })

  test('LRU removes the least recently read page outside the new window', async () => {
    const f = fixture({ maxCachedMembers: 4 }), loader = pendingLoader()
    f.cache.bind('s', 'slicer', loader)
    f.cache.request('s', 0, 2); loader.calls[0].resolve(window(0, 2)); await flush()
    f.cache.request('s', 2, 2); loader.calls[1].resolve(window(2, 2)); await flush()
    assert.ok(f.cache.read('s', 0, 2))
    f.cache.request('s', 4, 2); loader.calls[2].resolve(window(4, 2)); await flush()
    assert.ok(f.cache.read('s', 0, 2)); assert.equal(f.cache.read('s', 2, 2), undefined); assert.ok(f.cache.read('s', 4, 2))
  })

  test('an older visible window in another control remains pinned when the first control scrolls', async () => {
    const f = fixture({ maxCachedMembers: 4 }), a = pendingLoader(), b = pendingLoader()
    f.cache.bind('a', 'slicer', a); f.cache.bind('b', 'slicer', b)
    f.cache.request('a', 0, 2); f.cache.request('b', 0, 2)
    b.calls[0].resolve(window(0, 2)); a.calls[0].resolve(window(0, 2)); await flush()
    f.cache.request('a', 2, 2); a.calls[1].resolve(window(2, 2)); await flush()
    assert.ok(f.cache.read('b', 0, 2)); assert.ok(f.cache.read('a', 2, 2)); assert.equal(f.cache.read('a', 0, 2), undefined)
  })

  test('too many simultaneous pinned windows fail visibly and retry succeeds after another control is removed', async () => {
    const f = fixture({ maxCachedMembers: 2 }), a = pendingLoader(), b = pendingLoader()
    f.cache.bind('a', 'slicer', a); f.cache.bind('b', 'slicer', b)
    f.cache.request('a', 0, 2); a.calls[0].resolve(window(0, 2)); await flush()
    f.cache.request('b', 0, 2); b.calls[0].resolve(window(0, 2)); await flush()
    assert.equal(f.cache.state('b').errorCode, 'SLICER_CANVAS_MEMORY_LIMIT'); assert.ok(f.cache.read('a', 0, 2))
    f.cache.retain(new Set(['b'])); f.cache.retry('b'); b.calls[1].resolve(window(0, 2)); await flush()
    assert.ok(f.cache.read('b', 0, 2))
  })

  test('metadata is included in the shared payload budget and released on removal', async () => {
    const f = fixture({ memoryBudgetBytes: 1400 }), loader = pendingLoader()
    f.cache.bind('t1', 'timeline', loader); f.cache.bind('t2', 'timeline', loader); f.cache.bind('s', 'slicer', loader)
    f.cache.request('t1'); f.cache.request('t2')
    loader.calls[0].resolve(metadata()); loader.calls[1].resolve(metadata()); await flush()
    assert.ok(f.cache.state('t1').metadata); assert.ok(f.cache.state('t2').metadata)
    f.cache.request('s', 0, 2); loader.calls[2].resolve(window(0, 2)); await flush()
    assert.equal(f.cache.state('s').errorCode, 'SLICER_CANVAS_MEMORY_LIMIT')
    f.cache.retain(new Set(['s'])); f.cache.retry('s'); loader.calls[3].resolve(window(0, 2)); await flush()
    assert.ok(f.cache.read('s', 0, 2))
  })

  test('oversized captions and metadata cannot bypass the cache memory admission', async () => {
    for (const kind of ['slicer', 'timeline']) {
      const f = fixture({ memoryBudgetBytes: 500 }), loader = pendingLoader()
      f.cache.bind('s', kind, loader); f.cache.request('s', 0, 2)
      loader.calls[0].resolve(kind === 'timeline' ? metadata('x'.repeat(1000)) : window(0, 2, 10, 'x'.repeat(1000)))
      await flush(); assert.equal(f.cache.state('s').errorCode, 'SLICER_CANVAS_MEMORY_LIMIT')
      assert.equal(f.cache.state('s').metadata, undefined); assert.equal(f.cache.state('s').total, undefined)
    }
  })

  test('a timeline without a reliable range state fails rather than being silently treated as empty', async () => {
    const f = fixture(), loader = pendingLoader()
    f.cache.bind('t', 'timeline', loader); f.cache.request('t')
    loader.calls[0].resolve({ fieldId: 'date', name: 'Date', ready: true }); await flush()
    assert.equal(f.cache.state('t').errorCode, 'SLICER_CANVAS_INVALID_RESULT')
  })

  test('callers cannot mutate retained member values, arrays or nested timeline metadata', async () => {
    const f = fixture(), loader = pendingLoader(), raw = window(0, 2), meta = metadata()
    f.cache.bind('s', 'slicer', loader); f.cache.bind('t', 'timeline', loader)
    f.cache.request('s', 0, 2); f.cache.request('t')
    loader.calls[0].resolve(raw); loader.calls[1].resolve(meta); await flush()
    raw.items[0].label = 'caller'; raw.items[1].value.value = 99; meta.timeline.minDate = 100
    const read = f.cache.read('s', 0, 2), state = f.cache.state('t')
    read.items[0].label = 'reader'; read.items[1].value.value = 100; read.items.pop()
    state.metadata.timeline.maxDate = 0; state.metadata.dateGroup.excelLike.autoStart = false
    assert.deepEqual(f.cache.read('s', 0, 2).items.map(item => [item.label, item.value.value]), [['0', 0], ['1', 1]])
    assert.equal(f.cache.state('t').metadata.timeline.minDate, -2.25)
    assert.equal(f.cache.state('t').metadata.timeline.maxDate, 45000.75)
    assert.equal(f.cache.state('t').metadata.dateGroup.excelLike.autoStart, true)
  })

  test('queue pressure fails one entry without cancelling another control and without automatic retry', async () => {
    const f = fixture({ maxConcurrent: 1, maxQueuedTasks: 1 }), a = pendingLoader(), b = pendingLoader()
    f.cache.bind('a', 'slicer', a); f.cache.bind('b', 'slicer', b)
    f.cache.request('a', 0, 2); f.cache.request('b', 0, 4)
    assert.equal(a.calls[0].signal.aborted, false); assert.equal(b.calls.length, 0)
    assert.equal(f.cache.state('b').errorCode, 'SLICER_CANVAS_QUEUE_FULL')
    f.cache.request('b', 0, 2); assert.equal(b.calls.length, 0)
    a.calls[0].resolve(window(0, 2)); await flush()
    f.cache.request('b', 0, 2); assert.equal(b.calls.length, 0)
  })

  test('queued deadlines count from admission and timed-out work immediately frees a slot', async () => {
    vi.useFakeTimers()
    const f = fixture({ maxConcurrent: 1, timeoutMs: 20 }), a = pendingLoader(), b = pendingLoader()
    f.cache.bind('a', 'slicer', a); f.cache.bind('b', 'slicer', b)
    f.cache.request('a', 0, 2); await vi.advanceTimersByTimeAsync(5); f.cache.request('b', 0, 2)
    await vi.advanceTimersByTimeAsync(15)
    assert.equal(f.cache.state('a').errorCode, 'SLICER_CANVAS_TIMEOUT'); assert.equal(a.calls[0].signal.aborted, true)
    assert.equal(b.calls.length, 1)
    b.calls[0].resolve(window(0, 2)); await flush(); assert.ok(f.cache.read('b', 0, 2))
    a.calls[0].resolve(window(0, 2)); await flush(); assert.equal(f.cache.read('a', 0, 2), undefined)
    f.cache.dispose(); assert.equal(vi.getTimerCount(), 0)
  })

  test('tail and empty windows are published with the actual total and a final change notification', async () => {
    let changes = 0
    const f = fixture({ onChange: () => changes++ }), loader = pendingLoader()
    f.cache.bind('s', 'slicer', loader); f.cache.request('s', 3, 2)
    loader.calls[0].resolve(window(2, 2, 5)); loader.calls[1].resolve(window(4, 2, 5)); await flush()
    assert.deepEqual(f.cache.read('s', 3, 2).items.map(item => item.label), ['3', '4'])
    f.cache.bind('empty', 'slicer', loader); f.cache.request('empty', 20, 2)
    const before = changes
    loader.calls[2].resolve(window(20, 2, 0)); await flush()
    assert.equal(changes > before, true); assert.deepEqual(f.cache.read('empty', 0, 2), { start: 0, total: 0, items: [] })
    assert.equal(f.cache.state('empty').pending, false)
  })

  test.each([{ pageSize: 201 }, { maxConcurrent: 33 }, { maxCachedMembers: 1, pageSize: 2 },
    { maxQueuedTasks: 0 }, { memoryBudgetBytes: 0 }, { timeoutMs: Infinity }])(
    'invalid budget %j is rejected without scheduling', options => assert.throws(() => new SlicerCanvasDataCache(options), /预算/))

  test('invalid or over-budget windows cannot trigger an unbounded queue or read allocation', () => {
    const f = fixture(), loader = pendingLoader()
    f.cache.bind('s', 'slicer', loader)
    f.cache.request('s', Number.MAX_SAFE_INTEGER, 2)
    assert.equal(loader.calls.length, 0); assert.equal(f.cache.state('s').errorCode, 'SLICER_CANVAS_INVALID_WINDOW')
    assert.throws(() => f.cache.read('s', 0, Number.MAX_SAFE_INTEGER), /窗口/)
  })
})

describe('slicer canvas data validation', () => {
  // Deferred DTO contracts. These tests exercise retained presentation validation,
  // not a second membership authority or any production computation fallback.
  const item = (value, label = String(value.type === 'blank' ? '' : value.value), extra = {}) =>
    ({ key: getRecordValueKey(value), value, label, hasData: true, ...extra })
  const metadata = () => ({ fieldId: 'field', name: 'Date', ready: true, timeline: { minDate: -2.25, maxDate: 45000.5, interactive: true } })
  const invalid = error => error?.code === 'SLICER_CANVAS_INVALID_RESULT'
  const budget = error => error?.code === 'SLICER_CANVAS_MEMORY_LIMIT'

  test('all six raw types remain distinct and Canvas captions retain exact UTF-16', () => {
    const items = [{ type: 'blank' }, { type: 'string', value: '1' }, { type: 'number', value: 1 }, { type: 'date', value: 1 },
      { type: 'boolean', value: true }, { type: 'error', value: '#N/A' }].map((value, index) => item(value, index === 1 ? '\ud800\0😀' : `caption-${index}`))
    const result = readSlicerCanvasWindow({ total: 6, items }, 0, 6, 10000)
    assert.deepEqual(result.window, { total: 6, items }); assert.equal(new Set(result.window.items.map(item => item.key)).size, 6)
    assert.equal(result.window.items[1].label, '\ud800\0😀'); assert.equal(result.bytes > 0, true)
  })

  test('different captions may share the same typed key while checked and partial flags stay distinct', () => {
    const raw = { type: 'date', value: 100 }
    const items = [item(raw, '100', { selected: false, partial: true }), item(raw, '1900-04-09', { selected: true, partial: false })]
    assert.deepEqual(readSlicerCanvasWindow({ total: 2, items }, 0, 2, 10000).window.items, items)
  })

  test('a validated member array owns fresh values and preserves absent optional flags', () => {
    const raw = { total: 1, items: [item({ type: 'string', value: 'source' })] }
    const result = readSlicerCanvasWindow(raw, 0, 2, 10000)
    result.window.items[0].value.value = 'changed'; result.window.items[0].label = 'changed'
    assert.equal(raw.items[0].value.value, 'source'); assert.equal(raw.items[0].label, 'source')
    assert.equal(Object.hasOwn(result.window.items[0], 'selected'), false); assert.equal(Object.hasOwn(result.window.items[0], 'partial'), false)
  })

  test.each([
    null, { total: -1, items: [] }, { total: NaN, items: [] }, { total: Number.MAX_SAFE_INTEGER + 1, items: [] },
    { total: 2, items: null }, { total: 2, items: [item({ type: 'number', value: 1 })] },
    { total: 2, items: Array(2) }, { total: 1, items: [item({ type: 'number', value: 1 }), item({ type: 'number', value: 2 })] },
    { total: 1, items: [item({ type: 'number', value: 1 }, 'one', { key: 'wrong' })] },
    { total: 1, items: [item({ type: 'number', value: 1 }, 'one', { hasData: 1 })] },
    { total: 1, items: [item({ type: 'number', value: 1 }, 'one', { selected: 'yes' })] },
    { total: 1, items: [item({ type: 'number', value: 1 }, 'one', { selected: true, partial: true })] },
    { total: 1, items: [{ key: '[]', value: { type: 'number', value: Infinity }, label: 'x', hasData: true }] },
    { total: 1, items: [{ key: '[]', value: { type: 'blank', value: null }, label: 'x', hasData: true }] },
    { total: 2, items: [item({ type: 'number', value: 1 }, 'same'), item({ type: 'number', value: 2 }, 'same')] },
  ])('malformed member window %j is rejected with the result code', input => {
    assert.throws(() => readSlicerCanvasWindow(input, 0, 2, 10000), invalid)
  })

  test('tail windows, empty sources and reads after the source end have complete lengths', () => {
    assert.deepEqual(readSlicerCanvasWindow({ total: 3, items: [item({ type: 'number', value: 2 })] }, 2, 2, 10000).window.items.length, 1)
    assert.deepEqual(readSlicerCanvasWindow({ total: 0, items: [] }, 0, 2, 10000).window, { total: 0, items: [] })
    assert.deepEqual(readSlicerCanvasWindow({ total: 3, items: [] }, 9, 2, 10000).window, { total: 3, items: [] })
  })

  test('metadata bounds, date grouping and nested copies retain fractional and negative serial dates', () => {
    const input = { ...metadata(), dateGroup: { type: 3, dateType: 'date', excelLike: { unit: 'day', autoStart: true, autoEnd: false } } }
    const result = readSlicerCanvasMetadata(input, 10000), copied = copySlicerCanvasMetadata(result.metadata)
    copied.timeline.minDate = 0; copied.dateGroup.excelLike.autoEnd = true
    assert.deepEqual(result.metadata, input); assert.equal(input.timeline.minDate, -2.25)
    assert.equal(input.dateGroup.excelLike.autoEnd, false)
    const empty = { fieldId: 'field', name: '', ready: true, timeline: { interactive: false } }
    assert.deepEqual(readSlicerCanvasMetadata(empty, 10000).metadata, empty)
  })

  test.each([
    null, { ...metadata(), fieldId: '' }, { ...metadata(), name: 1 }, { ...metadata(), ready: false },
    { ...metadata(), timeline: { interactive: true } }, { ...metadata(), timeline: { minDate: 2, interactive: true } },
    { ...metadata(), timeline: { minDate: 2, maxDate: 1, interactive: true } },
    { ...metadata(), timeline: { minDate: NaN, maxDate: 3, interactive: true } },
    { ...metadata(), timeline: { minDate: 0, maxDate: 3, interactive: 'yes' } },
    { ...metadata(), dateGroup: { type: 2, dateType: 'month' } },
    { ...metadata(), dateGroup: { type: 3, dateType: 'day' } },
    { ...metadata(), dateGroup: { type: 3, dateType: 'month', excelLike: { unit: 'year', autoStart: true, autoEnd: true } } },
    { ...metadata(), dateGroup: { type: 3, dateType: 'month', excelLike: { unit: 'month', autoStart: 'yes', autoEnd: true } } },
  ])('malformed source metadata %j is rejected without a fabricated empty timeline', input => {
    assert.throws(() => readSlicerCanvasMetadata(input, 10000), invalid)
  })

  test('member and metadata byte admission includes long text and array/object overhead', () => {
    const long = 'x'.repeat(1000)
    assert.throws(() => readSlicerCanvasWindow({ total: 1, items: [item({ type: 'string', value: long })] }, 0, 2, 500), budget)
    assert.throws(() => readSlicerCanvasWindow({ total: 0, items: [] }, 0, 2, 47), budget)
    assert.throws(() => readSlicerCanvasMetadata({ ...metadata(), name: long }, 500), budget)
  })

  test.each([[-1, 2], [0, 0], [0, 9], [0.5, 2], [Number.MAX_SAFE_INTEGER, 2], [0, Infinity]])(
    'invalid request start=%s count=%s is rejected before allocation', (start, count) => {
      assert.throws(() => assertSlicerCanvasWindow(start, count, 8), error => error?.code === 'SLICER_CANVAS_INVALID_WINDOW')
    })

  test('negative zero uses the canonical raw key without changing fractional date values', () => {
    const items = [item({ type: 'number', value: -0 }, 'zero'), item({ type: 'date', value: -2.25 }, 'fraction')]
    const result = readSlicerCanvasWindow({ total: 2, items }, 0, 2, 10000).window
    assert.equal(Object.is(result.items[0].value.value, -0), false); assert.equal(result.items[1].value.value, -2.25)
  })
})

describe('slicer canvas scroll', () => {
  // Deferred scrollbar coordinate/preview contracts. Native Slider events, cancellation and focus require the browser draft.
  const context = workbook => ({ unitId: workbook.id, sheetId: 'data', revision: 7, userId: 'local-user',
    viewport: { width: 1100, height: 750, zoom: 1.25, scrollLeft: 30, scrollTop: 20 } })
  const matrices = [
    ['rotation', { a: 0, b: 1, c: -1, d: 0, e: 700, f: 80 }],
    ['reflection', { a: -1, b: .25, c: .2, d: 1, e: 700, f: 80 }],
    ['shear', { a: 1, b: .4, c: .3, d: 1, e: 150, f: 80 }],
  ]
  function fixture(id, matrix) {
    const workbook = slicerDrawingWorkbook({ scrollable: true }), model = workbook.slicers.find(control => control.id === id)
    updateSlicerPresentation(model, { columnCount: id === 's' ? 2 : 1, anchorType: 'none',
      drawingGeometry: { ...model.drawingGeometry, matrix } }, workbook)
    const grid = new SpreadsheetGeometry(toExcelWorkbookView(workbook).sheets[0]), controls = slicerDrawingControls(workbook)
    return { workbook, grid, controls, layout: slicerObjectLayouts(grid, controls, false).find(layout => layout.id === id) }
  }
  const world = (layout, point) => drawingAffinePoint(layout.matrix, point.x, point.y)
  const center = rect => ({ x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 })
  function pointOnTrack(layout, fraction) {
    const track = layout.scrollbar
    return world(layout, layout.model.type === 'timeline' ? { x: track.x + track.width * fraction, y: track.y + track.height / 2 }
      : { x: track.x + track.width / 2, y: track.y + track.height * fraction })
  }
  for (const [name, matrix] of matrices) for (const id of ['s', 't']) test(`${name} ${id} track and thumb scrolling use local axes and native step units`, () => {
    const f = fixture(id, matrix), layout = f.layout, before = structuredClone(f.workbook), step = id === 's' ? 2 : 1
    assert.ok(layout.maxScrollOffset > 0)
    const start = world(layout, center(layout.scrollThumb)), gesture = captureSlicerCanvasGesture(layout, start, context(f.workbook))
    const expected = Math.min(layout.maxScrollOffset, Math.round(layout.maxScrollOffset * .75 / step) * step)
    assert.equal(slicerCanvasScrollOffset(gesture, pointOnTrack(layout, .75), 'track'), expected)
    assert.equal(slicerCanvasScrollOffset(gesture, pointOnTrack(layout, -1), 'track'), 0)
    assert.equal(slicerCanvasScrollOffset(gesture, pointOnTrack(layout, 2), 'track'), layout.maxScrollOffset)
    const local = center(layout.scrollThumb), travel = id === 't' ? layout.scrollbar.width - layout.scrollThumb.width : layout.scrollbar.height - layout.scrollThumb.height
    const end = world(layout, { x: local.x + (id === 't' ? travel * .4 : 0), y: local.y + (id === 's' ? travel * .4 : 0) })
    assert.equal(slicerCanvasScrollOffset(gesture, end, 'thumb'), Math.min(layout.maxScrollOffset, Math.round(layout.maxScrollOffset * .4 / step) * step))
    assert.deepEqual(f.workbook, before)
  })

  for (const id of ['s', 't']) test(`${id} preview changes its visible window while keeping the captured author and cancel restoration`, () => {
    const f = fixture(id, matrices[2][1]), before = structuredClone(f.workbook), layout = f.layout,
      gesture = captureSlicerCanvasGesture(layout, world(layout, center(layout.scrollThumb)), context(f.workbook)),
      offset = Math.min(8, layout.maxScrollOffset), previews = new Map([[`${layout.model.type}:${id}`, offset]])
    const preview = slicerObjectLayouts(f.grid, f.controls, false, 'zh-CN', undefined, previews).find(layout => layout.id === id)
    assert.equal(preview.scrollOffset, offset); assert.equal(canResumeSlicerCanvasGesture(gesture, preview, context(f.workbook)), true)
    assert.notDeepEqual(id === 's' ? preview.items : preview.periods, id === 's' ? layout.items : layout.periods)
    const restored = slicerObjectLayouts(f.grid, f.controls, false, 'zh-CN', undefined, new Map()).find(layout => layout.id === id)
    assert.equal(restored.scrollOffset, layout.scrollOffset); assert.deepEqual(f.workbook, before)
    assert.equal(canResumeSlicerCanvasGesture(gesture, preview, { ...context(f.workbook), revision: 8 }), false)
  })

  test('timeline scrollbar units convert back to dates from the real multi-month Pivot source', () => {
    const f = fixture('t', matrices[2][1]), items = f.controls.find(control => control.model.id === 't').items
    const first = timelineSerialAtOffset(items, 'month', false, 0), second = timelineSerialAtOffset(items, 'month', false, 1)
    assert.equal(first, 45306); assert.equal(second, 45323)
    assert.equal(timelineSerialAtOffset([], 'month', false, 1), undefined)
  })

  test('a source that fits in one window has no effective scroll movement', () => {
    const workbook = slicerDrawingWorkbook(), grid = new SpreadsheetGeometry(toExcelWorkbookView(workbook).sheets[0])
    const layout = slicerObjectLayouts(grid, slicerDrawingControls(workbook), false).find(layout => layout.id === 's'), start = world(layout, center(layout.rect))
    assert.equal(layout.maxScrollOffset, 0)
    assert.equal(slicerCanvasScrollOffset(captureSlicerCanvasGesture(layout, start, context(workbook)), start, 'thumb'), 0)
  })
})
