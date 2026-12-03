import assert from 'node:assert/strict'
import { MessageChannel as RealMessageChannel } from 'node:worker_threads'
import { afterEach, test, vi } from 'vitest'
import { yieldHostTask } from '../src/platform/host-task-yield.ts'
import { workbookPreparationSlice } from '../src/services/workbook-preparation-slice.ts'

afterEach(() => { vi.restoreAllMocks(); vi.unstubAllGlobals(); vi.useRealTimers() })

function observeChannels() {
  const channels = []
  vi.stubGlobal('MessageChannel', class {
    constructor() {
      const channel = new RealMessageChannel()
      channels.push({ channel, close1: vi.spyOn(channel.port1, 'close'), close2: vi.spyOn(channel.port2, 'close') })
      return channel
    }
  })
  return channels
}

test('supported scheduler yields with its native owner and waits for the host continuation', async () => {
  let resume, completed = false
  const scheduler = { yield() {
    assert.equal(this, scheduler)
    return new Promise(resolve => { resume = resolve })
  } }
  vi.stubGlobal('scheduler', scheduler)
  const channels = observeChannels()
  const pending = yieldHostTask().then(() => { completed = true })
  await Promise.resolve()
  assert.equal(completed, false); assert.equal(channels.length, 0)
  resume(); await pending
  assert.equal(completed, true)
})

test('a rejected or throwing scheduler propagates its owner failure without scheduling another task', async () => {
  for (const synchronous of [false, true]) {
    const failure = new Error('Host owner cancelled')
    vi.stubGlobal('scheduler', { yield() { if (synchronous) throw failure; return Promise.reject(failure) } })
    const channels = observeChannels()
    await assert.rejects(yieldHostTask(), error => error === failure)
    assert.equal(channels.length, 0)
  }
})

test('an unsupported scheduler uses a real MessageChannel task and releases both ports', async () => {
  vi.stubGlobal('scheduler', { postTask() { throw new Error('Unsupported yield must use the task fallback') } })
  const channels = observeChannels()
  let completed = false
  const pending = yieldHostTask().then(() => { completed = true })
  await Promise.resolve()
  assert.equal(completed, false)
  await pending
  assert.equal(channels.length, 1)
  assert.equal(channels[0].close1.mock.calls.length, 1)
  assert.equal(channels[0].close2.mock.calls.length, 1)
  assert.equal(channels[0].channel.port1.onmessage, null)
})

test('concurrent fallback yields have independent task and port ownership', async () => {
  vi.stubGlobal('scheduler', undefined)
  const channels = observeChannels(), completed = []
  await Promise.all([yieldHostTask().then(() => { completed.push('first') }),
    yieldHostTask().then(() => { completed.push('second') })])
  assert.deepEqual(completed.sort(), ['first', 'second'])
  assert.equal(channels.length, 2)
  assert.notEqual(channels[0].channel, channels[1].channel)
  for (const entry of channels) {
    assert.equal(entry.close1.mock.calls.length, 1)
    assert.equal(entry.close2.mock.calls.length, 1)
  }
})

for (const mode of ['posting', 'message']) test(`fallback ${mode} failures reject and release every owned port`, async () => {
  vi.stubGlobal('scheduler', undefined)
  let channel
  const failure = new Error('Task posting rejected')
  vi.stubGlobal('MessageChannel', class {
    constructor() {
      channel = this
      this.port1 = { close: vi.fn(), onmessage: null, onmessageerror: null }
      this.port2 = { close: vi.fn(), postMessage() { if (mode === 'posting') throw failure } }
    }
  })
  const pending = yieldHostTask()
  if (mode === 'message') channel.port1.onmessageerror()
  await assert.rejects(pending, mode === 'posting' ? error => error === failure : /could not resume/)
  assert.equal(channel.port1.close.mock.calls.length, 1)
  assert.equal(channel.port2.close.mock.calls.length, 1)
  assert.equal(channel.port1.onmessage, null)
  assert.equal(channel.port1.onmessageerror, null)
})

test('hosts without Scheduler or MessageChannel retain an asynchronous timer fallback', async () => {
  vi.stubGlobal('scheduler', undefined); vi.stubGlobal('MessageChannel', undefined)
  vi.useFakeTimers()
  let completed = false
  const pending = yieldHostTask().then(() => { completed = true })
  await Promise.resolve(); assert.equal(completed, false)
  await vi.runAllTimersAsync(); await pending
  assert.equal(completed, true)
})

test('a stale slice rejects before scheduling any new host work', async () => {
  let stale = false
  const failure = new Error('Workbook became stale'), yieldWork = vi.fn(async () => {})
  vi.stubGlobal('scheduler', { yield: yieldWork })
  const slice = workbookPreparationSlice({ check() { if (stale) throw failure } })
  stale = true
  await assert.rejects(slice.yield(), error => error === failure)
  assert.equal(yieldWork.mock.calls.length, 0)
})

test('owner cancellation during a host continuation rejects before the next preparation slice', async () => {
  let stale = false, resume, checks = 0
  const failure = new Error('Workbook owner cancelled during host work')
  vi.stubGlobal('scheduler', { yield: () => new Promise(resolve => { resume = resolve }) })
  const slice = workbookPreparationSlice({ check() { checks++; if (stale) throw failure } })
  const pending = slice.yield()
  stale = true; resume()
  await assert.rejects(pending, error => error === failure)
  assert.ok(checks >= 3)
})
