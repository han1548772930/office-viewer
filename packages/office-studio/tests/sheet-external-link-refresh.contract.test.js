import assert from 'node:assert/strict'
import { test, vi } from 'vitest'
import { WorkbookExternalLinkRefresh } from '../src/features/sheet-workbench/sheet-external-link-refresh.ts'
import { registerExternalLinkRefreshGuard, registerWorkbookExternalLinkRefresh } from '../src/api/sheet-external-link-refresh.ts'
import { EventHub } from '../src/api/events.ts'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { EXTERNAL_LINK_PATH_TYPE } from '../src/domain/sheet-external-links.ts'
import { ref, shallowRef } from 'vue'

const target = (unitId, owner, key = 'authorized') => ({ unitId, owner, key })

test('periodic external links keep their deadline across edits, serialize units, and rearm after completion', async () => {
  vi.useFakeTimers()
  const owner = {}, calls = [], states = []
  let finish
  const refresh = new WorkbookExternalLinkRefresh({ busy: () => false, state: state => states.push(state),
    refresh: value => { calls.push(value.unitId); return new Promise(resolve => { finish = resolve }) },
  })
  try {
    refresh.synchronize([target('a', owner), target('b', owner)])
    await vi.advanceTimersByTimeAsync(20_000)
    refresh.synchronize([target('a', owner), target('b', owner)])
    await vi.advanceTimersByTimeAsync(10_000)
    assert.deepEqual(calls, ['a'])
    await vi.advanceTimersByTimeAsync(60_000)
    assert.deepEqual(calls, ['a'], 'an in-flight source cannot create overlapping refresh rounds')
    finish(true); await vi.advanceTimersByTimeAsync(0)
    assert.deepEqual(calls, ['a', 'b'])
    finish(false); await vi.advanceTimersByTimeAsync(0)
    assert.deepEqual(states.map(state => [state.unitId, state.status]), [['a', 'running'], ['a', 'updated'], ['b', 'running'], ['b', 'unchanged']])
    await vi.advanceTimersByTimeAsync(29_999); assert.equal(calls.length, 2)
    await vi.advanceTimersByTimeAsync(1); assert.deepEqual(calls, ['a', 'b', 'a'])
    refresh.dispose(); finish(true); await vi.advanceTimersByTimeAsync(60_000)
    assert.equal(calls.length, 3)
  } finally { refresh.dispose(); vi.useRealTimers() }
})

test('provider replacement, access revocation and closing cancel the old source without blocking other units', async () => {
  vi.useFakeTimers()
  const owner = {}, replacement = {}, states = [], requests = []
  const refresh = new WorkbookExternalLinkRefresh({ busy: id => id === 'manual', state: state => states.push(state),
    refresh: (value, signal) => {
      requests.push({ ...value, signal })
      if (value.unitId === 'other') return Promise.resolve(true)
      return new Promise((_, reject) => signal.addEventListener('abort', () => reject(signal.reason), { once: true }))
    },
  }, 100)
  try {
    refresh.synchronize([target('manual', owner), target('a', owner), target('other', owner)])
    await vi.advanceTimersByTimeAsync(100)
    assert.deepEqual(requests.map(value => value.unitId), ['a'])
    refresh.synchronize([target('a', replacement), target('other', owner)])
    await vi.advanceTimersByTimeAsync(0)
    assert.equal(requests[0].signal.aborted, true)
    assert.deepEqual(states.map(state => state.status), ['running', 'cancelled', 'running', 'updated'])
    await vi.advanceTimersByTimeAsync(100)
    assert.equal(requests.at(-1).owner, replacement)
    refresh.synchronize([])
    await vi.advanceTimersByTimeAsync(0)
    assert.equal(requests.at(-1).signal.aborted, true)
    const length = requests.length
    await vi.advanceTimersByTimeAsync(1000); assert.equal(requests.length, length)
  } finally { refresh.dispose(); vi.useRealTimers() }
})

test('failed sources preserve the queue and can retry, while interval zero owns no timers', async () => {
  vi.useFakeTimers()
  const states = [], owner = {}
  let fail = true
  const host = { busy: () => false, state: state => states.push(state), refresh: async () => {
    if (fail) throw new Error('source unavailable')
    return false
  } }
  const refresh = new WorkbookExternalLinkRefresh(host, 100), disabled = new WorkbookExternalLinkRefresh(host, 0)
  try {
    disabled.synchronize([target('disabled', owner)]); assert.equal(vi.getTimerCount(), 0)
    refresh.synchronize([target('a', owner)])
    await vi.advanceTimersByTimeAsync(100)
    assert.deepEqual(states.at(-1), { unitId: 'a', status: 'failed', error: 'source unavailable' })
    fail = false; await vi.advanceTimersByTimeAsync(100)
    assert.equal(states.at(-1).status, 'unchanged')
  } finally { refresh.dispose(); disabled.dispose(); vi.useRealTimers() }
})

test('automatic commands require current sources and update policy, and defer to every editor input guard', async () => {
  vi.useFakeTimers()
  const model = shallowRef({ ...createBlankWorkbook(), id: 'automatic', externalLinks: { updateMode: 'userSet', links: [
    { relationshipId: 'rId1', relationships: [{ id: 'rId1', kind: EXTERNAL_LINK_PATH_TYPE, target: 'allowed.xlsx' }],
      sheetNames: ['Source'], definedNames: [], sheets: [] },
  ] } }), resolver = shallowRef(), composing = ref(false), calls = []
  const api = {
    get authority() { return api }, events: new EventHub(), currentUserId: 'local-user', isDisposed: false, isReadOnly: false,
    get workbookExternalLinkSourceResolver() { return resolver.value },
    getWorkbookIds: () => model.value ? [model.value.id] : [], getWorkbookModel: () => model.value,
    getWorkbookRevision: () => 0, getWorkbookProtectionPermissionGeneration: () => 0,
    assertContentReadAllowed() {}, publishObserverEvent(name, data) { api.events.emit(name, data()) },
    async executeCommand(id, params) { calls.push({ id, params }); return false },
  }
  const registration = registerWorkbookExternalLinkRefresh(api, () => false, 100)
  const guard = registerExternalLinkRefreshGuard(api, 'automatic', () => composing.value)
  try {
    assert.equal(vi.getTimerCount(), 0)
    resolver.value = () => undefined
    assert.equal(vi.getTimerCount(), 0, 'a provider does not enable an authored prompt policy')
    model.value = { ...model.value, externalLinks: { ...model.value.externalLinks, updateMode: 'always' } }
    assert.equal(vi.getTimerCount(), 1)
    composing.value = true; await vi.advanceTimersByTimeAsync(1000)
    assert.equal(calls.length, 0, 'IME and unfinished drafts are not committed by refresh')
    composing.value = false; await vi.advanceTimersByTimeAsync(100)
    assert.equal(calls.length, 1)
    assert.deepEqual(calls[0].params, { unitId: 'automatic', kind: 'refreshResolved', expectedRevision: 0 })
    resolver.value = undefined; assert.equal(vi.getTimerCount(), 0)
    resolver.value = () => undefined; assert.equal(vi.getTimerCount(), 1)
    model.value = undefined; assert.equal(vi.getTimerCount(), 0)
  } finally { guard.dispose(); registration.dispose(); vi.useRealTimers() }
})
