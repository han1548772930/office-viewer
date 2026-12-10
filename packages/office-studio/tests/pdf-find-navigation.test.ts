import { effectScope, ref } from 'vue'
import { expect, test, vi } from 'vitest'
import type { FPdf } from '../src/api/pdf-facade.ts'
import { firstPdfFindHit, usePdfFind } from '../src/components/pdf/use-pdf-find.ts'

test('PDF find starts at the current page or the next page in the requested direction', () => {
  const pages = ['page-4', 'page-1', 'page-3', 'page-2', 'last'].map(id => ({ id }))
  const matches = ['page-1', 'page-1', 'page-2', 'page-2'].map(pageId => ({ pageId }))
  expect(firstPdfFindHit(matches, pages, 'page-3', 1)).toBe(2)
  expect(firstPdfFindHit(matches, pages, 'page-3', -1)).toBe(1)
  expect(firstPdfFindHit(matches, pages, 'page-2', 1)).toBe(2)
  expect(firstPdfFindHit(matches, pages, 'page-2', -1)).toBe(3)
  expect(firstPdfFindHit(matches, pages, 'page-4', -1)).toBe(3)
  expect(firstPdfFindHit(matches, pages, 'last', 1)).toBe(0)
})

test('PDF find commits the hit index only after accepted navigation and rejects reentrant results', async () => {
  vi.useFakeTimers()
  const scope = effectScope(), revision = ref(0), currentId = ref('one'), canView = ref(true)
  let accept = false, reenter = false
  const calls: string[] = []
  const pdf = { can: () => true, getRevision: () => revision.value, getPages: () => [{ id: 'one' }, { id: 'two' }],
    search: async () => ({ truncated: false, matches: ['one', 'two', 'two'].map(pageId => ({ pageId, text: 'hit', rectangles: [] })) }),
  } as unknown as FPdf
  const find = scope.run(() => usePdfFind(() => pdf, revision, canView, () => 'author', currentId,
    { run: operation => operation() }, id => {
      calls.push(id)
      if (reenter) revision.value++
      if (accept) currentId.value = id
      return accept
    }, ref(true)))!
  try {
    find.open.value = true; find.query.value = 'hit'
    await vi.advanceTimersByTimeAsync(200)
    expect(find.outcome.value?.matches).toHaveLength(3)
    expect(find.index.value).toBe(-1)
    // Starting backwards after a cancelled automatic choice still chooses the
    // last result on or before the current page, rather than skipping a hit.
    currentId.value = 'two'; accept = true
    expect(find.step(-1)).toBe(true)
    expect(find.index.value).toBe(2)
    accept = false
    expect(find.step(-1)).toBe(false)
    expect(find.index.value).toBe(2)
    accept = true; reenter = true
    expect(find.step(-1)).toBe(false)
    expect(find.outcome.value).toBeUndefined()
    expect(find.index.value).toBe(-1)
    expect(calls).toEqual(['one', 'two', 'two', 'two'])
  } finally { find.open.value = false; scope.stop(); vi.useRealTimers() }
})


test.each(['page', 'document'] as const)('switching page before queued %s replacement only cancels a page-scoped edit', async scopeName => {
  vi.useFakeTimers()
  const scope = effectScope(), pageId = ref('first')
  let release!: () => void
  const gate = new Promise<void>(resolve => { release = resolve })
  const replaceText = vi.fn(async () => 3)
  const pdf = { can: () => true, getRevision: () => 2, getPages: () => [{ id: 'first' }, { id: 'second' }],
    search: async () => ({ truncated: false, matches: [{ pageId: 'first', text: 'before', rectangles: [] }] }), replaceText } as unknown as FPdf
  let task: Promise<unknown> | undefined, hold = false
  const find = scope.run(() => usePdfFind(() => pdf, ref(2), ref(true), () => 'author', pageId, {
    run: operation => { if (!hold) return operation(); const pending = gate.then(operation); task = pending; return pending },
  }, () => true, ref(true)))!
  try {
    find.open.value = true
    find.replaceOpen.value = true
    expect(find.replace(scopeName)).toBe(false)
    find.query.value = 'before'
    find.replacement.value = 'after'
    expect(find.replace(scopeName)).toBe(false)
    await vi.advanceTimersByTimeAsync(200)
    pageId.value = 'second'
    expect(find.hasDocumentHits.value).toBe(true)
    expect(find.replace('page')).toBe(false)
    pageId.value = 'first'; hold = true
    expect(find.replace(scopeName)).toBe(true)
    expect(find.replace(scopeName)).toBe(false)
    pageId.value = 'second'
    release()
    await task?.catch(() => undefined)
    if (scopeName === 'document') {
      expect(replaceText).toHaveBeenCalledOnce()
      expect(find.replaced.value).toBe(3)
    } else {
      expect(replaceText).not.toHaveBeenCalled()
      expect(find.replaced.value).toBeUndefined()
      expect(find.replaceError.value).toBe('')
    }
  } finally { release(); scope.stop(); vi.useRealTimers() }
})


test.each(['page', 'document'] as const)('revoking the %s replacement command cancels an already accepted job', async target => {
  vi.useFakeTimers()
  const scope = effectScope(), page = ref('a'), denied = ref('')
  let release!: () => void
  const gate = new Promise<void>(resolve => { release = resolve })
  let queued = false, signal: AbortSignal | undefined, task: Promise<unknown> | undefined
  const replaceText = vi.fn(async () => 1)
  const pdf = { can: () => true, getRevision: () => 0, getPages: () => [{ id: 'a' }],
    search: async () => ({ truncated: false, matches: [{ pageId: 'a', text: ' ', rectangles: [] }] }), replaceText } as unknown as FPdf
  const find = scope.run(() => usePdfFind(() => pdf, ref(0), ref(true), () => 'reader', page, {
    run: (run, abort) => { if (!queued) return run(); signal = abort; const pending = gate.then(run); task = pending; return pending },
  }, () => true, ref(true), direction => denied.value !== direction))!
  try {
    find.open.value = true; find.replaceOpen.value = true; find.query.value = ' '
    await vi.advanceTimersByTimeAsync(200)
    queued = true
    expect(find.replace(target)).toBe(true)
    denied.value = target === 'page' ? 'document' : 'page'
    expect(signal?.aborted).toBe(false)
    denied.value = target
    expect(signal?.aborted).toBe(true)
    expect(find.replacing.value).toBe(false)
    denied.value = ''
    release()
    await task?.catch(() => undefined)
    expect(replaceText).not.toHaveBeenCalled()
  } finally { release(); scope.stop(); vi.useRealTimers() }
})

test('PDF find rejects a stale native revision before queued search or result navigation', async () => {
  vi.useFakeTimers()
  const scope = effectScope(), revision = ref(0), currentId = ref('one')
  let nativeRevision = 0, release!: () => void
  const gate = new Promise<void>(resolve => { release = resolve })
  const search = vi.fn(async () => ({ truncated: false, matches: [{ pageId: 'one', text: 'hit', rectangles: [] }] }))
  const pdf = { can: () => true, getRevision: () => nativeRevision, getPages: () => [{ id: 'one' }], search } as unknown as FPdf
  const navigate = vi.fn(() => true)
  const find = scope.run(() => usePdfFind(() => pdf, revision, ref(true), () => 'author', currentId,
    { run: operation => gate.then(operation) }, navigate, ref(true)))!
  try {
    find.open.value = true; find.query.value = 'hit'
    await vi.advanceTimersByTimeAsync(200)
    expect(find.busy.value).toBe(true)
    nativeRevision++
    release()
    await vi.advanceTimersByTimeAsync(0)
    expect(search).not.toHaveBeenCalled()
    expect(find.outcome.value).toBeUndefined()
    revision.value = nativeRevision
    await vi.advanceTimersByTimeAsync(200)
    expect(find.index.value).toBe(0)
    expect(navigate).toHaveBeenCalledTimes(1)
    nativeRevision++
    expect(find.step(1)).toBe(false)
    expect(navigate).toHaveBeenCalledTimes(1)
  } finally { release(); scope.stop(); vi.useRealTimers() }
})
