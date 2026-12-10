import assert from 'node:assert/strict'
import { afterEach, test, vi } from 'vitest'
import { effectScope, shallowRef } from 'vue'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { useDocumentFooterStatistics } from '../src/components/document/use-document-footer-statistics.ts'

// Drafts for the final verification queue: actual statistics and watcher cleanup.
const scopes = []
function fixture(text = 'current words') {
  vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] })
  const model = createBlankDocument()
  model.blocks = [createParagraph(text)]
  const request = shallowRef({ model, locale: 'en-US' })
  const scope = effectScope()
  scopes.push(scope)
  const result = scope.run(() => useDocumentFooterStatistics(() => request.value))
  return { model, request, scope, ...result }
}
afterEach(() => {
  for (const scope of scopes.splice(0)) scope.stop()
  vi.useRealTimers()
})

test('Footer waits for its debounce and publishes the actual current document count', async () => {
  const state = fixture()
  assert.equal(state.pending.value, true)
  await vi.advanceTimersByTimeAsync(199)
  assert.equal(state.statistics.value, undefined)
  await vi.advanceTimersByTimeAsync(2)
  assert.equal(state.statistics.value?.words, 2)
  assert.equal(state.pending.value, false)
})

test('a replaced model cancels an in-flight large scan and publishes only the new model', async () => {
  const state = fixture('old '.repeat(20_000))
  await vi.advanceTimersByTimeAsync(202)
  assert.equal(state.pending.value, true)
  const next = createBlankDocument()
  next.blocks = [createParagraph('replacement')]
  state.request.value = { model: next, locale: 'en-US' }
  assert.equal(state.statistics.value, undefined)
  await vi.advanceTimersByTimeAsync(205)
  assert.equal(state.statistics.value?.words, 1)
  assert.equal(state.pending.value, false)
})

test('removing view access clears a published count synchronously and suppresses queued work', async () => {
  const state = fixture()
  await vi.advanceTimersByTimeAsync(201)
  assert.equal(state.statistics.value?.words, 2)
  state.request.value = undefined
  assert.equal(state.statistics.value, undefined)
  assert.equal(state.pending.value, false)
  await vi.advanceTimersByTimeAsync(500)
  assert.equal(state.statistics.value, undefined)
  state.request.value = { model: state.model, locale: 'en-US' }
  await vi.advanceTimersByTimeAsync(200)
  state.request.value = undefined
  await vi.advanceTimersByTimeAsync(500)
  assert.equal(state.statistics.value, undefined)
  assert.equal(state.pending.value, false)
})

test('changing the viewer recomputes scoped view permissions on the same model', async () => {
  const state = fixture('public words'), privateParagraph = createParagraph('private words')
  state.model.blocks.push(privateParagraph)
  state.model.permissionRules = [{ id: 'private-footer-paragraph', scope: 'paragraph', targetId: privateParagraph.id,
    action: 'view', effect: 'deny', userIds: ['restricted'] }]
  state.request.value = { model: state.model, locale: 'en-US', permission: { documentId: state.model.id ?? '', userId: 'restricted' } }
  await vi.advanceTimersByTimeAsync(201)
  assert.equal(state.statistics.value?.words, 2)
  state.request.value = { ...state.request.value, permission: { documentId: state.model.id ?? '', userId: 'allowed' } }
  assert.equal(state.statistics.value, undefined)
  await vi.advanceTimersByTimeAsync(201)
  assert.equal(state.statistics.value?.words, 4)
})

test('disposing the watcher scope cancels the deferred scan before it publishes', async () => {
  const state = fixture()
  await vi.advanceTimersByTimeAsync(200)
  state.scope.stop()
  await vi.advanceTimersByTimeAsync(500)
  assert.equal(state.statistics.value, undefined)
})
