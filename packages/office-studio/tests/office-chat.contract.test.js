import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeChatSession } from '../src/features/collaboration/office-chat-session.ts'
import { assertOfficeChatWrite, decodeOfficeChatPage } from '../src/features/collaboration/office-chat-protocol.ts'
import { OfficeServerClient } from '../src/features/collaboration/office-server-client.ts'
import { OfficeServerError } from '../src/features/collaboration/office-server-protocol.ts'

const message = (sequence, extra = {}) => ({ unitId: 'doc', sequence, requestId: `r${sequence}`, userId: 'owner', displayName: 'Owner', text: `message-${sequence}`, timestamp: sequence, ...extra })
const page = (messages, nextSequence = messages.at(-1)?.sequence ?? 0, hasMore = false) => ({ protocolVersion: 1, unitId: 'doc', messages, nextSequence, hasMore })
const deferred = () => { let resolve; const promise = new Promise(done => { resolve = done }); return { promise, resolve } }

test('ambiguous sends reuse the exact request; acknowledgements do not skip other users messages', async () => {
  const sent = [], cursors = []; let state, attempts = 0, confirmed
  const session = new OfficeChatSession({
    async chat(_unit, cursor) {
      cursors.push(cursor)
      return cursor === undefined ? page([message(1)]) : page([message(2, { userId: 'other' }), confirmed])
    },
    async sendChat(_unit, request) {
      sent.push({ ...request })
      confirmed = message(3, { requestId: request.requestId, text: request.text })
      if (attempts++ === 0) throw new OfficeServerError('NETWORK_ERROR', 'response lost', 0, true)
      return page([confirmed])
    },
  }, 'doc', 'owner', () => {}, value => { state = value })
  await session.refresh()
  await assert.rejects(session.send('hello'), /response lost/)
  assert.equal(state.pendingText, 'hello')
  await assert.rejects(session.send('different'), error => error.code === 'CHAT_UNCONFIRMED')
  await session.send('hello')
  assert.deepEqual(sent[0], sent[1]); assert.deepEqual(cursors, [undefined, 1])
  assert.deepEqual(state.messages.map(value => value.sequence), [1, 2, 3]); assert.equal(state.pendingText, undefined)
  session.dispose()
})

test('a confirmed send remains confirmed if the subsequent read fails', async () => {
  let state
  const session = new OfficeChatSession({ async chat() { throw new Error('read offline') },
    async sendChat(_unit, request) { return page([message(1, { requestId: request.requestId, text: request.text })]) },
  }, 'doc', 'owner', () => {}, value => { state = value })
  await session.send('confirmed')
  assert.equal(state.pendingText, undefined); assert.equal(state.messages[0].text, 'confirmed')
  assert.equal(state.error, 'read offline'); session.dispose()
})

test('closed or revoked owners cannot publish late chat results', async () => {
  let state, allowed = true
  const response = deferred(), session = new OfficeChatSession({ chat: () => response.promise }, 'doc', 'owner', () => {
    if (!allowed) throw new OfficeServerError('PERMISSION_DENIED', 'revoked', 403)
  }, value => { state = value })
  const read = session.refresh(); await Promise.resolve(); allowed = false
  response.resolve(page([message(1)])); await assert.rejects(read, /revoked/)
  assert.equal(state.messages.length, 0)
  session.dispose(); const snapshot = state
  await assert.rejects(session.refresh(), error => error.code === 'CHAT_CLOSED')
  assert.equal(state, snapshot)
})

test('initial latest page and earlier pages merge without duplicating stable sequence entries', async () => {
  let state
  const calls = [], session = new OfficeChatSession({ async chat(_unit, cursor) {
    calls.push(cursor)
    return cursor === undefined ? page([message(101), message(102)]) : page(Array.from({ length: 100 }, (_, index) => message(index + 1)), 100, true)
  } }, 'doc', 'owner', () => {}, value => { state = value })
  await session.refresh(); assert.equal(state.hasEarlier, true)
  await session.loadEarlier(); assert.deepEqual(calls, [undefined, 0])
  assert.equal(state.messages.length, 102); assert.equal(state.hasEarlier, false)
  session.dispose()
})

test('chat protocol rejects mismatched documents, missing ranges, invalid UTF-16 and changed acknowledgements', async () => {
  const multiline = page([message(1, { text: 'first\nsecond\t🙂' }), message(2, { text: ' '.repeat(2048) })])
  assert.deepEqual(decodeOfficeChatPage(multiline, 'doc'), multiline)
  assert.throws(() => decodeOfficeChatPage({ ...multiline, protocolVersion: 2 }, 'doc'), /协议/)
  assert.throws(() => decodeOfficeChatPage(page([message(1), message(3)]), 'doc'), /顺序/)
  assert.throws(() => decodeOfficeChatPage(page([message(1)]), 'other'), /文档/)
  assert.throws(() => decodeOfficeChatPage(page([message(1, { timestamp: 8_640_000_000_000_001 })]), 'doc'), /无效/)
  assert.throws(() => decodeOfficeChatPage(page([message(1, { text: '\ud800' })]), 'doc'), /无效/)
  assert.throws(() => assertOfficeChatWrite({ requestId: 'r', text: '\ud800' }), /有效文字/)
  assert.doesNotThrow(() => assertOfficeChatWrite({ requestId: 'r', text: '🙂'.repeat(16_384) }))
  const client = new OfficeServerClient({ baseUrl: 'https://chat.test/', token: () => 'contract-token',
    fetch: async () => new Response(JSON.stringify(page([message(1, { requestId: 'r', text: 'other' })])), { headers: { 'Content-Type': 'application/json' } }),
  })
  await assert.rejects(client.sendChat('doc', { requestId: 'r', text: 'sent' }), /确认/); client.dispose()
})
