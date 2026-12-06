import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeChatSession } from '../src/features/collaboration/office-chat-session.ts'

const message = (sequence, userId = 'peer', requestId = `r${sequence}`) => ({ sequence, userId, unitId: 'doc', requestId, displayName: userId, text: String(sequence), timestamp: sequence })
const page = (messages, nextSequence = messages.at(-1)?.sequence ?? 0) => ({ protocolVersion: 1, unitId: 'doc', messages, nextSequence, hasMore: false })

test('initial history and own acknowledgements do not count unread; intervening remote messages do', async () => {
  let state, step = 0, acknowledged
  const session = new OfficeChatSession({
    async chat() { return step++ === 0 ? page([message(1)]) : page([message(2), acknowledged]) },
    async sendChat(_unit, input) { acknowledged = { ...message(3, 'owner', input.requestId), text: input.text }; return page([acknowledged]) },
  }, 'doc', 'owner', () => {}, value => { state = value })
  await session.refresh(); assert.equal(state.unreadCount, 0)
  await session.send('own'); assert.equal(state.unreadCount, 1)
  session.markRead(1); assert.equal(state.unreadCount, 1)
  session.markRead(3); assert.equal(state.unreadCount, 0)
  assert.throws(() => session.markRead(4)); session.dispose()
})

test('unread survives latest-page refresh and clears when the connection retires', async () => {
  let state, step = 0
  const session = new OfficeChatSession({ async chat() {
    if (step++ === 0) return page([message(1)])
    if (step === 2) return page([message(2), message(3)])
    return page([message(1), message(2), message(3)])
  } }, 'doc', 'owner', () => {}, value => { state = value })
  await session.refresh(); await session.refresh(); assert.equal(state.unreadCount, 2)
  await session.latest(); assert.equal(state.unreadCount, 2)
  session.markRead(2); assert.equal(state.unreadCount, 1)
  session.dispose(); assert.equal(state.unreadCount, 0)
})
