import assert from 'node:assert/strict'
import { test } from 'vitest'
import { decodeSyncLinkedRequest, decodeSyncLinkedChangeset } from '../src/features/collaboration/sync-linked-protocol.ts'
import { OfficeServerClient } from '../src/features/collaboration/office-server-client.ts'
import { decodeSyncJournal } from '../src/features/collaboration/sync-journal.ts'

const mutation = { kind: 'set', path: [{ kind: 'key', value: 'name' }], value: 'changed' }
const request = () => ({ protocolVersion: 1, clientId: 'group-client', transactionId: 'group-1', participants: [
  { unitId: 'source', clientId: 'source-client', baseServerRevision: 4, mutations: [mutation] },
  { unitId: 'target', clientId: 'target-client', baseServerRevision: 7, mutations: [mutation] },
] })
function receipt(input) {
  return { protocolVersion: 1, clientId: input.clientId, transactionId: input.transactionId,
    changesets: input.participants.map(participant => ({ ...participant, protocolVersion: 1, transactionId: input.transactionId,
      serverRevision: participant.baseServerRevision + 1, userId: 'owner', timestamp: 100 })) }
}

test('joint protocol retains each client identity and accepts a correctly rebased confirmation', () => {
  const input = request(), captured = decodeSyncLinkedRequest(input), response = receipt(input)
  input.participants[0].mutations = []
  assert.equal(captured.participants[0].mutations.length, 1)
  response.changesets[0].baseServerRevision += 3; response.changesets[0].serverRevision += 3
  assert.deepEqual(decodeSyncLinkedChangeset(response, captured).changesets.map(change => change.clientId), ['source-client', 'target-client'])
})

test('joint protocol rejects omitted, reordered, duplicate, foreign-user and impossible confirmations', () => {
  const input = request()
  for (const alter of [value => value.changesets.pop(), value => value.changesets.reverse(),
    value => { value.changesets[1] = value.changesets[0] }, value => { value.changesets[1].userId = 'other' },
    value => { value.changesets[1].serverRevision += 2 }, value => { value.changesets[0].clientId = 'wrong' }]) {
    const response = receipt(input); alter(response)
    assert.throws(() => decodeSyncLinkedChangeset(response, input), error => error.code === 'ACK_IDENTITY')
  }
  assert.throws(() => decodeSyncLinkedRequest({ ...input, participants: [input.participants[0], input.participants[0]] }), /重复/)
  const unchanged = decodeSyncLinkedRequest({ ...input, participants: input.participants.map(participant => ({ ...participant, mutations: [] })) })
  assert.equal(unchanged.participants.length, 2, 'unchanged members retain a shared revision boundary after rebase')
})

test('client sends one captured joint request and verifies all participant receipts', async () => {
  const calls = [], input = request()
  const client = new OfficeServerClient({ baseUrl: 'https://office.test', token: () => 'test-token', fetch: async (url, init) => {
    const body = JSON.parse(init.body); calls.push([String(url), body])
    return new Response(JSON.stringify(receipt(body)), { status: 200 })
  } })
  try {
    const pending = client.submitLinked(input); input.participants[0].baseServerRevision = 99
    const result = await pending
    assert.equal(calls.length, 1); assert.equal(calls[0][0], 'https://office.test/api/v1/linked-changesets')
    assert.equal(calls[0][1].participants[0].baseServerRevision, 4)
    assert.equal(result.changesets.length, 2)
  } finally { client.dispose() }
})

test('durable membership rejects mixed requests, wrong unit sets and a foreign participant client', () => {
  const joint = request()
  const record = () => ({ version: 1, server: 'https://office.test', userId: 'owner', unitId: 'source', clientId: 'source-client',
    confirmed: { protocolVersion: 1, unitId: 'source', revision: 4, timestamp: 0, model: { id: 'source', kind: 'workbook', sheets: [] } },
    pending: [{ transactionId: joint.transactionId, mutations: [mutation], linked: { clientId: joint.clientId, unitIds: ['source', 'target'], request: structuredClone(joint) } }],
  })
  assert.equal(decodeSyncJournal(record()).pending[0].linked.request.participants.length, 2)
  for (const alter of [value => { value.pending[0].linked.unitIds = ['target', 'other'] },
    value => { value.pending[0].linked.unitIds = ['source', 'source'] },
    value => { value.pending[0].linked.request.participants[0].clientId = 'foreign' },
    value => { value.pending[0].linked.request.transactionId = 'other-group' },
    value => { value.pending[0].request = { ...joint.participants[0], protocolVersion: 1, transactionId: joint.transactionId } }]) {
    const value = record(); alter(value)
    assert.throws(() => decodeSyncJournal(value), error => error.code === 'OFFLINE_INVALID')
  }
})
