import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeServerClient } from '../src/features/collaboration/office-server-client.ts'
import { OfficeServerError } from '../src/features/collaboration/office-server-protocol.ts'
import { OfficeMembersSession } from '../src/features/collaboration/office-members-session.ts'
import { decodeOfficeServerPolicy, OFFICE_SERVER_ACTIONS } from '../src/features/collaboration/office-server-protocol.ts'
import { assertSyncPolicyAction, assertSyncPolicyChange } from '../src/features/collaboration/sync-permissions.ts'
import { assertExternalCreate, decodeExternalAccess, decodeDirectoryPage, externalDisplayName, createExternalAccessRequest } from '../src/features/collaboration/office-external-access.ts'

const member = (userId, fields = {}) => ({ userId, displayName: userId, available: true, external: false, role: 1, ...fields })
const access = (fields = {}) => ({ accessId: 'access', unitId: 'doc', userId: 'guest', displayName: 'Guest', issuerId: 'owner',
  actions: ['view', 'chat'], expiresAt: 2_000_000_000_000, acceptedAt: null, revoked: false, generation: 0, createdAt: 1, ...fields })
const deferred = () => { let resolve; const promise = new Promise(done => { resolve = done }); return { promise, resolve } }

test('guest action ceilings prevent optimistic writes even when a wildcard grant allows editing', () => {
  const policy = decodeOfficeServerPolicy({ protocolVersion: 1, unitId: 'doc', generation: 1, canManage: false, ownerUserId: 'owner',
    actionCeiling: ['view'], capabilities: Object.fromEntries(OFFICE_SERVER_ACTIONS.map(action => [action, action === 'view'])),
    grants: [{ grantId: 'wildcard', userId: '*', scope: { kind: 'unit' }, deny: false, actions: ['view', 'edit'] }] })
  assert.throws(() => assertSyncPolicyChange(policy, 'guest'), error => error.code === 'PERMISSION_DENIED')
  assert.throws(() => assertSyncPolicyChange(policy, 'guest', { id: 'doc', kind: 'document', name: 'before' },
    { id: 'doc', kind: 'document', name: 'after' }), error => error.code === 'PERMISSION_DENIED')
  assert.throws(() => decodeOfficeServerPolicy({ ...policy, capabilities: { ...policy.capabilities, edit: true } }), /身份/)
  const expired = { ...policy, validUntil: 0 }
  assert.throws(() => assertSyncPolicyAction(expired, 'view'), error => error.code === 'EXTERNAL_ACCESS_EXPIRED')
  assert.throws(() => assertSyncPolicyChange(expired, 'guest'), error => error.code === 'EXTERNAL_ACCESS_EXPIRED')
})

test('guest names use the upstream UTF-16 limit and reject malformed scalar input', () => {
  assert.equal(externalDisplayName('🙂'.repeat(63) + 'a').length, 127)
  for (const value of ['🙂'.repeat(64), ' ', '\ud800', 'name\n', 'a\u0085b']) assert.throws(() => externalDisplayName(value))
  const request = createExternalAccessRequest('Guest🙂', ['view', 'edit'], Date.now() + 86_400_000)
  assert.match(request.token, /^[a-f\d]{64}$/); assertExternalCreate(request)
  assert.throws(() => assertExternalCreate({ ...request, actions: ['view', 'manage'] }))
  assert.throws(() => assertExternalCreate({ ...request, actions: ['view', 'view'] }))
  assert.throws(() => decodeExternalAccess(access(), 'other'))
  assert.throws(() => decodeExternalAccess(access({ expiresAt: 8_640_000_000_000_001 })))
})

test('directory validates scoped identities, mention availability and advancing cursors', () => {
  const value = { protocolVersion: 1, unitId: 'doc', members: [member('one')], nextAfter: null }
  assert.deepEqual(decodeDirectoryPage(value, 'doc', { kind: 'mention' }).members, value.members)
  assert.throws(() => decodeDirectoryPage({ ...value, protocolVersion: 2 }, 'doc', { kind: 'info' }))
  assert.throws(() => decodeDirectoryPage(value, 'doc', { kind: 'info', ids: ['other'] }))
  assert.throws(() => decodeDirectoryPage({ ...value, members: [member('one', { available: false })] }, 'doc', { kind: 'mention' }))
  assert.throws(() => decodeDirectoryPage({ ...value, nextAfter: 'one' }, 'doc', { kind: 'info', after: 'one' }))
  assert.throws(() => decodeDirectoryPage({ ...value, members: [member('one'), member('one')] }, 'doc', { kind: 'info' }))
})

test('client invitation acceptance uses authenticated request bodies and never URL credentials', async () => {
  const requests = [], token = 'ab'.repeat(32)
  const client = new OfficeServerClient({ baseUrl: 'https://office.test', token: () => token, fetch: async (url, options) => {
    requests.push({ url: String(url), method: options.method, headers: options.headers, body: JSON.parse(options.body) })
    return new Response(JSON.stringify({ protocolVersion: 1, access: access({ acceptedAt: 2 }), identity: { userId: 'guest', displayName: 'Guest' } }))
  } })
  assert.equal((await client.acceptExternalAccess('Guest')).userId, 'guest')
  assert.equal(requests[0].url, 'https://office.test/api/v1/access/accept')
  assert.equal(requests[0].headers.Authorization, `Bearer ${token}`)
  assert.deepEqual(requests[0].body, { protocolVersion: 1, displayName: 'Guest' }); client.dispose()
})

test('offline directory advances across filtered empty pages and binds actual permission collaborators', async () => {
  let state; const after = []
  const session = new OfficeMembersSession({ async members(_unit, input) {
    after.push(input.after)
    return input.after ? { members: [member('offline', { role: 0 })], nextAfter: null } : { members: [], nextAfter: 'inactive' }
  } }, 'doc', () => {}, value => { state = value })
  assert.throws(() => session.collaborators(), error => error.code === 'DIRECTORY_NOT_READY')
  await session.refresh()
  assert.deepEqual(after, [undefined, 'inactive']); assert.equal(state.ready, true)
  assert.deepEqual(session.collaborators(), [{ id: 'offline', role: 0, subject: { userID: 'offline', name: 'offline' } }])
  session.dispose(); assert.equal(state.ready, false); assert.equal(state.members.length, 0)
})

test('revocation or a retired connection cannot publish a delayed member directory', async () => {
  for (const close of [false, true]) {
    let allowed = true, state; const read = deferred()
    const session = new OfficeMembersSession({ members: () => read.promise }, 'doc', () => {
      if (!allowed) throw new OfficeServerError('PERMISSION_DENIED', 'revoked', 403)
    }, value => { state = value })
    const pending = session.refresh(); if (close) session.dispose(); else allowed = false
    read.resolve({ members: [member('secret')], nextAfter: null })
    await assert.rejects(pending)
    assert.deepEqual(state.members, []); assert.equal(state.ready, false); session.dispose()
  }
})

test('manager revocation blocks in-flight invitation publication and pagination stays generation owned', async () => {
  let state, manage = true; const first = deferred(), second = deferred(); let count = 0
  const session = new OfficeMembersSession({ externalAccess: () => ++count === 1 ? first.promise : second.promise }, 'doc', required => {
    if (required && !manage) throw new OfficeServerError('PERMISSION_DENIED', 'manage revoked', 403)
  }, value => { state = value })
  const oldRead = session.loadAccess(), newRead = session.loadAccess()
  second.resolve({ access: [access({ accessId: 'new' })], hasMore: false }); await newRead
  first.resolve({ access: [access({ accessId: 'old' })], hasMore: false }); await oldRead
  assert.equal(state.access[0].accessId, 'new')
  manage = false; await assert.rejects(session.loadAccess(), /manage revoked/); session.dispose()
})

test('uncertain invitation creation retries retain the caller request identity and secret', async () => {
  const input = createExternalAccessRequest('Guest', ['view'], Date.now() + 86_400_000), requests = []; let attempt = 0
  const session = new OfficeMembersSession({ async createExternalAccess(_unit, request) {
    requests.push({ ...request }); if (++attempt === 1) throw new OfficeServerError('NETWORK_ERROR', 'lost acknowledgement', 0, true)
    return access()
  }, async members() { return { members: [], nextAfter: null } } }, 'doc', () => {}, () => {})
  await assert.rejects(session.create(input), /lost acknowledgement/)
  await session.create(input); assert.deepEqual(requests[0], requests[1]); session.dispose()
})
