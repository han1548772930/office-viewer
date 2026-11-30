import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeServerClient } from '../src/features/collaboration/office-server-client.ts'
import { OFFICE_SERVER_ACTIONS } from '../src/features/collaboration/office-server-protocol.ts'
import { compileOfficePermissionRule, officePermissionRuleDraft } from '../src/features/collaboration/office-permission-rule.ts'

test('uses one-based fields in the form and stable zero-based range identity on the wire', () => {
  const draft = { ...officePermissionRuleDraft(), userId: ' alice ', kind: 'range', sheetId: 'data',
    startRow: 2, endRow: 11, startColumn: 1, endColumn: 4, actions: ['edit', 'copy', 'edit'], deny: true }
  const grant = compileOfficePermissionRule(draft, 'rule', new Set(['data']))
  assert.deepEqual(grant, { grantId: 'rule', userId: 'alice',
    scope: { kind: 'range', sheetId: 'data', startRow: 1, endRow: 10, startColumn: 0, endColumn: 3 },
    actions: ['edit', 'copy'], deny: true })
  const reopened = officePermissionRuleDraft(grant)
  assert.equal(reopened.startRow, 2)
  assert.equal(reopened.endColumn, 4)
  assert.throws(() => compileOfficePermissionRule({ ...draft, endRow: 1 }, 'rule', new Set(['data'])), { code: 'POLICY_RULE_INVALID' })
  assert.throws(() => compileOfficePermissionRule(draft, 'rule', new Set(['other'])), { code: 'POLICY_RULE_INVALID' })
})

test('round trips an existing stable author path and rejects ambiguous rule data before publishing', () => {
  const grant = { grantId: 'owner', userId: '*', actions: ['edit'], deny: false,
    scope: { kind: 'path', path: [{ kind: 'key', value: 'blocks' }, { kind: 'id', value: 'paragraph' }] } }
  const draft = officePermissionRuleDraft(grant)
  assert.deepEqual(compileOfficePermissionRule(draft, 'owner', new Set()), grant)
  assert.throws(() => compileOfficePermissionRule({ ...draft, path: '{}' }, 'owner', new Set()), { code: 'PROTOCOL_INVALID' })
  assert.throws(() => compileOfficePermissionRule({ ...draft, actions: [] }, 'owner', new Set()), { code: 'POLICY_RULE_INVALID' })
})

test('takes the permission acknowledgement directly when a successful write removes the caller view', async () => {
  const calls = []
  const capabilities = Object.fromEntries(OFFICE_SERVER_ACTIONS.map(action => [action, false]))
  const client = new OfficeServerClient({ baseUrl: 'https://example.com', token: () => 'fixture-token',
    fetch: async (target, request) => {
      calls.push([target.pathname, request.method, JSON.parse(request.body)])
      return Response.json({ protocolVersion: 1, unitId: 'unit', generation: 3, grants: [], canManage: false, capabilities })
    },
  })
  try {
    const value = await client.setPermissions('unit', 2, [])
    assert.equal(value.generation, 3)
    assert.equal(value.capabilities.view, false)
    assert.deepEqual(calls, [['/api/v1/units/unit/permissions', 'PUT', { protocolVersion: 1, expectedGeneration: 2, grants: [] }]])
  } finally { client.dispose() }
})
