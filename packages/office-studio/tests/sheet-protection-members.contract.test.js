import assert from 'node:assert/strict'
import { test } from 'vitest'
import { addProtectionMembers, protectionCandidates, protectionDirectoryReady, searchProtectionMembers, validateProtectionGrants } from '../src/features/sheet-protection/sheet-protection-members.ts'

test('a previous directory snapshot cannot authorize a new grant during refresh or failure', () => {
  const directory = { ready: true, loading: false }
  assert.equal(protectionDirectoryReady(directory), true)
  assert.equal(protectionDirectoryReady({ ...directory, loading: true }), false)
  assert.equal(protectionDirectoryReady({ ...directory, error: 'offline' }), false)
  assert.equal(protectionDirectoryReady(undefined), false)
})

test('new grants filter self and duplicates while preserving opaque imported subject IDs', () => {
  const previous = Object.freeze(['group, finance', 'user one', 'a'])
  assert.deepEqual(addProtectionMembers(previous, 'self a b;c,b', 'self'), [...previous, 'b', 'c'])
  assert.deepEqual(addProtectionMembers(previous, 'self', 'self'), previous)
  assert.deepEqual(addProtectionMembers(previous, 'x'.repeat(255), 'self'), [...previous, 'x'.repeat(255)])
  assert.throws(() => addProtectionMembers(previous, 'b,' + 'x'.repeat(256), 'self'), /255/)
})

test('directory grants use exact IDs and current workbook roles, preserving imported offline members', () => {
  const member = (userId, role = 1, available = true) => ({ userId, displayName: 'Alice', role, available, external: false })
  const live = protectionCandidates([member('me'), member('owner', 2), member('edit, team'), member('reader', 0),
    member('expired', 1, false), member('collision'), member('collision', 0)], 'me')
  assert.deepEqual([...live.keys()], ['owner', 'edit, team'])
  assert.equal(searchProtectionMembers(live, ' ALicE ').length, 2)
  assert.deepEqual(searchProtectionMembers(live, 'TEAM').map(entry => entry.userId), ['edit, team'])
  validateProtectionGrants(['old'], ['old', 'edit, team'], live)
  for (const id of ['me', 'reader', 'expired', 'collision', 'edit', 'unknown']) {
    assert.throws(() => validateProtectionGrants(['old'], ['old', id], live), /编辑权限/)
  }
  assert.throws(() => validateProtectionGrants([], ['edit, team'], new Map()), /编辑权限/)
})
