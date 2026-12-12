import assert from 'node:assert/strict'
import { test } from 'vitest'
import { addProtectionMembers } from '../src/features/sheet-protection/sheet-protection-members.ts'

test('new grants filter self and duplicates while preserving opaque imported subject IDs', () => {
  const previous = Object.freeze(['group, finance', 'user one', 'a'])
  assert.deepEqual(addProtectionMembers(previous, 'self a b;c,b', 'self'), [...previous, 'b', 'c'])
  assert.deepEqual(addProtectionMembers(previous, 'self', 'self'), previous)
  assert.deepEqual(addProtectionMembers(previous, 'x'.repeat(255), 'self'), [...previous, 'x'.repeat(255)])
  assert.throws(() => addProtectionMembers(previous, 'b,' + 'x'.repeat(256), 'self'), /255/)
})
