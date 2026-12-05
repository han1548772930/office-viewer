import assert from 'node:assert/strict'
import { test } from 'vitest'
import { canonicalSyncContent, withSheetThreadSyncIdentities } from '../src/features/collaboration/sync-content-model.ts'
import { assertSyncPolicyChange } from '../src/features/collaboration/sync-permissions.ts'
import { applySyncMutations, diffSyncModels, rebaseSyncMutations } from '../src/features/collaboration/sync-mutations.ts'

const uuid = number => `00000000-0000-0000-0000-${String(number).padStart(12, '0')}`
const message = (number, text = `${number}`) => ({ id: `{${uuid(number)}}`, author: { id: `{${uuid(99)}}`, displayName: 'Author' }, text })
const thread = (row, root = message(1), replies) => ({ row, col: 0, resolved: false, root, ...(replies ? { replies } : {}) })
const raw = threads => ({ kind: 'workbook', id: 'book', sheets: [{ id: 's', cells: {}, ...(threads ? { cellThreads: threads } : {}) }] })
const content = threads => canonicalSyncContent(raw(threads))
const client = id => ({ clientId: id, transactionId: id })
const policy = (startRow, endRow) => ({ ownerUserId: 'owner', capabilities: {}, grants: [
  { userId: 'reader', actions: ['edit'], scope: { kind: 'range', sheetId: 's', startRow, endRow, startColumn: 0, endColumn: 0 } },
] })

test('first comments and concurrent replies have separate stable wire authors', () => {
  const empty = content(), before = content([thread(0)])
  const first = diffSyncModels(empty, before)
  assert.deepEqual(first.map(change => change.kind), ['insert'])
  assert.doesNotThrow(() => assertSyncPolicyChange(policy(0, 0), 'reader', empty, before))
  assert.throws(() => assertSyncPolicyChange(policy(1, 1), 'reader', empty, before), { code: 'PERMISSION_DENIED' })
  const left = diffSyncModels(before, content([thread(0, message(1), [message(2)])]))
  const right = diffSyncModels(before, content([thread(0, message(1), [message(3)])]))
  assert.equal(left[0].kind, 'insert'); assert.equal(left[0].path.at(-2).value, `sheet-thread:${uuid(1)}`)
  const remote = applySyncMutations(before, right)
  const merged = applySyncMutations(remote, rebaseSyncMutations(left, right, client('a'), client('b')))
  assert.deepEqual(merged.sheets[0].cellThreads[0].replies.map(reply => reply.text).sort(), ['2', '3'])
})

test('legacy roots migrate without edit and replies follow a relocated thread; deleting its author conflicts', () => {
  const base = content([thread(0)])
  assert.deepEqual(withSheetThreadSyncIdentities(raw([thread(0, { ...message(1), id: uuid(1) })])), base)
  const move = diffSyncModels(base, content([thread(1)]))
  const reply = diffSyncModels(base, content([thread(0, message(1), [message(2)])]))
  const moved = applySyncMutations(base, move)
  const result = applySyncMutations(moved, rebaseSyncMutations(reply, move, client('a'), client('b')))
  assert.equal(result.sheets[0].cellThreads[0].row, 1)
  assert.equal(result.sheets[0].cellThreads[0].replies[0].text, '2')
  assert.throws(() => assertSyncPolicyChange(policy(0, 0), 'reader', base, moved), { code: 'PERMISSION_DENIED' })
  assert.doesNotThrow(() => assertSyncPolicyChange(policy(0, 1), 'reader', base, moved))
  const remove = diffSyncModels(base, content([]))
  assert.throws(() => rebaseSyncMutations(reply, remove, client('a'), client('b')), { code: 'REVISION_CONFLICT' })
})
