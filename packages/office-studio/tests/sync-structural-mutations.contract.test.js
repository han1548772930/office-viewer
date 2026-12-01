import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { resolve } from 'node:path'
import { createServer } from 'vite'

let server, sync, permissions, protocol
beforeAll(async () => {
  server = await createServer({ configFile: resolve('vite.config.ts'), root: process.cwd(), server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  ;[sync, permissions, protocol] = await Promise.all([
    server.ssrLoadModule('/packages/office-studio/src/features/collaboration/sync-mutations.ts'),
    server.ssrLoadModule('/packages/office-studio/src/features/collaboration/sync-permissions.ts'),
    server.ssrLoadModule('/packages/office-studio/src/features/collaboration/office-server-protocol.ts'),
  ])
})
afterAll(async () => { await server?.close() })
const k = value => ({ kind: 'key', value }), id = value => ({ kind: 'id', value })
const plain = value => JSON.parse(JSON.stringify(value))
const document = blocks => ({ id: 'doc', kind: 'document', page: {}, blocks })
const identity = clientId => ({ clientId, transactionId: 'transaction' })
function converge(base, local, remote, localId = identity('a'), remoteId = identity('z')) {
  const a = sync.prepareSyncTransaction(base, local), b = sync.prepareSyncTransaction(base, remote)
  const left = sync.applySyncMutations(b.model, sync.rebaseSyncMutations(a.mutations, b.mutations, localId, remoteId))
  const right = sync.applySyncMutations(a.model, sync.rebaseSyncMutations(b.mutations, a.mutations, remoteId, localId))
  assert.deepEqual(plain(left), plain(right), JSON.stringify({local, remote}))
  return plain(left)
}
function permutations(items) {
  if (items.length < 2) return [items]
  return items.flatMap((item, at) => permutations(items.filter((_, index) => index !== at)).map(rest => [item, ...rest]))
}

test('stable author order diff applies without replacing fields and converges for all three-author reorder pairs', () => {
  const base = document(['a', 'b', 'c'].map(value => ({ id: value, text: value, style: { bold: false } })))
  const versions = permutations(base.blocks).map(blocks => ({ ...base, blocks }))
  for (const target of versions) {
    const changes = sync.diffSyncModels(base, target)
    assert.equal(changes.some(change => change.kind === 'set' && change.path.length === 1), false)
    assert.deepEqual(plain(sync.applySyncMutations(base, changes)), target)
    for (const other of versions) { try { converge(base, changes, sync.diffSyncModels(base, other)) } catch(error) { error.message += JSON.stringify({target,other}); throw error } }
  }
})

test('reorder preserves concurrent text and formatting edits of the moved author', () => {
  const base = document([{ id: 'a', text: 'AB', style: { bold: false } }, { id: 'b', text: 'B' }])
  const result = converge(base, [{ kind: 'move', path: [k('blocks')], id: 'a', beforeId: null }], [
    { kind: 'text', path: [k('blocks'), id('a'), k('text')], offset: 1, delete: 0, insert: '远端' },
    { kind: 'set', path: [k('blocks'), id('a'), k('style'), k('bold')], value: true },
  ])
  assert.deepEqual(result.blocks.map(block => block.id), ['b', 'a'])
  assert.equal(result.blocks[1].text, 'A远端B'); assert.equal(result.blocks[1].style.bold, true)
})

test('cross-container moves before and after several text edits keep one text author when the moves lose', () => {
  const container = value => [k('containers'), id(value), k('blocks')]
  const text = value => [...container(value), id('a'), k('text')]
  const base = { ...document([]), containers: ['x', 'y', 'z', 'r'].map(value => ({ id: value, blocks: value === 'x' ? [{ id: 'a', text: 'AB' }] : [] })) }
  const result = converge(base, [
    { kind: 'text', path: text('x'), offset: 0, delete: 0, insert: 'X' },
    { kind: 'move', fromPath: container('x'), path: container('y'), id: 'a' },
    { kind: 'text', path: text('y'), offset: 2, delete: 0, insert: 'Y' },
    { kind: 'move', fromPath: container('y'), path: container('z'), id: 'a' },
  ], [
    { kind: 'move', fromPath: container('x'), path: container('r'), id: 'a' },
    { kind: 'text', path: text('r'), offset: 1, delete: 0, insert: 'R' },
  ])
  assert.equal(result.containers[3].blocks[0].text, 'XAYRB')
  assert.deepEqual(result.containers.slice(0, 3).map(item => item.blocks.length), [0, 0, 0])
})

test('deleting an ancestor also deletes its concurrently relocated child', () => {
  const container = value => [k('containers'), id(value), k('blocks')]
  const base = { ...document([]), containers: [{ id: 'x', blocks: [{ id: 'a', text: 'A' }] }, { id: 'y', blocks: [] }] }
  const result = converge(base, [{ kind: 'remove', path: [k('containers'), id('x')] }],
    [{ kind: 'move', fromPath: container('x'), path: container('y'), id: 'a' }])
  assert.deepEqual(result.containers, [{ id: 'y', blocks: [] }])
})

test('sequential neighbour deletion uses actual source successors rather than request hints', () => {
  const base = document(['a', 'b', 'c', 'd'].map(value => ({ id: value })))
  const result = converge(base, [{ kind: 'insert', path: [k('blocks')], beforeId: 'b', value: { id: 'new' } }], [
    { kind: 'remove', path: [k('blocks'), id('b')], nextId: 'spoofed' },
    { kind: 'remove', path: [k('blocks'), id('c')], nextId: 'spoofed' },
  ])
  assert.deepEqual(result.blocks.map(block => block.id), ['a', 'new', 'd'])
})

test('move and insert at one destination have deterministic transaction ordering', () => {
  const base = document(['a', 'b', 'c'].map(value => ({ id: value })))
  const result = converge(base, [{ kind: 'move', path: [k('blocks')], id: 'c', beforeId: 'a' }],
    [{ kind: 'insert', path: [k('blocks')], beforeId: 'a', value: { id: 'new' } }])
  assert.deepEqual(result.blocks.map(block => block.id), ['c', 'new', 'a', 'b'])
})

test('same-property winner uses Unicode scalar ordering shared with Rust', () => {
  const base = document([{ id: 'a', text: 'A', style: { bold: false } }]), path = [k('blocks'), id('a'), k('style'), k('bold')]
  const result = converge(base, [{ kind: 'set', path, value: true }], [{ kind: 'set', path, value: false }], identity('\u{10000}'), identity('\ue000'))
  assert.equal(result.blocks[0].style.bold, true)
})

test('move permissions require source and destination while an unrelated deny does not block an insert', () => {
  const base = document([{ id: 'a', text: 'A' }, { id: 'locked', text: 'L' }]), target = document([...base.blocks, { id: 'new', text: 'N' }])
  const policy = { protocolVersion: 1, unitId: 'doc', generation: 0, canManage: false, capabilities: {}, grants: [
    { grantId: 'edit', userId: 'alice', scope: { kind: 'path', path: [k('blocks')] }, actions: ['edit'], deny: false },
    { grantId: 'deny', userId: 'alice', scope: { kind: 'entity', id: 'locked' }, actions: ['edit'], deny: true },
  ] }
  assert.doesNotThrow(() => permissions.assertSyncPolicyChange(policy, 'alice', base, target))
  const mutation = { kind: 'move', fromPath: [k('left')], path: [k('right')], id: 'a' }
  assert.deepEqual(permissions.syncMutationPermissionPaths(mutation), [[k('left'), id('a')], [k('right'), id('a')]])
})

test('positional edits, author self-moves and nonportable properties reject without changing their source', () => {
  const base = document([{ id: 'a', text: 'A' }]), original = structuredClone(base)
  assert.throws(() => sync.applySyncMutations(base, [{ kind: 'remove', path: [k('blocks'), { kind: 'index', value: 0 }] }]), error => error.code === 'POSITIONAL_MUTATION_UNSUPPORTED')
  assert.throws(() => sync.applySyncMutations(base, [{ kind: 'move', path: [k('blocks')], id: 'a', beforeId: 'a' }]))
  assert.throws(() => protocol.decodeSyncMutation({ kind: 'remove', path: [k('__proto__')] }))
  assert.deepEqual(base, original)
})
