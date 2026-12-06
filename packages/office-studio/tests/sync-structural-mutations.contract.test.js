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

test('concurrent geometry and opaque drawing changes require explicit conflict recovery', () => {
  const shape = { id: 'shape-1', geometry: { width: 10, matrix: { e: 0 } },
    style: { color: '#123456' }, text: { content: 'middle' } }
  const base = { id: 'book', kind: 'workbook', sheets: [{ id: 'sheet', shapes: [shape] }] }
  const change = next => sync.diffSyncModels(base, { ...base, sheets: [{ ...base.sheets[0], shapes: [{ ...shape, ...next }] }] })
  const moved = change({ geometry: { ...shape.geometry, matrix: { e: 12 } } })
  const resized = change({ geometry: { ...shape.geometry, width: 20 } })
  assert.throws(() => converge(base, moved, resized), error => error.code === 'REVISION_CONFLICT')
  const color = change({ style: { color: '#920456' } })
  assert.equal(color[0].kind, 'set')
  const oldColorChange = { kind: 'text', path: color[0].path, offset: 4, delete: 1, insert: '8' }
  assert.throws(() => converge(base, color, [oldColorChange]), error => error.code === 'REVISION_CONFLICT')
  const left = change({ text: { content: 'left middle' } }), right = change({ text: { content: 'middle right' } })
  assert.equal(converge(base, left, right).sheets[0].shapes[0].text.content, 'left middle right')
  const together = converge(base, moved, color).sheets[0].shapes[0]
  assert.equal(together.geometry.matrix.e, 12)
  assert.equal(together.style.color, '#920456')
})

test('concurrent native package references and legacy attachment hash deltas cannot synthesize an attachment', () => {
  const owner = [k('blocks'), id('paragraph'), k('runs'), id('run'), k('metadata')]
  const hash = [...owner, k('officeOleAttachment'), k('attachmentId')]
  const native = [...owner, k('officeNativeEmbeddedSource'), k('packageFileIds'), k('word/embeddings/workbook.xlsx')]
  const changes = [{ kind: 'set', path: hash, value: 'a'.repeat(64) }]
  const remote = [{ kind: 'set', path: native, value: 'b'.repeat(64) }]
  assert.throws(() => sync.rebaseSyncMutations(changes, remote, identity('a'), identity('z')), error => error.code === 'REVISION_CONFLICT')
  const legacy = (offset, insert) => ({ kind: 'text', path: hash, offset, delete: 1, insert })
  assert.throws(() => sync.rebaseSyncMutations([legacy(2, 'c')], [legacy(5, 'd')], identity('a'), identity('z')),
    error => error.code === 'REVISION_CONFLICT')
})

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

test('first review marks from independently edited paragraphs converge and retain both authors', () => {
  const base = { ...document(['a', 'b'].map(id => ({ id, runs: [{ id: id + '-run', text: id }] }))),
    metadata: { documentRevisions: { version: 1, tracking: true, changes: [], unresolved: [] } } }
  const review = [k('metadata'), k('documentRevisions'), k('paragraphFormats')]
  const author = (id, text) => [
    { kind: 'set', path: [k('blocks'), { kind: 'id', value: id }, k('style')], value: { textAlign: text } },
    { kind: 'set', path: review, value: [{ id: 'review-' + id, blockId: id, kind: 'formatting', author: id, before: {} }] },
  ]
  const merged = converge(base, author('a', 'left'), author('b', 'right'))
  assert.deepEqual(merged.blocks.map(block => block.style.textAlign), ['left', 'right'])
  assert.deepEqual(merged.metadata.documentRevisions.paragraphFormats.map(change => change.id), ['review-a', 'review-b'])
})

test('tracked run changes in one paragraph and competing archive boundaries enter recovery', () => {
  const review = [k('metadata'), k('documentRevisions')]
  const sameParagraph = run => ({
    kind: 'text', path: [k('blocks'), id('p'), k('runs'), id(run), k('text')],
    offset: 0, delete: 0, insert: '😀',
  })
  const local = [sameParagraph('right'), {
    kind: 'insert', path: [...review, k('changes')],
    value: { id: 'right-revision', kind: 'insertion', blockId: 'p', startOffset: 5, endOffset: 7 },
  }]
  const remote = [sameParagraph('left')]
  const conflict = (a, b) => assert.throws(() => sync.rebaseSyncMutations(a, b, identity('a'), identity('b')), error => error.code === 'REVISION_CONFLICT')
  conflict(local, remote)
  conflict(remote, local)

  const rows = [k('blocks'), id('table'), k('metadata'), k('table'), k('rows')]
  const deleteRow = (row, next) => [
    { kind: 'remove', path: [...rows, id(row)], nextId: next },
    { kind: 'set', path: [...review, k('tableRows')], value: [{ id: 'archive-' + row, kind: 'deletion',
      tableId: 'table', rowId: row, beforeRowId: next }] },
  ]
  conflict(deleteRow('first', 'second'), deleteRow('second', 'third'))
  conflict(deleteRow('second', 'third'), deleteRow('first', 'second'))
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
