import assert from 'node:assert/strict'
import { setImmediate } from 'node:timers/promises'
import { test } from 'vitest'
import { createPinia } from 'pinia'
import { SyncUnitSession } from '../src/features/collaboration/sync-unit-session.ts'
import { decodeSyncJournal } from '../src/features/collaboration/sync-journal.ts'
import { OfficeServerError } from '../src/features/collaboration/office-server-protocol.ts'
import { applySyncMutations } from '../src/features/collaboration/sync-mutations.ts'
import { useHistoryStore } from '../src/stores/historyStore.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'

const copy = value => JSON.parse(JSON.stringify(value))
async function until(condition) {
  for (let index = 0; index < 100; index++) { if (condition()) return; await setImmediate() }
  assert.ok(condition(), 'the expected durable state was not reached')
}
function fixture() {
  const records = new Map(), remote = new Map(), logs = new Map(), receipts = new Map(), sessions = new Map(), authors = new Map()
  const writes = [], submits = [], linked = []
  const controls = { offline: false, batchFailure: false, responseLost: false, rejectLinked: false, beforeBatch: undefined }
  for (const id of ['source', 'target']) {
    const model = { id, kind: 'workbook', name: id, sheets: [{ id: 'sheet', name: 'Sheet1', cells: {} }], payload: id === 'source' ? 'value' : '' }
    remote.set(id, { protocolVersion: 1, unitId: id, revision: 0, timestamp: 0, model }); logs.set(id, [])
  }
  const network = () => { if (controls.offline) throw new OfficeServerError('NETWORK', 'offline', 0, true) }
  const journal = {
    async read(_server, _user, id) { return records.has(id) ? copy(records.get(id)) : undefined },
    async write(record) { writes.push(['single', record.unitId]); records.set(record.unitId, copy(decodeSyncJournal(record))) },
    async writeBatch(batch) {
      await controls.beforeBatch?.(batch)
      if (controls.batchFailure) throw new OfficeServerError('OFFLINE_WRITE_FAILED', 'injected batch failure')
      const valid = batch.map(record => copy(decodeSyncJournal(record)))
      for (const record of valid) records.set(record.unitId, record)
      writes.push(['batch', ...valid.map(record => record.unitId)])
    },
    async remove(_server, _user, id) { records.delete(id) }, dispose() {},
  }
  function stage(id, request) {
    const prior = receipts.get(JSON.stringify([id, request.clientId, request.transactionId]))
    if (prior) return prior
    const old = remote.get(id)
    assert.equal(request.baseServerRevision, old.revision, 'fixture submissions preserve prior queue ordering')
    const change = { ...copy(request), unitId: id, userId: 'owner', serverRevision: old.revision + 1, timestamp: old.revision + 1 }
    remote.set(id, { ...old, revision: change.serverRevision, timestamp: change.timestamp, model: applySyncMutations(old.model, change.mutations) })
    logs.get(id).push(change); receipts.set(JSON.stringify([id, request.clientId, request.transactionId]), change)
    return change
  }
  const client = {
    baseUrl: 'https://sync.example.test',
    async snapshot(id) { network(); return copy(remote.get(id)) },
    async changesets(id, revision) {
      network(); return { protocolVersion: 1, unitId: id, afterRevision: revision, revision: remote.get(id).revision,
        hasMore: false, changesets: copy(logs.get(id).filter(change => change.serverRevision > revision)) }
    },
    async submit(id, request) {
      network()
      submits.push([id, copy(request)])
      const result = stage(id, request)
      if (controls.responseLost) {
        controls.responseLost = false
        throw new OfficeServerError('NETWORK', 'response lost', 0, true)
      }
      return copy(result)
    },
    async submitLinked(request) {
      network(); linked.push(copy(request))
      if (controls.rejectLinked) throw new OfficeServerError('REVISION_CONFLICT', 'group conflict', 409)
      for (const member of request.participants) {
        if (receipts.has(JSON.stringify([member.unitId, member.clientId, request.transactionId]))) continue
        const cached = records.get(member.unitId)
        assert.ok(cached.pending.some(item => item.transactionId === request.transactionId && item.linked?.request), 'every immutable request is durable before sending')
      }
      const response = { protocolVersion: 1, clientId: request.clientId, transactionId: request.transactionId,
        changesets: request.participants.map(({ unitId, ...member }) => stage(unitId, { ...member, protocolVersion: 1, transactionId: request.transactionId })) }
      if (controls.responseLost) { controls.responseLost = false; throw new OfficeServerError('NETWORK', 'response lost', 0, true) }
      return copy(response)
    },
    events(_id, _cursor, _session, { signal }) {
      return new Promise((_, reject) => { const abort = () => reject(new OfficeServerError('DISPOSED', 'closed')); signal.addEventListener('abort', abort, { once: true }); if (signal.aborted) abort() })
    },
  }
  async function open(id) {
    authors.set(id, copy(remote.get(id).model))
    const session = new SyncUnitSession({ client, journal, unitId: id, userId: 'owner', linkedSession: unit => sessions.get(unit),
      host: { read: () => copy(authors.get(id)), publish: model => authors.set(id, copy(model)), assertCurrent() {} } })
    sessions.set(id, session)
    await session.open(copy(remote.get(id)))
    for (const owner of sessions.values()) owner.resumeLinked()
    return session
  }
  function move() {
    const publication = SyncUnitSession.prepareLinked([...sessions.values()], 'cut')
    authors.get('source').payload = ''; authors.get('target').payload = 'value'
    publication.check(); publication.commit()
    for (const session of sessions.values()) session.observe()
    return publication
  }
  async function close() {
    for (const session of sessions.values()) session.dispose()
    await Promise.all([...sessions.values()].map(session => session.drained())); sessions.clear()
  }
  return { controls, journal, records, remote, logs, sessions, authors, writes, submits, linked, open, move, close }
}

test('reloading a document after losing the last edit receipt reconciles the journal without resubmitting', async () => {
  const f = fixture()
  try {
    f.remote.get('source').model = { ...createBlankDocument(), id: 'source', blocks: [createParagraph('before')] }
    const session = await f.open('source')
    f.controls.responseLost = true
    f.authors.get('source').blocks[0].runs[0].text = 'after'
    session.observe('last edit')
    await until(() => f.submits.length === 1 && session.state.status === 'offline')
    await f.close()
    assert.equal(f.records.get('source').pending.length, 1)
    const reopened = await f.open('source')
    reopened.observe()
    await reopened.flush()
    assert.equal(f.submits.length, 1)
    assert.equal(f.records.get('source').pending.length, 0)
    assert.equal(f.remote.get('source').revision, 1)
    assert.equal(f.authors.get('source').blocks[0].runs[0].text, 'after')
  } finally { await f.close() }
})

test('linked edits wait for one local batch and keep later ordinary edits behind the group', async () => {
  const f = fixture(); let release
  try {
    const source = await f.open('source'), target = await f.open('target')
    f.controls.beforeBatch = () => new Promise(resolve => { release = resolve })
    f.move()
    f.authors.get('target').name = 'later'; target.observe('later')
    await until(() => release !== undefined)
    assert.equal(f.linked.length, 0); assert.equal(f.submits.length, 0)
    f.controls.beforeBatch = undefined; release()
    await Promise.all([source.flush(), target.flush()])
    assert.equal(f.remote.get('source').model.payload, ''); assert.equal(f.remote.get('target').model.payload, 'value')
    assert.equal(f.remote.get('target').model.name, 'later')
    assert.deepEqual(f.logs.get('target').map(change => change.label), ['cut', 'later'])
    assert.equal(new Set(f.linked.map(request => request.transactionId)).size, 1)
  } finally { release?.(); await f.close() }
})

test('a failed shared journal cannot be repaired by writing or sending only one participant', async () => {
  const f = fixture()
  try {
    const source = await f.open('source'); await f.open('target')
    f.controls.batchFailure = true; f.move()
    f.authors.get('target').name = 'queued while storage is pending'; f.sessions.get('target').observe('later')
    await until(() => [...f.sessions.values()].every(session => session.state.status === 'error'))
    assert.equal(f.linked.length, 0); assert.equal(f.submits.length, 0)
    assert.ok([...f.records.values()].every(record => record.pending.length === 0))
    const failedWrites = f.writes.length
    await assert.rejects(source.flush(), error => error.code === 'OFFLINE_BATCH_RETRY')
    assert.equal(f.writes.length, failedWrites)
    f.controls.batchFailure = false; await source.retry()
    assert.equal(f.remote.get('source').model.payload, ''); assert.equal(f.remote.get('target').model.payload, 'value')
    assert.equal(f.remote.get('target').model.name, 'queued while storage is pending')
    assert.ok([...f.records.values()].every(record => record.pending.length === 0))
  } finally { await f.close() }
})

test('offline restart parks an unsealed group until the other document opens', async () => {
  const f = fixture()
  try {
    await f.open('source'); await f.open('target'); f.controls.offline = true; f.move()
    await until(() => [...f.records.values()].every(record => record.pending.length === 1))
    await f.close(); f.controls.offline = false
    const source = await f.open('source')
    assert.equal(source.state.pendingCount, 1); assert.equal(f.linked.length, 0)
    await assert.rejects(source.flush(), error => error.code === 'SYNC_LINKED_WAIT')
    const target = await f.open('target'); await Promise.all([source.flush(), target.flush()])
    assert.equal(f.remote.get('source').model.payload, ''); assert.equal(f.remote.get('target').model.payload, 'value')
    assert.equal(f.submits.length, 0)
  } finally { await f.close() }
})

test('earlier independent edits are confirmed before the group seals its member base revisions', async () => {
  const f = fixture()
  try {
    const source = await f.open('source'), target = await f.open('target')
    f.controls.offline = true
    f.authors.get('source').name = 'earlier'; source.observe('earlier')
    f.move()
    await until(() => f.records.get('source').pending.length === 2 && f.records.get('target').pending.length === 1)
    f.controls.offline = false
    await Promise.all([source.retry(), target.retry()])
    await Promise.all([source.flush(), target.flush()])
    assert.deepEqual(f.logs.get('source').map(change => change.label), ['earlier', 'cut'])
    assert.equal(f.linked[0].participants.find(member => member.unitId === 'source').baseServerRevision, 1)
    assert.equal(f.submits.length, 1)
  } finally { await f.close() }
})

test('an already sealed retry can finish after closing the other participant without duplicate revisions', async () => {
  const f = fixture()
  try {
    await f.open('source'); await f.open('target'); f.controls.responseLost = true; f.move()
    await until(() => f.remote.get('source').revision === 1)
    await f.close()
    const source = await f.open('source'); await source.flush()
    assert.equal(f.remote.get('source').revision, 1); assert.equal(f.remote.get('target').revision, 1)
    const target = await f.open('target'); await target.flush()
    assert.equal(target.state.pendingCount, 0); assert.equal(f.remote.get('target').revision, 1)
  } finally { await f.close() }
})

test('one remote conflict choice archives and resolves every linked participant together', async () => {
  const f = fixture()
  try {
    const source = await f.open('source'); await f.open('target')
    f.controls.rejectLinked = true; f.move()
    await until(() => source.state.status === 'conflict')
    await source.resolveConflict('remote')
    assert.equal(f.authors.get('source').payload, 'value'); assert.equal(f.authors.get('target').payload, '')
    for (const record of f.records.values()) { assert.equal(record.pending.length, 0); assert.equal(record.recoveries.length, 1); assert.ok(record.recoveries[0].pending[0].linked) }
  } finally { await f.close() }
})

test('history execute, undo and redo create different joint requests and never individual content submissions', async () => {
  const f = fixture(), history = useHistoryStore(createPinia())
  try {
    const source = await f.open('source'), target = await f.open('target')
    const linked = { prepare: (ids, label) => SyncUnitSession.prepareLinked(ids.map(id => f.sessions.get(id)), label) }
    const prepared = (id, model) => {
      const before = copy(f.authors.get(id))
      return { commit() { f.authors.set(id, copy(model)) }, rollback() { f.authors.set(id, before) } }
    }
    for (const id of ['source', 'target']) history.bindContentAdapter(id, {
      linked, capture: () => copy(f.authors.get(id)), restore() { throw new Error('linked replay must prepare every candidate') },
      prepareRestore: (_base, model) => prepared(id, model),
    })
    const stop = history.onSettled(event => f.sessions.get(event.unitId).observe(), error => { throw error })
    const changes = ['source', 'target'].map(unitId => ({ unitId, prepare: () => prepared(unitId, { ...f.authors.get(unitId), payload: unitId === 'source' ? '' : 'value' }) }))
    history.executeLinked('move', changes); await Promise.all([source.flush(), target.flush()])
    history.undo('target'); await Promise.all([source.flush(), target.flush()])
    assert.equal(f.remote.get('source').model.payload, 'value'); assert.equal(f.remote.get('target').model.payload, '')
    history.redo('source'); await Promise.all([source.flush(), target.flush()])
    assert.equal(f.remote.get('target').model.payload, 'value')
    assert.equal(new Set(f.linked.map(request => request.transactionId)).size, 3); assert.equal(f.submits.length, 0)
    stop()
  } finally { history.$dispose(); await f.close() }
})

test('rolling back model publication cancels the reserved joint journal write', async () => {
  const f = fixture()
  try {
    await f.open('source'); await f.open('target')
    const count = f.writes.length, publication = f.move()
    publication.rollback(); f.authors.get('source').payload = 'value'; f.authors.get('target').payload = ''
    await setImmediate(); await setImmediate()
    assert.equal(f.writes.length, count); assert.equal(f.linked.length + f.submits.length, 0)
    assert.ok([...f.sessions.values()].every(session => session.state.pendingCount === 0))
  } finally { await f.close() }
})
