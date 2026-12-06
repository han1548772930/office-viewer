import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createPinia } from 'pinia'
import { watch } from 'vue'
import { useHistoryStore, bindContentHistoryAuthority } from '../src/stores/historyStore.ts'

// Drafts: execution is deferred until the project's unified validation phase.
function fixture() {
  const history = useHistoryStore(createPinia()), values = { source: 'value', target: '' }
  const changes = Object.keys(values).map(unitId => ({ unitId, prepare(direction) {
    const old = values[unitId], value = direction === 'undo' ? unitId === 'source' ? 'value' : '' : unitId === 'source' ? '' : 'value'
    let started = false
    return { commit() { started = true; values[unitId] = value }, rollback() { if (started) values[unitId] = old } }
  } }))
  return { history, values, changes }
}

test('linked changes publish both models and stacks before settling and replay from either document', () => {
  const { history, values, changes } = fixture(), observed = []
  const before = ['source', 'target'].map(id => history.captureSavepoint(id))
  const stop = watch(() => history.isApplying, applying => {
    if (!applying) observed.push({ ...values, sourceDirty: history.isDirty('source'), targetDirty: history.isDirty('target') })
  }, { flush: 'sync' })
  try {
    const receipts = history.executeLinked('move', changes)
    assert.equal(receipts.length, 2)
    assert.equal(history.canAmend('target', receipts[1]), false)
    assert.equal(history.undo('source'), 'move')
    assert.deepEqual(['source', 'target'].map(id => history.captureSavepoint(id)), before)
    assert.equal(history.redo('target'), 'move')
    assert.deepEqual(['source', 'target'].map(id => history.captureSavepoint(id)), receipts)
    assert.deepEqual(observed, [
      { source: '', target: 'value', sourceDirty: true, targetDirty: true },
      { source: 'value', target: '', sourceDirty: false, targetDirty: false },
      { source: '', target: 'value', sourceDirty: true, targetDirty: true },
    ])
  } finally { stop(); history.$dispose() }
})

test('preparation failure and a commit that throws after writing roll back both documents without history', () => {
  for (const phase of ['prepare', 'commit']) {
    const { history, values, changes } = fixture(), settled = []
    const before = ['source', 'target'].map(id => history.captureSavepoint(id))
    const stop = history.onSettled(event => settled.push(event), error => { throw error })
    const prepare = changes[1].prepare
    changes[1].prepare = function (direction) {
      if (phase === 'prepare') throw new Error('candidate refused')
      const publication = prepare.call(this, direction)
      return { ...publication, commit() { publication.commit(); throw new Error('candidate refused') } }
    }
    try {
      assert.throws(() => history.executeLinked('move', changes), /candidate refused/)
      assert.deepEqual(values, { source: 'value', target: '' })
      assert.deepEqual(['source', 'target'].map(id => history.captureSavepoint(id)), before)
      assert.deepEqual(settled, [])
      assert.equal(history.isApplying, false)
      assert.equal(history.units.source.undo.length + history.units.target.undo.length, 0)
    } finally { stop(); history.$dispose() }
  }
})

test('later edits, reopening, redo branching and permissions cannot cause a one-sided replay', () => {
  const { history, values, changes } = fixture()
  try {
    history.executeLinked('move', changes)
    history.execute('target', 'next', () => { values.target = 'new' }, () => { values.target = 'value' })
    assert.throws(() => history.undo('source'), /后续编辑/)
    assert.deepEqual(values, { source: '', target: 'new' })
    history.undo('target')
    const release = history.registerWriteGuard('target', () => { throw new Error('permission denied') })
    assert.throws(() => history.undo('source'), /permission denied/)
    assert.deepEqual(values, { source: '', target: 'value' }); release()
    history.undo('source')
    history.execute('target', 'branch', () => { values.target = 'branch' }, () => { values.target = '' })
    assert.equal(history.redo('source'), undefined)
    assert.deepEqual(values, { source: 'value', target: 'branch' })
    history.clear('target')
    assert.equal(history.redo('source'), undefined)
  } finally { history.$dispose() }
})

test('closing a participant retires the applied move and older snapshots, retaining safe later edits', () => {
  const { history, values, changes } = fixture()
  try {
    history.execute('source', 'older source', () => {}, () => { values.source = 'old source' })
    history.execute('target', 'older target', () => {}, () => { values.target = 'old target' })
    history.executeLinked('move', changes)
    history.execute('source', 'later source', () => { values.source = 'later' }, () => { values.source = '' })
    history.markSaved('source')
    const receipt = history.captureSavepoint('source')
    history.clear('target')
    assert.deepEqual(history.captureSavepoint('source'), receipt)
    assert.equal(history.isDirty('source'), false)
    assert.deepEqual(history.units.source.undo.map(entry => entry.label), ['later source'])
    assert.equal(history.undo('source'), 'later source')
    assert.equal(history.undo('source'), undefined)
    assert.deepEqual(values, { source: '', target: 'value' })
    assert.equal(history.redo('source'), 'later source')
  } finally { history.$dispose() }
})

test('a synchronous stack observer failure restores retirement on every old participant', () => {
  const { history, values, changes } = fixture()
  values.third = ''
  try {
    history.executeLinked('old move', changes); history.undo('source')
    const oldRedo = history.units.source.redo[0], original = { ...values }
    const next = ['target', 'third'].map(unitId => ({ unitId, prepare() {
      const before = values[unitId]
      return { commit() { values[unitId] = 'new branch' }, rollback() { values[unitId] = before } }
    } }))
    let failed = false
    const stop = watch(() => history.units.target.undo.length, length => {
      if (length && !failed) { failed = true; throw new Error('stack observer failed') }
    }, { flush: 'sync' })
    try { assert.throws(() => history.executeLinked('new branch', next), /stack observer failed/) }
    finally { stop() }
    assert.deepEqual(values, original)
    assert.equal(history.units.source.redo[0], oldRedo)
    assert.equal(history.redo('source'), 'old move', 'the linked association survives rollback, including the participant outside the new edit')
    assert.equal(values.source, ''); assert.equal(values.target, 'value'); assert.equal(values.third, '')
  } finally { history.$dispose() }
})

test('a new branch retires the shared redo and dependent later replays without losing older undo', () => {
  const { history, values, changes } = fixture()
  try {
    history.execute('source', 'older', () => {}, () => { values.source = 'old' })
    history.executeLinked('move', changes)
    history.execute('source', 'after move', () => { values.source = 'later' }, () => { values.source = '' })
    history.undo('source'); history.undo('target')
    history.execute('target', 'branch', () => { values.target = 'branch' }, () => { values.target = '' })
    assert.deepEqual(history.units.source.redo, [])
    assert.equal(history.undo('source'), 'older')
    assert.equal(history.redo('source'), 'older')
    assert.equal(history.redo('source'), undefined)
    assert.equal(values.target, 'branch')
  } finally { history.$dispose() }
})

test('history capacity retires the move on every owner without blocking later edits', () => {
  const { history, values, changes } = fixture()
  try {
    history.executeLinked('move', changes)
    for (let index = 0; index < 100; index++) history.execute('target', `edit ${index}`, () => {}, () => {})
    assert.equal(history.units.target.undo.length, 100)
    assert.deepEqual(history.units.source.undo, [])
    assert.equal(history.undo('source'), undefined)
    assert.deepEqual(values, { source: '', target: 'value' })
  } finally { history.$dispose() }
})

test('connecting and disconnecting adapters retire related history without changing savepoints', () => {
  const { history, changes } = fixture()
  try {
    history.executeLinked('move', changes)
    const before = history.captureSavepoint('source')
    history.discardEntries('source')
    assert.deepEqual(history.captureSavepoint('source'), before)
    assert.deepEqual(history.units.target.undo, [])
    const release = history.bindContentAdapter('source', {
      capture: () => ({}), restore() {}, prepareRestore: () => ({ commit() {}, rollback() {} }),
    })
    history.executeLinked('second move', changes)
    const next = history.captureSavepoint('target')
    release()
    assert.deepEqual(history.captureSavepoint('target'), next)
    assert.deepEqual(history.units.source.undo, [])
    assert.deepEqual(history.units.target.undo, [])
  } finally { history.$dispose() }
})

test('retirement cascades through older linked steps but leaves newer independent history intact', () => {
  const history = useHistoryStore(createPinia())
  const change = unitId => ({ unitId, prepare: () => ({ commit() {}, rollback() {} }) })
  try {
    history.executeLinked('A to B', [change('A'), change('B')])
    history.execute('A', 'later A', () => {}, () => {})
    history.executeLinked('B to C', [change('B'), change('C')])
    history.execute('B', 'later B', () => {}, () => {})
    history.publishBoundary('C', () => {})
    assert.deepEqual(history.units.A.undo.map(entry => entry.label), ['later A'])
    assert.deepEqual(history.units.B.undo.map(entry => entry.label), ['later B'])
    assert.deepEqual(history.units.C.undo, [])
  } finally { history.$dispose() }
})

test('failed branch publication preserves the shared redo and locks its retirement participants', () => {
  const { history, values, changes } = fixture()
  try {
    history.executeLinked('move', changes); history.undo('source')
    assert.throws(() => history.execute('target', 'failed branch', () => {
      assert.throws(() => history.clear('source'), /历史事务正在提交/)
      throw new Error('refused')
    }, () => {}), /refused/)
    assert.equal(history.redo('source'), 'move')
    assert.deepEqual(values, { source: '', target: 'value' })
  } finally { history.$dispose() }
})

test('all participating documents lock before preparation, while unrelated documents remain independent', () => {
  const { history, values, changes } = fixture()
  const prepare = changes[0].prepare
  changes[0].prepare = function (direction) {
    for (const id of ['source', 'target']) {
      assert.throws(() => history.execute(id, 'reentrant', () => { values[id] = 'bad' }, () => {}), /历史事务正在提交/)
      assert.throws(() => history.clear(id), /历史事务正在提交/)
    }
    history.execute('independent', 'unrelated', () => {}, () => {})
    return prepare.call(this, direction)
  }
  try {
    history.executeLinked('move', changes)
    assert.deepEqual(values, { source: '', target: 'value' })
    assert.equal(history.units.independent.undo.length, 1)
  } finally { history.$dispose() }
})

test('adapter validation failure rolls back all content and joint undo preserves later remote fields', () => {
  const { history, values, changes } = fixture(), remote = { source: 0, target: 0 }
  let refuse = true
  for (const id of ['source', 'target']) history.bindContentAdapter(id, {
    capture: () => ({ value: values[id], remote: remote[id] }),
    validate: () => { if (id === 'target' && refuse) throw new Error('server policy refused') },
    restore: () => { throw new Error('linked undo must prepare all owners') },
    prepareRestore: (_base, target) => {
      const old = values[id]
      return { commit() { values[id] = target.value }, rollback() { values[id] = old } }
    },
  })
  try {
    assert.throws(() => history.executeLinked('move', changes), /server policy refused/)
    assert.deepEqual(values, { source: 'value', target: '' })
    refuse = false; history.executeLinked('move', changes)
    remote.source = 12; remote.target = 21
    history.undo('target')
    assert.deepEqual(values, { source: 'value', target: '' })
    assert.deepEqual(remote, { source: 12, target: 21 })
    history.redo('source')
    assert.deepEqual(values, { source: '', target: 'value' })
  } finally { history.$dispose() }
})

test('a failure in the second undo candidate restores the applied move and retains both stacks', () => {
  const { history, values, changes } = fixture()
  const prepare = changes[1].prepare
  changes[1].prepare = function (direction) {
    const publication = prepare.call(this, direction)
    return { ...publication, commit() { publication.commit(); if (direction === 'undo') throw new Error('undo refused') } }
  }
  try {
    const receipts = history.executeLinked('move', changes)
    assert.throws(() => history.undo('source'), /undo refused/)
    assert.deepEqual(values, { source: '', target: 'value' })
    assert.deepEqual(['source', 'target'].map(id => history.captureSavepoint(id)), receipts)
    assert.equal(history.units.source.undo.length, 1); assert.equal(history.units.target.undo.length, 1)
    assert.equal(history.isApplying, false)
  } finally { history.$dispose() }
})

test('embedded contexts delegate linked history to the authority and retain read-only checks', () => {
  const { history, values, changes } = fixture(), pinia = createPinia()
  let readOnly = false
  const release = bindContentHistoryAuthority(pinia, history, () => { if (readOnly) throw new Error('read only') })
  const context = useHistoryStore(pinia)
  try {
    context.executeLinked('move', changes)
    assert.equal(history.units.source.undo.length, 1)
    readOnly = true; assert.throws(() => context.undo('target'), /read only/)
    readOnly = false; context.undo('target')
    assert.deepEqual(values, { source: 'value', target: '' })
  } finally { release(); history.$dispose() }
})
