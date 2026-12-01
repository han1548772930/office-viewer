import { describe, test, afterAll, beforeAll } from 'vitest'
import assert from 'node:assert/strict'
import { createPinia } from 'pinia'
import { watch } from 'vue'
import { useHistoryStore } from '../src/stores/historyStore.ts'
import { EventHub } from '../src/api/events.ts'
import { createServer } from 'vite'

describe('history amend', () => {
  test('a paste option replaces the top redo while a single undo restores the original content and savepoint', () => {
    const history = useHistoryStore(createPinia())
    history.activate('book')
    const before = history.captureSavepoint('book')
    let cell = 'original'
    try {
      history.execute('book', 'paste all', () => { cell = 'all' }, () => { cell = 'original' })
      const paste = history.captureSavepoint('book'), originalUndo = history.units.book.undo[0].undo
      history.markSaved('book', paste)
      assert.equal(history.amend('book', paste, 'paste values', () => { cell = 'values' }), true)
      const amended = history.captureSavepoint('book')
      assert.equal(history.units.book.undo.length, 1)
      assert.equal(history.units.book.undo[0].undo, originalUndo)
      assert.equal(history.units.book.undo[0].before, before.revision)
      assert.ok(amended.revision > paste.revision)
      assert.equal(history.isDirty('book'), true)
      history.undo(); assert.equal(cell, 'original')
      assert.equal(history.captureSavepoint('book').revision, before.revision)
      history.redo(); assert.equal(cell, 'values')
      assert.deepEqual(history.captureSavepoint('book'), amended)
    } finally { history.$dispose() }
  })

  test('recent-paste amendment rejects a different unit, an undo branch, intervening edits and a reopened history', () => {
    const history = useHistoryStore(createPinia())
    history.activate('book')
    let calls = 0
    try {
      history.execute('book', 'paste', () => {}, () => {})
      const paste = history.captureSavepoint('book')
      assert.equal(history.amend('other', paste, 'wrong unit', () => { calls++ }), false)
      history.undo()
      assert.equal(history.amend('book', paste, 'undone paste', () => { calls++ }), false)
      history.redo()
      history.execute('book', 'later edit', () => {}, () => {})
      assert.equal(history.amend('book', paste, 'stale paste', () => { calls++ }), false)
      history.clear('book')
      history.execute('book', 'new paste', () => {}, () => {})
      assert.equal(history.amend('book', paste, 'old generation', () => { calls++ }), false)
      assert.equal(calls, 0)
    } finally { history.$dispose() }
  })

  test('amendment publication observes the final stack and rejects same-unit callback reentrancy', () => {
    const history = useHistoryStore(createPinia())
    history.activate('book')
    let content = 'before'
    history.execute('book', 'paste', () => { content = 'all' }, () => { content = 'before' })
    const paste = history.captureSavepoint('book'), seen = []
    const stop = watch(() => history.isApplying, applying => {
      if (!applying) seen.push({ content, count: history.units.book.undo.length, revision: history.units.book.revision })
    }, { flush: 'sync' })
    try {
      assert.equal(history.amend('book', paste, 'values', () => {
        assert.equal(history.amend('book', paste, 'nested', () => { content = 'bad' }), false)
        assert.throws(() => history.execute('book', 'nested edit', () => { content = 'bad' }, () => {}), /历史事务正在提交/)
        content = 'values'
      }), true)
      assert.deepEqual(seen, [{ content: 'values', count: 1, revision: history.units.book.revision }])
    } finally { stop(); history.$dispose() }
  })

  test('a refused amendment does not change history or saved revision and releases publication state', () => {
    const history = useHistoryStore(createPinia())
    history.activate('book')
    history.execute('book', 'paste', () => {}, () => {})
    const paste = history.captureSavepoint('book'), entry = history.units.book.undo[0]
    try {
      assert.throws(() => history.amend('book', paste, 'refused', () => { throw new Error('candidate refused') }), /candidate refused/)
      assert.equal(history.isApplying, false)
      assert.equal(history.units.book.undo[0], entry)
      assert.deepEqual(history.captureSavepoint('book'), paste)
      assert.equal(history.canAmend('book', paste), true)
    } finally { history.$dispose() }
  })
})

describe('history publication', () => {
  test('history publication resumes after stack and revision updates on execute, undo and redo', () => {
    const history = useHistoryStore(createPinia()), notifications = []
    history.activate('book')
    let content = 'before'
    const stop = watch(() => history.isApplying, applying => {
      if (!applying) notifications.push({ content, undo: history.units.book.undo.length, redo: history.units.book.redo.length, dirty: history.isDirty('book') })
    }, { flush: 'sync' })
    try {
      history.execute('book', 'change', () => { assert.equal(history.isApplying, true); content = 'after' },
        () => { assert.equal(history.isApplying, true); content = 'before' })
      history.undo(); history.redo()
      assert.deepEqual(notifications, [
        { content: 'after', undo: 1, redo: 0, dirty: true },
        { content: 'before', undo: 0, redo: 1, dirty: false },
        { content: 'after', undo: 1, redo: 0, dirty: true },
      ])
    } finally { stop(); history.$dispose() }
  })

  test('failed history callbacks release the publication scope and do not insert or remove an entry', () => {
    const history = useHistoryStore(createPinia())
    history.activate('book')
    try {
      assert.throws(() => history.execute('book', 'fail', () => { throw new Error('prepare refused') }, () => {}), /prepare refused/)
      assert.equal(history.isApplying, false); assert.equal(history.units.book.undo.length, 0)
      history.execute('book', 'valid', () => {}, () => { throw new Error('replay refused') })
      assert.throws(() => history.undo(), /replay refused/)
      assert.equal(history.isApplying, false); assert.equal(history.units.book.undo.length, 1); assert.equal(history.units.book.redo.length, 0)
    } finally { history.$dispose() }
  })

  test('same-document reentrant history changes reject before mutation while another document keeps an independent transaction', () => {
    const history = useHistoryStore(createPinia())
    history.activate('first')
    let first = 0, second = 0
    try {
      history.execute('first', 'first edit', () => {
        assert.throws(() => history.execute('first', 'nested first edit', () => { first = 99 }, () => {}), /历史事务正在提交/)
        assert.throws(() => history.clear('first'), /历史事务正在提交/)
        history.execute('second', 'second edit', () => { second = 2 }, () => { second = 0 })
        first = 1
      }, () => {
        assert.throws(() => history.undo(), /历史事务正在提交/)
        first = 0
      })
      assert.equal(first, 1); assert.equal(second, 2)
      assert.equal(history.units.first.undo.length, 1); assert.equal(history.units.second.undo.length, 1)
      history.undo(); assert.equal(first, 0); assert.equal(second, 2)
      history.activate('second'); history.undo(); assert.equal(second, 0)
      assert.equal(history.isApplying, false)
    } finally { history.$dispose() }
  })

  test('a settled history listener can start a second edit in the same unit with two independent replay steps', () => {
    const history = useHistoryStore(createPinia())
    history.activate('book')
    let content = '', nested = false
    const stop = watch(() => history.isApplying, applying => {
      if (!applying && !nested) {
        nested = true
        assert.equal(history.units.book.undo.length, 1)
        history.execute('book', 'second edit', () => { content = 'AB' }, () => { content = 'A' })
      }
    }, { flush: 'sync' })
    try {
      history.execute('book', 'first edit', () => { content = 'A' }, () => { content = '' })
      assert.equal(content, 'AB'); assert.equal(history.units.book.undo.length, 2); assert.equal(history.isApplying, false)
      history.undo(); assert.equal(content, 'A')
      history.undo(); assert.equal(content, '')
      history.redo(); assert.equal(content, 'A')
      history.redo(); assert.equal(content, 'AB')
    } finally { stop(); history.$dispose() }
  })

  test('settled observations copy payloads, continue after failures and leave Before dispatch exceptions observable', () => {
    const hub = new EventHub(), seen = [], failure = new Error('observer failed')
    hub.addEvent('changed', event => { event.value = 9; throw failure })
    hub.addEvent('changed', event => seen.push(event.value))
    assert.deepEqual(hub.emitSettled('changed', () => ({ value: 1 })), [{ eventName: 'changed', error: failure }])
    assert.deepEqual(seen, [1])
    hub.addEvent('before', () => { throw failure })
    assert.throws(() => hub.emit('before', { cancel: false }), error => error === failure)
    hub.clear()
  })
})

describe('history savepoint', () => {
  let server
  let useHistoryStore
  let CommandBus

  beforeAll(async () => {
    server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
    ;({ useHistoryStore } = await server.ssrLoadModule('/packages/office-studio/src/stores/historyStore.ts'))
    ;({ CommandBus } = await server.ssrLoadModule('/packages/office-studio/src/services/commandBus.ts'))
  })

  afterAll(async () => { await server?.close() })

  test('savepoints describe the exported revision, including an undo/redo branch', () => {
    const history = useHistoryStore(createPinia())
    history.activate('book')
    let value = 0
    history.execute('book', 'first', () => { value = 1 }, () => { value = 0 })
    const savepoint = history.captureSavepoint('book')
    history.execute('book', 'second', () => { value = 2 }, () => { value = 1 })
    assert.equal(history.markSaved('book', savepoint), true)
    assert.equal(history.isDirty('book'), true, 'finishing an older export must not save newer edits')
    assert.equal(history.undo(), 'second')
    assert.equal(value, 1)
    assert.equal(history.isDirty('book'), false)
    assert.equal(history.redo(), 'second')
    assert.equal(history.isDirty('book'), true)
    history.undo()
    history.execute('book', 'branch', () => { value = 3 }, () => { value = 1 })
    assert.equal(history.canRedo, false)
    history.undo()
    assert.equal(value, 1)
    assert.equal(history.isDirty('book'), false)
  })

  test('clearing a unit invalidates savepoints from its former history', () => {
    const history = useHistoryStore(createPinia())
    history.activate('reused-id')
    const token = history.captureSavepoint('reused-id')
    history.clear('reused-id')
    history.execute('reused-id', 'new document edit', () => {}, () => {})
    const before = history.units['reused-id'].savedRevision
    assert.equal(history.markSaved('reused-id', token), false)
    assert.equal(history.units['reused-id'].savedRevision, before)
    assert.equal(history.isDirty('reused-id'), true)
  })

  test('document IDs cannot collide with Object prototype properties', () => {
    const history = useHistoryStore(createPinia())
    for (const id of ['__proto__', 'constructor', 'toString']) {
      history.activate(id)
      let value = 0
      history.execute(id, `edit ${id}`, () => { value = 1 }, () => { value = 0 })
      assert.equal(history.canUndo, true)
      history.undo()
      assert.equal(value, 0)
      assert.equal(history.isDirty(id), false)
    }
  })

  test('failed undo and redo retain the command for retry', () => {
    const bus = new CommandBus()
    const context = { value: 0, blockUndo: false, blockRedo: false }
    bus.execute({
      id: 'test.command.edit', label: 'edit',
      execute(state) { if (state.blockRedo) throw new Error('redo rejected'); state.value = 1 },
      undo(state) { if (state.blockUndo) throw new Error('undo rejected'); state.value = 0 },
    }, context)
    context.blockUndo = true
    assert.throws(() => bus.undo(context), /undo rejected/)
    assert.equal(bus.canUndo(), true)
    assert.equal(bus.canRedo(), false)
    context.blockUndo = false
    bus.undo(context)
    context.blockRedo = true
    assert.throws(() => bus.redo(context), /redo rejected/)
    assert.equal(bus.canRedo(), true)
    assert.equal(bus.canUndo(), false)
    context.blockRedo = false
    bus.redo(context)
    assert.equal(context.value, 1)
  })

  test('a failed command leaves revision, savepoint and redo history unchanged', () => {
    const history = useHistoryStore(createPinia())
    history.activate('book')
    history.execute('book', 'accepted', () => {}, () => {})
    history.undo()
    const saved = history.captureSavepoint('book')
    assert.throws(() => history.execute('book', 'rejected', () => { throw new Error('validation failed') }, () => {}), /validation failed/)
    assert.deepEqual(history.captureSavepoint('book'), saved)
    assert.equal(history.canUndo, false)
    assert.equal(history.canRedo, true)
    assert.equal(history.isDirty('book'), false)
  })
})
