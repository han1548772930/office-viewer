import { describe, test } from 'vitest'
import assert from 'node:assert/strict'
import { computed } from 'vue'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { documentTextFields, setDocumentTextFields } from '../src/features/document/model/document-text-fields.ts'
import { reserveDocumentFieldOpenRefresh, releaseDocumentFieldOpenRefresh } from '../src/features/document/services/document-field-open-refresh.ts'
import { createDocumentSnapshotHistory, prepareDocumentHistoryCacheRebase, prepareDocumentSnapshotHistoryAmend } from '../src/features/document/services/document-history-cache.ts'

describe('field cache adapter', () => {
  // Contract drafts; execution belongs to the unified validation phase.
  const timestamp = new Date(2030, 5, 15, 13, 24, 0).getTime()
  const caret = offset => ({ anchor: { blockId: 'body', offset }, focus: { blockId: 'body', offset } })
  function fixture() {
    const model = { ...createBlankDocument(), id: 'adapter-document', modified: false }
    const paragraph = { ...createParagraph('oldTail'), id: 'body' }
    setDocumentTextFields(paragraph, [{ id: 'date', field: 'DATE', startOffset: 0, endOffset: 3,
      instruction: 'DATE \\@ "yyyy-MM-dd"', cachedResult: 'old' }])
    model.blocks = [paragraph]
    const studio = new OfficeStudio({ document: model })
    studio.activateDocument(model.id)
    return { studio, document: new FDocument(studio, model.id), model }
  }
  function request(adapter, selection = caret(5)) {
    const state = adapter.getState()
    return { unitId: state.unitId, expectedRevision: state.modelRevision, expectedHistoryGeneration: state.historyGeneration,
      inputGeneration: state.inputGeneration, selection, locale: 'en-US', timestamp }
  }
  const text = model => model.blocks.map(block => block.runs.map(run => run.text).join('')).join('\n')

  test('standalone cache adapter maps the caret and keeps typing marks, dirty, savepoint and both history branches', () => {
    const { studio, document } = fixture()
    try {
      document.setName('First'); document.setName('Second'); document.undo(); document.save()
      document.setInputSelection(caret(5))
      document.executeCommand({ id: 'doc.command.format-text', patch: { bold: true } }, caret(5))
      const adapter = document.getFieldCacheAdapter(), stack = studio.editor.history.units[document.id]
      const history = { undo: stack.undo.length, redo: stack.redo.length, revision: stack.revision,
        saved: stack.savedRevision, generation: stack.generation, dirty: studio.editor.history.isDirty(document.id) }
      const result = adapter.refresh(request(adapter))
      assert.equal(result.accepted, true); assert.equal(result.changed, true); assert.equal(result.selectionCurrent, true)
      assert.equal(text(result.model), '2030-06-15Tail')
      assert.deepEqual(result.selection, caret(12))
      assert.equal(document.getInputMarks().bold, true)
      assert.equal(result.model.modified, false)
      assert.deepEqual({ undo: stack.undo.length, redo: stack.redo.length, revision: stack.revision,
        saved: stack.savedRevision, generation: stack.generation, dirty: studio.editor.history.isDirty(document.id) }, history)
      assert.equal(document.undo(), true); assert.equal(text(document.getModel()), '2030-06-15Tail')
      assert.equal(document.redo(), true); assert.equal(document.getName(), 'First')
      assert.equal(document.redo(), true); assert.equal(document.getName(), 'Second')
      assert.equal(documentTextFields(document.getModel().blocks[0])[0].endOffset, 10)
    } finally { studio.dispose() }
  })

  test('an opening host with a different local caret does not replace the authoritative input session or its marks', () => {
    for (const [offset, mapped] of [[1, 1], [5, 12]]) {
      const { studio, document } = fixture()
      try {
        document.setInputSelection(caret(offset))
        document.executeCommand({ id: 'doc.command.format-text', patch: { bold: true } }, caret(offset))
        const adapter = document.getFieldCacheAdapter(), before = document.getInputState()
        const result = adapter.refresh(request(adapter, caret(0)))
        assert.equal(result.accepted, true); assert.equal(result.changed, true)
        assert.equal(result.selectionCurrent, false)
        assert.deepEqual(result.selection, caret(0))
        assert.deepEqual(document.getInputState().location.selection, caret(mapped))
        assert.equal(document.getInputState().valid, true)
        assert.equal(document.getInputState().generation, before.generation + 1)
        assert.equal(document.getInputMarks().bold, true)
        assert.equal(document.getModel().modified, false)
        assert.equal(studio.editor.history.units[document.id].undo.length, 0)
      } finally { studio.dispose() }
    }
  })

  test('an authoritative caret in a merged tail paragraph moves with the cache while local selection remains independent', () => {
    const model = { ...createBlankDocument(), id: 'adapter-document', modified: false }
    const first = { ...createParagraph('old'), id: 'body' }, tail = { ...createParagraph('Tail'), id: 'tail' }
    setDocumentTextFields(first, [{ id: 'date', field: 'DATE', instruction: 'DATE \\@ "yyyy-MM-dd"',
      startOffset: 0, endOffset: 0, endBlockId: tail.id, cachedResult: 'old\n' }])
    model.blocks = [first, tail]
    const studio = new OfficeStudio({ document: model }), document = new FDocument(studio, model.id)
    studio.activateDocument(model.id)
    try {
      const hostCaret = { anchor: { blockId: 'tail', offset: 2 }, focus: { blockId: 'tail', offset: 2 } }
      document.setInputSelection(hostCaret)
      document.executeCommand({ id: 'doc.command.format-text', patch: { italic: true } }, hostCaret)
      const adapter = document.getFieldCacheAdapter(), result = adapter.refresh(request(adapter, caret(0)))
      assert.equal(result.changed, true); assert.equal(result.selectionCurrent, false)
      assert.equal(document.getModel().blocks.length, 1)
      assert.equal(document.getText(), '2030-06-15Tail')
      assert.deepEqual(document.getInputState().location.selection, caret(12))
      assert.equal(document.getInputMarks().italic, true)
      assert.equal(document.getModel().modified, false)
    } finally { studio.dispose() }
  })

  test('Studio and Facade wrappers share cache identity and one reservation for each history generation', () => {
    const { studio, document } = fixture()
    try {
      const first = document.getFieldCacheAdapter(), second = new FDocument(studio, document.id).getFieldCacheAdapter()
      assert.equal(first, second); assert.equal(first, studio.getDocumentFieldCacheAdapter(document.id))
      assert.equal(first.identity, document.regionalSettings)
      const generation = first.getState().historyGeneration
      assert.equal(reserveDocumentFieldOpenRefresh(first.identity, document.id, generation), true)
      assert.equal(reserveDocumentFieldOpenRefresh(second.identity, document.id, generation), false)
      studio.editor.history.clear(document.id)
      const reopenedGeneration = first.getState().historyGeneration
      assert.notEqual(reopenedGeneration, generation)
      assert.equal(reserveDocumentFieldOpenRefresh(second.identity, document.id, reopenedGeneration), true)
      assert.equal(releaseDocumentFieldOpenRefresh(first.identity, document.id, generation), false)
      assert.equal(releaseDocumentFieldOpenRefresh(second.identity, document.id, reopenedGeneration), true)
    } finally { studio.dispose() }
  })

  test('stale revision, history or input requests reject before command observation and publication', () => {
    const { studio, document } = fixture()
    try {
      const adapter = document.getFieldCacheAdapter(), input = request(adapter), commands = []
      studio.events.addEvent('BeforeCommandExecute', event => commands.push(event.id))
      for (const patch of [{ unitId: 'other' }, { expectedRevision: input.expectedRevision + 1 },
        { expectedHistoryGeneration: input.expectedHistoryGeneration + 1 }, { inputGeneration: 999 }]) {
        assert.deepEqual(adapter.refresh({ ...input, ...patch }), { accepted: false, changed: false })
      }
      assert.deepEqual(commands, []); assert.equal(document.getText(), 'oldTail')
    } finally { studio.dispose() }
  })

  test('BeforeCommandExecute history reentry is checked again even when the content revision is unchanged', () => {
    const { studio, document } = fixture()
    try {
      const adapter = document.getFieldCacheAdapter(), input = request(adapter)
      studio.events.addEvent('BeforeCommandExecute', event => {
        if (event.id === 'doc.command.refresh-header-footer-fields') studio.editor.history.clear(document.id)
      })
      assert.throws(() => adapter.refresh(input), /历史|打开代数/)
      assert.equal(document.isDisposed, true)
      assert.equal(new FDocument(studio, document.id).getText(), 'oldTail')
      assert.equal(studio.editor.history.units[document.id].undo.length, 0)
    } finally { studio.dispose() }
  })

  test('a committed cache remains an accepted change if a command observer closes the document', () => {
    const { studio, document } = fixture()
    try {
      const adapter = document.getFieldCacheAdapter(), input = request(adapter)
      studio.events.addEvent('CommandExecuted', event => {
        if (event.id === 'doc.command.refresh-header-footer-fields') studio.disposeUnit(document.id)
      })
      const result = adapter.refresh(input)
      assert.equal(result.accepted, true); assert.equal(result.changed, true); assert.equal(result.selectionCurrent, false)
      assert.equal(text(result.model), '2030-06-15Tail')
      assert.equal(result.historyGeneration, input.expectedHistoryGeneration)
      assert.equal(adapter.getState(), undefined)
    } finally { studio.dispose() }
  })

  test('navigation from a post-command observer invalidates only selection restoration', () => {
    const { studio, document } = fixture()
    try {
      document.setInputSelection(caret(5))
      const adapter = document.getFieldCacheAdapter()
      studio.events.addEvent('CommandExecuted', event => {
        if (event.id === 'doc.command.refresh-header-footer-fields') document.setInputSelection(caret(0))
      })
      const result = adapter.refresh(request(adapter))
      assert.equal(result.changed, true); assert.equal(result.selectionCurrent, false)
      assert.deepEqual(document.getInputState().location.selection, caret(0))
      assert.equal(document.getText(), '2030-06-15Tail')
    } finally { studio.dispose() }
  })

  test('inactive document cache revisions are observable without deep traversal of its model', () => {
    const { studio, document } = fixture()
    try {
      const adapter = document.getFieldCacheAdapter(), observed = computed(() => adapter.getState()?.modelRevision)
      studio.createDocument({ id: 'another-document' })
      const before = observed.value
      const result = adapter.refresh(request(adapter))
      assert.equal(result.changed, true)
      assert.equal(observed.value, before + 1)
      assert.equal(observed.value, result.modelRevision)
      assert.equal(adapter.refresh(request(adapter)).changed, false)
    } finally { studio.dispose() }
  })
})

describe('field cache history', () => {
  // Drafts for the implementation batch; no validation has been run.
  const timestamp = new Date(2030, 5, 15, 13, 24, 0).getTime()
  const point = offset => ({ blockId: 'body', offset })
  const selection = offset => ({ anchor: point(offset), focus: point(offset) })

  function fixture() {
    const model = createBlankDocument()
    model.id = 'field-history'
    const block = createParagraph('oldTail'); block.id = 'body'
    setDocumentTextFields(block, [{ id: 'date', field: 'DATE', startOffset: 0, endOffset: 3,
      instruction: 'DATE \\@ "yyyy-MM-dd"', cachedResult: 'old' }])
    model.blocks = [block]
    const studio = new OfficeStudio({ document: model })
    return { studio, document: new FDocument(studio, model.id), id: model.id }
  }

  test('on-open updates live, undo and redo caches without changing history or its savepoint', () => {
    const { studio, document, id } = fixture()
    try {
      document.executeCommand({ id: 'doc.command.insert-text', text: '!' }, selection(0))
      document.setName('Renamed')
      assert.equal(document.undo(), true)
      document.save()
      const stack = studio.editor.history.units[id]
      const before = { undo: stack.undo.length, redo: stack.redo.length, revision: stack.revision,
        savedRevision: stack.savedRevision, generation: stack.generation, dirty: studio.editor.history.isDirty(id) }
      const caret = selection(5)
      document.setInputSelection(caret)
      document.executeCommand({ id: 'doc.command.format-text', patch: { bold: true } }, caret)
      const result = document.refreshFields({ locale: 'en-US', timestamp, onOpen: true, selection: caret })
      assert.equal(result.changed, true)
      assert.equal(result.selectionCurrent, true)
      assert.equal(result.selection.focus.offset, 12)
      assert.equal(document.getInputMarks().bold, true)
      assert.equal(document.getText(), '!2030-06-15Tail')
      assert.deepEqual({ undo: stack.undo.length, redo: stack.redo.length, revision: stack.revision,
        savedRevision: stack.savedRevision, generation: stack.generation, dirty: studio.editor.history.isDirty(id) }, before)
      assert.equal(document.getModel().modified, false)
      assert.equal(document.undo(), true)
      assert.equal(document.getText(), '2030-06-15Tail')
      assert.equal(documentTextFields(document.getModel().blocks[0])[0].endOffset, 10)
      assert.equal(document.redo(), true)
      assert.equal(document.getText(), '!2030-06-15Tail')
      assert.equal(document.redo(), true)
      assert.equal(document.getName(), 'Renamed')
      assert.equal(document.getText(), '!2030-06-15Tail')
    } finally { studio.dispose() }
  })

  test('already-current live caches still rebase historical field results on open', () => {
    const { studio, document } = fixture()
    try {
      assert.equal(document.refreshFields({ locale: 'en-US', timestamp }).changed, true)
      const before = studio.editor.history.units[document.id].undo.length
      assert.equal(document.refreshFields({ locale: 'en-US', timestamp, onOpen: true }).changed, false)
      assert.equal(studio.editor.history.units[document.id].undo.length, before)
      assert.equal(document.undo(), true)
      assert.equal(document.getText(), '2030-06-15Tail')
    } finally { studio.dispose() }
  })

  test('reopening relocates pending insertions and deletions in live content and both history branches', () => {
    const { studio, document, id } = fixture()
    try {
      document.setRevisionTracking(true)
      document.executeCommand({ id: 'doc.command.insert-text', text: '??' }, selection(4))
      const [insertion] = document.getReviewState().items
      document.executeCommand({ id: 'doc.command.insert-text', text: '' }, { anchor: point(6), focus: point(7) })
      const deletion = document.getReviewState().items.find(item => item.kind === 'deletion')
      assert.equal(deletion.text, 'a')
      assert.equal(document.undo(), true)
      document.save()
      const stack = studio.editor.history.units[id]
      const savepoint = [stack.revision, stack.savedRevision, stack.undo.length, stack.redo.length]

      assert.equal(document.refreshFields({ locale: 'en-US', timestamp, onOpen: true }).changed, true)
      assert.equal(document.getText(), '2030-06-15T??ail')
      const anchors = () => document.getReviewState().items.map(item =>
        [item.id, item.text, item.selection.anchor.blockId, item.selection.anchor.offset, item.selection.focus.offset])
      assert.deepEqual(anchors(), [[insertion.id, '??', 'body', 11, 13]])
      assert.deepEqual([stack.revision, stack.savedRevision, stack.undo.length, stack.redo.length], savepoint)
      assert.equal(document.undo(), true)
      assert.deepEqual(anchors(), [])
      assert.equal(document.getText(), '2030-06-15Tail')
      assert.equal(document.redo(), true)
      assert.deepEqual(anchors(), [[insertion.id, '??', 'body', 11, 13]])
      assert.equal(document.redo(), true)
      assert.deepEqual(anchors(), [[insertion.id, '??', 'body', 11, 13], [deletion.id, 'a', 'body', 13, 13]])
      const reopened = new OfficeStudio({ document: document.save() })
      try {
        assert.deepEqual(new FDocument(reopened, document.id).getReviewState().items.map(item =>
          [item.id, item.selection.anchor.offset]), [[insertion.id, 11], [deletion.id, 13]])
      } finally { reopened.dispose() }
    } finally { studio.dispose() }
  })

  test('explicit field refresh also stays untracked in a local-only session without revision metadata', () => {
    const { studio, document } = fixture()
    try {
      document.setLocalRevisionTracking(true)
      assert.equal(document.refreshFields({ locale: 'en-US', timestamp }).changed, true)
      assert.equal(document.getText(), '2030-06-15Tail')
      assert.deepEqual(document.getReviewState().items, [])
      document.executeCommand({ id: 'doc.command.insert-text', text: '!' }, selection(11))
      assert.deepEqual(document.getReviewState().items.map(item => item.text), ['!'])
    } finally { studio.dispose() }
  })

  test('explicit cross-paragraph refresh moves the tail revision and records only the cache undo', () => {
    const model = { ...createBlankDocument(), id: 'cross-paragraph-field-revisions' }
    const first = { ...createParagraph('old'), id: 'body' }, tail = { ...createParagraph('Tail'), id: 'tail' }
    setDocumentTextFields(first, [{ id: 'date', field: 'DATE', instruction: 'DATE \\@ "yyyy-MM-dd"',
      startOffset: 0, endOffset: 0, endBlockId: tail.id, cachedResult: 'old\n' }])
    model.blocks = [first, tail]
    const studio = new OfficeStudio({ document: model }), document = new FDocument(studio, model.id)
    try {
      document.setRevisionTracking(true)
      const caret = { blockId: 'tail', offset: 1 }
      document.executeCommand({ id: 'doc.command.insert-text', text: '!' }, { anchor: caret, focus: caret })
      const [before] = document.getReviewState().items
      assert.equal(document.refreshFields({ locale: 'en-US', timestamp }).changed, true)
      const [after] = document.getReviewState().items
      assert.equal(document.getText(), '2030-06-15T!ail')
      assert.equal(document.getReviewState().items.length, 1)
      assert.equal(after.id, before.id)
      assert.deepEqual(after.selection.anchor, point(11))
      assert.equal(document.undo(), true)
      assert.deepEqual(document.getReviewState().items[0].selection.anchor, caret)
      assert.equal(document.redo(), true)
      assert.deepEqual(document.getReviewState().items[0].selection.anchor, point(11))
    } finally { studio.dispose() }
  })

  test('a failed cache projection cannot partially rewrite retained history snapshots', () => {
    const before = { ...createBlankDocument(), id: 'cache-before', name: 'Before' }
    const after = { ...before, name: 'After' }
    let published
    const callbacks = createDocumentSnapshotHistory(before, after, model => { published = model })
    let projections = 0
    assert.throws(() => prepareDocumentHistoryCacheRebase([callbacks], snapshot => {
      snapshot.name = 'Projected'
      if (++projections === 2) throw new Error('invalid cached field')
      return snapshot
    }), /invalid cached field/)
    callbacks.undo(); assert.equal(published.name, 'Before')
    callbacks.redo(); assert.equal(published.name, 'After')
  })

  test('derived cache publication retains redo and prevents nested content-history edits', () => {
    const { studio, document, id } = fixture()
    try {
      document.setName('First'); document.setName('Second'); document.undo()
      const stack = studio.editor.history.units[id], savepoint = studio.editor.history.captureSavepoint(id)
      studio.editor.history.publishDerived(id, () => {
        assert.throws(() => document.setName('Nested'), /历史事务正在提交/)
      })
      assert.equal(stack.redo.length, 1)
      assert.deepEqual(studio.editor.history.captureSavepoint(id), savepoint)
      assert.equal(document.getName(), 'First')
    } finally { studio.dispose() }
  })

  test('a TOC history amendment retains the original undo pair and rebases the final redo cache', () => {
    const before = { ...createBlankDocument(), name: 'Before' }, inserted = { ...before, name: 'Inserted' }, settled = { ...before, name: 'Settled' }
    let published
    const entry = createDocumentSnapshotHistory(before, inserted, value => { published = value })
    const amendment = prepareDocumentSnapshotHistoryAmend(entry, settled, value => { published = value })
    entry.redo(); assert.equal(published.name, 'Inserted')
    amendment.redo(); assert.equal(published.name, 'Settled')
    const merged = { ...entry, redo: amendment.redo }
    prepareDocumentHistoryCacheRebase([merged], value => ({ ...value, name: value.name + ':cached' }))()
    merged.undo(); assert.equal(published.name, 'Before:cached')
    merged.redo(); assert.equal(published.name, 'Settled:cached')
  })

  test('an amendment rejected before publication or throwing during publication cannot alter retained snapshot caches', () => {
    const before = { ...createBlankDocument(), name: 'Before' }, after = { ...before, name: 'Inserted' }
    let published
    const entry = createDocumentSnapshotHistory(before, after, value => { published = value })
    prepareDocumentSnapshotHistoryAmend(entry, { ...after, name: 'Never published' }, value => { published = value })
    entry.redo(); assert.equal(published.name, 'Inserted')
    const throwing = prepareDocumentSnapshotHistoryAmend(entry, { ...after, name: 'Failed' }, () => { throw new Error('publish refused') })
    assert.throws(() => throwing.redo(), /publish refused/)
    prepareDocumentHistoryCacheRebase([entry], value => ({ ...value, name: value.name + ':cached' }))()
    entry.undo(); assert.equal(published.name, 'Before:cached')
    entry.redo(); assert.equal(published.name, 'Inserted:cached')
  })
})
