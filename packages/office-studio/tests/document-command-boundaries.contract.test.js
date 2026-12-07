import { describe, afterAll, beforeAll, test, afterEach } from 'vitest'
import assert from 'node:assert/strict'
import { createPinia } from 'pinia'
import { createServer } from 'vite'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, collapsedSelection } from '../src/features/document/model/document-model.ts'
import { watch } from 'vue'
import { DEFAULT_DOCUMENT_SECTION_ID } from '../src/features/document/services/section-header-footer.ts'
import { documentSectionSetup } from '../src/features/document/services/document-settings.ts'

describe('command boundaries', () => {
  let server
  let commands
  let modelUtils
  let domain
  let useEditorStore

  beforeAll(async () => {
    server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
    commands = await server.ssrLoadModule('/packages/office-studio/src/features/document/commands/document-commands.ts')
    modelUtils = await server.ssrLoadModule('/packages/office-studio/src/features/document/model/document-model.ts')
    domain = await server.ssrLoadModule('/packages/office-studio/src/domain/model.ts')
    ;({ useEditorStore } = await server.ssrLoadModule('/packages/office-studio/src/stores/editorStore.ts'))
  })
  afterAll(async () => { await server?.close() })

  function paragraph(id, text) { return { ...modelUtils.createParagraph(text), id } }
  function documentWith(blocks) { return { ...domain.createBlankDocument(), id: 'boundary-doc', blocks } }
  const snapshot = (value) => JSON.parse(JSON.stringify(value))
  function selection(from, fromOffset, to, toOffset) {
    return { anchor: { blockId: from, offset: fromOffset }, focus: { blockId: to, offset: toOffset } }
  }

  test('forward and reverse paragraph ranges exclude the next paragraph at offset zero', () => {
    for (const reverse of [false, true]) {
      const model = documentWith([paragraph('one', 'Alpha'), paragraph('two', 'Beta'), paragraph('three', 'Gamma')])
      const range = selection('one', 2, 'two', 0)
      if (reverse) [range.anchor, range.focus] = [range.focus, range.anchor]
      const untouched = structuredClone(model.blocks.slice(1))
      assert.deepEqual(commands.selectedTargets(model, range), [{ blockId: 'one' }])
      commands.executeDocumentCommand(model, range, { id: 'doc.command.format-paragraph', patch: { align: 'center', indent: 2 } })
      assert.equal(model.blocks[0].style.align, 'center')
      assert.equal(model.blocks[0].style.indent, 2)
      assert.deepEqual(model.blocks.slice(1), untouched)
    }
  })

  test('a positive end offset includes the final paragraph, while a collapsed caret includes only its own paragraph', () => {
    const model = documentWith([paragraph('one', 'Alpha'), paragraph('two', 'Beta'), paragraph('three', 'Gamma')])
    commands.executeDocumentCommand(model, selection('one', 2, 'two', 1), { id: 'doc.command.format-paragraph', patch: { align: 'right' } })
    assert.deepEqual(model.blocks.map((block) => block.style.align), ['right', 'right', 'left'])
    commands.executeDocumentCommand(model, selection('two', 0, 'two', 0), { id: 'doc.command.format-paragraph', patch: { lineHeight: 2 } })
    assert.deepEqual(model.blocks.map((block) => block.style.lineHeight), [1.5, 2, 1.5])
  })

  test('heading and list commands preserve the first unselected paragraph and its text runs', () => {
    for (const type of ['heading', 'bullet', 'numbered', 'checklist', 'quote']) {
      const model = documentWith([paragraph('one', 'Alpha'), paragraph('two', 'Beta')])
      const untouched = structuredClone(model.blocks[1])
      commands.executeDocumentCommand(model, selection('one', 0, 'two', 0), { id: 'doc.command.set-block-type', type, level: 1 })
      assert.equal(model.blocks[0].type, type)
      assert.deepEqual(model.blocks[1], untouched)
    }
  })

  test('checklist commands preserve an unchecked shared list model, toggle one item, and exit after an empty item', () => {
    const model = documentWith([paragraph('one', 'Prepare files'), paragraph('two', 'Review changes'), paragraph('three', '')])
    const originalTail = structuredClone(model.blocks[2])
    commands.executeDocumentCommand(model, selection('one', 0, 'two', 1), { id: 'doc.command.set-block-type', type: 'checklist' })
    const [first, second] = model.blocks
    assert.deepEqual(model.blocks.map((block) => block.type), ['checklist', 'checklist', 'paragraph'])
    assert.equal(first.checklist.checked, false)
    assert.equal(second.checklist.checked, false)
    assert.equal(first.checklist.listId, second.checklist.listId)
    commands.executeDocumentCommand(model, selection('two', 0, 'two', 0), { id: 'doc.command.toggle-checklist-item', blockId: 'two' })
    assert.equal(first.checklist.checked, false)
    assert.equal(second.checklist.checked, true)
    commands.executeDocumentCommand(model, selection('one', 'Prepare files'.length, 'one', 'Prepare files'.length), { id: 'doc.command.insert-text', text: '\n' })
    assert.equal(model.blocks[1].type, 'checklist')
    assert.equal(model.blocks[1].checklist.checked, false)
    assert.equal(model.blocks[1].checklist.listId, first.checklist.listId)
    assert.deepEqual(model.blocks[3], originalTail)
    commands.executeDocumentCommand(model, selection(model.blocks[1].id, 0, model.blocks[1].id, 0), { id: 'doc.command.insert-text', text: '\n' })
    assert.equal(model.blocks[1].type, 'paragraph')
    assert.equal(model.blocks[1].checklist, undefined)
    assert.equal(model.blocks[2].type, 'checklist')
  })

  test('table-cell paragraph formatting obeys the same half-open boundary', () => {
    const table = paragraph('table', '')
    table.type = 'table'
    table.runs = []
    table.metadata.table = { rows: [{ id: 'row', cells: [{ id: 'cell', blocks: [paragraph('cell-one', 'Alpha'), paragraph('cell-two', 'Beta')], style: {}, rowSpan: 1, colSpan: 1 }] }] }
    const model = documentWith([table, paragraph('after', 'After')])
    const cell = table.metadata.table.rows[0].cells[0]
    const untouched = structuredClone(cell.blocks[1])
    const range = {
      anchor: { blockId: 'table', row: 0, col: 0, cellBlockId: 'cell-one', offset: 1 },
      focus: { blockId: 'table', row: 0, col: 0, cellBlockId: 'cell-two', offset: 0 },
    }
    commands.executeDocumentCommand(model, range, { id: 'doc.command.format-paragraph', patch: { align: 'center' } })
    assert.equal(cell.blocks[0].style.align, 'center')
    assert.deepEqual(cell.blocks[1], untouched)
    assert.equal(model.blocks[1].style.align, 'left')
  })

  test('character formatting leaves excluded paragraph run IDs intact and collapsed formatting is a no-op', () => {
    const model = documentWith([paragraph('one', 'Alpha'), paragraph('two', 'Beta')])
    const untouched = structuredClone(model.blocks[1])
    commands.executeDocumentCommand(model, selection('one', 1, 'two', 0), { id: 'doc.command.format-text', patch: { bold: true } })
    assert.equal(model.blocks[0].runs.map((run) => run.text).join(''), 'Alpha')
    assert.equal(model.blocks[0].runs.at(-1).bold, true)
    assert.deepEqual(model.blocks[1], untouched)
    const before = structuredClone(model)
    commands.executeDocumentCommand(model, selection('two', 0, 'two', 0), { id: 'doc.command.format-text', patch: { italic: true } })
    assert.deepEqual(model, before)
  })

  test('replacement through a next-paragraph offset-zero boundary still preserves its complete tail', () => {
    const model = documentWith([paragraph('one', 'Alpha'), paragraph('two', 'Beta'), paragraph('three', 'Gamma')])
    commands.executeDocumentCommand(model, selection('one', 2, 'two', 0), { id: 'doc.command.insert-text', text: 'X' })
    assert.deepEqual(model.blocks.map((block) => [block.id, block.runs.map((run) => run.text).join('')]), [['one', 'AlXBeta'], ['three', 'Gamma']])
  })

  test('a replacement at a locked boundary relocates the unchanged protected content and retains its lock', () => {
    const model = documentWith([paragraph('one', 'Alpha'), paragraph('two', 'Beta')])
    model.contentControls = [{ id: 'boundary-control', type: 'text', blockId: 'two', startOffset: 0, endOffset: 4, lock: 'sdtContentLocked' }]
    commands.executeDocumentCommand(model, selection('one', 2, 'two', 0), { id: 'doc.command.insert-text', text: 'X' })
    assert.equal(model.blocks[0].runs.map(run => run.text).join(''), 'AlXBeta')
    assert.deepEqual(model.contentControls.map(control => [control.blockId, control.startOffset, control.endOffset, control.lock]), [['one', 3, 7, 'sdtContentLocked']])
    const relocated = structuredClone(model)
    assert.throws(() => commands.executeDocumentCommand(model, selection('one', 4, 'one', 5), { id: 'doc.command.insert-text', text: 'X' }), /locked/)
    assert.deepEqual(model, relocated)
  })

  test('section and column breaks split selected text into undoable body markers', () => {
    for (const command of [
      { id: 'doc.command.insert-section-break', type: 'nextPage' },
      { id: 'doc.command.insert-section-break', type: 'continuous' },
      { id: 'doc.command.insert-section-break', type: 'nextColumn' },
      { id: 'doc.command.insert-section-break', type: 'evenPage' },
      { id: 'doc.command.insert-section-break', type: 'oddPage' },
      { id: 'doc.command.insert-column-break' },
    ]) {
      const model = documentWith([paragraph('one', 'Alpha Beta'), paragraph('kept', 'Tail')])
      const kept = snapshot(model.blocks[1])
      const setup = structuredClone(documentSectionSetup(model, DEFAULT_DOCUMENT_SECTION_ID))
      delete setup.pageNumberStart; delete setup.sectionStart
      const inserted = commands.executeDocumentCommand(model, selection('one', 5, 'one', 5), command)
      const marker = model.blocks[1]
      assert.equal(marker.type, command.id === 'doc.command.insert-column-break' ? 'columnBreak' : 'sectionBreak')
      if (command.id === 'doc.command.insert-section-break') assert.deepEqual(marker.sectionBreak, { type: command.type, setup })
      assert.equal(model.blocks[0].runs.map((run) => run.text).join(''), 'Alpha')
      assert.equal(model.blocks[2].runs.map((run) => run.text).join(''), ' Beta')
      assert.deepEqual(snapshot(model.blocks[3]), kept)

      commands.executeDocumentCommand(model, selection(inserted.focus.blockId, 0, inserted.focus.blockId, 0), { id: 'doc.command.delete', direction: -1 })
      assert.equal(model.blocks.some((block) => block.type === 'sectionBreak' || block.type === 'columnBreak'), false)
      assert.equal(model.blocks[1].runs.map((run) => run.text).join(''), ' Beta')
    }
  })

  test('section and column breaks reject table-cell selections before changing the model', () => {
    const table = paragraph('table', '')
    table.type = 'table'
    table.runs = []
    table.metadata.table = { rows: [{ id: 'row', cells: [{ id: 'cell', blocks: [paragraph('cell-p', 'Cell')], style: {}, rowSpan: 1, colSpan: 1 }] }] }
    for (const command of [
      { id: 'doc.command.insert-section-break', type: 'nextPage' },
      { id: 'doc.command.insert-column-break' },
    ]) {
      const model = documentWith([table])
      const before = snapshot(model)
      const point = { blockId: 'table', row: 0, col: 0, cellBlockId: 'cell-p', offset: 2 }
      assert.throws(() => commands.executeDocumentCommand(model, { anchor: point, focus: point }, command), { name: 'RangeError', message: /顶层正文/ })
      assert.deepEqual(snapshot(model), before)
    }
  })

  test('section break insertion is recorded in document history and restored by undo and redo', () => {
    const editor = useEditorStore(createPinia())
    editor.document.replace(documentWith([paragraph('one', 'Alpha'), paragraph('two', 'Beta')]))
    editor.setActiveKind('document')
    const before = snapshot(editor.document.model)
    const draft = snapshot(before)
    commands.executeDocumentCommand(draft, selection('one', 2, 'one', 2), { id: 'doc.command.insert-section-break', type: 'oddPage' })

    assert.equal(editor.replaceDocumentFromView(draft), true)
    assert.equal(editor.state.document.blocks[1].sectionBreak.type, 'oddPage')
    editor.undo()
    assert.deepEqual(snapshot(editor.document.model), before)
    editor.redo()
    assert.equal(editor.state.document.blocks[1].sectionBreak.type, 'oddPage')
  })

  test('an empty paragraph selected through its paragraph break is included', () => {
    const model = documentWith([paragraph('empty', ''), paragraph('next', 'Next')])
    commands.executeDocumentCommand(model, selection('empty', 0, 'next', 0), { id: 'doc.command.set-block-type', type: 'heading', level: 2 })
    assert.equal(model.blocks[0].type, 'heading')
    assert.equal(model.blocks[0].level, 2)
    assert.equal(model.blocks[1].type, 'paragraph')
  })

  test('mixed list selections apply one list type to the range and toggle off only when all selected paragraphs match', () => {
    for (const type of ['bullet', 'numbered']) {
      const model = documentWith([paragraph('one', 'Already listed'), paragraph('two', 'Plain paragraph'), paragraph('tail', 'Unselected')])
      model.blocks[0].type = type
      model.blocks[0].level = 2
      model.blocks[2].type = type
      const tail = structuredClone(model.blocks[2])
      const range = selection('one', 0, 'tail', 0)
      commands.executeDocumentCommand(model, range, { id: 'doc.command.set-block-type', type })
      assert.deepEqual(model.blocks.slice(0, 2).map((block) => block.type), [type, type])
      assert.deepEqual(model.blocks.slice(0, 2).map((block) => block.level), [2, 0], 'existing list nesting survives reapplication')
      assert.deepEqual(model.blocks[2], tail)
      commands.executeDocumentCommand(model, range, { id: 'doc.command.set-block-type', type })
      assert.deepEqual(model.blocks.slice(0, 2).map((block) => block.type), ['paragraph', 'paragraph'])
      assert.deepEqual(model.blocks.slice(0, 2).map((block) => block.level), [0, 0])
      assert.deepEqual(model.blocks[2], tail)
    }
  })

  test('paragraph range commands replay through the shared document history and return to the saved revision', () => {
    const editor = useEditorStore(createPinia())
    editor.document.replace({ ...editor.state.document, blocks: [paragraph('one', 'Alpha'), paragraph('two', 'Beta')] })
    editor.setActiveKind('document')
    const before = snapshot(editor.document.model)
    const draft = snapshot(before)
    commands.executeDocumentCommand(draft, selection('one', 1, 'two', 0), { id: 'doc.command.format-paragraph', patch: { align: 'center' } })
    assert.equal(editor.replaceDocumentFromView(draft), true)
    assert.equal(editor.state.document.modified, true)
    assert.equal(editor.state.document.blocks[0].style.align, 'center')
    assert.deepEqual(snapshot(editor.document.model.blocks[1]), before.blocks[1])
    editor.undo()
    assert.deepEqual(snapshot(editor.document.model), before)
    assert.equal(editor.state.document.modified, false)
    editor.redo()
    assert.equal(editor.state.document.blocks[0].style.align, 'center')
    editor.markSaved()
    const collapsed = snapshot(editor.document.model)
    commands.executeDocumentCommand(collapsed, selection('two', 0, 'two', 0), { id: 'doc.command.format-text', patch: { bold: true } })
    assert.equal(editor.replaceDocumentFromView(collapsed), false)
    assert.equal(editor.state.document.modified, false)
  })

  test('applying an existing character format or formatting only a paragraph break preserves run identities', () => {
    const model = documentWith([paragraph('one', 'Alpha'), paragraph('two', 'Beta')])
    const before = structuredClone(model)
    commands.executeDocumentCommand(model, selection('one', 1, 'one', 4), { id: 'doc.command.format-text', patch: { bold: false, fontFamily: model.blocks[0].runs[0].fontFamily } })
    assert.deepEqual(model, before)
    commands.executeDocumentCommand(model, selection('one', 5, 'two', 0), { id: 'doc.command.format-text', patch: { bold: true } })
    assert.deepEqual(model, before)
  })
})

describe('command cancellation', () => {
  function fixture(context) {
    const model = createBlankDocument(); model.id = 'cancel-contract'; model.blocks = [{ ...createParagraph('Before'), id: 'body' }]
    const studio = new OfficeStudio({ document: model, currentUserId: 'editor' }); studio.activateDocument(model.id)
    context.onTestFinished(() => studio.dispose())
    const document = new FDocument(studio, model.id), selection = collapsedSelection({ blockId: 'body', offset: 0 })
    document.setInputSelection(selection)
    return { studio, document, selection }
  }

  test('a BeforeCommand cancellation has explicit acceptance feedback and leaves the live input, model and history unchanged', context => {
    const { studio, document, selection } = fixture(context), before = cloneModel(document.getModel()), input = cloneModel(document.getInputState()), events = []
    studio.events.addEvent('CommandExecuted', event => events.push(event.id))
    const cancel = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'doc.command.insert-text') event.cancel = true })
    const result = document.executeCommand({ id: 'doc.command.insert-text', text: 'Draft' }, selection)
    assert.equal(result.accepted, false); assert.equal(result.changed, false); assert.deepEqual(result.selection, selection)
    assert.deepEqual(document.getModel(), before); assert.deepEqual(document.getInputState(), input); assert.deepEqual(events, [])
    assert.equal(studio.editor.history.units[document.id]?.undo.length ?? 0, 0)
    cancel.dispose()
    const accepted = document.executeCommand({ id: 'doc.command.insert-text', text: 'Draft' }, selection)
    assert.notEqual(accepted.accepted, false); assert.equal(accepted.changed, true); assert.equal(studio.editor.history.units[document.id].undo.length, 1)
  })

  test('an accepted no-op retains normal success semantics without a content history entry', context => {
    const { studio, document, selection } = fixture(context), before = cloneModel(document.getModel())
    const result = document.executeCommand({ id: 'doc.command.insert-text', text: '' }, selection)
    assert.notEqual(result.accepted, false); assert.equal(result.changed, false); assert.equal(result.modelRevision, document.getModelRevision())
    assert.deepEqual(document.getModel(), before); assert.equal(studio.editor.history.units[document.id]?.undo.length ?? 0, 0)
  })
})

describe('command publication', () => {
  let server, OfficeStudio, FDocument, domain, documentModel
  const studios = new Set()
  const caret = offset => ({ anchor: { blockId: 'p', offset }, focus: { blockId: 'p', offset } })
  beforeAll(async () => {
    server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
    ;({ OfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio.ts'))
    ;({ FDocument } = await server.ssrLoadModule('/packages/office-studio/src/api/facade.ts'))
    domain = await server.ssrLoadModule('/packages/office-studio/src/domain/model.ts')
    documentModel = await server.ssrLoadModule('/packages/office-studio/src/features/document/model/document-model.ts')
  })
  afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear() })
  afterAll(async () => { await server?.close() })
  function fixture() {
    const studio = new OfficeStudio({ document: { ...domain.createBlankDocument(), id: 'atomic-input',
      blocks: [{ ...documentModel.createParagraph('AB'), id: 'p' }] } })
    studios.add(studio); studio.activateDocument('atomic-input')
    return { studio, document: new FDocument(studio, 'atomic-input') }
  }

  test('a synchronous mounted observer stops reading a disposed document until the reopened facade is mounted', () => {
    const { studio, document } = fixture(), observed = []
    const snapshot = document.save()
    const stop = watch(() => document.isDisposed ? undefined : document.getModelRevision(), value => observed.push(value), { flush: 'sync' })
    try {
      assert.doesNotThrow(() => studio.disposeUnit(document.id))
      assert.equal(document.isDisposed, true)
      assert.deepEqual(observed, [undefined])
      studio.createDocument(snapshot)
      const reopened = new FDocument(studio, document.id)
      assert.equal(reopened.isDisposed, false)
      assert.equal(reopened.getText(), 'AB')
      assert.equal(reopened.getModelRevision(), 0)
    } finally { stop() }
  })

  test('input observers see the completed content revision and caret without an invalid intermediate session', () => {
    const { studio, document } = fixture(), observed = []
    document.setInputSelection(caret(1))
    studio.events.addEvent('DocumentInputStateChanged', event => {
      observed.push({ valid: event.state?.valid, revision: event.state?.modelRevision, current: document.getModelRevision() })
      if (!event.state?.valid) document.setInputSelection(caret(0))
    })
    const result = document.executeCommand({ id: 'doc.command.insert-text', text: 'X' }, caret(1))
    assert.equal(result.changed, true); assert.equal(result.selectionCurrent, true)
    assert.equal(document.getText(), 'AXB')
    assert.deepEqual(observed, [{ valid: true, revision: 1, current: 1 }])
    assert.deepEqual(document.getInputState().location.selection, caret(2))
  })

  test('a toolbar structural insertion establishes a current table caret without an earlier input session', () => {
    const { document } = fixture()
    assert.equal(document.getInputState(), undefined)
    const result = document.executeCommand({ id: 'doc.command.create-table', rowCount: 2, colCount: 2 }, caret(1))
    const state = document.getInputState()
    assert.equal(result.changed, true); assert.equal(result.selectionCurrent, true)
    assert.equal(state.valid, true); assert.equal(state.modelRevision, document.getModelRevision())
    assert.deepEqual(state.location.selection, result.selection)
    assert.equal(state.location.selection.focus.row, 0); assert.equal(state.location.selection.focus.col, 0)
  })

  test('navigation from a completed input notification supersedes the returned caret without undoing the edit', () => {
    const { studio, document } = fixture()
    document.setInputSelection(caret(1))
    let navigated = false
    studio.events.addEvent('DocumentInputStateChanged', () => {
      if (!navigated) { navigated = true; document.setInputSelection(caret(0)) }
    })
    const result = document.executeCommand({ id: 'doc.command.insert-text', text: 'X' }, caret(1))
    assert.equal(result.changed, true); assert.equal(result.selectionCurrent, false)
    assert.equal(document.getText(), 'AXB')
    assert.deepEqual(document.getInputState().location.selection, caret(0))
  })
})
