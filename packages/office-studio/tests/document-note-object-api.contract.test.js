import { SET_DOCUMENT_NOTE_TABLE_FOCUS_OPERATION } from '../src/features/document/model/document-input-session.ts'
import { documentTableViewAtHit } from '../src/features/document/layout/document-table-interaction.ts'
import { expect, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable } from '../src/features/document/model/document-model.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-notes.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { resolveDocumentImageEditorTarget } from '../src/api/document-image-commands.ts'
import { EDIT_DOCUMENT_NOTE_IMAGE_COMMAND } from '../src/api/document-note-object.ts'

for (const kind of ['footnote', 'endnote']) test(`focus and edit a textless ${kind} without borrowing the body selection`, t => {
  const model = createBlankDocument(); model.id = 'note-focus'
  model.blocks[0].runs[0].text = 'Body'
  const at = { blockId: model.blocks[0].id, offset: 1 }, body = { anchor: at, focus: at }
  const { host } = insertDocumentNote(model, body, kind)
  const content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [{ ...createParagraph(''), id: 'photo', type: 'image', runs: [],
    metadata: { image: { src: 'data:image/png;base64,AA==', alt: 'before', width: 50, height: 40, wrappingStyle: 'inFrontOfText' } } }] }).content
  model[kind + 's'][host.noteId].content = content
  const studio = new OfficeStudio({ document: model }); t.onTestFinished(() => studio.dispose())
  studio.activateDocument(model.id)
  const doc = new FDocument(studio, model.id), focus = { host, imageId: 'photo' }
  doc.setInputSelection(body)
  expect(doc.setNoteObjectFocus({ ...focus, imageId: 'absent' })).toBe(false)
  expect(doc.setNoteObjectFocus(focus)).toBe(true)
  expect(doc.getInputState()).toMatchObject({ valid: false, marks: {}, noteObject: focus })
  const target = resolveDocumentImageEditorTarget(doc, {}, 'crop')
  expect(target.selection).toBeUndefined()
  expect(target.noteObject).toEqual(focus)
  expect(() => resolveDocumentImageEditorTarget(doc, {}, 'insert')).toThrow()
  const picture = doc.getImage('photo', target.segmentId)
  const replace = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === EDIT_DOCUMENT_NOTE_IMAGE_COMMAND) event.params.command.imageId = 'elsewhere'
  })
  expect(() => picture.update({ alt: 'invalid' })).toThrow()
  replace.dispose()
  expect(picture.update({ alt: 'after' })).toBe(true)
  expect(picture.getImage().alt).toBe('after')
  expect(doc.getInputState().noteObject).toEqual(focus)
  const move = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === EDIT_DOCUMENT_NOTE_IMAGE_COMMAND) doc.setInputSelection(body)
  })
  expect(() => picture.update({ alt: 'stale' })).toThrow()
  move.dispose()
  expect(doc.getInputState().noteObject).toBeUndefined()
  expect(doc.undo()).toBe(true)
  expect(picture.getImage().alt).toBe('before')
  expect(doc.redo()).toBe(true)
  expect(picture.getImage().alt).toBe('after')
})

for (const kind of ['footnote', 'endnote']) test(`table and image focus in a textless ${kind} share guards and leave history untouched`, t => {
  const model = createBlankDocument(); model.id = 'note-table'
  model.blocks[0].runs[0].text = 'Body'
  const at = { blockId: model.blocks[0].id, offset: 1 }, body = { anchor: at, focus: at }
  const { host } = insertDocumentNote(model, body, kind)
  const table = createTable(1, 1)
  table.rows[0].cells[0].blocks = [{ ...createParagraph(''), id: 'photo', type: 'image', runs: [],
    metadata: { image: { src: 'data:image/png;base64,AA==', width: 50, height: 40, wrappingStyle: 'inline' } } }]
  model[kind + 's'][host.noteId].content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [
    { ...createParagraph(), id: 'grid', type: 'table', metadata: { table }, runs: [] },
  ] }).content
  const studio = new OfficeStudio({ document: model }); t.onTestFinished(() => studio.dispose())
  studio.activateDocument(model.id)
  const doc = new FDocument(studio, model.id), states = []
  doc.setInputSelection(body)
  const history = studio.editor.history.captureSavepoint(model.id).generation
  studio.events.addEvent('DocumentInputStateChanged', event => states.push(event.state))
  const tableSelection = documentTableViewAtHit({ cell: { row: 0, columnIndex: 0 }, fragment: { tableId: 'grid', page: 3, repeatedHeader: true } })
  const focus = { host, tableSelection }
  expect(doc.setNoteTableFocus({ host, tableSelection: { ...tableSelection, tableId: 'absent' } })).toBe(false)
  expect(doc.setNoteTableFocus(focus)).toBe(true)
  expect(states.at(-1)).toMatchObject({ valid: false, noteTable: focus, marks: {} })
  expect(doc.getInputState().noteObject).toBeUndefined()
  const focused = doc.getInputState()
  const requests = [], properties = 'doc.operation.open-table-properties'
  const editor = doc.bindTableEditor(request => { requests.push(request); return true })
  const params = { kind: 'type', type: 'number', inputGeneration: focused.generation, expectedHistoryGeneration: history }
  expect(doc.executeTableUiCommand(properties, params)).toBe(true)
  expect(requests[0]).toMatchObject({ host, tableId: 'grid', range: tableSelection.range, propertiesKind: 'type',
    columnType: 'number', inputSession: { valid: false, noteTable: focus } })
  expect(requests[0].selection).toBeUndefined()
  requests[0].range.startRow = 42
  expect(doc.getInputState().noteTable.tableSelection.range.startRow).toBe(0)
  expect(doc.executeTableUiCommand(properties, { ...params, host, kind: 'move' })).toBe(false)
  expect(doc.executeTableUiCommand(properties, { ...params, tableId: 'other' })).toBe(false)
  expect(doc.executeTableUiCommand(properties, { ...params, range: { ...tableSelection.range, endColumn: 1 } })).toBe(false)
  expect(() => doc.executeTableUiCommand(properties, { ...params, inputGeneration: focused.generation - 1 })).toThrow()
  expect(requests).toHaveLength(1)
  requests[0].assertCurrent()
  for (const id of ['docs-table-ui.operation.toggle-floating-toolbar', 'doc.operation.toggle-table-floating-toolbar']) {
    expect(doc.executeTableUiCommand(id, { host, inputGeneration: focused.generation })).toBe(true)
    expect(requests.at(-1)).toMatchObject({ kind: 'toggle-toolbar', host, inputSession: { noteTable: focus } })
    expect(requests.at(-1)).not.toHaveProperty('selection')
  }
  expect(doc.clearNoteFocus()).toBe(true)
  expect(() => requests[0].assertCurrent()).toThrow()
  editor.dispose()
  expect(doc.getInputState()).toMatchObject({ generation: focused.generation + 1, valid: false, location: focused.location })
  expect(doc.getInputState().noteTable).toBeUndefined()
  expect(doc.clearNoteFocus()).toBe(false)
  expect(doc.getInputState().noteFocusCleared).toBe(true)
  expect(doc.setNoteObjectFocus({ host, imageId: 'photo' })).toBe(true)
  expect(doc.getInputState().noteTable).toBeUndefined()
  const changed = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === SET_DOCUMENT_NOTE_TABLE_FOCUS_OPERATION) event.params.focus.tableSelection.tableId = 'absent'
  })
  expect(() => doc.setNoteTableFocus(structuredClone(focus))).toThrow()
  changed.dispose()
  expect(doc.setNoteTableFocus(focus)).toBe(true)
  doc.setInputSelection(body)
  expect(doc.getInputState().valid).toBe(true)
  expect(doc.getInputState().noteTable).toBeUndefined()
  expect(studio.editor.history.captureSavepoint(model.id).generation).toBe(history)
  const command = { id: 'doc.command.table-set-vertical-align', value: 'bottom' }
  const cell = () => studio.getDocumentModel(model.id)[kind + 's'][host.noteId].content.blocks[0].metadata.table.rows[0].cells[0]
  const before = cell().style?.verticalAlign
  expect(doc.executeNoteTableCommand(command)).toBe(false)
  expect(doc.setNoteTableFocus(focus)).toBe(true)
  expect(doc.executeNoteTableCommand({ id: 'doc.command.table-set-cell-text' })).toBe(false)
  expect(doc.executeNoteTableCommand({ ...command, host })).toBe(false)
  expect(() => doc.executeNoteTableCommand({ ...command, tableId: 'other' })).toThrow()
  const tamper = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === command.id) event.params.command.value = 'center'
  })
  expect(() => doc.executeNoteTableCommand({ ...command })).toThrow()
  tamper.dispose()
  expect(studio.editor.history.captureSavepoint(model.id).generation).toBe(history)
  expect(doc.executeNoteTableCommand(command)).toBe(true)
  expect(cell().style.verticalAlign).toBe('bottom')
  expect(doc.getInputState().noteTable).toEqual(focus)
  expect(doc.executeNoteTableCommand(command)).toBe(false)
  const move = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === command.id) doc.setInputSelection(body)
  })
  expect(() => doc.executeNoteTableCommand({ ...command, value: 'center' })).toThrow()
  move.dispose()
  expect(doc.getInputState().noteTable).toBeUndefined()
  expect(doc.undo()).toBe(true)
  expect(cell().style?.verticalAlign).toBe(before)
  expect(doc.redo()).toBe(true)
  expect(cell().style.verticalAlign).toBe('bottom')
  expect(cell().blocks[0].id).toBe('photo')
  doc.setInputSelection(body)
  expect(doc.setNoteTableFocus(focus)).toBe(true)
  const generation = doc.getInputState().generation
  const row = kind === 'footnote'
  expect(doc.executeNoteTableCommand({ id: row ? 'doc.command.table-insert-row' : 'doc.command.table-insert-column', position: 'after' })).toBe(true)
  const grid = () => studio.getDocumentModel(model.id)[kind + 's'][host.noteId].content.blocks
  const inserted = grid()[0].metadata.table.rows[row ? 1 : 0].cells[row ? 0 : 1].blocks[0]
  expect(doc.getInputState()).toMatchObject({ generation: generation + 1, valid: true, location: { host } })
  expect(doc.getInputState().noteTable).toBeUndefined()
  expect(doc.getInputState().location.selection.focus).toMatchObject({ cellBlockId: inserted.id, offset: 0 })
  expect(doc.undo()).toBe(true)
  doc.setInputSelection(body)
  expect(doc.setNoteTableFocus(focus)).toBe(true)
  expect(doc.executeNoteTableCommand({ id: 'doc.command.table-delete' })).toBe(true)
  expect(grid()).toEqual([])
  expect(doc.getInputState()).toMatchObject({ valid: false, noteFocusCleared: true })
  expect(doc.undo()).toBe(true)
  expect(cell().blocks[0].id).toBe('photo')
  expect(doc.redo()).toBe(true)
  expect(grid()).toEqual([])
})


for (const row of [true, false]) test(`note table ${row ? 'rows' : 'columns'} track the structural selection through public commands`, t => {
  const model = createBlankDocument(); model.id = 'note-axis'
  model.blocks[0].runs[0].text = 'Body'
  const at = { blockId: model.blocks[0].id, offset: 1 }, body = { anchor: at, focus: at }
  const { host } = insertDocumentNote(model, body, 'endnote')
  const table = row ? createTable(2, 1) : createTable(1, 2)
  const ids = ['one', 'two']
  table.rows.flatMap(item => item.cells).forEach((cell, i) => {
    cell.blocks = [{ ...createParagraph(''), id: ids[i], type: 'image', runs: [],
      metadata: { image: { src: 'data:image/png;base64,AA==', width: 50, height: 40, wrappingStyle: 'inline' } } }]
  })
  model.endnotes[host.noteId].content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [
    { ...createParagraph(), id: 'grid', type: 'table', metadata: { table }, runs: [] },
  ] }).content
  model.drawingState = { version: 1, revision: 3, groups: [], rootOrder: ids.map(id => ({ kind: 'image', id })) }
  const studio = new OfficeStudio({ document: model }); t.onTestFinished(() => studio.dispose())
  studio.activateDocument(model.id)
  const doc = new FDocument(studio, model.id)
  doc.setInputSelection(body)
  const tableSelection = { tableId: 'grid', pageAffinity: 2, kind: row ? 'row' : 'column',
    range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } }
  expect(doc.setNoteTableFocus({ host, tableSelection })).toBe(true)
  const grid = () => studio.getDocumentModel(model.id).endnotes[host.noteId].content.blocks[0].metadata.table
  const drawings = () => studio.getDocumentModel(model.id).drawingState.rootOrder.map(item => item.id)
  const photos = () => grid().rows.flatMap(item => item.cells.map(cell => cell.blocks[0].id))
  const position = () => doc.getInputState().noteTable.tableSelection.range[row ? 'startRow' : 'startColumn']
  expect(doc.executeNoteTableCommand({ id: 'doc.command.table-set-column-type', config: { type: 'number' } })).toBe(true)
  expect(doc.executeNoteTableCommand(row ? { id: 'doc.command.table-move-rows', toRow: 1, position: 'after' }
    : { id: 'doc.command.table-move-columns', toColumn: 1, position: 'after' })).toBe(true)
  expect(photos()).toEqual(['two', 'one'])
  expect(position()).toBe(1)
  expect(grid().columnTypes[row ? 0 : 1].type).toBe('number')
  expect(doc.executeNoteTableCommand({ id: row ? 'doc.command.table-delete-rows' : 'doc.command.table-delete-columns' })).toBe(true)
  expect(position()).toBe(0)
  expect(photos()).toEqual(['two'])
  expect(drawings()).toEqual(['two'])
  expect(doc.undo()).toBe(true)
  expect(photos()).toEqual(['two', 'one'])
  expect(drawings()).toEqual(ids)
  expect(doc.redo()).toBe(true)
  expect(photos()).toEqual(['two'])
})
