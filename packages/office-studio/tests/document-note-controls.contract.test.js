import { describe, afterAll, beforeAll, test } from 'vitest'
import assert from 'node:assert/strict'
import { createServer } from 'vite'

describe('note controls', () => {
  // DOC-11/DOC-12 contract drafts. No tests, browser, native IO or performance acceptance were run in this batch.
  let server, domain, model, controls, notes, content, settings, fields, stories, hosts
  beforeAll(async () => {
    server = await createServer({ cacheDir: 'node_modules/.vite/document-note-controls', optimizeDeps: { noDiscovery: true },
      server: { middlewareMode: true, hmr: false, ws: false }, appType: 'custom', logLevel: 'error' })
    domain = await server.ssrLoadModule('/packages/office-studio/src/domain/model.ts')
    model = await server.ssrLoadModule('/packages/office-studio/src/features/document/model/document-model.ts')
    controls = await server.ssrLoadModule('/packages/office-studio/src/features/document/services/content-controls.ts')
    notes = await server.ssrLoadModule('/packages/office-studio/src/features/document/notes/document-note-editing.ts')
    content = await server.ssrLoadModule('/packages/office-studio/src/features/document/notes/document-note-content.ts')
    settings = await server.ssrLoadModule('/packages/office-studio/src/features/document/notes/document-note-settings.ts')
    fields = await server.ssrLoadModule('/packages/office-studio/src/features/document/model/document-text-fields.ts')
    stories = await server.ssrLoadModule('/packages/office-studio/src/features/document/model/document-story-blocks.ts')
    hosts = await server.ssrLoadModule('/packages/office-studio/src/features/document/services/document-block-host.ts')
  })
  afterAll(async () => { await server?.close() })
  const copy = value => structuredClone(value)
  function paragraph(id, text = '') { const block = model.createParagraph(text); block.id = id; block.runs[0].id = id + '-run'; return block }
  const story = blocks => stories.projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
  const byId = (value, id) => value.contentControls.find(control => control.id === id)
  const point = value => ({ blockId: value.blocks[0].id, offset: model.runText(value.blocks[0].runs).length })
  const selected = value => { const at = point(value); return { anchor: at, focus: at } }
  function tree() {
    const source = domain.createBlankDocument(), imageAnchor = paragraph('image-anchor'), imageTail = paragraph('image-tail')
    const image = { ...paragraph('image'), type: 'image', runs: [], metadata: {
      image: { src: 'data:image/png;base64,AA==', width: 28, height: 18, alt: 'Source image' },
      anchorBlockId: 'image-anchor', tailBlockId: 'image-tail', contentControlId: 'picture',
      provenance: { contentControlId: 'source-only', anchorBlockId: 'source-only' },
    } }
    const table = { ...paragraph('table'), type: 'table', runs: [], metadata: { table: { columnWidths: [160], headerRowCount: 0,
      rows: [
        { id: 'row-0', cells: [{ id: 'cell-0', blocks: [paragraph('cell-p0', 'Cell zero'), imageAnchor, image, imageTail], style: {}, rowSpan: 1, colSpan: 1 }] },
        { id: 'row-1', cells: [{ id: 'cell-1', blocks: [paragraph('cell-p1', 'Cell one')], style: {}, rowSpan: 1, colSpan: 1 }] },
      ],
    } } }
    source.blocks = [paragraph('head', 'A😀'), table, paragraph('tail', 'Tail')]; source.contentControls = []
    fields.setDocumentTextFields(source.blocks[0], [{ id: 'source-field', field: 'REF', startOffset: 0, endOffset: 4,
      endBlockId: 'tail', cachedResult: 'A😀\nTail', instruction: 'REF retained', metadata: { rawInstruction: 'REF retained' } }])
    const add = input => controls.createDocumentContentControl(source, input)
    add({ id: 'root', type: 'group', placement: 'block', blockId: 'head', startOffset: 0, endOffset: 3,
      blockRange: { blockIds: ['head', 'table', 'tail'] }, rawSdtPr: '<w:sdtPr><w:tag w:val="source-root"/></w:sdtPr>' })
    const blockInput = { placement: 'block', blockId: 'cell-p0', startOffset: 0, endOffset: 9, blockRange: { blockIds: ['table'] } }
    add({ ...blockInput, id: 'block-section', type: 'repeatingSection', parentId: 'root' })
    add({ ...blockInput, id: 'block-item', type: 'repeatingSectionItem', parentId: 'block-section' })
    const rowInput = { placement: 'row', blockId: 'cell-p0', startOffset: 0, endOffset: 9, tableRowRange: { tableId: 'table', rowIds: ['row-0'] } }
    add({ ...rowInput, id: 'row-section', type: 'repeatingSection', parentId: 'block-item' })
    add({ ...rowInput, id: 'row-item', type: 'repeatingSectionItem', parentId: 'row-section' })
    add({ id: 'picture', type: 'picture', blockId: 'image-anchor', startOffset: 0, endOffset: 0, parentId: 'row-item',
      metadata: { pictureBlockId: 'image', pictureAnchorBlockId: 'image-anchor', pictureTailBlockId: 'image-tail' } })
    add({ id: 'child', type: 'richText', blockId: 'cell-p1', startOffset: 0, endOffset: 8, parentId: 'block-item' })
    model.findDocumentBlock(source, 'cell-p1').runs[0].metadata = { contentControlId: 'child', provenance: { contentControlId: 'source-only' } }
    return { content: story(source.blocks), contentControls: copy(source.contentControls) }
  }
  function assertCopiedTree(source, prepared) {
    const target = { ...domain.createBlankDocument(), blocks: prepared.content.blocks, contentControls: prepared.contentControls }
    controls.validateDocumentContentControlRanges(target)
    // Structural positions provide the actual copy correspondence; no IDs are predicted from allocation order.
    const root = prepared.contentControls.find(control => control.blockRange?.blockIds.length === 3)
    const blockSection = prepared.contentControls.find(control => control.type === 'repeatingSection' && control.blockRange?.blockIds.length === 1)
    const blockItem = prepared.contentControls.find(control => control.type === 'repeatingSectionItem' && control.blockRange)
    const rowSection = prepared.contentControls.find(control => control.type === 'repeatingSection' && control.tableRowRange)
    const rowItem = prepared.contentControls.find(control => control.type === 'repeatingSectionItem' && control.tableRowRange)
    const picture = prepared.contentControls.find(control => control.type === 'picture'), child = prepared.contentControls.find(control => control.type === 'richText')
    for (const [id, control] of [['root', root], ['block-section', blockSection], ['block-item', blockItem], ['row-section', rowSection], ['row-item', rowItem], ['picture', picture], ['child', child]]) {
      assert.notEqual(control.id, id)
    }
    assert.equal(blockSection.parentId, root.id); assert.equal(blockItem.parentId, blockSection.id)
    assert.equal(rowSection.parentId, blockItem.id); assert.equal(rowItem.parentId, rowSection.id)
    assert.equal(picture.parentId, rowItem.id); assert.equal(child.parentId, blockItem.id)
    const tableBlock = prepared.content.blocks[1], table = model.tableForBlock(tableBlock), cell = table.rows[0].cells[0]
    assert.deepEqual(root.blockRange.blockIds, prepared.content.blocks.map(block => block.id))
    assert.deepEqual(blockSection.blockRange.blockIds, [tableBlock.id]); assert.equal(rowSection.tableRowRange.tableId, tableBlock.id)
    assert.deepEqual(rowItem.tableRowRange.rowIds, [table.rows[0].id]); assert.notEqual(table.rows[0].id, 'row-0'); assert.notEqual(cell.id, 'cell-0')
    assert.equal(picture.blockId, cell.blocks[1].id); assert.equal(picture.metadata.pictureBlockId, cell.blocks[2].id)
    assert.equal(picture.metadata.pictureTailBlockId, cell.blocks[3].id); assert.equal(cell.blocks[2].metadata.anchorBlockId, cell.blocks[1].id)
    assert.equal(cell.blocks[2].metadata.tailBlockId, cell.blocks[3].id); assert.equal(cell.blocks[2].metadata.contentControlId, picture.id)
    assert.deepEqual(cell.blocks[2].metadata.provenance, source.content.blocks[1].metadata.table.rows[0].cells[0].blocks[2].metadata.provenance)
    assert.equal(table.rows[1].cells[0].blocks[0].runs[0].metadata.contentControlId, child.id)
    assert.notEqual(prepared.content.blocks[0].runs[0].id, 'head-run')
    const field = fields.documentTextFields(prepared.content.blocks[0])[0]
    assert.notEqual(field.id, 'source-field'); assert.equal(field.endBlockId, prepared.content.blocks[2].id)
    assert.equal(field.instruction, 'REF retained'); assert.equal(root.rawSdtPr, source.contentControls.find(control => control.id === 'root').rawSdtPr)
    return target
  }

  test('block, row, field, picture and wrapper identities use the actual shared copy map without changing the source', () => {
    const source = tree(), before = copy(source), value = domain.createBlankDocument()
    const prepared = content.prepareDocumentNoteContentWithControls(value, 'footnote', 'note', source.content, '', true, source.contentControls)
    assertCopiedTree(source, prepared); assert.deepEqual(source, before)
    prepared.content.blocks[0].runs[0].text = 'Changed'; assert.deepEqual(source, before)
  })

  test('reusing a source for multiple notes allocates independent bodies and controls, including a shared ID across kinds', () => {
    const source = tree(), value = domain.createBlankDocument(), before = copy(source)
    for (const [kind, noteId] of [['footnote', 'shared'], ['endnote', 'shared'], ['footnote', 'another']]) {
      const inserted = notes.insertDocumentNote(value, selected(value), kind, { noteId, ...source })
      assert.equal(inserted.host.noteId, noteId)
    }
    const all = [value.footnotes.shared, value.endnotes.shared, value.footnotes.another]
    assert.equal(new Set(all.map(note => note.content.blocks[0].id)).size, 3)
    assert.equal(value.contentControls.length, source.contentControls.length * 3)
    assert.equal(new Set(value.contentControls.map(control => control.id)).size, value.contentControls.length)
    assert.deepEqual(source, before); controls.validateDocumentContentControlRanges(value)
  })

  test('note replacement removes only old owned wrappers and comment segments in its atomic candidate', () => {
    const source = tree(), value = domain.createBlankDocument(), inserted = notes.insertDocumentNote(value, selected(value), 'footnote', { noteId: 'replace', ...source })
    const oldIds = hosts.documentModelForBlockHost(value, inserted.host).contentControls.map(control => control.id)
    const oldBlock = value.footnotes.replace.content.blocks[0].id, body = value.blocks[0]
    controls.createDocumentContentControl(value, { id: 'foreign', type: 'richText', blockId: body.id, startOffset: 0, endOffset: 0 })
    value.comments = { mixed: { id: 'mixed', anchor: [{ blockId: oldBlock, startOffset: 0, endOffset: 1, text: 'A' },
      { blockId: body.id, startOffset: 0, endOffset: 0, text: '' }], referenceText: 'A\n', messages: [], resolved: false, createdAt: '2026-11-25T00:00:00Z' } }
    assert.equal(notes.patchDocumentNote(value, 'footnote', 'replace', source), true)
    assert.equal(value.contentControls.some(control => oldIds.includes(control.id)), false); assert.ok(byId(value, 'foreign'))
    assert.deepEqual(value.comments.mixed.anchor.map(segment => segment.blockId), [body.id]); assert.equal(value.comments.mixed.referenceText, '')
    assertCopiedTree(source, { content: value.footnotes.replace.content, contentControls: hosts.documentModelForBlockHost(value, inserted.host).contentControls })
  })

  test('source foreign ranges, missing wrappers, invalid UTF-16 and a later invalid decoration never publish partial content', () => {
    for (const mutate of [
      source => { source.contentControls.find(control => control.id === 'child').parentId = 'foreign-parent' },
      source => { source.contentControls.find(control => control.id === 'root').blockRange.blockIds.push('foreign-block') },
      source => { source.contentControls.find(control => control.id === 'row-item').tableRowRange.rowIds = ['foreign-row'] },
      source => { source.contentControls.find(control => control.id === 'picture').metadata.pictureBlockId = 'foreign-image' },
      source => { source.contentControls.push({ id: 'bad-utf16', type: 'richText', blockId: 'head', startOffset: 2, endOffset: 3, parentId: 'root' }) },
      source => { source.contentControls.find(control => control.id === 'child').metadata = { officeStoryLockSource: true } },
    ]) { const source = tree(), value = domain.createBlankDocument(); mutate(source); const before = copy(value)
      assert.throws(() => notes.insertDocumentNote(value, selected(value), 'footnote', source)); assert.deepEqual(value, before) }
    const source = tree(), value = domain.createBlankDocument(), before = copy(value), bad = copy(source.contentControls)
    bad.find(control => control.id === 'child').blockId = 'foreign-block'
    assert.throws(() => notes.insertDocumentNote(value, selected(value), 'footnote', { ...source,
      settings: { separator: source.content, continuationSeparator: source.content },
      decorationContentControls: { separator: source.contentControls, continuationSeparator: bad } }))
    assert.deepEqual(value, before)
    assert.throws(() => content.prepareDocumentNoteContent(value, 'footnote', 'missing', source.content), /控件锚点|内容控件/)
  })

  test('locked story content, wrapper locks and locked fields reject replacement without removing any original resources', () => {
    for (const lock of ['story', 'wrapper', 'field']) {
      const source = tree(), value = domain.createBlankDocument(), inserted = notes.insertDocumentNote(value, selected(value), 'endnote', { noteId: 'locked', ...source })
      const note = value.endnotes.locked
      if (lock === 'story') note.content.locks = [{ id: 'lock', startOffset: 0, endOffset: 1, lock: 'contentLocked' }]
      if (lock === 'wrapper') value.contentControls.find(control => control.id === hosts.documentModelForBlockHost(value, inserted.host).contentControls[0].id).lock = 'sdtLocked'
      if (lock === 'field') fields.setDocumentTextFields(note.content.blocks[0], fields.documentTextFields(note.content.blocks[0]).map(field => ({ ...field, locked: true })))
      const before = copy(value); assert.throws(() => notes.patchDocumentNote(value, 'endnote', 'locked', source), /锁|locked/i); assert.deepEqual(value, before)
    }
  })

  test('decoration ownership payload is transient, same-story settings preserve IDs, and reset retains dormant provenance', () => {
    const source = tree(), value = domain.createBlankDocument()
    value.noteSettings = { footnote: { metadata: { source: { xml: '<w:footnotePr/>' }, officeDormantNoteDecorations: { version: 1, contents: [] } } } }
    assert.equal(settings.setDocumentNoteSettings(value, 'footnote', { startNumber: 3, separator: source.content }, undefined, undefined,
      { separator: source.contentControls }), true)
    const captured = copy(value), current = settings.getDocumentNoteSettings(value, 'footnote')
    const wrappers = hosts.documentModelForBlockHost(value, { kind: 'noteDecoration', noteKind: 'footnote', decoration: 'separator' }).contentControls
    assert.equal(settings.setDocumentNoteSettings(value, 'footnote', current, undefined, undefined, { separator: wrappers }), false)
    assert.deepEqual(value, captured); assert.equal(value.noteSettings.footnote.decorationContentControls, undefined)
    assert.equal(settings.setDocumentNoteSettings(value, 'footnote', null), true)
    assert.deepEqual(value.noteSettings.footnote.metadata, captured.noteSettings.footnote.metadata); assert.equal(value.noteSettings.footnote.separator, undefined)
    assert.equal(value.contentControls.length, 0)
    for (const args of [[{}, { separator: [] }], [null, { separator: [] }]]) {
      const before = copy(value); assert.throws(() => settings.setDocumentNoteSettings(value, 'footnote', args[0], undefined, undefined, args[1])); assert.deepEqual(value, before)
    }
  })
})

describe('note inspection', () => {
  // DOC-12 inspection/session drafts. No tests, browser, Office file reopen or performance acceptance were run.
  let server, domain, model, stories, hosts, inspection, layout, state, draft, canvas, panel, decoration, settings, api
  beforeAll(async () => {
    server = await createServer({ cacheDir: 'node_modules/.vite/document-note-inspection', optimizeDeps: { noDiscovery: true },
      server: { middlewareMode: true, hmr: false, ws: false }, appType: 'custom', logLevel: 'error' })
    domain = await server.ssrLoadModule('/packages/office-studio/src/domain/model.ts')
    model = await server.ssrLoadModule('/packages/office-studio/src/features/document/model/document-model.ts')
    stories = await server.ssrLoadModule('/packages/office-studio/src/features/document/model/document-story-blocks.ts')
    hosts = await server.ssrLoadModule('/packages/office-studio/src/features/document/services/document-block-host.ts')
    inspection = await server.ssrLoadModule('/packages/office-studio/src/features/document/layout/document-block-host-inspection.ts')
    layout = await server.ssrLoadModule('/packages/office-studio/src/features/document/layout/document-layout.ts')
    state = await server.ssrLoadModule('/packages/office-studio/src/features/document/controllers/document-note-settings-state.ts')
    draft = await server.ssrLoadModule('/packages/office-studio/src/features/document/controllers/document-note-settings-draft.ts')
    canvas = await server.ssrLoadModule('/packages/office-studio/src/features/document/controllers/document-note-canvas.ts')
    panel = await server.ssrLoadModule('/packages/office-studio/src/features/document/controllers/document-note-panel.ts')
    decoration = await server.ssrLoadModule('/packages/office-studio/src/features/document/model/document-note-decoration-host.ts')
    settings = await server.ssrLoadModule('/packages/office-studio/src/features/document/notes/document-note-settings.ts')
    api = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  })
  afterAll(async () => { await server?.close() })
  const copy = value => structuredClone(value), measurer = { measure: text => [...text].length * 7 }
  const permission = { documentId: 'note-inspection', userId: 'editor' }
  function paragraph(id, text = '') { const block = model.createParagraph(text); block.id = id; block.runs[0].id = id + '-run'; return block }
  const story = blocks => stories.projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
  function fixture() {
    const value = domain.createBlankDocument(); value.id = 'note-inspection'; value.blocks = [paragraph('body', 'Body text')]
    const cell = paragraph('note-cell', 'Nested note text'), image = { ...paragraph('note-image'), type: 'image', runs: [],
      metadata: { image: { src: 'data:image/png;base64,AA==', width: 30, height: 18, alt: 'Note image' }, anchorBlockId: cell.id, anchorOffset: 0 } }
    const table = { ...paragraph('note-table'), type: 'table', runs: [], metadata: { table: { columnWidths: [180], headerRowCount: 0,
      rows: [{ id: 'note-row', cells: [{ id: 'note-cell-id', blocks: [cell, image], style: {}, rowSpan: 1, colSpan: 1 }] }] } } }
    value.footnotes = { orphan: { id: 'orphan', text: 'Nested note text', referenceBlockId: '', referenceRunId: '', content: story([table]) } }
    const dormant = story([paragraph('dormant', 'Dormant separator')]); dormant.metadata = {
      decorationSource: { version: 1, kind: 'footnote', type: 'separator', noteId: 99, partName: 'word/footnotes.xml', sourceXml: '<w:footnote w:id="99"/>' }, rawXml: '<w:footnote w:id="99"/>',
    }
    value.noteSettings = { footnote: { separator: story([paragraph('active', 'Active separator')]),
      metadata: { officeDormantNoteDecorations: { version: 1, contents: [dormant] } } } }
    return value
  }

  test('inspection lays out complete orphan table/image hosts without replacing body pagination or creating references', () => {
    const value = fixture(), before = copy(value), physical = layout.layoutDocument(value, measurer)
    const host = { kind: 'note', noteKind: 'footnote', noteId: 'orphan' }, view = inspection.layoutDocumentBlockHostInspection(value, host, measurer)
    assert.deepEqual(value, before); assert.deepEqual(view.inspectionHost, host)
    assert.equal(view.lines.length, 0); assert.equal(view.cells.length, 0); assert.equal(view.images.length, 0); assert.equal(view.noteDecorations.length, 0)
    const lines = view.auxiliaryContent.flatMap(content => content.lines), images = view.auxiliaryContent.flatMap(content => content.images)
    assert.ok(lines.some(line => line.target.cellBlockId === 'note-cell' && line.host.noteId === 'orphan'))
    assert.ok(images.some(image => image.blockId === 'note-image' && image.host.noteId === 'orphan'))
    assert.ok(view.auxiliaryContent.every(content => content.host.kind === 'note' && content.host.noteId === 'orphan'))
    assert.equal(lines.flatMap(line => line.glyphs).some(glyph => glyph.note), false)
    assert.deepEqual(layout.layoutDocument(value, measurer).pages, physical.pages)
    assert.equal(physical.auxiliaryContent.some(content => content.host.kind === 'note'), false)
  })

  test('active, default and every dormant decoration have separate real addresses and native provenance', () => {
    const value = fixture(), before = copy(value), entries = state.documentNoteDecorationEntries(value, 'footnote')
    assert.equal(entries.length, 4); assert.deepEqual(entries.slice(0, 3).map(entry => entry.key), ['separator', 'continuationSeparator', 'continuationNotice'])
    const dormant = entries.find(entry => entry.dormant); assert.equal(dormant.nativeId, 99); assert.equal(dormant.host.dormantIndex, 0)
    const active = inspection.layoutDocumentBlockHostInspection(value, entries[0].host, measurer)
    const inactive = inspection.layoutDocumentBlockHostInspection(value, dormant.host, measurer)
    assert.ok(active.auxiliaryContent.flatMap(content => content.lines).every(line => line.host.dormantIndex === undefined))
    assert.ok(inactive.auxiliaryContent.flatMap(content => content.lines).every(line => line.host.dormantIndex === 0 && line.target.blockId === 'dormant'))
    assert.deepEqual(value, before); assert.equal(Object.keys(value.footnotes).length, 1)
  })

  test('public special definitions retain string IDs without fabricated DOCX provenance and native validation cannot be bypassed', () => {
    const value = fixture(), dormant = value.noteSettings.footnote.metadata.officeDormantNoteDecorations.contents[0]
    delete dormant.metadata.decorationSource
    dormant.metadata.univerNoteDecorationSource = { version: 1, kind: 'footnote', type: 'separator', noteId: 'extra-public-separator' }
    const before = copy(value), entry = state.documentNoteDecorationEntries(value, 'footnote').find(entry => entry.dormant)
    assert.equal(entry.publicId, 'extra-public-separator'); assert.equal(entry.nativeId, undefined)
    assert.deepEqual(decoration.documentNoteDecorationSourceIdentity(dormant, 'footnote'), {
      format: 'univer', kind: 'footnote', type: 'separator', noteId: 'extra-public-separator',
    })
    inspection.layoutDocumentBlockHostInspection(value, entry.host, measurer); assert.deepEqual(value, before)
    settings.validateDocumentNoteSettings(value.noteSettings.footnote, 'footnote')
    for (const invalid of [null, {}, { version: 2, kind: 'footnote', type: 'separator', noteId: 'extra' },
      { version: 1, kind: 'endnote', type: 'separator', noteId: 'extra' }, { version: 1, kind: 'footnote', type: 'separator', noteId: 99 },
      { version: 1, kind: 'footnote', type: 'separator', noteId: 'bad\nID' }]) {
      const bad = copy(dormant); bad.metadata.univerNoteDecorationSource = invalid
      assert.throws(() => decoration.documentNoteDecorationSourceIdentity(bad, 'footnote'))
    }
    const invalidNative = copy(dormant); invalidNative.metadata.decorationSource = { version: 1, kind: 'footnote', type: 'separator', noteId: 99 }
    assert.throws(() => decoration.documentNoteDecorationSourceIdentity(invalidNative, 'footnote'), /原生/)
    const active = value.noteSettings.footnote.separator
    active.metadata = { univerNoteDecorationSource: { version: 1, kind: 'footnote', type: 'separator', noteId: 'active-public' } }
    active.metadata.decorationSource = { version: 1, kind: 'footnote', type: 'separator', noteId: -1,
      partName: 'word/footnotes.xml', sourceXml: '<w:footnote w:id="-1" w:type="separator"/>' }
    const activeEntry = state.documentNoteDecorationEntries(value, 'footnote').find(entry => entry.key === 'separator')
    assert.equal(activeEntry.publicId, 'active-public'); assert.equal(activeEntry.nativeId, -1)
    assert.equal(settings.setDocumentNoteSettings(value, 'footnote', { ...value.noteSettings.footnote, separator: story([paragraph('replacement', 'Changed separator')]) }), true)
    assert.equal(value.noteSettings.footnote.separator.metadata.univerNoteDecorationSource.noteId, 'active-public')
    assert.equal(value.noteSettings.footnote.separator.metadata.decorationSource.noteId, -1)
    assert.deepEqual(value.noteSettings.footnote.metadata.officeDormantNoteDecorations, before.noteSettings.footnote.metadata.officeDormantNoteDecorations)
  })

  test('default empty continuation notice is a stable detached draft and only its first registered edit persists content', () => {
    const value = fixture(), studio = new api.OfficeStudio({ document: value, currentUserId: 'editor' }); studio.activateDocument(value.id)
    const document = new api.FDocument(studio, value.id), host = { kind: 'noteDecoration', noteKind: 'footnote', decoration: 'continuationNotice' }
    try {
      const before = copy(document.getModel()), first = hosts.documentModelForInspectionBlockHost(document.getModel(), host), second = hosts.documentModelForInspectionBlockHost(document.getModel(), host)
      assert.throws(() => hosts.documentModelForStoredBlockHost(document.getModel(), host), /真实存储内容/)
      assert.equal(first.blocks[0].type, 'paragraph'); assert.equal(first.blocks[0].id, second.blocks[0].id)
      inspection.layoutDocumentBlockHostInspection(document.getModel(), host, measurer)
      assert.deepEqual(document.getModel(), before); assert.equal(studio.editor.history.units[document.id]?.undo.length ?? 0, 0)
      const point = { ...model.textTargets(first)[0], offset: 0 }, selection = { anchor: point, focus: point }
      document.setInputSelection(selection, undefined, host)
      document.executeCommand({ id: 'doc.command.insert-text', text: 'Continue😀', host }, selection)
      assert.equal(model.runText(document.getModel().noteSettings.footnote.continuationNotice.runs), 'Continue😀')
      assert.equal(model.runText(hosts.documentModelForInspectionBlockHost(document.getModel(), host).blocks[0].runs), 'Continue😀')
      assert.equal(studio.editor.history.units[document.id].undo.length, 1)
      document.undo(); assert.equal(document.getModel().noteSettings.footnote.continuationNotice, undefined)
      document.redo(); assert.equal(model.runText(document.getModel().noteSettings.footnote.continuationNotice.runs), 'Continue😀')
      const saved = copy(document.saveModel()), reopened = new api.OfficeStudio({ document: saved, currentUserId: 'editor' })
      try { assert.deepEqual(new api.FDocument(reopened, saved.id).getModel().noteSettings, saved.noteSettings) } finally { reopened.dispose() }
    } finally { studio.dispose() }
  })

  test('settings/mark drafts and scoped view denial guard inspection while inherited form values preserve decoration sources', () => {
    const value = fixture(), host = { kind: 'noteDecoration', noteKind: 'footnote', decoration: 'separator' }
    assert.equal(state.documentNoteDecorationInspectState(value, host, { permission, pendingSettings: true }).available, false)
    assert.equal(state.documentNoteDecorationInspectState(value, host, { permission, pendingMark: true }).available, false)
    value.permissionRules = [{ id: 'hide-decoration', scope: 'paragraph', targetId: 'active', action: 'view', effect: 'deny', userIds: ['editor'] }]
    assert.equal(state.documentNoteDecorationInspectState(value, host, { permission }).available, false)
    value.permissionRules[0].action = 'edit'
    assert.equal(state.documentNoteDecorationInspectState(value, host, { permission }).available, true)
    assert.equal(state.documentNoteDecorationResetState(value, host, { permission }).available, false)
    const base = copy(value.noteSettings.footnote), converted = draft.documentNoteSettingsFromForm(base,
      { position: 'beneathText', restart: 'continuous', numberFormat: 'decimal', startNumber: 2, columnCount: 1 }, 'footnote')
    assert.deepEqual(converted.separator, base.separator); assert.deepEqual(converted.metadata, base.metadata); assert.deepEqual(value.noteSettings.footnote, base)
  })

  test('note preview, panel and Canvas requests honor scoped view rules and reject stale revisions, generations and locations', () => {
    const value = fixture(), body = { blockId: 'body', offset: 0 }, selection = { anchor: body, focus: body }
    const session = { valid: true, marks: {}, modelRevision: 4, generation: 8, location: { kind: 'body', selection } }
    const request = { type: 'note', source: value, inputSession: copy(session), kind: 'footnote', noteId: 'orphan', toReference: false }
    const context = { source: value, session, requireSession: true, permission }
    assert.equal(canvas.documentNoteCanvasRequestCurrent(request, context), true)
    for (const current of [{ ...session, generation: 9 }, { ...session, modelRevision: 5 }, { ...session, valid: false },
      { ...session, location: { kind: 'body', selection: { anchor: { ...body, offset: 1 }, focus: { ...body, offset: 1 } } } }]) {
      assert.equal(canvas.documentNoteCanvasRequestCurrent(request, { ...context, session: current }), false)
    }
    assert.equal(canvas.documentNoteCanvasRequestCurrent(request, { ...context, source: copy(value) }), false)
    value.permissionRules = [{ id: 'hide-note-cell', scope: 'paragraph', targetId: 'note-cell', action: 'view', effect: 'deny', userIds: ['editor'] }]
    assert.equal(canvas.documentNotePreview(value, 'footnote', 'orphan', undefined, permission), undefined)
    assert.equal(canvas.documentNoteCanvasRequestCurrent(request, context), false)
    const entry = panel.documentNotePanelEntries(value, { 'footnote:orphan': 'SECRET' }, permission)[0]
    assert.equal(entry.viewable, false); assert.equal(entry.text, ''); assert.equal(entry.label, ''); assert.equal(entry.editable, false)
    value.permissionRules[0].action = 'edit'
    assert.ok(canvas.documentNotePreview(value, 'footnote', 'orphan', undefined, permission))
    assert.equal(canvas.documentNoteCanvasRequestCurrent(request, context), true)
  })
})
