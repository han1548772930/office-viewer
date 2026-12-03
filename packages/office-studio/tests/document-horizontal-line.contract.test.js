import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

// DOC-02 drafts; execution belongs to the unified validation phase.
let server, OfficeStudio, FDocument, domain, modelUtils, borders, codec, controls, hosts, sections, layout, scene, menus, ribbon, tableSelections, normalizer, pagination
const studios = new Set()
beforeAll(async () => {
  server = await createServer({ configFile: process.cwd() + '/vite.config.ts', root: process.cwd(), cacheDir: 'node_modules/.vite/document-horizontal-line', optimizeDeps: { noDiscovery: true },
    server: { middlewareMode: true, hmr: false, ws: false, watch: null }, appType: 'custom', logLevel: 'error' })
  ;({ OfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio.ts'))
  ;({ FDocument } = await server.ssrLoadModule('/packages/office-studio/src/api/facade.ts'))
  ;[domain, modelUtils, borders, codec, controls, hosts, sections, layout, scene, menus, ribbon, tableSelections, normalizer, pagination] = await Promise.all([
    'domain/model', 'features/document/model/document-model', 'features/document/model/document-horizontal-line',
    'api/document-body-codec', 'features/document/services/content-controls', 'features/document/services/document-block-host',
    'features/document/services/section-header-footer', 'features/document/layout/document-layout',
    'features/document/rendering/document-scene', 'components/document/document-structure-ribbon',
    'components/document/document-ribbon', 'features/document/model/document-table-selection', 'parser/documentNormalizer', 'features/document/model/document-paragraph-pagination',
  ].map(path => server.ssrLoadModule('/packages/office-studio/src/' + path + '.ts')))
})
afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear() })
afterAll(async () => { await server?.close() })

const copy = value => structuredClone(value)
const range = (blockId, start = 0, end = start) => ({ anchor: { blockId, offset: start }, focus: { blockId, offset: end } })
const paragraph = (id, text) => ({ ...modelUtils.createParagraph(text), id })
const history = (studio, id) => studio.editor.history.units[id]?.undo.length ?? 0
const text = block => modelUtils.runText(block.runs)
function open(model = { ...domain.createBlankDocument(), id: 'horizontal-line-api', blocks: [paragraph('p', 'ABCD'), paragraph('next', 'Tail')] }) {
  const studio = new OfficeStudio({ document: model, currentUserId: 'editor' })
  studios.add(studio); studio.activateDocument(model.id)
  return { studio, document: new FDocument(studio, model.id) }
}
function publicModel(body, options = {}) {
  const decoded = codec.decodeDocumentBody(body, {}, options)
  return { ...domain.createBlankDocument(), id: 'horizontal-line-api', blocks: decoded.content.blocks,
    metadata: decoded.content.metadata, contentControls: decoded.contentControls }
}
function borderBody(border, text = '') {
  return { dataStream: text + '\rTail\r\n', paragraphs: [
    { startIndex: text.length, paragraphId: 'p', paragraphStyle: { borderBottom: border, spaceBelow: { v: 10 } } },
    { startIndex: text.length + 5, paragraphId: 'next' },
  ], sectionBreaks: [{ startIndex: text.length + 6, sectionId: 'first' }] }
}

test('the real horizontal-line command and existing alias split author text in one undoable transaction and persist the default border', () => {
  for (const id of ['doc.command.horizontal-line', 'doc.command.insert-divider']) {
    const model = { ...domain.createBlankDocument(), id: 'horizontal-line-api', blocks: [paragraph('p', 'ABCD'), paragraph('next', 'Tail')] }
    model.blocks[0].runs[0].bold = true
    const { studio, document } = open(model), before = copy(document.getModel()), events = []
    studio.events.addEvent('CommandExecuted', event => { if (event.kind === 'document') events.push(event.id) })
    const result = document.executeCommand({ id }, range('p', 2)), blocks = document.getModel().blocks
    assert.equal(result.changed, true)
    assert.deepEqual(blocks.map(block => block.type), ['paragraph', 'divider', 'paragraph', 'paragraph'])
    assert.deepEqual(blocks.map(text), ['AB', '', 'CD', 'Tail'])
    assert.equal(blocks[0].runs[0].bold, true); assert.equal(blocks[2].runs[0].bold, true)
    assert.equal(blocks[1].style.spaceAfter, 10 * 4 / 3)
    assert.deepEqual(borders.documentHorizontalLineBorder(blocks[1]), borders.DOCUMENT_HORIZONTAL_LINE_BORDER)
    assert.deepEqual(events, [id]); assert.equal(history(studio, document.id), 1)
    const saved = document.save(), reopened = open(saved).document
    const written = document.getBody().paragraphs.find(paragraph => paragraph.paragraphId === blocks[1].id)
    assert.deepEqual(written.paragraphStyle.borderBottom, { width: 1, padding: 5, color: { rgb: '#CDD0D8' }, dashStyle: 1 })
    assert.equal(written.paragraphStyle.spaceBelow.v, 10 * 4 / 3)
    assert.equal(written.officeStudio.metadata?.documentDividerBorder, undefined)
    assert.deepEqual(reopened.getModel().blocks.map(text), ['AB', '', 'CD', 'Tail'])
    assert.deepEqual(borders.documentHorizontalLineBorder(reopened.getModel().blocks[1]), borders.DOCUMENT_HORIZONTAL_LINE_BORDER)
    assert.equal(document.undo(), true); assert.equal(document.getText(), before.blocks.map(text).join('\n'))
    assert.equal(document.redo(), true); assert.deepEqual(document.getModel().blocks.map(text), ['AB', '', 'CD', 'Tail'])
  }
})

test('insert-horizontal-line-bellow preserves the selected author text and inserts after the focus paragraph', () => {
  for (const selected of [range('p', 1, 3), range('p', 3, 1)]) {
    const { studio, document } = open()
    assert.equal(document.executeCommand({ id: 'doc.command.insert-horizontal-line-bellow' }, selected).changed, true)
    assert.deepEqual(document.getModel().blocks.map(text), ['ABCD', '', '', 'Tail'])
    assert.deepEqual(document.getModel().blocks.map(block => block.type), ['paragraph', 'divider', 'paragraph', 'paragraph'])
    assert.equal(history(studio, document.id), 1)
    assert.equal(document.undo(), true); assert.equal(document.getText(), 'ABCD\nTail')
    assert.equal(document.redo(), true); assert.deepEqual(document.getModel().blocks.map(text), ['ABCD', '', '', 'Tail'])
  }
})

test('empty borderBottom paragraphs import all public line styles and keep unknown border properties through body reopen', () => {
  for (const [dashStyle, style] of [[0, 'solid'], [1, 'solid'], [2, 'dot'], [3, 'dash']]) {
    const border = { width: 2.5, padding: 8, color: { rgb: '#a13579' }, dashStyle, authorHint: 'retained', offset: 7 }
    const { document } = open(publicModel(borderBody(border))), block = document.getModel().blocks[0]
    assert.equal(block.type, 'divider'); assert.equal(block.runs.length, 0)
    assert.deepEqual(borders.documentHorizontalLineBorder(block), { width: 2.5, padding: 8, color: '#a13579', style })
    const written = document.getBody().paragraphs[0].paragraphStyle.borderBottom
    assert.deepEqual(written, { ...border, dashStyle: dashStyle === 0 ? 1 : dashStyle })
    const reopened = publicModel(document.getBody())
    assert.equal(reopened.blocks[0].type, 'divider')
    assert.deepEqual(borders.documentHorizontalLineBorder(reopened.blocks[0]), borders.documentHorizontalLineBorder(block))
  }
})

test('a border-only paragraph remains a divider after heading and inherited list resolution while its list source stays serializable', () => {
  const body = borderBody({ width: 1, padding: 5, color: { rgb: '#CDD0D8' }, dashStyle: 1 })
  body.paragraphs[0].styleId = 'inherited-list'
  body.paragraphs[0].paragraphStyle.outlineLevel = 0
  const model = publicModel(body, { styles: { 'inherited-list': { bullet: { listType: 'CHECK_LIST', listId: 'counter', nestingLevel: 0 } } } })
  const { document } = open(model)
  assert.equal(document.getModel().blocks[0].type, 'divider')
  assert.equal(document.getBody().paragraphs[0].bullet.listId, 'counter')
  assert.equal(layout.layoutDocument(document.getModel(), { measure: text => text.length * 8 }).dividers.length, 1)
  assert.equal(publicModel(document.getBody()).blocks[0].type, 'divider')
})

test('nonempty paragraphs with a bottom border retain current public text even if old source metadata names a divider', () => {
  for (const source of [undefined, { version: 1, blockType: 'divider' }]) {
    const border = { width: 2, padding: 4, color: { rgb: '#a13579' }, dashStyle: 3, authorHint: 'retained' }
    const body = borderBody(border, 'Current text')
    if (source) body.paragraphs[0].officeStudio = source
    const { document } = open(publicModel(body))
    assert.equal(document.getModel().blocks[0].type, 'paragraph')
    assert.equal(text(document.getModel().blocks[0]), 'Current text')
    assert.deepEqual(document.getBody().paragraphs[0].paragraphStyle.borderBottom, border)
    assert.equal(text(publicModel(document.getBody()).blocks[0]), 'Current text')
  }
})

test('the public import boundary rejects negative widths, negative padding and unknown dash styles', () => {
  for (const border of [{ width: -1 }, { padding: -1 }, { dashStyle: 4 }, { dashStyle: 1.5 }]) {
    assert.throws(() => publicModel(borderBody(border)))
  }
})

test('body and cell layout share divider thickness, color and line style and Canvas draws scaled segments', () => {
  for (const [dashStyle, style] of [[1, 'solid'], [2, 'dot'], [3, 'dash']]) {
    const model = publicModel(borderBody({ width: 2, padding: 7, color: { rgb: '#a13579' }, dashStyle }))
    const table = modelUtils.createTable(1, 1), cellDivider = { ...copy(model.blocks[0]), id: 'cell-divider' }
    table.columnWidths = [160]
    table.rows[0].cells[0].blocks = [cellDivider, paragraph('cell-tail', 'Cell')]
    model.blocks.push({ ...paragraph('table', ''), type: 'table', runs: [], metadata: { table } })
    const before = copy(model), measured = layout.layoutDocument(model, { measure: text => text.length * 8 })
    assert.equal(measured.dividers.length, 2)
    for (const divider of measured.dividers) {
      assert.equal(divider.height, 2); assert.equal(divider.color, '#a13579'); assert.equal(divider.style, style)
    }
    const commands = scene.sceneFromDocument(model, measured,
      { width: 1400, height: 1400, scrollLeft: 0, scrollTop: 0, zoom: 150 },
      { selection: range('next'), focused: false, caretVisible: false, composing: false, images: new Map() }).commands
      .filter(command => command.kind === 'line' && command.color === '#a13579')
    assert.equal(commands.length === 2, style === 'solid')
    assert.ok(commands.length >= 2)
    assert.ok(commands.every(command => command.width === 3 && command.x2 > command.x1))
    assert.deepEqual(model, before)
  }
})

test('content locks and block edit permissions reject both insertion modes without content or history changes', () => {
  for (const locked of [false, true]) {
    const model = { ...domain.createBlankDocument(), id: 'horizontal-line-api', blocks: [paragraph('p', 'ABCD'), paragraph('next', 'Tail')] }
    if (locked) controls.createDocumentContentControl(model, { id: 'locked', type: 'richText', blockId: 'p', startOffset: 0, endOffset: 4, lock: 'contentLocked' })
    if (!locked) model.permissionRules = [{ id: 'deny-p', scope: 'paragraph', targetId: 'p', userIds: ['editor'], action: 'edit', effect: 'deny' }]
    const { studio, document } = open(model), before = copy(document.getModel())
    for (const id of ['doc.command.horizontal-line', 'doc.command.insert-horizontal-line-bellow']) {
      assert.throws(() => document.executeCommand({ id, ...(locked ? { activeContentControlId: 'locked' } : {}) }, range('p', 1, 3)))
      assert.deepEqual(document.getModel(), before); assert.equal(history(studio, document.id), 0)
    }
  }
})

test('story insertion edits the addressed header, keeps body content and restores the same divider through undo, redo and save', () => {
  const model = { ...domain.createBlankDocument(), id: 'horizontal-line-api', blocks: [paragraph('p', 'Body')] }
  model.sectionHeaderFooters = { first: { ...sections.EMPTY_SECTION_HEADER_FOOTER, header: 'Header',
    storyContent: { header: { blocks: [paragraph('header-p', 'Header')], runs: [], paragraphs: [] } } } }
  const { studio, document } = open(model), beforeBody = copy(document.getModel().blocks)
  const host = { kind: 'story', sectionId: 'first', story: 'header' }
  document.executeCommand({ id: 'doc.command.insert-horizontal-line-bellow', host }, range('header-p', 1, 4))
  const blocks = hosts.documentModelForBlockHost(document.getModel(), host).blocks
  assert.deepEqual(blocks.map(text), ['Header', '', ''])
  assert.equal(blocks[1].type, 'divider'); assert.deepEqual(document.getModel().blocks, beforeBody)
  assert.equal(history(studio, document.id), 1)
  assert.equal(document.undo(), true); assert.deepEqual(hosts.documentModelForBlockHost(document.getModel(), host).blocks.map(text), ['Header'])
  assert.equal(document.redo(), true)
  const reopened = open(document.save()).document, saved = hosts.documentModelForBlockHost(reopened.getModel(), host).blocks
  assert.equal(saved[1].id, blocks[1].id)
  assert.deepEqual(borders.documentHorizontalLineBorder(saved[1]), borders.DOCUMENT_HORIZONTAL_LINE_BORDER)
  assert.deepEqual(JSON.parse(JSON.stringify(reopened.getSnapshot().body)), JSON.parse(JSON.stringify(document.getSnapshot().body)))
})

test('explicit structural gaps reuse the right paragraph and preserve both author blocks through one history and body reopen', () => {
  for (const id of ['doc.command.horizontal-line', 'doc.command.insert-horizontal-line-bellow', 'doc.command.insert-divider']) {
    const { studio, document } = open(), before = copy(document.getModel()), events = []
    studio.events.addEvent('CommandExecuted', event => { if (event.kind === 'document') events.push(event.id) })
    const result = document.executeCommand({ id, afterBlockId: 'p' }, range('p', 1, 3))
    const blocks = document.getModel().blocks
    assert.deepEqual(blocks.map(block => block.type), ['paragraph', 'divider', 'paragraph'])
    assert.deepEqual(blocks[0], before.blocks[0]); assert.deepEqual(blocks[2], before.blocks[1])
    assert.deepEqual(result.selection, range('next'))
    assert.deepEqual(events, [id]); assert.equal(history(studio, document.id), 1)
    assert.deepEqual(open(document.save()).document.getModel().blocks.map(text), ['ABCD', '', 'Tail'])
    assert.equal(publicModel(document.getBody()).blocks[1].type, 'divider')
    assert.equal(document.undo(), true); assert.deepEqual(document.getModel().blocks, before.blocks)
    assert.equal(document.redo(), true); assert.deepEqual(document.getModel().blocks.map(text), ['ABCD', '', 'Tail'])
  }
})

test('table and nested-container gaps insert beside the exact owner instead of splitting its final cell or paragraph', () => {
  const { studio, document } = open(), table = modelUtils.createTable(1, 1), block = { ...paragraph('table', ''), type: 'table', runs: [], metadata: { table } }
  table.rows[0].cells[0].blocks = [paragraph('cell-p', 'Cell author')]
  document.executeCommand({ id: 'doc.command.paste-blocks', blocks: [block] }, range('p', 4))
  const actual = document.getModel().blocks.find(block => block.type === 'table'), before = copy(actual)
  const selection = tableSelections.createDocumentTableViewSelection(document.getModel(), actual.id,
    { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }, 'table')
  const count = history(studio, document.id)
  document.executeCommand({ id: 'doc.command.insert-horizontal-line-bellow', afterBlockId: actual.id }, selection)
  const blocks = document.getModel().blocks, position = blocks.findIndex(block => block.id === actual.id)
  assert.deepEqual(blocks[position], before); assert.equal(blocks[position + 1].type, 'divider')
  assert.equal(history(studio, document.id), count + 1)
  assert.equal(document.undo(), true); assert.deepEqual(document.getModel().blocks.find(block => block.id === actual.id), before)
  const nested = open().document
  nested.executeCommand({ id: 'doc.command.wrap-structured-block', blockType: 'quote', blockIds: ['p', 'next'] }, range('p'))
  const quote = nested.getModel().blocks.find(block => block.type === 'quote')
  const owner = quote.children[0], neighbor = quote.children[1], source = copy(quote.children)
  nested.executeCommand({ id: 'doc.command.insert-horizontal-line-bellow', afterBlockId: owner.id }, range(owner.id))
  const changed = nested.getModel().blocks.find(block => block.id === quote.id)
  assert.equal(changed.children[1].type, 'divider')
  const originalAuthor = copy(quote), changedAuthor = copy(changed)
  pagination.clearDocumentQuotePagination(originalAuthor); pagination.clearDocumentQuotePagination(changedAuthor)
  assert.deepEqual(changedAuthor.children[0], originalAuthor.children[0]); assert.deepEqual(changedAuthor.children[2], originalAuthor.children[1])
  assert.equal(changed.children[0].style.keepNext, false, 'the inserted structural rule terminates the generated quote text keep-chain')
})

test('gap insertion respects block-control interiors while an insertion after a complete locked owner stays outside it', () => {
  for (const completeOwner of [false, true]) {
    const model = { ...domain.createBlankDocument(), id: 'horizontal-line-api', blocks: [paragraph('p', 'ABCD'), paragraph('next', 'Tail')] }
    controls.createDocumentContentControl(model, { id: 'locked-owner', type: 'richText', placement: 'block',
      blockId: 'p', startOffset: 0, endOffset: 4, blockRange: { blockIds: completeOwner ? ['p'] : ['p', 'next'] }, lock: 'contentLocked' })
    const { studio, document } = open(model), before = copy(document.getModel())
    const insert = () => document.executeCommand({ id: 'doc.command.insert-horizontal-line-bellow', afterBlockId: 'p' }, range('p', 2))
    if (!completeOwner) {
      assert.throws(insert, /锁定/); assert.deepEqual(document.getModel(), before); assert.equal(history(studio, document.id), 0)
    } else {
      insert(); assert.deepEqual(document.getModel().contentControls, before.contentControls)
      assert.equal(document.getModel().blocks[1].type, 'divider'); assert.equal(history(studio, document.id), 1)
    }
  }
})

test('all six contextual registrations dispatch existing line commands with explicit structural owner and preserve guards', () => {
  for (const mount of ['layout-below', 'content-insert', 'empty-paragraph', 'quick-insert', 'quick-insert-below', 'table-below']) {
    const context = { paragraphId: 'cell-p', afterBlockId: 'table', disabled: false }
    const item = menus.documentStructuredMountedMenuItems(context, mount).find(item => item.id.endsWith('-horizontal-line'))
    assert.ok(item, mount)
    const below = !['empty-paragraph', 'quick-insert'].includes(mount)
    assert.deepEqual(ribbon.documentCommandFromRibbon(item.commandId, item.params), below
      ? { id: 'doc.command.insert-horizontal-line-bellow', afterBlockId: 'table' } : { id: 'doc.command.horizontal-line' })
    assert.equal(menus.documentStructuredMountedMenuItems({ ...context, disabled: true }, mount).find(item => item.id.endsWith('-horizontal-line')).disabled, true)
  }
  for (const params of [{ afterBlockId: '' }, { afterBlockId: 3 }, { afterBlockId: ' '.repeat(2) }, { afterBlockId: 'p'.repeat(4097) }]) {
    assert.equal(ribbon.documentCommandFromRibbon('doc.command.insert-horizontal-line-bellow', params), undefined)
  }
  const { studio, document } = open(), before = copy(document.getModel())
  for (const afterBlockId of ['missing', '', 'p'.repeat(4097)]) {
    assert.throws(() => document.executeCommand({ id: 'doc.command.insert-horizontal-line-bellow', afterBlockId }, range('p')))
    assert.deepEqual(document.getModel(), before); assert.equal(history(studio, document.id), 0)
  }
})

test('a nonempty public paragraph paints its source bottom rule after the final line and retains text, author thickness and history', () => {
  for (const [dashStyle, style] of [[1, 'solid'], [2, 'dot'], [3, 'dash']]) {
    const border = { width: 0.5, padding: 3, color: { rgb: '#a13579' }, dashStyle, authorHint: 'retained' }
    const value = publicModel(borderBody(border, 'Author paragraph')), { studio, document } = open(value), before = copy(document.getModel())
    const measured = layout.layoutDocument(document.getModel(), { measure: text => text.length * 8 })
    const rule = measured.dividers.find(item => item.blockId === 'p'), last = measured.lines.filter(line => line.target.blockId === 'p').at(-1)
    assert.equal(rule.height, 0.5); assert.equal(rule.style, style); assert.equal(rule.color, '#a13579')
    assert.equal(rule.y, last.y + last.height + 3)
    const commands = scene.sceneFromDocument(document.getModel(), measured,
      { width: 1400, height: 1400, scrollLeft: 0.25, scrollTop: 0.75, zoom: 75 },
      { selection: range('next'), focused: false, caretVisible: false, composing: false, images: new Map() }).commands
      .filter(command => command.kind === 'line' && command.color === '#a13579')
    assert.ok(commands.length > 0); assert.ok(commands.every(command => command.width === 0.375 && !command.pixelSnap))
    assert.deepEqual(document.getBody().paragraphs[0].paragraphStyle.borderBottom, border)
    assert.deepEqual(document.getModel(), before); assert.equal(history(studio, document.id), 0)
    assert.equal(text(document.getModel().blocks[0]), 'Author paragraph')
  }
})

test('nonempty inherited paragraph rules share measured cell and story geometry with explicit width-zero suppression', () => {
  const body = borderBody({}, 'Inherited author'), inherited = { width: 2, padding: 4, color: { rgb: '#a13579' }, dashStyle: 3 }
  delete body.paragraphs[0].paragraphStyle.borderBottom
  body.paragraphs[0].styleId = 'border-style'
  const value = publicModel(body, { styles: { 'border-style': { paragraphStyle: { borderBottom: inherited } } } })
  const table = modelUtils.createTable(1, 1), cellParagraph = { ...copy(value.blocks[0]), id: 'cell-source' }
  cellParagraph.runs = cellParagraph.runs.map((run, index) => ({ ...run, id: 'cell-source-run-' + index }))
  table.rows[0].cells[0].blocks = [cellParagraph]; table.columnWidths = [100]
  value.blocks.push({ ...paragraph('table', ''), type: 'table', runs: [], metadata: { table } })
  const measured = layout.layoutDocument(value, { measure: text => text.length * 8 }), rule = measured.dividers.find(item => item.blockId === 'cell-source')
  const last = measured.lines.filter(line => line.target.cellBlockId === 'cell-source').at(-1)
  assert.equal(rule.height, 2); assert.equal(rule.page, last.page); assert.equal(rule.y, last.y + last.height + 4)
  assert.ok(rule.width < measured.pages[0].content.width)
  value.blocks[0].metadata.univerBodyParagraphSource.paragraph.paragraphStyle.borderBottom = { width: 0 }
  assert.equal(layout.layoutDocument(value, { measure: text => text.length * 8 }).dividers.filter(item => item.blockId === 'p').length, 0)
  const storyValue = { ...domain.createBlankDocument(), id: 'horizontal-line-api', blocks: [paragraph('p', 'Body')] }
  storyValue.sectionHeaderFooters = { first: { ...sections.EMPTY_SECTION_HEADER_FOOTER, header: 'Header',
    storyContent: { header: { blocks: [{ ...cellParagraph, id: 'header-source' }], runs: [], paragraphs: [] } } } }
  const storyLayout = layout.layoutDocument(storyValue, { measure: text => text.length * 8 })
  assert.ok(storyLayout.auxiliaryContent.some(content => content.dividers.some(divider => divider.blockId === 'header-source')))
})

test('native paragraph-border DTO enters the same public snapshot and compound bottom-band layout without a second author source', () => {
  for (const [style, widths] of [['double', [1, 1]], ['triple', [1, 1, 1]], ['thickThinSmallGap', [0.25, 1]], ['thinThickThinSmallGap', [0.25, 1, 0.25]]]) {
    const native = { version: 1, borders: Object.fromEntries(borders.DOCUMENT_PARAGRAPH_BORDER_FIELDS.map(field => [field,
      { width: 1, padding: 4, color: { rgb: '#A13579' }, dashStyle: 1, style }])) }
    const envelope = { schemaVersion: 1, parserVersion: 'contract', format: 'docx', fileName: 'borders.docx', size: 100,
      model: 'document', diagnostics: { warnings: [], errors: [], capabilities: [] },
      payload: { modelType: 'document', data: { documentId: 'horizontal-line-api', blocks: [{ id: 'p', type: 'paragraph', content: 'Native author',
        details: { officeParagraphBorders: native, inlines: [{ type: 'text', text: 'Native author' }] } }] } } }
    const value = normalizer.normalizeDocument(envelope), { document } = open(value)
    assert.deepEqual(document.getModel().blocks[0].metadata.documentParagraphBorderSource, native)
    assert.deepEqual(document.getBody().paragraphs[0].paragraphStyle.borderTop, native.borders.borderTop)
    const measured = layout.layoutDocument(document.getModel(), { measure: text => text.length * 8 })
    assert.deepEqual(measured.dividers.filter(divider => divider.blockId === 'p' && divider.paragraphBorderSide === 'bottom').map(divider => divider.height), widths)
    const reopened = publicModel(document.getBody())
    assert.equal(text(reopened.blocks[0]), 'Native author')
    assert.equal(borders.documentParagraphBottomBorder(reopened.blocks[0]).nativeStyle, style)
    assert.deepEqual(layout.layoutDocument(reopened, { measure: text => text.length * 8 }).dividers.filter(divider => divider.paragraphBorderSide === 'bottom').map(divider => divider.height), widths)
    // Current public author data wins over retained native provenance.
    const current = document.getBody(); current.paragraphs[0].paragraphStyle.borderBottom = { width: 0 }
    const suppressed = layout.layoutDocument(publicModel(current), { measure: text => text.length * 8 }).dividers
    assert.equal(suppressed.filter(divider => divider.paragraphBorderSide === 'bottom').length, 0)
    assert.ok(suppressed.some(divider => divider.paragraphBorderSide === 'top'))
  }
})
