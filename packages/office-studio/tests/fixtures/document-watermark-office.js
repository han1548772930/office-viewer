import { createBlankDocument } from '../../src/domain/model.ts'
import { cloneModel } from '../../src/domain/serialization.ts'
import { createParagraph, createTable, runText } from '../../src/features/document/model/document-model.ts'
import { documentNoteReferenceRunMatches, documentRunHasNoteReference } from '../../src/features/document/model/document-note-reference.ts'
import { documentBlockChildContainers } from '../../src/features/document/model/document-structural-blocks.ts'
import { projectDocumentStoryBlocks } from '../../src/features/document/model/document-story-blocks.ts'
import { insertDocumentNote } from '../../src/features/document/notes/document-note-editing.ts'
import { setDocumentNoteSettings } from '../../src/features/document/notes/document-note-settings.ts'
import { DocumentFontRegistry } from '../../src/features/document/fonts/document-font-registry.ts'
import { createTextMeasurer } from '../../src/features/document/layout/document-layout.ts'
import { prepareDocumentTextLayout } from '../../src/features/document/layout/document-text-preparation.ts'
import { prepareDocumentOutputFonts } from '../../src/features/document/services/document-output-fonts.ts'
import { documentWatermarkPageAnchors } from '../../src/features/document/watermark/document-watermark-page-anchors.ts'
import { createSheetWatermark } from '../../src/features/sheet-watermark/sheet-watermark-model.ts'
import { prepareSheetImageFiles } from '../../src/features/sheet-images/sheet-image-io.ts'
import { exportOfficeModel, resetOfficeWriter } from '../../src/services/exportService.ts'
import { parseOfficeFile, resetParser } from '../../src/services/wasmAdapter.ts'

// The editor's one font/layout engine and real writer/parser Workers are used.
// Word and PDF acceptance run separately against these exact binary artifacts.
const paragraphStyle = { align: 'left', indent: 0, spacingRule: 'exact', lineHeight: 20,
  spaceBefore: 0, spaceAfter: 0, wordWrap: true, widowControl: false, keepLines: false, keepNext: false }
const user = { name: 'Docs Reviewer', email: 'docs@example.test', uid: 'docs-office-user' }
const storeId = '{11111111-2222-3333-4444-555555555555}'

function paragraph(id, text = '') {
  const block = createParagraph(text, { fontFamily: 'Arial', fontSize: 11 })
  block.id = id; block.runs[0].id = `${id}-run`; block.style = { ...paragraphStyle }
  return block
}
function boundary(id, type = 'pageBreak', sectionType = 'nextPage', setup) {
  return { ...paragraph(id), type, runs: [], ...(type === 'sectionBreak'
    ? { sectionBreak: { type: sectionType, ...(setup ? { setup } : {}) } } : {}) }
}
function columns(id, minHeight = 400) {
  return { ...paragraph(id), type: 'columns', runs: [], columns: { version: 1,
    minHeight, horizontalPadding: 8, gap: 16, layout: 'fixed', responsive: 'shrink',
    columns: ['left', 'right'].map(name => ({ id: `${id}-${name}`, widthRatio: 1, blocks: [] })) } }
}
function documentWith(id, blocks) {
  const model = createBlankDocument(); model.id = id; model.name = id; model.blocks = blocks
  model.page = { width: 320, height: 200, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 }
  model.sectionSetup = { marginHeader: 5, marginFooter: 5 }
  model.defaultStyle = { version: 1, text: { ...model.defaultStyle.text, fontFamily: 'Arial', fontSize: 11 },
    paragraph: { ...paragraphStyle } }
  model.sectionHeaderFooters = { first: { header: '', footer: '', firstPageHeader: '', firstPageFooter: '',
    evenPageHeader: '', evenPageFooter: '', differentFirstPage: false,
    differentOddEven: false, linkToPrevious: false } }
  return model
}
function tallTable(id, heightRule, bound = false) {
  const table = createTable(bound ? 2 : 1, 2); table.columnWidths = [140, 140]
  table.style = { ...table.style, layout: 'fixed', cellMargin: { top: 0, bottom: 0, left: 0, right: 0 } }
  table.rows.forEach((row, index) => {
    row.id = `${id}-row-${index}`; row.allowSplit = true
    row.cells.forEach((cell, column) => {
      cell.id = `${id}-cell-${index}-${column}`
      cell.style = { ...cell.style, margin: { top: 0, bottom: 0, left: 0, right: 0 } }
      cell.blocks = [paragraph(`${id}-p-${index}-${column}`, index === 0 && bound
        ? column === 0 ? 'Bound heading' : 'Plain heading' : column === 0 ? 'Left author' : 'Right author')]
    })
  })
  const last = table.rows.at(-1); last.height = 400; last.heightRule = heightRule
  if (bound) { table.headerRowCount = 1; table.titleRow = true }
  const block = { ...paragraph(id), type: 'table', runs: [], metadata: { table } }
  return block
}
const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
function noteTextPages(layout) {
  const output = [], seen = new Set()
  const contents = [...(layout.auxiliaryContent ?? []).filter(content => content.host.kind === 'note'),
    ...(layout.noteDecorations ?? []).filter(content => content.sourceNoteId).map(content => ({ ...content,
      host: { kind: 'note', noteKind: content.noteKind, noteId: content.sourceNoteId }, decoration: content.kind }))]
  for (const content of contents) {
    for (const line of content.lines) {
      const text = line.glyphs.filter(glyph => !glyph.note).map(glyph => glyph.text).join('').trim()
      if (!text) continue
      const physicalPage = content.page + 1, key = `${content.host.noteKind}/${content.host.noteId}/${physicalPage}/${text}`
      if (seen.has(key)) continue
      seen.add(key)
      output.push({ noteKind: content.host.noteKind, noteId: content.host.noteId, physicalPage, text,
        ...(content.decoration ? { decoration: content.decoration } : {}) })
    }
  }
  return output
}
function noteDocument(id, kind, content, decoration) {
  const model = documentWith(id, [paragraph(`${id}-reference`, 'Note reference')])
  const point = { blockId: model.blocks[0].id, offset: 'Note reference'.length }
  insertDocumentNote(model, { anchor: point, focus: point }, kind, { noteId: `${id}-note`, content: story(content) })
  setDocumentNoteSettings(model, kind, { separator: story(decoration === 'separator'
    ? Array.from({ length: 20 }, (_, index) => paragraph(`${id}-separator-${index}`, `Separator ${index}`)) : []),
    continuationSeparator: story([]), continuationNotice: story(decoration === 'continuationNotice'
      ? Array.from({ length: 20 }, (_, index) => paragraph(`${id}-notice-${index}`, `Notice ${index}`)) : []),
    ...(kind === 'footnote' ? { columnCount: 1 } : {}) })
  return model
}

function buildCase(id) {
  if (['text-subset', 'image-subset', 'user-subset'].includes(id)) return documentWith(id, [
    paragraph(`${id}-one`, 'First physical page'), boundary(`${id}-break-one`),
    paragraph(`${id}-two`, 'Second physical page'), boundary(`${id}-break-two`),
    paragraph(`${id}-three`, 'Third physical page'),
  ])
  if (id === 'middle-empty' || id === 'trailing-empty') return documentWith(id,
    [boundary(`${id}-break-one`), boundary(`${id}-break-two`)])
  if (id === 'odd-parity-blank') return documentWith(id, [paragraph(`${id}-one`, 'Before odd section'),
    boundary(`${id}-section`, 'sectionBreak', 'oddPage'), paragraph(`${id}-three`, 'After odd section')])
  if (id === 'logical-reset') return documentWith(id, [paragraph(`${id}-one`, 'Before page restart'),
    boundary(`${id}-section`, 'sectionBreak', 'nextPage', { pageNumberStart: 11 }),
    paragraph(`${id}-two`, 'Logical eleven'), boundary(`${id}-break`), paragraph(`${id}-three`, 'Logical twelve')])
  if (id === 'exact-tall-table' || id === 'atleast-tall-table' || id === 'bound-repeated-header') {
    const model = documentWith(id, [tallTable(`${id}-table`, id === 'atleast-tall-table' ? 'atLeast' : 'exact',
      id === 'bound-repeated-header')])
    if (id === 'bound-repeated-header') {
      model.contentControls = [{ id: `${id}-control`, type: 'text', placement: 'cell',
        blockId: `${id}-table-p-0-0`, startOffset: 0, endOffset: 'Bound heading'.length,
        alias: 'Single bound heading', tag: 'docs-word-bound-heading', multiLine: false,
        dataBinding: { xpath: '/data/heading', storeItemID: storeId, cachedResult: 'Bound heading', dirty: false } }]
      model.customXmlParts = [{ partName: 'customXml/item1.xml', storeItemID: storeId,
        xml: '<data><heading>Bound heading</heading></data>' }]
    }
    return model
  }
  if (id === 'empty-column-minimum') return documentWith(id, [columns(`${id}-columns`, 400)])
  if (id === 'footnote-break' || id === 'endnote-break') {
    const kind = id.startsWith('footnote') ? 'footnote' : 'endnote'
    return noteDocument(id, kind, [boundary(`${id}-note-break`), paragraph(`${id}-note-text`, `${kind} author`)])
  }
  if (id === 'footnote-separator' || id === 'endnote-notice') {
    const kind = id.startsWith('footnote') ? 'footnote' : 'endnote'
    const content = kind === 'endnote' ? Array.from({ length: 12 }, (_, index) => paragraph(`${id}-note-${index}`, `Note ${index}`))
      : [paragraph(`${id}-note-text`, `${kind} author`)]
    return noteDocument(id, kind, content,
      kind === 'footnote' ? 'separator' : 'continuationNotice')
  }
  throw new Error(`Unknown Docs Word matrix case: ${id}`)
}

function storySummary(content) {
  if (!content || !Array.isArray(content.blocks)) throw new Error('Native note acceptance requires the authoritative block tree')
  const visit = blocks => blocks.map(block => ({ type: block.type,
    text: runText(block.runs.filter(run => !documentRunHasNoteReference(run))),
    children: documentBlockChildContainers(block).map(visit) }))
  return visit(content.blocks)
}
function summary(model) {
  const text = [], tables = []
  const notes = Object.fromEntries(['footnote', 'endnote'].map(kind => [kind,
    Object.entries(model[kind === 'footnote' ? 'footnotes' : 'endnotes'] ?? {}).map(([key, note]) => {
      if (key !== note.id) throw new Error(`The ${kind} native record key and identity differ`)
      const projection = projectDocumentStoryBlocks(note.content, 'display')
      if (projection.text !== note.text) throw new Error(`The ${kind} text cache differs from its author blocks`)
      return { id: note.id, text: note.text, blocks: storySummary(note.content), references: [] }
    })]))
  const noteRecords = ['footnote', 'endnote'].flatMap(kind =>
    Object.values(model[kind === 'footnote' ? 'footnotes' : 'endnotes'] ?? {}).map(note => ({ kind, note,
      summary: notes[kind].find(value => value.id === note.id) })))
  const visit = (blocks, path = []) => {
    for (const [index, block] of blocks.entries()) {
      const blockPath = [...path, index]
      const value = runText(block.runs.filter(run => !documentRunHasNoteReference(run)))
      if (value && block.type !== 'table') text.push(value)
      let textOffset = 0, ordinal = 0
      for (const run of block.runs) {
        if (documentRunHasNoteReference(run)) {
          const matches = noteRecords.filter(({ kind, note }) => documentNoteReferenceRunMatches(run, note, kind))
          if (matches.length !== 1) throw new Error('Every native body reference must resolve to exactly one note record')
          matches[0].summary.references.push({ blockPath, textOffset, ordinal: ordinal++ })
        } else { textOffset += run.text.length; ordinal = 0 }
      }
      const table = block.metadata.table
      if (table) tables.push({ rows: table.rows.map(row => ({ id: row.id, height: row.height ?? null,
        heightRule: row.heightRule ?? 'auto', cells: row.cells.map(cell => ({ id: cell.id, rowSpan: cell.rowSpan, colSpan: cell.colSpan })) })),
        headerRowCount: table.headerRowCount ?? 0 })
      for (const [container, children] of documentBlockChildContainers(block).entries()) visit(children, [...blockPath, container])
    }
  }
  visit(model.blocks)
  for (const kind of ['footnote', 'endnote']) {
    if (notes[kind].some(note => !note.references.length)) throw new Error(`An authored ${kind} has no live native reference`)
    notes[kind].sort((a, b) => JSON.stringify(a.references).localeCompare(JSON.stringify(b.references)))
  }
  const decorations = Object.fromEntries(['footnote', 'endnote'].map(kind => [kind,
    Object.fromEntries(['separator', 'continuationSeparator', 'continuationNotice'].map(key => [key,
      model.noteSettings?.[kind]?.[key] ? storySummary(model.noteSettings[kind][key]) : []]))]))
  const controls = (model.contentControls ?? []).map(control => ({ id: control.id, type: control.type,
    alias: control.alias, tag: control.tag, dataBinding: control.dataBinding && {
      xpath: control.dataBinding.xpath, storeItemID: control.dataBinding.storeItemID,
    } })).sort((a, b) => a.id.localeCompare(b.id))
  return JSON.parse(JSON.stringify({ text, tables, notes, decorations, controls, watermark: model.watermark }))
}
async function layoutFor(model) {
  const registry = new DocumentFontRegistry(document)
  const options = { deadline: performance.now() + 60_000, maxWorkingBytes: 256 * 1024 * 1024 }
  try {
    const fonts = await registry.prepare(model, { deadline: options.deadline, maximumBytes: options.maxWorkingBytes })
    await prepareDocumentOutputFonts(model, { ...options, hostDocument: document, resolveFont: fonts.resolveFont })
    return await prepareDocumentTextLayout(model, createTextMeasurer(document, true), { ...options,
      documentId: model.id, modelRevision: 0, fonts })
  } finally { registry.dispose() }
}
async function watermarkFor(id) {
  if (id === 'image-subset') {
    const canvas = document.createElement('canvas'); canvas.width = 80; canvas.height = 40
    try {
      const context = canvas.getContext('2d'); context.fillStyle = '#a82080'; context.fillRect(0, 0, 80, 40)
      context.fillStyle = '#ffffff'; context.font = '16px Arial'; context.fillText('WM', 24, 26)
      const blob = await new Promise((resolve, reject) => canvas.toBlob(value => value ? resolve(value)
        : reject(new Error('Watermark PNG failed')), 'image/png'))
      const [resource] = await prepareSheetImageFiles([new File([blob], 'docs-watermark.png', { type: 'image/png' })])
      return createSheetWatermark('image', { url: resource.source, resource, width: 80, height: 40,
        originRatio: 2, repeat: false, rotate: -20, opacity: .45, x: 35, y: 65 })
    } finally { canvas.width = canvas.height = 1 }
  }
  const config = { fontFamily: 'Arial', fontSize: 20, color: '#a82080', repeat: false,
    rotate: -20, opacity: .45, x: 25, y: 65 }
  return id === 'user-subset'
    ? createSheetWatermark('userInfo', { ...config, name: true, email: false, uid: true, phone: false })
    : createSheetWatermark('text', { ...config, content: 'DOCS WATERMARK' })
}
async function read(bytes, id) {
  try {
    const result = await parseOfficeFile(new File([bytes], `${id}.docx`), { unitId: id })
    if (result.kind !== 'document') throw new Error('Actual DOCX parser returned the wrong product')
    return result
  } catch (error) { throw new Error(`${error.code ?? 'PARSE_FAILED'}: ${error.message}; ${error.details ?? ''}; ${JSON.stringify(error.diagnostics ?? [])}`) }
}

window.documentWatermarkOffice = {
  async layoutEvidence(id) {
    const model = buildCase(id), layout = await layoutFor(model)
    return { id, pages: layout.pages.map(page => ({ index: page.index, pageNumber: page.pageNumber, content: page.content })),
      decorations: (layout.noteDecorations ?? []).map(fragment => ({ noteKind: fragment.noteKind, kind: fragment.kind,
        sourceNoteId: fragment.sourceNoteId, page: fragment.page, y: fragment.y, height: fragment.height,
        continuedBefore: fragment.continuedBefore, continuedAfter: fragment.continuedAfter,
        lines: fragment.lines.map(line => ({ blockId: line.target.cellBlockId ?? line.target.blockId,
          start: line.start, end: line.end, y: line.y, height: line.height })) })),
      notes: (layout.auxiliaryContent ?? []).filter(content => content.host.kind === 'note').map(content => ({
        host: content.host, page: content.page, y: content.y, height: content.height,
        lines: content.lines.map(line => ({ blockId: line.target.cellBlockId ?? line.target.blockId, start: line.start,
          y: line.y, height: line.height })) })) }
  },
  async exportCase(id) {
    try {
      const model = buildCase(id), plain = cloneModel(model), layout = await layoutFor(model)
      let endPage = id === 'trailing-empty' || id === 'logical-reset' ? 3 : 2
      if (id === 'footnote-separator' || id === 'endnote-notice') {
        const decoration = id === 'footnote-separator' ? 'separator' : 'continuationNotice'
        const target = layout.pages.find(page => layout.noteDecorations.some(content => content.page === page.index && content.kind === decoration)
          && layout.pageContent[page.index].lines.length === 0
          && !layout.auxiliaryContent.some(content => content.page === page.index && content.lines.length))
        if (!target) throw new Error(`Production layout has no ${decoration}-only physical page`)
        endPage = target.index + 1
      }
      model.watermark = { version: 1, rules: [{ id: `${id}-rule`, scope: { kind: 'pages', startPage: endPage, endPage },
        layer: 'behindText', watermark: await watermarkFor(id) }] }
      const before = JSON.stringify(model)
      const plan = documentWatermarkPageAnchors(model, model.watermark, layout)
      const baseline = await exportOfficeModel('document', plain, { timeoutMs: 90_000 })
      const write = await exportOfficeModel('document', model, { timeoutMs: 90_000, watermarkUser: user })
      window.documentWatermarkOffice.lastExport = { id, bytes: Array.from(write.bytes), baselineBytes: Array.from(baseline.bytes),
        unchanged: before === JSON.stringify(model), source: summary(model), plan, coveredPages: [endPage],
        expectedNoteTextPages: noteTextPages(layout),
        pages: layout.pages.map(page => ({ index: page.index, sectionId: page.sectionId, pageNumber: page.pageNumber, isParityBlank: page.isParityBlank })),
        warnings: [baseline.warnings, write.warnings], metrics: { baseline: baseline.metrics, write: write.metrics } }
      const first = await read(write.bytes, `${id}-first`)
      const again = await exportOfficeModel('document', first.model, { timeoutMs: 90_000, watermarkUser: user })
      const after = await read(again.bytes, `${id}-after`)
      return { id, bytes: Array.from(write.bytes), baselineBytes: Array.from(baseline.bytes),
        unchanged: before === JSON.stringify(model), source: summary(model), first: summary(first.model), after: summary(after.model),
        plan, pages: layout.pages.map(page => ({ index: page.index, sectionId: page.sectionId,
          pageNumber: page.pageNumber, isParityBlank: page.isParityBlank })), coveredPages: [endPage],
        expectedNoteTextPages: noteTextPages(layout),
        warnings: [baseline.warnings, write.warnings, again.warnings],
        diagnostics: [first.model.diagnostics ?? [], after.model.diagnostics ?? []],
        metrics: { baseline: baseline.metrics, write: write.metrics, again: again.metrics,
          firstParse: first.task.metrics, afterParse: after.task.metrics } }
    } finally { resetOfficeWriter(); resetParser() }
  },
  async reopen(bytes, id) {
    try {
      const result = await read(new Uint8Array(bytes), id), layout = await layoutFor(result.model)
      return { summary: summary(result.model), diagnostics: result.model.diagnostics ?? [], metrics: result.task.metrics,
        nativeNotes: { footnotes: result.model.footnotes, endnotes: result.model.endnotes },
        pages: layout.pages.map(page => ({ index: page.index, pageNumber: page.pageNumber, isParityBlank: page.isParityBlank })) }
    } finally { resetParser() }
  },
}
