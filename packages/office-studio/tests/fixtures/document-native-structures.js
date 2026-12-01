// Synthetic current native domain/DTO fixture. No Rust/Word execution is implied.
import { createBlankDocument } from '../../src/domain/model.ts'
import { createParagraph, createTable } from '../../src/features/document/model/document-model.ts'
import { defaultDocumentCalloutConfig, defaultDocumentCodeConfig } from '../../src/features/document/model/document-structural-blocks.ts'

export const copy = value => structuredClone(value)
const paragraph = (id, text) => ({ ...createParagraph(text), id })

export function nativeStructureFixture(kind, id = kind) {
  const body = kind === 'code' ? [paragraph(`${id}-p`, 'a😀b'), paragraph(`${id}-last`, '  c')]
    : [paragraph(`${id}-p`, kind === 'quote' ? 'Quoted text' : 'Callout text')]
  const config = kind === 'code' ? { code: { ...defaultDocumentCodeConfig(), language: 'typescript' } }
    : kind === 'callout' ? { callout: defaultDocumentCalloutConfig() }
      : kind === 'columns' ? { columns: { version: 1, gap: 20, horizontalPadding: 8, minHeight: 72, layout: 'fixed', responsive: 'shrink', columns: [
        { id: `${id}-left`, widthRatio: 1 }, { id: `${id}-right`, widthRatio: 1 },
      ] } } : {}
  const groups = kind === 'columns' ? [[paragraph(`${id}-p-0`, 'Left')], [paragraph(`${id}-p-1`, 'Right')]]
    : kind === 'callout' ? [[paragraph(`${id}-icon`, '💡')], body]
      : kind === 'code' ? [body.map((_block, index) => paragraph(`${id}-line-${index}`, String(index + 1))), body] : [body]
  const table = createTable(1, groups.length)
  table.columnWidths = groups.map(() => 240); table.style = { layout: 'fixed', align: 'left', indent: 0,
    borders: { top: { width: 0, color: '#8796aa', style: 'solid' }, bottom: { width: 0, color: '#8796aa', style: 'solid' },
      left: { width: kind === 'quote' ? 3 : 0, color: '#8796aa', style: 'solid' }, right: { width: 0, color: '#8796aa', style: 'solid' } } }
  if (kind === 'callout') table.style.fill = config.callout.backgroundColor
  if (kind === 'columns') { table.rows[0].height = 72; table.rows[0].heightRule = 'atLeast' }
  table.rows[0].cells.forEach((cell, index) => {
    cell.blocks = groups[index]; cell.columnIndex = index; cell.rowSpan = 1; cell.colSpan = 1
    cell.style = { margin: { top: 0, bottom: 0, left: kind === 'columns' && index > 0 ? 18 : 8,
      right: kind === 'columns' && index === 0 ? 18 : 8 }, verticalAlign: 'top' }
  })
  const proxy = { ...paragraph(id, ''), type: 'table', runs: [], metadata: { table } }
  const author = { id, type: kind, level: 0, style: { ...proxy.style }, metadata: { authorHint: 'container properties only' }, ...config }
  const control = { id: `${id}-boundary`, type: 'richText', tag: `office-structure:v1:${kind}`, alias: 'Native boundary alias', placement: 'block',
    blockRange: { blockIds: [id] }, blockId: groups[0][0].id, startOffset: 0, endOffset: groups[0][0].runs.map(run => run.text).join('').length,
    rawSdtPr: `<w:sdtPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:f="urn:future"><w:id w:val="17"/><w:tag w:val="office-structure:v1:${kind}"/><w:alias w:val="Native boundary alias"/><f:hint f:value="keep"/></w:sdtPr>`,
    metadata: { officeStructure: { version: 1, kind, block: copy(author), presentation: { hostWidth: 480, mode: 'horizontal', columnWidths: copy(table.columnWidths), style: copy(table.style),
      row: { height: table.rows[0].height, heightRule: table.rows[0].heightRule }, cells: table.rows[0].cells.map(cell => copy(cell.style)) } } } }
  const model = createBlankDocument(); model.id = `native-${id}`; model.blocks = [proxy]; model.contentControls = [control]
  model.metadata = { ...model.metadata, documentFlavor: 2 }
  return { model, proxy, table, control, author, groups }
}

export function nativeStackedColumnsFixture(width = 200, id = 'columns') {
  const fixture = nativeStructureFixture('columns', id), { table, control } = fixture, row = table.rows[0]
  table.rows = row.cells.map((cell, index) => ({ ...copy(row), id: `${row.id}-stack-${index}`, height: index ? 72 : 92,
    cells: [{ ...cell, columnIndex: 0, style: { ...cell.style, margin: { top: 0, left: 8, right: 8, bottom: index ? 0 : 20 } } }] }))
  table.columnWidths = [width]
  const source = control.metadata.officeStructure
  source.block.columns.responsive = 'stack'; source.block.columns.columns.forEach(column => column.minWidth = 150)
  source.presentation = { ...source.presentation, mode: 'stacked', hostWidth: width, columnWidths: [width],
    rows: table.rows.map(row => ({ height: row.height, heightRule: row.heightRule })),
    cells: table.rows.flatMap(row => row.cells.map(cell => copy(cell.style))) }
  return fixture
}

export function nativeStructureEnvelope(kind, options = {}) {
  const fixture = options.stacked ? nativeStackedColumnsFixture(options.width) : nativeStructureFixture(kind), { model, proxy, control, table } = fixture
  const paragraph = block => ({ id: block.id, type: 'paragraph', content: block.runs.map(run => run.text).join(''),
    details: { kind: 'paragraph', inlines: block.runs.map(run => ({ type: 'text', text: run.text })) } })
  const raw = { id: proxy.id, type: 'table', details: { rowCount: table.rows.length, columnCount: table.rows[0].cells.length }, children: table.rows.flatMap((row, rowIndex) => row.cells.map((cell, index) => ({
    id: cell.id, type: 'table_cell', details: { rowIndex, columnIndex: index, rowSpan: 1, columnSpan: 1 }, children: cell.blocks.map(paragraph),
  }))) }
  const { id, blockId: _blockId, blockRange: _blockRange, startOffset: _start, endOffset: _end, ...properties } = copy(control)
  return { ...fixture, envelope: { schemaVersion: 1, parserVersion: 'deferred-synthetic', format: 'docx', fileName: `${kind}.docx`, size: 1, model: 'document',
    payload: { modelType: 'document', data: { documentId: model.id, blocks: [raw], nativeContentControls: [{ id, partName: 'word/document.xml', story: 'body',
      sourceXml: '<w:sdt><w:sdtContent/></w:sdt>', properties, textRanges: [], blockIds: [proxy.id] }] } }, diagnostics: { warnings: [], errors: [], capabilities: [] } } }
}
