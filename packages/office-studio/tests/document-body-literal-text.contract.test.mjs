import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

let server, domain, model, codec, literal, OfficeStudio, FOffice
beforeAll(async () => {
  server = await createServer({ cacheDir: 'node_modules/.vite/document-body-literal-text',
    server: { middlewareMode: true, hmr: false, watch: null }, appType: 'custom', logLevel: 'error' })
  ;[domain, model, codec, literal] = await Promise.all(['domain/model', 'features/document/model/document-model',
    'api/document-body-codec', 'api/document-body-literal-text'].map(path => server.ssrLoadModule(`/packages/office-studio/src/${path}.ts`)))
  ;({ OfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio.ts'))
  ;({ FOffice } = await server.ssrLoadModule('/packages/office-studio/src/api/facade.ts'))
})
afterAll(() => server?.close())
const paragraph = (id, text) => ({ ...model.createParagraph(text), id })
const content = blocks => ({ blocks, runs: [], paragraphs: [], metadata: {} })

test.each(['paragraph', 'quote', 'code'])('%s inline LF and Unicode breaks survive public body save/reopen without becoming sections', type => {
  const text = '甲😀\n12.3\u2028next\r\nlast\rtail', child = paragraph('inside', text)
  const block = type === 'paragraph' ? child : { ...paragraph('container', ''), type, runs: [], children: [child],
    ...(type === 'code' ? { code: { language: 'plaintext', showLineNumbers: true, tabSize: 4, wrap: true } } : {}) }
  const document = { ...domain.createBlankDocument(), id: `literal-${type}`, blocks: [block] }
  const studio = new OfficeStudio({ document }); let reopened
  try {
    const saved = FOffice.newAPI(studio).getDocument(document.id).save()
    assert.equal(saved.body.dataStream.length, text.length + (type === 'paragraph' ? 2 : 4))
    assert.equal([...saved.body.dataStream].filter(character => character === '\n').length, 1, 'only the real terminal section uses LF')
    assert.equal([...saved.body.dataStream].filter(character => character === '\u2028').length, 4, 'CRLF projects as one visible line break')
    reopened = new OfficeStudio({ document: JSON.parse(JSON.stringify(saved)) })
    const actual = reopened.getDocumentModel(document.id).blocks[0]
    assert.equal(model.runText((type === 'paragraph' ? actual : actual.children[0]).runs), text)
    assert.equal(actual.type, type)
    assert.equal(reopened.getDocumentRevision(document.id), 0)
    assert.equal(reopened.getDocumentModel(document.id).modified, false)
  } finally { reopened?.dispose(); studio.dispose() }
})

test('decoded body maps retain UTF-16 positions around inline breaks, emoji and differently formatted runs', () => {
  const block = paragraph('ranges', 'A😀\nB')
  block.runs.push({ ...model.createRun('\r\nC'), id: 'second-run', bold: true })
  const encoded = codec.encodeDocumentBody(content([block])), decoded = codec.decodeDocumentBody(encoded.body, encoded)
  assert.equal(model.runText(decoded.content.blocks[0].runs), 'A😀\nB\r\nC')
  const bold = decoded.content.blocks[0].runs.filter(run => run.bold)
  assert.equal(model.runText(bold), '\r\nC')
  assert.equal(encoded.body.textRuns[1].st, 'A😀\nB'.length)
  const savedAgain = codec.encodeDocumentBody(decoded.content)
  assert.equal(savedAgain.body.dataStream, encoded.body.dataStream)
})

test('an edited public stream invalidates literal-break provenance and retains the new Unicode text', () => {
  const encoded = codec.encodeDocumentBody(content([paragraph('editable', 'A\nB')]))
  encoded.body.dataStream = encoded.body.dataStream.replace('A', 'X')
  const decoded = codec.decodeDocumentBody(encoded.body, encoded)
  assert.equal(model.runText(decoded.content.blocks[0].runs), 'X\u2028B')
})

test('literal-break decoding rejects malformed live positions and leaves plain Unicode text alone', () => {
  const encoded = literal.encodeDocumentBodyLiteralText('A\nB')
  const invalid = structuredClone(encoded.source); invalid.entries[0].offset = 0
  assert.throws(() => literal.decodeDocumentBodyLiteralText(encoded.text, invalid), /换行来源位置/)
  assert.equal(literal.decodeDocumentBodyLiteralText('A\u2028B', undefined), 'A\u2028B')
})

test.each(['quote', 'code'])('%s container paragraph spacing survives public reopening independently of child settings', type => {
  const child = paragraph('child', 'text')
  child.style = { ...child.style, spaceBefore: 3, spaceAfter: 4 }
  const block = { ...paragraph('container', ''), type, runs: [], children: [child],
    ...(type === 'code' ? { code: { language: 'plaintext', showLineNumbers: true, tabSize: 4, wrap: true } } : {}) }
  block.style = { ...block.style, spaceBefore: 8, spaceAfter: 9, keepNext: true }
  const document = { ...domain.createBlankDocument(), id: `spacing-${type}`, blocks: [block] }
  const studio = new OfficeStudio({ document }); let reopened
  try {
    const saved = FOffice.newAPI(studio).getDocument(document.id).save()
    reopened = new OfficeStudio({ document: saved })
    const actual = reopened.getDocumentModel(document.id).blocks[0]
    assert.deepEqual([actual.style.spaceBefore, actual.style.spaceAfter, actual.style.keepNext], [8, 9, true])
    assert.deepEqual([actual.children[0].style.spaceBefore, actual.children[0].style.spaceAfter], [3, 4])
  } finally { reopened?.dispose(); studio.dispose() }
})

test.each(['pageBreak', 'columnBreak', 'sectionBreak'])('%s preserves its own identity and exact paragraph geometry through public saving', type => {
  const block = { ...paragraph('flow-break', ''), type, runs: [],
    style: { ...paragraph('style', '').style, lineHeight: 20, spacingRule: 'exact', spaceAfter: 0, wordWrap: true },
    metadata: { authorTag: 'retained break' }, ...(type === 'sectionBreak' ? { sectionBreak: { type: 'continuous', setup: { columnCount: 2 } } } : {}) }
  const document = { ...domain.createBlankDocument(), id: `style-${type}`, blocks: [paragraph('before', 'before'), block, paragraph('after', 'after')] }
  const studio = new OfficeStudio({ document }); let reopened
  try {
    const saved = FOffice.newAPI(studio).getDocument(document.id).save()
    reopened = new OfficeStudio({ document: saved })
    const actual = reopened.getDocumentModel(document.id).blocks.find(item => item.id === block.id)
    assert.equal(actual.type, type)
    assert.deepEqual([actual.style.lineHeight, actual.style.spacingRule, actual.style.spaceAfter, actual.style.wordWrap], [20, 'exact', 0, true])
    assert.equal(actual.metadata.authorTag, 'retained break')
  } finally { reopened?.dispose(); studio.dispose() }
})

test('mixed object columns preserve image, table and section paragraph geometry across a public snapshot', () => {
  const document = JSON.parse(readFileSync('tests/fixtures/docs/continuous-object-columns.office.json', 'utf8'))
  const studio = new OfficeStudio({ document }); let reopened
  try {
    const api = FOffice.newAPI(studio).getDocument(document.id), before = api.getModel()
    reopened = new OfficeStudio({ document: api.save() })
    const after = reopened.getDocumentModel(document.id), collect = root => {
      const result = []
      function visit(blocks) {
        for (const block of blocks) {
          result.push({ id: block.id, type: block.type, lineHeight: block.style.lineHeight, spacingRule: block.style.spacingRule ?? 'auto',
            spaceBefore: block.style.spaceBefore, spaceAfter: block.style.spaceAfter, wordWrap: block.style.wordWrap })
          for (const children of block.children ? [block.children] : []) visit(children)
          for (const column of block.columns?.columns ?? []) visit(column.blocks)
          for (const row of model.tableForBlock(block)?.rows ?? []) for (const cell of row.cells) visit(cell.blocks)
        }
      }
      visit(root.blocks); return result
    }
    assert.deepEqual(collect(after), collect(before))
  } finally { reopened?.dispose(); studio.dispose() }
})

test('flow-break sources rebase past real control markers and reject a mismatched live token', () => {
  const first = paragraph('before-control', 'A😀B'), last = paragraph('after-control', 'after')
  const page = { ...paragraph('preserved-page', ''), type: 'pageBreak', runs: [] }
  page.style = { ...page.style, spaceAfter: 3, keepNext: true }
  const encoded = codec.encodeDocumentBody(content([first, page, last]), undefined,
    [{ id: 'control', type: 'richText', blockId: first.id, startOffset: 0, endOffset: 3 }])
  const source = encoded.body.officeStudio.flowBreaks[0]
  assert.equal(encoded.body.dataStream[source.startIndex], '\f')
  assert.equal(encoded.body.customRanges.length, 1)
  const decoded = codec.decodeDocumentBody(encoded.body, encoded, { allowSections: true })
  const actual = decoded.content.blocks.find(block => block.id === page.id)
  assert.deepEqual([actual.type, actual.style.spaceAfter, actual.style.keepNext], ['pageBreak', 3, true])
  assert.deepEqual(decoded.contentControls.map(({ id, blockId, startOffset, endOffset }) => ({ id, blockId, startOffset, endOffset })),
    [{ id: 'control', blockId: first.id, startOffset: 0, endOffset: 3 }])
  source.startIndex++
  assert.throws(() => codec.decodeDocumentBody(encoded.body, encoded, { allowSections: true }), /分页或分栏来源/)
})

test('a current public paragraph style remains authoritative over imported block provenance', () => {
  const encoded = codec.encodeDocumentBody(content([paragraph('public-paragraph', 'editable')]))
  encoded.body.paragraphs[0].paragraphStyle.spaceBelow = { v: 27, u: 3 }
  const decoded = codec.decodeDocumentBody(encoded.body, encoded)
  assert.equal(decoded.content.blocks[0].style.spaceAfter, 27)
})
