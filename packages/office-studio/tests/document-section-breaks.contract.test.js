import assert from 'node:assert/strict'
import { test } from 'vitest'
import { normalizeDocument } from '../src/parser/documentNormalizer.ts'

function envelope(blocks) {
  return {
    schemaVersion: 1, parserVersion: 'contract', format: 'docx', fileName: 'breaks.docx', size: 1,
    model: 'document', payload: { modelType: 'document', data: { documentId: 'breaks-doc', blocks } },
    diagnostics: { warnings: [], errors: [], stats: {}, capabilities: ['pageBreaks', 'columnBreaks', 'sectionBreaks'] },
  }
}

test('parser break details normalize to first-class DOCX marker blocks', () => {
  const model = normalizeDocument(envelope([
    { id: 'page-break', type: 'text', content: '', details: { pageBreak: true } },
    { id: 'column-break', type: 'text', content: '', details: { columnBreak: true } },
    { id: 'section-break', type: 'text', content: '', details: { sectionBreak: { type: 'evenPage' } } },
  ]))

  assert.deepEqual(model.blocks.map(block => block.type), ['pageBreak', 'columnBreak', 'sectionBreak'])
  assert.deepEqual(model.blocks.map(block => block.runs.length), [0, 0, 0])
  assert.deepEqual(model.blocks[2].sectionBreak, { type: 'evenPage' })
})


test('section XML keeps the original local owners after a new break precedes an imported one', () => {
  const data = envelope([{ id: 'p', type: 'text', content: 'first' },
    { id: 'native', type: 'text', content: '', details: { sectionBreak: { type: 'continuous' } } },
    { id: 'q', type: 'text', content: 'last' }])
  const sections = [{ sectionPropertiesXml: '<w:sectPr/>' },
    { sectionPropertiesXml: '<w:sectPr><w:docGrid w:charSpace="-4096"/></w:sectPr>' }]
  data.payload.data.sectionLayout = sections
  const model = normalizeDocument(data), original = model.blocks.find(block => block.type === 'sectionBreak')
  model.blocks.unshift({ ...original, id: 'inserted' })
  assert.deepEqual(model.metadata.officeSectionLayoutOwners, { version: 1, ids: ['first', original.id] })
  assert.deepEqual(model.metadata.source.sectionLayout, sections)
  assert.equal(model.metadata.univerBodyFirstSectionSource, undefined)
})

test('an unattached native section cannot steal the next marker, margins or header', () => {
  const id = 'breaks-doc-section-break-7'
  const data = envelope([{ id: 'p', type: 'text', content: 'first' },
    { id, type: 'text', details: { sectionBreak: { type: 'continuous' } } },
    { id: 'last', type: 'text', content: 'end' }])
  const section = (startNodeIndex, marginHeader, text) => ({ startNodeIndex, marginHeader,
    headerSections: [{ referenceType: 'default', partName: `word/header${startNodeIndex}.xml`, storyText: { text } }] })
  data.payload.data.sectionLayout = [section(0, 12, 'first'), section(4, 21, 'unattached'), section(7, 44, 'last')]
  const model = normalizeDocument(data), marker = model.blocks.find(block => block.type === 'sectionBreak')
  assert.deepEqual(model.metadata.officeSectionLayoutOwners.ids, ['first', null, marker.id])
  assert.equal(marker.sectionBreak.setup.marginHeader, 44)
  assert.equal(model.sectionHeaderFooters[marker.id].header, 'last')
  assert.equal(model.metadata.source.sectionLayout[1].headerSections[0].storyText.text, 'unattached')
})

test('current section first-page state has priority over historical or foreign titlePg text', () => {
  const data = envelope([{ id: 'p', type: 'text', content: 'body' }])
  for (const [differentFirstPage, sectionPropertiesXml] of [
    [false, '<w:sectPr><w:titlePg w:val="0"/><w:sectPrChange><w:sectPr><w:titlePg/></w:sectPr></w:sectPrChange></w:sectPr>'],
    [false, '<w:sectPr><f:titlePg/></w:sectPr>'], [true, undefined],
  ]) {
    data.payload.data.sectionLayout = [{ differentFirstPage, sectionPropertiesXml }]
    assert.equal(normalizeDocument(data).sectionHeaderFooters.first.differentFirstPage, differentFirstPage)
  }
})
