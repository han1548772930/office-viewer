// Deferred contracts for current parser provenance; no RTL shaping acceptance implied.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { captureDocumentCodeTabSource, documentCodeNativeDirection, documentCodeNativeTabSource, documentCodeTabGrid } from '../src/features/document/code-blocks/document-code-tabs.ts'
import { measureDocumentParagraphLines } from '../src/features/document/layout/document-paragraph-layout.ts'
import { prepareDocumentCodeTabExport } from '../src/features/document/services/document-code-tab-export.ts'
import { normalizeDocumentStructures } from '../src/parser/documentStructures.ts'
import { nativeStructureFixture } from './fixtures/document-native-structures.mjs'

const code = { language: 'plain', showLineNumbers: false, tabSize: 4, wrap: false }, measure = (text, font) => text.length * Number(font.match(/([\d.]+)px/)[1]) / 2
function paragraph(direction = 'ltr') {
  const p = { ...createParagraph('i\tAB\tCD', { fontFamily: 'Courier New', fontSize: 12 }), id: 'native-direction-p' }
  p.metadata.source = { details: { style: { tabStops: [{ alignment: 'left', positionTwips: 1500 }, { alignment: 'left', positionTwips: 2400 }] },
    officeParagraphTabs: { version: 1, direction, stops: [{ alignment: 'start', positionTwips: 1500, leader: 'none' }, { alignment: 'end', positionTwips: 2400, leader: 'none' }] },
    sourceFormat: { version: 1, propertiesXml: '<w:pPr/>', namespaces: {} } } }
  captureDocumentCodeTabSource(p, code, 720)
  return p
}

test('actual parser start/end stops supersede Duke enum fallbacks and align LTR fields correctly', () => {
  const p = paragraph(), grid = documentCodeTabGrid(p, 4, 32)
  assert.deepEqual(grid.nativeStops.map(stop => stop.alignment), ['left', 'right'])
  const line = measureDocumentParagraphLines(p, undefined, 500, { measure }, undefined, code).lines[0]
  let width = 0, starts = []
  for (const glyph of line.glyphs) { if (glyph.text === 'A' || glyph.text === 'C') starts.push(width); width += glyph.width }
  assert.deepEqual(starts, [100, 144]); assert.equal(width, 160)
  assert.deepEqual(p.metadata.officeCodeTabSource.stops.map(stop => stop.alignment), ['start', 'end'])
})

test('source direction is based on resolved native paragraph properties and survives the baseline capture', () => {
  const p = paragraph('rtl')
  assert.equal(documentCodeNativeDirection(p), 'rtl'); assert.equal(documentCodeNativeTabSource(p, 4).direction, 'rtl')
  assert.deepEqual(documentCodeTabGrid(p, 4, 32), { stepPx: 32 })
})

test('changing the current native direction invalidates a previously captured grid', () => {
  const p = paragraph(); p.metadata.source.details.officeParagraphTabs.direction = 'rtl'
  assert.equal(documentCodeNativeTabSource(p, 4), undefined); assert.equal(documentCodeNativeDirection(p), 'rtl')
})

test('changed RTL font/configuration never produces an LTR export measurement', async () => {
  const p = paragraph('rtl'); p.runs[0].fontSize = 18
  const model = { ...createBlankDocument(), blocks: [{ ...createParagraph(), id: 'code', type: 'code', runs: [], children: [p], code: { ...code, tabSize: 8 } }] }
  const result = await prepareDocumentCodeTabExport(model, { requestId: 'rtl-source', deadline: performance.now() + 5000, maxWorkingBytes: 64 * 1024 * 1024 })
  assert.equal(result.metadata.officeCodeTabMetrics, undefined); assert.deepEqual(result, model)
})

test('the actual native container hydration captures resolved start/end and bidi values without old body text', () => {
  const fixture = nativeStructureFixture('code'), p = fixture.groups.at(-1)[0], raw = paragraph('rtl')
  p.metadata.source = raw.metadata.source
  normalizeDocumentStructures(fixture.model)
  assert.equal(p.metadata.officeCodeTabSource.direction, 'rtl'); assert.equal(p.metadata.officeCodeTabSource.stops[1].alignment, 'end')
  assert.equal(JSON.stringify(p.metadata.officeCodeTabSource).includes(p.runs[0].text), false)
})

test('unsupported raw stop values stay visible to the layout adapter instead of inheriting Duke left', () => {
  const p = paragraph(); p.metadata.source.details.officeParagraphTabs.stops[0].alignment = 'num'
  captureDocumentCodeTabSource(p, code, 720)
  assert.equal(p.metadata.officeCodeTabSource.stops[0].alignment, 'num'); assert.deepEqual(documentCodeTabGrid(p, 4, 32), { stepPx: 32 })
})
