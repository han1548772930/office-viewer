// DTO/source/ACL contracts assume the Rust reader has already verified native
// bytes. They do not replace real VML/Office/browser acceptance.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createSheetWatermark } from '../src/features/sheet-watermark/sheet-watermark-model.ts'
import { normalizeDocumentWatermark } from '../src/features/document/watermark/document-watermark-model.ts'
import { documentWatermarkRulesForPage } from '../src/features/document/watermark/document-watermark.ts'
import { documentWatermarkRuleTargets } from '../src/features/document/watermark/document-watermark-permissions.ts'
import { normalizeDocumentWatermarkImport, applyImportedDocumentWatermark } from '../src/parser/documentWatermarks.ts'

function payload() {
  return { version: 1, author: { version: 1, rules: [{ id: 'native-text', scope: { kind: 'section', sectionId: 'native-section-0' },
    layer: 'behindText', headerStories: ['firstPageHeader'], watermark: createSheetWatermark('text', { content: 'CONFIDENTIAL',
      fontFamily: 'Calibri', fitWidth: 300, fitHeight: 72, x: 200, y: 300, repeat: false }) }] }, sectionIndices: { 'native-text': 0 },
    projections: [{ partName: 'word/header1.xml', drawingId: 'PowerPlusWaterMarkObject1', relationshipId: 'native-vml-textpath', nativeSignature: '0123456789abcdef', mediaSignature: '0123456789abcdef' }],
    nativeSource: { version: 1, imported: [{ ruleId: 'native-text', partName: 'word/header1.xml', drawingId: 'PowerPlusWaterMarkObject1', sectionIndex: 0,
      story: 'firstPageHeader', kind: 'text', sourceXml: '<nativeWatermarkSource><shape/></nativeWatermarkSource>' }], retained: [] } }
}
test('verified native source imports a detached editable author, real section and fitted font without changing body text', () => {
  const model = createBlankDocument(), original = structuredClone(model.blocks), input = payload()
  applyImportedDocumentWatermark(model, input)
  assert.equal(model.watermark.rules[0].scope.sectionId, 'first'); assert.deepEqual(model.watermark.rules[0].headerStories, ['firstPageHeader'])
  assert.equal(model.watermark.rules[0].watermark.config.text.fontFamily, 'Calibri'); assert.deepEqual(model.blocks, original)
  input.author.rules[0].watermark.config.text.content = 'mutated input'
  assert.equal(model.watermark.rules[0].watermark.config.text.content, 'CONFIDENTIAL')
  assert.equal(model.metadata.nativeDocumentWatermarkSource.nativeSource.imported[0].drawingId, 'PowerPlusWaterMarkObject1')
})
test.each(['author', 'section', 'story', 'kind', 'drawing', 'source', 'extra'])('invalid native %s association cannot partly publish the author', failure => {
  const input = payload(), imported = input.nativeSource.imported[0]
  if (failure === 'author') imported.ruleId = 'missing'
  if (failure === 'section') imported.sectionIndex = 1
  if (failure === 'story') imported.story = 'evenPageHeader'
  if (failure === 'kind') imported.kind = 'image'
  if (failure === 'drawing') imported.drawingId = 'logo'
  if (failure === 'source') imported.sourceXml = '<!DOCTYPE shape><shape/>'
  if (failure === 'extra') imported.owner = 'unknown'
  const model = createBlankDocument(), before = structuredClone(model)
  assert.throws(() => applyImportedDocumentWatermark(model, input)); assert.deepEqual(model, before)
})
test('canonical part aliases map one proof and repeated aliases are rejected', () => {
  const input = payload(); input.projections[0].partName = 'WORD/HEADER1.XML'; input.nativeSource.imported[0].partName = 'word/%68eader1.xml'
  assert.equal(normalizeDocumentWatermarkImport(input).nativeSource.imported.length, 1)
  input.projections.push({ ...input.projections[0], partName: 'word/header1.xml' })
  assert.throws(() => normalizeDocumentWatermarkImport(input), /重复/)
})
test('unmapped VML stays a retained native source without acquiring an editable or raster author', () => {
  const input = { version: 1, projections: [], nativeSource: { version: 1, imported: [], retained: [{ partName: 'word/header1.xml', drawingId: 'WordWatermark1',
    reason: 'groupedVmlWatermark', sourceXml: '<nativeWatermarkSource><group/></nativeWatermarkSource>' }] } }
  const model = createBlankDocument(); applyImportedDocumentWatermark(model, input)
  assert.equal(model.watermark, undefined); assert.equal(model.metadata.nativeDocumentWatermarkSource.nativeSource.retained[0].reason, 'groupedVmlWatermark')
})
test('native XML has per-entry and aggregate budgets', () => {
  const input = payload(); input.nativeSource.imported[0].sourceXml = '<shape>' + ' '.repeat(1024 * 1024) + '</shape>'
  assert.throws(() => normalizeDocumentWatermarkImport(input), /预算/)
  const sourceXml = '<shape>' + ' '.repeat(1000000) + '</shape>'
  input.nativeSource.imported = []; input.nativeSource.retained = Array.from({ length: 17 }, (_, index) => ({ partName: 'word/header1.xml', drawingId: String(index), reason: 'unmapped', sourceXml }))
  assert.throws(() => normalizeDocumentWatermarkImport(input), /聚合/)
})
test('header variants, continuous owner and parity pages share the actual view-ACL contract', () => {
  const model = createBlankDocument(); model.blocks.push({ ...structuredClone(model.blocks[0]), id: 'second', type: 'sectionBreak', runs: [], sectionBreak: { type: 'continuous' } })
  model.sectionHeaderFooters = { first: { differentFirstPage: true, differentOddEven: true, linkToPrevious: false }, second: { differentFirstPage: true, differentOddEven: true, linkToPrevious: false } }
  const rule = payload().author.rules[0]; rule.scope.sectionId = 'second'; model.watermark = normalizeDocumentWatermark({ version: 1, rules: [rule] })
  const page = { index: 0, sectionId: 'first', sectionPageIndex: 0, pageNumber: 1, isParityBlank: false, sections: [{ sectionId: 'first' }, { sectionId: 'second' }] }
  assert.equal(documentWatermarkRulesForPage(model, page, undefined, [page]).length, 1)
  assert.equal(documentWatermarkRulesForPage(model, { ...page, isParityBlank: true }, undefined, [page]).length, 0)
  assert.equal(documentWatermarkRulesForPage(model, { ...page, index: 1, sectionId: 'second', pageNumber: 2 }, undefined, [page]).length, 0)
  const ids = documentWatermarkRuleTargets(model, rule).filter(target => target.scope === 'entity').map(target => target.id)
  assert.deepEqual(ids, ['watermark:native-text', 'second:firstPageHeader'])
  model.permissionRules = [{ id: 'deny', scope: 'entity', targetId: 'second:firstPageHeader', action: 'view', effect: 'deny', userIds: [] }]
  assert.equal(documentWatermarkRulesForPage(model, page, { documentId: model.id, userId: 'editor' }, [page]).length, 0)
})
