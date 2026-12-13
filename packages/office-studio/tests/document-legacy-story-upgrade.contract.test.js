import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

let server, normalizeDocument, upgradeDocumentLegacyStoryBlocks, OfficeStudio, FDocument
const studios = new Set(), copy = value => structuredClone(value)
beforeAll(async () => {
  server = await createServer({ cacheDir: 'node_modules/.vite/document-legacy-story-upgrade', optimizeDeps: { noDiscovery: true },
    server: { middlewareMode: true, hmr: false, ws: false }, appType: 'custom', logLevel: 'error' })
  ;({ normalizeDocument, upgradeDocumentLegacyStoryBlocks } = await server.ssrLoadModule('/packages/office-studio/src/parser/documentNormalizer.ts'))
  ;({ OfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio.ts'))
  ;({ FDocument } = await server.ssrLoadModule('/packages/office-studio/src/api/facade.ts'))
})
afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear() })
afterAll(async () => { await server?.close() })

function legacy() {
  const paragraph = (id, text) => ({ id, type: 'paragraph', content: text, details: { style: {}, inlines: [{ text, style: {} }] } })
  const input = { schemaVersion: 1, parserVersion: 'test', format: 'docx', fileName: 'legacy-header.docx', size: 1, model: 'document',
    diagnostics: {}, payload: { modelType: 'document', data: { documentId: 'legacy-story', blocks: [paragraph('body', 'Body')],
      sectionLayout: [{ headerSections: [{ referenceType: 'default', partName: 'word/header1.xml', storyText: {
        text: 'Header', runs: [{ text: 'Header', style: {} }], paragraphs: [{ startOffset: 0, endOffset: 6, style: {} }], fields: [],
        sourceXml: '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Header</w:t></w:r></w:p></w:hdr>',
      } }] }],
    } } }
  const model = normalizeDocument(input)
  model.metadata.source.blocks.push({ id: 'native-header', type: 'header', sourceRefs: [{ partName: 'word/header1.xml' }],
    children: [paragraph('header-paragraph', 'Header')] })
  return model
}

test('unchanged legacy flat stories recover the retained native tree without modifying source snapshots', () => {
  const model = legacy(), before = copy(model), upgraded = upgradeDocumentLegacyStoryBlocks(model)
  assert.notEqual(upgraded, model)
  assert.deepEqual(model, before)
  assert.deepEqual(upgraded.sectionHeaderFooters.first.storyContent.header.blocks.map(block => block.id), ['header-paragraph'])
  assert.equal(upgraded.sectionHeaderFooters.first.header, 'Header')
  assert.deepEqual(upgraded.metadata.source, before.metadata.source)
  assert.equal(upgradeDocumentLegacyStoryBlocks(upgraded), upgraded)
})

test('an authored flat cache is retained when its source baseline no longer matches', () => {
  const model = legacy()
  model.sectionHeaderFooters.first.header = 'Edited'
  model.sectionHeaderFooters.first.storyContent.header.runs[0].text = 'Edited'
  const before = copy(model)
  assert.equal(upgradeDocumentLegacyStoryBlocks(model), model)
  assert.deepEqual(model, before)
})

test('Facade reopening upgrades before editing and retains the new story tree through undo and saving', () => {
  const initial = legacy(), studio = new OfficeStudio({ document: initial, currentUserId: 'editor' }); studios.add(studio)
  studio.activateDocument(initial.id)
  const document = new FDocument(studio, initial.id), before = copy(document.getModel())
  const segmentId = document.getSnapshot().documentStyle.defaultHeaderId, host = document.getSegmentHost(segmentId)
  const point = { blockId: 'header-paragraph', offset: 6 }
  assert.equal(document.executeCommand({ id: 'doc.command.insert-text', text: '!', host }, { anchor: point, focus: point }).changed, true)
  assert.equal(document.getModel().sectionHeaderFooters.first.header, 'Header!')
  assert.equal(document.undo(), true)
  assert.deepEqual(document.getModel(), before)
  assert.equal(document.redo(), true)
  const reopened = new OfficeStudio({ document: document.save(), currentUserId: 'editor' }); studios.add(reopened)
  assert.equal(reopened.getDocumentModel(document.id).sectionHeaderFooters.first.header, 'Header!')
  assert.equal(reopened.getDocumentModel(document.id).sectionHeaderFooters.first.storyContent.header.blocks[0].id, 'header-paragraph')
})

for (const savedIds of [false, true]) test(`recover a moved legacy section by ${savedIds ? 'stored identity' : 'native source ID'}`, () => {
  const model = legacy(), source = model.metadata.source
  const raw = { id: 'legacy-story-section-break-9', type: 'text', details: { sectionBreak: { type: 'continuous' } } }
  source.blocks.push(raw)
  source.sectionLayout = [{ startNodeIndex: 0 }, { ...source.sectionLayout[0], startNodeIndex: 9 }]
  model.sectionHeaderFooters = { original: model.sectionHeaderFooters.first }
  const marker = { ...copy(model.blocks[0]), id: 'original', runs: [], type: 'sectionBreak', sectionBreak: { type: 'continuous' },
    metadata: { source: raw } }
  model.blocks.push({ ...marker, id: 'new', metadata: {} }, marker)
  if (savedIds) model.metadata.officeSectionLayoutOwners = { version: 1, ids: ['first', 'original'] }
  else delete model.metadata.officeSectionLayoutOwners
  const before = copy(model), restored = upgradeDocumentLegacyStoryBlocks(model)
  assert.deepEqual(restored.sectionHeaderFooters.original.storyContent.header.blocks.map(block => block.id), ['header-paragraph'])
  assert.equal(restored.sectionHeaderFooters.new, undefined)
  assert.deepEqual(model, before)
  if (!savedIds) {
    model.blocks.push({ ...copy(marker), id: 'ambiguous' })
    assert.equal(upgradeDocumentLegacyStoryBlocks(model), model)
  }
})


test('removed sections leave their dormant parts intact without blocking unrelated story recovery', () => {
  const model = legacy(), source = model.metadata.source
  source.sectionLayout.push({ startNodeIndex: 9 })
  model.metadata.officeSectionLayoutOwners = { version: 1, ids: ['first', 'removed'] }
  source.dormantStoryOwners = [{ sectionIndex: 1, story: 'footer', reference: { partName: 'word/footer9.xml' },
    source: { story: 'footer', partName: 'word/footer9.xml' } }]
  const before = copy(model), restored = upgradeDocumentLegacyStoryBlocks(model)
  assert.equal(restored.sectionHeaderFooters.first.storyContent.header.blocks[0].id, 'header-paragraph')
  assert.equal(restored.sectionHeaderFooters.removed, undefined)
  assert.deepEqual(restored.metadata.source, before.metadata.source)
  assert.deepEqual(model, before)
})

for (const change of ['sourceXml', 'relationshipsXml', 'owner']) test(`skip an unrelated retained part after a ${change} change`, () => {
  const model = legacy(), story = model.metadata.source.sectionLayout[0].headerSections[0].storyText
  if (change === 'owner') model.sectionHeaderFooters.first.storyContent.header.metadata.officeStoryBlockSource = { version: 1, partName: 'word/header9.xml' }
  else if (change === 'sourceXml') story.sourceXml = story.sourceXml.replace('Header', 'Different')
  else story.relationshipsXml = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
  const before = copy(model)
  assert.equal(upgradeDocumentLegacyStoryBlocks(model), model)
  assert.deepEqual(model, before)
})
