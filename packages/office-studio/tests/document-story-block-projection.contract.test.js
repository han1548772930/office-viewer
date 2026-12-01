import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

let server, createParagraph, projectDocumentStoryBlocks, validateDocumentStoryContent, documentStoryContent
beforeAll(async () => {
  server = await createServer({ configFile: false, optimizeDeps: { noDiscovery: true, include: [] }, server: { middlewareMode: true }, logLevel: 'error' })
  ;({ createParagraph } = await server.ssrLoadModule('/packages/office-studio/src/features/document/model/document-model.ts'))
  ;({ projectDocumentStoryBlocks } = await server.ssrLoadModule('/packages/office-studio/src/features/document/model/document-story-blocks.ts'))
  ;({ validateDocumentStoryContent, documentStoryContent } = await server.ssrLoadModule('/packages/office-studio/src/features/document/model/document-story.ts'))
})
afterAll(async () => { await server?.close() })

test('multi-paragraph story projection preserves exact UTF-16 text and real separator characters', () => {
  const blocks = ['前😀段', '', 'Tail'].map((text, index) => ({ ...createParagraph(text, { fontSize: 15 + index }), id: 'p' + index }))
  const before = structuredClone(blocks), projection = projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] })
  assert.equal(projection.text, '前😀段\n\nTail')
  assert.equal(projection.displayText, projection.text)
  assert.deepEqual(projection.content.paragraphs.map(paragraph => [paragraph.startOffset, paragraph.endOffset]), [[0, 4], [5, 5], [6, 10]])
  assert.deepEqual(projection.content.runs.filter(run => run.id.startsWith('story-projection-separator:')).map(run => [run.text, run.fontSize]), [['\n', 16], ['\n', 17]])
  const flat = { ...projection.content }; delete flat.blocks
  assert.doesNotThrow(() => validateDocumentStoryContent(flat, projection.text))
  assert.deepEqual(documentStoryContent({ header: projection.text, storyContent: { header: flat } }, 'header').runs, flat.runs)
  assert.deepEqual(blocks, before)
})

test('synthetic story separators inherit text formatting without duplicating source object metadata', () => {
  const blocks = [createParagraph('First'), createParagraph('Second', { italic: true, color: '#123456' })]
  blocks[1].runs[0].metadata = { opaqueSource: { id: 'native-object' } }
  const projection = projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] })
  const separator = projection.content.runs.find(run => run.id.startsWith('story-projection-separator:'))
  assert.equal(separator.text, '\n'); assert.equal(separator.italic, true); assert.equal(separator.color, '#123456')
  assert.equal(separator.metadata, undefined)
  assert.deepEqual(projection.content.runs.at(-1).metadata, blocks[1].runs[0].metadata)
  assert.equal(new Set(projection.content.runs.map(run => run.id)).size, projection.content.runs.length)
})

test('a fully projected empty story retains one empty styled input run', () => {
  const block = { ...createParagraph('', { bold: true, fontSize: 23 }), id: 'empty' }
  const projection = projectDocumentStoryBlocks({ blocks: [block], runs: [], paragraphs: [] })
  assert.equal(projection.text, ''); assert.equal(projection.content.runs.length, 1)
  assert.equal(projection.content.runs[0].text, ''); assert.equal(projection.content.runs[0].bold, true)
  assert.equal(projection.content.runs[0].fontSize, 23)
})
