import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import {
  calculateDocumentTextStatistics,
  documentPhysicalStatistics,
  documentStatisticsFragments,
} from '../src/features/document/services/document-statistics.ts'

test('counts grapheme clusters, Han characters and Korean words without counting authoring atoms', async () => {
  const statistics = await calculateDocumentTextStatistics(['Hi 中 한글 👩‍💻', 'A\uFFFC B', '  '], 'en-US')
  assert.deepEqual(statistics, {
    words: 5, charactersWithoutSpaces: 8, charactersWithSpaces: 14, paragraphs: 2,
    nonAsianWords: 3, asianCharactersAndKoreanWords: 2,
  })
})

test('counts an exact multiline selection with matching physical body lines and pages', async () => {
  const model = createBlankDocument()
  const first = createParagraph('one two'), second = createParagraph('three four')
  model.blocks = [first, second]
  const selection = { anchor: { blockId: first.id, offset: 4 }, focus: { blockId: second.id, offset: 5 } }
  const fragments = [...documentStatisticsFragments(model, selection)]
  assert.deepEqual(fragments, ['two', 'three'])
  const count = await calculateDocumentTextStatistics(fragments, 'en-US')
  assert.equal(count.words, 2)
  assert.equal(count.paragraphs, 2)
  const layout = layoutDocument(model, { measure: value => value.length * 8 })
  assert.deepEqual(documentPhysicalStatistics(layout, model, selection), { pages: 1, lines: 2 })
})

test('aborting replaced statistics suppresses the prior document result', async () => {
  const controller = new AbortController()
  const counting = calculateDocumentTextStatistics(['old '.repeat(10_000)], 'en-US', controller.signal)
  controller.abort(new DOMException('Selection changed', 'AbortError'))
  await assert.rejects(counting, { name: 'AbortError' })
})
