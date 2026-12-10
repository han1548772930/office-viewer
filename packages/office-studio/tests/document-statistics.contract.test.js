import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { layoutDocument, layoutDocumentCooperatively } from '../src/features/document/layout/document-layout.ts'
import { DocumentTextPreparation } from '../src/features/document/layout/document-text-preparation.ts'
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

test('statistics omit paragraphs and table descendants denied by the current view permission', async () => {
  const model = createBlankDocument(), visible = createParagraph('public words'), privateParagraph = createParagraph('private words')
  const table = createParagraph(''), privateCell = createParagraph('private cell'), visibleCell = createParagraph('public cell')
  table.type = 'table'; table.runs = []
  table.metadata.table = { style: { layout: 'fixed' }, columnWidths: [200, 200], rows: [{ id: 'statistics-row', cells: [
    { id: 'private-cell', blocks: [privateCell], rowSpan: 1, colSpan: 1, style: {} },
    { id: 'visible-cell', blocks: [visibleCell], rowSpan: 1, colSpan: 1, style: {} },
  ] }] }
  model.blocks = [visible, privateParagraph, table]
  model.permissionRules = [privateParagraph, privateCell].map(block => ({
    id: `deny-${block.id}`, scope: 'paragraph', targetId: block.id, action: 'view', effect: 'deny', userIds: ['reader'],
  }))
  const actor = { documentId: model.id ?? '', userId: 'reader' }
  assert.deepEqual([...documentStatisticsFragments(model, undefined, actor)], ['public words', 'public cell'])
  assert.equal((await calculateDocumentTextStatistics(documentStatisticsFragments(model, undefined, actor), 'en-US')).words, 4)
  const layout = layoutDocument(model, { measure: value => value.length * 8 })
  const selected = { anchor: { blockId: visible.id, offset: 0 }, focus: { blockId: privateParagraph.id, offset: 13 } }
  assert.deepEqual([...documentStatisticsFragments(model, selected, actor)], ['public words'])
  assert.deepEqual(documentPhysicalStatistics(layout, model, selected, actor), { pages: 1, lines: 1 })
  assert.deepEqual(documentPhysicalStatistics(layout, model, undefined, actor), { pages: 1, lines: 2 })
  assert.deepEqual([...documentStatisticsFragments(model, undefined, { ...actor, userId: 'other-reader' })],
    ['public words', 'private words', 'private cell', 'public cell'])
})

test('a document view denial exposes neither text fragments nor physical statistics', () => {
  const model = createBlankDocument(), paragraph = createParagraph('hidden words')
  model.blocks = [paragraph]
  model.permissionRules = [{ id: 'statistics-document-denied', scope: 'document', action: 'view', effect: 'deny', userIds: ['reader'] }]
  const actor = { documentId: model.id ?? '', userId: 'reader' }, layout = layoutDocument(model, { measure: value => value.length * 8 })
  assert.deepEqual([...documentStatisticsFragments(model, undefined, actor)], [])
  assert.deepEqual(documentPhysicalStatistics(layout, model, undefined, actor), { pages: 0, lines: 0 })
})

test('aborting replaced statistics suppresses the prior document result', async () => {
  const controller = new AbortController()
  const counting = calculateDocumentTextStatistics(['old '.repeat(10_000)], 'en-US', controller.signal)
  controller.abort(new DOMException('Selection changed', 'AbortError'))
  await assert.rejects(counting, { name: 'AbortError' })
})

test('cooperative pagination publishes completed blocks and uses the same physical pages', async () => {
  const model = createBlankDocument()
  model.blocks = [createParagraph('first page'), { ...createParagraph(''), type: 'pageBreak', runs: [] }, createParagraph('second page')]
  const measurer = { measure: value => value.length * 8 }
  const progress = [], expected = layoutDocument(model, measurer)
  const result = await layoutDocumentCooperatively(model, measurer, {
    checkCurrent() {},
    onProgress: value => progress.push(value),
    sliceBudgetMs: 0,
  })
  assert.equal(result.pages.length, 2)
  assert.deepEqual(result.pages, expected.pages)
  assert.deepEqual(result.lines, expected.lines)
  assert.deepEqual(progress, [0, 1, 2, 3].map(completed => ({ completed, total: 3 })))
})

test('cooperative pagination stops at the next block after invalidation', async () => {
  const model = createBlankDocument()
  model.blocks = ['keep', 'drop', 'later'].map(value => createParagraph(value))
  const measured = [], progress = []
  let active = true
  const pending = layoutDocumentCooperatively(model, { measure: value => { measured.push(value); return value.length * 8 } }, {
    checkCurrent() { if (!active) throw new Error('layout replaced') },
    onProgress(value) {
      progress.push(value.completed)
      if (value.completed === 1) active = false
    },
    sliceBudgetMs: 0,
  })
  await assert.rejects(pending, /layout replaced/)
  assert.deepEqual(progress, [0, 1])
  assert.ok(measured.length > 0)
  assert.ok(measured.every(value => !value.includes('later')))
})

test('a single automatic-width table yields while its cells are being measured', async () => {
  const model = createBlankDocument(), table = createParagraph('')
  table.type = 'table'
  table.runs = []
  const totalCells = 32
  table.metadata.table = { style: { layout: 'auto' }, rows: Array.from({ length: totalCells }, (_, row) => ({
    id: `row-${row}`, cells: [{ id: `cell-${row}`, rowSpan: 1, colSpan: 1,
      style: {}, blocks: [createParagraph(`Table value ${row}`)] }],
  })) }
  model.blocks = [table]
  const progress = [], measurer = { measure: value => value.length * 8 }
  const result = await layoutDocumentCooperatively(model, measurer, {
    checkCurrent() {}, onProgress: value => progress.push(value), sliceBudgetMs: 0,
  })
  const expected = layoutDocument(model, measurer)
  assert.deepEqual(result.cells, expected.cells)
  assert.deepEqual(result.lines, expected.lines)
  for (const [phase, total] of [['table-widths', totalCells], ['table-cells', totalCells * 2]]) {
    const current = progress.filter(event => event.phase === phase)
    assert.deepEqual(current.map(event => event.completed), Array.from({ length: total + 1 }, (_, index) => index))
    assert.ok(current.every(event => event.total === total))
  }
})

test('a replaced single long paragraph stops during text measurement', async () => {
  const model = createBlankDocument(), units = 6144
  model.blocks = [createParagraph('王'.repeat(units - 1) + '末')]
  let alive = true
  const measured = [], batches = []
  const pending = layoutDocumentCooperatively(model, { measure: value => { measured.push(value); return value.length * 9 } }, {
    checkCurrent() { if (!alive) throw new Error('document replaced') },
    sliceBudgetMs: 0,
    onProgress(value) {
      if (value.phase !== 'paragraph-text') return
      batches.push(value)
      if (value.completed > 0) alive = false
    },
  })
  await assert.rejects(pending, /document replaced/)
  assert.deepEqual(batches, [0, 512].map(completed => ({ phase: 'paragraph-text', completed, total: units })))
  assert.ok(measured.includes('王'))
  assert.ok(!measured.includes('末'))
})

test('one fixed-width cell yields inside a long nested quote and accepts cancellation', async () => {
  const model = createBlankDocument(), paragraph = createParagraph('中😀'.repeat(3000)), quote = createParagraph(''), table = createParagraph('')
  quote.type = 'quote'; quote.children = [paragraph]; quote.runs = []
  table.type = 'table'; table.runs = []; table.metadata.table = { style: { layout: 'fixed' }, columnWidths: [200],
    rows: [{ id: 'r', cells: [{ id: 'c', blocks: [quote], style: {}, rowSpan: 1, colSpan: 1 }] }] }
  model.blocks = [table]
  const events = [], cancellation = new Error('Replaced cell source')
  let canceled = false
  await assert.rejects(layoutDocumentCooperatively(model, { measure: value => value.length * 8 }, {
    checkCurrent() { if (canceled) throw cancellation }, sliceBudgetMs: 0,
    onProgress(value) {
      if (value.phase === 'paragraph-text') { events.push(value); if (value.completed >= 512) canceled = true }
    },
  }), cancellation)
  assert.ok(events.some(value => value.completed === 0))
  assert.ok(events.some(value => value.completed >= 512 && value.completed < value.total))
  assert.equal(paragraph.runs[0].text, '中😀'.repeat(3000))
})

test('layout progress reports accepted paragraph batches and rejects counts from a canceled result', async () => {
  for (const canceled of [false, true]) {
    let release
    const progress = [], controller = new AbortController()
    const client = { submit(input, options) {
      return { promise: new Promise(resolve => {
        release = () => resolve({
          documentId: options.documentId, modelRevision: options.modelRevision,
          output: { kind: 'documentBidi', levels: new Uint8Array(input.text.length), baseLevels: new Uint8Array(input.text.length),
            paragraphLevels: new Uint8Array(input.directions.length) },
        })
      }) }
    } }
    const preparation = new DocumentTextPreparation(client)
    try {
      const pending = preparation.layout(measurer => [measurer.bidi('one'), measurer.bidi('two')], { measure: () => 8 }, {
        documentId: 'progress', modelRevision: 1, signal: controller.signal, onProgress: value => progress.push(value),
      })
      assert.equal(typeof release, 'function')
      assert.deepEqual(progress, [undefined, { phase: 'bidi', completed: 0, total: 2 }])
      if (canceled) controller.abort()
      release()
      if (canceled) {
        await assert.rejects(pending, { code: 'DOC_TEXT_CANCELLED' })
        assert.deepEqual(progress, [undefined, { phase: 'bidi', completed: 0, total: 2 }])
      } else {
        assert.deepEqual((await pending).map(value => value.text), ['one', 'two'])
        assert.deepEqual(progress, [
          undefined, { phase: 'bidi', completed: 0, total: 2 }, { phase: 'bidi', completed: 2, total: 2 }, undefined,
        ])
      }
    } finally {
      preparation.dispose()
    }
  }
})
