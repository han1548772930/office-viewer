import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { DocumentLayoutReplayJournal } from '../src/features/document/layout/document-layout-replay-journal.ts'
import { DocumentNoteConvergenceBudget } from '../src/features/document/layout/document-note-convergence.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { layoutDocumentStructuredBlock } from '../src/features/document/layout/document-structural-layout.ts'
import { createDocumentFlowResult } from '../src/features/document/layout/document-note-layout-common.ts'

// Drafts; runtime and performance validation remain deferred.
function frames() {
  const model = createBlankDocument(), page = new DocumentSectionFlow(model).page
  return { model, at: index => ({ ...page, index, y: page.y + index * 1000, pageNumber: index + 1, sectionPageIndex: index,
    content: { ...page.content, y: page.content.y + index * 1000 }, columnProperties: [{ width: page.content.width, paddingEnd: 0 }] }) }
}

test('retained provider geometry changes trigger replay without a second external frame allocation', () => {
  const source = frames(), allocated = [], retained = new Map(), flow = new DocumentSectionFlow(source.model, {
    pageFrame: index => { allocated.push(index); const frame = source.at(index); retained.set(index, frame); return frame },
    replayPageFrame: index => retained.get(index), checkpoint: () => () => {},
  })
  const first = flow.checkpoint(); flow.nextColumn(); first.restore()
  const stable = flow.checkpoint(); flow.nextColumn(); assert.equal(stable.discoveredFrames(), false); stable.restore()
  retained.get(1).columnProperties[0].width -= 20
  retained.get(1).content.width -= 20
  const changed = flow.checkpoint(); flow.nextColumn()
  assert.equal(changed.discoveredFrames(), true)
  assert.equal(flow.column.width, retained.get(1).columnProperties[0].width)
  assert.deepEqual(allocated, [0, 1])
})

test('a managed journal can learn more than 64 distinct destinations before its source placement settles', () => {
  const source = frames(), allocated = [], flow = new DocumentSectionFlow(source.model, {
    pageFrame: index => { assert.equal(index, allocated.length); allocated.push(index); return source.at(index) },
  })
  let passes = 0
  const journal = new DocumentLayoutReplayJournal(flow, [], () => () => {})
  journal.append(() => { const end = Math.min(++passes, 80); for (let index = 0; index < end; index++) flow.nextColumn() })
  assert.equal(passes, 81)
  assert.deepEqual(allocated, Array.from({ length: 81 }, (_, i) => i))
  assert.equal(flow.pages.length, 81)
})

test('pure future frame preview remains available beyond 64 pages without allocating physical pages', () => {
  const source = frames(), allocated = [], predicted = [], flow = new DocumentSectionFlow(source.model, {
    pageFrame: index => { allocated.push(index); return source.at(index) },
    previewPageFrame: index => { predicted.push(index); return source.at(index) },
  })
  const sequence = flow.physicalPagePreviewSequence(), page = sequence(80)
  assert.equal(page.index, 80); assert.equal(page.pageNumber, 81)
  assert.deepEqual(allocated, [0]); assert.equal(flow.pages.length, 1)
  assert.deepEqual(predicted, Array.from({ length: 80 }, (_, i) => i + 1))
})

test('continuous section conflicts consume passes and only a newly rejected authored cut earns progress', () => {
  const budget = new DocumentNoteConvergenceBudget(new Map(), new Set(['a', 'b']))
  assert.equal(budget.rejectSharedBoundaries(new Set(['a'])), true)
  assert.equal(budget.passes, 1); assert.equal(budget.allowedPasses, 65)
  assert.equal(budget.rejectSharedBoundaries(new Set(['a'])), false)
  assert.equal(budget.passes, 2); assert.equal(budget.allowedPasses, 65)
  assert.throws(() => budget.rejectSharedBoundaries(new Set(['unowned'])), /来源/)
})

test('oversized child outputs retain the actual parent column when two child frames share a physical page', () => {
  const model = createBlankDocument()
  model.sectionSetup = { columnCount: 2, columnGap: 20 }
  const block = { ...createParagraph(), type: 'columns', columns: { version: 1, layout: 'fixed', responsive: 'shrink',
    horizontalPadding: 0, minHeight: 1, gap: 0,
    columns: [{ id: 'left', widthRatio: 1, blocks: [createParagraph('left')] },
      { id: 'right', widthRatio: 1, blocks: [createParagraph('right')] }] } }
  model.blocks = [block]
  const flow = new DocumentSectionFlow(model), result = createDocumentFlowResult(flow)
  let childIndex = 0
  layoutDocumentStructuredBlock(block, flow, result, (_blocks, child) => {
    child.consume(1)
    if (childIndex++ === 0) {
      child.nextColumn()
      // Anchor metadata must identify the second parent column even though
      // the floated geometry is outside both child content rectangles.
      result.dividers.push({ blockId: 'floating', page: child.page.index, ...child.location,
        x: child.column.x - 1000, y: child.column.y - 1000, width: 4000, height: 1 })
      child.consume(1)
    }
  })
  const floating = result.dividers.find(item => item.blockId === 'floating')
  assert.equal(flow.pages.length, 1)
  assert.equal(floating.page, 0)
  assert.equal(floating.column, 1)
  assert.equal(floating.sectionFragment, flow.pages[0].sections[0].fragment)
  assert.ok(floating.x < flow.pages[0].content.x)
})


test('temporary nested provider geometry that returns to the retained route is not new replay progress', () => {
  const source = frames(), allocated = [], retained = new Map()
  const flow = new DocumentSectionFlow(source.model, {
    pageFrame: index => { allocated.push(index); const frame = source.at(index); retained.set(index, frame); return frame },
    replayPageFrame: index => retained.get(index), checkpoint: () => () => {},
  })
  const opening = flow.checkpoint(); flow.nextColumn(); opening.restore()
  const settled = flow.checkpoint(), initialVersion = settled.frameVersion()
  retained.get(1).content.y += 20; flow.nextColumn(); settled.restore()
  retained.get(1).content.y -= 20; flow.nextColumn()
  assert.equal(settled.discoveredFrames(), false)
  assert.equal(settled.frameVersion(), initialVersion)
  assert.deepEqual(allocated, [0, 1])
})
