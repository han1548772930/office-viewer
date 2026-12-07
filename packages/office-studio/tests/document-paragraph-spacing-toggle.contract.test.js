import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { createParagraph, applyNamedParagraphStyle } from '../src/features/document/model/document-model.ts'
import { executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { createDocumentContentControl } from '../src/features/document/services/content-controls.ts'
import { documentToolbarState } from '../src/components/document/document-toolbar-state.ts'
import { documentCommandFromRibbon } from '../src/components/document/document-ribbon.ts'
import { documentBlockHostSelectionFromLegacyRange, documentModelForBlockHost } from '../src/features/document/services/document-block-host.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'
import { documentStoryParagraphs } from '../src/features/document/model/document-story.ts'
import { createRun } from '../src/features/document/model/document-model.ts'

const toggle = position => ({ id: 'doc.command.toggle-paragraph-spacing', position })
const select = (first, last = first, end = 4) => ({ anchor: { blockId: first.id, offset: 0 }, focus: { blockId: last.id, offset: end } })
function fixture() {
  const model = createBlankDocument(); model.id = 'paragraph-toggle'
  model.blocks = [createParagraph('First'), createParagraph('Last')]
  model.defaultStyle.paragraph.spaceBefore = 0; model.defaultStyle.paragraph.spaceAfter = 24
  return model
}

test('first-paragraph state controls a mixed reversed range and baseline/default add values', () => {
  const model = fixture(), [first, last] = model.blocks, range = select(first, last)
  first.style.spaceBefore = 0; last.style.spaceBefore = 36
  assert.equal(documentToolbarState(model, { anchor: range.focus, focus: range.anchor }).paragraphSpacing.before, false)
  executeDocumentCommand(model, range, toggle('before'))
  assert.deepEqual(model.blocks.map(block => block.style.spaceBefore), [16, 16])
  executeDocumentCommand(model, { anchor: range.focus, focus: range.anchor }, toggle('before'))
  assert.deepEqual(model.blocks.map(block => block.style.spaceBefore), [0, 0])
  first.style.spaceAfter = 0; last.style.spaceAfter = 6
  executeDocumentCommand(model, range, toggle('after'))
  assert.deepEqual(model.blocks.map(block => block.style.spaceAfter), [24, 24])
  applyNamedParagraphStyle(first, 'heading1'); first.style.spaceBefore = 0
  executeDocumentCommand(model, range, toggle('before'))
  assert.deepEqual(model.blocks.map(block => block.style.spaceBefore), [26.7, 26.7])
})

test('whole-paragraph locks reject the spacing transaction and a half-open end is excluded', () => {
  const model = fixture(), [first, last] = model.blocks
  createDocumentContentControl(model, { type: 'text', blockId: last.id, startOffset: 2, endOffset: 4, lock: 'contentLocked' })
  const before = structuredClone(model)
  assert.throws(() => executeDocumentCommand(model, select(first, last), toggle('before')), /locked/)
  assert.deepEqual(model, before)
  executeDocumentCommand(model, select(first, last, 0), toggle('before'))
  assert.equal(model.blocks[0].style.spaceBefore, 16); assert.deepEqual(model.blocks[1], before.blocks[1])
})

test('legacy story projection uses the same spacing command with body and other stories intact', () => {
  const model = fixture(), body = structuredClone(model.blocks), text = 'First\nLast'
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: text, footer: 'Kept',
    storyContent: { header: { runs: [createRun(text)], paragraphs: documentStoryParagraphs(text, model.defaultStyle.paragraph) } } } }
  const host = { kind: 'story', sectionId: 'first', story: 'header' }
  const selection = documentBlockHostSelectionFromLegacyRange(model, 'first', 'header', 0, text.length)
  executeDocumentCommand(model, selection, { ...toggle('before'), host })
  assert.deepEqual(documentModelForBlockHost(model, host).blocks.map(block => block.style.spaceBefore), [16, 16])
  assert.deepEqual(model.blocks, body); assert.equal(model.sectionHeaderFooters.first.footer, 'Kept')
})

test('the public command shares history, save and request validation', () => {
  const model = fixture(), studio = new OfficeStudio({ document: model }); onTestFinished(() => studio.dispose())
  studio.activateDocument(model.id); const document = new FDocument(studio, model.id), before = document.getModel().blocks
  const range = select(before[0], before[1])
  const changed = document.executeCommand(toggle('before'), range)
  assert.equal(changed.changed, true); const after = document.getModel().blocks
  assert.equal(document.undo(), true); assert.deepEqual(document.getModel().blocks, before)
  assert.equal(document.redo(), true); assert.deepEqual(document.getModel().blocks, after)
  const reopened = new OfficeStudio({ document: document.save() }); onTestFinished(() => reopened.dispose())
  const current = new FDocument(reopened, model.id)
  assert.deepEqual(current.getBody().paragraphs, document.getBody().paragraphs)
  assert.equal(current.getBody().dataStream, document.getBody().dataStream)
  assert.deepEqual(current.getModel().blocks.map(block => block.id), after.map(block => block.id))
  after.forEach((block, index) => {
    const restored = current.getModel().blocks[index]
    for (const [key, value] of Object.entries(block.style)) assert.deepEqual(restored.style[key], value)
    for (const [key, value] of Object.entries(block.metadata)) assert.deepEqual(restored.metadata[key], value)
  })
  assert.throws(() => document.executeCommand(toggle('invalid'), range))
  assert.equal(documentCommandFromRibbon('doc.command.toggle-paragraph-spacing', { position: 1 }), undefined)
  assert.deepEqual(documentCommandFromRibbon('doc.command.toggle-paragraph-spacing', { position: 'after' }), toggle('after'))
})
