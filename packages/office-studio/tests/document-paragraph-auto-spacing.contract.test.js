import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun, createTable, applyNamedParagraphStyle } from '../src/features/document/model/document-model.ts'
import { documentDefaultStyle } from '../src/features/document/model/document-default-style.ts'
import { documentParagraphStyleIdentity, documentBlockParagraphSpacing } from '../src/features/document/layout/document-paragraph-spacing.ts'
import { documentParagraphBorderPlan } from '../src/features/document/layout/document-paragraph-border.ts'
import { documentParagraphHasSpacing, documentToggleParagraphSpacingPatch } from '../src/features/document/model/document-paragraph-spacing.ts'
import { applyDocumentParagraphStylePatch, validateDocumentParagraphStylePatch } from '../src/features/document/services/document-settings.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { measureDocumentTable } from '../src/features/document/layout/document-table-measurement.ts'
import { decodeDocumentBody, encodeDocumentBody } from '../src/api/document-body-codec.ts'
import { executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { documentToolbarState } from '../src/components/document/document-toolbar-state.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'
import { documentStoryParagraphs } from '../src/features/document/model/document-story.ts'
import { createDocumentContentControl } from '../src/features/document/services/content-controls.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { normalizeDocument as normalizeParsedDocument } from '../src/parser/documentNormalizer.ts'

// Implementation drafts: do not run before the unified validation phase.
const measurer = { measure: text => text.length * 8 }, auto = 14 * 96 / 72
const near = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-7, `${actual} != ${expected}`)
function paragraph(id, patch = {}, styleId = 'Body') {
  const block = createParagraph(id); block.id = id
  block.style = { ...block.style, lineHeight: 20, spacingRule: 'exact', spaceBefore: 0, spaceAfter: 0, ...patch }
  block.metadata.styleId = styleId
  return block
}
function model(blocks) {
  const value = createBlankDocument(); value.id = 'paragraph-auto-spacing'; value.blocks = blocks
  value.page = { width: 360, height: 400, marginTop: 30, marginBottom: 30, marginLeft: 30, marginRight: 30 }
  return value
}
const selection = (first, last = first, end = 1) => ({ anchor: { blockId: first.id, offset: 0 }, focus: { blockId: last.id, offset: end } })

test('traditional paragraph boundaries take the maximum distance and layout never writes derived spacing into the model', () => {
  const blocks = [paragraph('a', { spaceAfter: 12 }), paragraph('b', { spaceBefore: 19 })], value = model(blocks), before = structuredClone(value)
  const result = layoutDocument(value, measurer), [first, last] = result.lines
  near(last.y - first.y - first.height, 19)
  assert.equal(documentParagraphBorderPlan(blocks, 1).spaceBefore, 7)
  assert.equal(documentBlockParagraphSpacing(blocks, 1, false).spaceBefore, 19)
  assert.deepEqual(value, before)
})

test('contextual spacing suppresses each author side independently and compares style IDs instead of equal formatting', () => {
  const blocks = [paragraph('a', { spaceAfter: 12, contextualSpacing: true }), paragraph('b', { spaceBefore: 19, contextualSpacing: true })]
  assert.equal(documentBlockParagraphSpacing(blocks, 0).spaceAfter, 0)
  assert.equal(documentBlockParagraphSpacing(blocks, 1).spaceBefore, 0)
  blocks[1].metadata.styleId = 'Other'
  assert.equal(documentBlockParagraphSpacing(blocks, 0).spaceAfter, 12)
  assert.equal(documentBlockParagraphSpacing(blocks, 1).spaceBefore, 7)
  blocks[1].metadata.styleId = 'Body'; blocks[1].style.contextualSpacing = false
  assert.equal(documentBlockParagraphSpacing(blocks, 1).spaceBefore, 19)
  const split = [blocks[0], { ...paragraph('break'), type: 'pageBreak', runs: [] }, blocks[1]]
  assert.equal(documentBlockParagraphSpacing(split, 0).spaceAfter, 12)
  assert.equal(documentBlockParagraphSpacing(split, 2).spaceBefore, 19)
})

test('automatic spacing uses 14 points, zero at the host start, and suppresses only the same style and list instance', () => {
  const blocks = [paragraph('a', { beforeAutoSpacing: true, afterAutoSpacing: true }), paragraph('b', { beforeAutoSpacing: true, afterAutoSpacing: true })]
  assert.equal(documentBlockParagraphSpacing(blocks, 0).spaceBefore, 0)
  near(documentBlockParagraphSpacing(blocks, 0).spaceAfter, auto)
  assert.equal(documentBlockParagraphSpacing(blocks, 1).spaceBefore, 0)
  for (const block of blocks) { block.type = 'numbered'; block.list = { id: 'list-a', preset: 'ORDER_LIST' } }
  assert.equal(documentBlockParagraphSpacing(blocks, 0).spaceAfter, 0)
  assert.equal(documentBlockParagraphSpacing(blocks, 1).spaceBefore, 0)
  blocks[1].list.id = 'list-b'
  near(documentBlockParagraphSpacing(blocks, 0).spaceAfter, auto)
  blocks[1].list.id = 'list-a'; blocks[1].metadata.styleId = 'Other'
  near(documentBlockParagraphSpacing(blocks, 0).spaceAfter, auto)
  // The reference add/remove menu reads the authored distance, not the
  // automatic layout value. Its numeric toggle retains each paragraph mode.
  assert.equal(documentParagraphHasSpacing({ spaceBefore: 0, beforeAutoSpacing: true }, 'before'), false)
  const value = model(blocks)
  executeDocumentCommand(value, selection(blocks[0], blocks[1]), { id: 'doc.command.toggle-paragraph-spacing', position: 'before' })
  assert.deepEqual(blocks.map(block => block.style.beforeAutoSpacing), [true, true])
})

test('cell measurement suppresses trailing automatic space without affecting the neighboring cell or body', () => {
  const table = createTable(1, 2), first = paragraph('cell-a', { spaceAfter: 39, afterAutoSpacing: true }), other = paragraph('cell-b')
  table.columnWidths = [120, 120]; table.rows[0].cells[0].blocks = [first]; table.rows[0].cells[1].blocks = [other]
  const block = { ...paragraph('table'), type: 'table', runs: [], metadata: { table } }
  const automatic = measureDocumentTable(block, 240, new Map(), measurer)
  first.style.afterAutoSpacing = false; first.style.spaceAfter = 0
  const zero = measureDocumentTable(block, 240, new Map(), measurer)
  near(automatic.height, zero.height)
  first.style.spaceAfter = 39
  assert.ok(measureDocumentTable(block, 240, new Map(), measurer).height > zero.height)
  first.style.afterAutoSpacing = true
  near(documentBlockParagraphSpacing([first], 0).spaceAfter, auto)
})

test('legacy page story layout resolves contextual and automatic spacing through the same source identities', () => {
  const blocks = [paragraph('One', { spaceAfter: 23, contextualSpacing: true }), paragraph('Two', { spaceBefore: 31, contextualSpacing: true })]
  const value = model([paragraph('body')]), text = 'One\nTwo', paragraphs = documentStoryParagraphs(text, blocks[0].style)
  paragraphs.forEach((item, index) => { item.style = { ...blocks[index].style }; item.metadata = { ...blocks[index].metadata } })
  value.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: text,
    storyContent: { header: { runs: [createRun(text)], paragraphs } } } }
  let lines = layoutDocument(value, measurer).pageHeaderFooters[0].headerLayoutLines
  near(lines[1].y - lines[0].y - lines[0].height, 0)
  paragraphs[1].metadata.styleId = 'Other'
  lines = layoutDocument(value, measurer).pageHeaderFooters[0].headerLayoutLines
  near(lines[1].y - lines[0].y - lines[0].height, 31)
})

test('public basedOn inheritance preserves absent flags, explicit false, default style identity and custom toggle baseline', () => {
  const styles = { base: { paragraphStyle: { contextualSpacing: 1, beforeAutoSpacing: 1, afterAutoSpacing: 1, spaceAbove: { v: 27, u: 3 } } }, child: { basedOn: 'base' } }
  const options = { styles, defaultParagraphStyleId: 'child' }
  const body = { dataStream: 'A\rB\r\n', paragraphs: [{ startIndex: 1, paragraphId: 'a' },
    { startIndex: 3, paragraphId: 'b', paragraphStyle: { contextualSpacing: 0, beforeAutoSpacing: 0 } }] }
  const decoded = decodeDocumentBody(body, {}, options), [first, last] = decoded.content.blocks
  assert.equal(first.style.contextualSpacing, true); assert.equal(last.style.contextualSpacing, false)
  assert.equal(documentParagraphStyleIdentity(first), documentParagraphStyleIdentity(last))
  const saved = encodeDocumentBody(decoded.content)
  assert.equal(saved.body.paragraphs[0].paragraphStyle.contextualSpacing, undefined)
  assert.equal(saved.body.paragraphs[1].paragraphStyle.contextualSpacing, 0)
  applyDocumentParagraphStylePatch(first, { contextualSpacing: true, beforeAutoSpacing: false, spaceBefore: 0 })
  const written = encodeDocumentBody(decoded.content)
  assert.equal(written.body.paragraphs[0].paragraphStyle.contextualSpacing, 1)
  assert.equal(written.body.paragraphs[0].paragraphStyle.beforeAutoSpacing, 0)
  assert.equal(documentToggleParagraphSpacingPatch(model(decoded.content.blocks), first, 'before').spaceBefore, 27)
  const reopened = decodeDocumentBody(written.body, written, options)
  assert.equal(reopened.content.blocks[0].style.beforeAutoSpacing, false)
  applyNamedParagraphStyle(first, 'heading1')
  assert.equal(documentParagraphStyleIdentity(first), 'named:heading1')
  assert.equal(encodeDocumentBody(decoded.content).body.paragraphs[0].styleId, undefined)
  const native = paragraph('native'); delete native.metadata.styleId
  native.metadata.officeParagraphSpacingSource = { version: 1, styleId: 'CustomBody', inherited: { spaceBeforePx: 37, spaceAfterPx: 0 } }
  assert.equal(documentParagraphStyleIdentity(native), 'style:CustomBody')
  assert.equal(documentToggleParagraphSpacingPatch(model([native]), native, 'before').spaceBefore, 37)
  const nativePublic = encodeDocumentBody({ blocks: [native], runs: [], paragraphs: [] })
  const nativeReopened = decodeDocumentBody(nativePublic.body, nativePublic).content.blocks[0]
  assert.equal(documentToggleParagraphSpacingPatch(model([nativeReopened]), nativeReopened, 'before').spaceBefore, 37)
})

test('paragraph commands disable automatic mode for explicit distances, expose mixed state and honor complete paragraph locks', () => {
  const first = paragraph('a', { beforeAutoSpacing: true }), last = paragraph('b', { beforeAutoSpacing: false }), value = model([first, last])
  assert.ok(documentToolbarState(value, selection(first, last)).mixedParagraph.includes('beforeAutoSpacing'))
  executeDocumentCommand(value, selection(first, last, 0), { id: 'doc.command.format-paragraph', patch: { spaceBefore: 8 } })
  assert.equal(first.style.beforeAutoSpacing, false); assert.equal(last.style.spaceBefore, 0)
  createDocumentContentControl(value, { type: 'text', blockId: last.id, startOffset: 0, endOffset: 1, lock: 'contentLocked' })
  const before = structuredClone(value)
  assert.throws(() => executeDocumentCommand(value, selection(first, last), { id: 'doc.command.format-paragraph', patch: { contextualSpacing: true } }), /locked/)
  assert.deepEqual(value, before)
  for (const key of ['contextualSpacing', 'beforeAutoSpacing', 'afterAutoSpacing']) {
    assert.throws(() => validateDocumentParagraphStylePatch({ [key]: 1 }))
    assert.throws(() => documentDefaultStyle({ defaultStyle: { ...value.defaultStyle, paragraph: { ...first.style, [key]: 'true' } } }))
  }
})

test('real Studio formatting shares one history entry and survives saved reopening', () => {
  const value = model([paragraph('a'), paragraph('b')]), studio = new OfficeStudio({ document: value }); onTestFinished(() => studio.dispose())
  studio.activateDocument(value.id); const document = new FDocument(studio, value.id), before = document.getModel().blocks
  const range = selection(before[0], before[1]), patch = { contextualSpacing: true, beforeAutoSpacing: true, afterAutoSpacing: true }
  assert.equal(document.executeCommand({ id: 'doc.command.format-paragraph', patch }, range).changed, true)
  const after = document.getModel().blocks
  assert.equal(document.undo(), true); assert.deepEqual(document.getModel().blocks, before)
  assert.equal(document.redo(), true); assert.deepEqual(document.getModel().blocks, after)
  const reopened = new OfficeStudio({ document: document.save() }); onTestFinished(() => reopened.dispose())
  const current = new FDocument(reopened, value.id)
  assert.deepEqual(current.getBody().paragraphs, document.getBody().paragraphs)
  assert.equal(current.getBody().dataStream, document.getBody().dataStream)
  assert.deepEqual(current.getModel().blocks.map(block => block.id), after.map(block => block.id))
  after.forEach((block, index) => {
    const restored = current.getModel().blocks[index]
    for (const [key, value] of Object.entries(block.style)) assert.deepEqual(restored.style[key], value)
    assert.equal(documentParagraphStyleIdentity(restored), documentParagraphStyleIdentity(block))
    for (const [key, value] of Object.entries(block.metadata)) assert.deepEqual(restored.metadata[key], value)
  })
})

test('native Duke DTO flags and resolved custom-style baseline reach the live model without losing explicit false', () => {
  const source = { schemaVersion: 1, parserVersion: 'draft', format: 'docx', fileName: 'spacing.docx', size: 1, model: 'document',
    payload: { modelType: 'document', data: { documentId: 'native-spacing', blocks: [
      { id: 'native', type: 'paragraph', content: 'Native', details: { kind: 'paragraph', inlines: [{ type: 'text', text: 'Native' }],
        style: { contextualSpacing: false, spacing: { beforePt: 7.5, afterPt: 12, beforeAutoSpacing: true, afterAutoSpacing: false } },
        officeParagraphSpacingSource: { version: 1, styleId: 'CustomBody', inherited: {
          spaceBeforePx: 32, spaceAfterPx: 18, beforeAutoSpacing: false, afterAutoSpacing: true, contextualSpacing: true,
        } },
      } },
    ] } }, diagnostics: { warnings: [], errors: [], capabilities: [] } }
  const before = structuredClone(source), value = normalizeParsedDocument(source), block = value.blocks[0]
  assert.deepEqual([block.style.spaceBefore, block.style.spaceAfter], [10, 16])
  assert.deepEqual([block.style.beforeAutoSpacing, block.style.afterAutoSpacing, block.style.contextualSpacing], [true, false, false])
  assert.deepEqual(block.metadata.officeParagraphSpacingSource, source.payload.data.blocks[0].details.officeParagraphSpacingSource)
  assert.equal(documentParagraphStyleIdentity(block), 'style:CustomBody')
  assert.deepEqual(source, before)
  for (const field of ['beforeAutoSpacing', 'afterAutoSpacing', 'contextualSpacing']) {
    const invalid = structuredClone(source), details = invalid.payload.data.blocks[0].details
    ;(field === 'contextualSpacing' ? details.style : details.style.spacing)[field] = 1
    assert.throws(() => normalizeParsedDocument(invalid), /布尔/)
    const badBaseline = structuredClone(source)
    badBaseline.payload.data.blocks[0].details.officeParagraphSpacingSource.inherited[field] = 'false'
    assert.throws(() => normalizeParsedDocument(badBaseline))
  }
  for (const invalidBaseline of [{ version: 2, inherited: { spaceBeforePx: 1, spaceAfterPx: 2 } },
    { version: 1, inherited: { spaceBeforePx: -1, spaceAfterPx: 2 } }, { version: 1, inherited: {} }]) {
    const invalid = structuredClone(source)
    invalid.payload.data.blocks[0].details.officeParagraphSpacingSource = invalidBaseline
    assert.throws(() => normalizeParsedDocument(invalid))
  }
})
