import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { collapsedSelection, createParagraph, createTable, runText } from '../src/features/document/model/document-model.ts'
import { documentTextFields, documentTextFieldRanges, setDocumentTextFields } from '../src/features/document/model/document-text-fields.ts'
import { numberingDefinitionFromParts } from '../src/features/document/model/document-numbering.ts'
import { hydrateDocumentTocsFromNativeFields } from '../src/features/document/toc/document-native-toc.ts'
import { applyDocumentTocMutation, buildDocumentTocBlocks, buildDocumentTocInstruction, DEFAULT_DOCUMENT_TOC_OPTIONS,
  documentTocHeadingTarget, documentTocIdForSelection, documentTocOptionsAtBlock } from '../src/features/document/toc/document-toc.ts'
import { documentTocActionState, prepareDocumentTocAction } from '../src/features/document/toc/document-toc-command.ts'

// Native range/model contracts; separate browser fixtures exercise real DOCX workflows.
function nativeFixture(instruction = 'TOC \\o "1-3" \\h \\z \\u') {
  const model = createBlankDocument(); model.id = 'native-toc-document'
  const one = createParagraph('Alpha'), two = createParagraph('Beta')
  one.id = 'one'; one.type = 'heading'; one.level = 1
  two.id = 'two'; two.type = 'heading'; two.level = 2
  one.metadata.source = { details: { bookmarks: [{ name: '_TocAlpha', childIndex: 0 }] } }
  two.metadata.source = { details: { bookmarks: [{ name: '_TocBeta', childIndex: 0 }] } }
  const first = createParagraph('Alpha\t9'), second = createParagraph('Beta\t99')
  first.id = 'native-row-one'; second.id = 'native-row-two'
  for (const [index, block] of [first, second].entries()) block.metadata.source = { details: { styleId: 'TOC' + (index + 1),
    style: { tabStops: [{ alignment: 'right', leader: 'hyphen', positionTwips: 7200 }] } } }
  setDocumentTextFields(first, [
    { id: 'native-toc', field: 'TOC', instruction, cachedResult: 'Alpha\t9\nBeta\t99', startOffset: 0, endBlockId: second.id, endOffset: 7, containsNestedFields: true,
      metadata: { source: { format: 'docx', parentFieldId: null, instructionXml: '<w:r><w:instrText>TOC</w:instrText></w:r>' } } },
    { id: 'page-one', field: 'PAGEREF', instruction: 'PAGEREF "_TocAlpha" \\h', cachedResult: '9', startOffset: 6, endOffset: 7,
      metadata: { source: { parentFieldId: 'native-toc' } } },
  ])
  setDocumentTextFields(second, [{ id: 'page-two', field: 'PAGEREF', instruction: 'PAGEREF _TocBeta \\h', cachedResult: '99', startOffset: 5, endOffset: 7,
    metadata: { source: { parentFieldId: 'native-toc' } } }])
  model.blocks = [first, second, one, two]; model.modified = false
  return { model, first, second, one, two, selection: collapsedSelection({ blockId: first.id, offset: 6 }),
    context: { documentId: model.id, userId: 'local-user' } }
}

function withoutContext(model) {
  const copy = structuredClone(model)
  for (const block of copy.blocks) delete block.metadata.documentToc
  return copy
}

for (const preserve of [false, true]) test(`native numbered TOC hydration and full update ${preserve ? 'preserve' : 'normalize'} title tabs without changing the original instruction`, () => {
  const instruction = 'TOC \\o "1-3" \\h \\z \\u' + (preserve ? ' \\w' : '')
  const { model, first, second, one, selection, context } = nativeFixture(instruction)
  one.runs[0].text = 'Alpha\tsection'
  one.metadata.numberingDefinition = numberingDefinitionFromParts({ abstractNumId: 7,
    levels: [{ ilvl: 0, start: 3, format: 'decimal', text: '%1.', suffix: 'tab' }] }, { numId: 9, abstractNumId: 7 })
  one.metadata.numberingListId = 'native-numbering'
  first.runs[0].text = '3.\tAlpha\tsection\t9'
  setDocumentTextFields(first, documentTextFields(first).map(field => field.field === 'PAGEREF'
    ? { ...field, startOffset: 17, endOffset: 18 }
    : { ...field, cachedResult: `${runText(first.runs)}\n${runText(second.runs)}` }))
  const before = structuredClone(model), report = hydrateDocumentTocsFromNativeFields(model)
  assert.equal(report.recognized[0].fullUpdateUnavailableReason, undefined)
  assert.equal(documentTocOptionsAtBlock(first).preserveTabs === true, preserve)
  assert.equal(first.metadata.documentToc.numberingText, '3.')
  assert.deepEqual(withoutContext(model), before)
  const plan = prepareDocumentTocAction(model, selection, 'native-toc', 'all', { one: 12, two: 15 }, context, 0)
  applyDocumentTocMutation(model, plan)
  const entry = model.blocks.find(block => block.id === first.id)
  assert.equal(runText(entry.runs), `3.\tAlpha${preserve ? '\t' : ' '}section\t12`)
  assert.equal(documentTextFields(entry).find(field => field.field === 'TOC').instruction, instruction)
  assert.equal(documentTextFields(entry).find(field => field.field === 'PAGEREF').cachedResult, '12')
  assert.equal(entry.metadata.documentToc.numberingTabContext.resetEntryParagraphFormatting, true)
  assert.equal(entry.metadata.numberingDefinition, undefined)
})

test('native PAGEREF bookmark aliases resolve headings inside tables and structured body containers', () => {
  const { model, first, second, one, two, selection, context } = nativeFixture()
  const table = createTable(1, 1); table.rows[0].cells[0].blocks = [one]
  model.blocks = [first, second, { ...createParagraph(), id: 'heading-table', type: 'table', runs: [], metadata: { table } },
    { ...createParagraph(), id: 'heading-quote', type: 'quote', runs: [], children: [two] }]
  const source = structuredClone(model), report = hydrateDocumentTocsFromNativeFields(model)
  assert.equal(report.recognized.length, 1); assert.deepEqual(withoutContext(model), source)
  assert.equal(documentTocHeadingTarget(model, first), one.id); assert.equal(documentTocHeadingTarget(model, second), two.id)
  const plan = prepareDocumentTocAction(model, selection, 'native-toc', 'all', { one: 6, two: 8 }, context, 0)
  applyDocumentTocMutation(model, plan)
  assert.deepEqual([runText(first.runs), runText(second.runs)], ['Alpha\t6', 'Beta\t8'])
  assert.deepEqual(documentTextFieldRanges(model).map(range => range.field.id), ['native-toc', 'page-one', 'page-two'])
})

test('native TOC hydration derives stable context and bookmark navigation without editing text, fields or source', () => {
  const { model, first, second, selection } = nativeFixture(), source = structuredClone(model)
  const report = hydrateDocumentTocsFromNativeFields(model)
  assert.deepEqual(report, { recognized: [{ fieldId: 'native-toc', tocId: 'native-toc', blockIds: [first.id, second.id] }], retained: [], unmapped: [] })
  assert.deepEqual(withoutContext(model), source)
  assert.equal(model.modified, false)
  assert.equal(documentTocIdForSelection(model, selection), 'native-toc')
  assert.equal(documentTocHeadingTarget(model, first), 'one'); assert.equal(documentTocHeadingTarget(model, second), 'two')
  assert.deepEqual(documentTocOptionsAtBlock(first), { ...DEFAULT_DOCUMENT_TOC_OPTIONS, tabLeader: 'dashes' })
  const metadata = first.metadata, fields = documentTextFields(first)
  assert.deepEqual(hydrateDocumentTocsFromNativeFields(model), report)
  assert.equal(first.metadata, metadata); assert.equal(documentTextFields(first), fields)
})

test('native page-only and full updates keep original field IDs and use current heading IDs for layout pages', () => {
  const { model, first, second, one, selection, context } = nativeFixture()
  hydrateDocumentTocsFromNativeFields(model)
  const source = structuredClone(model), page = prepareDocumentTocAction(model, selection, 'native-toc', 'pageNumbersOnly', { one: 2, two: 3 }, context, 0)
  assert.deepEqual(model, source)
  applyDocumentTocMutation(model, page)
  assert.equal(runText(first.runs), 'Alpha\t2'); assert.equal(runText(second.runs), 'Beta\t3')
  assert.deepEqual(documentTextFieldRanges(model).map(range => range.field.id), ['native-toc', 'page-one', 'page-two'])
  assert.equal(documentTextFields(first)[0].cachedResult, 'Alpha\t2\nBeta\t3')
  one.runs[0].text = 'Revised Alpha'
  const full = prepareDocumentTocAction(model, page.selection, 'native-toc', 'all', { one: 4, two: 5 }, context, 0)
  applyDocumentTocMutation(model, full)
  assert.equal(runText(first.runs), 'Revised Alpha\t4'); assert.equal(runText(second.runs), 'Beta\t5')
  assert.deepEqual(documentTextFieldRanges(model).map(range => range.field.id), ['native-toc', 'page-one', 'page-two'])
  assert.equal(documentTextFields(first)[0].instruction, source.blocks[0].metadata.documentTextFields.fields[0].instruction)
})

test('native full regeneration selects canonical TOC styles and replaces only the current cache formatting', () => {
  const { model, first, second, selection, context } = nativeFixture()
  first.metadata.source.details.styleId = 'Normal'
  second.metadata.source.details.styleId = 'Normal'
  first.style = { ...first.style, indentStart: 122, lineHeight: 3, spaceBefore: 40, spaceAfter: 50 }
  first.runs[0].italic = true; first.runs[0].bold = true; first.runs[0].fontFamily = 'OldCacheFont'
  model.metadata = { source: { paragraphStyles: [
    { id: 'AlternativeToc1', name: 'TOC 1', indent: { leftTwips: 1500 } },
    { id: 'TOC1', name: 'toc 1', basedOnId: 'BaseDirectory', indent: { leftTwips: 480, rightTwips: 120 },
      spacing: { beforeTwips: 30, afterTwips: 60, lineTwips: 240, lineRule: 'auto' },
      tabStops: [{ alignment: 'right', positionTwips: 6000, leader: 'dot' }],
      runStyle: { fontFamilyAscii: 'Georgia', fontSizePt: 13, color: '#123456', bold: false, italic: false } },
    { id: 'NativeTocTwo', name: 'TOC 2', indent: { leftTwips: 960 },
      spacing: { afterTwips: 0, lineTwips: 300, lineRule: 'exact' }, keepNext: false,
      runStyle: { fontFamilyAscii: 'Arial', fontSizePt: 10 } },
  ] } }
  hydrateDocumentTocsFromNativeFields(model)
  const before = structuredClone(model)
  const page = prepareDocumentTocAction(model, selection, 'native-toc', 'pageNumbersOnly', { one: 2, two: 3 }, context, 0)
  assert.deepEqual(page.model.blocks[0].style, before.blocks[0].style)
  assert.equal(page.model.blocks[0].runs[0].fontFamily, 'OldCacheFont')
  const plan = prepareDocumentTocAction(model, selection, 'native-toc', 'all', { one: 4, two: 5 }, context, 0)
  assert.deepEqual(model, before)
  applyDocumentTocMutation(model, plan)
  assert.equal(first.metadata.documentToc.numberingTabContext.paragraphStyleId, 'TOC1')
  assert.equal(second.metadata.documentToc.numberingTabContext.paragraphStyleId, 'NativeTocTwo')
  assert.deepEqual([first.style.indentStart, first.style.indentEnd, first.style.lineHeight, first.style.spaceBefore, first.style.spaceAfter], [32, 8, 1, 2, 4])
  assert.deepEqual([second.style.indentStart, second.style.spacingRule, second.style.lineHeight, second.style.spaceAfter, second.style.keepNext], [64, 'exact', 20, 0, false])
  assert.ok(first.runs.every(run => run.fontFamily === 'Georgia' && run.fontSize === 13 && !run.bold && !run.italic))
  assert.deepEqual(first.metadata.source.details.style.tabStops, [{ alignment: 'right', positionTwips: 6000, leader: 'dot' }])
  assert.deepEqual(documentTextFieldRanges(model).map(range => range.field.id), ['native-toc', 'page-one', 'page-two'])
})

test('a missing native TOC named style uses the fixed two-character fromTemplate indent', () => {
  const { model, second, selection, context } = nativeFixture()
  hydrateDocumentTocsFromNativeFields(model)
  applyDocumentTocMutation(model, prepareDocumentTocAction(model, selection, 'native-toc', 'all', { one: 4, two: 5 }, context, 0))
  assert.equal(second.metadata.documentToc.numberingTabContext.paragraphStyleId, 'TOC2')
  assert.ok(Math.abs(second.style.indentStart - model.defaultStyle.text.fontSize * 8 / 3) < 1e-6)
  assert.equal(second.metadata.documentToc.numberingTabContext.resolvedParagraphFormatting, true)
})

test('native outline ranges starting above one rebuild only the specified heading levels', () => {
  const { model, first, second, one, two, selection, context } = nativeFixture('TOC \\o "2-4" \\h \\z \\u')
  one.level = 2; two.level = 4
  const omitted = createParagraph('Top-level title'); omitted.id = 'omitted'; omitted.type = 'heading'; omitted.level = 1; model.blocks.push(omitted)
  hydrateDocumentTocsFromNativeFields(model)
  assert.deepEqual(documentTocOptionsAtBlock(first), { ...DEFAULT_DOCUMENT_TOC_OPTIONS, levels: 4, minimumLevel: 2, tabLeader: 'dashes' })
  assert.equal(buildDocumentTocInstruction({ ...DEFAULT_DOCUMENT_TOC_OPTIONS, levels: 4, minimumLevel: 2 }), 'TOC \\o "2-4" \\h \\z \\u')
  applyDocumentTocMutation(model, prepareDocumentTocAction(model, selection, 'native-toc', 'all', { one: 2, two: 3 }, context, 0))
  assert.deepEqual(model.blocks.filter(block => block.metadata.documentToc).map(block => block.metadata.documentToc.headingId), ['one', 'two'])
  assert.equal(first.id, 'native-row-one'); assert.equal(second.id, 'native-row-two')
})

test('full update maps controls through longer headings and shorter numeric results from sequential source text', () => {
  const { model, first, second, one, selection, context } = nativeFixture()
  hydrateDocumentTocsFromNativeFields(model)
  one.runs[0].text = 'Revised heading'
  model.contentControls = [
    { id: 'first-page-control', type: 'richText', blockId: first.id, startOffset: 6, endOffset: 7 },
    { id: 'second-page-control', type: 'richText', blockId: second.id, startOffset: 5, endOffset: 7 },
  ]
  const before = structuredClone(model)
  const plan = prepareDocumentTocAction(model, selection, 'native-toc', 'all', { one: 1, two: 2 }, context, 0)
  assert.deepEqual(model, before)
  applyDocumentTocMutation(model, plan)
  assert.deepEqual([runText(first.runs), runText(second.runs)], ['Revised heading\t1', 'Beta\t2'])
  assert.deepEqual(model.contentControls.map(control => [control.startOffset, control.endOffset]), [[16, 17], [5, 6]])
})

test('native custom style names rebuild the actual mapped source and preserve native page-only/deletion commands', () => {
  const { model, first, one, selection, context } = nativeFixture('TOC \\t "Custom,1" \\h')
  one.metadata.source.details.sourceFormat = { paragraphStyleId: 'CustomStyleId', paragraphStyleName: 'Custom' }
  const report = hydrateDocumentTocsFromNativeFields(model), source = structuredClone(model)
  assert.equal(report.recognized[0].fullUpdateUnavailableReason, undefined)
  assert.equal(documentTocActionState(model, selection, 'native-toc', 'pageNumbersOnly', { one: 2, two: 3 }, context).available, true)
  assert.equal(documentTocActionState(model, selection, 'native-toc', 'all', { one: 2 }, context).available, true)
  assert.deepEqual(model, source)
  const plan = prepareDocumentTocAction(model, selection, 'native-toc', 'all', { one: 2 }, context, 0)
  applyDocumentTocMutation(model, plan)
  assert.deepEqual(model.blocks.filter(block => block.metadata.documentToc).map(block => runText(block.runs)), ['Alpha\t2'])
  assert.equal(documentTocActionState(model, selection, 'native-toc', 'delete', {}, context).available, true)
  applyDocumentTocMutation(model, prepareDocumentTocAction(model, selection, 'native-toc', 'delete', {}, context, 0))
  assert.deepEqual(model.blocks.map(block => block.id), ['one', 'two']); assert.equal(documentTextFieldRanges(model).length, 0)
  assert.equal(first.metadata.documentTextFields.fields[0].instruction, source.blocks[0].metadata.documentTextFields.fields[0].instruction)
})

test('native TOC hydration and updates preserve an authored page break between result paragraphs', () => {
  const { model, first, second, selection, context } = nativeFixture()
  const pageBreak = { ...createParagraph(), id: 'break', type: 'pageBreak', runs: [] }
  model.blocks.splice(1, 0, pageBreak)
  const source = structuredClone(model), report = hydrateDocumentTocsFromNativeFields(model)
  assert.equal(report.recognized.length, 1); assert.equal(report.unmapped.length, 0)
  assert.deepEqual(report.recognized[0].blockIds, [first.id, second.id])
  assert.deepEqual(withoutContext(model), source)
  applyDocumentTocMutation(model, prepareDocumentTocAction(model, selection, 'native-toc', 'all', { one: 3, two: 4 }, context, 0))
  assert.equal(model.blocks[1], pageBreak)
  assert.deepEqual([runText(first.runs), runText(second.runs)], ['Alpha\t3', 'Beta\t4'])
})

test.each(['all', 'delete'])('a native TOC sharing author paragraphs preserves outside text during %s', action => {
  const { model, first, second, selection, context } = nativeFixture()
  first.runs[0].text = 'Before Alpha\t9'; second.runs[0].text = 'Beta\t99 After'
  const outer = documentTextFields(first)[0], page = documentTextFields(first)[1]
  outer.startOffset = 7; outer.endOffset = 7; page.startOffset += 7; page.endOffset += 7
  const report = hydrateDocumentTocsFromNativeFields(model)
  assert.equal(report.recognized.length, 1)
  const before = structuredClone(model), plan = prepareDocumentTocAction(model, selection, 'native-toc', action, { one: 2, two: 3 }, context, 0)
  assert.deepEqual(model, before)
  applyDocumentTocMutation(model, plan)
  const text = model.blocks.map(block => runText(block.runs))
  assert.equal(text[0], 'Before ')
  assert.ok(text.includes(' After'))
  if (action === 'all') { assert.ok(text.includes('Alpha\t2')); assert.ok(text.includes('Beta\t3')) }
  else assert.equal(model.blocks.some(block => block.metadata.documentToc), false)
})

test('native level exclusions and literal separators rebuild their actual row text and fields', () => {
  const { model, first, second, selection, context } = nativeFixture('TOC \\o "1-3" \\n "1-1" \\p " → " \\h')
  const report = hydrateDocumentTocsFromNativeFields(model)
  assert.equal(report.recognized[0].fullUpdateUnavailableReason, undefined)
  const options = documentTocOptionsAtBlock(first)
  assert.deepEqual(options.hiddenPageNumberLevels, [1]); assert.equal(options.pageNumberSeparator, ' → ')
  const plan = prepareDocumentTocAction(model, selection, 'native-toc', 'all', { two: 12 }, context, 0)
  applyDocumentTocMutation(model, plan)
  assert.equal(runText(first.runs), 'Alpha'); assert.equal(runText(second.runs), 'Beta → 12')
  assert.equal(documentTextFields(first).some(field => field.field === 'PAGEREF'), false)
  assert.equal(documentTextFields(second).find(field => field.field === 'PAGEREF').cachedResult, '12')
})

test('each native PAGEREF in one row updates its own heading target from right to left', () => {
  const { model, first, selection, context } = nativeFixture()
  first.runs[0].text = 'Alpha\t9,99'
  const fields = documentTextFields(first)
  fields.push({ id: 'page-extra', field: 'PAGEREF', instruction: 'PAGEREF _TocBeta \\h', cachedResult: '99', startOffset: 8, endOffset: 10,
    metadata: { source: { parentFieldId: 'native-toc' } } })
  const report = hydrateDocumentTocsFromNativeFields(model)
  assert.equal(report.recognized[0].pageUpdateUnavailableReason, undefined)
  applyDocumentTocMutation(model, prepareDocumentTocAction(model, selection, 'native-toc', 'pageNumbersOnly', { one: 123, two: 4 }, context, 0))
  assert.equal(runText(first.runs), 'Alpha\t123,4')
  const current = documentTextFields(first)
  assert.equal(current.find(field => field.id === 'page-extra').startOffset, 10)
  assert.equal(current.find(field => field.id === 'page-extra').cachedResult, '4')
})

test('matching display text cannot replace a missing, duplicate or non-start bookmark target', () => {
  for (const form of ['missing', 'duplicate', 'insideHeading']) {
    const { model, first, one, two, selection, context } = nativeFixture()
    if (form === 'missing') one.metadata.source.details.bookmarks = []
    else if (form === 'duplicate') two.metadata.source.details.bookmarks.push({ name: '_TocAlpha', childIndex: 0 })
    else one.metadata.source.details.bookmarks[0].childIndex = 1
    const source = structuredClone(model), report = hydrateDocumentTocsFromNativeFields(model)
    assert.equal(first.metadata.documentToc.headingId, undefined); assert.equal(documentTocHeadingTarget(model, first), undefined)
    assert.ok(report.recognized[0].pageUpdateUnavailableReason)
    assert.equal(documentTocActionState(model, selection, 'native-toc', 'pageNumbersOnly', { one: 2, two: 3 }, context).available, false)
    assert.equal(documentTocActionState(model, selection, 'native-toc', 'all', { one: 2, two: 3 }, context).available, false)
    assert.equal(documentTocActionState(model, selection, 'native-toc', 'delete', {}, context).available, true)
    assert.deepEqual(withoutContext(model), source)
  }
})

test('native page-only updates skip an unresolvable locked page reference and retain that field result', () => {
  const { model, first, second, selection, context } = nativeFixture()
  const page = documentTextFields(second)[0]; page.locked = true; page.instruction = 'PAGEREF missing \\p'
  const report = hydrateDocumentTocsFromNativeFields(model)
  assert.equal(report.recognized[0].pageUpdateUnavailableReason, undefined)
  const locked = structuredClone(page), plan = prepareDocumentTocAction(model, selection, 'native-toc', 'pageNumbersOnly', { one: 2 }, context, 0)
  applyDocumentTocMutation(model, plan)
  assert.equal(runText(first.runs), 'Alpha\t2'); assert.equal(runText(second.runs), 'Beta\t99')
  assert.deepEqual(documentTextFields(second)[0], locked)
  assert.equal(documentTocActionState(model, plan.selection, 'native-toc', 'all', { one: 2, two: 3 }, context).available, false)
  assert.equal(documentTocActionState(model, plan.selection, 'native-toc', 'delete', {}, context).available, false)
})

test('changed native instruction invalidates derived update options until the hook reparses current source', () => {
  const { model, first, selection, context } = nativeFixture()
  hydrateDocumentTocsFromNativeFields(model)
  documentTextFields(first)[0].instruction = 'TOC \\o "1-2" \\h'
  const source = structuredClone(model)
  for (const action of ['all', 'pageNumbersOnly']) {
    const state = documentTocActionState(model, selection, 'native-toc', action, { one: 2, two: 3 }, context)
    assert.equal(state.available, false); assert.match(state.reason, /指令已改变/)
  }
  assert.deepEqual(model, source)
  assert.equal(documentTocActionState(model, selection, 'native-toc', 'delete', {}, context).available, true)
  hydrateDocumentTocsFromNativeFields(model)
  assert.equal(documentTocOptionsAtBlock(first).levels, 2)
  assert.equal(documentTocActionState(model, selection, 'native-toc', 'all', { one: 2, two: 3 }, context).available, true)
})

test('instruction-only TOCs and invalid field boundaries do not publish derived context', () => {
  const instructionOnly = nativeFixture()
  documentTextFields(instructionOnly.first)[0].metadata.source.nestedInInstruction = true
  const source = structuredClone(instructionOnly.model), report = hydrateDocumentTocsFromNativeFields(instructionOnly.model)
  assert.equal(report.recognized.length, 0); assert.match(report.unmapped[0].reason, /字段指令中/)
  assert.deepEqual(instructionOnly.model, source)
  const invalid = nativeFixture(); invalid.first.runs[0].text = '😀Alpha\t9'
  documentTextFields(invalid.first)[1].startOffset = 1
  const malformed = structuredClone(invalid.model)
  assert.throws(() => hydrateDocumentTocsFromNativeFields(invalid.model), /UTF-16/)
  assert.deepEqual(invalid.model, malformed)
})

test('native relative nested-field provenance remains preserved and blocks update while whole-range deletion stays available', () => {
  const { model, first, selection, context } = nativeFixture()
  const outer = documentTextFields(first)[0]
  outer.metadata.source.nestedFields = [{ field: 'PAGEREF', offset: 6, cachedResult: '9' }]
  const source = structuredClone(model)
  hydrateDocumentTocsFromNativeFields(model)
  for (const action of ['all', 'pageNumbersOnly']) {
    const state = documentTocActionState(model, selection, 'native-toc', action, { one: 2, two: 3 }, context)
    assert.equal(state.available, false); assert.match(state.reason, /嵌套字段/)
  }
  assert.equal(documentTocActionState(model, selection, 'native-toc', 'delete', {}, context).available, true)
  assert.deepEqual(withoutContext(model), source)
})

test.each(['all', 'pageNumbersOnly'])('complete native cache-relative PAGEREFs become ordinary field ranges during %s', action => {
  for (const keepExplicitChildren of [false, true]) {
    const { model, first, second, selection, context } = nativeFixture()
    const outer = documentTextFields(first)[0], pages = [documentTextFields(first)[1], documentTextFields(second)[0]]
    const nested = [{ field: 'PAGEREF', instruction: pages[0].instruction, startOffset: 6, endOffset: 7, locked: false, containsNestedFields: false },
      { field: 'PAGEREF', instruction: pages[1].instruction, startOffset: 13, endOffset: 15, locked: false, containsNestedFields: false }]
    outer.metadata.source.nestedFields = structuredClone(nested)
    if (!keepExplicitChildren) { setDocumentTextFields(first, [outer]); setDocumentTextFields(second, []) }
    hydrateDocumentTocsFromNativeFields(model)
    const before = structuredClone(model), plan = prepareDocumentTocAction(model, selection, 'native-toc', action, { one: 2, two: 3 }, context, 0)
    assert.deepEqual(model, before)
    applyDocumentTocMutation(model, plan)
    assert.deepEqual([runText(first.runs), runText(second.runs)], ['Alpha\t2', 'Beta\t3'])
    const ranges = documentTextFieldRanges(model), result = ranges.find(range => range.field.id === 'native-toc').field
    assert.equal(result.metadata.source.nestedFields, undefined)
    assert.deepEqual(result.metadata.officeTocNativeNestedFields.nestedFields, nested)
    assert.equal(result.metadata.officeTocNativeNestedFields.cachedResult, 'Alpha\t9\nBeta\t99')
    assert.equal(ranges.filter(range => range.field.field === 'PAGEREF').length, 2)
    if (keepExplicitChildren) assert.deepEqual(ranges.map(range => range.field.id), ['native-toc', 'page-one', 'page-two'])
    assert.ok(ranges.filter(range => range.field.field === 'PAGEREF').every(range => range.field.metadata.source.parentFieldId === 'native-toc'))
  }
})

test('a cache-relative graph conversion with unchanged page text retains controls and comments', () => {
  const { model, first, selection, context } = nativeFixture()
  documentTextFields(first)[0].metadata.source.nestedFields = [
    { field: 'PAGEREF', instruction: documentTextFields(first)[1].instruction, startOffset: 6, endOffset: 7, locked: false, containsNestedFields: false },
  ]
  model.contentControls = [{ id: 'page-control', type: 'richText', blockId: first.id, startOffset: 6, endOffset: 7 }]
  model.comments = { page: { id: 'page', messages: [], anchor: [{ blockId: first.id, startOffset: 6, endOffset: 7, text: '9' }], referenceText: '9' } }
  hydrateDocumentTocsFromNativeFields(model)
  const controls = structuredClone(model.contentControls), comments = structuredClone(model.comments)
  const plan = prepareDocumentTocAction(model, selection, 'native-toc', 'pageNumbersOnly', { one: 9, two: 99 }, context, 0)
  assert.equal(plan.changed, true)
  applyDocumentTocMutation(model, plan)
  assert.deepEqual(model.contentControls, controls); assert.deepEqual(model.comments, comments)
})

test('native hydration retains existing app-created TOC metadata and does not manufacture hyperlink behavior', () => {
  const { model, first, selection } = nativeFixture('TOC \\o "1-3"')
  hydrateDocumentTocsFromNativeFields(model)
  assert.equal(documentTocIdForSelection(model, selection), 'native-toc'); assert.equal(documentTocHeadingTarget(model, first), undefined)
  const generated = buildDocumentTocBlocks(model, { ...DEFAULT_DOCUMENT_TOC_OPTIONS, format: 'modern' }, { one: 2, two: 3 }, 'app-toc', [], 'Contents')
  model.blocks = [...generated, ...model.blocks.filter(block => block.type === 'heading')]
  const source = structuredClone(model), report = hydrateDocumentTocsFromNativeFields(model)
  assert.equal(report.recognized.length, 0); assert.equal(report.retained.length, 1); assert.equal(report.retained[0].tocId, 'app-toc')
  assert.deepEqual(model, source)
})

function nestedPageFixture() {
  const fixture = nativeFixture(), { first } = fixture
  const [outer, page] = documentTextFields(first)
  page.metadata.source.parentFieldId = 'visible-if'
  setDocumentTextFields(first, [outer,
    { id: 'visible-if', field: 'IF', instruction: 'IF 1 = 1 "Alpha" ""', cachedResult: 'Alpha\t9', startOffset: 0, endOffset: 7,
      containsNestedFields: true, metadata: { source: { parentFieldId: outer.id } } },
    page,
    { id: 'instruction-page', field: 'PAGEREF', instruction: 'PAGEREF Missing \\# "0.00"', cachedResult: '', startOffset: 0, endOffset: 0,
      locked: true, metadata: { source: { parentFieldId: 'visible-if', nestedInInstruction: true } } },
  ])
  return fixture
}

test('an instruction-only PAGEREF cannot become a page result, source bookmark or number-picture ACL dependency', () => {
  const { model, first, second, selection, context } = nestedPageFixture()
  model.permissionRules = [{ id: 'hidden-source-denied', scope: 'entity', targetId: 'instruction-page', action: 'view', effect: 'deny', userIds: [] }]
  const report = hydrateDocumentTocsFromNativeFields(model)
  assert.equal(report.recognized[0].pageUpdateUnavailableReason, undefined)
  assert.equal(documentTocHeadingTarget(model, first), 'one')
  const before = structuredClone(documentTextFields(first).find(field => field.id === 'instruction-page'))
  const plan = prepareDocumentTocAction(model, selection, 'native-toc', 'pageNumbersOnly', { one: 12, two: 3 }, context, 0)
  applyDocumentTocMutation(model, plan)
  assert.deepEqual([runText(first.runs), runText(second.runs)], ['Alpha\t12', 'Beta\t3'])
  assert.deepEqual(documentTextFields(first).find(field => field.id === 'instruction-page'), before)
  assert.equal(documentTextFields(first).find(field => field.id === 'visible-if').cachedResult, 'Alpha\t12')
  assert.equal(documentTextFields(first).find(field => field.id === 'page-one').metadata.source.parentFieldId, 'visible-if')
})

test('nested visible PAGEREF edits keep title and page comment anchors separate and retain the outer current cache', () => {
  const { model, first, second, selection, context } = nestedPageFixture()
  model.comments = {
    title: { id: 'title', messages: [], anchor: [{ blockId: first.id, startOffset: 0, endOffset: 5, text: 'Alpha' }], referenceText: 'Alpha' },
    page: { id: 'page', messages: [], anchor: [{ blockId: first.id, startOffset: 6, endOffset: 7, text: '9' }], referenceText: '9' },
    secondPage: { id: 'secondPage', messages: [], anchor: [{ blockId: second.id, startOffset: 5, endOffset: 7, text: '99' }], referenceText: '99' },
  }
  model.contentControls = [{ id: 'page-control', type: 'richText', blockId: first.id, startOffset: 6, endOffset: 7 }]
  hydrateDocumentTocsFromNativeFields(model)
  const original = structuredClone(model), plan = prepareDocumentTocAction(model, selection, 'native-toc', 'pageNumbersOnly', { one: 123, two: 4 }, context, 0)
  assert.deepEqual(model, original)
  applyDocumentTocMutation(model, plan)
  assert.deepEqual([runText(first.runs), runText(second.runs)], ['Alpha\t123', 'Beta\t4'])
  assert.deepEqual(model.comments.title.anchor, original.comments.title.anchor)
  assert.deepEqual(model.comments.page.anchor.map(anchor => [anchor.blockId, anchor.startOffset, anchor.endOffset]), [[first.id, 6, 9]])
  assert.deepEqual(model.comments.secondPage.anchor.map(anchor => [anchor.blockId, anchor.startOffset, anchor.endOffset]), [[second.id, 5, 6]])
  assert.deepEqual(model.contentControls.map(control => [control.startOffset, control.endOffset]), [[6, 9]])
  assert.equal(documentTextFields(first).find(field => field.id === 'native-toc').cachedResult, 'Alpha\t123\nBeta\t4')
})

test.each(['paragraph', 'entity'])('nested page updates enforce %s permissions before publishing either the visible or ancestor cache', scope => {
  const { model, first, selection, context } = nestedPageFixture()
  hydrateDocumentTocsFromNativeFields(model)
  model.permissionRules = [{ id: 'deny-current-page', scope, targetId: scope === 'paragraph' ? first.id : 'page-one', action: 'edit', effect: 'deny', userIds: [] }]
  const original = structuredClone(model)
  assert.equal(documentTocActionState(model, selection, 'native-toc', 'pageNumbersOnly', { one: 12, two: 3 }, context).available, false)
  assert.throws(() => prepareDocumentTocAction(model, selection, 'native-toc', 'pageNumbersOnly', { one: 12, two: 3 }, context, 0), error => error.code === 'DOCUMENT_PERMISSION_DENIED')
  assert.deepEqual(model, original)
})

test.each(['visible-if', 'native-toc'])('a denied %s ancestor prevents the entire nested page-cache transaction', targetId => {
  const { model, selection, context } = nestedPageFixture()
  hydrateDocumentTocsFromNativeFields(model)
  model.permissionRules = [{ id: 'deny-ancestor', scope: 'entity', targetId, action: 'edit', effect: 'deny', userIds: [] }]
  const original = structuredClone(model)
  assert.equal(documentTocActionState(model, selection, 'native-toc', 'pageNumbersOnly', { one: 12, two: 3 }, context).available, false)
  assert.throws(() => prepareDocumentTocAction(model, selection, 'native-toc', 'pageNumbersOnly', { one: 12, two: 3 }, context, 0),
    error => error.code === 'DOCUMENT_PERMISSION_DENIED')
  assert.deepEqual(model, original)
})

test('full native update reads only surviving sources and removes a deleted heading and its page field in one mutation', () => {
  const { model, first, one, selection, context } = nativeFixture()
  hydrateDocumentTocsFromNativeFields(model)
  model.blocks = model.blocks.filter(block => block.id !== one.id)
  for (let refresh = 0; refresh < 2; refresh++) {
    const report = hydrateDocumentTocsFromNativeFields(model)
    assert.equal(report.recognized[0].fullUpdateUnavailableReason, undefined)
    assert.match(report.recognized[0].pageUpdateUnavailableReason, /书签/)
    assert.equal(first.metadata.documentToc.native.pageHeadingIds['page-one'], one.id)
  }
  model.permissionRules = [{ id: 'deleted-source-denied', scope: 'paragraph', targetId: one.id, action: 'view', effect: 'deny', userIds: [] }]
  const original = structuredClone(model), plan = prepareDocumentTocAction(model, selection, 'native-toc', 'all', { two: 8 }, context, 0)
  assert.deepEqual(model, original)
  applyDocumentTocMutation(model, plan)
  const result = model.blocks.filter(block => block.metadata.documentToc)
  assert.equal(result.length, 1); assert.equal(result[0].metadata.documentToc.headingId, 'two')
  assert.equal(runText(result[0].runs), 'Beta\t8')
  assert.equal(documentTextFieldRanges(model).some(range => range.field.id === 'page-one'), false)
  assert.equal(documentTextFieldRanges(model).find(range => range.field.id === 'native-toc').field.cachedResult, 'Beta\t8')
  assert.equal(documentTocHeadingTarget(model, result[0]), 'two')
  assert.equal(documentTocActionState(model, collapsedSelection({ blockId: result[0].id, offset: 0 }), 'native-toc', 'delete', {}, context).available, true)
  assert.equal(first.id, 'native-row-one')
})

test.each(['all', 'pageNumbersOnly'])('native %s rejects protected current heading sources without mutating the retained row or fields', action => {
  const { model, one, selection, context } = nativeFixture()
  hydrateDocumentTocsFromNativeFields(model)
  model.permissionRules = [{ id: 'source-view-denied', scope: 'paragraph', targetId: one.id, action: 'view', effect: 'deny', userIds: [] }]
  const original = structuredClone(model)
  assert.equal(documentTocActionState(model, selection, 'native-toc', action, { one: 12, two: 3 }, context).available, false)
  assert.throws(() => prepareDocumentTocAction(model, selection, 'native-toc', action, { one: 12, two: 3 }, context, 0), error => error.code === 'DOCUMENT_PERMISSION_DENIED')
  assert.deepEqual(model, original)
  assert.equal(documentTocActionState(model, selection, 'native-toc', 'delete', {}, context).available, true)
})

test('full native regeneration uses the resolved named font and limits Hyperlink families to heading text', () => {
  const { model, first, selection, context } = nativeFixture()
  model.metadata.source = { paragraphStyles: [{ id: 'TOC1', name: 'TOC 1', runStyle: {
    fontFamilyAscii: 'StaleThemeFallback', resolvedFontFamilyAscii: 'NamedGeorgia',
    fontFamilyEastAsia: 'StaleAsianFallback', resolvedFontFamilyEastAsia: 'Named宋体',
    fontSizePt: 13, color: '#123456', bold: false, italic: false, underline: false,
  } }] }
  model.metadata.documentTocStyleSource = { version: 1, hyperlinkStyleId: 'Hyperlink', hyperlinkFont: {
    fontFamily: 'LinkVerdana', eastAsiaFontFamily: 'Link黑体', eastAsiaFontTheme: 'minorEastAsia', fontHint: 'eastAsia',
  } }
  hydrateDocumentTocsFromNativeFields(model)
  const before = structuredClone(model)
  const page = prepareDocumentTocAction(model, selection, 'native-toc', 'pageNumbersOnly', { one: 4, two: 5 }, context, 0)
  assert.equal(page.model.blocks[0].runs[0].fontFamily, first.runs[0].fontFamily)
  const plan = prepareDocumentTocAction(model, selection, 'native-toc', 'all', { one: 4, two: 5 }, context, 0)
  assert.deepEqual(model, before)
  const entry = plan.model.blocks.find(block => block.id === first.id)
  assert.equal(runText(entry.runs), 'Alpha\t4')
  assert.deepEqual(entry.runs.map(run => [run.text, run.fontFamily, run.eastAsiaFontFamily]),
    [['Alpha', 'LinkVerdana', 'Link黑体'], ['\t4', 'NamedGeorgia', 'Named宋体']])
  assert.ok(entry.runs.every(run => run.fontSize === 13 && run.color === '#123456' && !run.bold && !run.italic && !run.underline))
  assert.deepEqual(plan.model.metadata.documentTocStyleSource, before.metadata.documentTocStyleSource)
})

test('resolved marker families override Hyperlink families without changing the title, separator or page font', () => {
  const { model, first, one } = nativeFixture()
  model.metadata.documentTocStyleSource = { version: 1, hyperlinkFont: { fontFamily: 'LinkVerdana' } }
  model.metadata.source = { paragraphStyles: [{ id: 'TOC1', name: 'TOC 1', runStyle: { fontFamilyAscii: 'NamedGeorgia', fontSizePt: 13 } }] }
  one.metadata.numberingDefinition = numberingDefinitionFromParts({ abstractNumId: 7, levels: [{
    ilvl: 0, start: 3, format: 'decimal', text: '%1.', suffix: 'tab',
    runStyle: { fontFamilyAscii: 'MarkerCourier', fontSizePt: 31, color: '#ff0000', bold: true, italic: true },
  }] }, { numId: 9, abstractNumId: 7 })
  one.metadata.numberingListId = 'native-numbering'
  hydrateDocumentTocsFromNativeFields(model)
  const blocks = buildDocumentTocBlocks(model, DEFAULT_DOCUMENT_TOC_OPTIONS, { one: 4, two: 5 }, 'native-toc',
    model.blocks.filter(block => block.metadata.documentToc), '', false)
  const entry = blocks.find(block => block.id === first.id)
  assert.equal(runText(entry.runs), '3.\tAlpha\t4')
  assert.deepEqual(entry.runs.map(run => [run.text, run.fontFamily]),
    [['3.', 'MarkerCourier'], ['\tAlpha', 'LinkVerdana'], ['\t4', 'NamedGeorgia']])
  assert.equal(entry.runs[0].bold, true); assert.equal(entry.runs[0].italic, true)
  assert.ok(entry.runs.every(run => run.fontSize === 13 && run.color !== '#ff0000'))
})

test('repeating a native table of contents update keeps run identities stable for pagination', () => {
  const { model } = nativeFixture()
  model.metadata.documentTocStyleSource = { version: 1, hyperlinkFont: { fontFamily: 'Georgia' } }
  hydrateDocumentTocsFromNativeFields(model)
  const rebuild = entries => buildDocumentTocBlocks(model, DEFAULT_DOCUMENT_TOC_OPTIONS, { one: 4, two: 5 },
    'native-toc', entries, '', false)
  const initial = rebuild(model.blocks.filter(block => block.metadata.documentToc))
  const next = rebuild(initial)
  assert.ok(initial[0].runs.length > 1)
  assert.deepEqual(next, initial)
})

test('disabled native hyperlinks keep the named font and unresolved font sources block only full hyperlink rebuilds', () => {
  for (const hyperlinks of [true, false]) {
    const { model, selection, context } = nativeFixture('TOC \\o "1-3" \\z' + (hyperlinks ? ' \\h' : ''))
    model.metadata.documentTocStyleSource = { version: 1, unresolved: 'declared character style could not be resolved' }
    model.metadata.source = { paragraphStyles: [{ id: 'TOC1', name: 'TOC 1', runStyle: { fontFamilyAscii: 'NamedGeorgia' } }] }
    hydrateDocumentTocsFromNativeFields(model)
    const before = structuredClone(model)
    assert.equal(documentTocActionState(model, selection, 'native-toc', 'pageNumbersOnly', { one: 4, two: 5 }, context).available, true)
    assert.equal(documentTocActionState(model, selection, 'native-toc', 'delete', {}, context).available, true)
    const state = documentTocActionState(model, selection, 'native-toc', 'all', { one: 4, two: 5 }, context)
    assert.equal(state.available, !hyperlinks)
    if (hyperlinks) {
      assert.match(state.reason, /链接字体来源/)
      assert.throws(() => prepareDocumentTocAction(model, selection, 'native-toc', 'all', { one: 4, two: 5 }, context, 0))
    } else {
      const plan = prepareDocumentTocAction(model, selection, 'native-toc', 'all', { one: 4, two: 5 }, context, 0)
      assert.ok(plan.model.blocks[0].runs.every(run => run.fontFamily === 'NamedGeorgia'))
    }
    assert.deepEqual(model, before)
  }
})
