import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable, runText } from '../src/features/document/model/document-model.ts'
import { numberingDefinitionFromParts, clearBlockNumbering } from '../src/features/document/model/document-numbering.ts'
import { officeNumberingMarkerBaseline } from '../src/features/document/model/document-office-numbering-marker.ts'
import { paragraphListMarkers } from '../src/features/document/model/document-lists.ts'
import { collectDocumentTocSourceHeadings } from '../src/features/document/toc/document-toc-sources.ts'
import { buildDocumentTocBlocks, buildDocumentTocInstruction, DEFAULT_DOCUMENT_TOC_OPTIONS } from '../src/features/document/toc/document-toc.ts'
import { documentTextFields } from '../src/features/document/model/document-text-fields.ts'

// Draft contracts. Type, runtime, native-file and browser checks remain deferred.
const options = patch => ({ ...DEFAULT_DOCUMENT_TOC_OPTIONS, ...patch })
function definition({ start = 3, suffix = 'tab', runStyle, text = '%1.' } = {}) {
  return numberingDefinitionFromParts({ abstractNumId: 7, levels: [
    { ilvl: 0, start, format: 'decimal', text, suffix, runStyle },
    { ilvl: 1, start: 1, format: 'lowerLetter', text: '%1.%2)', suffix: 'space' },
  ] }, { numId: 9, abstractNumId: 7 })
}
function heading(id, text, numbering = definition(), level = 1, numberingLevel = 0) {
  return { ...createParagraph(text), id, type: 'heading', level,
    metadata: { numberingListId: 'shared', numberingDefinition: numbering, numberingLevel, listLabel: 'stale cached label' } }
}

test('TOC resolves actual shared numbering across paragraphs, table cells and structured body containers', () => {
  const model = createBlankDocument(), numbering = definition()
  const ordinary = { ...heading('ordinary', 'Ordinary', numbering), type: 'paragraph' }
  const first = heading('first', 'First', numbering), nested = heading('nested', 'Nested', numbering, 2, 1), last = heading('last', 'Last', numbering)
  const table = createTable(1, 1); table.rows[0].cells[0].blocks = [first]
  model.blocks = [ordinary, { ...createParagraph(), id: 'table', type: 'table', runs: [], metadata: { table } },
    { ...createParagraph(), id: 'quote', type: 'quote', runs: [], children: [nested] }, last]
  const before = structuredClone(model), entries = collectDocumentTocSourceHeadings(model, options())
  assert.deepEqual(entries.map(entry => [entry.id, entry.text]), [['first', '4.\tFirst'], ['nested', '4.a) Nested'], ['last', '5.\tLast']])
  assert.deepEqual([...paragraphListMarkers(model.blocks).values()].map(marker => marker.marker), ['3.', '4.', '4.a)', '5.'])
  assert.deepEqual(model, before)
})

test('numbering suffix and the native w switch preserve the fixed numbered-heading tab rules', () => {
  for (const [suffix, separator] of [['tab', '\t'], ['space', ' '], ['nothing', ' ']]) {
    const model = createBlankDocument(); model.blocks = [heading('one', 'Alpha\tsection', definition({ suffix }))]
    assert.equal(collectDocumentTocSourceHeadings(model, options())[0].text, `3.${separator}Alpha section`)
    assert.equal(collectDocumentTocSourceHeadings(model, options({ preserveTabs: true }))[0].text, `3.${separator}Alpha\tsection`)
  }
  const model = createBlankDocument(); model.blocks = [{ ...createParagraph('Authored\ttab'), id: 'plain', type: 'heading', level: 1 }]
  assert.equal(collectDocumentTocSourceHeadings(model, options())[0].text, 'Authored\ttab')
  assert.match(buildDocumentTocInstruction(options({ preserveTabs: true })), /\\w(?:\s|$)/)
  assert.doesNotMatch(buildDocumentTocInstruction(options()), /\\w(?:\s|$)/)
})

test('preset heading numbering uses its tab suffix and an unresolved level never promotes a stale cached label', () => {
  const model = createBlankDocument(), preset = { ...createParagraph('Preset'), id: 'preset', type: 'heading', level: 1,
    list: { id: 'preset-list', preset: 'ORDER_LIST' }, metadata: { numberingLevel: 0 } }
  model.blocks = [preset]
  assert.equal(collectDocumentTocSourceHeadings(model, options())[0].text, '1.\tPreset')
  const unresolved = heading('unknown', 'Authored heading', definition())
  delete unresolved.metadata.numberingDefinition.levels[0].text
  delete unresolved.metadata.numberingDefinition.abstract.levels[0].text
  model.blocks = [unresolved]
  assert.equal(collectDocumentTocSourceHeadings(model, options())[0].text, 'Authored heading')
  assert.equal(collectDocumentTocSourceHeadings(model, options())[0].numberingPrefix, undefined)
})

test('only the unchanged imported marker contract consumes a materialized prefix, while authored numeric text survives', () => {
  const model = createBlankDocument(), block = heading('one', '3. 3. authored title', definition({ suffix: 'space' }))
  block.metadata.officeNumberingMarker = { version: 1, text: '3. ', baseline: officeNumberingMarkerBaseline(block, '3. ') }
  model.blocks = [block]
  assert.equal(collectDocumentTocSourceHeadings(model, options())[0].text, '3. 3. authored title')
  block.runs[0].italic = true
  assert.equal(collectDocumentTocSourceHeadings(model, options())[0].text, '3. 3. 3. authored title')
  delete block.metadata.officeNumberingMarker
  assert.equal(collectDocumentTocSourceHeadings(model, options())[0].text, '3. 3. 3. authored title')
})

test('numbering font and emphasis are confined to the marker, and update removal retains the title and page format', () => {
  const model = createBlankDocument(), block = heading('one', 'Chapter', definition({
    runStyle: { fontFamilyAscii: 'Georgia', bold: true, italic: true, fontSizePt: 31, color: '#ff0000' },
  }))
  model.blocks = [block]
  const first = buildDocumentTocBlocks(model, options(), { one: 7 }, 'toc', [], '', false)[0]
  assert.equal(runText(first.runs), '3.\tChapter\t7')
  assert.deepEqual([first.runs[0].fontFamily, first.runs[0].bold, first.runs[0].italic], ['Georgia', true, true])
  assert.notEqual(first.runs[0].fontSize, 31); assert.notEqual(first.runs[0].color, '#ff0000')
  const title = first.runs.find(run => run.text.includes('Chapter'))
  assert.equal(title.bold, false); assert.equal(title.italic, false)
  assert.equal(first.metadata.numberingDefinition, undefined)
  clearBlockNumbering(block)
  const updated = buildDocumentTocBlocks(model, options(), { one: 9 }, 'toc', [first], '', false)[0]
  assert.equal(updated.id, first.id); assert.equal(runText(updated.runs), 'Chapter\t9')
  assert.equal(updated.metadata.documentToc.numberingText, undefined)
  assert.ok(updated.runs.every(run => run.fontFamily !== 'Georgia' && !run.bold && !run.italic))
  const page = documentTextFields(updated).find(field => field.field === 'PAGEREF')
  assert.equal(page.startOffset, 'Chapter\t'.length); assert.equal(page.cachedResult, '9')
})

test('native document-style compatibility is retained from direct and parser-source contexts when generated entries are built', () => {
  for (const source of [false, true]) {
    const model = createBlankDocument(); model.blocks = [heading('one', 'Chapter')]
    const documentStyle = { compatibilityFlags: { noTabHangInd: 1 } }
    model.metadata = source ? { source: { documentStyle } } : { documentStyle }
    const entry = buildDocumentTocBlocks(model, options(), { one: 7 }, 'toc', [], '', false)[0]
    assert.equal(entry.metadata.documentToc.numberingTabContext.noTabHangIndent, true)
  }
})

test('typed native hanging-tab flags govern full TOC generation and override stale direct metadata', () => {
  for (const enabled of [true, false]) {
    const model = createBlankDocument(); model.blocks = [heading('one', 'Chapter')]
    model.metadata = { documentCompatibility: { version: 1, noTabHangInd: enabled },
      documentStyle: { compatibilityFlags: { noTabHangInd: enabled ? 0 : 1 } } }
    const before = structuredClone(model), entry = buildDocumentTocBlocks(model, options(), { one: 7 }, 'toc', [], '', false)[0]
    assert.equal(entry.metadata.documentToc.numberingTabContext?.noTabHangIndent === true, enabled)
    assert.deepEqual(model, before)
  }
})
