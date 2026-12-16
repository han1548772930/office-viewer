import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun, collapsedSelection, textTargets } from '../src/features/document/model/document-model.ts'
import { clampDocumentZoom, documentCharacterCount, documentSelectionCharacterCount, documentToolbarState } from '../src/components/document/document-toolbar-state.ts'
import { createDocumentRibbon, documentCommandFromRibbon, documentRibbonSelectionHasCode } from '../src/components/document/document-ribbon.ts'
import { normalizeDocument as importDocument } from '../src/parser/documentNormalizer.ts'
import { documentFlowBreakTarget, executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { documentStructuredBlockAtSelection, documentWrapSelectionState } from '../src/features/document/commands/document-structure-commands.ts'
import { createDocumentTableViewSelection } from '../src/features/document/model/document-table-selection.ts'
import { createRibbonMenuModel, ribbonMenuInvocation } from '../src/platform/ribbon/ribbon-command-menu.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { documentOrientedPage, documentPageSettingsError, documentPaperSize } from '../src/components/document/document-page-settings.ts'
import { permissionTargetsForSelection, resolveDocumentPermission } from '../src/features/document/permissions/document-permissions.ts'

test('a DOCX title retains its font slots from normalization through caret state, glyphs and range formatting', () => {
  const model = importDocument({ fileName: 'fonts.docx', format: 'docx', payload: { data: { blocks: [{ id: 'p', type: 'section_heading', details: { styleId: 'Title', inlines: [{ type: 'text', text: 'A中', style: { fontFamilyAscii: 'Arial', fontFamilyEastAsia: 'SimSun' } }] } }] } } })
  const caret = offset => collapsedSelection({ blockId: 'p', offset })
  assert.equal(documentToolbarState(model, caret(1)).blockStyle, 'title')
  assert.equal(documentToolbarState(model, caret(1)).marks.fontFamily, 'Arial')
  assert.equal(documentToolbarState(model, caret(2)).marks.fontFamily, 'SimSun')
  for (const [from, to] of [[0, 2], [2, 0]]) {
    const selected = documentToolbarState(model, { anchor: caret(from).anchor, focus: caret(to).focus })
    assert.equal(selected.marks.fontFamily, undefined)
    assert.ok(selected.mixedMarks.includes('fontFamily'))
  }
  const glyphs = layoutDocument(model, { measure: () => 8 }).lines.flatMap(line => line.glyphs)
  assert.match(glyphs.find(g => g.text === 'A').font, /px Arial,/)
  assert.match(glyphs.find(g => g.text === '中').font, /px SimSun,/)
  executeDocumentCommand(model, { anchor: caret(1).anchor, focus: caret(2).focus }, { id: 'doc.command.format-text', patch: { fontFamily: 'Kai' } })
  assert.deepEqual(model.blocks[0].runs.map(r => [r.text, r.fontFamily, r.eastAsiaFontFamily]), [['A', 'Arial', 'SimSun'], ['中', 'Kai', 'Kai']])
  executeDocumentCommand(model, caret(2), { id: 'doc.command.set-block-type', type: 'quote' })
  assert.equal(documentToolbarState(model, caret(2)).blockStyle, 'quote')
})

test('toolbar reports uniform and mixed formats from the actual selected run slices', () => {
  const model = createBlankDocument()
  const first = createParagraph()
  first.runs = [createRun('ab', { bold: true, fontFamily: 'Arial' }), createRun('cd', { fontFamily: 'Georgia' })]
  model.blocks = [first]
  const mixed = documentToolbarState(model, { anchor: { blockId: first.id, offset: 1 }, focus: { blockId: first.id, offset: 3 } })
  assert.equal(mixed.marks.bold, undefined)
  assert.equal(mixed.marks.fontFamily, undefined)
  assert.ok(mixed.mixedMarks.includes('bold'))
  assert.ok(mixed.mixedMarks.includes('fontFamily'))
  const uniform = documentToolbarState(model, { anchor: { blockId: first.id, offset: 0 }, focus: { blockId: first.id, offset: 2 } })
  assert.equal(uniform.marks.bold, true)
  assert.equal(uniform.marks.fontFamily, 'Arial')
})

test('equivalent Office RGB and no-highlight spellings do not create a mixed toolbar selection', () => {
  const model = createBlankDocument(), block = model.blocks[0]
  block.runs = [createRun('a', { color: 'F05252', highlight: 'none' }), createRun('b', { color: '#f05252' })]
  const range = { anchor: { blockId: block.id, offset: 0 }, focus: { blockId: block.id, offset: 2 } }
  const state = documentToolbarState(model, range)
  assert.ok(!state.mixedMarks.includes('color') && !state.mixedMarks.includes('highlight'))
  block.runs[1].color = 'auto'
  assert.ok(documentToolbarState(model, range).mixedMarks.includes('color'))
})

test('collapsed pending marks affect only the caret and backwards ranges resolve the same state', () => {
  const model = createBlankDocument()
  const paragraph = createParagraph('abcd', { fontSize: 14 })
  model.blocks = [paragraph]
  const caret = documentToolbarState(model, collapsedSelection({ blockId: paragraph.id, offset: 2 }), { bold: true })
  assert.equal(caret.marks.bold, true)
  assert.equal(caret.marks.fontSize, 14)
  const range = documentToolbarState(model, { anchor: { blockId: paragraph.id, offset: 3 }, focus: { blockId: paragraph.id, offset: 1 } }, { fontSize: 28 })
  assert.equal(range.marks.fontSize, 14)
  assert.equal(range.hasSelection, true)
})

test('subscript and superscript expose uniform and mixed selection state', () => {
  const model = createBlankDocument()
  const paragraph = createParagraph()
  paragraph.runs = [createRun('H', { verticalAlign: 'baseline' }), createRun('2', { verticalAlign: 'subscript' }), createRun('O', { verticalAlign: 'superscript' })]
  model.blocks = [paragraph]

  const subscript = documentToolbarState(model, { anchor: { blockId: paragraph.id, offset: 1 }, focus: { blockId: paragraph.id, offset: 2 } })
  assert.equal(subscript.marks.verticalAlign, 'subscript')
  assert.deepEqual(subscript.mixedMarks, [])
  const mixed = documentToolbarState(model, { anchor: { blockId: paragraph.id, offset: 0 }, focus: { blockId: paragraph.id, offset: 2 } })
  assert.equal(mixed.marks.verticalAlign, undefined)
  assert.ok(mixed.mixedMarks.includes('verticalAlign'))
})

test('a range ending at the next paragraph offset zero excludes its toolbar styles', () => {
  const model = createBlankDocument()
  const first = createParagraph('first', { bold: true })
  first.type = 'heading'; first.level = 2
  const second = createParagraph('second')
  second.style.align = 'right'
  model.blocks = [first, second]
  const state = documentToolbarState(model, { anchor: { blockId: first.id, offset: 0 }, focus: { blockId: second.id, offset: 0 } })
  assert.equal(state.marks.bold, true)
  assert.equal(state.paragraph.align, 'left')
  assert.equal(state.blockStyle, 'H2')
})

test('the named-style selector follows the ordered starting paragraph while mixed block and character state stay independent', () => {
  const model = createBlankDocument(), first = createParagraph('Title'), last = createParagraph('Heading')
  executeDocumentCommand({ ...model, blocks: [first] }, collapsedSelection({ blockId: first.id, offset: 0 }), { id: 'doc.command.set-paragraph-named-style', namedStyle: 'title' })
  executeDocumentCommand({ ...model, blocks: [last] }, collapsedSelection({ blockId: last.id, offset: 0 }), { id: 'doc.command.set-paragraph-named-style', namedStyle: 'heading2' })
  model.blocks = [first, last]
  const selection = { anchor: { blockId: first.id, offset: 1 }, focus: { blockId: last.id, offset: 2 } }
  const state = documentToolbarState(model, selection)
  assert.equal(state.namedStyle, 'title')
  assert.equal(state.blockStyle, undefined)
  assert.ok(state.mixedMarks.includes('fontSize'))
  assert.deepEqual(documentToolbarState(model, { anchor: selection.focus, focus: selection.anchor }), state)
  const item = createDocumentRibbon({ state, canUndo: false, canRedo: false, outline: false, focus: false, fullscreen: false,
    paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true }).flatMap(tab => tab.groups.flatMap(group => group.items)).find(item => item.id === 'doc-block-style')
  assert.equal(item.value, 'title')
  assert.deepEqual(item.options.map(option => option.params.namedStyle), ['normal', 'title', 'subtitle', 'heading1', 'heading2', 'heading3', 'heading4', 'heading5'])
})

test('checklist and numbered-heading controls retain their own state after applying a named style', () => {
  const model = createBlankDocument(), checklist = { ...createParagraph('Task'), type: 'checklist', level: 1, checklist: { listId: 'tasks', checked: true } }
  const numbered = { ...createParagraph('Item'), type: 'numbered', level: 2, list: { id: 'numbers', preset: 'ORDER_LIST' } }
  model.blocks = [checklist, numbered]
  for (const block of model.blocks) executeDocumentCommand(model, collapsedSelection({ blockId: block.id, offset: 0 }),
    { id: 'doc.command.set-paragraph-named-style', namedStyle: 'heading3' })
  const checklistState = documentToolbarState(model, collapsedSelection({ blockId: checklist.id, offset: 0 }))
  assert.equal(checklistState.namedStyle, 'heading3')
  assert.equal(checklistState.blockStyle, 'checklist')
  const numberedState = documentToolbarState(model, collapsedSelection({ blockId: numbered.id, offset: 0 }))
  assert.equal(numberedState.namedStyle, 'heading3')
  assert.equal(numberedState.blockStyle, 'H3')
  assert.equal(numberedState.listPreset, 'ORDER_LIST')
  const items = createDocumentRibbon({ state: numberedState, canUndo: false, canRedo: false, outline: false, focus: false,
    fullscreen: false, paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true }).flatMap(tab => tab.groups.flatMap(group => group.items))
  assert.equal(items.find(item => item.id === 'doc-numbered').activated, true)
  assert.equal(items.find(item => item.id === 'doc-block-style').value, 'H3')
})

test.each([
  ['numbered', 'ORDER_LIST', 'ORDER_LIST_1'],
  ['bullet', 'BULLET_LIST', 'BULLET_LIST_1'],
  ['heading', 'ORDER_LIST', 'ORDER_LIST_1'],
])('different %s presets retain mixed activation until a real gallery command applies one preset', (type, firstPreset, lastPreset) => {
  const model = createBlankDocument()
  model.blocks = [createParagraph('First'), createParagraph('Second')]
  for (const [index, preset] of [firstPreset, lastPreset].entries()) {
    executeDocumentCommand(model, collapsedSelection({ blockId: model.blocks[index].id, offset: 0 }), { id: 'doc.command.change-list-type', listType: preset })
    if (type === 'heading') executeDocumentCommand(model, collapsedSelection({ blockId: model.blocks[index].id, offset: 0 }), { id: 'doc.command.set-paragraph-named-style', namedStyle: 'heading3' })
  }
  const selection = { anchor: { blockId: model.blocks[0].id, offset: 0 }, focus: { blockId: model.blocks[1].id, offset: 6 } }
  const context = { canUndo: false, canRedo: false, outline: false, focus: false, fullscreen: false, paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true }
  const state = documentToolbarState(model, selection)
  assert.equal(state.blockStyle, type === 'heading' ? 'H3' : type)
  assert.equal(state.listPreset, undefined)
  assert.equal(state.listPresetMixed, true)
  assert.deepEqual(documentToolbarState(model, { anchor: selection.focus, focus: selection.anchor }), state)
  const items = createDocumentRibbon({ ...context, state }).find(tab => tab.id === 'home').groups.flatMap(group => group.items)
  assert.deepEqual(['doc-numbered', 'doc-bullet', 'doc-checklist'].map(id => items.find(item => item.id === id).activated), [false, false, false])
  const list = items.find(item => item.id === (type === 'bullet' ? 'doc-bullet' : 'doc-numbered'))
  assert.equal(list.popupProps.active, undefined)
  const mixedToggle = structuredClone(model)
  executeDocumentCommand(mixedToggle, selection, documentCommandFromRibbon(list.commandId, list.params))
  assert.equal(mixedToggle.blocks.every(block => block.list === undefined), true)
  assert.deepEqual(mixedToggle.blocks.map(block => block.type), type === 'heading' ? ['heading', 'heading'] : ['paragraph', 'paragraph'])
  const firstOnly = documentToolbarState(model, { anchor: selection.anchor, focus: { ...selection.focus, offset: 0 } })
  assert.equal(firstOnly.listPreset, firstPreset)
  assert.equal(firstOnly.listPresetMixed, false)
  const command = documentCommandFromRibbon(list.popupCommandId, { listType: firstPreset })
  assert.deepEqual(command, { id: 'doc.command.change-list-type', listType: firstPreset })
  executeDocumentCommand(model, selection, command)
  const uniform = documentToolbarState(model, selection)
  assert.equal(uniform.listPreset, firstPreset)
  assert.equal(uniform.listPresetMixed, false)
  assert.equal(uniform.blockStyle, type === 'heading' ? 'H3' : type)
  const active = createDocumentRibbon({ ...context, state: uniform }).find(tab => tab.id === 'home').groups.flatMap(group => group.items).find(item => item.id === list.id)
  assert.equal(active.activated, true)
  assert.equal(active.popupProps.active, firstPreset)
  executeDocumentCommand(model, selection, documentCommandFromRibbon(active.commandId, active.params))
  const removed = documentToolbarState(model, selection)
  assert.equal(removed.listPreset, undefined)
  assert.equal(removed.listPresetMixed, false)
  assert.equal(removed.blockStyle, type === 'heading' ? 'H3' : 'normal')
  assert.deepEqual(model.blocks.map(block => block.runs.map(run => run.text).join('')), ['First', 'Second'])
})

test('checklist activation requires a uniform checked or unchecked list type', () => {
  const model = createBlankDocument()
  const [first, last] = model.blocks = ['One', 'Two'].map(text => ({
    ...createParagraph(text), type: 'checklist', checklist: { listId: 'tasks', checked: false },
  }))
  const range = { anchor: { blockId: first.id, offset: 1 }, focus: { blockId: last.id, offset: 2 } }
  const active = () => createDocumentRibbon({ state: documentToolbarState(model, range) })
    .find(tab => tab.id === 'home').groups.flatMap(group => group.items).find(item => item.id === 'doc-checklist').activated
  assert.equal(active(), true)
  last.checklist.checked = true
  assert.equal(active(), false)
  first.checklist.checked = true
  assert.equal(active(), true)
})

test('legacy numbered paragraphs keep their default preset and active root without a direct list record', () => {
  const model = createBlankDocument()
  model.blocks = [createParagraph('First'), createParagraph('Second')].map(block => ({ ...block, type: 'numbered', level: 1 }))
  const state = documentToolbarState(model, { anchor: { blockId: model.blocks[0].id, offset: 0 }, focus: { blockId: model.blocks[1].id, offset: 6 } })
  assert.equal(state.listPreset, 'ORDER_LIST')
  assert.equal(state.listPresetMixed, false)
  const item = createDocumentRibbon({ state, canUndo: false, canRedo: false, outline: false, focus: false, fullscreen: false,
    paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true }).find(tab => tab.id === 'home').groups.flatMap(group => group.items).find(item => item.id === 'doc-numbered')
  assert.equal(item.activated, true)
})

test('paragraph state includes mixed indentation, spacing units and wrap flags across the real selection', () => {
  const model = createBlankDocument()
  const first = createParagraph('first'), second = createParagraph('second')
  first.style = { ...first.style, indentStart: 24, indentEnd: 8, indentFirstLine: 20, hanging: 4, spaceBefore: 6, lineHeight: 2, spacingRule: 'auto', wordWrap: false }
  second.style = { ...second.style, indentStart: 48, indentEnd: 8, indentFirstLine: 40, hanging: 4, spaceBefore: 12, lineHeight: 2, spacingRule: 'exact', wordWrap: true }
  model.blocks = [first, second]
  const selection = { anchor: { blockId: first.id, offset: 0 }, focus: { blockId: second.id, offset: 6 } }
  const state = documentToolbarState(model, selection)
  assert.equal(state.paragraph.indentEnd, 8)
  assert.equal(state.paragraph.hanging, 4)
  assert.equal(state.paragraph.indentStart, undefined)
  assert.equal(state.paragraph.indentFirstLine, undefined)
  assert.equal(state.paragraph.lineHeight, undefined)
  assert.deepEqual([...state.mixedParagraph].sort(), ['indentStart', 'indentFirstLine', 'spaceBefore', 'lineHeight', 'spacingRule', 'wordWrap'].sort())
  assert.deepEqual(documentToolbarState(model, { anchor: selection.focus, focus: selection.anchor }), state)
})

test('missing optional paragraph values and explicit display defaults are uniform, including legacy indentation', () => {
  const model = createBlankDocument()
  const first = createParagraph('first'), second = createParagraph('second')
  first.style.indent = 1
  second.style = { ...second.style, indent: 1, indentStart: 24, indentEnd: 0, indentFirstLine: 0, hanging: 0, spacingRule: 'auto', wordWrap: false, snapToGrid: false }
  model.blocks = [first, second]
  const state = documentToolbarState(model, { anchor: { blockId: first.id, offset: 0 }, focus: { blockId: second.id, offset: 6 } })
  assert.deepEqual(state.mixedParagraph, [])
  assert.equal(state.paragraph.indentStart, 24)
  assert.equal(state.paragraph.spacingRule, 'auto')
  assert.equal(state.paragraph.wordWrap, false)
})

test('character statistics count selected graphemes and ignore whitespace', () => {
  assert.equal(documentCharacterCount('中文 e\u0301 👨‍👩‍👧‍👦\n'), 4)
  const model = createBlankDocument()
  const block = createParagraph('甲 乙丙')
  model.blocks = [block]
  assert.equal(documentSelectionCharacterCount(model, { anchor: { blockId: block.id, offset: 0 }, focus: { blockId: block.id, offset: 3 } }), 2)
  assert.equal(documentSelectionCharacterCount(model, collapsedSelection({ blockId: block.id, offset: 0 })), 0)
})

test('zoom clamps invalid, fractional and out of range values at the shared boundary', () => {
  assert.equal(clampDocumentZoom(-10), 10)
  assert.equal(clampDocumentZoom(1000), 400)
  assert.equal(clampDocumentZoom(125.4), 125)
  assert.equal(clampDocumentZoom(Number.NaN), 100)
})

test('symbol and emoji roots share the fixed value command and preserve whole UTF-16 strings with the legacy string adapter', () => {
  const model = createBlankDocument(), state = documentToolbarState(model, collapsedSelection({ blockId: model.blocks[0].id, offset: 0 }))
  const characterPreferences = { activeSymbol: '|a|', activeEmoji: '👍🏽' }
  const context = { state, canUndo: false, canRedo: false, outline: false, focus: false, paper: 'A4', orientation: 'portrait', zoom: 100, characterPreferences }
  const items = createDocumentRibbon(context).flatMap(tab => tab.groups.flatMap(group => group.items))
  for (const [id, mode, row] of [['doc-emoji', 'emoji', 1], ['doc-symbol', 'symbol', 2]]) {
    const item = items.find(item => item.id === id), value = mode === 'emoji' ? '👨‍👩‍👧‍👦' : '|a|e\u0301'
    assert.equal(item.popupCommandId, 'doc.command.insert-special-character')
    assert.equal(item.popupProps.mode, mode)
    assert.equal(item.popupProps.preferences, characterPreferences)
    assert.deepEqual(item.gridLayout, { row, column: 3 })
    assert.deepEqual(documentCommandFromRibbon(item.popupCommandId, { value }), { id: 'doc.command.insert-text', text: value })
    assert.deepEqual(documentCommandFromRibbon(item.popupCommandId, { value, keepOpen: true, onResult() {} }), { id: 'doc.command.insert-text', text: value })
  }
  for (const params of ['', { value: '' }, { value: 1 }, { text: '©' }, null, ['©']]) assert.equal(documentCommandFromRibbon('doc.command.insert-special-character', params), undefined)
  assert.deepEqual(documentCommandFromRibbon('doc.command.insert-special-character', { value: ' ' }), { id: 'doc.command.insert-text', text: ' ' })
  assert.deepEqual(documentCommandFromRibbon('doc.command.insert-special-character', { value: '\u00a0' }), { id: 'doc.command.insert-text', text: '\u00a0' })
  assert.deepEqual(documentCommandFromRibbon('doc.command.insert-character', '©'), { id: 'doc.command.insert-text', text: '©' })
  assert.equal(documentCommandFromRibbon('doc.command.insert-character', ''), undefined)
  const disabled = createDocumentRibbon({ ...context, editingDisabled: true }).flatMap(tab => tab.groups.flatMap(group => group.items))
  assert.ok(disabled.filter(item => item.id === 'doc-emoji' || item.id === 'doc-symbol').every(item => item.disabled))
})

test('ribbon schemas derive current values, mixed toggle behavior and dispatch validated Canvas commands', () => {
  const state = { marks: { fontSize: 18 }, mixedMarks: ['bold', 'fontFamily'], paragraph: { align: 'right', indent: 0 }, blockStyle: 'H2', hasSelection: true }
  const tabs = createDocumentRibbon({ state, canUndo: true, canRedo: false, outline: true, focus: false, paper: 'A4', orientation: 'portrait', zoom: 125, contentControlsAvailable: true })
  const items = tabs.flatMap((tab) => tab.groups.flatMap((group) => group.items))
  assert.deepEqual(tabs.map((tab) => tab.id), ['home', 'insert', 'collaboration', 'view'])
  const divider = items.find(item => item.id === 'doc-divider')
  assert.equal(divider.commandId, 'doc.command.horizontal-line')
  const dividerCommand = documentCommandFromRibbon(divider.commandId, divider.params)
  assert.deepEqual(dividerCommand, { id: 'doc.command.horizontal-line' })
  const dividerModel = createBlankDocument()
  executeDocumentCommand(dividerModel, collapsedSelection({ blockId: dividerModel.blocks[0].id, offset: 0 }), dividerCommand)
  assert.equal(dividerModel.blocks.some(block => block.type === 'divider'), true)
  for (const id of ['doc.command.insert-divider', 'doc.command.insert-horizontal-line-bellow']) assert.deepEqual(documentCommandFromRibbon(id, undefined), { id })
  const disabledDivider = createDocumentRibbon({ state, editingDisabled: true, canUndo: false, canRedo: false, outline: false, focus: false, paper: 'A4', orientation: 'portrait', zoom: 100 })
    .flatMap(tab => tab.groups.flatMap(group => group.items)).find(item => item.id === 'doc-divider')
  assert.equal(disabledDivider.disabled, true)
  const breakMenu = items.find((item) => item.id === 'doc-breaks')
  assert.ok(breakMenu)
  const columnBreak = breakMenu.children.find((item) => item.id === 'doc-column-break')
  assert.deepEqual(documentCommandFromRibbon(columnBreak.commandId, columnBreak.params), { id: 'doc.command.insert-column-break' })
  const sectionMenu = breakMenu.children.find((item) => item.id === 'doc-section-breaks')
  assert.deepEqual(sectionMenu.children.map((item) => item.params.type), ['nextPage', 'continuous', 'nextColumn', 'evenPage', 'oddPage'])
  for (const item of sectionMenu.children) {
    assert.deepEqual(documentCommandFromRibbon(item.commandId, item.params), { id: 'doc.command.insert-section-break', type: item.params.type })
  }
  assert.equal(documentCommandFromRibbon('doc.command.insert-section-break', { type: 'unexpected' }), undefined)
  const font = items.find((item) => item.id === 'doc-font-family')
  assert.equal(font.value, null)
  assert.equal(font.placeholder, '混合字体')
  const bold = items.find((item) => item.id === 'doc-bold')
  const alignMenu = createRibbonMenuModel(items.find(item => item.id === 'doc-align').children)
  assert.deepEqual(alignMenu.selectedKeys, ['doc-align-right'])
  assert.deepEqual(alignMenu.actions.get('doc-align-center').item.params, { patch: { align: 'center' } })
  for (const [align, shortcut] of [['left', 'Ctrl+Shift+L'], ['center', 'Ctrl+Shift+E'], ['right', 'Ctrl+Shift+R'], ['justify', 'Ctrl+Shift+J']]) {
    const item = alignMenu.actions.get('doc-align-' + align).item
    assert.equal(item.shortcut, shortcut)
    assert.deepEqual(documentCommandFromRibbon(item.commandId, item.params), { id: 'doc.command.format-paragraph', patch: { align } })
  }
  assert.equal(bold.activated, false)
  assert.deepEqual(documentCommandFromRibbon(bold.commandId, bold.params), { id: 'doc.command.format-text', patch: { bold: true } })
  const strike = items.find(item => item.id === 'doc-strike')
  assert.equal(strike.shortcut, 'Ctrl+Shift+X')
  assert.deepEqual(documentCommandFromRibbon(strike.commandId, strike.params), { id: 'doc.command.format-text', patch: { strike: true } })
  for (const [type, shortcut] of [['numbered', 'Ctrl+Shift+7'], ['bullet', 'Ctrl+Shift+8']]) {
    const item = items.find(item => item.id === 'doc-' + type)
    assert.equal(item.shortcut, shortcut)
    assert.deepEqual(documentCommandFromRibbon(item.commandId, item.params), { id: 'doc.command.set-block-type', type, level: undefined })
  }
  const superscript = items.find((item) => item.id === 'doc-superscript')
  assert.equal(superscript.activated, false)
  assert.equal(superscript.shortcut, 'Ctrl+.')
  assert.deepEqual(documentCommandFromRibbon(superscript.commandId, superscript.params), { id: 'doc.command.format-text', patch: { verticalAlign: 'superscript' } })
  const activeSubscript = createDocumentRibbon({ state: { ...state, marks: { verticalAlign: 'subscript' } }, canUndo: true, canRedo: false, outline: true, focus: false, fullscreen: false, paper: 'A4', orientation: 'portrait', zoom: 125, contentControlsAvailable: true })
    .flatMap((tab) => tab.groups.flatMap((group) => group.items)).find((item) => item.id === 'doc-subscript')
  assert.equal(activeSubscript.activated, true)
  assert.equal(activeSubscript.shortcut, 'Ctrl+,')
  assert.deepEqual(documentCommandFromRibbon(activeSubscript.commandId, activeSubscript.params), { id: 'doc.command.format-text', patch: { verticalAlign: 'baseline' } })
  assert.deepEqual(documentCommandFromRibbon(font.commandId, font.valueParams('Georgia')), { id: 'doc.command.format-text', patch: { fontFamily: 'Georgia' } })
  assert.equal(items.find((item) => item.id === 'doc-redo').disabled, true)
  const viewItems = tabs.find((tab) => tab.id === 'view').groups.flatMap((group) => group.items)
  assert.ok(viewItems.find((item) => item.id === 'doc-page-settings'))
  assert.ok(viewItems.find((item) => item.id === 'doc-fullscreen'))
  assert.equal(tabs.some((tab) => tab.id === 'layout'), false)
  assert.equal(documentCommandFromRibbon('doc.command.format-text', { patch: { fontSize: NaN } }), undefined)
  assert.equal(documentCommandFromRibbon('doc.command.format-text', { patch: { bold: 'false' } }), undefined)
  assert.equal(documentCommandFromRibbon('doc.command.format-paragraph', { patch: { align: 'diagonal' } }), undefined)
  assert.equal(documentCommandFromRibbon('doc.command.set-block-type', { type: 'heading', level: 100 }), undefined)
  assert.deepEqual(items.find(item => item.id === 'doc-block-style').options.map(o => o.value), ['normal', 'title', 'subtitle', 'H1', 'H2', 'H3', 'H4', 'H5'])
  const quote = items.find((item) => item.id === 'doc-extra-styles').children.find(item => item.id === 'doc-quote')
  assert.equal(quote.commandId, 'doc.operation.insert-quote')
  assert.equal(documentCommandFromRibbon(quote.commandId, quote.params), undefined)
  const checklist = items.find((item) => item.id === 'doc-checklist')
  assert.equal(checklist.commandId, 'doc.command.set-block-type')
  assert.deepEqual(documentCommandFromRibbon(checklist.commandId, checklist.params), { id: 'doc.command.set-block-type', type: 'checklist', level: undefined })
})

test('structure wrapping rejects a section boundary while existing group settings remain reachable', () => {
  const model = createBlankDocument(), first = createParagraph('first'), last = createParagraph('last')
  model.blocks = [first, { ...createParagraph(), type: 'sectionBreak', sectionBreak: { type: 'nextPage' } }, last]
  const caret = collapsedSelection({ blockId: first.id, offset: 0 })
  assert.equal(documentWrapSelectionState(model, caret).available, true)
  const range = { anchor: caret.anchor, focus: { blockId: last.id, offset: 1 } }
  const wrap = documentWrapSelectionState(model, range)
  assert.equal(wrap.available, false)
  const insert = createDocumentRibbon({ state: documentToolbarState(model, range), chartInsertionDisabled: true,
    structureInsertion: { wrap, canOpenColumns: true, canOpenCallout: false } }).find(tab => tab.id === 'insert')
  const items = insert.groups.flatMap(group => group.items)
  const quote = items.find(item => item.id === 'doc-insert-quote')
  const callout = items.find(item => item.id === 'doc-insert-callout')
  const [columns] = insert.groups.find(group => group.id === 'doc-insert-structured-blocks').items
  assert.equal(quote.disabled, true)
  assert.equal(callout.disabled, true)
  assert.equal(columns.disabled, false)
  assert.deepEqual(columns.children.map(child => child.disabled), [true, true, true, true, false])
  const extras = insert.groups.find(group => group.id === 'doc-insert-extensions').items
  assert.deepEqual(extras.map(item => item.order), [0, 0.1, 1, 2, 3])
  assert.equal(items.find(item => item.id === 'doc-insert-chart').disabled, true)
  const occupied = new Set()
  for (const { gridLayout: { row, column, rowSpan = 1 } } of extras) {
    for (let r = row; r < row + rowSpan; r++) {
      assert.ok(!occupied.has(r + ':' + column))
      occupied.add(r + ':' + column)
    }
  }
})

test('insert media and adjacent menus expose the selection capabilities of their operations', () => {
  const model = createBlankDocument()
  const state = documentToolbarState(model, collapsedSelection({ blockId: model.blocks[0].id, offset: 0 }))
  const context = { state, contentControlsAvailable: true, imageInsertionDisabled: true, codeInsertionDisabled: true,
    latexInsertion: { available: false, reason: 'selection' }, tableOfContents: { available: true, insertDisabled: true } }
  const items = patch => createDocumentRibbon({ ...context, ...patch }).find(tab => tab.id === 'insert').groups.flatMap(group => group.items)
  const restricted = items({ tableControlInsertion: { repeatingAvailable: true } })
  for (const id of ['doc-image', 'doc-code-block', 'doc-latex']) assert.equal(restricted.find(item => item.id === id).disabled, true)
  assert.equal(restricted.find(item => item.id === 'doc-latex').disabledReason, 'selection')
  assert.ok(restricted.find(item => item.id === 'doc-insert-table-of-contents').children.every(child => child.disabled))
  const controls = restricted.find(item => item.id === 'doc-controls')
  assert.equal(controls.type, 'menu')
  assert.equal(controls.commandId, undefined)
  assert.deepEqual(controls.children.filter(child => !child.disabled).map(child => child.params), ['repeatingSection'])
  for (const patch of [{ tableControlInsertion: { repeatingAvailable: false } }, { editingDisabled: true }, { contentControlsAvailable: false }]) {
    const denied = items(patch).find(item => item.id === 'doc-controls')
    assert.ok(denied.disabled && denied.children.every(child => child.disabled))
  }
  for (const [textControlInsertion, blocked] of [
    [{ inline: true, block: false }, ['repeatingSection', 'group']],
    [{ inline: false, block: true }, ['picture', 'checkbox', 'comboBox', 'dropDownList', 'date', 'signature']],
  ]) {
    const menu = items({ textControlInsertion }).find(item => item.id === 'doc-controls')
    assert.equal(menu.disabled, false)
    assert.deepEqual(menu.children.filter(child => child.disabled).map(child => child.params), blocked)
  }
  for (const patch of [{ textControlInsertion: { inline: false, block: false } }, { controlInsertionDisabled: true }]) {
    const menu = items(patch).find(item => item.id === 'doc-controls')
    assert.ok(menu.disabled && menu.children.every(child => child.disabled))
  }
  const ordinary = items({}).find(item => item.id === 'doc-controls')
  assert.equal(ordinary.type, 'menu')
  assert.equal(ordinary.commandId, undefined)
  assert.ok(ordinary.children.every(child => !child.disabled))
})

test('section and column toolbar operations require a caret even when a selection stays inside one body paragraph', () => {
  const model = createBlankDocument(), block = createParagraph('abcd')
  model.blocks = [block]
  const point = offset => ({ blockId: block.id, offset })
  for (const [start, end] of [[1, 3], [3, 1], [2, 2]]) {
    const selection = { anchor: point(start), focus: point(end) }
    const tabs = createDocumentRibbon({ state: documentToolbarState(model, selection) })
    const menu = tabs.find(tab => tab.id === 'insert').groups.flatMap(g => g.items).find(item => item.id === 'doc-breaks')
    const [column, sections, page] = menu.children
    assert.equal(column.disabled, start !== end)
    assert.equal(sections.disabled, start !== end)
    assert.ok(sections.children.every(child => child.disabled === (start !== end)))
    assert.equal(page.disabled, false)
  }
})

test('flow breaks reject cross-section ranges in both directions without disabling ordinary page breaks', () => {
  const model = createBlankDocument(), first = createParagraph('one'), last = createParagraph('two')
  model.blocks = [first, { ...createParagraph(), type: 'sectionBreak', sectionBreak: { type: 'nextPage' } }, last]
  const a = { blockId: first.id, offset: 1 }, b = { blockId: last.id, offset: 1 }
  assert.equal(documentFlowBreakTarget(model, collapsedSelection(a)).allowed, true)
  for (const selection of [{ anchor: a, focus: b }, { anchor: b, focus: a }]) {
    const target = documentFlowBreakTarget(model, selection)
    assert.equal(target.allowed, false)
    const tabs = createDocumentRibbon({ state: documentToolbarState(model, selection), flowBreakTargetDisabled: !target.allowed })
    const items = tabs.find(tab => tab.id === 'insert').groups.flatMap(group => group.items)
    const table = items.find(item => item.id === 'doc-table')
    assert.equal(table.disabled, true)
    assert.equal(table.type, 'menu')
    assert.ok(table.popupComponent)
    assert.equal(table.popupCommandId, 'doc.command.create-table')
    const menu = items.find(item => item.id === 'doc-breaks')
    assert.equal(menu.disabled, false)
    assert.deepEqual(menu.children.map(child => child.disabled), [true, true, false])
  }
})

test.each([
  ['before caret', 0, 1, 0, 1, false],
  ['after caret', 2, 1, 2, 1, false],
  ['code caret', 1, 1, 1, 1, true],
  ['forward span', 0, 1, 2, 1, true],
  ['backward span', 2, 1, 0, 1, true],
  ['zero end boundary', 0, 1, 1, 0, true],
  ['backward zero boundary', 1, 0, 0, 1, true],
])('divider disabling follows all nested CODE targets in a %s selection', (_name, anchorIndex, anchorOffset, focusIndex, focusOffset, expected) => {
  const model = createBlankDocument()
  model.blocks = [createParagraph('Before'), createParagraph('Code'), createParagraph('After')]
  const codeSelection = collapsedSelection({ blockId: model.blocks[1].id, offset: 1 })
  executeDocumentCommand(model, codeSelection, { id: 'doc.command.wrap-structured-block', blockType: 'code' })
  const code = documentStructuredBlockAtSelection(model, codeSelection, 'code')
  executeDocumentCommand(model, codeSelection, { id: 'doc.command.wrap-structured-block', blockType: 'quote', blockIds: [code.id] })
  const targets = textTargets(model)
  const selection = { anchor: { ...targets[anchorIndex], offset: anchorOffset }, focus: { ...targets[focusIndex], offset: focusOffset } }
  const selectionHasCode = documentRibbonSelectionHasCode(model, selection)
  assert.equal(selectionHasCode, expected)
  const tabs = createDocumentRibbon({ state: documentToolbarState(model, selection), selectionHasCode,
    canUndo: false, canRedo: false, outline: false, focus: false, fullscreen: false, paper: 'A4', orientation: 'portrait', zoom: 100 })
  const divider = tabs.find(tab => tab.id === 'insert').groups.flatMap(group => group.items).find(item => item.id === 'doc-divider')
  for (const id of ['doc-emoji', 'doc-symbol']) {
    const picker = tabs.find(tab => tab.id === 'insert').groups.flatMap(group => group.items).find(item => item.id === id)
    assert.equal(picker.disabled, expected, id)
  }
  assert.equal(Boolean(divider.disabled), expected)
  assert.equal(divider.commandId, 'doc.command.horizontal-line')
  assert.equal(divider.order, 4)
  assert.deepEqual(divider.gridLayout, { row: 2, column: 5 })
})

test.each([[0, 0, true], [1, 1, false], [0, 1, true]])('divider disabling scans CODE descendants in table columns %s–%s', (startColumn, endColumn, expected) => {
  const model = createBlankDocument()
  const cell = executeDocumentCommand(model, collapsedSelection({ blockId: model.blocks[0].id, offset: 0 }),
    { id: 'doc.command.create-table', rowCount: 1, colCount: 2 })
  executeDocumentCommand(model, { anchor: { ...cell.anchor }, focus: { ...cell.focus } },
    { id: 'doc.command.wrap-structured-block', blockType: 'code' })
  const selection = createDocumentTableViewSelection(model, cell.focus.blockId,
    { startRow: 0, endRow: 0, startColumn, endColumn })
  assert.equal(documentRibbonSelectionHasCode(model, selection), expected)
  const items = createDocumentRibbon({ state: documentToolbarState(model, selection), selectionHasCode: documentRibbonSelectionHasCode(model, selection),
    canUndo: false, canRedo: false, outline: false, focus: false, fullscreen: false, paper: 'A4', orientation: 'portrait', zoom: 100 })
    .find(tab => tab.id === 'insert').groups.flatMap(group => group.items)
  assert.equal(items.find(item => item.id === 'doc-divider').disabled, true)
  for (const id of ['doc-emoji', 'doc-symbol']) assert.equal(items.find(item => item.id === id).disabled, expected)
})

test('break menus follow body, auxiliary, table and Code capabilities while preserving their commands and view operations', () => {
  const model = createBlankDocument()
  const body = collapsedSelection({ blockId: model.blocks[0].id, offset: 0 })
  const state = documentToolbarState(model, body)
  const tableModel = createBlankDocument()
  const tableSelection = executeDocumentCommand(tableModel, collapsedSelection({ blockId: tableModel.blocks[0].id, offset: 0 }),
    { id: 'doc.command.create-table', rowCount: 2, colCount: 2 })
  const tableState = documentToolbarState(tableModel, tableSelection)
  assert.ok(tableState.table)
  const context = { state, editingDisabled: false, canUndo: false, canRedo: false, outline: false, focus: false, fullscreen: false,
    paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true, mode: 'traditional' }
  for (const [name, patch, disabled, hidden, tableDisabled] of [
    ['body', {}, false, false, false],
    ['read-only', { editingDisabled: true }, true, false, false],
    ['header/footer', { editingHeaderFooter: true }, true, false, false],
    ['auxiliary blocks', { editingAuxiliaryContent: true }, true, false, false],
    ['table cell', { state: tableState }, false, false, true],
    ['Code', { structuredBlock: { blockId: model.blocks[0].id, type: 'code', disabled: false } }, true, false, false],
    ['modern', { mode: 'modern' }, false, true, false],
  ]) {
    const tabs = createDocumentRibbon({ ...context, ...patch })
    const item = tabs.find(tab => tab.id === 'insert').groups.flatMap(group => group.items).find(item => item.id === 'doc-breaks')
    const divider = tabs.find(tab => tab.id === 'insert').groups.flatMap(group => group.items).find(item => item.id === 'doc-divider')
    assert.equal(Boolean(divider.disabled), name === 'read-only' || name === 'Code', name)
    assert.equal(Boolean(item.disabled), disabled || tableDisabled, name)
    assert.equal(Boolean(item.hidden), hidden, name)
    assert.deepEqual(item.children.map(child => child.id), ['doc-column-break', 'doc-section-breaks', 'doc-page-break'])
    const [column, sections, page] = item.children
    assert.equal(page.disabled, disabled || tableDisabled, name)
    assert.equal(column.disabled, disabled || tableDisabled, name)
    assert.equal(sections.disabled, disabled || tableDisabled, name)
    assert.ok(sections.children.every(child => child.disabled === (disabled || tableDisabled)), name)
    assert.deepEqual(sections.children.map(child => documentCommandFromRibbon(child.commandId, child.params)),
      ['nextPage', 'continuous', 'nextColumn', 'evenPage', 'oddPage'].map(type => ({ id: 'doc.command.insert-section-break', type })))
    const view = tabs.find(tab => tab.id === 'view').groups.flatMap(group => group.items)
    assert.deepEqual(view.map(item => item.id), ['doc-page-settings', 'doc-zoom', 'doc-fullscreen'])
    assert.equal(Boolean(view.find(item => item.id === 'doc-zoom').disabled), false)
    assert.equal(Boolean(view.find(item => item.id === 'doc-fullscreen').disabled), false)
  }
})

test.each([
  ['document denial', 'document', 'deny', true, true],
  ['explicit document allow', 'document', 'allow', false, false],
  ['default denial', undefined, undefined, false, true],
  ['default allow', undefined, undefined, true, false],
  ['locked paragraph', 'paragraph', 'deny', true, false],
])('page settings uses document Edit permission for %s independently of selected content', (_name, scope, effect, defaultAllow, disabled) => {
  const model = createBlankDocument()
  const selection = collapsedSelection({ blockId: model.blocks[0].id, offset: 0 })
  model.permissionRules = scope ? [{ id: 'page-settings-edit', scope, action: 'edit', effect, userIds: ['reader'],
    ...(scope === 'paragraph' ? { targetId: model.blocks[0].id } : {}) }] : []
  const permission = { documentId: model.id, userId: 'reader', defaultAllow }
  const before = structuredClone(model)
  const context = { state: documentToolbarState(model, selection),
    editingDisabled: !resolveDocumentPermission(model.permissionRules, permission, 'edit', permissionTargetsForSelection(model, selection)).allowed,
    pageSettingsDisabled: !resolveDocumentPermission(model.permissionRules, permission, 'edit').allowed,
    canUndo: false, canRedo: false, outline: false, focus: false, fullscreen: false,
    paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true }
  const items = createDocumentRibbon(context).find(tab => tab.id === 'view').groups.flatMap(group => group.items)
  const page = items.find(item => item.id === 'doc-page-settings')
  assert.equal(page.disabled, disabled)
  assert.equal(page.commandId, 'docs.operation.open-page-setting')
  assert.deepEqual(page.gridLayout, { row: 1, column: 1, rowSpan: 2, showLabel: true })
  assert.equal(Boolean(items.find(item => item.id === 'doc-zoom').disabled), false)
  assert.equal(Boolean(items.find(item => item.id === 'doc-fullscreen').disabled), false)
  if (scope === 'paragraph') assert.equal(context.editingDisabled, true)
  const { pageSettingsDisabled, ...legacyContext } = context
  assert.equal(Boolean(createDocumentRibbon(legacyContext).find(tab => tab.id === 'view').groups[0].items
    .find(item => item.id === 'doc-page-settings').disabled), false)
  assert.deepEqual(model, before)
})

test('mixed alignment uses the first paragraph in the selector without hiding mixed values in the settings panel', () => {
  const first = createParagraph('One'), last = createParagraph('Two'), model = createBlankDocument()
  first.style.align = 'right'; last.style.align = 'center'; model.blocks = [first, last]
  const a = { blockId: first.id, offset: 1 }, b = { blockId: last.id, offset: 2 }
  for (const range of [{ anchor: a, focus: b }, { anchor: b, focus: a }]) {
    const state = documentToolbarState(model, range)
    assert.ok(state.mixedParagraph.includes('align'))
    const items = createDocumentRibbon({ state }).find(tab => tab.id === 'home').groups.flatMap(group => group.items)
    assert.deepEqual(createRibbonMenuModel(items.find(item => item.id === 'doc-align').children).selectedKeys, ['doc-align-right'])
  }
})

test('manual paragraph spacing presets are not selected for automatic or mixed automatic spacing', () => {
  const first = createParagraph('One'), last = createParagraph('Two'), model = createBlankDocument()
  model.blocks = [first, last]
  const menu = () => {
    const state = documentToolbarState(model, { anchor: { blockId: first.id, offset: 0 }, focus: { blockId: last.id, offset: 1 } })
    const items = createDocumentRibbon({ state }).find(tab => tab.id === 'home').groups.flatMap(group => group.items)
    return createRibbonMenuModel(items.find(item => item.id === 'doc-paragraph-spacing').children).selectedKeys
  }
  first.style.spaceBefore = last.style.spaceBefore = 12
  assert.ok(menu().includes('doc-spaceBefore-12'))
  first.style.beforeAutoSpacing = true
  assert.ok(!menu().includes('doc-spaceBefore-12'))
  last.style.beforeAutoSpacing = true
  assert.ok(!menu().includes('doc-spaceBefore-12'))
})

test('paragraph Ribbon actions dispatch relative indentation and change fixed spacing to a multiplier explicitly', () => {
  const context = {
    state: { marks: {}, mixedMarks: [], paragraph: { spacingRule: 'exact', lineHeight: 24 }, mixedParagraph: ['indentFirstLine'], hasSelection: true },
    indentation: { canDecrease: true, canIncrease: false },
    canUndo: false, canRedo: false, outline: false, focus: false, fullscreen: false, paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: false,
  }
  const items = createDocumentRibbon(context).find(tab => tab.id === 'home').groups.flatMap(group => group.items)
  const lineSpacing = items.find(item => item.id === 'doc-line-height')
  const menu = createRibbonMenuModel(lineSpacing.children)
  const toggles = lineSpacing.children.slice(-2)
  assert.deepEqual(toggles.map(item => item.title), ['增加段前间距', '增加段后间距'])
  assert.deepEqual(toggles.map(item => documentCommandFromRibbon(item.commandId, item.params)), [
    { id: 'doc.command.toggle-paragraph-spacing', position: 'before' }, { id: 'doc.command.toggle-paragraph-spacing', position: 'after' },
  ])
  const decrease = items.find(item => item.id === 'doc-indent-less'), increase = items.find(item => item.id === 'doc-indent-more')
  assert.equal(decrease.disabled, false)
  assert.equal(increase.disabled, true)
  assert.deepEqual(documentCommandFromRibbon(decrease.commandId, decrease.params), { id: 'doc.command.change-paragraph-indent', direction: -1 })
  assert.deepEqual(documentCommandFromRibbon(increase.commandId, increase.params), { id: 'doc.command.change-paragraph-indent', direction: 1 })
  assert.equal(lineSpacing.type, 'menu')
  assert.match(lineSpacing.tooltip, /24 px/)
  assert.deepEqual(lineSpacing.children.map(item => item.title), ['1.0', '1.15', '1.5', '2.0', '2.5', '3.0', '行距参数', '', '增加段前间距', '增加段后间距'])
  assert.deepEqual(menu.selectedKeys, [])
  assert.deepEqual(ribbonMenuInvocation(menu, 'doc-line-spacing-options'), { commandId: 'sidebar.operation.doc-paragraph-setting-panel', params: undefined })
  const preset = ribbonMenuInvocation(menu, 'doc-line-height-1.5')
  assert.deepEqual(documentCommandFromRibbon(preset.commandId, preset.params), { id: 'doc.command.format-paragraph', patch: { spacingRule: 'auto', lineHeight: 1.5 } })
  const automatic = { ...context.state, paragraph: { spacingRule: 'auto', lineHeight: 1.50001 } }
  const spacing = state => createDocumentRibbon({ ...context, state }).find(tab => tab.id === 'home').groups.flatMap(group => group.items)
    .find(item => item.id === 'doc-line-height')
  assert.deepEqual(createRibbonMenuModel(spacing(automatic).children).selectedKeys, ['doc-line-height-1.5'])
  const mixedSpacing = spacing({ ...automatic, mixedParagraph: ['lineHeight'] })
  assert.match(mixedSpacing.tooltip, /混合/)
  assert.deepEqual(createRibbonMenuModel(mixedSpacing.children).selectedKeys, [])
  const denied = createDocumentRibbon({ ...context, editingDisabled: true }).find(tab => tab.id === 'home').groups.flatMap(group => group.items)
  for (const id of ['doc-indent-less', 'doc-indent-more', 'doc-line-height', 'doc-paragraph-spacing']) assert.equal(denied.find(item => item.id === id).disabled, true)
  assert.equal(documentCommandFromRibbon('doc.command.change-paragraph-indent', { direction: 0 }), undefined)
  assert.equal(documentCommandFromRibbon('doc.command.change-paragraph-indent', { direction: '1' }), undefined)
  assert.deepEqual(documentCommandFromRibbon('doc.command.format-paragraph', { patch: { indentStart: 12, indentEnd: 5, indentFirstLine: 20, hanging: 4, spacingRule: 'exact', lineHeight: 18, wordWrap: true } }), { id: 'doc.command.format-paragraph', patch: { indentStart: 12, indentEnd: 5, indentFirstLine: 20, hanging: 4, spacingRule: 'exact', lineHeight: 18, wordWrap: true } })
  for (const patch of [{ custom: 1 }, { indentStart: Infinity }, { hanging: NaN }, { wordWrap: 1 }, { spacingRule: 'auto', lineHeight: 133 }]) assert.equal(documentCommandFromRibbon('doc.command.format-paragraph', { patch }), undefined)
})

test('custom imported page geometry is preserved by orientation and identified accurately', () => {
  const page = { width: 960, height: 1200, marginTop: 45, marginRight: 55, marginBottom: 65, marginLeft: 75 }
  assert.equal(documentPaperSize(page), 'Custom')
  assert.deepEqual(documentOrientedPage(page, 'landscape', 'Custom'), { ...page, width: 1200, height: 960 })
  assert.equal(documentPaperSize({ ...page, width: 1124, height: 794 }), 'A4')
  assert.equal(documentPaperSize({ ...page, width: 1056, height: 816 }), 'Letter')
  assert.equal(documentPageSettingsError(page), undefined)
})

test('page settings reject invalid dimensions and margins before a document mutation', () => {
  const page = createBlankDocument().page
  assert.match(documentPageSettingsError({ ...page, width: NaN }), /有效数字/)
  assert.match(documentPageSettingsError({ ...page, width: 50 }), /宽度/)
  assert.match(documentPageSettingsError({ ...page, marginTop: -1 }), /负数/)
  assert.match(documentPageSettingsError({ ...page, marginLeft: page.width }), /之和/)
  assert.equal(documentPageSettingsError({ ...page, marginLeft: page.width * 0.45 }), undefined)
  assert.match(documentPageSettingsError({ ...page, marginLeft: page.width * 0.51 }), /一半/)
})
