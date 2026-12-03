import { describe, test, afterAll, beforeAll } from 'vitest'
import assert from 'node:assert/strict'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { toExcelCellView } from '../src/services/excelViewAdapter.ts'
import { createSheetCellEditSession } from '../src/features/sheet-workbench/sheet-cell-edit-session.ts'
import { sheetCellInputText } from '../src/features/sheet-workbench/sheet-cell-edit.ts'
import { sheetCellFontValues } from '../src/features/sheet-workbench/sheet-cell-rich-text-style.ts'
import { formatSheetCellRichTextRange, previewSheetCellPlainInput, readSheetCellInlineFormats, replaySheetCellInlineFormats, SheetCellInlineFormatDraft, SheetCellInlinePreviewOwner } from '../src/features/sheet-workbench/sheet-cell-inline-format.ts'
import { SheetCellInputEditRecorder } from '../src/features/sheet-workbench/sheet-cell-input-trace.ts'
import { planSheetCellInlineFontFormat, planSheetCellInlineStyle } from '../src/features/sheet-workbench/sheet-cell-inline-format-command.ts'
import { planSheetCellInput } from '../src/features/sheet-workbench/sheet-cell-input-command.ts'
import { setSheetCellStyleProperties } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { sheetCellRichTextFromPublicBody } from '../src/features/sheet-images/sheet-cell-body-style.ts'
import { createServer } from 'vite'

describe('cell inline format', () => {
  // Draft: model, operation and input-commit contracts; not executed.
  const defaults = { region: 'en-US', currentYear: 2026, userId: 'local-user' }
  const trace = (source, operations = [], sessionId = 'inline-draft') => ({ version: 1, sessionId, source, operations })
  const format = (at, input, start, end, field, value) => ({ at, input, start, end, field, value })
  function sample(text = 'abcd') {
    const book = createBlankWorkbook(); book.id = 'inline-book'; book.calculationMode = 'manual'
    const sheet = book.sheets[0]; sheet.id = 'inline-sheet'; book.activeSheetId = sheet.id; sheet.rowCount = 20; sheet.columnCount = 8
    const cell = createCell(0, 0, text); cell.metadata = { vendor: { keep: true } }
    sheet.cells['0:0'] = cell
    return book
  }
  function editInput(book, operations = [], input = sheetCellInputText(toExcelCellView(book.sheets[0].cells['0:0']))) {
    const cell = toExcelCellView(book.sheets[0].cells['0:0'])
    const session = createSheetCellEditSession({ documentId: book.id, sheetId: book.sheets[0].id, key: 'A1',
      date1904: book.date1904 ?? false, cell }, defaults)
    return { unitId: book.id, sheetId: book.sheets[0].id, row: 0, column: 0, input, session,
      editTrace: trace(sheetCellInputText(cell), operations, session.sessionId) }
  }

  test('plain input preview uses the current recorder text and preserves apostrophe number-format semantics', () => {
    const cell = { value: 'old', rawValue: 'old', fontFamily: 'Arial', color: '#123456', metadata: { retained: true } }
    const before = structuredClone(cell)
    const general = previewSheetCellPlainInput(cell, "'中文🙂", { numberFormat: 'General' })
    assert.equal(general.cell.value, '中文🙂'); assert.equal(general.cell.rawValue, '中文🙂')
    assert.equal(general.cell.fontFamily, 'Arial'); assert.deepEqual(general.cell.metadata, cell.metadata)
    assert.equal(general.cell.richText, undefined)
    assert.equal(previewSheetCellPlainInput(cell, "'中文🙂", { numberFormat: '@' }).cell.value, "'中文🙂")
    assert.deepEqual(cell, before)
  })

  test('plain preview delegates existing source runs to precise replay unless the edit explicitly overwrites them', () => {
    const cell = { value: 'ab', richText: [{ id: 'original-run', text: 'ab', font: { bold: true }, vendor: { retained: 7 } }] }
    const before = structuredClone(cell)
    assert.equal(previewSheetCellPlainInput(cell, 'abX', { numberFormat: 'General' }), undefined)
    const overwrite = previewSheetCellPlainInput(cell, 'new', { numberFormat: 'General', overwrite: true })
    assert.equal(overwrite.cell.value, 'new'); assert.equal(overwrite.cell.richText, undefined)
    assert.deepEqual(cell, before)
  })

  test('formatting presence includes a redo preference after draft style undo', () => {
    const draft = new SheetCellInlineFormatDraft(), initial = trace('ab')
    assert.equal(draft.hasFormatting, false)
    draft.append(initial, format(0, 'ab', 1, 1, 'bold', true))
    assert.equal(draft.hasFormatting, true)
    assert.equal(draft.undo(initial), true); assert.equal(draft.hasFormatting, true)
    assert.equal(draft.redo(initial), true)
    assert.equal(draft.formats(initial)[0].field, 'bold')
  })

  function richPreviewFixture(source = 'abab') {
    const cell = { value: source, rawValue: source, fontFamily: 'Arial', richText: [
      { id: 'left', text: source.slice(0, 2), font: { bold: true }, vendor: { retained: 1 } },
      { id: 'empty', text: '', vendor: { marker: true } },
      { id: 'right', text: source.slice(2), font: { italic: true }, hyperlink: 'https://example.test' },
    ] }
    const recorder = new SheetCellInputEditRecorder('incremental-preview', source), draft = new SheetCellInlineFormatDraft()
    const owner = new SheetCellInlinePreviewOwner(), options = { numberFormat: 'General' }
    const event = (phase, value, start, end, extra = {}) => recorder.handle({ sessionId: recorder.sessionId,
      hostId: 'rich-preview-host', host: 'cell', phase, value, start, end, ...extra })
    assert.equal(event('bind', source, source.length, source.length), true)
    const insert = (start, end, text) => {
      const before = recorder.value, next = before.slice(0, start) + text + before.slice(end), caret = start + text.length
      assert.equal(event('beforeinput', before, start, end, { inputType: 'insertText', data: text }), true)
      assert.equal(event('input', next, caret, caret, { inputType: 'insertText', data: text }), true)
    }
    const preview = () => owner.preview(cell, recorder, draft, options)
    const assertOracle = () => {
      const actual = preview(), journal = recorder.trace
      assert.deepEqual(actual, replaySheetCellInlineFormats(cell, journal, draft.formats(journal), options))
      return actual
    }
    return { cell, recorder, draft, owner, options, event, insert, preview, assertOracle }
  }

  test('rich preview applies only appended operations without exporting or repeatedly replaying the whole input journal', () => {
    const { cell, recorder, insert, preview } = richPreviewFixture(), before = structuredClone(cell)
    let operationReads = 0
    const operationAt = recorder.previewOperationAt.bind(recorder)
    recorder.previewOperationAt = index => { operationReads++; return operationAt(index) }
    Object.defineProperty(recorder, 'trace', { get: () => { throw new Error('Incremental preview must not export its journal') } })
    assert.equal(preview().cell.value, 'abab')
    for (let index = 0; index < 100; index++) {
      insert(recorder.value.length, recorder.value.length, 'X')
      const result = preview()
      assert.equal(result.cell.value, recorder.value)
      assert.equal(result.cell.richText.find(run => run.id === 'right').hyperlink, 'https://example.test')
    }
    assert.equal(operationReads, 100, 'Each normal appended text event replays one precise operation.')
    const output = preview(); output.cell.richText[0].vendor.retained = 999
    assert.equal(preview().cell.richText[0].vendor.retained, 1)
    assert.deepEqual(cell, before)
  })

  test('incremental preview keeps format typing affinity through style undo redo and source-journal branching', () => {
    const { recorder, draft, insert, assertOracle } = richPreviewFixture()
    assertOracle()
    draft.append(recorder.trace, format(0, recorder.value, 2, 2, 'color', '#ff0000'))
    assert.equal(assertOracle().typing.font.color, '#ff0000')
    insert(2, 2, 'X')
    let result = assertOracle()
    assert.deepEqual(sheetCellFontValues(result.cell, 'color', { start: 2, end: 3 }), ['#ff0000'])
    draft.append(recorder.trace, format(1, recorder.value, 0, 2, 'underline', true)); assertOracle()
    assert.equal(draft.undo(recorder.trace), true); result = assertOracle()
    assert.equal(result.cell.richText.find(run => run.id === 'left').font.underline, undefined)
    assert.equal(draft.redo(recorder.trace), true); assertOracle()
    recorder.moveDraftHistory(-1); assertOracle()
    insert(2, 2, 'Y')
    result = assertOracle()
    assert.equal(result.cell.value, 'abYab')
    assert.equal(draft.previewFormatsFrom(0, recorder).some(edit => edit.field === 'underline'), false)
    assert.deepEqual(sheetCellFontValues(result.cell, 'color', { start: 2, end: 3 }), ['#ff0000'])
  })

  test('incremental IME candidates and cancellation preserve original run identity and an existing redo branch', () => {
    const { recorder, event, insert, assertOracle } = richPreviewFixture()
    assertOracle(); insert(2, 4, 'XX'); assertOracle()
    recorder.moveDraftHistory(-1); assertOracle()
    assert.equal(event('compositionstart', 'abab', 2, 4), true)
    assert.equal(event('input', 'ab中', 3, 3, { inputType: 'insertCompositionText', composing: true }), true); assertOracle()
    assert.equal(event('input', 'ab中文', 4, 4, { inputType: 'insertCompositionText', composing: true }), true); assertOracle()
    assert.equal(event('compositionend', 'abab', 2, 4, { data: '' }), true)
    const restored = assertOracle()
    assert.deepEqual(restored.cell.richText.map(run => run.id), ['left', 'empty', 'right'])
    recorder.moveDraftHistory(1); assert.equal(assertOracle().cell.value, 'abXX')
    recorder.moveDraftHistory(-1); assertOracle()
    event('compositionstart', 'abab', 2, 4)
    event('input', 'ab中', 3, 3, { inputType: 'insertCompositionText', composing: true }); assertOracle()
    event('compositionend', 'ab中', 3, 3, { data: '中文' }); assertOracle()
    event('input', 'ab中文', 4, 4, { inputType: 'insertFromComposition', data: '中文' })
    assert.equal(assertOracle().cell.value, 'ab中文')
  })

  test('incremental preview restores donor formatting after full deletion and invalidates on final format removal', () => {
    const { recorder, draft, insert, assertOracle } = richPreviewFixture()
    assertOracle()
    draft.append(recorder.trace, format(0, 'abab', 0, 4, 'color', '#ff0000')); assertOracle()
    assert.equal(draft.undo(recorder.trace), true)
    let result = assertOracle()
    assert.equal(result.cell.richText[0].font.color, undefined)
    insert(0, 4, ''); assertOracle()
    insert(0, 0, 'A🙂')
    result = assertOracle()
    assert.equal(result.cell.value, 'A🙂')
    assert.equal(result.cell.richText.find(run => run.id === 'left').font.bold, true)
    assert.ok(result.cell.richText.some(run => run.id === 'empty'))
  })

  test('source cells sessions formats and missed invalidations rebuild preview from the same complete replay contract', () => {
    const { cell, recorder, draft, owner, options, insert, assertOracle } = richPreviewFixture()
    assertOracle()
    for (let index = 0; index < 80; index++) insert(recorder.value.length, recorder.value.length, 'X')
    assertOracle()
    for (let index = 0; index < 24; index++) recorder.moveDraftHistory(-1)
    assertOracle()
    const changedSource = structuredClone(cell); changedSource.richText[0].font.color = '#123456'
    const actual = owner.preview(changedSource, recorder, draft, options), journal = recorder.trace
    assert.deepEqual(actual, replaySheetCellInlineFormats(changedSource, journal, draft.formats(journal), options))
    owner.preview(changedSource, recorder, draft, { ...options, sourceRevision: 1 })
    changedSource.richText[0].font.color = '#abcdef'
    assert.equal(owner.preview(changedSource, recorder, draft, { ...options, sourceRevision: 2 })
      .cell.richText.find(run => run.id === 'left').font.color, '#abcdef')
    const replacement = new SheetCellInputEditRecorder('replacement-session', 'abab'), empty = new SheetCellInlineFormatDraft()
    assert.equal(owner.preview(changedSource, replacement, empty, options).cell.value, 'abab')
    owner.reset()
    assert.equal(owner.preview(changedSource, replacement, empty, { numberFormat: '@' }).cell.value, 'abab')
  })

  test('partial ranges split source IDs once and retain links, unknown fields and caller ownership', () => {
    const runs = [{ id: 'source', text: 'abcdef', font: { italic: true, vendor: 7 }, hyperlink: 'https://example.test', vendor: { keep: 1 } }]
    const before = structuredClone(runs), result = formatSheetCellRichTextRange(runs, 'abcdef', 1, 4, 'bold', true)
    assert.deepEqual(result.map(run => run.text), ['a', 'bcd', 'ef'])
    assert.deepEqual(result.map(run => run.id), ['source', undefined, undefined])
    assert.equal(result[1].font.bold, true); assert.equal(result[0].font.bold, undefined); assert.equal(result[2].font.bold, undefined)
    assert.ok(result.every(run => run.hyperlink === 'https://example.test' && run.font.italic && run.font.vendor === 7))
    result[1].vendor.keep = 9; assert.deepEqual(runs, before)
  })

  test('reset affects only selected authored font fields without removing empty extension markers', () => {
    const runs = [{ id: 'one', text: 'ab', color: '#ff0000', font: { color: '#ff0000', italic: true } },
      { id: 'marker', text: '', vendor: true }, { id: 'two', text: 'cd', font: { color: '#00ff00' } }]
    const result = formatSheetCellRichTextRange(runs, 'abcd', 0, 2, 'color', null)
    assert.equal(result[0].color, undefined); assert.deepEqual(result[0].font, { italic: true })
    assert.deepEqual(result[1], runs[1]); assert.deepEqual(result[2], runs[2])
  })

  test('untrusted style traces reject stale text, bad ordering, invalid values and split surrogate offsets', () => {
    const source = 'A🙂B', journal = trace(source, [{ start: 3, end: 3, text: 'X', deletedText: '' }])
    for (const edit of [format(0, source, 2, 3, 'bold', true), format(0, 'wrong', 0, 1, 'bold', true),
      format(2, source, 0, 1, 'bold', true), format(0, source, 0, 1, 'size', Infinity),
      format(0, source, 0, 1, 'bold', 'yes'), format(0, source, 0, 1, 'fill', '#ff0000')]) {
      assert.throws(() => readSheetCellInlineFormats([edit], journal))
    }
    assert.throws(() => readSheetCellInlineFormats([format(1, 'A🙂XB', 0, 1, 'bold', true), format(0, source, 0, 1, 'italic', true)], journal))
    assert.equal(formatSheetCellRichTextRange([{ text: source }], source, 2, 3, 'bold', true), undefined)
    assert.equal(readSheetCellInlineFormats([format(0, source, 1, 3, 'bold', true)], journal).length, 1)
  })

  test('range formatting and later typing replay in chronological source coordinates', () => {
    const cell = { value: 'abcd', rawValue: 'abcd', richText: [{ id: 'one', text: 'ab' }, { id: 'two', text: 'cd', font: { italic: true } }] }
    const journal = trace('abcd', [{ start: 2, end: 2, text: 'X', deletedText: '', origin: 'beforeinput' }])
    const edits = [format(0, 'abcd', 0, 2, 'bold', true), format(1, 'abXcd', 2, 3, 'color', '#ff0000')]
    const replay = replaySheetCellInlineFormats(cell, journal, readSheetCellInlineFormats(edits, journal), { numberFormat: 'General' })
    assert.equal(replay.cell.value, 'abXcd')
    assert.deepEqual(sheetCellFontValues(replay.cell, 'bold', { start: 0, end: 3 }), [true, true])
    assert.deepEqual(sheetCellFontValues(replay.cell, 'color', { start: 2, end: 3 }), ['#ff0000'])
    assert.deepEqual(sheetCellFontValues(replay.cell, 'italic', { start: 3, end: 5 }), [true])
    assert.deepEqual(cell.richText, [{ id: 'one', text: 'ab' }, { id: 'two', text: 'cd', font: { italic: true } }])
  })

  test('caret formatting changes typing preference and styles only text subsequently inserted there', () => {
    const cell = { value: 'abcd', rawValue: 'abcd', richText: [{ id: 'left', text: 'ab', font: { italic: true } }, { id: 'right', text: 'cd' }] }
    const edits = [format(0, 'abcd', 2, 2, 'family', 'Arial')]
    const initial = replaySheetCellInlineFormats(cell, trace('abcd'), edits, { numberFormat: 'General' })
    assert.deepEqual(initial.cell.richText, cell.richText); assert.equal(initial.typing.font.family, 'Arial')
    const replay = replaySheetCellInlineFormats(cell, trace('abcd', [{ start: 2, end: 2, text: 'X', deletedText: '' }]), edits, { numberFormat: 'General' })
    assert.deepEqual(sheetCellFontValues(replay.cell, 'family', { start: 2, end: 3 }), ['Arial'])
    assert.deepEqual(sheetCellFontValues(replay.cell, 'italic', { start: 2, end: 3 }), [true])
    assert.deepEqual(sheetCellFontValues(replay.cell, 'family', { start: 3, end: 5 }), ['Aptos'])
    assert.equal(replay.typing.position, 3)
  })

  test('editor apostrophe escapes and literal apostrophes under text format map to different raw intervals', () => {
    const escaped = { value: 'abc', rawValue: 'abc', dataType: 'force_string', richText: [{ id: 'source', text: 'abc' }] }
    const replay = replaySheetCellInlineFormats(escaped, trace("'abc"), [format(0, "'abc", 2, 3, 'bold', true)], { numberFormat: 'General' })
    assert.equal(replay.cell.value, 'abc'); assert.equal(replay.cell.richText.map(run => run.text).join(''), 'abc')
    assert.deepEqual(sheetCellFontValues(replay.cell, 'bold', { start: 1, end: 2 }), [true])
    const literal = { value: "'abc", rawValue: "'abc", richText: [{ id: 'literal', text: "'abc" }] }
    const text = replaySheetCellInlineFormats(literal, trace("'abc"), [format(0, "'abc", 0, 1, 'italic', true)], { numberFormat: '@' })
    assert.equal(text.cell.richText[0].text, "'"); assert.equal(text.cell.richText[0].font.italic, true)
  })

  test('draft style undo and redo follow native journal prefixes and drop abandoned future branches', () => {
    const draft = new SheetCellInlineFormatDraft(), initial = trace('abcd')
    const first = format(0, 'abcd', 0, 2, 'bold', true); draft.append(initial, first)
    assert.equal(draft.undo(initial), true); assert.deepEqual(draft.formats(initial), []); assert.equal(draft.canRedo(initial), true)
    assert.equal(draft.redo(initial), true)
    const edited = trace('abcd', [{ start: 2, end: 2, text: 'X', deletedText: '' }])
    draft.append(edited, format(1, 'abXcd', 2, 3, 'italic', true))
    assert.equal(draft.formats(edited).length, 2)
    draft.reconcile(initial); assert.deepEqual(draft.formats(initial), [first])
    const branch = trace('abcd', [{ start: 2, end: 2, text: 'Y', deletedText: '' }])
    draft.reconcile(branch); assert.deepEqual(draft.formats(branch), [first]); assert.equal(draft.canRedo(branch), false)
    assert.equal(draft.canUndo(branch), false); assert.equal(draft.canUndo(initial), true)
  })

  test('editing operation formats a numeric-looking text cell without parsing its value or mutating the workbook', () => {
    const book = sample('123'), before = structuredClone(book), input = editInput(book)
    const operation = planSheetCellInlineFontFormat(book, { ...input, commandId: 'sheet.command.toggle-bold', selection: { start: 1, end: 2 } }, defaults)
    assert.equal(operation.accepted, true); assert.equal(operation.edit.at, 0); assert.deepEqual(book, before)
    const commit = planSheetCellInput(book, { ...input, inlineFormats: operation.formats }, defaults)
    assert.equal(commit.result.accepted, true); assert.equal(commit.result.changed, true)
    assert.equal(commit.cell.value, '123'); assert.equal(commit.cell.dataType, 'text'); assert.equal(commit.cell.style.numberFormat, 'General')
    assert.equal(commit.cell.richText.map(run => run.text).join(''), '123'); assert.deepEqual(book, before)
  })

  test('partial font operations reject real numbers and formulas and retain a stale source draft', () => {
    for (const value of [123, true]) {
      const book = sample(value), input = editInput(book)
      assert.equal(planSheetCellInlineFontFormat(book, { ...input, commandId: 'sheet.command.toggle-bold', selection: { start: 0, end: 1 } }, defaults).accepted, false)
      assert.throws(() => planSheetCellInlineStyle(book, { unitId: book.id, sheetId: book.sheets[0].id, row: 0, column: 0, start: 0, end: 1, style: { bold: true } }, defaults))
    }
    const book = sample('abcd'), input = editInput(book), before = structuredClone(book)
    const stale = { ...input, input: 'wrong', editTrace: { ...input.editTrace, source: 'wrong' } }
    assert.equal(planSheetCellInlineFontFormat(book, { ...stale, commandId: 'sheet.command.toggle-bold', selection: { start: 0, end: 1 } }, defaults).accepted, false)
    const formula = { ...input, input: '=1', editTrace: { ...input.editTrace, operations: [{ start: 0, end: 4, text: '=1', deletedText: 'abcd' }] } }
    assert.equal(planSheetCellInlineFontFormat(book, { ...formula, commandId: 'sheet.command.toggle-bold', selection: { start: 0, end: 2 } }, defaults).accepted, false)
    assert.deepEqual(book, before)
  })

  test('direct styles preserve raw text, forced-string types, display, number format and metadata', () => {
    for (const value of ['123', "'abc"]) {
      const book = sample(value), cell = book.sheets[0].cells['0:0']
      cell.dataType = 'force_string'; cell.style.numberFormat = 'General'; cell.display = 'preserved display'
      const before = structuredClone(cell)
      const plan = planSheetCellInlineStyle(book, { unitId: book.id, sheetId: book.sheets[0].id, row: 0, column: 0, start: 0, end: 1, style: { italic: true, color: '#aabbcc' } }, defaults)
      assert.equal(plan.result.changed, true)
      assert.deepEqual({ ...plan.cell, richText: before.richText }, { ...before, richText: before.richText })
      assert.equal(plan.cell.richText.map(run => run.text).join(''), value)
      assert.deepEqual(cell, before)
    }
  })

  test('format-only input accepts existing invalid data while actual content changes still receive stop validation', () => {
    const book = sample('abcd'), sheet = book.sheets[0]
    sheet.dataValidations = [{ id: 'length', type: 'textLength', operator: 'lessThanOrEqual', formula1: '2', allowBlank: false,
      errorStyle: 'stop', errorTitle: '长度', error: '最多两个字符', ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }] }]
    const input = editInput(book), formats = [format(0, 'abcd', 0, 1, 'bold', true)]
    assert.equal(planSheetCellInput(book, { ...input, inlineFormats: formats }, defaults).result.accepted, true)
    const changed = editInput(book, [{ start: 4, end: 4, text: 'X', deletedText: '' }], 'abcdX')
    const before = structuredClone(book), rejected = planSheetCellInput(book, { ...changed, inlineFormats: formats }, defaults)
    assert.equal(rejected.result.accepted, false); assert.equal(rejected.result.reason, 'validation'); assert.deepEqual(book, before)
  })

  test('font step buttons and fixed aliases use the selected run size and preserve unselected text', () => {
    for (const [commandId, size] of [
      ['sheet.command.increase-font-size', 11], ['sheet.command.set-range-font-increase', 11],
      ['sheet.command.decrease-font-size', 9], ['sheet.command.set-range-font-decrease', 9],
    ]) {
      const book = sample('abcd'), cell = book.sheets[0].cells['0:0']
      setSheetCellStyleProperties(cell, { font: { size: 31 } })
      cell.richText = [{ id: 'left', text: 'ab', font: { size: 20 } }, { id: 'right', text: 'cd', font: { size: 10, italic: true } }]
      const before = structuredClone(book), input = editInput(book)
      const operation = planSheetCellInlineFontFormat(book, { ...input, commandId, selection: { start: 2, end: 3 } }, defaults)
      assert.equal(operation.accepted, true); assert.equal(operation.edit.value, size)
      assert.deepEqual(sheetCellFontValues(operation.replay.cell, 'size', { start: 2, end: 3 }), [size])
      assert.deepEqual(sheetCellFontValues(operation.replay.cell, 'size', { start: 0, end: 2 }), [20])
      assert.deepEqual(sheetCellFontValues(operation.replay.cell, 'size', { start: 3, end: 4 }), [10])
      const commit = planSheetCellInput(book, { ...input, inlineFormats: operation.formats }, defaults)
      assert.equal(commit.result.changed, true); assert.equal(commit.cell.value, 'abcd')
      assert.equal(commit.cell.style.font.size, 31); assert.deepEqual(commit.cell.metadata, cell.metadata)
      assert.deepEqual(book, before)
    }
  })

  test('repeated caret font steps use the current typing size and format only subsequently inserted text', () => {
    const book = sample('abcd'), cell = book.sheets[0].cells['0:0']
    cell.richText = [{ id: 'left', text: 'ab', font: { size: 20 } }, { id: 'right', text: 'cd', font: { size: 10 } }]
    const before = structuredClone(book), input = editInput(book), selection = { start: 3, end: 3 }
    const raised = planSheetCellInlineFontFormat(book, { ...input, commandId: 'sheet.command.increase-font-size', selection }, defaults)
    const raisedAgain = planSheetCellInlineFontFormat(book, { ...input, inlineFormats: raised.formats,
      commandId: 'sheet.command.set-range-font-increase', selection }, defaults)
    const reduced = planSheetCellInlineFontFormat(book, { ...input, inlineFormats: raisedAgain.formats,
      commandId: 'sheet.command.decrease-font-size', selection }, defaults)
    assert.deepEqual([raised.edit.value, raisedAgain.edit.value, reduced.edit.value], [11, 12, 11])
    assert.deepEqual(reduced.replay.cell.richText, cell.richText); assert.equal(reduced.replay.typing.font.size, 11)
    const typed = { ...input, input: 'abcXd', inlineFormats: reduced.formats,
      editTrace: { ...input.editTrace, operations: [{ start: 3, end: 3, text: 'X', deletedText: '' }] } }
    const commit = planSheetCellInput(book, typed, defaults)
    assert.equal(commit.result.changed, true); assert.equal(commit.cell.value, 'abcXd')
    const view = toExcelCellView(commit.cell)
    assert.deepEqual(sheetCellFontValues(view, 'size', { start: 3, end: 4 }), [11])
    assert.deepEqual(sheetCellFontValues(view, 'size', { start: 4, end: 5 }), [10])
    assert.deepEqual(book, before)
  })

  test('font steps across distinct or equally sized runs apply the fixed default 11 to the selected interval', () => {
    for (const rightSize of [10, 20]) {
      for (const commandId of ['sheet.command.increase-font-size', 'sheet.command.decrease-font-size',
        'sheet.command.set-range-font-increase', 'sheet.command.set-range-font-decrease']) {
        const book = sample('abcd'), cell = book.sheets[0].cells['0:0']
        cell.style.font.size = 31
        cell.richText = [{ id: 'left', text: 'ab', font: { size: 20 } }, { id: 'right', text: 'cd', font: { size: rightSize } }]
        const before = structuredClone(book), input = editInput(book)
        const operation = planSheetCellInlineFontFormat(book, { ...input, commandId, selection: { start: 1, end: 3 } }, defaults)
        assert.equal(operation.accepted, true); assert.equal(operation.edit.value, 11)
        assert.deepEqual(sheetCellFontValues(operation.replay.cell, 'size', { start: 1, end: 3 }), [11, 11])
        assert.deepEqual(sheetCellFontValues(operation.replay.cell, 'size', { start: 0, end: 1 }), [20])
        assert.deepEqual(sheetCellFontValues(operation.replay.cell, 'size', { start: 3, end: 4 }), [rightSize])
        assert.deepEqual(book, before)
      }
    }
  })
})

describe('cell inline format api', () => {
  // Draft: real command registration, content history and snapshot integration; not executed.
  let server, module
  beforeAll(async () => {
    server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
    module = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  })
  afterAll(async () => { await server?.close() })
  function runtime(t) {
    const model = module.createBlankWorkbook(); model.id = 'inline-api'; model.calculationMode = 'manual'
    model.sheets = ['First', 'Second'].map((name, index) => ({ ...module.createBlankSheet(name), id: 'inline-api-' + index, rowCount: 30, columnCount: 12 }))
    model.activeSheetId = model.sheets[0].id
    const cell = module.createCell(0, 0, 'abcdef')
    cell.richText = [{ id: 'source', text: 'abcdef', font: { italic: true }, hyperlink: 'https://example.test', vendor: { keep: true } }]
    model.sheets[0].cells['0:0'] = cell
    model.sheets[0].cells['0:1'] = module.createCell(0, 1, '123')
    model.sheets[0].cells['0:2'] = { ...module.createCell(0, 2, "'abc"), dataType: 'force_string', metadata: { keep: true } }
    const studio = new module.OfficeStudio({ workbook: model, sheetTextMeasure: text => [...text].length * 8 })
    t.onTestFinished(() => studio.dispose())
    const api = module.FOffice.newAPI(studio), book = api.getActiveWorkbook(), [first, second] = book.getSheets()
    return { studio, api, book, first, second }
  }
  const history = studio => {
    const id = studio.activeWorkbookId, unit = studio.editor.history.units[id]
    return { undo: unit.undo.length, redo: unit.redo.length, revision: studio.getWorkbookRevision(id) }
  }
  function draft(module, book, sheet, key = 'A1') {
    const cell = module.toExcelCellView(sheet.getRange(key).getCellData())
    const session = module.createSheetCellEditSession({ documentId: book.getId(), sheetId: sheet.getSheetId(), key, date1904: false, cell },
      { region: 'en-US', currentYear: 2026 })
    const value = module.sheetCellInputText(cell)
    return { session, editTrace: { version: 1, sessionId: session.sessionId, source: value, operations: [] }, value }
  }

  test('partial range API writes one content transaction and retains complete run data through undo, redo and reopen', t => {
    const { studio, api, book, first } = runtime(t), before = structuredClone(first.getRange('A1').getCellData()), commands = []
    api.addEvent(api.Event.CommandExecuted, event => commands.push(event.id))
    const result = first.getRange('A1').setRichTextStyle(1, 4, { bold: true, size: 18, color: '#ff0000' })
    assert.equal(result.accepted, true); assert.equal(result.changed, true); assert.equal(history(studio).undo, 1)
    const cell = structuredClone(first.getRange('A1').getCellData())
    assert.equal(cell.value, 'abcdef'); assert.deepEqual(cell.richText.map(run => run.text), ['a', 'bcd', 'ef'])
    assert.deepEqual(cell.richText.map(run => run.id), ['source', undefined, undefined])
    assert.ok(cell.richText.every(run => run.hyperlink === 'https://example.test' && run.vendor.keep))
    assert.ok(commands.includes(module.FORMAT_SHEET_CELL_RICH_TEXT_COMMAND))
    book.undo(); assert.deepEqual(first.getRange('A1').getCellData(), before)
    book.redo(); assert.deepEqual(first.getRange('A1').getCellData(), cell)
    const reopened = api.createWorkbook({ ...book.save(), id: 'inline-api-reopened' })
    assert.deepEqual(reopened.getActiveSheet().getRange('A1').getCellData().richText, cell.richText)
  })

  test('numeric-looking text and literal apostrophes retain their raw values, display and storage type', t => {
    const { studio, first } = runtime(t)
    for (const key of ['B1', 'C1']) {
      const before = structuredClone(first.getRange(key).getCellData())
      assert.equal(first.getRange(key).setRichTextStyle(0, 1, { underline: true }).changed, true)
      const cell = first.getRange(key).getCellData()
      const { richText, p, ...unchanged } = cell, { richText: priorRuns, p: priorBody, ...priorUnchanged } = before
      assert.deepEqual(unchanged, priorUnchanged)
      const publicRuns = sheetCellRichTextFromPublicBody(p)
      assert.equal(publicRuns.map(run => run.text).join(''), before.value)
      assert.equal(publicRuns[0].font.underline, true)
      assert.equal(cell.richText.map(run => run.text).join(''), before.value)
    }
    assert.equal(history(studio).undo, 2)
  })

  test('editing font operation publishes no content until the same input session is committed once', t => {
    const { studio, api, book, first } = runtime(t), start = draft(module, book, first, 'B1'), depth = history(studio)
    const operation = api.executeCommandSync(module.FORMAT_SHEET_CELL_INPUT_OPERATION, {
      unitId: book.getId(), sheetId: first.getSheetId(), row: 0, column: 1, input: start.value,
      session: start.session, editTrace: start.editTrace, commandId: 'sheet.command.set-font-family',
      params: { value: 'Arial' }, selection: { start: 1, end: 2 },
    })
    assert.equal(operation.accepted, true); assert.equal(first.getRange('B1').getCellData().richText, undefined)
    assert.deepEqual(history(studio), depth)
    const result = first.getRange('B1').setInputText(start.value, { session: start.session, editTrace: start.editTrace, inlineFormats: operation.formats })
    assert.equal(result.accepted, true); assert.equal(result.changed, true); assert.equal(first.getRange('B1').getValue(), '123')
    assert.equal(history(studio).undo, depth.undo + 1)
    book.undo(); assert.equal(first.getRange('B1').getCellData().richText, undefined)
    book.redo(); assert.equal(first.getRange('B1').getCellData().richText[1].font.family, 'Arial')
  })

  test('empty and repeated style edits avoid history while command cancellation preserves source and selection', t => {
    const { studio, api, book, first } = runtime(t)
    first.getRange('A1').activate()
    const depth = history(studio), before = structuredClone(studio.getWorkbookModel(book.getId())), selection = studio.getSelectionState()
    assert.equal(first.getRange('A1').setRichTextStyle(0, 3, {}).changed, false); assert.deepEqual(history(studio), depth)
    const veto = api.addEvent(api.Event.BeforeCommandExecute, event => { if (event.id === module.FORMAT_SHEET_CELL_RICH_TEXT_COMMAND) event.cancel = true })
    assert.doesNotThrow(() => first.getRange('A1').setRichTextStyle(1, 3, { bold: true })); veto.dispose()
    assert.deepEqual(studio.getWorkbookModel(book.getId()), before); assert.deepEqual(studio.getSelectionState(), selection); assert.deepEqual(history(studio), depth)
    first.getRange('A1').setRichTextStyle(1, 3, { bold: true })
    const after = history(studio)
    assert.equal(first.getRange('A1').setRichTextStyle(1, 3, { bold: true }).changed, false); assert.deepEqual(history(studio), after)
  })

  test('explicit inactive sheet targets and complete merged ranges use their content owner', t => {
    const { studio, book, first, second } = runtime(t)
    second.getRange('C3').setValue('second')
    const selection = studio.getSelectionState()
    second.getRange('C3').setRichTextStyle(0, 2, { italic: true })
    assert.equal(book.getActiveSheet().getSheetId(), first.getSheetId()); assert.deepEqual(studio.getSelectionState(), selection)
    assert.equal(first.getRange('A1').getValue(), 'abcdef'); assert.equal(second.getRange('C3').getCellData().richText[0].font.italic, true)
    studio.commitWorkbook(book.getId(), 'merge fixture', model => { model.sheets[0].mergedRanges = [{ startRow: 0, endRow: 1, startCol: 0, endCol: 1 }] })
    assert.equal(first.getRange('A1:B2').setRichTextStyle(0, 1, { strike: true }).accepted, true)
    assert.equal(first.getRange('B2').getValue(), null)
    assert.throws(() => first.getRange('D1:E2').setRichTextStyle(0, 1, { bold: true }), /单个文本单元格/u)
  })

  test('true numeric, formula, surrogate, invalid-style and protected targets reject atomically', t => {
    const { studio, book, first } = runtime(t)
    first.getRange('D1').setValue(123); first.getRange('E1').setInputText('=1+2'); first.getRange('F1').setValue('A🙂B')
    const before = structuredClone(studio.getWorkbookModel(book.getId())), depth = history(studio)
    for (const run of [() => first.getRange('D1').setRichTextStyle(0, 1, { bold: true }),
      () => first.getRange('E1').setRichTextStyle(0, 1, { bold: true }), () => first.getRange('F1').setRichTextStyle(2, 3, { bold: true }),
      () => first.getRange('A1').setRichTextStyle(0, 1, { size: NaN }), () => first.getRange('A1').setRichTextStyle(0, 1, { fill: '#ff0000' })]) assert.throws(run)
    assert.deepEqual(studio.getWorkbookModel(book.getId()), before); assert.deepEqual(history(studio), depth)
    Object.defineProperty(studio, 'currentUserId', { value: 'remote', configurable: true })
    studio.commitWorkbook(book.getId(), 'protection fixture', model => {
      model.sheets[0].rangeProtectionRules = [{ id: 'locked', permissionId: 'locked', ownerUserId: 'remote', allowedUserIds: [],
        editState: 'onlyMe', viewState: 'othersCanView', description: '', ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }] }]
    })
    Object.defineProperty(studio, 'currentUserId', { value: 'local-user', configurable: true })
    const locked = history(studio)
    assert.throws(() => first.getRange('A1').setRichTextStyle(0, 1, { bold: true }), /权限/u); assert.deepEqual(history(studio), locked)
  })

  test('stale edit sessions keep their style drafts and cannot overwrite a later content change', t => {
    const { studio, api, book, first } = runtime(t), start = draft(module, book, first)
    first.getRange('A1').setRichTextStyle(0, 1, { bold: true })
    const before = structuredClone(first.getRange('A1').getCellData()), depth = history(studio)
    const operation = api.executeCommandSync(module.FORMAT_SHEET_CELL_INPUT_OPERATION, {
      unitId: book.getId(), sheetId: first.getSheetId(), row: 0, column: 0, input: start.value,
      session: start.session, editTrace: start.editTrace, inlineFormats: [], commandId: 'sheet.command.toggle-italic', selection: { start: 0, end: 1 },
    })
    assert.equal(operation.accepted, false); assert.deepEqual(operation.formats, [])
    assert.deepEqual(first.getRange('A1').getCellData(), before); assert.deepEqual(history(studio), depth)
  })
})
