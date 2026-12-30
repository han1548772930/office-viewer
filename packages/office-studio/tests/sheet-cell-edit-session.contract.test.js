import { describe, test, afterEach, beforeEach, vi } from 'vitest'
import assert from 'node:assert/strict'
import { createSheetCellEditSession, getSheetCellEditConflict, resolveSheetDate1904 } from '../src/features/sheet-workbench/sheet-cell-edit-session.ts'
import { replaceSheetCellInputSelection, sheetCellInputActionForKey, sheetCellNeedsMultilineEditor } from '../src/features/sheet-workbench/sheet-cell-edit-input.ts'
import { editSheetCellText, sheetCellInputText } from '../src/features/sheet-workbench/sheet-cell-edit.ts'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { applyExcelWorkbookView, toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { Window } from 'happy-dom'
import { createSheetCellNativeInputBridge } from '../src/features/sheet-workbench/sheet-cell-native-input.ts'

describe('cell edit session', () => {
  const number = (value = .125, pattern = '0.00%') => ({ value: String(value), rawValue: value, dataType: 'number', rawNumberFormat: pattern })
  const context = (cell = number(), overrides = {}) => ({ documentId: 'book-a', sheetId: 'sheet-a', key: 'A1', date1904: false, cell, ...overrides })
  const start = state => createSheetCellEditSession(state, { region: 'de-DE', currentYear: 2026 })

  test('date system inheritance respects explicit false overrides and the default 1900 system', () => {
    assert.equal(resolveSheetDate1904(undefined, {}), false)
    assert.equal(resolveSheetDate1904({}, { date1904: true }), true)
    assert.equal(resolveSheetDate1904({ date1904: false }, { date1904: true }), false)
    assert.equal(resolveSheetDate1904({ date1904: true }, { date1904: false }), true)
  })

  test('the editor captures its owner, regional settings and source before external cell mutation', () => {
    const cell = number()
    const state = context(cell)
    const session = start(state)
    cell.rawValue = .5
    cell.value = '.5'
    assert.equal(session.region, 'de-DE')
    assert.equal(session.currentYear, 2026)
    assert.equal(session.source.value, .125)
    assert.equal(getSheetCellEditConflict(session, state), 'content')
  })

  test('a draft cannot commit into a different document, sheet, cell or date system', () => {
    const state = context()
    const session = start(state)
    assert.equal(getSheetCellEditConflict(session, { ...state, key: 'a1' }), undefined)
    for (const [changes, expected] of [
      [{ documentId: 'book-b' }, 'document'], [{ documentId: undefined }, 'document'],
      [{ sheetId: 'sheet-b' }, 'sheet'], [{ key: 'B1' }, 'cell'], [{ date1904: true }, 'date-system'],
    ]) assert.equal(getSheetCellEditConflict(session, { ...state, ...changes }), expected)
  })

  test('source value, explicit text edits and value-type changes conflict even when a stale display matches', () => {
    const state = context()
    const session = start(state)
    for (const cell of [
      { ...state.cell, rawValue: .5 }, { ...state.cell, value: '50%' },
      { ...state.cell, dataType: 'text' }, { ...state.cell, formula: '=A2/100' }, undefined,
    ]) assert.equal(getSheetCellEditConflict(session, { ...state, cell }), 'content')
    assert.equal(getSheetCellEditConflict(session, { ...state, cell: { ...state.cell, dataType: 'n' } }), undefined)
    const text = context({ value: '0125', rawValue: '0125', dataType: 'text' })
    assert.equal(getSheetCellEditConflict(start(text), { ...text, cell: { ...text.cell, dataType: 'force_string' } }), 'content')
  })

  test('number-format edits conflict but unrelated visual changes and presentation refreshes remain safe', () => {
    const state = context()
    const session = start(state)
    assert.equal(getSheetCellEditConflict(session, { ...state, cell: { ...state.cell, rawNumberFormat: '0.000%' } }), 'number-format')
    assert.equal(getSheetCellEditConflict(session, { ...state, cell: { ...state.cell, color: '#ff0000', background: '#ffffff', bold: true,
      fontFamily: 'Arial', fontSize: 14, displayValue: '12,50 %', cachedValue: 'irrelevant' } }), undefined)
  })

  test('formula recalculation can update cached values and types without invalidating a changed formula draft', () => {
    const state = context({ ...number(12.5, '0.00'), formula: '=SUM(B1:B2)', cachedValue: '12.50', cachedDataType: 'number' })
    const session = start(state)
    const recalculated = { ...state.cell, rawValue: null, value: '', dataType: 'error', cachedDataType: 'error', cachedValue: '#DIV/0!', displayValue: '#DIV/0!' }
    assert.equal(getSheetCellEditConflict(session, { ...state, cell: recalculated }), undefined)
    assert.equal(getSheetCellEditConflict(session, { ...state, cell: { ...recalculated, formula: '=SUM(C1:C2)' } }), 'content')
    assert.equal(getSheetCellEditConflict(session, { ...state, cell: { ...recalculated, rawNumberFormat: '0%' } }), 'number-format')
  })

  test('absent blank cells and explicitly styled blanks share a baseline while empty text remains distinct', () => {
    const state = { ...context(), cell: undefined }
    const session = start(state)
    assert.equal(getSheetCellEditConflict(session, { ...state, cell: { value: '', color: '#ff0000' } }), undefined)
    assert.equal(getSheetCellEditConflict(session, { ...state, cell: { value: '', rawValue: null, dataType: 'blank' } }), undefined)
    assert.equal(getSheetCellEditConflict(session, { ...state, cell: { value: '', rawValue: '', dataType: 'text' } }), 'content')
    assert.equal(getSheetCellEditConflict(session, { ...state, cell: { value: '', rawNumberFormat: '@' } }), 'number-format')
  })

  test('each editing session has an independent identity and captures rich-run data by value', () => {
    const richText = [{ id: 'one', text: 'ab', font: { bold: true }, vendor: { keep: true } }, { id: 'marker', text: '' }]
    const state = context({ value: 'ab', rawValue: 'ab', dataType: 'text', richText })
    const session = start(state), next = start(state)
    assert.equal(typeof session.sessionId, 'string'); assert.notEqual(session.sessionId, next.sessionId)
    richText[0].vendor.keep = false
    assert.equal(session.source.richText[0].vendor.keep, true)
    assert.equal(getSheetCellEditConflict(session, state), 'rich-text')
  })

  test('same-text run IDs, styles, links, markers and extensions conflict without rejecting unrelated cell visuals', () => {
    const cell = { value: 'ab', rawValue: 'ab', dataType: 'text', richText: [
      { id: 'one', text: 'ab', font: { bold: true }, hyperlink: 'https://example.test', vendor: { kind: 1 } },
      { id: 'marker', text: '', vendor: { keep: true } },
    ] }
    const state = context(cell), session = start(state)
    for (const change of [runs => { runs[0].id = 'new' }, runs => { runs[0].font.bold = false },
      runs => { runs[0].hyperlink = 'https://other.test' }, runs => { runs[0].vendor.kind = 2 },
      runs => { runs[1].vendor.keep = false }, runs => { runs.pop() }]) {
      const richText = JSON.parse(JSON.stringify(cell.richText)); change(richText)
      assert.equal(getSheetCellEditConflict(session, { ...state, cell: { ...cell, richText } }), 'rich-text')
    }
    assert.equal(getSheetCellEditConflict(session, { ...state, cell: { ...cell, background: '#334455', bold: false } }), undefined)
  })

  test('legacy sessions without a rich snapshot retain the prior compatibility conflict contract', () => {
    const cell = { value: 'ab', rawValue: 'ab', dataType: 'text', richText: [{ id: 'one', text: 'ab', font: { bold: true } }] }
    const state = context(cell), current = start(state)
    const { sessionId: _id, ...legacy } = current
    const { richText: _rich, ...source } = current.source
    legacy.source = source
    cell.richText[0].font.bold = false
    assert.equal(getSheetCellEditConflict(legacy, state), undefined)
    assert.equal(getSheetCellEditConflict(current, state), 'rich-text')
  })
})

describe('cell edit input', () => {
  test('a line break replaces exactly the selected UTF-16 text and returns the next native caret', () => {
    const replacement = replaceSheetCellInputSelection('甲👩🏽‍💻乙丙', '\n', { start: 1, end: 8 })
    assert.deepEqual(replacement, { value: '甲\n乙丙', selection: { start: 2, end: 2 } })
    assert.deepEqual(replaceSheetCellInputSelection('a\nb', '\n', { start: 2, end: 2 }), {
      value: 'a\n\nb', selection: { start: 3, end: 3 },
    })
  })

  test('editor paste normalizes Office line endings without splitting one cell into a grid', () => {
    const replacement = replaceSheetCellInputSelection('head tail', 'a\tb\r\nc\rd\n', { start: 5, end: 9 })
    assert.equal(replacement.value, 'head a\tb\nc\nd\n')
    assert.deepEqual(replacement.selection, { start: 13, end: 13 })
    assert.deepEqual(replaceSheetCellInputSelection('value', '', { start: 1, end: 4 }), {
      value: 've', selection: { start: 1, end: 1 },
    })
  })

  test('native selection bounds are clamped and reversed selections retain the same replacement meaning', () => {
    assert.deepEqual(replaceSheetCellInputSelection('abcd', '中', { start: 3.8, end: 1.2 }), {
      value: 'a中d', selection: { start: 2, end: 2 },
    })
    assert.equal(replaceSheetCellInputSelection('abcd', '\n', { start: -2, end: 100 }).value, '\n')
    assert.equal(replaceSheetCellInputSelection('abcd', '\n', { start: NaN, end: Infinity }).value, 'abcd\n')
    assert.equal(replaceSheetCellInputSelection('abcd', '\n').value, 'abcd\n')
  })

  test('Alt+Enter, commit in place and directional commits have distinct actions', () => {
    for (const [event, action] of [
      [{ key: 'Enter', altKey: true }, 'line-break'], [{ key: 'Enter', altKey: true, shiftKey: true }, 'line-break'],
      [{ key: 'Enter', ctrlKey: true }, 'commit'], [{ key: 'Enter', metaKey: true }, 'commit'],
      [{ key: 'Enter', ctrlKey: true, shiftKey: true }, 'commit-array'],
      [{ key: 'Enter' }, 'next-row'], [{ key: 'Enter', shiftKey: true }, 'previous-row'],
      [{ key: 'Tab' }, 'next-column'], [{ key: 'Tab', shiftKey: true }, 'previous-column'],
      [{ key: 'Escape' }, 'cancel'],
    ]) assert.equal(sheetCellInputActionForKey(event), action)
    for (const event of [{ key: 'Tab', altKey: true }, { key: 'Tab', ctrlKey: true },
      { key: 'Enter', ctrlKey: true, altKey: true }, { key: 'ArrowDown' }, { key: 'z', ctrlKey: true }]) {
      assert.equal(sheetCellInputActionForKey(event), 'native')
    }
    for (const [key, action] of [['ArrowDown', 'next-row'], ['ArrowUp', 'previous-row'],
      ['ArrowRight', 'next-column'], ['ArrowLeft', 'previous-column']]) {
      assert.equal(sheetCellInputActionForKey({ key }, false, true), action)
      assert.equal(sheetCellInputActionForKey({ key, shiftKey: true }, false, true), 'native')
      assert.equal(sheetCellInputActionForKey({ key, ctrlKey: true }, false, true), 'native')
      assert.equal(sheetCellInputActionForKey({ key, altKey: true }, false, true), 'native')
      assert.equal(sheetCellInputActionForKey({ key }, true, true), 'native')
    }
  })

  test('local and native IME states suppress grid actions without blocking native composition', () => {
    for (const key of ['Enter', 'Tab', 'Escape']) {
      assert.equal(sheetCellInputActionForKey({ key, altKey: true }, true), 'native')
      assert.equal(sheetCellInputActionForKey({ key, isComposing: true }), 'native')
      assert.equal(sheetCellInputActionForKey({ key, keyCode: 229 }), 'native')
    }
  })

  test('the multiline bridge follows explicit wrap strategy, legacy wrap and retained session state', () => {
    assert.equal(sheetCellNeedsMultilineEditor({ value: '', wrap: true }, ''), true)
    assert.equal(sheetCellNeedsMultilineEditor({ value: '', wrap: true, wrapStrategy: 'clip' }, ''), false)
    assert.equal(sheetCellNeedsMultilineEditor({ value: '', wrapStrategy: 'wrap' }, ''), true)
    assert.equal(sheetCellNeedsMultilineEditor(undefined, 'a\r\nb'), true)
    assert.equal(sheetCellNeedsMultilineEditor(undefined, 'a\rb'), true)
    assert.equal(sheetCellNeedsMultilineEditor(undefined, 'a', true), true)
    assert.equal(sheetCellNeedsMultilineEditor(undefined, 'a'), false)
  })

  test('multiline text keeps its raw value, formula distinction and format across model/view save and reopen', () => {
    const workbook = createBlankWorkbook()
    workbook.sheets[0].cells['0:0'] = createCell(0, 0, 'original')
    const view = toExcelWorkbookView(workbook)
    const draft = replaceSheetCellInputSelection('12.5%', '\n3', { start: 5, end: 5 }).value
    view.sheets[0].cells.A1 = editSheetCellText({ ...view.sheets[0].cells.A1, wrapStrategy: 'wrap', wrap: true }, draft)
    const model = applyExcelWorkbookView(workbook, view)
    assert.equal(model.sheets[0].cells['0:0'].value, '12.5%\n3')
    assert.equal(model.sheets[0].cells['0:0'].dataType, 'text')
    assert.equal(model.sheets[0].cells['0:0'].style.wrapStrategy, 'wrap')
    const reopened = toExcelWorkbookView(JSON.parse(JSON.stringify(model)))
    assert.equal(sheetCellInputText(reopened.sheets[0].cells.A1), draft)
    const formula = editSheetCellText(undefined, '=SUM(\nA1:B1\n)')
    assert.equal(formula.formula, '=SUM(\nA1:B1\n)')
    assert.equal(sheetCellInputText(formula), formula.formula)
  })
})

describe('cell native input', () => {
  let browser
  beforeEach(() => {
    browser = new Window()
    for (const name of ['HTMLInputElement', 'HTMLTextAreaElement', 'Event', 'InputEvent', 'KeyboardEvent', 'ClipboardEvent']) vi.stubGlobal(name, browser[name])
  })
  afterEach(() => { browser.close(); vi.unstubAllGlobals() })
  function fixture() {
    const element = browser.document.createElement('textarea'); browser.document.body.append(element)
    let sessionId = 'current', value = 'ababab'
    const events = [], bridge = createSheetCellNativeInputBridge({ host: 'cell', sessionId: () => sessionId,
      value: () => value, contains: element => browser.document.body.contains(element), emit: event => events.push(event) })
    for (const phase of ['compositionstart', 'compositionend', 'input']) element.addEventListener(phase, event => bridge.capture(event, phase))
    element.value = value; element.setSelectionRange(2, 4)
    return { element, bridge, events, session: id => { sessionId = id }, value: text => { value = text },
      composition: phase => element.dispatchEvent(new browser.CompositionEvent(phase, { bubbles: true, data: '' })) }
  }

  test('post-render reconciliation restores a canceled IME candidate in both the library value and native selection', () => {
    const f = fixture(); f.composition('compositionstart'); f.composition('compositionend')
    f.element.value = 'ab候选ab'
    f.bridge.reconcile(f.element, 'current', { start: 2, end: 4 })
    assert.equal(f.element.value, 'ababab'); assert.equal(f.element.selectionStart, 2); assert.equal(f.element.selectionEnd, 4)
    assert.deepEqual(f.events.filter(event => event.phase === 'input').map(event => event.value), ['ababab'])
    f.bridge.reconcile(f.element, 'current')
    assert.equal(f.events.filter(event => event.phase === 'input').length, 1)
  })

  test('a new composition retains its provisional candidate until that composition ends', () => {
    const f = fixture(); f.composition('compositionstart'); f.element.value = '新候选'
    f.bridge.reconcile(f.element, 'current')
    assert.equal(f.element.value, '新候选'); assert.equal(f.events.some(event => event.phase === 'input'), false)
  })

  test('queued corrections cannot write into a replaced session or a detached library control', () => {
    const f = fixture(); f.composition('compositionstart'); f.composition('compositionend')
    f.element.value = 'current draft'; f.session('replacement'); f.value('new host')
    f.bridge.reconcile(f.element, 'current'); assert.equal(f.element.value, 'current draft')
    f.session('current'); f.element.remove(); f.bridge.reconcile(f.element, 'current')
    assert.equal(f.element.value, 'current draft'); assert.equal(f.events.some(event => event.phase === 'input'), false)
  })
})
