import assert from 'node:assert/strict'
import { afterEach, beforeEach, test, vi } from 'vitest'
import { Window } from 'happy-dom'
import { createSheetCellNativeInputBridge } from '../src/features/sheet-workbench/sheet-cell-native-input.ts'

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
