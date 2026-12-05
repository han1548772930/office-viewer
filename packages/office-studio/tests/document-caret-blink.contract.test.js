import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createDocumentCaretBlink } from '../src/features/document/controllers/document-caret-blink.ts'

test('caret timing stops outside an editable caret and rejects callbacks from previous focus owners', () => {
  const live = new Map(), callbacks = []
  let handle = 0, draws = 0
  const clock = {
    setInterval(callback, delay) {
      assert.equal(delay, 530)
      callbacks.push(callback)
      live.set(++handle, callback)
      return handle
    },
    clearInterval(id) { live.delete(id) },
  }
  const caret = createDocumentCaretBlink(() => draws++, clock)
  caret.setEnabled(false)
  assert.equal(live.size, 0)
  caret.setEnabled(true)
  caret.setEnabled(true)
  assert.equal(live.size, 1)
  callbacks[0]()
  assert.equal(draws, 1)
  caret.setEnabled(false)
  assert.equal(live.size, 0)
  callbacks[0]()
  assert.equal(draws, 1)
  caret.setEnabled(true)
  callbacks[0]()
  callbacks[1]()
  assert.equal(draws, 2)
  caret.dispose()
  caret.dispose()
  caret.setEnabled(true)
  callbacks[1]()
  assert.equal(live.size, 0)
  assert.equal(draws, 2)
})
