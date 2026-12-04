import assert from 'node:assert/strict'
import { test } from 'vitest'
import { writerSnapshotBytes } from '../src/platform/wasm/snapshot-budget.ts'

// Drafts only; no runtime verification during implementation.
const budget = (input = 1024, working = 4096) => ({ maxInputBytes: input, maxWorkingBytes: working, maxOutputBytes: 1024 })
test('writer preflight counts the actual UTF-8 extent of multilingual JSON and lone surrogates', () => {
  for (const text of ['', 'ascii', 'é中文', '😀𝄞', '\ud800x\udc00', JSON.stringify({ title: '中文😀', text: '\ud800' })]) {
    assert.equal(writerSnapshotBytes(text, budget()), new TextEncoder().encode(text).byteLength)
  }
})
test('UTF-8 exhaustion is rejected even when the old UTF-16 length guard would accept it', () => {
  assert.equal(writerSnapshotBytes('中文😀', budget(10)), 10)
  assert.throws(() => writerSnapshotBytes('中文😀', budget(9)), error => error.code === 'WASM_MEMORY_LIMIT')
  assert.equal(writerSnapshotBytes('\ud800', budget(3)), 3)
  assert.throws(() => writerSnapshotBytes('\ud800', budget(2)), error => error.code === 'WASM_MEMORY_LIMIT')
})
test('known live strings, independent UTF-8 array and native bytes share the working budget', () => {
  assert.equal(writerSnapshotBytes('中文', budget(6, 16)), 6)
  assert.throws(() => writerSnapshotBytes('中文', budget(6, 15)), error => error.code === 'WASM_MEMORY_LIMIT')
  assert.equal(writerSnapshotBytes('中文', budget(6, 26), 5), 6)
  assert.throws(() => writerSnapshotBytes('中文', budget(6, 25), 5), error => error.code === 'WASM_MEMORY_LIMIT')
})
