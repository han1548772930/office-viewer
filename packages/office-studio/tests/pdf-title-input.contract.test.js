import assert from 'node:assert/strict'
import { afterEach, test, vi } from 'vitest'
import { encodePdfTitle } from '../src/features/import-export/pdf/pdf-title-input.ts'

// Written only; execution belongs to the unified validation stage.
const budget = (input, working) => ({ maxInputBytes: input, maxWorkingBytes: working, maxOutputBytes: 1024 })
afterEach(() => vi.unstubAllGlobals())

test('title admission includes the JS string and two UTF-8 buffers before encoding', () => {
  assert.deepEqual([...encodePdfTitle('中文', budget(6, 16))], [0xe4, 0xb8, 0xad, 0xe6, 0x96, 0x87])
  let allocations = 0
  vi.stubGlobal('TextEncoder', class { encode() { allocations++; throw new Error('unexpected allocation') } })
  for (const value of [budget(5, 16), budget(6, 15)]) {
    assert.throws(() => encodePdfTitle('中文', value), error => error.code === 'WASM_MEMORY_LIMIT')
  }
  assert.throws(() => encodePdfTitle('\ud800', budget(6, 16)), error => error.code === 'EXPORT_INVALID_INPUT')
  assert.equal(allocations, 0)
})

test('encoding failure and unexpected byte count use stable errors without publishing input', () => {
  vi.stubGlobal('TextEncoder', class { encode() { throw new RangeError('allocation failure') } })
  assert.throws(() => encodePdfTitle('A', budget(1, 4)), error => error.code === 'WASM_MEMORY_LIMIT')
  vi.stubGlobal('TextEncoder', class { encode() { return new Uint8Array(0) } })
  assert.throws(() => encodePdfTitle('A', budget(1, 4)), error => error.code === 'WASM_PROTOCOL_MISMATCH')
})
