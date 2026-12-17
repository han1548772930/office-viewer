import assert from 'node:assert/strict'
import { test } from 'vitest'
import { isOfficeKind, OfficeKinds } from '../src/domain/model.ts'

test('editor and sync kinds preserve their serialized names and reject coercible input', () => {
  assert.deepEqual(OfficeKinds, { Workbook: 'workbook', Document: 'document' })
  for (const kind of Object.values(OfficeKinds)) assert.equal(isOfficeKind(kind), true)
  for (const other of [undefined, null, '', 'Workbook', 'pdf', 'constructor', ['workbook'], { toString: () => 'document' }]) {
    assert.equal(isOfficeKind(other), false)
  }
})
