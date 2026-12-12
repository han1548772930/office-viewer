import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetDialogOffset } from '../src/components/spreadsheet/use-sheet-dialog-drag.ts'

test('modeless Sheets title drags clamp all edges and retain the previous translation', () => {
  const bounds = { left: 250, top: 120, width: 400, height: 300 }, viewport = { width: 900, height: 600 }
  const origin = { x: 30, y: -10 }
  assert.deepEqual(sheetDialogOffset(origin, { x: 20, y: 10 }, bounds, viewport), { x: 50, y: 0 })
  assert.deepEqual(sheetDialogOffset(origin, { x: -300, y: -400 }, bounds, viewport), { x: -220, y: -130 })
  assert.deepEqual(sheetDialogOffset(origin, { x: 600, y: 500 }, bounds, viewport), { x: 280, y: 170 })
  assert.deepEqual(sheetDialogOffset(origin, { x: 0, y: 0 }, bounds, { width: 300, height: 200 }), { x: -220, y: -130 })
})
