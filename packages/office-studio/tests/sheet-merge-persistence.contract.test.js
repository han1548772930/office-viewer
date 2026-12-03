import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { normalizeSheetMergedRanges, sheetMergedRangeExtent } from '../src/domain/sheet-merges.ts'

let server, runtime
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  runtime = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })

test('canonical and public merge fields normalize without aliasing or enumerating sparse covered cells', () => {
  const input = [{ startRow: 998, endRow: 1005, startColumn: 18, endColumn: 29 }]
  const ranges = normalizeSheetMergedRanges(input)
  assert.deepEqual(ranges, [{ startRow: 998, endRow: 1005, startCol: 18, endCol: 29 }])
  assert.deepEqual(sheetMergedRangeExtent(ranges), { rows: 1006, columns: 30 })
  ranges[0].endRow = 1010
  assert.equal(input[0].endRow, 1005)
  assert.deepEqual(normalizeSheetMergedRanges([]), [])
})

test('invalid merge coordinates are rejected before cloning can erase non-finite values', () => {
  for (const value of [null, {}, 'B2:D4', [null], [{ startRow: 0, endRow: Infinity, startColumn: 0, endColumn: 1 }],
    [{ startRow: 0, endRow: 1, startColumn: -1, endColumn: 1 }],
    [{ startRow: 3, endRow: 2, startColumn: 0, endColumn: 1 }],
    [{ startRow: 0, endRow: 1_048_576, startColumn: 0, endColumn: 1 }]]) {
    assert.throws(() => normalizeSheetMergedRanges(value))
  }
})

test('internal and public reopen retain imported merges, their sparse owners and dimensions, including an explicit merge clear', () => {
  const studio = new runtime.OfficeStudio(), api = runtime.FOffice.newAPI(studio)
  try {
    const book = createBlankWorkbook(), sheet = book.sheets[0]
    book.id = 'merge-persistence'; sheet.rowCount = 1000; sheet.columnCount = 20
    sheet.mergedRanges = [{ startRow: 998, endRow: 1005, startCol: 18, endCol: 29 }]
    sheet.cells['998:18'] = createCell(998, 18, 'Sparse owner')
    const opened = api.createWorkbook(book), first = opened.getActiveSheet(), canonical = opened.save(), internal = opened.savePublicSnapshot()
    assert.deepEqual(canonical.sheets[0].mergedRanges, sheet.mergedRanges)
    const canonicalReopen = api.createWorkbook({ ...canonical, id: 'merge-internal-reopen' })
    assert.deepEqual(studio.getWorkbookModel(canonicalReopen.id).sheets[0].mergedRanges, sheet.mergedRanges)
    assert.deepEqual(internal.sheets[first.id].mergeData, [{ startRow: 998, endRow: 1005, startColumn: 18, endColumn: 29 }])
    const restored = api.createWorkbook({ ...internal, id: 'merge-public-reopen' })
    const model = studio.getWorkbookModel(restored.id).sheets[0]
    assert.deepEqual(model.mergedRanges, sheet.mergedRanges)
    assert.equal(model.rowCount, 1006); assert.equal(model.columnCount, 30); assert.equal(Object.keys(model.cells).length, 1)
    assert.equal(model.cells['998:18'].value, 'Sparse owner')
    const clearing = structuredClone(internal); clearing.id = 'merge-cleared'; clearing.sheets[first.id].mergeData = []
    const cleared = api.createWorkbook(clearing)
    assert.deepEqual(studio.getWorkbookModel(cleared.id).sheets[0].mergedRanges, [])
    assert.equal(studio.editor.history.units[restored.id].undo.length, 0)
  } finally { studio.dispose() }
})
