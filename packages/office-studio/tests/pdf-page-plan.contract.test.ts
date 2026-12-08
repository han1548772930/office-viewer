import assert from 'node:assert/strict'
import { test } from 'vitest'
import { changePdfPages, type PdfPage, type PdfPageChange } from '../src/features/pdf/pdf-page-plan.ts'

const first: PdfPage = Object.freeze({ id: 'a', sourceIndex: 3, width: 612, height: 792, rotation: 90 })
const second: PdfPage = Object.freeze({ id: 'b', sourceIndex: 5, width: 420, height: 330, rotation: 0 })
const third: PdfPage = Object.freeze({ id: 'c', sourceIndex: 8, width: 720, height: 360, rotation: 270 })
const source = Object.freeze([first, second, third])

test('PDF blank pages insert at either end and default to the unrotated first paper size', () => {
  const before = changePdfPages(source, { type: 'insert', index: 0, id: 'blank' })
  assert.deepEqual(before[0], { id: 'blank', sourceIndex: null, width: 612, height: 792, rotation: 0 })
  assert.equal(before[1], first)
  assert.equal(before[2], second)
  assert.equal(before[3], third)

  const after = changePdfPages(source, { type: 'insert', index: 3, id: 'custom', width: 301.5 })
  assert.deepEqual(after[3], { id: 'custom', sourceIndex: null, width: 301.5, height: 792, rotation: 0 })
  assert.deepEqual(source, [first, second, third])
})

test('PDF moves use the final index and preserve page references and original source indices', () => {
  const unchanged = changePdfPages(source, { type: 'move', pageId: 'b', index: 1 })
  assert.equal(unchanged, source)

  const forward = changePdfPages(source, { type: 'move', pageId: 'a', index: 2 })
  assert.deepEqual(forward.map(page => page.sourceIndex), [5, 8, 3])
  assert.equal(forward[2], first)
  assert.equal(forward[0], second)
  assert.equal(forward[1], third)
  const backward = changePdfPages(forward, { type: 'move', pageId: 'a', index: 0 })
  assert.deepEqual(backward, source)
})

test('PDF rotation wraps in both directions and updates only the selected page', () => {
  const clockwise = changePdfPages(source, { type: 'rotate', pageId: 'c', degrees: 90 })
  assert.deepEqual(clockwise[2], { ...third, rotation: 0 })
  assert.equal(clockwise[0], first)
  assert.equal(clockwise[1], second)
  const counterclockwise = changePdfPages(clockwise, { type: 'rotate', pageId: 'c', degrees: -90 })
  assert.deepEqual(counterclockwise[2], third)
  const halfTurn = changePdfPages(counterclockwise, { type: 'rotate', pageId: 'c', degrees: 180 })
  assert.deepEqual(halfTurn[2], { ...third, rotation: 90 })
  assert.equal(third.rotation, 270)
})

test('PDF deletion retains the other pages and rejects removal of the last page', () => {
  const two = changePdfPages(source, { type: 'delete', pageId: 'b' })
  assert.equal(two[0], first)
  assert.equal(two[1], third)
  const one = changePdfPages(two, { type: 'delete', pageId: 'a' })
  assert.deepEqual(one, [third])
  assert.throws(() => changePdfPages(one, { type: 'delete', pageId: 'c' }), /last PDF page/)
})

test('PDF page edits reject invalid IDs, indices, dimensions, and rotations', () => {
  const invalidChanges: PdfPageChange[] = [
    { type: 'insert', index: 0, id: ' ' },
    { type: 'insert', index: 0, id: 'a' },
    { type: 'insert', index: 0, id: 'blank', width: Infinity },
    { type: 'insert', index: 0, id: 'blank', height: 0 },
    { type: 'insert', index: 4, id: 'blank' },
    { type: 'insert', index: 1.5, id: 'blank' },
    { type: 'move', pageId: 'b', index: -1 },
    { type: 'move', pageId: 'b', index: 3 },
    { type: 'move', pageId: 'b', index: NaN },
    { type: 'delete', pageId: '' },
    { type: 'delete', pageId: 'missing' },
    { type: 'rotate', pageId: 'a', degrees: 45 } as unknown as PdfPageChange,
  ]
  for (const change of invalidChanges) assert.throws(() => changePdfPages(source, change))
  assert.deepEqual(source, [first, second, third])
})

test('PDF page edits enforce the 4000-page limit and reject invalid source plans', () => {
  const full = Array.from({ length: 4000 }, (_, sourceIndex) => ({
    ...first, id: `page-${sourceIndex}`, sourceIndex,
  }))
  const insert: PdfPageChange = { type: 'insert', index: 0, id: 'blank' }
  assert.equal(changePdfPages(full.slice(1), insert).length, 4000)
  assert.throws(() => changePdfPages(full, insert), /page limit/)
  assert.throws(() => changePdfPages([...full, third], insert), /1 to 4000/)
  assert.throws(() => changePdfPages([], insert), /1 to 4000/)
  assert.throws(() => changePdfPages([first, first], insert), /Duplicate/)
  assert.throws(() => changePdfPages([{ ...first, sourceIndex: -1 }], insert), /source page index/)
})
