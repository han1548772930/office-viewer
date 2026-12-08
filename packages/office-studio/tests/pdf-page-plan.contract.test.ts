import { expect, test } from 'vitest'
import { changePdfPages, type PdfPage, type PdfPageChange } from '../src/features/pdf/pdf-page-plan.ts'

const first: PdfPage = Object.freeze({ id: 'a', sourceIndex: 3, width: 612, height: 792, rotation: 90 })
const second: PdfPage = Object.freeze({ id: 'b', sourceIndex: 5, width: 420, height: 330, rotation: 0 })
const third: PdfPage = Object.freeze({ id: 'c', sourceIndex: 8, width: 720, height: 360, rotation: 270 })
const source = Object.freeze([first, second, third])

test('PDF blank pages insert at either end and default to the unrotated first paper size', () => {
  const before = changePdfPages(source, { type: 'insert', index: 0, id: 'blank' })
  expect(before[0]).toEqual({ id: 'blank', sourceIndex: null, width: 612, height: 792, rotation: 0 })
  expect(before[1]).toBe(first)
  expect(before[2]).toBe(second)
  expect(before[3]).toBe(third)

  const after = changePdfPages(source, { type: 'insert', index: 3, id: 'custom', width: 301.5 })
  expect(after[3]).toEqual({ id: 'custom', sourceIndex: null, width: 301.5, height: 792, rotation: 0 })
  expect(source).toEqual([first, second, third])
})

test('PDF moves use the final index and preserve page references and original source indices', () => {
  const unchanged = changePdfPages(source, { type: 'move', pageId: 'b', index: 1 })
  expect(unchanged).toBe(source)

  const forward = changePdfPages(source, { type: 'move', pageId: 'a', index: 2 })
  expect(forward.map(page => page.sourceIndex)).toEqual([5, 8, 3])
  expect(forward[2]).toBe(first)
  expect(forward[0]).toBe(second)
  expect(forward[1]).toBe(third)
  const backward = changePdfPages(forward, { type: 'move', pageId: 'a', index: 0 })
  expect(backward).toEqual(source)
})

test('PDF rotation wraps in both directions and updates only the selected page', () => {
  const clockwise = changePdfPages(source, { type: 'rotate', pageId: 'c', degrees: 90 })
  expect(clockwise[2]).toEqual({ ...third, rotation: 0 })
  expect(clockwise[0]).toBe(first)
  expect(clockwise[1]).toBe(second)
  const counterclockwise = changePdfPages(clockwise, { type: 'rotate', pageId: 'c', degrees: -90 })
  expect(counterclockwise[2]).toEqual(third)
  const halfTurn = changePdfPages(counterclockwise, { type: 'rotate', pageId: 'c', degrees: 180 })
  expect(halfTurn[2]).toEqual({ ...third, rotation: 90 })
  expect(third.rotation).toBe(270)
})

test('PDF deletion retains the other pages and rejects removal of the last page', () => {
  const two = changePdfPages(source, { type: 'delete', pageId: 'b' })
  expect(two[0]).toBe(first)
  expect(two[1]).toBe(third)
  const one = changePdfPages(two, { type: 'delete', pageId: 'a' })
  expect(one).toEqual([third])
  expect(() => changePdfPages(one, { type: 'delete', pageId: 'c' })).toThrow(/last PDF page/)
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
  for (const change of invalidChanges) expect(() => changePdfPages(source, change)).toThrow()
  expect(source).toEqual([first, second, third])
})

test('PDF page edits enforce the 4000-page limit and reject invalid source plans', () => {
  const full = Array.from({ length: 4000 }, (_, sourceIndex) => ({
    ...first, id: `page-${sourceIndex}`, sourceIndex,
  }))
  const insert: PdfPageChange = { type: 'insert', index: 0, id: 'blank' }
  expect(changePdfPages(full.slice(1), insert)).toHaveLength(4000)
  expect(() => changePdfPages(full, insert)).toThrow(/page limit/)
  expect(() => changePdfPages([...full, third], insert)).toThrow(/1 to 4000/)
  expect(() => changePdfPages([], insert)).toThrow(/1 to 4000/)
  expect(() => changePdfPages([first, first], insert)).toThrow(/Duplicate/)
  expect(() => changePdfPages([{ ...first, sourceIndex: -1 }], insert)).toThrow(/source page index/)
})
