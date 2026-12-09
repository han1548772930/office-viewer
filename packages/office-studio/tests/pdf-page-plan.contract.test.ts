import { expect, test } from 'vitest'
import { changePdfPages, type PdfPage, type PdfPageChange } from '../src/features/pdf/pdf-page-plan.ts'

const first: PdfPage = Object.freeze({ id: 'a', sourceIndex: 3, width: 612, height: 792, rotation: 90 })
const second: PdfPage = Object.freeze({ id: 'b', sourceIndex: 5, width: 420, height: 330, rotation: 0 })
const third: PdfPage = Object.freeze({ id: 'c', sourceIndex: 8, width: 720, height: 360, rotation: 270 })
const source = Object.freeze([first, second, third])

test('PDF blank pages inherit adjacent size, rotation and frame across insertion positions', () => {
  const before = changePdfPages(source, { type: 'insert', index: 0, id: 'blank' })
  expect(before[0]).toEqual({ id: 'blank', sourceIndex: null, width: 612, height: 792, rotation: 90, blankFrameSourceIndex: 3 })
  expect(before[1]).toBe(first)
  expect(before[2]).toBe(second)
  expect(before[3]).toBe(third)

  const appended = changePdfPages(source, { type: 'insert', index: 3, id: 'last' })
  expect(appended[3]).toEqual({ id: 'last', sourceIndex: null, width: 720, height: 360, rotation: 270, blankFrameSourceIndex: 8 })
  const explicitlyAdjacent = changePdfPages(source, { type: 'insert', index: 1, id: 'after-first', inheritFromPageId: 'a' })
  expect(explicitlyAdjacent[1]).toEqual({ id: 'after-first', sourceIndex: null, width: 612, height: 792, rotation: 90, blankFrameSourceIndex: 3 })
  const inheritedAgain = changePdfPages(explicitlyAdjacent, { type: 'insert', index: 1, id: 'blank-neighbor' })
  expect(inheritedAgain[1]).toEqual({ ...explicitlyAdjacent[1], id: 'blank-neighbor' })
  expect(() => changePdfPages(source, { type: 'insert', index: 1, id: 'distant', inheritFromPageId: 'c' })).toThrow(/adjacent page/)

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

test('PDF bulk page operations preserve stable page identities and make a single candidate plan', () => {
  const rotated = changePdfPages(source, { type: 'rotate-many', pageIds: ['a', 'c'], degrees: -90 })
  expect(rotated).toEqual([{ ...first, rotation: 0 }, second, { ...third, rotation: 180 }])
  expect(rotated[1]).toBe(second)
  const reordered = changePdfPages(rotated, { type: 'reorder', pageIds: ['c', 'b', 'a'] })
  expect(reordered).toEqual([rotated[2], rotated[1], rotated[0]])
  expect(changePdfPages(reordered, { type: 'reorder', pageIds: ['c', 'b', 'a'] })).toBe(reordered)
  expect(changePdfPages(reordered, { type: 'delete-many', pageIds: ['a', 'b'] })).toEqual([rotated[2]])
  expect(source).toEqual([first, second, third])
})

test('PDF bulk page operations reject duplicate, missing, and invalid IDs before changing a page', () => {
  expect(() => changePdfPages(source, { type: 'delete-many', pageIds: [] })).toThrow(/selection/)
  expect(() => changePdfPages(source, { type: 'delete-many', pageIds: ['a', 'b', 'c'] })).toThrow(/last PDF page/)
  expect(() => changePdfPages(source, { type: 'rotate-many', pageIds: ['b', 'b'], degrees: 90 })).toThrow(/Duplicate/)
  expect(() => changePdfPages(source, { type: 'rotate-many', pageIds: ['missing', 'c'], degrees: 90 })).toThrow(/does not exist/)
  expect(() => changePdfPages(source, { type: 'reorder', pageIds: ['a', 'c'] })).toThrow(/must include every page/)
  expect(() => changePdfPages(source, { type: 'reorder', pageIds: ['a', 'b', ''] })).toThrow(/Invalid PDF page ID/)
  expect(source).toEqual([first, second, third])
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
