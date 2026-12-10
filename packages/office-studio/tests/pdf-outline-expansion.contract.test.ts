import { expect, it } from 'vitest'
import { pdfOutlineAncestors, pdfOutlineExpanded } from '../src/features/pdf/pdf-outline-expansion.ts'

it('merges individual view choices with newly imported bookmark defaults', () => {
  const entries = [{ id: 'old', parentId: null, expanded: true }, { id: 'new', parentId: null, expanded: true }]
  expect(pdfOutlineExpanded(entries, new Map([['old', false]]))).toEqual(['new'])
  expect(entries[0]?.expanded).toBe(true)
})

it('resolves a moved selection by bookmark identity and terminates on broken parents or cycles', () => {
  const entries = new Map([['a', { id: 'a', parentId: 'b', expanded: false }], ['b', { id: 'b', parentId: 'a', expanded: false }]])
  expect(pdfOutlineAncestors(entries, 'a')).toEqual(['b'])
  entries.set('a', { id: 'a', parentId: 'missing', expanded: false })
  expect(pdfOutlineAncestors(entries, 'a')).toEqual([])
})
