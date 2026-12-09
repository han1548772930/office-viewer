import { describe, expect, test } from 'vitest'
import { MAX_PDF_PARAGRAPH_BLOCKS, normalizePdfStructuredContent, type PdfListContent, type PdfListItem } from '../src/features/pdf/pdf-structured-content.ts'
import { enterPdfListItem, movePdfListItem, pdfListItemLevelRange, removePdfListItem, setPdfListItemLevel,
  setPdfListItemParagraph, splitPdfTextRecord, updatePdfRecord } from '../src/features/pdf/pdf-structured-records.ts'

describe('PDF paragraph and list split records', () => {
  test('splitting a selected range preserves the source identity, local styles, and surrounding records', () => {
    const records = [
      { id: 'before', text: 'Before' },
      { id: 'current', text: 'Hello removed world', style: { spacingAfter: 6 }, textStyle: { bold: true } },
      { id: 'after', text: 'After' },
    ]
    const next = splitPdfTextRecord(records, 'current', 5, 13)
    expect(next.id).not.toBe('current')
    expect(next.records.map(record => record.text)).toEqual(['Before', 'Hello', ' world', 'After'])
    expect(next.records[1]).toMatchObject({ id: 'current', style: { spacingAfter: 6 }, textStyle: { bold: true } })
    expect(next.records[2]).toMatchObject({ id: next.id, style: { spacingAfter: 6 }, textStyle: { bold: true } })
    expect(records[1]?.text).toBe('Hello removed world')
    expect(next.records[0]).toBe(records[0])
    expect(next.records[3]).toBe(records[2])
  })

  test('list splitting preserves nested levels and permits an empty trailing item', () => {
    const body: PdfListContent = { kind: 'list', listKind: 'ordered', preset: 'orderedMultilevel', startNumber: 2, items: [
      { id: 'parent', text: 'Parent', level: 0 },
      { id: 'child', text: 'Child', level: 1, textStyle: { italic: true } },
      { id: 'grandchild', text: 'Grandchild', level: 2 },
      { id: 'tail', text: 'Tail', level: 0 },
    ] }
    const next = splitPdfTextRecord(body.items, 'child', 5, 5, 'item')
    expect(next.records.map(item => [item.id, item.level, item.text])).toEqual([
      ['parent', 0, 'Parent'], ['child', 1, 'Child'], [next.id, 1, ''], ['grandchild', 2, 'Grandchild'], ['tail', 0, 'Tail'],
    ])
    expect(normalizePdfStructuredContent({ ...body, items: next.records })).toMatchObject({ startNumber: 2, items: next.records })
    expect(next.records[2]?.textStyle).toEqual({ italic: true })
  })

  test('UTF-16 selections preserve complete non-BMP characters and reject stale or invalid offsets', () => {
    const records = [{ id: 'emoji', text: 'A😀B' }]
    expect(splitPdfTextRecord(records, 'emoji', 3).records.map(record => record.text)).toEqual(['A😀', 'B'])
    expect(() => splitPdfTextRecord(records, 'emoji', 2)).toThrow(/selection/)
    expect(() => splitPdfTextRecord(records, 'emoji', 1, 2)).toThrow(/selection/)
    expect(() => splitPdfTextRecord(records, 'emoji', -1)).toThrow(/selection/)
    expect(() => splitPdfTextRecord(records, 'emoji', 0, 5)).toThrow(/selection/)
    expect(() => splitPdfTextRecord(records, 'emoji', 3, 1)).toThrow(/selection/)
    expect(() => splitPdfTextRecord(records, 'missing', 0)).toThrow(/no longer exists/)
    const full = Array.from({ length: MAX_PDF_PARAGRAPH_BLOCKS }, (_, index) => ({ id: `p-${index}`, text: '' }))
    expect(() => splitPdfTextRecord(full, 'p-0', 0)).toThrow(/limit/)
    expect(full).toHaveLength(MAX_PDF_PARAGRAPH_BLOCKS)
  })

  test('record callbacks cannot silently retarget stable identities', () => {
    const records = [{ id: 'first', text: 'First' }, { id: 'second', text: 'Second' }]
    expect(() => updatePdfRecord(records, 'first', record => ({ ...record, id: 'second' }))).toThrow(/identity/)
    expect(records.map(record => record.id)).toEqual(['first', 'second'])
  })
})

describe('PDF list exit and ordinary paragraphs', () => {
  const body = (items: readonly PdfListItem[]): PdfListContent => ({
    kind: 'list', listKind: 'ordered', preset: 'orderedMultilevel', startNumber: 7, items,
  })

  test('empty Enter lowers one level then exits in place, preserving styles and promoting descendants', () => {
    const items = [
      { id: 'parent', text: 'Parent', level: 0 },
      { id: 'empty', text: '', level: 1, style: { spacingAfter: 6 }, textStyle: { bold: true } },
      { id: 'child', text: 'Child', level: 2 },
      { id: 'grandchild', text: 'Grandchild', level: 3 },
      { id: 'next', text: 'Next', level: 0 },
    ]
    const lowered = enterPdfListItem(items, 'empty', 0)
    expect(lowered.id).toBe('empty')
    expect(lowered.records.map(item => item.level)).toEqual([0, 0, 1, 2, 0])
    const exited = enterPdfListItem(lowered.records, 'empty', 0)
    expect(exited.id).toBe('empty')
    expect(exited.records).toHaveLength(items.length)
    expect(exited.records[1]).toEqual({ ...items[1], level: 0, paragraph: true })
    expect(exited.records.map(item => item.level)).toEqual([0, 0, 0, 1, 0])
    expect(normalizePdfStructuredContent(body(exited.records))).toMatchObject({ startNumber: 7, items: exited.records })
    expect(items[1]!.level).toBe(1)
    expect(() => enterPdfListItem(items, 'empty', 1)).toThrow(/selection/)
  })

  test('ordinary Enter splits without reactivating the list and root toggles preserve root numbering metadata', () => {
    const ordinary = [{ id: 'plain', text: 'A😀B', level: 0, paragraph: true }]
    const next = enterPdfListItem(ordinary, 'plain', 3)
    expect(next.records.map(item => [item.text, item.level, item.paragraph])).toEqual([
      ['A😀', 0, true], ['B', 0, true],
    ])
    const restored = setPdfListItemParagraph(next.records, 'plain', false)
    expect(restored[0]).not.toHaveProperty('paragraph')
    expect(restored[1]).toMatchObject({ paragraph: true })
    expect(setPdfListItemParagraph(restored, 'plain', false)).toBe(restored)
    expect(() => enterPdfListItem(ordinary, 'plain', 2)).toThrow(/selection/)
    const full = Array.from({ length: MAX_PDF_PARAGRAPH_BLOCKS }, (_, index) => ({ id: `item-${index}`, text: '', level: 0 }))
    expect(enterPdfListItem(full, 'item-0', 0).records).toHaveLength(MAX_PDF_PARAGRAPH_BLOCKS)
  })

  test('ordinary paragraphs are hierarchy boundaries and root moves retain neighboring subtrees', () => {
    const items = [
      { id: 'first', text: 'First', level: 0 }, { id: 'child', text: 'Child', level: 1 },
      { id: 'plain', text: 'Plain', level: 0, paragraph: true },
      { id: 'last', text: 'Last', level: 0 }, { id: 'last-child', text: 'Last child', level: 1 },
    ]
    expect(pdfListItemLevelRange(items, 2)).toEqual({ min: 0, max: 0 })
    expect(pdfListItemLevelRange(items, 3).max).toBe(0)
    expect(() => setPdfListItemLevel(items, 'last', 1)).toThrow(/level/)
    expect(() => setPdfListItemParagraph(items, 'child', true)).toThrow(/level/)
    const moved = movePdfListItem(items, 'plain', -1)
    expect(moved.map(item => item.id)).toEqual(['plain', 'first', 'child', 'last', 'last-child'])
    expect(normalizePdfStructuredContent(body(moved))).toMatchObject({ items: moved })
    const deleted = removePdfListItem(items, 'plain')
    expect(deleted.map(item => item.level)).toEqual([0, 1, 0, 1])
    expect(normalizePdfStructuredContent(body(deleted))).toMatchObject({ items: deleted })
    expect(() => normalizePdfStructuredContent(body([
      items[2]!, { id: 'orphan', text: 'Orphan', level: 1 },
    ]))).toThrow(/parent/)
    expect(() => normalizePdfStructuredContent(body([{ ...items[2]!, level: 1 }]))).toThrow(/level zero/)
  })

  test('legacy and explicit false snapshots retain their old canonical shape', () => {
    const legacy = body([{ id: 'first', text: 'First', level: 0 }])
    expect(normalizePdfStructuredContent(legacy)).toEqual(legacy)
    expect(normalizePdfStructuredContent(body([{ ...legacy.items[0]!, paragraph: false }]))).toEqual(legacy)
    expect(() => normalizePdfStructuredContent(body([
      { ...legacy.items[0]!, paragraph: 'true' as unknown as boolean },
    ]))).toThrow(/marker/)
  })
})
