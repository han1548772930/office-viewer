import { describe, expect, test } from 'vitest'
import { MAX_PDF_PARAGRAPH_BLOCKS, normalizePdfStructuredContent, type PdfListContent, type PdfListItem } from '../src/features/pdf/pdf-structured-content.ts'
import { deletePdfListItemBoundary, deletePdfTextRecordBoundary, enterPdfListItem, enterPdfTextRecord, movePdfListItem, pdfListItemLevelRange, removePdfListItem, setPdfListItemLevel,
  setPdfListItemParagraph, splitPdfTextRecord, updatePdfRecord } from '../src/features/pdf/pdf-structured-records.ts'

describe('PDF paragraph and list split records', () => {
  test('empty explicit lists outdent and exit on Enter without changing durable identity', () => {
    const records = [{ id: 'listed', text: '', list: { kind: 'ordered' as const, preset: 'orderedDecimalDot' as const, level: 1 } },
      { id: 'next', text: 'Next' }]
    const outdent = enterPdfTextRecord(records, 'listed', 0, 0)
    expect(outdent).toMatchObject({ id: 'listed', records: [{ id: 'listed', list: { level: 0 } }, { id: 'next' }] })
    const exit = enterPdfTextRecord(outdent.records, 'listed', 0, 0)
    expect(exit.records[0]).toMatchObject({ id: 'listed', text: '', list: null })
    expect(exit.records[1]).toBe(records[1])
    expect(records[0]!.list?.level).toBe(1)
  })

  test('Backspace outdents explicit lists before joining source text and retains null overrides', () => {
    const records = [{ id: 'previous', text: 'Left' }, { id: 'listed', text: 'Right',
      list: { kind: 'unordered' as const, preset: 'unorderedSquare' as const, level: 1 } }]
    const first = deletePdfTextRecordBoundary(records, 'listed', 'backward', 0)!
    expect(first).toMatchObject({ id: 'listed', offset: 0, records: [{ text: 'Left' }, { text: 'Right', list: { level: 0 } }] })
    const second = deletePdfTextRecordBoundary(first.records, 'listed', 'backward', 0)!
    expect(second.records[1]).toMatchObject({ id: 'listed', text: 'Right', list: null })
    const joined = deletePdfTextRecordBoundary(second.records, 'listed', 'backward', 0)!
    expect(joined).toMatchObject({ id: 'previous', offset: 4, records: [{ id: 'previous', text: 'LeftRight' }] })
    const legacy = [{ id: 'plain', text: '', level: 0, list: null }, { id: 'after', text: 'After', level: 0 }]
    const split = enterPdfListItem(legacy, 'plain', 0, 0)
    expect(split.id).not.toBe('plain')
    expect(split.records).toHaveLength(3)
    expect(split.records[0]).toMatchObject({ id: 'plain', list: null })
  })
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

describe('PDF record boundary deletion', () => {
  test('Backspace and Delete retain the left identity, UTF-16 join and compatible local formatting', () => {
    const records = [
      { id: 'left', text: 'A😀', style: { spacingAfter: 6 }, textStyle: { bold: false, fill: '#369' } },
      { id: 'right', text: 'B', style: { spacingAfter: 12 }, textStyle: { bold: false, fill: [.2, .4, .6] } },
      { id: 'tail', text: 'Tail' },
    ]
    const backward = deletePdfTextRecordBoundary(records, 'right', 'backward', 0)!
    const forward = deletePdfTextRecordBoundary(records, 'left', 'forward', 3)!
    expect(backward).toEqual(forward)
    expect(backward).toMatchObject({ id: 'left', offset: 3, records: [
      { id: 'left', text: 'A😀B', style: { spacingAfter: 6 }, textStyle: { bold: false, fill: [.2, .4, .6] } },
      { id: 'tail', text: 'Tail' },
    ] })
    expect(backward.records[1]).toBe(records[2])
    expect(records.map(record => record.text)).toEqual(['A😀', 'B', 'Tail'])
  })

  test('empty records retain the nonempty neighbor typography and outside boundaries do nothing', () => {
    const records = [
      { id: 'left', text: '', textStyle: { bold: true } },
      { id: 'right', text: 'A😀B', style: { align: 'right' as const }, textStyle: { italic: true } },
    ]
    const next = deletePdfTextRecordBoundary(records, 'left', 'forward', 0)!
    expect(next).toMatchObject({ id: 'left', offset: 0, records: [{ id: 'left', text: 'A😀B', style: { align: 'right' }, textStyle: { italic: true } }] })
    expect(deletePdfTextRecordBoundary(records, 'left', 'backward', 0)).toBeNull()
    expect(deletePdfTextRecordBoundary(records, 'right', 'forward', 4)).toBeNull()
    expect(deletePdfTextRecordBoundary(records, 'right', 'backward', 3)).toBeNull()
    expect(deletePdfTextRecordBoundary(records, 'right', 'backward', 0, 1)).toBeNull()
    expect(() => deletePdfTextRecordBoundary(records, 'right', 'backward', 2)).toThrow(/selection/)
    expect(() => deletePdfTextRecordBoundary(records, 'right', 'forward', 3, 5)).toThrow(/selection/)
    expect(() => deletePdfTextRecordBoundary(records, 'right', 'backward', Number.NaN)).toThrow(/selection/)
    expect(() => deletePdfTextRecordBoundary(records, 'missing', 'forward', 0)).toThrow(/no longer exists/)
    expect(() => deletePdfTextRecordBoundary(records, 'left', 'left' as 'backward', 0)).toThrow(/direction/)
  })

  test('distinct nonempty styles become durable runs while UTF-8 overflow leaves both records intact', () => {
    const records = [{ id: 'left', text: 'First', textStyle: { bold: true } }, { id: 'right', text: 'Second', textStyle: { bold: false } }]
    expect(deletePdfTextRecordBoundary(records, 'right', 'backward', 0)?.records[0]).toMatchObject({ text: 'FirstSecond', textRuns: [
      { start: 0, end: 5, textStyle: { bold: true } }, { start: 5, end: 11, textStyle: { bold: false } },
    ] })
    expect(records.map(record => record.text)).toEqual(['First', 'Second'])
    const inherited = [{ id: 'left', text: 'First' }, { id: 'right', text: 'Second', textStyle: { bold: false } }]
    expect(deletePdfTextRecordBoundary(inherited, 'left', 'forward', 5)?.records[0]).toMatchObject({ textRuns: [
      { start: 0, end: 5, textStyle: undefined }, { start: 5, end: 11, textStyle: { bold: false } },
    ] })
    const oversized = [{ id: 'left', text: '字'.repeat(11_000) }, { id: 'right', text: '字'.repeat(11_000) }]
    expect(() => deletePdfTextRecordBoundary(oversized, 'right', 'backward', 0)).toThrow(/text limit/)
    expect(oversized).toHaveLength(2)
  })

  test('Backspace resets empty center alignment then leading indentation before a merge', () => {
    const records = [{ id: 'first', text: 'First' }, { id: 'current', text: '',
      style: { align: 'center' as const, indent: 12, firstLineIndent: 6, rightIndent: 5, spacingAfter: 8 }, textStyle: { bold: true } }]
    const centered = deletePdfTextRecordBoundary(records, 'current', 'backward', 0)!
    expect(centered).toMatchObject({ id: 'current', offset: 0, records: [{}, { style: { align: 'left', indent: 12, firstLineIndent: 6 } }] })
    const unindented = deletePdfTextRecordBoundary(centered.records, 'current', 'backward', 0)!
    expect(unindented.records[1]?.style).toEqual({ align: 'left', rightIndent: 5, spacingAfter: 8 })
    expect(unindented.records[1]?.textStyle).toEqual({ bold: true })
    expect(deletePdfTextRecordBoundary(unindented.records, 'current', 'backward', 0)).toMatchObject({ id: 'first', offset: 5, records: [{ text: 'First' }] })
  })

  const body = (items: readonly PdfListItem[]): PdfListContent => ({ kind: 'list', listKind: 'ordered', preset: 'orderedMultilevel', startNumber: 7, items })

  test('nonempty list Backspace lowers, exits then joins without losing descendants or numbering settings', () => {
    const items = [{ id: 'parent', text: 'A', level: 0 }, { id: 'current', text: '😀B', level: 1 },
      { id: 'child', text: 'Child', level: 2 }, { id: 'tail', text: 'Tail', level: 0 }]
    const lower = deletePdfListItemBoundary(items, 'current', 'backward', 0)!
    expect(lower.records.map(item => item.level)).toEqual([0, 0, 1, 0])
    const exit = deletePdfListItemBoundary(lower.records, 'current', 'backward', 0)!
    expect(exit.records[1]).toMatchObject({ id: 'current', text: '😀B', paragraph: true, level: 0 })
    expect(exit.records.map(item => item.level)).toEqual([0, 0, 0, 0])
    const merged = deletePdfListItemBoundary(exit.records, 'current', 'backward', 0)!
    expect(merged).toMatchObject({ id: 'parent', offset: 1, records: [
      { id: 'parent', text: 'A😀B', level: 0 }, { id: 'child', text: 'Child', level: 0 }, { id: 'tail', text: 'Tail', level: 0 },
    ] })
    expect(normalizePdfStructuredContent(body(merged.records))).toMatchObject({ startNumber: 7, items: merged.records })
    expect(items.map(item => item.level)).toEqual([0, 1, 2, 0])
  })

  test('forward joins reattach the removed subtree and ordinary paragraphs cannot become list parents', () => {
    const items = [{ id: 'parent', text: 'A', level: 0 }, { id: 'child', text: 'B', level: 1 },
      { id: 'grandchild', text: 'C', level: 2 }, { id: 'tail', text: 'D', level: 0 }]
    const merged = deletePdfListItemBoundary(items, 'parent', 'forward', 1)!
    expect(merged.records.map(item => [item.id, item.level, item.text])).toEqual([['parent', 0, 'AB'], ['grandchild', 1, 'C'], ['tail', 0, 'D']])
    expect(normalizePdfStructuredContent(body(merged.records))).toMatchObject({ items: merged.records })
    const ordinary = [{ id: 'plain', text: 'P', level: 0, paragraph: true },
      { id: 'root', text: 'R', level: 0 }, { id: 'nested', text: 'N', level: 1 }, { id: 'deep', text: 'D', level: 2 }]
    const promoted = deletePdfListItemBoundary(ordinary, 'plain', 'forward', 1)!
    expect(promoted.records.map(item => [item.id, item.level, item.paragraph])).toEqual([['plain', 0, true], ['nested', 0, undefined], ['deep', 1, undefined]])
    expect(normalizePdfStructuredContent(body(promoted.records))).toMatchObject({ items: promoted.records })
  })

  test('joining a root into a deep item refuses subtree overflow without partial promotion', () => {
    const items = Array.from({ length: 9 }, (_, level) => ({ id: `left-${level}`, text: 'L', level }))
      .concat(Array.from({ length: 9 }, (_, level) => ({ id: `right-${level}`, text: 'R', level })))
    expect(normalizePdfStructuredContent(body(items))).toMatchObject({ items })
    expect(() => deletePdfListItemBoundary(items, 'left-8', 'forward', 1)).toThrow(/nesting level limit/)
    expect(items).toHaveLength(18)
    expect(items[10]?.level).toBe(1)
  })
  test('merging into an explicit ordinary item promotes descendants and keeps both level representations aligned', () => {
    const list = (level: number) => ({ kind: 'ordered' as const, preset: 'orderedMultilevel' as const, level })
    const ordinary = [{ id: 'plain', text: 'P', level: 0, list: null },
      { id: 'root', text: 'R', level: 0, list: list(0) }, { id: 'child', text: 'C', level: 1, list: list(1) },
      { id: 'deep', text: 'D', level: 2, list: list(2) }]
    const promoted = deletePdfListItemBoundary(ordinary, 'plain', 'forward', 1)!
    expect(promoted.records).toMatchObject([{ id: 'plain', text: 'PR', level: 0, list: null },
      { id: 'child', level: 0, list: { level: 0 } }, { id: 'deep', level: 1, list: { level: 1 } }])
    expect(normalizePdfStructuredContent(body(promoted.records))).toMatchObject({ items: promoted.records })
    const nested = [{ id: 'root', text: 'R', level: 0, list: list(0) }, { id: 'left', text: 'L', level: 1, list: list(1) },
      { id: 'right', text: 'R', level: 2, list: list(2) }, { id: 'child', text: 'C', level: 3, list: list(3) }]
    const joined = deletePdfListItemBoundary(nested, 'left', 'forward', 1)!
    expect(joined.records).toMatchObject([{ id: 'root', level: 0 }, { id: 'left', text: 'LR', level: 1 },
      { id: 'child', level: 2, list: { level: 2 } }])
    expect(ordinary[2]).toMatchObject({ level: 1, list: { level: 1 } })
    expect(nested[3]).toMatchObject({ level: 3, list: { level: 3 } })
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
