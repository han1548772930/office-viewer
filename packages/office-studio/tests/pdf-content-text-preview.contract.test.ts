import { describe, expect, it } from 'vitest'
import { normalizeContentObject, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { pdfContentBodyBackdrop, pdfContentTextBackdrop } from '../src/features/pdf/pdf-content-text-preview.ts'
import { newPdfTable } from '../src/features/pdf/pdf-structured-content.ts'
import type { PdfStructuredContent } from '../src/features/pdf/pdf-structured-content.ts'

function object(input: Parameters<typeof normalizeContentObject>[0]): PdfContentObject {
  return { ...normalizeContentObject(input), id: 'text-object', basisRotation: 0 }
}
describe('temporary native PDF story backing', () => {
  // Unified-validation drafts for stable, text-free raster keys.
  it.each(['paragraph', 'list', 'table'] as const)('gives %s text and run changes the same backing key without changing the author body', kind => {
    const table = newPdfTable(1, 1)
    const build = (text: string, italic: boolean): PdfStructuredContent => {
      const textRuns = [{ start: 0, end: text.length, textStyle: { italic } }]
      if (kind === 'paragraph') return { kind, blocks: [{ id: 'record', text, textRuns, style: { spacingAfter: 10 }, list: null }] }
      if (kind === 'list') return { kind, listKind: 'ordered', preset: 'orderedDecimalDot', startNumber: 1,
        items: [{ id: 'record', text, level: 0, textRuns }] }
      return { ...table, cells: table.cells.map(cell => ({ ...cell, text, textRuns })) }
    }
    const first = build('Before', false), latest = build('Edited native input', true)
    const before = structuredClone(first), after = structuredClone(latest)
    expect(JSON.stringify(pdfContentBodyBackdrop(first))).toBe(JSON.stringify(pdfContentBodyBackdrop(latest)))
    expect(first).toEqual(before); expect(latest).toEqual(after)
  })

  it('removes runtime table-cell runs as well as text and markers while retaining padding, borders and merges', () => {
    const table = newPdfTable(1, 2)
    const body = { ...table, merges: [{ top: 0, left: 0, bottom: 0, right: 1 }],
      defaultCellStyle: { padding: { top: 4.5, right: 4.5, bottom: 4.5, left: 4.5 } },
      cells: table.cells.map(cell => ({ ...cell, text: 'Cell text', list: { kind: 'ordered' as const, preset: 'orderedDecimalDot' as const },
        textRuns: [{ start: 0, end: 9, textStyle: { bold: true } }],
        style: { borders: { top: { color: '#ff0000', width: 2 } }, fill: '#ffff00' } })) }
    const snapshot = structuredClone(body), backing = pdfContentBodyBackdrop(body)
    expect(backing).toMatchObject({ kind: 'table', rowSizes: body.rowSizes, columnSizes: body.columnSizes,
      merges: body.merges, defaultCellStyle: body.defaultCellStyle,
      cells: body.cells.map(cell => ({ id: cell.id, text: '', list: null, textRuns: undefined, style: cell.style })) })
    expect(body).toEqual(snapshot)
  })

  it('keeps table structure and non-text appearance in the key so only real backing changes invalidate it', () => {
    const body = newPdfTable(2, 2), key = JSON.stringify(pdfContentBodyBackdrop(body))
    const changes = [
      { ...body, rowSizes: [40, body.rowSizes[1]!] },
      { ...body, columnSizes: [120, body.columnSizes[1]!] },
      { ...body, merges: [{ top: 0, left: 0, bottom: 0, right: 1 }] },
      { ...body, theme: { styleId: 'dark' } },
      { ...body, cells: body.cells.map((cell, index) => index ? cell : { ...cell, style: { borders: { top: { color: '#ff0000', width: 2 } } } }) },
    ]
    for (const changed of changes) expect(JSON.stringify(pdfContentBodyBackdrop(changed))).not.toBe(key)
  })

  it('erases text and markers while retaining source identity, geometry and author appearance', () => {
    const source = object({ kind: 'paragraph', bounds: [.1, .2, .8, .9], angle: 17, fill: [.1, .2, .3], stroke: [1, 0, 0],
      body: { kind: 'paragraph', blocks: [{ id: 'first', text: 'A', list: { kind: 'ordered', preset: 'orderedDecimalDot' },
        textRuns: [{ start: 0, end: 1, textStyle: { bold: true } }] }, { id: 'last', text: 'B', style: { spacingAfter: 10 } }] } })
    const snapshot = structuredClone(source), backing = pdfContentTextBackdrop(source)
    expect(backing).toMatchObject({ id: source.id, bounds: source.bounds, angle: 17, fill: source.fill, stroke: source.stroke,
      body: { blocks: [{ id: 'first', text: '', list: null, textRuns: undefined }, { id: 'last', text: '', list: null, style: { spacingAfter: 10 } }] } })
    expect(normalizeContentObject(backing).body).toEqual(backing.body)
    expect(source).toEqual(snapshot)
  })
  it('keeps table spans, padding and theme instead of replacing its page with a white rectangle', () => {
    const source = object({ kind: 'table', bounds: [0, 0, 1, 1], body: { kind: 'table', rowCount: 1, columnCount: 2,
      rowSizes: [1], columnSizes: [1, 1], merges: [{ top: 0, left: 0, bottom: 0, right: 1 }],
      theme: { styleId: 'medium', options: { bandRow: true } },
      defaultCellStyle: { padding: { top: 4.5, right: 4.5, bottom: 4.5, left: 4.5 }, bold: true },
      cells: [{ id: 'cell-a', text: 'Merged', style: { fill: '#ffff00' } }, { id: 'covered', text: '' }] } })
    const snapshot = structuredClone(source)
    const backing = pdfContentTextBackdrop(source)
    expect(backing.body).toMatchObject({ kind: 'table', rowCount: 1, columnCount: 2, theme: source.body!.kind === 'table' && source.body!.theme,
      rowSizes: [1], columnSizes: [1, 1], merges: [{ top: 0, left: 0, bottom: 0, right: 1 }],
      cells: [{ id: 'cell-a', text: '', style: { fill: [1, 1, 0] }, list: null }, { id: 'covered', text: '', list: null }] })
    expect(normalizeContentObject(backing).body).toEqual(backing.body)
    expect(source).toEqual(snapshot)
  })
  it('temporarily removes legacy nesting without changing the stored list or compact text box', () => {
    const source = object({ kind: 'list', bounds: [0, 0, 1, 1], body: { kind: 'list', listKind: 'ordered', preset: 'orderedMultilevel', startNumber: 7,
      items: [{ id: 'root', text: 'Root', level: 0 }, { id: 'child', text: 'Child', level: 1 }] } })
    const backing = pdfContentTextBackdrop(source)
    expect(backing.body).toMatchObject({ items: [{ id: 'root', level: 0, text: '', paragraph: true, list: null },
      { id: 'child', level: 0, text: '', paragraph: true, list: null }] })
    expect(normalizeContentObject(backing).body).toEqual(backing.body)
    expect(source.body).toMatchObject({ items: [{ text: 'Root', level: 0 }, { text: 'Child', level: 1 }] })
    const compact = object({ kind: 'text', bounds: [0, 0, 1, 1], text: 'Keep' })
    const backdrop = pdfContentTextBackdrop(compact)
    expect(backdrop.text).toBe('')
    expect(backdrop.body).toBeUndefined()
    expect(compact.text).toBe('Keep')
    expect(() => pdfContentTextBackdrop(object({ kind: 'rectangle', bounds: [0, 0, 1, 1] }))).toThrow(/editable text/)
  })
})
