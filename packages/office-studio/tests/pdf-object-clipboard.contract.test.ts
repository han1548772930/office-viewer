import { expect, test, vi } from 'vitest'
import { pdfClipboardHtml, pdfObjectFromClipboardHtml, writePdfObjectClipboard } from '../src/components/pdf/pdf-browser-clipboard.ts'
import { normalizeContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { normalizePdfObjectClipboard, pdfClipboardObjectBounds, pdfClipboardObjectText, pdfSessionClipboard,
  replacePdfSessionClipboard } from '../src/features/pdf/pdf-object-clipboard.ts'
import { pdfClearFormattingPatch, pdfFormattingPatch, pdfObjectFormatting } from '../src/features/pdf/pdf-object-formatting.ts'
import { newPdfTable } from '../src/features/pdf/pdf-structured-content.ts'

test('clipboard text omits covered cells while the editable table retains them', async () => {
  const table = newPdfTable(2, 3)
  const object = normalizeContentObject({ kind: 'table', bounds: [0, 0, 1, 1], body: { ...table,
    cells: table.cells.map((cell, i) => ({ ...cell, text: String(i) })),
    merges: [{ top: 0, bottom: 1, left: 1, right: 2 }] } })
  expect(pdfClipboardObjectText(object)).toBe('0\t1\t\n3\t\t')
  expect(pdfObjectFromClipboardHtml(await pdfClipboardHtml({ object }))?.object.body).toEqual(object.body)
})

test.each([true, false])('permission callback replacing the clipboard preserves the replacement (%s)', allowed => {
  const owner = {}
  const next = { sourceId: 'b', userId: 'user', data: [], marker: 'abc', frame: { width: 20, height: 20, rotation: 0 as const },
    lifetime: new AbortController(), mirrored: false, pasted: 0, valid: () => true }
  replacePdfSessionClipboard(owner, { ...next, sourceId: 'a', lifetime: new AbortController(), valid: () => {
    replacePdfSessionClipboard(owner, next)
    return allowed
  } })
  expect(pdfSessionClipboard(owner, 'user')).toBeUndefined()
  expect(pdfSessionClipboard(owner, 'user')).toBe(next)
})

test('clipboard data preserves editable content and appearance while dropping object identity', async () => {
  const original = { ...normalizeContentObject({ kind: 'text', bounds: [.2, .1, .6, .25],
    text: '合同 <编号> & 确认', angle: 45, bold: true, alignment: 'center' }), id: 'source', basisRotation: 0 }
  const html = await pdfClipboardHtml({ object: original })
  expect(html).toContain('合同 &lt;编号&gt; &amp; 确认')
  const recovered = pdfObjectFromClipboardHtml(html)!
  expect(recovered.object).toEqual(normalizeContentObject(original))
  expect(recovered.object).not.toHaveProperty('id')
  expect(pdfClipboardObjectBounds([.25, .25, .75, .5], .95, .025)).toEqual([.5, 0, 1, .25])
  expect(pdfObjectFromClipboardHtml('<p>external text</p>')).toBeUndefined()
  expect(() => pdfObjectFromClipboardHtml(html.replace('%221%2C', '%222%2C')
    .replace('version%22%3A1', 'version%22%3A2'))).toThrow(/format/)
})

test('both pending object clipboard representations reject when the source is no longer authorized', async () => {
  let current = true
  let accepted: Record<string, Promise<Blob>> | undefined
  vi.stubGlobal('ClipboardItem', class {
    readonly bodies: Record<string, Promise<Blob>>
    constructor(bodies: Record<string, Promise<Blob>>) { this.bodies = bodies; accepted = bodies }
  })
  try {
    const clipboard = { write: async () => { await Promise.all(Object.values(accepted!)) } } as unknown as Clipboard
    const writing = writePdfObjectClipboard(clipboard, Promise.resolve({ object: { kind: 'text', bounds: [0, 0, 1, 1], text: 'old' } }), 'old', () => current)
    expect(Object.keys(accepted!)).toEqual(['text/html', 'text/plain'])
    current = false
    await expect(writing).rejects.toMatchObject({ name: 'AbortError' })
    for (const body of Object.values(accepted!)) await expect(body).rejects.toMatchObject({ name: 'AbortError' })
  } finally { vi.unstubAllGlobals() }
})

test('clipboard image normalization requires bounded bytes and a matching image object', () => {
  const object = { kind: 'image', bounds: [.1, .1, .3, .3], image: { assetId: 'old', width: 2, height: 2, crop: [0, 0, 1, 1] } } as const
  const image = new Blob([new Uint8Array([137, 80])], { type: 'image/png' })
  expect(normalizePdfObjectClipboard({ object, image }).image).toBe(image)
  expect(() => normalizePdfObjectClipboard({ object })).toThrow(/image data/)
  expect(() => normalizePdfObjectClipboard({ object: { kind: 'rectangle', bounds: object.bounds }, image })).toThrow(/Only a PDF image/)
})

test('format painter and clear formatting keep page object content and placement', () => {
  const base = { id: 'source', basisRotation: 0 } as const
  const original = { ...normalizeContentObject({ kind: 'text', bounds: [.1, .1, .4, .3], text: 'Source',
    textColor: [.2, .4, 1], fontSize: 20, italic: true }), ...base }
  const target = { ...original, id: 'target', text: 'Target', bounds: [.5, .6, .9, .8] as const, italic: false, angle: 30 }
  const style = pdfObjectFormatting(original)!
  const painted = normalizeContentObject({ ...target, ...pdfFormattingPatch(style, target) })
  expect(painted).toMatchObject({ text: 'Target', bounds: target.bounds, angle: 30, italic: true, fontSize: 20, textColor: [.2, .4, 1] })
  expect(pdfFormattingPatch(style, { ...target, kind: 'rectangle' })).toBeUndefined()
  expect(normalizeContentObject({ ...painted, ...pdfClearFormattingPatch({ ...painted, ...base }) }))
    .toMatchObject({ text: 'Target', bounds: target.bounds, angle: 30, italic: false, fontSize: 12, textColor: [0, 0, 0] })
})

test('structured format painter captures the selected local style and replaces target run overrides without copying text', () => {
  const original = { ...normalizeContentObject({ kind: 'paragraph', bounds: [0, 0, 1, 1], bold: true,
    body: { kind: 'paragraph', blocks: [{ id: 'source-record', text: 'AB', style: { align: 'right', indent: 12 },
      textRuns: [{ start: 0, end: 1, textStyle: { fontFamily: 'Courier', fontSize: 24, bold: false, fill: '#369', underline: true } },
        { start: 1, end: 2, textStyle: { italic: true } }] }] } }), id: 'source', basisRotation: 0 } as const
  const target = { ...normalizeContentObject({ kind: 'list', bounds: [.2, .2, .8, .8], angle: 30,
    body: { kind: 'list', listKind: 'ordered', preset: 'orderedDecimalDot', startNumber: 3,
      items: [{ id: 'target-record', level: 0, text: 'Unchanged', style: { align: 'left', spacingAfter: 20 },
        textStyle: { fontFamily: 'Times-Roman', bold: true, strikeout: true } }] } }), id: 'target', basisRotation: 0 } as const
  const format = pdfObjectFormatting(original, { recordId: 'source-record', start: 0, end: 1 })!
  const patched = normalizeContentObject({ ...target, ...pdfFormattingPatch(format, target) })
  expect(patched).toMatchObject({ angle: 30, bounds: target.bounds, textColor: [.2, .4, .6], alignment: 'right', body: {
    kind: 'list', preset: 'orderedDecimalDot', startNumber: 3,
    items: [{ id: 'target-record', level: 0, text: 'Unchanged', style: { align: 'right', indent: 12 },
      textStyle: { fontFamily: 'Courier', fontSize: 24, bold: false, italic: false, fill: [.2, .4, .6], underline: true, strikeout: false } }],
  } })
  if (patched.body?.kind !== 'list') throw new Error('Expected list body')
  expect(patched.body.items[0]?.style?.spacingAfter).toBeUndefined()
  expect(patched.body.items[0]?.textRuns).toBeUndefined()
  const plain = { ...target, kind: 'text' as const, body: undefined }
  expect(pdfFormattingPatch(format, plain)).toMatchObject({ fontName: 'Courier', fontSize: 24, bold: false, textColor: [.2, .4, .6] })
})

test('clearing structured formatting removes local overrides while retaining text, paragraph status and list hierarchy', () => {
  const source = { ...normalizeContentObject({ kind: 'list', bounds: [0, 0, 1, 1], fontSize: 20, bold: true,
    body: { kind: 'list', listKind: 'ordered', preset: 'orderedDecimalDot', startNumber: 7,
      items: [{ id: 'first', text: 'AB', level: 0, paragraph: true, style: { align: 'center', indent: 12 },
        textRuns: [{ start: 0, end: 1, textStyle: { fontSize: 36 } }, { start: 1, end: 2, textStyle: { italic: true } }] },
      { id: 'second', text: 'CD', level: 0, textStyle: { fill: '#369', bold: true } }] } }), id: 'source', basisRotation: 0 } as const
  const cleared = normalizeContentObject({ ...source, ...pdfClearFormattingPatch(source) })
  expect(cleared).toMatchObject({ fontSize: 12, bold: false, body: { kind: 'list', preset: 'orderedDecimalDot', startNumber: 7,
    items: [{ id: 'first', text: 'AB', level: 0, paragraph: true }, { id: 'second', text: 'CD', level: 0 }] } })
  if (cleared.body?.kind !== 'list') throw new Error('Expected list body')
  for (const record of cleared.body.items) {
    expect(record.style).toBeUndefined()
    expect(record.textStyle).toBeUndefined()
    expect(record.textRuns).toBeUndefined()
  }
})

test('format painter captures pending insertion style and rejects stale or split UTF-16 selections', () => {
  const object = { ...normalizeContentObject({ kind: 'paragraph', bounds: [0, 0, 1, 1], body: { kind: 'paragraph',
    blocks: [{ id: 'record', text: 'A😀B', textStyle: { fontFamily: 'Courier', bold: true } }] } }), id: 'source', basisRotation: 0 } as const
  expect(pdfObjectFormatting(object, { recordId: 'record', start: 3, end: 3, insertionStyle: { bold: false, italic: true } }))
    .toMatchObject({ textStyle: { fontFamily: 'Courier', bold: false, italic: true } })
  expect(pdfObjectFormatting(object, { recordId: 'record', start: 1, end: 3, insertionStyle: { bold: false } }))
    .toMatchObject({ textStyle: { bold: true } })
  expect(() => pdfObjectFormatting(object, { recordId: 'missing' })).toThrow(/no longer exists/)
  expect(() => pdfObjectFormatting(object, { recordId: 'record', start: 2, end: 3 })).toThrow()
})

test('table format painter uses native colors and replaces only the merged target anchor appearance', () => {
  const body = newPdfTable(2, 2)
  const source = { ...normalizeContentObject({ kind: 'table', bounds: [0, 0, 1, 1], fontName: 'Courier', fontSize: 18, bold: true,
    body: { ...body, theme: { styleId: 'dark' }, merges: [{ top: 0, left: 0, bottom: 0, right: 1 }],
      cells: body.cells.map((cell, index) => index === 0 ? { ...cell, text: 'SOURCE', style: { bold: false, underline: true,
        padding: { top: 5, bottom: 5, left: 10, right: 10 }, borders: { bottom: { color: '#f00', width: 2 } } } } : cell) } }),
    id: 'source', basisRotation: 0 } as const
  const layout = [{ id: body.cells[0]!.id, bounds: [0, 0, 1, .5] as const, fill: [.11, .2, .38] as const, textColor: [1, 1, 1] as const }]
  expect(() => pdfObjectFormatting(source, { recordId: body.cells[1]!.id })).toThrow(/native cell colors/)
  const format = pdfObjectFormatting(source, { recordId: body.cells[1]!.id, tableLayout: layout })!
  expect(format).toMatchObject({ group: 'table', cellStyle: { fill: [.11, .2, .38], fontColor: [1, 1, 1], fontFamily: 'Courier',
    fontSize: 18, bold: false, underline: true, strikeout: false } })
  const target = { ...source, id: 'target', fontSize: 12, body: { ...body, theme: { styleId: 'light' as const },
    merges: [{ top: 1, left: 0, bottom: 1, right: 1 }], cells: body.cells.map(cell => ({ ...cell, text: 'KEEP', style: { italic: true, strikeout: true } })) } }
  const patched = normalizeContentObject({ ...target, ...pdfFormattingPatch(format, target, body.cells[3]!.id) })
  const before = normalizeContentObject(target)
  if (patched.body?.kind !== 'table' || before.body?.kind !== 'table') throw new Error('Expected table')
  expect(patched.body.cells[2]).toMatchObject({ id: body.cells[2]!.id, text: 'KEEP', style: { fontFamily: 'Courier', fontSize: 18,
    fill: [.11, .2, .38], fontColor: [1, 1, 1], italic: false, strikeout: false, underline: true } })
  for (const index of [0, 1, 3]) expect(patched.body.cells[index]).toEqual(before.body.cells[index])
  expect(patched.body.theme).toEqual(target.body.theme)
  expect(patched.body.merges).toEqual(target.body.merges)
  expect(patched.body.rowSizes).toEqual(target.body.rowSizes)
  expect(patched.body.columnSizes).toEqual(target.body.columnSizes)
  expect(patched.fontSize).toBe(12)
  expect(() => pdfFormattingPatch(format, target, 'stale')).toThrow(/no longer exists/)
})

test('clearing a table cell restores theme inheritance without erasing covered cell contents or styles', () => {
  const body = newPdfTable(2, 2)
  const object = { ...normalizeContentObject({ kind: 'table', bounds: [0, 0, 1, 1], fontSize: 20, body: { ...body,
    theme: { styleId: 'dark' }, merges: [{ top: 0, left: 0, bottom: 0, right: 1 }],
    cells: body.cells.map(cell => ({ ...cell, text: cell.id, style: { fill: '#f00', fontSize: 24, underline: true } })) } }), id: 'target', basisRotation: 0 } as const
  const patched = normalizeContentObject({ ...object, ...pdfClearFormattingPatch(object, body.cells[1]!.id) })
  if (patched.body?.kind !== 'table' || object.body?.kind !== 'table') throw new Error('Expected table')
  expect(patched.body.cells[0]).toEqual({ id: body.cells[0]!.id, text: body.cells[0]!.id, style: undefined })
  expect(patched.body.cells.slice(1)).toEqual(object.body.cells.slice(1))
  expect(patched.body.theme).toEqual(object.body.theme)
  expect(patched.body.merges).toEqual(object.body.merges)
  expect(patched.fontSize).toBe(20)
})

test('empty table anchors paint inherited margins and borders without introducing an opaque background', () => {
  const body = newPdfTable(1, 2)
  const object = { ...normalizeContentObject({ kind: 'table', bounds: [0, 0, 1, 1], body }), id: 'empty', basisRotation: 0 } as const
  const cellStyle = { fontFamily: 'Courier', fontSize: 13, noFill: true, padding: { top: 4, right: 6, bottom: 2, left: 3 },
    borders: { right: { width: 2, color: [0, 0, 1] as const } }, textBackgroundColor: null }
  const layout = [{ id: body.cells[0]!.id, bounds: [0, 0, .5, 1] as const, cellStyle, textColor: [0, 1, 0] as const }]
  const format = pdfObjectFormatting(object, { recordId: body.cells[0]!.id, tableLayout: layout })!
  const result = normalizeContentObject({ ...object, ...pdfFormattingPatch(format, object, body.cells[1]!.id) })
  if (result.body?.kind !== 'table') throw new Error('Expected table')
  expect(result.body.cells[1]!.style).toMatchObject({ ...cellStyle, fontColor: [0, 1, 0] })
  expect(result.body.cells[1]!.style?.fill).toBeUndefined()
})
