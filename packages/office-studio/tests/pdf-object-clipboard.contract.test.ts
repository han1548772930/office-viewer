import { expect, test } from 'vitest'
import { pdfClipboardHtml, pdfObjectFromClipboardHtml } from '../src/components/pdf/pdf-browser-clipboard.ts'
import { normalizeContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { normalizePdfObjectClipboard, pdfClipboardObjectBounds } from '../src/features/pdf/pdf-object-clipboard.ts'
import { pdfClearFormattingPatch, pdfFormattingPatch, pdfObjectFormatting } from '../src/features/pdf/pdf-object-formatting.ts'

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
