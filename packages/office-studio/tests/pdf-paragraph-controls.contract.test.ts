import { describe, expect, test } from 'vitest'
import { changePdfParagraphLineHeightMode, pdfParagraphDistanceCssPx, pdfParagraphDistancePatch,
  pdfParagraphLineHeightMode, pdfParagraphLineHeightPatch } from '../src/features/pdf/pdf-paragraph-controls.ts'
import { normalizePdfStructuredContent, type PdfParagraphContent, type PdfParagraphStyle } from '../src/features/pdf/pdf-structured-content.ts'

function normalized(style: PdfParagraphStyle): PdfParagraphStyle {
  const content = normalizePdfStructuredContent({ kind: 'paragraph', blocks: [{ id: 'p', text: 'Paragraph', style }] }) as PdfParagraphContent
  return content.blocks[0]!.style!
}

describe('PDF paragraph inspector units and compatibility', () => {
  test('retains old absolute line heights and stores an explicit multiplier without rewriting author distances', () => {
    expect(pdfParagraphLineHeightMode()).toBe('multiple')
    expect(pdfParagraphLineHeightMode({ lineHeight: 18 })).toBe('exact')
    const legacy = normalized({ lineHeight: 18, firstLineIndent: 9 })
    expect(legacy).toMatchObject({ lineHeight: 18, firstLineIndent: 9 })
    expect(Object.hasOwn(legacy, 'lineHeightMode')).toBe(false)
    const multiple = normalized({ lineHeight: 1.5, lineHeightMode: 'multiple', indent: 9 })
    expect(multiple).toMatchObject({ lineHeight: 1.5, lineHeightMode: 'multiple', indent: 9 })
    expect(normalized({ lineHeight: .001 })).toMatchObject({ lineHeight: .001 })
    expect(normalized({ lineHeight: .01, lineHeightMode: 'multiple' })).toMatchObject({ lineHeight: .01 })
  })

  test('converts only changed CSS-pixel distances to physical points and preserves negative indents and spacing', () => {
    for (const field of ['indent', 'firstLineIndent', 'rightIndent', 'spacingBefore', 'spacingAfter'] as const) {
      const patch = pdfParagraphDistancePatch(field, -12)
      expect(patch).toEqual({ [field]: -9 })
      expect(pdfParagraphDistanceCssPx(patch[field])).toBe(-12)
      expect(normalized(patch)[field]).toBe(-9)
      expect(pdfParagraphDistancePatch(field, null)).toEqual({ [field]: undefined })
    }
    expect(pdfParagraphDistanceCssPx(undefined)).toBeUndefined()
    expect(pdfParagraphDistancePatch('indent', 12.16, 9.123456)).toEqual({ indent: 9.123456 })
    expect(pdfParagraphDistancePatch('indent', 19_200)).toEqual({ indent: 14_400 })
    for (const value of [19_201, -19_201, NaN, Infinity, '12', {}]) {
      expect(() => pdfParagraphDistancePatch('indent', value)).toThrow(RangeError)
    }
  })

  test('uses the fixed inspector bounds while the public multiplier retains the lower values accepted by native layout', () => {
    expect(pdfParagraphLineHeightPatch(undefined, 1.2)).toEqual({ lineHeight: 1.2, lineHeightMode: 'multiple' })
    expect(pdfParagraphLineHeightPatch({ lineHeight: 18 }, 24)).toEqual({ lineHeight: 24, lineHeightMode: 'exact' })
    expect(pdfParagraphLineHeightPatch({ lineHeight: 1.5, lineHeightMode: 'multiple' }, null))
      .toEqual({ lineHeight: undefined, lineHeightMode: undefined })
    for (const value of [.49, 4.01, NaN, Infinity]) expect(() => pdfParagraphLineHeightPatch(undefined, value)).toThrow(RangeError)
    for (const style of [{ lineHeight: 0, lineHeightMode: 'multiple' }, { lineHeight: 4.01, lineHeightMode: 'multiple' },
      { lineHeight: -1 }, { lineHeight: Infinity }, { lineHeightMode: 'unknown' }, { firstLineIndent: -14_401 }]) {
      expect(() => normalized(style as PdfParagraphStyle)).toThrow(TypeError)
    }
  })

  test('converts the chosen compatibility rule without clamping an unrepresentable original value', () => {
    expect(changePdfParagraphLineHeightMode({ lineHeight: 18 }, 'multiple', 12))
      .toEqual({ lineHeight: 1.5, lineHeightMode: 'multiple' })
    expect(changePdfParagraphLineHeightMode({ lineHeight: 1.5, lineHeightMode: 'multiple' }, 'exact', 12))
      .toEqual({ lineHeight: 18, lineHeightMode: 'exact' })
    expect(changePdfParagraphLineHeightMode(undefined, 'exact', 20))
      .toEqual({ lineHeight: 24, lineHeightMode: 'exact' })
    expect(changePdfParagraphLineHeightMode({ lineHeight: 1.2, lineHeightMode: 'multiple' }, 'multiple', 12)).toEqual({})
    expect(() => changePdfParagraphLineHeightMode({ lineHeight: 100 }, 'multiple', 12)).toThrow(RangeError)
  })
})
