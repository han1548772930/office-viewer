import { describe, expect, test } from 'vitest'
import { pdfCssPxToPoints, pdfInspectorPointChange, pdfPointsToCssPx } from '../src/features/pdf/pdf-unit-controls.ts'
import { normalizeContentObject } from '../src/features/pdf/pdf-content-object-model.ts'

describe('PDF inspector CSS units and author precision', () => {
  test('maps only the inspector unit while point-based public object data stays unchanged', () => {
    const author = normalizeContentObject({ kind: 'rectangle', bounds: [.125, .25, .625, .75], lineWidth: 1.5 })
    const before = JSON.stringify(author)
    expect(pdfPointsToCssPx(72)).toBe(96)
    expect(pdfCssPxToPoints(96)).toBe(72)
    expect(pdfInspectorPointChange(author.lineWidth, 4)).toBe(3)
    expect(JSON.stringify(author)).toBe(before)
    for (const value of [0, -9.25, 3.125, 14_400]) expect(pdfCssPxToPoints(pdfPointsToCssPx(value))).toBeCloseTo(value, 12)
  })

  test('retains untouched two-decimal displays, including native high precision and zero', () => {
    expect(pdfInspectorPointChange(1, 1.33)).toBe(1)
    expect(pdfInspectorPointChange(9.123456, 12.16)).toBe(9.123456)
    expect(pdfInspectorPointChange(0, 0)).toBe(0)
    expect(pdfInspectorPointChange(9.123456, 12.2)).toBeCloseTo(9.15)
    expect(pdfInspectorPointChange(null, 0)).toBe(0)
    for (const value of [null, undefined, '']) expect(pdfInspectorPointChange(9, value)).toBeNull()
    for (const value of [NaN, Infinity, '12', false, {}]) expect(() => pdfInspectorPointChange(9, value)).toThrow(RangeError)
    expect(() => pdfCssPxToPoints(NaN)).toThrow(RangeError)
    expect(() => pdfPointsToCssPx(Infinity)).toThrow(RangeError)
  })
})
