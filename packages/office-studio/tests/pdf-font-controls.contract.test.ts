import { describe, expect, test } from 'vitest'
import { PDF_FONT_SIZE_PRESETS, pdfFontFamilyOptions, pdfSignatureFontFamilyOptions, stepPdfFontSize } from '../src/features/pdf/pdf-font-controls.ts'
import { WorkbenchFontCatalog } from '../src/platform/ribbon/workbench-font-catalog.ts'
import { normalizeContentObject } from '../src/features/pdf/pdf-content-object-model.ts'

describe('PDF font controls and shared catalog ownership', () => {
  test('uses the fixed shared presets and preserves PDF native aliases alongside the common catalog', () => {
    expect(PDF_FONT_SIZE_PRESETS).toEqual([9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72])
    expect(Object.isFrozen(PDF_FONT_SIZE_PRESETS)).toBe(true)
    const options = pdfFontFamilyOptions()
    for (const value of ['Arial', 'Helvetica', 'Times-Roman', 'Courier', 'SimSun', 'Noto Sans CJK SC']) {
      expect(options.filter(option => option.value === value)).toHaveLength(1)
    }
    expect(options.find(option => option.value === 'Arial')?.preview?.fontFamily).toBe('Arial')
  })

  test('an override catalog contains registered choices and the actual author font', () => {
    const options = pdfFontFamilyOptions('Original PDF Font', { override: true,
      families: [{ value: 'Plugin Font', label: 'Plugin display name' }] })
    expect(options.map(option => [option.value, option.label])).toEqual([
      ['Plugin Font', 'Plugin display name'], ['Original PDF Font', 'Original PDF Font'],
    ])
    expect(pdfFontFamilyOptions(undefined, { override: true, families: [] })).toEqual([])
    expect(pdfFontFamilyOptions('Plugin Font', { override: true, families: [{ value: 'Plugin Font', label: 'Localized' }] }))
      .toMatchObject([{ value: 'Plugin Font', label: 'Localized' }])
  })

  test('visual signatures share the catalog override and retain a selected script after plugin disposal', () => {
    const regular = pdfSignatureFontFamilyOptions('Segoe Script', { families: [{ value: 'Signature Font', label: '签署字体' }] })
    for (const value of ['Arial', 'Georgia', 'Segoe Script', 'Times New Roman', 'Helvetica', 'Signature Font']) {
      expect(regular.filter(option => option.value === value)).toHaveLength(1)
    }
    expect(regular.find(option => option.value === 'Signature Font')?.label).toBe('签署字体')
    const override = { override: true, families: [{ value: 'Signature Font', label: '签署字体' }] }
    expect(pdfSignatureFontFamilyOptions(undefined, override).map(option => option.value)).toEqual(['Signature Font'])
    expect(pdfSignatureFontFamilyOptions('Segoe Script', override).map(option => option.value)).toEqual(['Signature Font', 'Segoe Script'])
    expect(pdfSignatureFontFamilyOptions('Signature Font', { override: true, families: [] }))
      .toMatchObject([{ value: 'Signature Font', label: 'Signature Font' }])
    expect(pdfSignatureFontFamilyOptions(undefined, { override: true, families: [] })).toEqual([])
  })

  test('release removes unselected plugin choices without rewriting stored typography or the current choice', () => {
    let updates = 0
    const catalog = new WorkbenchFontCatalog(() => {}, () => { updates++ })
    const registration = catalog.add([{ name: 'Author Font', label: 'Registered author font' }, 'Unused Font'])
    const source = normalizeContentObject({ kind: 'text', bounds: [.1, .1, .8, .3], text: 'Original', fontName: 'Author Font', fontSize: 26 })
    const before = JSON.stringify(source)
    const base = { override: true, families: [] }
    expect(pdfFontFamilyOptions(source.fontName, catalog.merge(base)).map(option => option.value)).toEqual(['Author Font', 'Unused Font'])
    registration.dispose()
    registration.dispose()
    expect(pdfFontFamilyOptions(source.fontName, catalog.merge(base))).toMatchObject([{ value: 'Author Font', label: 'Author Font' }])
    expect(JSON.stringify(source)).toBe(before)
    expect(updates).toBe(2)
  })

  test('font-size stepping uses adjacent fixed presets including custom values and reference end fallbacks', () => {
    for (const [current, delta, result] of [[12, 1, 14], [12.5, 1, 14], [12.5, -1, 12], [26, 1, 28],
      [28, -1, 26], [30, 1, 36], [1, 1, 9], [9, -1, 9], [72, 1, 72], [120, 1, 72], [120, -1, 72]] as const) {
      expect(stepPdfFontSize(current, delta)).toBe(result)
    }
    for (const value of [0, -1, 289, NaN, Infinity]) expect(() => stepPdfFontSize(value, 1)).toThrow(RangeError)
    expect(() => stepPdfFontSize(12, 0 as 1)).toThrow(RangeError)
  })
})
