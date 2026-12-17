import { describe, expect, it } from 'vitest'
import { normalizeAnnotation } from '../src/features/pdf/pdf-annotation-model'
import { normalizeContentObject } from '../src/features/pdf/pdf-content-object-model'
import { emptyPdfFormValue, normalizePdfFormValue } from '../src/features/pdf/pdf-form-model'
import { isPdfFormKind, isPdfMarker, pdfValueKindByField } from '../src/features/pdf/pdf-kinds'
import { defaultPdfStructuredContent, pdfStructuredKind } from '../src/features/pdf/pdf-structured-content'

const bounds = [.1, .2, .7, .8] as const

describe('PDF snapshot and Worker discriminants', () => {
  it('maps each field to its original empty value format and rejects unrelated keys', () => {
    const expected = {
      text: { kind: 'text', text: '' },
      checkbox: { kind: 'button', name: null },
      radio: { kind: 'button', name: null },
      dropdown: { kind: 'choice', values: [] },
      list: { kind: 'choice', values: [] },
    }
    for (const [field, value] of Object.entries(expected)) {
      if (!isPdfFormKind(field)) throw new Error(`Unrecognized field ${field}`)
      expect(pdfValueKindByField[field]).toBe(value.kind)
      expect(normalizePdfFormValue(emptyPdfFormValue(field))).toEqual(value)
    }
    for (const key of ['button', 'choice', 'toString', '__proto__', ['text'], null]) {
      expect(isPdfFormKind(key)).toBe(false)
    }
  })

  it('derives quads only for text markup and keeps strokes exclusive to ink', () => {
    for (const kind of ['highlight', 'underline', 'strikeout', 'squiggly'] as const) {
      expect(isPdfMarker(kind)).toBe(true)
      const marker = normalizeAnnotation({ kind, bounds })
      expect(marker.quads).toEqual([[[.1, .2], [.7, .2], [.1, .8], [.7, .8]]])
      expect(() => normalizeAnnotation({ ...marker, quads: [] })).toThrow(/geometry/)
    }
    const strokes = [[[.1, .2], [.7, .8]]] as const
    for (const kind of ['stamp', 'text'] as const) {
      expect(normalizeAnnotation({ kind, bounds }).quads).toEqual([])
      expect(() => normalizeAnnotation({ kind, bounds, strokes })).toThrow(/geometry/)
    }
    expect(normalizeAnnotation({ kind: 'ink', bounds, strokes }).strokes).toEqual(strokes)
    expect(() => normalizeAnnotation({ kind: 'ink', bounds })).toThrow(/geometry/)
  })

  it('keeps structured body kinds distinct from plain text and form values', () => {
    for (const kind of ['paragraph', 'list', 'table'] as const) {
      expect(pdfStructuredKind(kind)).toBe(true)
      const body = defaultPdfStructuredContent(kind)
      expect(normalizeContentObject({ kind, bounds, body })).toMatchObject({ kind, body: { kind } })
    }
    expect(pdfStructuredKind('text')).toBe(false)
    expect(pdfStructuredKind('choice')).toBe(false)
    const body = defaultPdfStructuredContent('list')
    expect(() => normalizeContentObject({ kind: 'table', bounds, body })).toThrow(TypeError)
  })
})
