import { describe, expect, test } from 'vitest'
import type { PdfAnnotation, PdfPoint } from '../src/features/pdf/pdf-annotation-model.ts'
import { normalizeAnnotation } from '../src/features/pdf/pdf-annotation-model.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'
import { annotationHex, hitPdfAnnotation, pdfAnnotationStyle, pdfInkAnnotation, pdfMarkerAnnotation, pdfNoteBounds } from '../src/components/pdf/pdf-annotation-tools.ts'

const page = { id: 'page', width: 200, height: 400, rotation: 90 } as PdfPage

describe('PDF annotation interaction geometry', () => {
  test.each([['highlight', '#facc15', .35], ['underline', '#16a34a', 1], ['strikeout', '#dc2626', 1]] as const)(
    'uses the same %s appearance in the authoring tool and the annotation model', (kind, color, opacity) => {
      const style = pdfAnnotationStyle(kind)
      const bounds = [.1, .2, .6, .4] as const
      expect([annotationHex(style.color), style.opacity]).toEqual([color, opacity])
      expect(normalizeAnnotation({ kind, bounds })).toMatchObject(style)
      expect(normalizeAnnotation({ kind, bounds, opacity: .7, color: [0, 0, 0] })).toMatchObject({ opacity: .7, color: [0, 0, 0] })
    },
  )

  test('marker quad follows rotated text orientation while its page bounds remain screen-aligned', () => {
    const rectangle = { x: .4, y: .1, width: .1, height: .3 }
    const underline = pdfMarkerAnnotation('underline', [rectangle], 90)!
    expect(underline.bounds).toEqual([.4, .1, .5, .4])
    expect(underline.quads).toEqual([[[.5, .1], [.5, .4], [.4, .1], [.4, .4]]])
    const other = pdfMarkerAnnotation('highlight', [{ x: 0, y: 0, width: .1, height: .2 }, rectangle], 0)!
    expect(other.bounds).toEqual([0, 0, .5, .4])
    expect(other.quads).toHaveLength(2)
  })

  test('ink bounds include PDF-point stroke thickness and hit testing excludes distant points inside the bounding box', () => {
    const points: readonly PdfPoint[] = [[.2, .2], [.55, .7], [.6, .2]]
    const input = pdfInkAnnotation(points, { ...pdfAnnotationStyle('ink'), lineWidth: 4 }, page)!
    expect(input.bounds[0]).toBeCloseTo(.195)
    expect(input.bounds[1]).toBeCloseTo(.19)
    const annotation = { ...input, id: 'ink', opacity: 1, author: '', content: '', quads: [] } as PdfAnnotation
    expect(hitPdfAnnotation([annotation], [.55, .7], page, 800, 400)?.id).toBe('ink')
    expect(hitPdfAnnotation([annotation], [.35, .65], page, 800, 400)).toBeUndefined()
  })

  test('note icons stay within the rotated page at its edges', () => {
    expect(pdfNoteBounds([1, 1], page)).toEqual([.94, .88, 1, 1])
    expect(pdfNoteBounds([0, 0], page)).toEqual([0, 0, .06, .12])
  })
})
