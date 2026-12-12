import { describe, expect, it } from 'vitest'
import { normalizeAnnotation, visibleAnnotations, type NativePdfAnnotation } from '../src/features/pdf/pdf-annotation-model.ts'
import { previewAnnotationTransform } from '../src/features/pdf/pdf-annotation-transform.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'

const page: PdfPage = { id: 'p', sourceIndex: 0, rotation: 0, width: 600, height: 300 }
const native: NativePdfAnnotation = { ...normalizeAnnotation({ kind: 'ink', bounds: [.2, .2, .4, .6],
  strokes: [[[.2, .2], [.4, .6]]] }), id: 'ink', rotation: 0, sourceIndex: 0, ordinal: 1 }
const placement = { annotationId: 'ink', bounds: [.4, .3, .6, .7] as const, angle: 90 }

describe('PDF temporary native annotation geometry', () => {
  it('uses physical page dimensions and leaves a single replacement without mutating the source', () => {
    const draft = previewAnnotationTransform(page, [native], placement)
    expect(draft.removedAnnotations).toEqual(['ink'])
    expect(draft.annotations).toHaveLength(1)
    const [item] = visibleAnnotations(draft, [native])
    expect(item?.strokes[0]?.[0]).toEqual([expect.closeTo(.6), expect.closeTo(.3)])
    expect(item?.strokes[0]?.[1]).toEqual([expect.closeTo(.4), expect.closeTo(.7)])
    expect(native.strokes[0]?.[0]).toEqual([.2, .2])
    expect(page.annotations).toBeUndefined()
    expect(previewAnnotationTransform(draft, [native], placement)).toBe(draft)
  })

  it('preserves existing reflection and order for a rotated page', () => {
    const source = { ...native, frame: { bounds: native.bounds, angle: 0, flipX: true, flipY: false } }
    const rotated: PdfPage = { ...page, rotation: 90, annotationOrder: ['ink'] }
    const before = visibleAnnotations(rotated, [source])[0]!
    const draft = previewAnnotationTransform(rotated, [source], { ...placement, angle: 12 })
    const entry = draft.annotations![0]!
    expect(entry.rotation).toBe(90)
    expect(entry.frame).toMatchObject({ flipX: before.frame!.flipX, flipY: before.frame!.flipY, angle: 12 })
    expect(draft.annotationOrder).toBe(rotated.annotationOrder)
  })

  it.each([{ locked: true }, { readOnly: true }, { visible: false }])('rejects inaccessible entries %o', flags => {
    expect(() => previewAnnotationTransform(page, [{ ...native, ...flags }], placement)).toThrow()
  })

  it('rejects missing entries, malformed coordinates and projections outside the page', () => {
    expect(() => previewAnnotationTransform(page, [], placement)).toThrow()
    expect(() => previewAnnotationTransform(page, [native], { ...placement, angle: NaN })).toThrow()
    expect(() => previewAnnotationTransform(page, [native], { ...placement, bounds: [0, 0, .8, .1] })).toThrow()
  })
})
