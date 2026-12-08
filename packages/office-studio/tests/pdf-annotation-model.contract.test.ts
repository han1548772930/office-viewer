import { describe, expect, it } from 'vitest'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan'
import { annotationThread, normalizeAnnotation, rotateAnnotation, validateAnnotationEdits, visibleAnnotations } from '../src/features/pdf/pdf-annotation-model'
import type { NativePdfAnnotation, PdfAuthoredAnnotation } from '../src/features/pdf/pdf-annotation-model'

const page: PdfPage = { id: 'p1', sourceIndex: 0, width: 200, height: 300, rotation: 0 }
const note = (id: string, parentId?: string): PdfAuthoredAnnotation => ({
  ...normalizeAnnotation({ kind: 'text', bounds: [0.125, 0.25, 0.25, 0.5], content: id, parentId }), id, rotation: 0,
})

describe('native PDF annotation model', () => {
  it('rotates a markup quad along its writing axis, with the same displayed bounds', () => {
    const annotation: PdfAuthoredAnnotation = { ...normalizeAnnotation({ kind: 'underline', bounds: [0.125, 0.25, 0.5, 0.375] }),
      id: 'underline', rotation: 0 }
    expect(rotateAnnotation(annotation, 90)).toMatchObject({
      id: 'underline', bounds: [0.625, 0.125, 0.75, 0.5],
      quads: [[[0.75, 0.125], [0.75, 0.5], [0.625, 0.125], [0.625, 0.5]]],
    })
    expect(rotateAnnotation({ ...rotateAnnotation(annotation, 90), rotation: 90 }, 0)).toEqual(rotateAnnotation(annotation, 0))
  })

  it('keeps replies attached to a replaced original but removes a deleted native thread', () => {
    const native: NativePdfAnnotation[] = [
      { ...note('original'), sourceIndex: 0, ordinal: 2 },
      { ...note('reply'), sourceIndex: 0, ordinal: 5, parentOrdinal: 2 },
    ]
    const replaced = { ...note('original'), content: 'edited' }
    const edited = visibleAnnotations({ ...page, annotations: [replaced, note('new', 'reply')], removedAnnotations: ['original'] }, native)
    expect(edited.map(annotation => annotation.id).sort()).toEqual(['new', 'original', 'reply'])
    expect(edited.find(annotation => annotation.id === 'original')?.content).toBe('edited')
    expect([...annotationThread(edited, 'original')]).toEqual(['original', 'reply', 'new'])
    expect(visibleAnnotations({ ...page, removedAnnotations: ['original'], annotations: [note('new', 'reply')] }, native)).toEqual([])
  })

  it('rejects invalid ink and total page edit budgets before mutation', () => {
    expect(() => normalizeAnnotation({ kind: 'ink', bounds: [0, 0, 1, 1], strokes: [[[0.5, 0.5]]] })).toThrow()
    expect(() => normalizeAnnotation({ kind: 'text', bounds: [0, 0, 1, 1], opacity: 2 })).toThrow()
    expect(() => validateAnnotationEdits([{ ...page, annotations: Array.from({ length: 1025 }, (_, index) => note(String(index))) }])).toThrow()
  })
})
