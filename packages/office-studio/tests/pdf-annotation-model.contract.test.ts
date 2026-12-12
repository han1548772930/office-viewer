import { describe, expect, it } from 'vitest'
import { contentImageAssets, MAX_PDF_IMAGE_ASSETS } from '../src/features/pdf/pdf-content-object-model'
import { PDF_CUSTOM_IMAGE_STAMP } from '../src/features/pdf/pdf-stamps'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan'
import { annotationThread, authoredPdfInkIds, normalizeAnnotation, rotateAnnotation, validateAnnotationEdits, visibleAnnotations } from '../src/features/pdf/pdf-annotation-model'
import type { NativePdfAnnotation, PdfAuthoredAnnotation } from '../src/features/pdf/pdf-annotation-model'

const page: PdfPage = { id: 'p1', sourceIndex: 0, width: 200, height: 300, rotation: 0 }
const note = (id: string, parentId?: string): PdfAuthoredAnnotation => ({
  ...normalizeAnnotation({ kind: 'text', bounds: [0.125, 0.25, 0.25, 0.5], content: id, parentId }), id, rotation: 0,
})

describe('native PDF annotation model', () => {
  it('clears only new ink identities, retaining imported ink replacements and other annotation kinds', () => {
    const ink = (id: string): PdfAuthoredAnnotation => ({ ...normalizeAnnotation({ kind: 'ink', bounds: [.1, .1, .8, .8],
      strokes: [[[.1, .1], [.8, .8]]] }), id, rotation: 0 })
    const imported: NativePdfAnnotation = { ...ink('original'), sourceIndex: 0, ordinal: 2 }
    const edited = { ...page, annotations: [ink('original'), ink('new-1'), note('reply', 'new-1'), ink('new-2'), note('kept')],
      removedAnnotations: ['original'] }
    expect(authoredPdfInkIds(edited, [imported])).toEqual(['new-1', 'new-2'])
    const removed = annotationThread(edited.annotations, authoredPdfInkIds(edited, [imported]))
    expect(edited.annotations.filter(annotation => !removed.has(annotation.id)).map(annotation => annotation.id)).toEqual(['original', 'kept'])
    expect(authoredPdfInkIds({ ...page, annotations: [note('note')] }, [imported])).toEqual([])
    expect(edited.removedAnnotations).toEqual(['original'])
  })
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

  it('projects only the parent status of review replies and keeps those replies in thread deletion', () => {
    const root = note('root')
    const reply = note('reply', 'root')
    const completed = { ...note('completed', 'root'), reviewState: 'completed' as const }
    const reopened = { ...note('reopened', 'root'), reviewState: 'none' as const }
    const imported: NativePdfAnnotation = { ...root, sourceIndex: 0, ordinal: 0, resolved: true }
    expect(visibleAnnotations(page, [imported])[0]?.resolved).toBe(true)
    expect(visibleAnnotations({ ...page, annotations: [root, reply, completed] }, [])).toEqual([{ ...root, resolved: true }, reply].map(({ rotation: _, ...value }) => value))
    const visible = visibleAnnotations({ ...page, annotations: [root, reply, completed, reopened] }, [])
    expect(visible.find(annotation => annotation.id === 'root')?.resolved).toBe(false)
    expect(visible.map(annotation => annotation.id)).toEqual(['root', 'reply'])
    expect(annotationThread([...visible, completed, reopened], 'root')).toEqual(new Set(['root', 'reply', 'completed', 'reopened']))
    expect(() => normalizeAnnotation({ ...root, reviewState: 'completed' })).toThrow()
  })
})


describe('PDF image stamp resource ownership', () => {
  const stamp = (id: string, stampImageAssetId?: string): PdfAuthoredAnnotation => ({
    ...normalizeAnnotation({ kind: 'stamp', stampName: PDF_CUSTOM_IMAGE_STAMP, stampImageAssetId, bounds: [0, 0, .2, .3] }),
    id, rotation: 0,
  })
  const asset = { id: 'seal', format: 'png' as const, blob: new Blob(['seal']) }
  it('retains a shared asset across rotations and releases the last use without requiring a manifest for native appearances', () => {
    const resources = new Map([[asset.id, asset]])
    const first = stamp('one', asset.id), second = stamp('two', asset.id)
    const rotated = visibleAnnotations({ ...page, rotation: 90, annotations: [first] }, [])
    expect(rotated[0]?.stampImageAssetId).toBe(asset.id)
    expect(contentImageAssets([{ annotations: [first] }, { annotations: [second] }], resources)).toEqual([asset])
    expect(contentImageAssets([{ annotations: [stamp('native')] }], resources)).toEqual([])
    expect(() => contentImageAssets([{ annotations: [first] }], new Map())).toThrow(/Missing/)
    expect(() => normalizeAnnotation({ ...first, stampName: 'SB_Draft' })).toThrow(/asset/)
  })
  it('limits distinct manifest entries independently of file sizes and repeated references', () => {
    const items = Array.from({ length: MAX_PDF_IMAGE_ASSETS + 1 }, (_, i) => ({ ...asset, id: `seal-${i}` }))
    const resources = new Map(items.map(item => [item.id, item]))
    const pages = items.map(item => ({ annotations: [stamp(`mark-${item.id}`, item.id)] }))
    expect(contentImageAssets(pages.slice(1), resources)).toHaveLength(MAX_PDF_IMAGE_ASSETS)
    expect(() => contentImageAssets(pages, resources)).toThrow(/count/)
  })
})
