import { appendPdfInkPreview, appendPdfMarkerPreview, paintPdfPreviewPath, type PdfPreviewPath } from '../src/components/pdf/pdf-annotation-preview.ts'
import type { DrawCommand } from '../src/rendering/contracts.ts'
import { normalizePdfDividerStyle } from '../src/features/pdf/pdf-content-object-model.ts'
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

describe('PDF Canvas annotation previews', () => {
  test('dash phase includes the previous segment after scaling and repeated samples do not reset it', () => {
    const commands: DrawCommand[] = []
    const style = normalizePdfDividerStyle({ dash: [3, 1], dashPhase: 1, lineCap: 'square' })
    appendPdfInkPreview(commands, [[0, 0], [.25, 0], [.25, 0], [.25, 1]],
      { ...pdfAnnotationStyle('ink'), paint: { inheritOpacity: true, style } }, page, 800, 400)
    expect(commands).toMatchObject([{ dash: [6, 2], dashOffset: 2, width: 3, lineCap: 'square' },
      { x1: 200, y1: 0, x2: 200, y2: 400, dashOffset: 202 }])
  })
  test('rotated runs draw the baseline, middle, alternating wave and distinct highlight outline', () => {
    const run = [{ x: .25, y: 0, width: .5, height: 1 }]
    const preview = (kind: 'underline' | 'strikeout' | 'squiggly' | 'highlight') => {
      const commands: DrawCommand[] = []
      appendPdfMarkerPreview(commands, kind, run, { ...pdfAnnotationStyle(kind), paint: { color: [1, 0, 0],
        style: normalizePdfDividerStyle({ opacity: .5 }), inheritOpacity: false } }, page, 800, 400, 400)
      return commands
    }
    expect(preview('underline')).toMatchObject([{ x1: 200, x2: 200, y1: 0, y2: 400 }])
    expect(preview('strikeout')).toMatchObject([{ x1: 400, x2: 400 }])
    const wave = preview('squiggly')
    expect(wave).toHaveLength(8)
    expect(wave[0]).toMatchObject({ x1: 200, x2: 196, y2: 50 })
    expect(wave[1]).toMatchObject({ x1: 196, x2: 204, y2: 100 })
    const highlight = preview('highlight')
    expect(highlight).toHaveLength(5)
    expect(highlight[0]?.kind).toBe('polygon')
    expect(highlight[1]).toMatchObject({ color: 'rgba(255, 0, 0, 0.5)' })
  })
})


describe('PDF foreground stroke composition', () => {
  const points: PdfPoint[] = [[.1, .1], [.2, .3], [.2, .3], [.4, .1]]
  test('default brush uses screen width, independent of PDF zoom and backing resolution', () => {
    const paths: PdfPreviewPath[] = [], commands: DrawCommand[] = []
    for (const width of [200, 800, 1600]) {
      appendPdfInkPreview(commands, points, pdfAnnotationStyle('ink'), page, width, width / 2, width / 2, path => paths.push(path))
    }
    expect(paths.map(path => path.width)).toEqual([4, 4, 4])
    expect(paths[0]).toMatchObject({ join: 'round', cap: 'round', closed: false })
    expect(commands).toHaveLength(0)
  })
  test('a custom translucent path strokes once, skips duplicate samples and retains dash phase', () => {
    const paths: PdfPreviewPath[] = []
    const style = normalizePdfDividerStyle({ lineJoin: 'miter', miterLimit: 3, lineCap: 'square', dash: [3, 2], dashPhase: 1 })
    appendPdfInkPreview([], points, { ...pdfAnnotationStyle('ink'), opacity: .5, paint: { inheritOpacity: true, style } },
      page, 800, 400, 400, path => paths.push(path))
    const path = paths[0]!
    expect(path).toMatchObject({ width: 3, join: 'miter', miterLimit: 3, cap: 'square', dash: [6, 4], phase: 2 })
    const calls: string[] = []
    const context = { save() {}, restore() {}, beginPath() {}, moveTo() {}, lineTo() { calls.push('segment') },
      setLineDash(dash: number[]) { calls.push(String(dash)) }, stroke() { calls.push('stroke') } } as unknown as CanvasRenderingContext2D
    paintPdfPreviewPath(context, path)
    expect(calls).toEqual(['segment', 'segment', '6,4', 'stroke'])
    expect(context.lineDashOffset).toBe(2)
    expect(context.lineJoin).toBe('miter')
    expect(context.miterLimit).toBe(3)
  })
  test('dense preview dashes approximate opacity without mutating the PDF pattern', () => {
    const dash = [1e-8, 3e-8]
    let used: number[] | undefined, coverage = 0
    const ctx = { globalAlpha: 1, save() {}, restore() {}, beginPath() {}, moveTo() {}, lineTo() {},
      setLineDash(value: number[]) { used = value }, stroke() { coverage = this.globalAlpha } }
    paintPdfPreviewPath(ctx as unknown as CanvasRenderingContext2D, { points: [[1, 1], [100, 1]], width: 1, color: '#fff',
      cap: 'butt', join: 'bevel', miterLimit: 10, closed: false, dash, phase: 0 })
    expect(used).toEqual([])
    expect(coverage).toBeCloseTo(.25)
    expect(dash).toEqual([1e-8, 3e-8])
  })
})
