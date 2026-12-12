import { describe, expect, it } from 'vitest'
import { movePdfLinkRectangle, pdfLinkBounds, translatedPdfLinkGeometry, hitPdfLink, isPdfLinkQuad, pdfLinkAt, rotatedLinkQuad, rotatedLinkRectangle, type PdfLinkQuad, type PdfPageLink } from '../src/features/pdf/pdf-link-model.ts'

const skew: PdfLinkQuad = [.25, .25, .5, .25, .75, .5, .5, .5]
const upper: PdfLinkQuad = [.25, .75, .75, .75, .75, .875, .25, .875]
describe('native link activation perimeter', () => {
  it.each([0, 90, 180, 270] as const)('moves every perimeter by the same displayed offset at %i degrees', rotation => {
    const original = [.25, .25, .75, .875] as const
    const before = translatedPdfLinkGeometry(original, original, [skew, upper], rotation)
    const rectangle = movePdfLinkRectangle(before.rectangle, 1, -1)
    const next = translatedPdfLinkGeometry(original, pdfLinkBounds(rectangle, rotation), [skew, upper], rotation)
    expect(next.rectangle).toEqual({ ...before.rectangle, x: 1 - before.rectangle.width, y: 0 })
    const delta = [rectangle.x - before.rectangle.x, rectangle.y - before.rectangle.y]
    expect(next.quads).toEqual(before.quads!.map(q => q.map((v, i) => v + delta[i % 2]!)))
    expect(() => translatedPdfLinkGeometry(original, [.25, .25, .8, .875], [skew], rotation)).toThrow(RangeError)
  })
  it('rejects malformed native perimeters instead of treating a zero-area quad as a full link', () => {
    expect(isPdfLinkQuad(skew)).toBe(true)
    for (const bad of [[0, 1], [0, 0, 0, 0, 0, 0, 0, 0], [0, 0, 1, 1, 1, 0, 0, 1], [...upper.slice(0, 7), NaN]]) {
      expect(isPdfLinkQuad(bad)).toBe(false)
    }
  })
  it('reveals the underlying link in a gap but uses the frontmost link inside a quad', () => {
    const back: PdfPageLink = { id: 'back', target: { kind: 'page', pageId: 'previous' }, rectangle: { x: .2, y: .2, width: .6, height: .7 } }
    const front = { ...back, id: 'front', quads: [skew, upper] }
    expect(pdfLinkAt([back, front], { x: .5, y: .625 })).toBe(back)
    expect(pdfLinkAt([back, front], { x: .5, y: .8 })).toBe(front)
    expect(pdfLinkAt([front, back], { x: .5, y: .8 })).toBe(back)
    expect(pdfLinkAt([front, back], { x: .9, y: .8 })).toBeUndefined()
  })
  it.each([0, 90, 180, 270] as const)('rotates the polygons, not just their bounds (%i)', rotation => {
    const link: PdfPageLink = { id: 'line', target: { kind: 'page', pageId: 'next' },
      rectangle: rotatedLinkRectangle([.25, .25, .75, .875], rotation),
      quads: [skew, upper].map(q => rotatedLinkQuad(q, rotation)) }
    for (const [x, y, hit] of [[.5, .375, true], [.5, .8, true], [.5, .625, false], [.3, .45, false]] as const) {
      const point = rotation === 0 ? { x, y: 1 - y } : rotation === 90 ? { x: y, y: x }
        : rotation === 180 ? { x: 1 - x, y } : { x: 1 - y, y: 1 - x }
      expect(hitPdfLink(link, point)).toBe(hit)
      expect(hitPdfLink({ ...link, quads: undefined }, point)).toBe(true)
    }
  })
})
