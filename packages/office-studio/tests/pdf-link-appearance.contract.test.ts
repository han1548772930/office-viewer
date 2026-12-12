import { describe, expect, it } from 'vitest'
import { pdfLinkAppearancePlan } from '../src/features/pdf/pdf-link-appearance.ts'
import { projectPdfLinkMove, pdfLinkPositionBounds, rotatedLinkRectangle, translatedPdfLinkGeometry } from '../src/features/pdf/pdf-link-model.ts'
import type { NativePdfLink } from '../src/features/pdf/pdf-native-client.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'

const id = 'native-link-1-7'
const source: NativePdfLink = { id, sourceIndex: 1, ordinal: 7, bounds: [.125, .25, .375, .5], target: { kind: 'page', sourceIndex: 2 } }
const page: PdfPage = { id: 'page', sourceIndex: 1, width: 100, height: 200, rotation: 0, removedLinks: [id],
  links: [{ id, bounds: [.25, .25, .5, .5], target: { kind: 'page', pageId: 'remote' } }] }

describe('single-page PDF link appearance plan', () => {
  it.each([0, 90, 180, 270] as const)('uses the total translation from the source at %i degrees', rotation => {
    const next = [.375, .125, .625, .375] as const
    const { x, y } = rotatedLinkRectangle(next, rotation)
    const before = JSON.stringify([source, page])
    expect(pdfLinkAppearancePlan({ ...page, rotation }, [source], { linkId: id, x, y })).toEqual({
      links: [{ id, bounds: next, translation: [.25, -.125], replaceOrdinal: 7, target: { kind: 'original' } }],
    })
    expect(pdfLinkAppearancePlan(page, [source]).links?.[0]?.translation).toEqual([.125, 0])
    expect(JSON.stringify([source, page])).toBe(before)
  })
  it('removes native AP with the link and rejects stale or out-of-page previews', () => {
    const removed = { ...page, links: [] }
    expect(pdfLinkAppearancePlan(removed, [source])).toEqual({ removeLinkOrdinals: [7] })
    expect(() => pdfLinkAppearancePlan(removed, [source], { linkId: id, x: 0, y: 0 })).toThrow(RangeError)
    expect(() => pdfLinkAppearancePlan(page, [source], { linkId: id, x: 1, y: 0 })).toThrow(RangeError)
  })
  it('skips target-only changes and borderless new links', () => {
    const edits = [{ ...page.links![0]!, bounds: source.bounds }, { ...page.links![0]!, id: 'office-link-2' }]
    expect(pdfLinkAppearancePlan({ ...page, links: edits }, [source], { linkId: 'office-link-2', x: .1, y: .2 })).toEqual({})
  })
})

describe('links crossing a crop edge', () => {
  it.each([0, 90, 180, 270] as const)('keeps an immutable anchor size but reveals the native box at %i degrees', rotation => {
    const full = [-.125, .25, .25, .5] as const, clipped = [0, .25, .25, .5] as const
    const expected = rotatedLinkRectangle([.125, .25, .5, .5], rotation)
    const anchored = pdfLinkPositionBounds(clipped, clipped, rotation, expected, full)
    expect(anchored).toEqual([.25, .25, .5, .5])
    const geometry = translatedPdfLinkGeometry(clipped, anchored, undefined, rotation, full)
    expect(geometry.rectangle).toEqual(expected)
    const start = translatedPdfLinkGeometry(clipped, clipped, undefined, rotation, full)
    const projected = projectPdfLinkMove({ id, ...start, target: { kind: 'page', pageId: 'target' } },
      expected.x - start.rectangle.x, expected.y - start.rectangle.y)
    expect(projected).toEqual(expected)
    const original = { ...source, bounds: [...clipped], unclippedBounds: [...full] } as NativePdfLink
    const plan = pdfLinkAppearancePlan({ ...page, links: [], removedLinks: [], rotation }, [original],
      { linkId: id, x: expected.x, y: expected.y })
    expect(plan.links?.[0]?.translation).toEqual([.25, 0])
    expect(pdfLinkPositionBounds(clipped, anchored, rotation, expected, full)).toEqual(anchored)
  })
})
