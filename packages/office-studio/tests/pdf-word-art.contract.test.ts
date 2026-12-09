import { expect, test } from 'vitest'
import { getPdfWordArts, insertPdfWordArt } from '../src/api/pdf-word-art.ts'
import type { FPdfPage } from '../src/api/pdf-facade.ts'
import { hitContentObject } from '../src/components/pdf/pdf-content-interaction.ts'
import { normalizeContentObject, rotateContentBounds, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { normalizePdfObjectClipboard } from '../src/features/pdf/pdf-object-clipboard.ts'
import { applyPdfObjectReplacements, pdfObjectReplacementTargets } from '../src/features/pdf/pdf-content-replacement.ts'
import { normalizePdfWordArt, PDF_WORD_ART_PRESETS, pdfWordArtPoint } from '../src/features/pdf/pdf-word-art.ts'
import { sheetShapeTextWarpMapping } from '../src/features/sheet-shapes/sheet-shape-text-warp.ts'

test('WordArt samples use the same DrawingML guides as the Docs and Sheets shape engines', () => {
  for (const preset of PDF_WORD_ART_PRESETS) {
    const reference = sheetShapeTextWarpMapping({ preset }, 320, 120)
    const rails = Array.from({ length: 49 }, (_, index) => [reference.point(index / 48 * 320, 0), reference.point(index / 48 * 320, 120)])
    const points = rails.flat()
    const left = Math.min(...points.map(point => point.x)), right = Math.max(...points.map(point => point.x))
    const top = Math.min(...points.map(point => point.y)), bottom = Math.max(...points.map(point => point.y))
    const style = normalizePdfWordArt({ preset, strength: 1 })
    for (let index = 0; index < rails.length; index++) {
      for (const side of [0, 1] as const) {
        const { x, y } = rails[index]![side]!
        const actual = pdfWordArtPoint(style, index / 48, side)
        expect(actual[0]).toBeCloseTo((x - left) / (right - left), 7)
        expect(actual[1]).toBeCloseTo((y - top) / (bottom - top), 7)
      }
    }
  }
})

test('rotated WordArt hits only the author envelope and allows an underlying object in its corners', () => {
  const original = [.2, .18, .8, .68] as const
  const bounds = rotateContentBounds(original, 0, 90)
  const word: PdfContentObject = {
    ...normalizeContentObject({ kind: 'text', text: 'Bend', bounds, wordArt: { preset: 'textSlantUp', strength: 1 } }),
    id: 'art', basisRotation: 0,
  }
  const behind: PdfContentObject = { ...normalizeContentObject({ kind: 'rectangle', bounds }), id: 'back', basisRotation: 0 }
  const point = (u: number, v: number) => ({
    x: bounds[0] + (bounds[2] - bounds[0]) * (1 - v),
    y: bounds[1] + (bounds[3] - bounds[1]) * u,
  })
  expect(hitContentObject([behind, word], point(.12, .15), 650, 400, 90)?.id).toBe('back')
  expect(hitContentObject([behind, word], point(.12, .7), 650, 400, 90)?.id).toBe('art')
  expect(hitContentObject([{ ...word, fill: [1, 1, 1] }], point(.12, .15), 650, 400, 90)?.id).toBe('art')
})

test('WordArt edits, clipboard and replacement preserve text and appearance through the existing page command', () => {
  const objects: PdfContentObject[] = []
  let writable = true, updates = 0
  const page: Pick<FPdfPage, 'getGeometry' | 'getContentObjects' | 'addContentObject' | 'updateContentObject' | 'removeContentObject'> = {
    getGeometry: () => ({ id: 'p', sourceIndex: 0, width: 400, height: 600, rotation: 0 }),
    getContentObjects: () => objects,
    addContentObject(input) { objects.push({ ...normalizeContentObject(input), id: 'logo', basisRotation: 0 }); return 'logo' },
    updateContentObject(id, patch) {
      if (!writable) return false
      const index = objects.findIndex(object => object.id === id)
      objects[index] = { ...normalizeContentObject({ ...objects[index]!, ...patch }), id, basisRotation: 0 }
      updates++
      return true
    },
    removeContentObject: id => objects.splice(objects.findIndex(object => object.id === id), 1).length === 1,
  }
  const art = insertPdfWordArt(page, { text: 'First' })
  art.setStyle({ preset: 'textWave1', outline: { color: [.2, .4, 1], width: 1.5 } }).setText('New name')
  art.setFill('#369', { endColor: [.2, .4, 1], angle: -90 })
  expect(art.getData()).toMatchObject({ textColor: [.2, .4, .6], wordArt: { gradient: { angle: 270 }, outline: { width: 1.5 } } })
  expect(updates).toBe(3)
  expect(getPdfWordArts(page)[0]?.getText()).toBe('New name')
  expect(normalizePdfObjectClipboard({ object: objects[0]! }).object.wordArt).toEqual(art.getStyle())
  expect(pdfObjectReplacementTargets(objects)).toEqual([{ id: '1', text: 'New name' }])
  const replaced = applyPdfObjectReplacements(objects, new Map([['1', 'Fixed']]))
  expect(replaced[0]).toMatchObject({ text: 'Fixed', wordArt: art.getStyle() })
  expect(() => normalizeContentObject({ kind: 'ellipse', bounds: [.1, .1, .2, .2], wordArt: {} })).toThrow(/text object/)
  writable = false
  expect(() => art.setStyle({ opacity: .5 })).toThrow(/not accepted/)
  expect(art.getStyle().opacity).toBe(1)
})
