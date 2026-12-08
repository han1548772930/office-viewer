import { describe, expect, test } from 'vitest'
import { normalizeContentObject, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { hitContentObject, movedObjectBounds, objectCorners, objectDrawBounds, objectHandleAt } from '../src/components/pdf/pdf-content-interaction.ts'

describe('PDF content object canvas geometry', () => {
  test('reverse dragging and straight lines yield bounded, nonempty native geometry', () => {
    expect(objectDrawBounds({ x: .8, y: .6 }, { x: .2, y: .1 }, 400, 300, false)).toEqual([.2, .1, .8, .6])
    const line = objectDrawBounds({ x: .8, y: 1 }, { x: .2, y: 1 }, 400, 300, true)!
    expect(line[3]).toBe(1)
    expect(line[1]).toBeLessThan(1)
    expect(objectDrawBounds({ x: .2, y: .2 }, { x: .2, y: .3 }, 400, 300, false)).toBeUndefined()
  })

  test('overlapping objects hit the top layer and rotated corner adjustment preserves valid bounds', () => {
    const rectangle: PdfContentObject = { ...normalizeContentObject({ kind: 'rectangle', bounds: [.2, .2, .5, .5], angle: 35 }), id: 'first', basisRotation: 0 }
    const ellipse: PdfContentObject = { ...normalizeContentObject({ kind: 'ellipse', bounds: [.2, .2, .5, .5] }), id: 'top', basisRotation: 0 }
    expect(hitContentObject([rectangle, ellipse], { x: .35, y: .35 }, 400, 500, 0)?.id).toBe('top')
    const corner = objectCorners(rectangle.bounds, rectangle.angle, 400, 500)[3]!
    expect(objectHandleAt(rectangle.bounds, corner.point, 400, 500, rectangle.angle)).toBe('bottom-right')
    const grown = movedObjectBounds(rectangle.bounds, .15, .14, 400, 500, corner.handle, rectangle.angle)
    expect(grown[2] - grown[0]).toBeGreaterThan(.3)
    expect(grown.every(value => value >= 0 && value <= 1)).toBe(true)
    const moved = movedObjectBounds(rectangle.bounds, .7, -.7, 400, 500)
    expect(moved[1]).toBe(0)
    expect(moved[2]).toBe(1)
  })

  test('the line diagonal is transformed with the page rotation', () => {
    const line: PdfContentObject = { ...normalizeContentObject({ kind: 'line', bounds: [.1, .1, .3, .5] }), id: 'line', basisRotation: 0 }
    expect(hitContentObject([line], { x: .25, y: .2 }, 400, 200, 90)?.id).toBe('line')
    expect(hitContentObject([line], { x: .15, y: .15 }, 400, 200, 90)).toBeUndefined()
  })
})
