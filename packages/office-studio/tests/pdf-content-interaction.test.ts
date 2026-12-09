import { describe, expect, test } from 'vitest'
import { normalizeContentObject, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { hitContentObject, movedObjectBounds, objectCorners, objectFrameCommands, pdfResizeCursor, objectDrawBounds, objectHandleAt } from '../src/components/pdf/pdf-content-interaction.ts'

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

test('maps opposite resize corners to the same cursor after rotation', () => {
  expect(pdfResizeCursor('top-left', 0)).toBe('nwse-resize')
  expect(pdfResizeCursor('bottom-right', 90)).toBe('nesw-resize')
  expect(pdfResizeCursor('top-right', -45)).toBe('ns-resize')
  expect(pdfResizeCursor('bottom-left', 45)).toBe('ew-resize')
})

test('PDF object outline and corner strokes scale with the render surface, not the document zoom', () => {
  for (const scale of [.5, 1, 2]) {
    const commands = objectFrameCommands([.2, .3, .8, .7], 30, 400 * scale, 300 * scale, '#123456', '#ffffff', scale)
    expect(commands[0]).toMatchObject({ kind: 'line', width: scale, color: '#123456' })
    expect(commands[4]).toMatchObject({ kind: 'rect', width: 8 * scale, height: 8 * scale, strokeWidth: 1.5 * scale })
  }
})

test('side grips use the rotated edge axis for both hit and resize', () => {
  const bounds = [.25, .25, .75, .75] as const
  expect(objectHandleAt(bounds, { x: .5, y: .75 }, 400, 400, 90)).toBe('right')
  expect(pdfResizeCursor('right', 90)).toBe('ns-resize')
  expect(movedObjectBounds(bounds, .125, .125, 400, 400, 'top')).toEqual([.25, .375, .75, .75])
})

test('a locked object keeps its outline without advertising resize handles', () => {
  const frame = objectFrameCommands([.1, .2, .8, .9], 45, 600, 400, '#246', '#fff', 1, false)
  expect(frame).toHaveLength(4)
  expect(frame.every(command => command.kind === 'line')).toBe(true)
})
