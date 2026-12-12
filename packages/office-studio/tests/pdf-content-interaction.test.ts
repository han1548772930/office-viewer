import { pdfPlacementBounds, pdfPlacementPreview, pdfTextPlacementBounds } from '../src/components/pdf/pdf-content-interaction.ts'
import { describe, expect, test } from 'vitest'
import { normalizeContentObject, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { hitContentObject, movedObjectBounds, objectControlAt, objectControlLayout, objectCorners, objectFrameCommands, pdfResizeCursor, objectDrawBounds, objectHandleAt, rotatedObjectAngle } from '../src/components/pdf/pdf-content-interaction.ts'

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
    const commands = objectFrameCommands([.2, .3, .8, .7], 0, 400 * scale, 300 * scale, '#123456', '#ffffff', scale)
    expect(commands[0]).toMatchObject({ kind: 'line', width: scale, color: '#123456' })
    const polygons = commands.filter(command => command.kind === 'polygon')
    // Rotation disk is followed by the corner's outer and inner rounded paths.
    const corner = polygons[2]!, inside = polygons[3]!
    expect(corner.fill).toBe('#123456')
    expect(inside.fill).toBe('#ffffff')
    const extent = (points: readonly { x: number }[]) => Math.max(...points.map(point => point.x)) - Math.min(...points.map(point => point.x))
    expect(extent(corner.points)).toBeCloseTo(9.5 * scale)
    expect(extent(inside.points)).toBeCloseTo(6.5 * scale)
  }
})

test('exact handles take precedence and opposite padded hits leave the interior available for moving', () => {
  const controls = objectControlLayout([.49, .49, .5, .5], 0, 400, 400)
  expect(controls.resize.map(control => control.handle)).toEqual([
    'top-left', 'top', 'top-right', 'right', 'bottom-right', 'bottom', 'bottom-left', 'left',
  ])
  for (const pointer of ['mouse', 'touch']) {
    for (const grip of controls.resize) {
      expect(objectControlAt(controls, { x: grip.x / 400, y: grip.y / 400 }, pointer)).toBe(grip.handle)
    }
    expect(objectControlAt(controls, { x: .495, y: .495 }, pointer)).toBeUndefined()
  }
})

test('PDF handles are centered on the outline with separate mouse and touch tolerances', () => {
  const controls = objectControlLayout([.2, .3, .8, .7], 0, 400, 300)
  const corner = controls.resize[0]!
  expect(corner.x).toBeCloseTo(77)
  expect(corner.y).toBeCloseTo(87)
  const pick = (offset: number, pointer = 'mouse') => objectControlAt(controls,
    { x: (corner.x - offset) / 400, y: (corner.y - offset) / 300 }, pointer)
  expect(pick(7.99)).toBe('top-left')
  expect(pick(8.01)).toBeUndefined()
  expect(pick(15.99, 'touch')).toBe('top-left')
  expect(pick(16.01, 'touch')).toBeUndefined()
  const rotation = controls.rotation!
  expect(rotation.controlCenter).toEqual(rotation.center)
  expect(rotation.iconCenter).toEqual(rotation.center)
  expect(rotation.center.y).toBeCloseTo(241)
  expect(rotation.attachment.y).toBeCloseTo(213)
  expect(pdfResizeCursor('rotate', 0)).toBe('grab')
  expect(objectControlAt(controls, { x: (rotation.center.x + 10.9) / 400, y: (rotation.center.y + 10.9) / 300 })).toBe('rotate')
  const commands = objectFrameCommands([.2, .3, .8, .7], 0, 400, 300, 'blue', 'white', 1, true, controls, 'top-left')
  expect(commands[4]).toMatchObject({ kind: 'line', y1: expect.closeTo(213), y2: expect.closeTo(234) })
  const polygons = commands.filter(command => command.kind === 'polygon')
  expect(polygons[3]?.fill).toBe('blue')
  expect(polygons[5]?.fill).toBe('white')
})

test('table, divider, fixed text and move-only controls restrict drawing and picking together', () => {
  const bounds = [.2, .3, .8, .7] as const
  const layout = (mode: 'table' | 'divider' | 'fixed-text' | 'move-only') => objectControlLayout(bounds, 0, 400, 300, undefined, undefined, mode)
  expect(layout('table').resize).toHaveLength(8)
  expect(layout('table').rotation).toBeUndefined()
  expect(layout('divider').resize.map(item => item.handle)).toEqual(['right', 'left'])
  expect(layout('divider').rotation).toBeUndefined()
  expect(objectControlAt(layout('divider'), { x: .5, y: .3 })).toBeUndefined()
  expect(layout('fixed-text').resize).toHaveLength(0)
  expect(layout('fixed-text').rotation).toBeDefined()
  expect(layout('move-only').outline[0]).toMatchObject({ x: expect.closeTo(80), y: expect.closeTo(90) })
  expect(layout('move-only').resize).toHaveLength(0)
  expect(layout('move-only').rotation).toBeUndefined()
  const rotated = objectControlLayout(bounds, 90, 400, 300, undefined, undefined, 'divider')
  const right = rotated.resize[0]!
  expect(objectControlAt(rotated, { x: (right.x + 11) / 400, y: right.y / 300 })).toBe('right')
  expect(objectControlAt(rotated, { x: right.x / 400, y: (right.y + 11) / 300 })).toBeUndefined()
})

test('rotation artwork and its complete touch target remain in the visible page region', () => {
  const viewport = { x: .1, y: .1, width: .8, height: .7 }
  const controls = objectControlLayout([.3, .55, .7, .78], 0, 400, 500, viewport)
  const rotation = controls.rotation!
  expect(rotation).toBeDefined()
  expect(rotation.side).toBe('top')
  expect(rotation.center.x - 22).toBeGreaterThanOrEqual(viewport.x * 400)
  expect(rotation.center.y - 22).toBeGreaterThanOrEqual(viewport.y * 500)
  expect(rotation.center.y + 22).toBeLessThanOrEqual((viewport.y + viewport.height) * 500)
  expect(objectControlAt(controls, { x: rotation.center.x / 400, y: rotation.center.y / 500 })).toBe('rotate')
  for (const control of controls.resize) {
    expect(Math.hypot(rotation.center.x - control.x, rotation.center.y - control.y)).toBeGreaterThanOrEqual(10 + Math.hypot(control.width, control.height) / 2 + 4)
  }
})

test('rotation uses physical page axes and preserves continuous angles without default snapping', () => {
  const bounds = [.2, .2, .8, .8] as const
  expect(rotatedObjectAngle(bounds, { x: .7, y: .9 }, { x: .3, y: .9 }, 800, 400, 350)).toBeCloseTo(80)
  const angle = rotatedObjectAngle(bounds, { x: .7, y: .9 }, { x: .51, y: .9 }, 800, 400, 0)
  expect(angle).toBeGreaterThan(40)
  expect(angle).toBeLessThan(45)
  expect(rotatedObjectAngle(bounds, { x: .7, y: .9 }, { x: .5, y: .5 }, 800, 400, 23.75)).toBe(23.75)
})

test('side grips use the rotated edge axis for both hit and resize', () => {
  const bounds = [.25, .25, .75, .75] as const
  expect(objectHandleAt(bounds, { x: .5, y: .75 }, 400, 400, 90)).toBe('right')
  expect(pdfResizeCursor('right', 90)).toBe('ns-resize')
  expect(movedObjectBounds(bounds, .125, .125, 400, 400, 'top')).toEqual([.25, .375, .75, .75])
})

const nativeResize = { keepRatio: true, minimumWidth: 20 / 600, minimumHeight: 20 / 400 }

test.each([
  ['top-left', .1, 0, .4], ['top-right', -.1, 0, .4],
  ['bottom-left', .05, -.1, .45], ['bottom-right', -.1, -.05, .45],
] as const)('native %s corner follows the fixed transformer ratio branch', (handle, dx, dy, size) => {
  const before = [.25, .25, .75, .75] as const
  const after = movedObjectBounds(before, dx, dy, 600, 400, handle, 0, nativeResize)
  expect(after[2] - after[0]).toBeCloseTo(size)
  expect(after[3] - after[1]).toBeCloseTo(size)
  expect(after[handle.endsWith('left') ? 2 : 0]).toBeCloseTo(before[handle.endsWith('left') ? 2 : 0])
  expect(after[handle.startsWith('top') ? 3 : 1]).toBeCloseTo(before[handle.startsWith('top') ? 3 : 1])
})

test.each(['top-left', 'top-right', 'bottom-left', 'bottom-right'] as const)(
  'rotated %s resize retains its opposite corner and ratio at the PDF page boundary', handle => {
    const before = [.2, .3, .7, .65] as const, angle = 32, width = 600, height = 400
    const fromLeft = handle.endsWith('left'), fromTop = handle.startsWith('top')
    const x = fromLeft ? -1 : 1, y = fromTop ? -1 : 1, radians = angle * Math.PI / 180
    const dx = (x * width * Math.cos(radians) - y * height * Math.sin(radians)) / width
    const dy = (x * width * Math.sin(radians) + y * height * Math.cos(radians)) / height
    const after = movedObjectBounds(before, dx, dy, width, height, handle, angle, nativeResize)
    const opposite = `${fromTop ? 'bottom' : 'top'}-${fromLeft ? 'right' : 'left'}`
    const fixed = (bounds: typeof before | ReturnType<typeof movedObjectBounds>) => objectCorners(bounds, angle, width, height).find(corner => corner.handle === opposite)!.point
    expect(fixed(after).x).toBeCloseTo(fixed(before).x, 10)
    expect(fixed(after).y).toBeCloseTo(fixed(before).y, 10)
    expect((after[2] - after[0]) / (after[3] - after[1])).toBeCloseTo((before[2] - before[0]) / (before[3] - before[1]))
    expect(after.every(value => Number.isFinite(value) && value >= 0 && value <= 1)).toBe(true)
    expect(after.some(value => value < 1e-9 || value > 1 - 1e-9)).toBe(true)
  })

test('native resize applies the model minimum without forcing tiny objects or zero line axes to grow', () => {
  const bounds = [.2, .2, .8, .5] as const
  const corner = movedObjectBounds(bounds, -10, -10, 600, 400, 'bottom-right', 0, nativeResize)
  expect(corner[2] - corner[0]).toBeCloseTo(.1)
  expect(corner[3] - corner[1]).toBeCloseTo(.05)
  const side = movedObjectBounds(bounds, -10, 1, 600, 400, 'right', 0, nativeResize)
  expect(side[2] - side[0]).toBeCloseTo(20 / 600)
  expect(side[1]).toBe(bounds[1]); expect(side[3]).toBe(bounds[3])
  const tiny = [.2, .2, .21, .215] as const
  movedObjectBounds(tiny, 0, 0, 600, 400, 'bottom-right', 0, nativeResize).forEach((value, index) => expect(value).toBeCloseTo(tiny[index]!))
  const line = movedObjectBounds([.3, .2, .3, .7], 0, .1, 600, 400, 'top', 0, nativeResize)
  expect(line[0]).toBeCloseTo(.3); expect(line[2]).toBeCloseTo(.3)
  expect(line.every(Number.isFinite)).toBe(true)
})

test('imported off-page bounds keep their fixed anchor and never extend their existing overflow', () => {
  const before = [-.2, .2, .6, .8] as const
  const after = movedObjectBounds(before, .1, 0, 600, 400, 'bottom-right', 0, nativeResize)
  expect(after[0]).toBeCloseTo(-.2)
  expect(after[1]).toBeCloseTo(.2)
  expect(after[2]).toBeCloseTo(.7)
  expect((after[2] - after[0]) / (after[3] - after[1])).toBeCloseTo(.8 / .6)
  movedObjectBounds(before, -.1, -.1, 600, 400, 'top-left', 0, nativeResize)
    .forEach((value, index) => expect(value).toBeCloseTo(before[index]!))
})

test('a locked object keeps its outline without advertising resize handles', () => {
  const frame = objectFrameCommands([.1, .2, .8, .9], 45, 600, 400, '#246', '#fff', 1, false)
  expect(frame).toHaveLength(4)
  expect(frame.every(command => command.kind === 'line')).toBe(true)
})

test('发行包文本框按 PDF 点落位，反向窄拖绘不缩成零宽或回退为默认框', () => {
  expect(pdfTextPlacementBounds({ x: 0, y: 0 }, 600, 800)).toEqual([0, 0, 132 / 600, 33 / 800])
  expect(pdfTextPlacementBounds({ x: .5, y: .5 }, 600, 800, { x: .4, y: .5 })).toEqual([.4, .5, .5, .5 + 15 / 800])
  expect(pdfTextPlacementBounds({ x: 0, y: 0 }, 11, 800)).toBeUndefined()
})

test('vertical click swaps the clipped horizontal preset but dragging preserves supplied extents', () => {
  const origin = { x: 0, y: 0 }
  expect(pdfTextPlacementBounds(origin, 600, 800, undefined, true)).toEqual([0, 0, 33 / 600, 132 / 800])
  expect(pdfTextPlacementBounds(origin, 600, 800, { x: .3, y: .2 }, true)).toEqual([0, 0, .3, .2])
})

test('table placement uses native per-cell defaults and validates the pending picker limits', () => {
  const spec = { kind: 'table' as const, rows: 3, columns: 4 }
  const bounds = pdfPlacementBounds(spec, { x: .1, y: .2 }, 400, 600)!
  expect((bounds[2] - bounds[0]) * 400).toBeCloseTo(288)
  expect((bounds[3] - bounds[1]) * 600).toBeCloseTo(81)
  const tiny = pdfPlacementBounds(spec, { x: 1, y: 1 }, 400, 600, { x: 1, y: 1 })!
  expect((tiny[2] - tiny[0]) * 400).toBeCloseTo(96)
  expect((tiny[3] - tiny[1]) * 600).toBeCloseTo(54)
  expect(tiny[2]).toBe(1)
  expect(tiny[3]).toBe(1)
  for (const rows of [0, -1, 1.5, 51, NaN]) expect(pdfPlacementBounds({ ...spec, rows }, { x: 0, y: 0 }, 400, 600)).toBeUndefined()
})

test('rotated table placement keeps physical dimensions and its Canvas preview divides every cell', () => {
  const spec = { kind: 'table' as const, rows: 3, columns: 4 }
  const bounds = pdfPlacementBounds(spec, { x: .1, y: .2 }, 600, 400, undefined, 90)!
  expect((bounds[2] - bounds[0]) * 600).toBeCloseTo(81)
  expect((bounds[3] - bounds[1]) * 400).toBeCloseTo(288)
  const commands = pdfPlacementPreview(spec, bounds, 600, 400, 1, 1, '#123456', 'rgba(18,52,86,.06)', 'rgba(18,52,86,.4)', 90)
  expect(commands.filter(command => command.kind === 'line')).toHaveLength(5)
  expect(commands[0]).toMatchObject({ kind: 'rect', fill: 'rgba(18,52,86,.06)', dash: [5, 3] })
})
