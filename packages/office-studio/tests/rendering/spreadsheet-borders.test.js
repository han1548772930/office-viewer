import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createSheetBorderLines, sheetBorderDashPattern } from '../../src/rendering/spreadsheet/borders.ts'
import { createSpreadsheetScene } from '../../src/rendering/spreadsheet/scene.ts'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout.ts'
import { pixelAlignedLineStroke, pixelAlignedRectStroke, pixelAlignedStrokeRects } from '../../src/rendering/geometry.ts'
import { editorOutlineCommands } from '../../src/rendering/editor-outline.ts'
import { sheetHeaderDragCommands } from '../../src/rendering/spreadsheet/header-drag.ts'

const round = value => Math.round(value * 1e6) / 1e6
const viewport = { width: 420, height: 230, scrollLeft: 0, scrollTop: 0, zoom: 1 }
const pen = { style: 'thin', color: '#123456' }
const primary = '#246bfd'
const geometry = (cells, extra = {}) => new SpreadsheetGeometry({ id: 'merged-borders', name: 'Borders', cells,
  rowCount: 20, columnCount: 8, defaultRowHeight: 24, defaultColumnWidth: 80, ...extra })
const scene = (grid, view = viewport) => createSpreadsheetScene(grid, view, { activeCell: 'A5', selectedCells: [] })
const colored = (result, color = '#123456') => result.commands.filter(command => command.kind === 'line' && command.color === color)

test('grid thickness stays uniform in backing pixels across fractional scales, scroll positions and zoom', () => {
  const whole = value => assert.ok(Math.abs(value - Math.round(value)) < 1e-7, `device coordinate ${value} must be integral`)
  for (const dpr of [1, 1.25, 1.5, 1.75, 2, 2.5, 3]) {
    const sx = Math.round(601.25 * dpr) / 601.25, sy = Math.round(403.5 * dpr) / 403.5
    for (const zoom of [.67, .8, 1, 1.1, 1.25, 1.75]) {
      for (let row = 0; row < 30; row++) {
        const rect = { x: 44 + 83 * zoom - 17.3, y: 26 + row * 23 * zoom - 11.7, width: 83 * zoom, height: 23 * zoom }
        const [top, bottom, left, right] = pixelAlignedRectStroke(rect, 1, sx, sy, dpr)
        for (const band of [top, bottom, left, right]) {
          whole(band.x * sx); whole(band.y * sy); whole(band.width * sx); whole(band.height * sy)
        }
        assert.equal(round(top.height * sy), Math.round(dpr))
        assert.equal(round(bottom.height * sy), Math.round(dpr))
        assert.equal(round(left.width * sx), Math.round(dpr))
        assert.equal(round(right.width * sx), Math.round(dpr))
        const vertical = pixelAlignedLineStroke({ x1: rect.x, x2: rect.x, y1: rect.y, y2: rect.y + rect.height }, 1, sx, sy, dpr)
        assert.equal(vertical.x, left.x); assert.equal(vertical.width, left.width)
        const next = pixelAlignedRectStroke({ ...rect, x: rect.x + rect.width }, 1, sx, sy, dpr)
        assert.equal(next[2].x, right.x); assert.equal(next[2].width, right.width)
      }
    }
  }
})

test('selection and fill preview keep all four sides equally thick on uneven backing scales', () => {
  const width = 601.25, height = 403.5, dpr = 1.5
  const sx = Math.round(width * dpr) / width, sy = Math.round(height * dpr) / height
  assert.ok(sx > dpr && sy < dpr, 'the two axes must straddle the same rounding threshold')
  const viewport = { width, height, zoom: 1.17, scrollLeft: 17.3, scrollTop: 11.7 }
  const result = createSpreadsheetScene(geometry({}), viewport, {
    activeCell: 'B3', selectedCells: [], fillPreviewRange: { startRow: 5, endRow: 7, startColumn: 2, endColumn: 3 }, interactionTheme: { primary },
  })
  const frames = result.commands.filter(command => command.kind === 'rect' && command.stroke === primary)
  assert.equal(frames.length, 2)
  assert.ok(frames.every(command => command.pixelSnap && command.clip))
  for (const command of frames) {
    const sides = pixelAlignedStrokeRects(command, sx, sy, dpr)
    const thickness = sides.map((side, index) => round(index < 2 ? side.height * sy : side.width * sx))
    const expected = Math.round(command.strokeWidth * dpr)
    assert.deepEqual(thickness, [expected, expected, expected, expected])
    assert.ok(sides.every(side => round(side.x * sx) % 1 === 0 && round(side.y * sy) % 1 === 0))
    assert.equal(round((sides[0].y + sides[0].height) * sy), round(sides[2].y * sy), 'corner ink must join')
  }
})

test('a scrolled selection does not create a false end inside the frozen pane or redraw its headers', () => {
  const grid = geometry({}, { freeze: { rows: 1, columns: 1 } })
  const view = { ...viewport, zoom: 1.17, scrollTop: 40.3, scrollLeft: 100.3 }
  const source = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }
  const result = createSpreadsheetScene(grid, view, { activeCell: 'A1', selectedCells: [], selectedRanges: [source], suppressFillHandle: true, interactionTheme: { primary } })
  const frames = result.commands.filter(command => command.kind === 'rect' && command.stroke === primary)
  assert.equal(frames.length, 1)
  const [frame] = frames, ink = pixelAlignedStrokeRects(frame, 1.51, 1.49, 1.5)
  assert.equal(ink.length, 2, 'only the top and left range edges belong to the visible frozen pane')
  assert.ok(ink.every(side => (side.x + side.width) * 1.51 <= Math.round((frame.clip.x + frame.clip.width) * 1.51) + 1e-7))
  const headers = result.commands.filter(command => command.kind === 'text')
  assert.equal(headers.filter(command => command.text === 'A').length, 1)
  assert.equal(headers.filter(command => command.text === '1').length, 1)
})

test('a shared fractional pane edge partitions a translucent stroke without a duplicate pixel', () => {
  const line = { kind: 'line', x1: 0, y1: 11.17, x2: 90, y2: 11.17, width: 1, color: 'rgba(20,30,40,.5)', pixelSnap: true }
  const edge = 43.62, sx = 1.51, sy = 1.49, dpr = 1.5
  const [a] = pixelAlignedStrokeRects({ ...line, clip: { x: 0, y: 0, width: edge, height: 30 } }, sx, sy, dpr)
  const [b] = pixelAlignedStrokeRects({ ...line, clip: { x: edge, y: 0, width: 90 - edge, height: 30 } }, sx, sy, dpr)
  assert.equal(round((a.x + a.width) * sx), Math.round(edge * sx))
  assert.equal(round(b.x * sx), Math.round(edge * sx))
  assert.equal(round(a.height * sy), 2); assert.equal(round(b.height * sy), 2)
  assert.equal(pixelAlignedStrokeRects({ ...line, matrix: { a: 1, b: 0.3, c: 0, d: 1, e: 0, f: 0 } }, sx, sy, dpr), undefined)
})

test('row and column drop guides keep their full thickness on the shared frozen boundary', () => {
  const grid = geometry({}, { freeze: { rows: 2, columns: 2 } })
  const view = { ...viewport, zoom: 1.17, scrollTop: 4.5, scrollLeft: 3.4 }
  const colors = { source: '#0a0a0a', target: '#123456', invalid: '#654321', preview: '#101010' }
  for (const axis of ['row', 'column']) {
    const commands = sheetHeaderDragCommands(grid, view, { axis, source: { start: 0, end: 0 }, destination: 2, allowed: true }, colors)
    const guide = commands.at(-1), [stroke] = pixelAlignedStrokeRects(guide, 1.51, 1.49, 1.5)
    assert.equal(guide.color, colors.target); assert.equal(guide.clip, undefined)
    assert.equal(round(axis === 'row' ? stroke.height * 1.49 : stroke.width * 1.51), 6)
    assert.ok(commands.slice(0, -1).every(command => command.kind === 'rect' && command.clip))
  }
})

test('screen-aligned drawing frames close corners, while a shear keeps all vector edges', () => {
  const points = [{ x: 30.5, y: 20.3 }, { x: 50.5, y: 20.3 }, { x: 50.5, y: 38.9 }, { x: 30.5, y: 38.9 }]
  const [upright] = editorOutlineCommands(points, '#123456', 1)
  assert.equal(upright.kind, 'rect'); assert.equal(upright.pixelSnap, true)
  const sheared = points.map(point => ({ x: point.x + point.y * .2, y: point.y }))
  const rotated = editorOutlineCommands(sheared, '#123456', 1)
  assert.equal(rotated.length, 4)
  assert.ok(rotated.every(command => command.kind === 'line' && !command.pixelSnap))
  assert.equal(rotated[1].x2, sheared[2].x)
})

test('grid scene requests pixel alignment without changing authored border geometry', () => {
  const result = scene(geometry({ A1: { value: 'text', border: { right: pen } } }), { ...viewport, zoom: 1.25, scrollLeft: 17.3 })
  const grid = result.commands.filter(command => command.kind === 'rect' && ['#d5d7dc', '#E3E5EA'].includes(command.stroke))
  assert.ok(grid.length > 10)
  assert.ok(grid.every(command => command.pixelSnap === true))
  assert.ok(colored(result).every(command => command.pixelSnap === true && command.physicalPixelWidth === true))
  assert.equal(pixelAlignedLineStroke({ x1: 1, y1: 1, x2: 5, y2: 3 }, 1, 1.25, 1.25, 1.25), undefined)
})

test('dash clipping retains its original phase even when the visible side starts inside a distant cycle', () => {
  const lines = createSheetBorderLines(0, 0, 1000, 0, 'dashed', '#123456', 1, { x: 101, y: -2, width: 18, height: 4 })
  assert.deepEqual(lines.map(line => [round(line.x1), round(line.x2)]), [[102, 105], [108, 111], [114, 117]])
  const reverse = createSheetBorderLines(1000, 0, 0, 0, 'dashed', '#123456', 1, { x: 881, y: -2, width: 18, height: 4 })
  assert.deepEqual(reverse.map(line => [round(line.x1), round(line.x2)]), [[898, 895], [892, 889], [886, 883]])
  assert.deepEqual(sheetBorderDashPattern('slant-dash-dot'), [2, 5, 2, 2, 5, 2])
})

test('dash geometry is bounded by the visible interval for long horizontal and diagonal borders', () => {
  const clip = { x: 10_000_001, y: -2, width: 300, height: 4 }
  const lines = createSheetBorderLines(0, 0, 30_000_000, 0, 'dotted', '#123456', 1, clip)
  assert.ok(lines.length > 70 && lines.length < 85)
  assert.ok(lines.every(line => line.x1 >= clip.x - .5 && line.x2 <= clip.x + clip.width + .5))
  const diagonal = createSheetBorderLines(0, 0, 30_000_000, 30_000_000, 'dash-dot', '#123456', 1,
    { x: 20_000_000, y: 20_000_000, width: 300, height: 300 })
  assert.ok(diagonal.length > 50 && diagonal.length < 120)
  assert.deepEqual(createSheetBorderLines(0, 0, 1000, 0, 'thin', '#123456', 1, { x: 100, y: 5, width: 300, height: 10 }), [])
})

test('double geometry and hair dash lengths zoom while pen widths remain stable', () => {
  const clip = { x: -10, y: -10, width: 100, height: 100 }
  const double = createSheetBorderLines(0, 0, 40, 40, 'double', '#123456', 2, clip)
  assert.equal(double.length, 2)
  assert.ok(Math.abs(double[0].x1 + double[0].y1) < 1e-12)
  assert.ok(Math.abs(Math.hypot(double[0].x1, double[0].y1) - 1.6) < 1e-12)
  assert.equal(double[0].width, 1)
  assert.equal(createSheetBorderLines(0, 0, 40, 0, 'hair', '#123456', 2, clip)[0].width, 1)
  assert.deepEqual(createSheetBorderLines(0, 0, 40, 0, 'none', '#123456', 1, clip), [])
  assert.deepEqual(createSheetBorderLines(0, 0, 40, 0, 'thin', '#123456', 1, { ...clip, width: 0 }), [])
  assert.deepEqual(createSheetBorderLines(NaN, 0, 40, 0, 'thin', '#123456', 1, clip), [])
})

test('double borders keep two separate one-pixel lanes at minimum zoom', () => {
  const clip = { x: 0, y: 0, width: 40, height: 40 }
  const lines = createSheetBorderLines(1, 16.4, 35, 16.4, 'double', '#123456', 0.1, clip)
  for (const dpr of [1, 1.25, 2]) {
    const [top, bottom] = lines.flatMap(line => pixelAlignedStrokeRects(line, dpr, dpr, dpr)).sort((a, b) => a.y - b.y)
    assert.equal(round(top.height * dpr), 1)
    assert.equal(round(bottom.height * dpr), 1)
    assert.ok(round((bottom.y - top.y - top.height) * dpr) >= 1)
  }
})

test('fixed border styles retain their one, two or three pixel pens and default to black without replacing authored colors', () => {
  const clip = { x: -5, y: -5, width: 100, height: 100 }
  for (const zoom of [.5, 1, 2, 4]) for (const [style, width] of [['hair', 1], ['thin', 1], ['medium-dashed', 2], ['thick', 3]]) {
    const lines = createSheetBorderLines(0, 0, 40, 0, style, '#102030', zoom, clip)
    assert.ok(lines.length > 0); assert.ok(lines.every(line => line.width === width && line.physicalPixelWidth === true && line.color === '#102030'))
  }
  const result = scene(geometry({ A1: { value: '', border: { left: { style: 'thin' }, right: 'thin:', bottom: pen } } }))
  const lines = result.commands.filter(command => command.kind === 'line')
  assert.equal(lines.filter(line => line.color === '#000000').length, 2)
  assert.ok(lines.some(line => line.color === pen.color))
})

test('an explicitly cleared physical segment interrupts the imported main-cell merged side', () => {
  const result = scene(geometry({ B1: { value: '', border: { left: pen } }, B2: { value: '', border: { left: null } } }, { merges: ['B1:B3'] }))
  assert.deepEqual(colored(result).map(line => [line.x1, line.y1, line.x2, line.y2]), [
    [124, 26, 124, 50], [124, 74, 124, 98],
  ])
})

test('a merged non-primary edge is painted even when the main cell has no border', () => {
  const result = scene(geometry({ B3: { value: '', border: { bottom: pen } } }, { merges: ['B1:B3'] }))
  assert.deepEqual(colored(result).map(line => [line.x1, line.y1, line.x2, line.y2]), [[124, 98, 204, 98]])
})

test('pane backgrounds and selection fills are flushed before explicit cell borders', () => {
  const result = scene(geometry({ A1: { value: '', border: { right: pen } }, B1: { value: '', background: '#ff0000' } }))
  const edge = result.commands.findIndex(command => command.kind === 'line' && command.color === pen.color)
  const background = result.commands.findIndex(command => command.kind === 'rect' && command.fill === '#ff0000')
  assert.ok(edge > background)
})

test('a million-row merged border produces only current pane segments, including a scrolled main-cell fallback', () => {
  const grid = geometry({ B1: { value: '', border: { left: { ...pen, style: 'dashed' }, diagonalDown: { ...pen, style: 'dotted' } } } },
    { rowCount: 1_048_576, columnCount: 2, merges: ['B1:B1048576'] })
  for (const scrollTop of [0, 20_000_000]) {
    const lines = colored(scene(grid, { ...viewport, scrollTop }))
    assert.ok(lines.length > 10 && lines.length < 250)
    assert.ok(lines.every(line => line.clip.x >= 44 && line.clip.y >= 26))
  }
})
