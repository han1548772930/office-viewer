import assert from 'node:assert/strict'
import { test } from 'vitest'
import { dashedStrokeLines } from '../../src/rendering/dashed-stroke.ts'
import { pixelAlignedStrokeRects } from '../../src/rendering/geometry.ts'

const line = options => ({ kind: 'line', x1: 0, y1: 0, x2: 24, y2: 0, color: '#ffffff', width: 3, dash: [0, 8], lineCap: 'round', ...options })
const positions = commands => commands.map(command => [command.x1, command.y1, command.x2, command.y2])

test('zero-length round dashes preserve the fixed white dots instead of becoming an empty copy outline', () => {
  assert.deepEqual(positions(dashedStrokeLines(line())), [[0, 0, 0, 0], [8, 0, 8, 0], [16, 0, 16, 0]])
  assert.equal(dashedStrokeLines(line()).every(command => command.lineCap === 'round' && command.width === 3 && !command.dash), true)
  assert.deepEqual(dashedStrokeLines(line({ lineCap: 'butt' })), [])
})

test('copy phase advances in the fixed negative direction without moving the logical frame', () => {
  const first = dashedStrokeLines(line({ dashOffset: -0.6 })), wrapped = dashedStrokeLines(line({ dashOffset: -160.6 }))
  assert.ok(Math.abs(first[0].x1 - 0.6) < 1e-10)
  assert.ok(Math.abs(first[0].x1 - wrapped[0].x1) < 1e-10)
  assert.equal(first[0].y1, 0); assert.equal(first[0].width, 3)
})

test('rectangle phase continues around corners and across independently clipped frozen panes', () => {
  const frame = { kind: 'rect', x: 0, y: 0, width: 10, height: 9, fill: 'transparent', stroke: '#ffffff', strokeWidth: 3,
    dash: [0, 8], dashOffset: 0, lineCap: 'round' }
  const all = dashedStrokeLines(frame)
  assert.ok(all.some(point => point.x1 === 10 && point.y1 === 6))
  const clipped = dashedStrokeLines({ ...frame, clip: { x: 8, y: 1, width: 6, height: 9 } })
  for (const point of clipped) assert.ok(all.some(original => original.x1 === point.x1 && original.y1 === point.y1))
  assert.ok(clipped.some(point => point.x1 === 10 && point.y1 === 6))
})

test('a remote small viewport clips the work while preserving the original long-path phase', () => {
  const result = dashedStrokeLines(line({ x1: -10_000_000, x2: 10_000_000, clip: { x: 0, y: -2, width: 100, height: 4 } }))
  assert.ok(result.length >= 12 && result.length <= 14)
  assert.equal(result.every(point => point.x1 % 8 === 0), true)
})

test('ordinary positive dashes, odd patterns and fractional phase have consistent path semantics', () => {
  assert.deepEqual(positions(dashedStrokeLines(line({ x2: 12, dash: [4, 2], dashOffset: 1, lineCap: 'butt' }))),
    [[0, 0, 3, 0], [5, 0, 9, 0], [11, 0, 12, 0]])
  assert.deepEqual(positions(dashedStrokeLines(line({ x2: 10, dash: [2], lineCap: 'butt' }))),
    [[0, 0, 2, 0], [4, 0, 6, 0], [8, 0, 10, 0]])
})

test('fractional zoom and offset never leave an unrepresentable tail at a dash boundary', () => {
  const result = dashedStrokeLines(line({ x2: 96.2, dash: [5.2, 3.9], dashOffset: 1.3, lineCap: 'butt' }))
  assert.equal(result.length, 11)
  for (const [index, segment] of result.entries()) {
    assert.ok(Math.abs(segment.x1 - Math.max(0, 9.1 * index - 1.3)) < 1e-10)
    assert.ok(Math.abs(segment.x2 - Math.min(96.2, 9.1 * index + 3.9)) < 1e-10)
  }
})

test('a valid pattern below representable coordinate precision does not abort the frame', () => {
  assert.deepEqual(positions(dashedStrokeLines(line({ x2: 100, dash: [1e-20, 1e-20], lineCap: 'butt' }))), [[0, 0, 100, 0]])
})

test('invalid dash data rejects and round caps never take the solid pixel rectangle shortcut', () => {
  for (const dash of [[-1, 2], [Infinity], [NaN]]) assert.throws(() => dashedStrokeLines(line({ dash })))
  assert.throws(() => dashedStrokeLines(line({ dashOffset: NaN })))
  assert.equal(dashedStrokeLines(line({ dash: [0, 0] })), undefined)
  assert.equal(pixelAlignedStrokeRects(line({ pixelSnap: true }), 2, 2, 2), undefined)
  assert.equal(pixelAlignedStrokeRects({ ...line({ pixelSnap: true }), dash: undefined }, 2, 2, 2), undefined)
})

test('grid and author border widths cancel DPR while selection outlines keep CSS-pixel thickness', () => {
  const grid = { kind: 'line', x1: 10, y1: 0, x2: 10, y2: 20, color: '#000000', width: 1, pixelSnap: true, physicalPixelWidth: true }
  for (const dpr of [1, 1.25, 1.5, 2, 3]) {
    const physical = pixelAlignedStrokeRects(grid, dpr, dpr, dpr)[0]
    const selection = pixelAlignedStrokeRects({ ...grid, physicalPixelWidth: false }, dpr, dpr, dpr)[0]
    assert.ok(Math.abs(physical.width * dpr - 1) < 1e-10)
    assert.ok(Math.abs(selection.width * dpr - Math.round(dpr)) < 1e-10)
  }
  const result = dashedStrokeLines({ ...line({ dash: [4, 2], lineCap: 'butt' }), physicalPixelWidth: true })
  assert.equal(result.every(segment => segment.physicalPixelWidth === true), true)
})
