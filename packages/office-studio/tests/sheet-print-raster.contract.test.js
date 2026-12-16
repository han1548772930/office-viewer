import assert from 'node:assert/strict'
import { afterEach, test, vi } from 'vitest'
import { captureSheetScreenshot, writeSheetScreenshotClipboard } from '../src/features/sheet-print/sheet-print-screenshot.ts'
import { prepareSheetPrintShape } from '../src/features/sheet-print/sheet-print-shapes.ts'
afterEach(() => vi.unstubAllGlobals())
function platform() {
  const canvases = [], paths = [], calls = [], encoded = []
  vi.stubGlobal('Path2D', class {
    constructor(source) { this.source = source; this.operations = []; paths.push(this) }
    rect(...args) { this.operations.push(['rect', ...args]) } ellipse(...args) { this.operations.push(['ellipse', ...args]) }
    moveTo(...args) { this.operations.push(['moveTo', ...args]) } lineTo(...args) { this.operations.push(['lineTo', ...args]) } closePath() {} quadraticCurveTo() {}
    bezierCurveTo(...args) { this.operations.push(['bezierCurveTo', ...args]) }
  })
  vi.stubGlobal('document', { createElement: tag => {
    assert.equal(tag, 'canvas'); const context = { setTransform() {}, clearRect() {}, transform() {}, save() {}, restore() {}, beginPath() {}, rect() {}, clip() {}, scale() {}, translate() {}, rotate() {},
      fill: path => calls.push(['pathFill', path]), stroke: path => calls.push(['pathStroke', path]), fillRect() {}, strokeRect() {}, moveTo() {}, lineTo() {}, setLineDash() {},
      fillText: text => calls.push(['text', text]), drawImage: source => calls.push(['image', source]), measureText: text => ({ width: text.length * 7 }) },
      canvas = { width: 0, height: 0, getContext: () => context, toDataURL: () => { encoded.push({ width: canvas.width, height: canvas.height }); return 'data:image/png;base64,UE5H' } }
    canvases.push(canvas); return canvas
  } })
  return { canvases, paths, calls, encoded }
}
const shape = source => ({ id: 'shape', sheetId: 's', geometry: { width: 100, height: 50, matrix: { a: 0, b: 1, c: -1, d: 0, e: 30, f: 40 } }, source,
  shapeData: { version: 1, fill: { kind: 'solid', color: '#f00' }, stroke: { fill: { kind: 'solid', color: '#000' }, width: 2 } } })
const context = () => ({ sheet: { id: 's', name: 'Data', rowCount: 5, columnCount: 5, defaultRowHeight: 20, defaultColumnWidth: 40, cells: { A1: { value: 'Actual cell', rawValue: 'Actual cell' } } },
  range: { startRow: 0, endRow: 1, startCol: 0, endCol: 1 }, imageSource: () => undefined, canViewCell: () => true })
test('SVG shape paths retain their actual curves, viewbox and authored affine transform', () => {
  const p = platform(), source = { kind: 'path', path: 'M0 0 C10 0 10 10 20 10 Z', viewBox: { left: 0, top: 0, width: 20, height: 10 } }, output = prepareSheetPrintShape(shape(source), 1024 * 1024)
  assert.ok(p.paths[0].operations.some(operation => operation[0] === 'bezierCurveTo')); assert.equal(p.calls[0][0], 'pathFill'); assert.deepEqual(output.command.matrix, { a: 0, b: 1, c: -1, d: 0, e: 74, f: 66 })
  assert.deepEqual([output.canvas.width, output.canvas.height], [252, 152])
  const pixelBytes = output.canvas.width * output.canvas.height * 4, allocated = p.canvases.length
  assert.ok(output.bytes > pixelBytes, 'the budget includes retained paths as well as bitmap pixels')
  assert.throws(() => prepareSheetPrintShape(shape(source), pixelBytes), /SHEET_SHAPE_LIMIT/)
  assert.equal(p.canvases.length, allocated, 'insufficient path budget rejects before allocating a Canvas')
  output.dispose()
})
test('real ellipse presets use an ellipse path and unsupported geometry refuses a placeholder', () => {
  const p = platform(); prepareSheetPrintShape(shape({ kind: 'preset', preset: 'ellipse' }), 1024 * 1024)
  assert.ok(p.paths[0].operations.some(operation => operation[0] === 'ellipse'))
  assert.throws(() => prepareSheetPrintShape(shape({ kind: 'preset', preset: 'unknown' }), 1024 * 1024), /SHEET_SHAPE_PRESET/)
  prepareSheetPrintShape(shape({ kind: 'preset', preset: 'roundRect', adjustments: { adj: 30000 } }), 1024 * 1024)
  assert.ok(p.paths.at(-1).operations.some(operation => operation[0] === 'ellipse' || operation[0] === 'bezierCurveTo'))
})
test('synchronous screenshots call actual cell drawing and encode before releasing the backing store', () => {
  const p = platform(), source = captureSheetScreenshot(context())
  assert.equal(source, 'data:image/png;base64,UE5H'); assert.ok(p.calls.some(call => call[0] === 'text' && call[1] === 'Actual cell'))
  assert.deepEqual(p.encoded[0], { width: 121, height: 61 }); assert.ok(p.canvases.every(canvas => canvas.width === 1 || canvas.height === 0))
})
test('including row/column headings changes 1.5x output extent without changing the source sheet', () => {
  const p = platform(), value = context(), before = JSON.stringify(value.sheet); captureSheetScreenshot({ ...value, includeHeaders: true })
  assert.deepEqual(p.encoded[0], { width: 187, height: 100 }); assert.equal(JSON.stringify(value.sheet), before)
})
test('unprepared required cell images and watermarks refuse silent media loss', () => {
  platform(); const value = context(); value.sheet.cells.A1.image = { resource: { id: 'pending', source: 'data:image/png;base64,UE5H', width: 10, height: 10, mimeType: 'image/png' } }
  assert.throws(() => captureSheetScreenshot(value), /SHEET_SCREENSHOT_MEDIA/)
  assert.throws(() => captureSheetScreenshot({ ...context(), watermark: true }), /SHEET_SCREENSHOT_WATERMARK/)
})
test('oversized screenshot ranges reject before allocating a Canvas output surface', () => {
  const p = platform(); assert.throws(() => captureSheetScreenshot({ ...context(), range: { startRow: 0, endRow: 1048575, startCol: 0, endCol: 16383 } }), /SHEET_SCREENSHOT_LIMIT/)
  assert.equal(p.encoded.length, 0)
})
test('clipboard writes consume the actual PNG bytes and recheck current ownership', async () => {
  let bytes; vi.stubGlobal('ClipboardItem', class { constructor(items) { this.items = items } }); vi.stubGlobal('navigator', { clipboard: { write: async items => { bytes = await items[0].items['image/png'] } } })
  assert.equal(await writeSheetScreenshotClipboard('data:image/png;base64,UE5H', () => true), true); assert.equal(await bytes.text(), 'PNG')
  let call = 0; await assert.rejects(writeSheetScreenshotClipboard('data:image/png;base64,UE5H', () => ++call < 2), /SHEET_PRINT_STALE/)
})
