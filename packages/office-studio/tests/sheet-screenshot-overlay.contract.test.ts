import assert from 'node:assert/strict'
import { afterEach, test, vi } from 'vitest'
import type { DrawCommand, RenderScene } from '../src/rendering/contracts.ts'
import { createBlankSheet } from '../src/domain/model.ts'
import { captureSheetScreenshot } from '../src/features/sheet-print/sheet-print-screenshot.ts'

const raster = vi.hoisted(() => ({ scenes: [] as RenderScene[], dispose: vi.fn() }))
vi.mock('../src/rendering/canvas2d.ts', () => ({ createCanvas2DDriver: () => ({
  resize: vi.fn(), render: (scene: RenderScene) => { raster.scenes.push(scene) }, dispose: raster.dispose,
}) }))
afterEach(() => { raster.scenes.length = 0; vi.clearAllMocks(); vi.unstubAllGlobals() })

// Draft: no test runner, browser or PNG verification has run. The raster spy
// verifies the actual screenshot scene boundary rather than a source-text check.
test('range screenshots keep chart content and remove transient drawing selection and author handles', () => {
  const overlays: DrawCommand[] = [
    { kind: 'image', drawingRef: { kind: 'chart', id: 'c' }, source: {} as CanvasImageSource, x: 70, y: 45, width: 100, height: 60 },
    { kind: 'rect', drawingRef: { kind: 'chart', id: 'c' }, drawingOverlay: true, x: 68, y: 43, width: 104, height: 64,
      fill: 'transparent', stroke: '#123456', strokeWidth: 1 },
    { kind: 'rect', drawingRef: { kind: 'chart', id: 'c' }, drawingOverlay: true, x: 166, y: 101, width: 8, height: 8,
      fill: '#fff', stroke: '#123456', strokeWidth: 1.5 },
  ]
  const saved = [...overlays], canvas = { width: 0, height: 0, toDataURL: () => 'data:image/png;base64,AQID' }
  vi.stubGlobal('document', { createElement: (tag: string) => { assert.equal(tag, 'canvas'); return canvas } })
  const result = captureSheetScreenshot({ sheet: { ...createBlankSheet(), rowCount: 6, columnCount: 6, cells: {}, merges: [] },
    range: { startRow: 0, startCol: 0, endRow: 4, endCol: 4 }, imageSource: () => undefined, canViewCell: () => true,
    overlayCommands: overlays, drawingOrder: [{ kind: 'chart', id: 'c' }] })
  assert.equal(result, 'data:image/png;base64,AQID')
  const charts = raster.scenes[0]!.commands.filter(command => command.drawingRef?.id === 'c')
  assert.equal(charts.length, 1); assert.equal(charts[0]!.kind, 'image')
  assert.equal(raster.scenes[0]!.commands.some(command => command.drawingOverlay), false)
  assert.deepEqual(overlays, saved); assert.equal(raster.dispose.mock.calls.length, 1)
})
