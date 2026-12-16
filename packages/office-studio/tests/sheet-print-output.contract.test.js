import assert from 'node:assert/strict'
import { afterEach, test, vi } from 'vitest'
vi.mock('../src/features/sheet-print/sheet-print-scene.ts', () => ({ createSheetPrintPageScene: vi.fn((_resources, page) => ({ scene: { width: page.size.w, height: page.size.h, commands: [{ kind: 'rect', x: 0, y: 0, width: 50, height: 20, fill: '#ff0000' }] }, dispose: vi.fn() })) }))
vi.mock('../src/rendering/createRenderSurface.ts', () => ({ createRenderSurface: vi.fn() }))
import { outputSheetPrint } from '../src/features/sheet-print/sheet-print-output.ts'
import { createSheetPrintPageScene } from '../src/features/sheet-print/sheet-print-scene.ts'
import { createRenderSurface } from '../src/rendering/createRenderSurface.ts'
import { createCanvas2DDriver } from '../src/rendering/canvas2d.ts'
afterEach(() => { vi.unstubAllGlobals(); vi.clearAllMocks(); vi.useRealTimers() })
function platform({ encode = true, decode = () => Promise.resolve() } = {}) {
  const frames = [], canvases = [], revoked = [], calls = []
  const element = tag => ({ tag, children: [], style: { setProperty(key, value) { this[key] = value } }, setAttribute() {}, appendChild(value) { this.children.push(value) }, remove() { this.removed = true } })
  const createElement = tag => {
    if (tag === 'canvas') {
      const canvas = { width: 0, height: 0, getContext: () => ({ setTransform() {}, clearRect() {}, save() {}, restore() {}, fillRect: (...args) => calls.push(['fill', ...args]) }),
        toBlob: done => queueMicrotask(() => done(encode ? new Blob(['actual raster'], { type: 'image/png' }) : null)) }; canvases.push(canvas); return canvas
    }
    if (tag === 'iframe') {
      const frame = element(tag), doc = { open() {}, write() {}, close() {}, head: element('head'), body: element('body'), createElement, fonts: { ready: Promise.resolve() } }, events = new EventTarget()
      frame.contentDocument = doc; frame.contentWindow = { addEventListener: events.addEventListener.bind(events), removeEventListener: events.removeEventListener.bind(events), focus() {}, print: () => { calls.push(['print']); events.dispatchEvent(new Event('afterprint')) } }
      frames.push(frame); return frame
    }
    if (tag === 'img') return { ...element(tag), decode }
    return element(tag)
  }
  vi.stubGlobal('document', { createElement, body: element('body') }); let urls = 0
  vi.stubGlobal('URL', { createObjectURL: () => `blob:page-${++urls}`, revokeObjectURL: value => revoked.push(value) })
  createRenderSurface.mockImplementation(async host => {
    const canvas = createElement('canvas'), driver = createCanvas2DDriver(canvas); host.appendChild(canvas)
    return { backend: driver.backend, canvas, resize: driver.resize, render: driver.render, dispose: () => { driver.dispose(); canvas.remove?.() } }
  })
  return { frames, canvases, revoked, calls }
}
function resources(count = 2, size = { w: 240, h: 200 }) { return { workbook: { name: '<literal workbook>' }, estimatedWorkingBytes: 0,
  plan: { pages: Array.from({ length: count }, (_, index) => ({ id: String(index), sheetName: 'Data', sheetNumber: index + 1, size })) } } }
test('all pages encode before invoking print and afterprint releases frame and object URLs', async () => {
  const p = platform(), output = await outputSheetPrint(resources(), { beforePrint: () => { assert.equal(p.frames[0].contentDocument.body.children.length, 2); assert.equal(createSheetPrintPageScene.mock.calls.length, 2) } })
  assert.equal(output, true); assert.equal(p.calls.filter(call => call[0] === 'print').length, 1); assert.equal(p.frames[0].removed, true); assert.equal(p.revoked.length, 2)
  assert.equal(createRenderSurface.mock.calls[0][1].preferredBackend, 'webgpu')
  assert.ok(p.canvases.every(canvas => canvas.width === 1 && canvas.height === 1))
})

test('print encoding captures each presentation frame before it expires on a later task', async () => {
  const p = platform(), captured = []
  let expires, frameAvailable = false
  createRenderSurface.mockImplementation(async () => ({
    backend: 'webgpu', resize() {},
    canvas: { toBlob(done) {
      captured.push(frameAvailable)
      const blob = new Blob([frameAvailable ? 'painted page' : 'cleared presentation'], { type: 'image/png' })
      queueMicrotask(() => done(blob))
    } },
    render() { frameAvailable = true; expires = setTimeout(() => { frameAvailable = false }, 0) },
    dispose() { clearTimeout(expires) },
  }))
  await outputSheetPrint(resources())
  assert.deepEqual(captured, [true, true], 'every encoded page must contain its submitted frame')
  assert.equal(p.calls.filter(call => call[0] === 'print').length, 1)
  assert.equal(p.revoked.length, 2)
})
test('encoding failure calls no print and disposes the current page and frame', async () => {
  const p = platform({ encode: false }); await assert.rejects(outputSheetPrint(resources()), /SHEET_PRINT_ENCODING/)
  assert.equal(p.calls.some(call => call[0] === 'print'), false); assert.equal(p.frames[0].removed, true)
  assert.equal(createSheetPrintPageScene.mock.results[0].value.dispose.mock.calls.length, 1)
})
test('last-moment permission failure rejects before print and frees every encoded page', async () => {
  const p = platform(); await assert.rejects(outputSheetPrint(resources(), { beforePrint: () => { throw new Error('PRINT_PERMISSION_CHANGED') } }), /PRINT_PERMISSION_CHANGED/)
  assert.equal(p.calls.some(call => call[0] === 'print'), false); assert.equal(p.revoked.length, 2); assert.equal(p.frames[0].removed, true)
})
test('oversized bitmap allocations are refused before resizing the Canvas backing store', async () => {
  const p = platform(); await assert.rejects(outputSheetPrint(resources(1, { w: 10000, h: 10000 })), /SHEET_PRINT_LIMIT/)
  assert.equal(p.calls.some(call => call[0] === 'fill'), false); assert.equal(p.frames[0].removed, true)
})
test('cancel while a browser image decode is pending settles promptly and revokes that image', async () => {
  let began; const started = new Promise(resolve => { began = resolve }), p = platform({ decode: () => { began(); return new Promise(() => {}) } }), controller = new AbortController(), output = outputSheetPrint(resources(), { signal: controller.signal })
  await started; controller.abort(); await assert.rejects(output, /取消/)
  assert.equal(p.frames[0].removed, true); assert.equal(p.revoked.length, 1); assert.equal(p.calls.some(call => call[0] === 'print'), false)
})
test('canceling GPU initialization releases a late surface instead of attaching it to a dead task', async () => {
  const p = platform(), controller = new AbortController(); let start, finish
  const started = new Promise(resolve => { start = resolve }), dispose = vi.fn()
  createRenderSurface.mockImplementation(() => { start(); return new Promise(resolve => { finish = resolve }) })
  const output = outputSheetPrint(resources(), { signal: controller.signal }); await started; controller.abort(); await assert.rejects(output, /取消/)
  finish({ dispose }); for (let count = 0; count < 5; count++) await Promise.resolve()
  assert.equal(dispose.mock.calls.length, 1); assert.equal(p.frames[0].removed, true)
})
