import assert from 'node:assert/strict'
import { afterEach, test, vi } from 'vitest'
import { outputDocumentPrint } from '../src/features/document/printing/document-print-output.ts'
import { createRenderSurface } from '../src/rendering/createRenderSurface.ts'

vi.mock('../src/rendering/createRenderSurface.ts', () => ({ createRenderSurface: vi.fn() }))
vi.mock('../src/features/document/printing/document-print-permissions.ts', () => ({ assertDocumentPrintPages() {} }))
vi.mock('../src/features/document/printing/document-print-scene.ts', () => ({
  DocumentPrintPageRasterOwner: class {
    estimatedBytes = 0
    async preparePage() {}
    scene(_prepared, page) { return page.index + 1 }
    clear() {}
    dispose() {}
  },
}))

afterEach(() => { vi.unstubAllGlobals(); vi.clearAllMocks() })

function printHost() {
  const captured = [], expired = [], revoked = [], decoded = [], papers = [], styles = []
  let frame, activeFrame, grayscaleFrame, printed = 0
  const element = () => ({
    style: { setProperty() {} }, dataset: {}, setAttribute() {}, append() {}, appendChild() {}, remove() { this.removed = true },
  })
  function encode(frame, done) {
    captured.push(frame)
    queueMicrotask(() => done(new Blob(['page'], { type: 'image/png' })))
  }
  const presentation = { width: 120, height: 80, toBlob(done) { encode(activeFrame, done) } }
  const grayscale = {
    getContext: () => ({ drawImage(source) { assert.equal(source, presentation); grayscaleFrame = activeFrame } }),
    toBlob(done) { encode(grayscaleFrame, done) },
  }
  const createElement = tag => {
    if (tag === 'section') {
      const section = element()
      section.style.setProperty = (name, value) => { section.style[name] = value }
      papers.push(section)
      return section
    }
    if (tag === 'style') { const css = element(); styles.push(css); return css }
    if (tag === 'canvas') return grayscale
    if (tag === 'img') return { ...element(), async decode() { decoded.push(this.src) } }
    if (tag === 'iframe') {
      const output = Object.assign(new EventTarget(), {
        focus() {}, print() { printed++; this.dispatchEvent(new Event('afterprint')) },
      })
      frame = { ...element(), contentWindow: output, contentDocument: {
        createElement, open() {}, write() {}, close() {}, body: element(), head: element(),
      } }
      return frame
    }
    return element()
  }
  const dispose = vi.fn()
  createRenderSurface.mockResolvedValue({ canvas: presentation, backend: 'webgpu', resize() {}, dispose,
    render(page) {
      activeFrame = page
      setTimeout(() => { expired.push(page); if (activeFrame === page) activeFrame = undefined }, 0)
    },
  })
  vi.stubGlobal('URL', { createObjectURL: () => `blob:page-${captured.length}`, revokeObjectURL: url => revoked.push(url) })
  return { captured, expired, revoked, decoded, papers, styles, dispose, document: { createElement, body: element() },
    printed: () => printed, frame: () => frame }
}

function printPages(host, color, options, outputAction = 'print') {
  return outputDocumentPrint({ model: { name: 'Printed document' }, residentBytes: 0,
    pages: [0, 1].map(index => ({ index, pageNumber: index + 1, width: 120, height: 80 })),
    settings: { copies: 1, dpr: 1, color }, outputAction, beginPrint() {},
    options: { hostDocument: host.document, ...options },
  })
}

test.each(['color', 'grayscale'])('captures each %s page before its presentation frame expires', async color => {
  const host = printHost(), progress = []
  const result = await printPages(host, color, { onProgress: (stage, count, total) => progress.push([stage, count, total]) })
  assert.equal(result, true)
  assert.deepEqual(host.captured, [1, 2])
  assert.deepEqual(host.expired, [1, 2], 'the print task yields after each decoded page')
  assert.deepEqual(host.decoded, ['blob:page-1', 'blob:page-2'])
  assert.deepEqual(progress, [['render', 1, 2], ['render', 2, 2]])
  assert.equal(host.printed(), 1)
  assert.deepEqual(host.revoked, host.decoded)
  assert.equal(host.frame().removed, true)
  assert.equal(host.dispose.mock.calls.length, 1)
})

test('cancelling after the first decoded page releases its print resources without rendering the next page', async () => {
  const host = printHost(), controller = new AbortController()
  await assert.rejects(printPages(host, 'color', { signal: controller.signal, onProgress: () => controller.abort() }), { code: 'CANCELLED' })
  assert.deepEqual(host.captured, [1])
  assert.deepEqual(host.revoked, ['blob:page-1'])
  assert.equal(host.frame().removed, true)
  assert.equal(host.dispose.mock.calls.length, 1)
  assert.equal(host.printed(), 0)
})

test('PDF export preparation cannot be sent to the system print dialog', async () => {
  const host = printHost()
  await assert.rejects(printPages(host, 'color', {}, 'export'), { code: 'DOC_PRINT_INVALID_SETTINGS' })
  assert.equal(host.frame(), undefined)
  assert.equal(host.printed(), 0)
})


test('non-contiguous output retains independent paper sizes, logical restarts and reversed copies', async () => {
  const host = printHost()
  await outputDocumentPrint({ model: { name: 'mixed' }, residentBytes: 0,
    pages: [{ index: 4, pageNumber: 1, width: 420, height: 240 }, { index: 1, pageNumber: 2, width: 240, height: 420 }],
    settings: { copies: 2, dpr: 1, color: 'color' }, outputAction: 'print', beginPrint() {}, options: { hostDocument: host.document } })
  assert.deepEqual(host.captured, [5, 2, 5, 2])
  assert.deepEqual(host.papers.map(section => [section.dataset.physicalPage, section.dataset.logicalPage, section.style.page]), [
    ['5', '1', 'office_doc_paper_0'], ['2', '2', 'office_doc_paper_1'], ['5', '1', 'office_doc_paper_0'], ['2', '2', 'office_doc_paper_1'],
  ])
  assert.match(host.styles[0].textContent, /@page office_doc_paper_0\{size:420px 240px/)
  assert.match(host.styles[0].textContent, /@page office_doc_paper_1\{size:240px 420px/)
  assert.deepEqual(host.revoked, host.decoded)
})
