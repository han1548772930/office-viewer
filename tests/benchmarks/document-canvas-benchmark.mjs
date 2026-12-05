import { chromium } from '@playwright/test'
import { createServer } from 'vite'

const backend = process.argv[2] ?? 'canvas2d'
if (!['canvas2d', 'webgpu'].includes(backend)) throw new RangeError('Use canvas2d or webgpu.')

const server = await createServer({ configFile: 'tests/benchmarks/vite.config.ts',
  server: { host: '127.0.0.1', port: 4319, strictPort: true },
  optimizeDeps: { entries: ['packages/office-studio/src/features/document/rendering/document-scene.ts'] } })
let browser
try {
  await server.listen()
  browser = await chromium.launch({ channel: 'msedge', args: ['--enable-precise-memory-info'] })
  const page = await browser.newPage({ viewport: { width: 1200, height: 800 }, deviceScaleFactor: 1 })
  await page.route('http://127.0.0.1:4319/document-canvas-benchmark', route =>
    route.fulfill({ contentType: 'text/html', body: '<div id="render"></div>' }))
  await page.goto('http://127.0.0.1:4319/document-canvas-benchmark')
  const result = await page.evaluate(async backend => {
    const root = '/packages/office-studio/src'
    const [{ createBlankDocument }, { createParagraph, collapsedSelection }, { createCodeBlock }, { layoutDocument },
      { sceneFromDocument }, { createRenderSurface }, { documentViewportLocation }] = await Promise.all([
      import(root + '/domain/model.ts'),
      import(root + '/features/document/model/document-model.ts'),
      import(root + '/features/document/code-blocks/code-blocks.ts'),
      import(root + '/features/document/layout/document-layout.ts'),
      import(root + '/features/document/rendering/document-scene.ts'),
      import(root + '/rendering/createRenderSurface.ts'),
      import(root + '/features/document/layout/document-viewport.ts'),
    ])
    const documentModel = createBlankDocument()
    documentModel.blocks = Array.from({ length: 2400 }, (_, index) => index % 12 === 0
      ? createCodeBlock(Array.from({ length: 8 }, (_, line) => `const item_${line} = { count: ${index + line}, label: "item" };`).join('\n'), 'javascript', true)
      : createParagraph(`Paragraph ${index} ${'Review the document, format a cell, and keep the selection while scrolling. '.repeat(3)}`))
    const start = performance.now()
    const layout = layoutDocument(documentModel, { measure: (text, font) => {
      const size = Number.parseFloat(/([\d.]+)px/.exec(font)?.[1] ?? 15)
      return [...text].length * size * 0.51
    } })
    const layoutMs = performance.now() - start
    const surface = await createRenderSurface(document.getElementById('render'), { preferredBackend: backend })
    const width = 1200, height = 800, zoom = 100
    surface.resize(width, height, 1)
    const focus = { blockId: documentModel.blocks[100].id, offset: 2 }
    const selection = collapsedSelection(focus)
    const options = { selection, focused: true, caretVisible: true, composing: false, images: new Map() }
    const viewportAt = (index, total) => ({ width, height, zoom, scrollLeft: 0, scrollTop:
      Math.round((layout.height - height) * (0.2 + (index % total) / total * 0.7)) })
    let commandCount = 0
    function frame(index, total, span) {
      const viewport = viewportAt(index, total)
      const input = span ? { ...options, selection: { anchor: focus, focus: { blockId: documentModel.blocks.at(-35).id, offset: 6 } } } : options
      const before = performance.now()
      documentViewportLocation(layout, viewport)
      const scene = sceneFromDocument(documentModel, layout, viewport, input)
      const sceneMs = performance.now() - before
      surface.render(scene)
      commandCount += scene.commands.length
      return { sceneMs, renderMs: performance.now() - before }
    }
    for (let index = 0; index < 24; index++) frame(index, 24, index % 2 !== 0)
    const entries = []
    const observer = new PerformanceObserver(list => entries.push(...list.getEntries()))
    observer.observe({ type: 'longtask' })
    const scene = [], render = [], cadence = []
    let previous
    for (let index = 0; index < 90; index++) await new Promise(resolve => requestAnimationFrame(timestamp => {
      if (previous !== undefined) cadence.push(timestamp - previous)
      previous = timestamp
      const result = frame(index, 90, index % 2 !== 0)
      scene.push(result.sceneMs)
      render.push(result.renderMs)
      resolve()
    }))
    await new Promise(resolve => setTimeout(resolve, 60))
    entries.push(...observer.takeRecords())
    observer.disconnect()
    const percentiles = values => {
      values.sort((a, b) => a - b)
      return { p50: values[Math.floor(values.length * 0.5)], p95: values[Math.floor(values.length * 0.95)] }
    }
    const result = { backend: surface.backend, dpr: devicePixelRatio, width, height, zoom, paragraphs: documentModel.blocks.length,
      pages: layout.pages.length, lines: layout.lines.length, commandCount, layoutMs,
      sceneMs: percentiles(scene), sceneAndRenderMs: percentiles(render), frameIntervalMs: percentiles(cadence),
      longTasks: entries.map(entry => entry.duration), jsHeapBytes: performance.memory?.usedJSHeapSize }
    surface.dispose()
    return result
  }, backend)
  console.log(JSON.stringify({ browser: browser.version(), ...result }, null, 2))
} finally {
  await browser?.close()
  await server.close()
}
