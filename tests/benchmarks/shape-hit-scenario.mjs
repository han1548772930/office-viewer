export async function runShapeHitBenchmark(dataset) {
    const { createApp, defineComponent } = await import('vue')
    const { useSheetShapeCanvas } = await import('../../packages/office-studio/src/components/spreadsheet/use-sheet-shape-canvas.ts')
    const source = { kind: 'path', path: Array.from({ length: dataset.pathVertices }, (_, index) => {
      const angle = index * Math.PI * 2 / dataset.pathVertices, radius = index % 2 ? 80 : 90
      return `${index ? 'L' : 'M'}${100 + Math.cos(angle) * radius} ${100 + Math.sin(angle) * radius}`
    }).join(' ') + ' Z', viewBox: { left: 0, top: 0, width: 200, height: 200 } }
    const shape = { id: 'target', source, geometry: { width: 200, height: 200, matrix: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } },
      shapeData: { version: 1, fill: { kind: 'solid', color: '#abc123' }, stroke: { width: 1, fill: { kind: 'solid', color: '#123abc' } } } }
    let owner
    const app = createApp(defineComponent({ setup() {
      owner = useSheetShapeCanvas({ shapes: () => [shape], scene: () => undefined, preview: () => new Map(), visible: () => true, render() {} })
      return () => null
    } }))
    const host = document.querySelector('#host'), originalCreate = document.createElement, OriginalPath = globalThis.Path2D
    const counters = { canvases: 0, paths: 0 }, longTasks = [], frameMs = [], hitMs = []
    let previous, frame, peakHeapBytes = performance.memory?.usedJSHeapSize ?? null
    const observer = new PerformanceObserver(list => longTasks.push(...list.getEntries().map(entry => entry.duration)))
    const tick = now => { if (previous !== undefined) frameMs.push(now - previous); previous = now; frame = requestAnimationFrame(tick) }
    try {
      app.mount(host); await new Promise(resolve => requestAnimationFrame(resolve)); void owner.commands.value
      document.createElement = function(name, ...rest) { if (name === 'canvas') counters.canvases++; return originalCreate.call(this, name, ...rest) }
      globalThis.Path2D = new Proxy(OriginalPath, { construct(target, args) { counters.paths++; return Reflect.construct(target, args) } })
      observer.observe({ type: 'longtask' }); frame = requestAnimationFrame(tick)
      let hits = 0
      for (let index = 0; index < dataset.frames; index++) {
        const start = performance.now()
        for (let point = 0; point < dataset.hitsPerFrame; point++) {
          // Alternate a guaranteed interior and exterior, preserving semantics.
          if (owner.hit({ kind: 'shape', id: shape.id }, point % 2 ? { x: 250, y: 250 } : { x: 100, y: 100 })) hits++
        }
        hitMs.push(performance.now() - start)
        if (performance.memory) peakHeapBytes = Math.max(peakHeapBytes ?? 0, performance.memory.usedJSHeapSize)
        await new Promise(resolve => requestAnimationFrame(resolve))
      }
      await new Promise(resolve => setTimeout(resolve, 0))
      return { hits, counters, hitMs, frameMs, longTasks, peakHeapBytes, userAgent: navigator.userAgent,
        backend: 'Canvas2D native hit testing; shared by both render backends', workerTransfers: 0, wasmCopies: 0 }
    } finally { document.createElement = originalCreate; globalThis.Path2D = OriginalPath; cancelAnimationFrame(frame); observer.disconnect(); app.unmount() }
}
