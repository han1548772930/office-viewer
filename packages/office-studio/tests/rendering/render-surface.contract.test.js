import assert from 'node:assert/strict'
import { afterAll, afterEach, test } from 'vitest'
import { createServer } from 'vite'

const vite = await createServer({ configFile: './vite.config.ts', server: { middlewareMode: true, hmr: false }, appType: 'custom' })
const { createCanvas2DDriver } = await vite.ssrLoadModule('/packages/office-studio/src/rendering/canvas2d.ts')
const { createWebGPUDriver } = await vite.ssrLoadModule('/packages/office-studio/src/rendering/webgpu.ts')
const { createRenderSurface } = await vite.ssrLoadModule('/packages/office-studio/src/rendering/createRenderSurface.ts')

const originalDocument = globalThis.document
const originalWindow = globalThis.window

class FakeCanvas extends EventTarget {
  width = 300
  height = 150
  style = {}
  dataset = {}
  attributes = new Map()
  parentNode

  setAttribute(name, value) {
    this.attributes.set(name, value)
  }

  getContext() {
    return null
  }

  replaceWith(replacement) {
    const parent = this.parentNode
    if (!parent) return
    const index = parent.children.indexOf(this)
    if (index < 0) return
    parent.children[index] = replacement
    replacement.parentNode = parent
    this.parentNode = undefined
  }

  remove() {
    const parent = this.parentNode
    if (!parent) return
    const index = parent.children.indexOf(this)
    if (index >= 0) parent.children.splice(index, 1)
    this.parentNode = undefined
  }
}

function installFakeDom() {
  const createdCanvases = []
  globalThis.document = {
    createElement(tagName) {
      assert.equal(tagName, 'canvas')
      const canvas = new FakeCanvas()
      createdCanvases.push(canvas)
      return canvas
    },
  }
  globalThis.window = { devicePixelRatio: 1 }
  return createdCanvases
}

afterEach(() => {
  globalThis.document = originalDocument
  globalThis.window = originalWindow
})

afterAll(() => vite.close())

test('Canvas2D uses the effective rounded backing-store scale after resize', () => {
  const transforms = []
  const fills = [], clears = []
  const context = {
    clearRect(...values) { clears.push(values) },
    setTransform(...values) { transforms.push(values) },
    fillRect(...values) { fills.push(values) },
    save() {},
    restore() {},
  }
  const canvas = {
    width: 300,
    height: 150,
    getContext(kind, options) {
      assert.equal(kind, '2d')
      assert.deepEqual(options, { alpha: true })
      return context
    },
  }
  const driver = createCanvas2DDriver(canvas)

  driver.resize(100.25, 40.25, 1.5)
  assert.equal(canvas.width, 150)
  assert.equal(canvas.height, 60)
  driver.render({ width: 100.25, height: 40.25, background: '#eee', commands: [] })

  assert.deepEqual(clears, [[0, 0, 150, 60]])
  assert.deepEqual(transforms, [[1, 0, 0, 1, 0, 0], [150 / 100.25, 0, 0, 60 / 40.25, 0, 0]])
  assert.deepEqual(fills, [[0, 0, 100.25, 40.25]])
  driver.dispose()
  assert.equal(canvas.width, 1)
  assert.equal(canvas.height, 1)
})

test('Canvas2D retains cell drawing across moving overlays and invalidates on owner, DPR, background and fonts', () => {
  const created = [], fontListeners = new Set(), draws = []
  const context = canvas => ({
    setTransform() {}, clearRect() {}, fillRect() {}, save() {}, restore() {},
    drawImage(source) { draws.push([canvas, source]) },
  })
  globalThis.document = {
    fonts: { addEventListener(_type, listener) { fontListeners.add(listener) }, removeEventListener(_type, listener) { fontListeners.delete(listener) } },
    createElement() {
      let width = 1, height = 1
      const canvas = { ownerDocument: this, sizeWrites: 0,
        get width() { return width }, set width(value) { width = value; this.sizeWrites++ },
        get height() { return height }, set height(value) { height = value; this.sizeWrites++ },
        getContext() { return this.context ??= context(this) } }
      created.push(canvas); return canvas
    },
  }
  const canvas = document.createElement('canvas'), driver = createCanvas2DDriver(canvas)
  let reads = 0
  const cell = { kind: 'rect', get x() { reads++; return 8 }, y: 8, width: 20, height: 20, fill: '#eee' }
  let retainedBackground = { commands: [cell] }
  const render = x => driver.render({ width: 100.25, height: 40.25, background: '#fff', retainedBackground,
    commands: [cell, { kind: 'rect', x, y: 2, width: 10, height: 10, fill: '#f00' }] })
  driver.resize(100.25, 40.25, 1.25)
  render(1)
  const initialReads = reads
  for (let x = 2; x < 30; x++) render(x)
  assert.equal(reads, initialReads, 'moving drawings must not repaint cell commands')
  assert.equal(created.length, 2, 'the cell backing canvas must be reused')
  assert.equal(draws.length, 29)
  const backingSizeWrites = created[1].sizeWrites
  retainedBackground = { commands: [cell] }; render(30)
  assert.ok(reads > initialReads)
  assert.equal(created[1].sizeWrites, backingSizeWrites, 'repainting cells does not reset the backing canvas')
  const beforeDpr = reads
  driver.resize(100.25, 40.25, 1.75); render(31)
  assert.ok(reads > beforeDpr)
  assert.deepEqual([created[1].width, created[1].height], [canvas.width, canvas.height])
  const beforeFont = reads
  for (const listener of [...fontListeners]) listener()
  render(32); assert.ok(reads > beforeFont)
  const beforeBackground = reads
  driver.render({ width: 100.25, height: 40.25, background: '#222', retainedBackground, commands: [cell] })
  assert.ok(reads > beforeBackground)
  driver.dispose()
  assert.equal(fontListeners.size, 0)
  assert.deepEqual(created.map(value => value.width), [1, 1])
})

test('WebGPU retains cells in a GPU attachment while moving charts only uploads overlay vertices', async t => {
  const prior = new Map(['navigator', 'GPUTextureUsage', 'GPUBufferUsage'].map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]))
  t.onTestFinished(() => {
    for (const [key, descriptor] of prior) {
      if (descriptor) Object.defineProperty(globalThis, key, descriptor)
      else delete globalThis[key]
    }
  })
  const textures = [], writes = [], passes = [], fontListeners = new Set()
  let screenFrames = 0, imageUploads = 0, cellReads = 0
  const clearValues = [], uploads = [], blends = [], bound = []
  const pipeline = { getBindGroupLayout() { return {} } }
  const device = {
    limits: { maxTextureDimension2D: 4096 }, lost: new Promise(() => {}),
    createShaderModule() { return {} }, async createRenderPipelineAsync(options) { blends.push(options.fragment.targets[0].blend); return pipeline },
    createSampler() { return {} }, createBindGroup(options) { return options.entries[0].resource.texture }, addEventListener() {}, destroy() {},
    createTexture(options) {
      const texture = { options, destroyed: false, createView() { return { texture } }, destroy() { texture.destroyed = true } }
      textures.push(texture); return texture
    },
    createBuffer() { return { destroy() {} } },
    queue: { writeTexture() {}, copyExternalImageToTexture(_, destination) { uploads.push(destination.premultipliedAlpha); imageUploads++ },
      writeBuffer(_buffer, _offset, data) { writes.push(data.byteLength) }, submit() {
        assert.ok(bound.every(texture => !texture.destroyed), 'all referenced versions survive until queue submission')
        bound.length = 0
      } },
    createCommandEncoder() {
      return { finish() { return {} }, beginRenderPass(options) {
        passes.push(options.colorAttachments[0].view)
        clearValues.push(options.colorAttachments[0].clearValue)
        return { setPipeline() {}, setVertexBuffer() {}, setScissorRect() {}, setBindGroup(_, texture) { bound.push(texture) }, draw() {}, end() {} }
      } }
    },
  }
  Object.defineProperty(globalThis, 'navigator', { configurable: true, value: { gpu: {
    async requestAdapter() { return { async requestDevice() { return device } } }, getPreferredCanvasFormat() { return 'bgra8unorm' },
  } } })
  Object.defineProperty(globalThis, 'GPUTextureUsage', { configurable: true, value: { TEXTURE_BINDING: 1, COPY_DST: 2, RENDER_ATTACHMENT: 4 } })
  Object.defineProperty(globalThis, 'GPUBufferUsage', { configurable: true, value: { VERTEX: 1, COPY_DST: 2 } })
  globalThis.document = {
    fonts: { addEventListener(_type, listener) { fontListeners.add(listener) }, removeEventListener(_type, listener) { fontListeners.delete(listener) } },
    createElement() { return { width: 1, height: 1, getContext() { return { drawImage() {} } } } },
  }
  const context = { configure() {}, unconfigure() {}, getCurrentTexture() { screenFrames++; return { createView() { return { screen: true } } } } }
  const canvas = { width: 1, height: 1, getContext() { return context } }
  const driver = await createWebGPUDriver(canvas, reason => assert.fail(reason))
  try {
    driver.resize(600.25, 400.25, 1.25)
    const cells = Array.from({ length: 300 }, (_, index) => ({ kind: 'rect', get x() { cellReads++; return index % 20 * 30 },
      y: Math.floor(index / 20) * 24, width: 30, height: 24, fill: '#eee' }))
    const retainedBackground = { commands: cells }, source = { width: 200, height: 100 }
    const render = x => driver.render({ width: 600.25, height: 400.25, retainedBackground,
      commands: [...cells, { kind: 'image', source, sourceVersion: 1, x, y: 60, width: 200, height: 100 }] })
    render(1)
    const reads = cellReads
    for (let x = 2; x <= 20; x++) render(x)
    assert.equal(cellReads, reads, 'GPU drawing movement must not rebuild cell vertices')
    assert.equal(screenFrames, 20)
    assert.equal(passes.filter(view => !view.screen).length, 1, 'stable cells use one offscreen GPU pass')
    assert.equal(imageUploads, 1, 'a translated chart keeps its existing texture')
    assert.ok(Math.max(...writes) > writes.at(-1) * 20)
    const backing = textures.find(texture => texture.options.label === 'office-retained-cells')
    driver.resize(600.25, 400.25, 1.75); render(21)
    assert.equal(backing.destroyed, true)
    assert.ok(cellReads > reads)
    const afterResize = cellReads
    const afterResizeTextureCount = textures.filter(texture => texture.options.label === 'office-retained-cells').length
    for (const listener of [...fontListeners]) listener()
    render(22); assert.ok(cellReads > afterResize)
    assert.equal(textures.filter(texture => texture.options.label === 'office-retained-cells').length, afterResizeTextureCount,
      'a font change repaints cells in the existing attachment')
    driver.render({ width: 600.25, height: 400.25, background: 'rgba(255,0,0,0.5)', retainedBackground, commands: cells })
    assert.deepEqual(clearValues.slice(-2), [{ r: 0.5, g: 0, b: 0, a: 0.5 }, { r: 0, g: 0, b: 0, a: 0 }])
    assert.deepEqual(uploads, [true])
    assert.equal(blends[0].color.srcFactor, 'one')
    assert.equal(blends[0].color.dstFactor, 'one-minus-src-alpha')
    driver.render({ width: 600.25, height: 400.25, commands: [1, 2, 3].map(sourceVersion =>
      ({ kind: 'image', source, sourceVersion, x: sourceVersion * 30, y: 10, width: 30, height: 30 })) })
    const rasters = textures.filter(texture => texture.options.label === 'office-raster-texture')
    assert.deepEqual(rasters.map(texture => texture.destroyed), [true, true, false])
  } finally { driver.dispose() }
  assert.equal(fontListeners.size, 0)
  assert.ok(textures.every(texture => texture.destroyed))
})

test('surface replaces a lost WebGPU canvas, preserves its CSS size and redraws the last scene', async () => {
  installFakeDom()
  const host = {
    children: [],
    appendChild(canvas) {
      this.children.push(canvas)
      canvas.parentNode = this
    },
  }
  let loseWebGPU
  let gpuDisposed = 0
  let fallbackDisposed = 0
  const gpuResizeCalls = []
  const fallbackResizeCalls = []
  const fallbackScenes = []
  const backendChanges = []
  const scene = { width: 321.5, height: 180.25, commands: [] }
  const surface = await createRenderSurface(host, {
    onBackendChange: (backend, reason) => backendChanges.push([backend, reason]),
  }, {
    async webgpu(_canvas, onLost) {
      loseWebGPU = onLost
      return {
        backend: 'webgpu',
        resize: (...args) => gpuResizeCalls.push(args),
        render() {},
        dispose() { gpuDisposed += 1 },
      }
    },
    canvas2d(canvas) {
      return {
        backend: 'canvas2d',
        resize: (...args) => fallbackResizeCalls.push(args),
        render: value => fallbackScenes.push(value),
        dispose() { fallbackDisposed += 1 },
      }
    },
  })

  surface.resize(scene.width, scene.height, 2.5)
  surface.render(scene)
  const originalCanvas = surface.canvas
  loseWebGPU('device lost')

  assert.equal(surface.backend, 'canvas2d')
  assert.notEqual(surface.canvas, originalCanvas)
  assert.deepEqual([surface.canvas.style.width, surface.canvas.style.height], ['321.5px', '180.25px'])
  assert.deepEqual(gpuResizeCalls.at(-1), [scene.width, scene.height, 2.5])
  assert.deepEqual(fallbackResizeCalls.at(-1), [scene.width, scene.height, 2.5])
  assert.equal(fallbackScenes.length, 1)
  assert.equal(fallbackScenes[0], scene)
  assert.equal(gpuDisposed, 1)
  assert.deepEqual(backendChanges, [['webgpu', undefined], ['canvas2d', 'device lost']])

  surface.dispose()
  assert.equal(fallbackDisposed, 1)
  assert.deepEqual(host.children, [])
})

test('surface reports Canvas2D and paints the first scene when WebGPU initialization fails', async () => {
  installFakeDom()
  const host = {
    children: [],
    appendChild(canvas) {
      this.children.push(canvas)
      canvas.parentNode = this
    },
  }
  const fallbackScenes = []
  const backendChanges = []
  const scene = { width: 120, height: 80, background: '#ffffff', commands: [{ kind: 'rect', x: 8, y: 9, width: 20, height: 18, fill: '#f00' }] }
  const surface = await createRenderSurface(host, {
    onBackendChange: (backend, reason) => backendChanges.push([backend, reason]),
  }, {
    async webgpu() { throw new Error('没有可用的 WebGPU 适配器') },
    canvas2d(canvas) {
      return {
        backend: 'canvas2d',
        resize() {},
        render: value => fallbackScenes.push(value),
        dispose() {},
      }
    },
  })

  assert.equal(surface.backend, 'canvas2d')
  assert.equal(surface.canvas.dataset.renderBackend, 'canvas2d')
  assert.equal(surface.canvas.dataset.renderBackendReason, '没有可用的 WebGPU 适配器')
  assert.deepEqual(backendChanges, [['canvas2d', '没有可用的 WebGPU 适配器']])
  surface.render(scene)
  assert.deepEqual(fallbackScenes, [scene])
  surface.dispose()
})

function createHost() {
  return {
    children: [],
    appendChild(canvas) { this.children.push(canvas); canvas.parentNode = this },
  }
}

test('surface falls back when the first WebGPU resize fails and releases the GPU driver', async () => {
  installFakeDom()
  const host = createHost()
  const backendChanges = [], fallbackSizes = []
  let gpuDisposals = 0
  const surface = await createRenderSurface(host, {
    onBackendChange: (backend, reason) => backendChanges.push([backend, reason]),
  }, {
    async webgpu() {
      return { backend: 'webgpu', resize() { throw new Error('initial configure failed') }, render() {}, dispose() { gpuDisposals += 1 } }
    },
    canvas2d() {
      return { backend: 'canvas2d', resize: (...args) => fallbackSizes.push(args), render() {}, dispose() {} }
    },
  })

  assert.equal(surface.backend, 'canvas2d')
  assert.equal(gpuDisposals, 1)
  assert.equal(host.children.length, 1)
  assert.deepEqual(fallbackSizes, [[1, 1, 1]])
  assert.equal(backendChanges.length, 1)
  assert.equal(backendChanges[0][0], 'canvas2d')
  assert.match(backendChanges[0][1], /initial configure failed/)
  surface.dispose()
})

test('hidden surfaces defer fallback drawing until they have a nonzero viewport', async () => {
  installFakeDom()
  let loseWebGPU
  const fallbackSizes = [], fallbackScenes = []
  const surface = await createRenderSurface(createHost(), {}, {
    async webgpu(_canvas, onLost) {
      loseWebGPU = onLost
      return { backend: 'webgpu', resize() {}, render() {}, dispose() {} }
    },
    canvas2d() {
      return { backend: 'canvas2d', resize: (...args) => fallbackSizes.push(args), render: scene => fallbackScenes.push(scene), dispose() {} }
    },
  })
  const scene = { width: 500, height: 300, commands: [] }
  surface.resize(500, 300, 2)
  surface.render(scene)
  surface.resize(0, 0, 2)
  loseWebGPU('device lost while tab hidden')

  assert.equal(surface.backend, 'canvas2d')
  assert.equal(surface.canvas.style.width, '0px')
  assert.deepEqual(fallbackSizes, [])
  assert.deepEqual(fallbackScenes, [])
  surface.resize(500, 300, 2)
  surface.render(scene)
  assert.deepEqual(fallbackSizes, [[500, 300, 2]])
  assert.deepEqual(fallbackScenes, [scene])
  surface.dispose()
})

test('surface removes its canvas and driver when even Canvas2D initialization fails', async () => {
  installFakeDom()
  const host = createHost()
  let disposals = 0
  await assert.rejects(createRenderSurface(host, { preferredBackend: 'canvas2d' }, {
    async webgpu() { throw new Error('WebGPU should not be tried') },
    canvas2d() {
      return { backend: 'canvas2d', resize() { throw new Error('canvas sizing failed') }, render() {}, dispose() { disposals += 1 } }
    },
  }), /canvas sizing failed/)
  assert.equal(disposals, 1)
  assert.deepEqual(host.children, [])
})

test('surface never passes nonfinite viewport sizes or DPR to its driver', async () => {
  installFakeDom()
  const sizes = [], scenes = []
  const surface = await createRenderSurface(createHost(), { preferredBackend: 'canvas2d' }, {
    async webgpu() { throw new Error('WebGPU should not be tried') },
    canvas2d() { return { backend: 'canvas2d', resize: (...args) => sizes.push(args), render: value => scenes.push(value), dispose() {} } },
  })
  surface.resize(Number.NaN, Number.POSITIVE_INFINITY, Number.NaN)
  surface.render({ width: 100, height: 100, commands: [] })
  assert.equal(surface.canvas.style.width, '0px')
  assert.deepEqual(sizes, [[1, 1, 1]])
  assert.deepEqual(scenes, [])
  surface.resize(200, 100, Number.NaN)
  assert.deepEqual(sizes.at(-1), [200, 100, 1])
  surface.dispose()
})

test('failed fallback disposes the old GPU driver exactly once and removes the replacement canvas', async () => {
  installFakeDom()
  const host = createHost()
  let loseWebGPU, gpuDisposals = 0
  const surface = await createRenderSurface(host, {}, {
    async webgpu(_canvas, onLost) {
      loseWebGPU = onLost
      return { backend: 'webgpu', resize() {}, render() {}, dispose() { gpuDisposals += 1 } }
    },
    canvas2d() { throw new Error('Canvas2D unavailable') },
  })
  assert.throws(() => loseWebGPU('lost'), /Canvas2D unavailable/)
  assert.equal(gpuDisposals, 1)
  assert.deepEqual(host.children, [])
  surface.dispose()
  loseWebGPU('late device lost notification')
  assert.equal(gpuDisposals, 1)
})


test('restored Canvas2D uses only the latest scene and dimensions and detaches on disposal', async () => {
  installFakeDom()
  const frames = [], sizes = [], closed = []
  let serial = 0
  const surface = await createRenderSurface(createHost(), { preferredBackend: 'canvas2d' }, {
    canvas2d() {
      const id = ++serial
      return { backend: 'canvas2d', resize: (...args) => sizes.push(args), render: scene => frames.push([id, scene]), dispose: () => closed.push(id) }
    },
  })
  const canvas = surface.canvas, scene = { width: 300, height: 100, commands: [] }
  canvas.dispatchEvent(new Event('contextlost'))
  surface.resize(300, 100, 2); surface.render({ ...scene, background: 'red' }); surface.render(scene)
  assert.equal(frames.length, 0)
  canvas.dispatchEvent(new Event('contextrestored'))
  assert.deepEqual(sizes.at(-1), [300, 100, 2]); assert.deepEqual(frames, [[2, scene]])
  surface.dispose()
  canvas.dispatchEvent(new Event('contextlost')); canvas.dispatchEvent(new Event('contextrestored'))
  assert.deepEqual(closed, [1, 2]); assert.equal(serial, 2)
})
