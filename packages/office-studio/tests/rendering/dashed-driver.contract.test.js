import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createCanvas2DDriver } from '../../src/rendering/canvas2d.ts'
import { createWebGPUDriver } from '../../src/rendering/webgpu.ts'

const scene = offset => ({ width: 40, height: 20, commands: [{ kind: 'rect', x: 4, y: 4, width: 24, height: 8,
  fill: 'transparent', stroke: '#ffffff', strokeWidth: 3, dash: [0, 8], dashOffset: offset, lineCap: 'round', pixelSnap: true,
  clip: { x: 2, y: 2, width: 32, height: 14 } }] })

test('Canvas2D renders the copy overlay as round white dots and keeps CSS widths across DPR changes', t => {
  const previous = Object.getOwnPropertyDescriptor(globalThis, 'document')
  t.onTestFinished(() => { if (previous) Object.defineProperty(globalThis, 'document', previous); else delete globalThis.document })
  Object.defineProperty(globalThis, 'document', { configurable: true, value: {} })
  const circles = [], transforms = [], context = { save() {}, restore() {}, setTransform(...args) { transforms.push(args) }, clearRect() {},
    beginPath() {}, rect() {}, clip() {}, fillRect() {}, fill() {}, arc(...args) { circles.push(args) } }
  const canvas = { width: 1, height: 1, getContext() { return context } }, driver = createCanvas2DDriver(canvas)
  t.onTestFinished(() => driver.dispose())
  driver.resize(40, 20, 1); driver.render(scene(0))
  const first = circles.splice(0)
  assert.ok(first.length >= 6); assert.equal(first.every(circle => circle[2] === 1.5), true)
  assert.equal(context.fillStyle, '#ffffff')
  driver.resize(40, 20, 2); driver.render(scene(-.6))
  assert.equal(circles.length, first.length); assert.equal(circles.every(circle => circle[2] === 1.5), true)
  assert.ok(circles.some(circle => Math.abs(circle[0] - 4.6) < 1e-8 && circle[1] === 4))
  assert.deepEqual(transforms.at(-1), [2, 0, 0, 2, 0, 0])
})

test('Canvas2D keeps neutral grid strokes at one backing pixel without narrowing interactive selection', t => {
  const previous = Object.getOwnPropertyDescriptor(globalThis, 'document')
  t.onTestFinished(() => { if (previous) Object.defineProperty(globalThis, 'document', previous); else delete globalThis.document })
  Object.defineProperty(globalThis, 'document', { configurable: true, value: {} })
  const fills = [], widths = [], context = { save() {}, restore() {}, setTransform() {}, clearRect() {}, beginPath() {}, rect() {}, clip() {},
    moveTo() {}, lineTo() {}, stroke() { widths.push(this.lineWidth) }, fillRect(...args) { fills.push(args) } }
  const driver = createCanvas2DDriver({ width: 1, height: 1, getContext() { return context } })
  t.onTestFinished(() => driver.dispose())
  driver.resize(40, 20, 2)
  const grid = { kind: 'line', x1: 10, y1: 0, x2: 10, y2: 20, color: '#000000', width: 1, pixelSnap: true, physicalPixelWidth: true }
  driver.render({ width: 40, height: 20, commands: [grid, { ...grid, x1: 20, x2: 20, physicalPixelWidth: false },
    { ...grid, x1: 25, x2: 30, y2: 12, pixelSnap: false }] })
  assert.equal(fills[1][2], .5, 'grid is one backing pixel at DPR 2')
  assert.equal(fills[2][2], 1, 'selection remains one CSS pixel at DPR 2')
  assert.deepEqual(widths, [.5], 'diagonal author borders also cancel DPR')
})

test('WebGPU emits actual round-dot triangles with the same phase, CSS diameter and pane clip', async t => {
  const keys = ['document', 'navigator', 'GPUTextureUsage', 'GPUBufferUsage'], saved = new Map(keys.map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]))
  t.onTestFinished(() => { for (const [key, descriptor] of saved) { if (descriptor) Object.defineProperty(globalThis, key, descriptor); else delete globalThis[key] } })
  const writes = [], clips = [], destroyed = [], pipeline = { getBindGroupLayout() { return {} } }
  const device = {
    limits: { maxTextureDimension2D: 4096 }, lost: new Promise(() => {}), createShaderModule() { return {} },
    async createRenderPipelineAsync() { return pipeline }, createSampler() { return {} }, createBindGroup() { return {} },
    addEventListener() {}, destroy() { destroyed.push('device') },
    createTexture() { return { createView() { return {} }, destroy() { destroyed.push('texture') } } },
    createBuffer() { return { destroy() { destroyed.push('buffer') } } },
    queue: { writeTexture() {}, writeBuffer(_buffer, _offset, data) { writes.push(new Float32Array(data)) }, submit() {} },
    createCommandEncoder() { return { finish() { return {} }, beginRenderPass() { return { setPipeline() {}, setVertexBuffer() {},
      setScissorRect(...args) { clips.push(args) }, setBindGroup() {}, draw() {}, end() {} } } } },
  }
  Object.defineProperty(globalThis, 'navigator', { configurable: true, value: { gpu: { async requestAdapter() { return { async requestDevice() { return device } } }, getPreferredCanvasFormat() { return 'bgra8unorm' } } } })
  Object.defineProperty(globalThis, 'document', { configurable: true, value: { createElement() { return { getContext() { return {} } } } } })
  Object.defineProperty(globalThis, 'GPUTextureUsage', { configurable: true, value: { TEXTURE_BINDING: 1, COPY_DST: 2, RENDER_ATTACHMENT: 4 } })
  Object.defineProperty(globalThis, 'GPUBufferUsage', { configurable: true, value: { VERTEX: 1, COPY_DST: 2 } })
  const context = { configure() {}, unconfigure() {}, getCurrentTexture() { return { createView() { return {} } } } }, canvas = { width: 1, height: 1, getContext() { return context } }
  const driver = await createWebGPUDriver(canvas, reason => assert.fail(reason))
  t.onTestFinished(() => driver.dispose())
  driver.resize(40, 20, 2); driver.render(scene(-.6))
  const data = writes.at(-1), dotVertices = []
  for (let index = 0; index < data.length; index += 8) {
    const x = (data[index] + 1) * 20, y = (1 - data[index + 1]) * 10
    assert.deepEqual(Array.from(data.slice(index + 4, index + 8)), [1, 1, 1, 1])
    if (Math.hypot(x - 4.6, y - 4) <= 1.50001) dotVertices.push([x, y])
  }
  assert.ok(dotVertices.length >= 32 * 3)
  assert.ok(Math.abs(Math.max(...dotVertices.map(point => point[0])) - Math.min(...dotVertices.map(point => point[0])) - 3) < 1e-5)
  assert.deepEqual(clips.at(-1), [4, 4, 64, 28])
})
