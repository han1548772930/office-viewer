import assert from 'node:assert/strict'
import { test } from 'vitest'
import { MAX_WEBGPU_VERTEX_BYTES, WebGpuFrameVertices, WebGpuVertexStorage } from '../../src/rendering/webgpu-vertices.ts'

const points = [0, 0, 100, 0, 100, 50, 0, 50]
const uv = [[0, 0], [1, 0], [1, 1], [0, 1]]
const color = [.25, .5, .75, 1]
function captureUpload() {
  const uploads = []
  return { uploads, queue: { writeBuffer(_buffer, _offset, data) { uploads.push({ buffer: data.buffer, values: Array.from(data) }) } } }
}

test('vertex frames upload only active data and reuse the surface allocation', () => {
  const storage = new WebGpuVertexStorage(), { queue, uploads } = captureUpload()
  const quad = new WebGpuFrameVertices(100, 50, undefined, storage)
  quad.append(points, uv, color); quad.upload(queue, {})
  assert.deepEqual(uploads[0].values.slice(0, 8), [-1, 1, 0, 0, ...color])
  assert.deepEqual(uploads[0].values.slice(-8), [-1, -1, 0, 1, ...color])
  assert.equal(uploads[0].values.length, 48)
  const triangle = new WebGpuFrameVertices(100, 50, undefined, storage)
  triangle.append(points.slice(0, 6), uv.slice(0, 3), color); triangle.upload(queue, {})
  assert.equal(uploads[1].values.length, 24, 'old quad tail must never reach the GPU')
  assert.equal(uploads[1].buffer, uploads[0].buffer)
  storage.release()
  const replacement = new WebGpuFrameVertices(100, 50, undefined, storage)
  replacement.append(points, uv, color); replacement.upload(queue, {})
  assert.notEqual(uploads[2].buffer, uploads[0].buffer)
})

test('expired frames cannot overwrite or upload a newer frame', () => {
  const storage = new WebGpuVertexStorage(), { queue } = captureUpload()
  const stale = new WebGpuFrameVertices(100, 50, undefined, storage)
  stale.append(points, uv, color)
  const current = new WebGpuFrameVertices(100, 50, undefined, storage)
  assert.throws(() => stale.append(points, uv, color), /expired/)
  assert.throws(() => stale.upload(queue, {}), /expired/)
  current.append(points, uv, color); current.upload(queue, {})
  assert.throws(() => current.append(points, uv, color), /expired/)
  assert.throws(() => current.upload(queue, {}), /expired/)
})

test('growing a vertex allocation preserves all previously appended triangles', () => {
  const frame = new WebGpuFrameVertices(100, 50), { queue, uploads } = captureUpload()
  for (let index = 0; index < 60; index++) frame.append(points, uv, color)
  frame.upload(queue, {})
  assert.equal(uploads[0].values.length, 60 * 48)
  const first = uploads[0].values.slice(0, 48)
  for (let index = 1; index < 60; index++) assert.deepEqual(uploads[0].values.slice(index * 48, (index + 1) * 48), first)
})

test('invalid dimensions, malformed primitives and oversized allocations fail before upload', () => {
  for (const size of [0, -1, NaN, Infinity]) assert.throws(() => new WebGpuFrameVertices(size, 50), /viewport/)
  const frame = new WebGpuFrameVertices(100, 50)
  assert.throws(() => frame.append([0, 0], uv, color), /primitive/)
  assert.throws(() => frame.append(points, [], color), /primitive/)
  assert.throws(() => frame.append(points, uv, [1]), /primitive/)
  const storage = new WebGpuVertexStorage()
  assert.throws(() => storage.reserve(MAX_WEBGPU_VERTEX_BYTES / 4 + 1), /budget/)
  assert.equal(frame.count, 0)
})

test('native staging views refresh after memory growth between batches', () => {
  const memory = new WebAssembly.Memory({ initial: 1 }), received = []
  const buffer = {
    reset() {}, staging_ptr: () => 0, staging_len: () => 21,
    append(count) {
      assert.equal(count, 1)
      received.push(Array.from(new Float64Array(memory.buffer, 0, 21)))
      memory.grow(1)
    },
    upload() {}, free() {},
  }
  const frame = new WebGpuFrameVertices(100, 50, { memory, buffer })
  frame.append(points, uv, color)
  frame.append(points.map(value => value + 10), uv, color)
  frame.upload({}, {})
  assert.equal(received.length, 2)
  assert.deepEqual(received[0].slice(0, 5), [4, 0, 0, 0, 0])
  assert.deepEqual(received[1].slice(0, 5), [4, 10, 10, 0, 0])
  assert.deepEqual(received[1].slice(17), color)
  assert.equal(frame.byteLength, 12 * 8 * 4)
})

test('native view creation reads memory after pointer access and rejects overlapping frames', () => {
  const memory = new WebAssembly.Memory({ initial: 1 })
  let grow = true
  const buffer = { reset() {}, staging_len: () => 21, staging_ptr() { if (grow) { memory.grow(1); grow = false }; return 0 },
    append() {}, upload() {}, free() {} }
  const first = new WebGpuFrameVertices(100, 50, { memory, buffer })
  first.append(points, uv, color)
  assert.equal(new Float64Array(memory.buffer)[0], 4)
  new WebGpuFrameVertices(100, 50, { memory, buffer })
  assert.throws(() => first.upload({}, {}), /expired/)
  buffer.staging_len = () => 20
  const malformed = new WebGpuFrameVertices(100, 50, { memory, buffer })
  assert.throws(() => malformed.append(points, uv, color), error => error.code === 'WASM_PROTOCOL_MISMATCH')
})
