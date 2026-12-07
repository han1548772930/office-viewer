/// <reference types="@webgpu/types" />
import { assertWasmProtocol, isWasmRecord, requireWasmMemory, WasmProtocolError } from '../platform/wasm/task-protocol.ts'

interface NativeVertexBuffer {
  staging_ptr(): number
  staging_len(): number
  reset(): void
  append(count: number, width: number, height: number): void
  upload(queue: GPUQueue, buffer: GPUBuffer): void
  free(): void
}
interface NativeVertices { buffer: NativeVertexBuffer; memory: WebAssembly.Memory }

type NativeVertexModule = {
  memory: WebAssembly.Memory
  WebGpuVertexBuffer: new () => NativeVertexBuffer
}
const primitiveStride = 21, vertexStride = 8
export const MAX_WEBGPU_VERTEX_BYTES = 64 * 1024 * 1024
const triangleIndices = [0, 1, 2], quadIndices = [0, 1, 2, 0, 2, 3]
let loadingBridge: Promise<NativeVertexModule | undefined> | undefined
const nativeGenerations = new WeakMap<NativeVertexBuffer, number>()

export async function loadNativeWebGpuVertices(): Promise<NativeVertices | undefined> {
  if (typeof location === 'undefined') return
  loadingBridge ??= (async () => {
    const url = new URL(import.meta.env.BASE_URL + 'wasm-bridge/office_wasm_bridge.js', location.href).href
    // A missing optional acceleration module uses the JS vertex path. A loaded
    // incompatible module must be reported, rather than silently accepted.
    const module = await import(/* @vite-ignore */ url).catch(() => undefined)
    if (!module) return
    if (typeof module.WebGpuVertexBuffer !== 'function' || typeof module.office_wasm_bridge_capabilities !== 'function') {
      throw new WasmProtocolError('WASM_API_MISSING', 'WebGPU WASM 缺少顶点或协议接口')
    }
    const memory = requireWasmMemory(await module.default())
    const capabilities: unknown = module.office_wasm_bridge_capabilities()
    if (!isWasmRecord(capabilities) || typeof capabilities.protocolVersion !== 'number') {
      throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'WebGPU WASM 协议声明无效')
    }
    assertWasmProtocol(capabilities.protocolVersion, 'WebGPU')
    return { memory, WebGpuVertexBuffer: module.WebGpuVertexBuffer as NativeVertexModule['WebGpuVertexBuffer'] }
  })()
  const bridge = await loadingBridge
  if (!bridge) return
  return { memory: bridge.memory, buffer: new bridge.WebGpuVertexBuffer() }
}

/** Retained per surface; no boxed number array or per-frame Float32 copy. */
export class WebGpuVertexStorage {
  private data = new Float32Array(0)
  generation = 0

  reserve(length: number, usedLength = 0): Float32Array {
    if (!Number.isSafeInteger(length) || length < 0 || length * Float32Array.BYTES_PER_ELEMENT > MAX_WEBGPU_VERTEX_BYTES) throw new RangeError('WebGPU vertex budget exceeded')
    if (length > this.data.length) {
      const capacity = Math.min(MAX_WEBGPU_VERTEX_BYTES / 4, Math.max(1024, 2 ** Math.ceil(Math.log2(length))))
      const next = new Float32Array(capacity)
      next.set(this.data.subarray(0, usedLength))
      this.data = next
    }
    return this.data
  }

  release(): void { this.data = new Float32Array(0); this.generation++ }
}

/** One synchronous pass. Only this owner writes the WASM staging region. */
export class WebGpuFrameVertices {
  private readonly generation: number
  private uploaded = false
  private staged = 0
  private staging: Float64Array | undefined
  count = 0

  private readonly width: number
  private readonly height: number
  private readonly native?: NativeVertices
  private readonly fallback: WebGpuVertexStorage
  constructor(width: number, height: number, native?: NativeVertices,
    fallback = new WebGpuVertexStorage()) {
    this.width = width
    this.height = height
    this.native = native
    this.fallback = fallback

    if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) throw new RangeError('Invalid WebGPU viewport')
    native?.buffer.reset()
    this.generation = native ? (nativeGenerations.get(native.buffer) ?? 0) + 1 : ++fallback.generation
    if (native) nativeGenerations.set(native.buffer, this.generation)
  }

  get byteLength(): number { return this.count * vertexStride * Float32Array.BYTES_PER_ELEMENT }

  append(points: readonly number[], uv: readonly (readonly number[])[], color: readonly number[]): void {
    this.assertCurrent()
    if ((points.length !== 6 && points.length !== 8) || uv.length !== points.length / 2 || color.length !== 4) throw new RangeError('Invalid WebGPU primitive')
    const size = points.length / 2, indices = size === 4 ? quadIndices : triangleIndices
    if ((this.count + indices.length) * vertexStride * 4 > MAX_WEBGPU_VERTEX_BYTES) throw new RangeError('WebGPU vertex budget exceeded')
    if (this.native) {
      const owner = this.native.buffer
      let staging = this.staging
      if (!staging || staging.buffer !== this.native.memory.buffer) {
        const pointer = owner.staging_ptr(), length = owner.staging_len()
        if (!Number.isSafeInteger(pointer) || pointer < 0 || pointer % 8 || !Number.isSafeInteger(length)
          || length < primitiveStride || length % primitiveStride || pointer + length * 8 > this.native.memory.buffer.byteLength) {
          throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'WebGPU WASM 暂存区域无效')
        }
        this.staging = staging = new Float64Array(this.native.memory.buffer, pointer, length)
      }
      const offset = this.staged * primitiveStride
      staging[offset] = size
      for (let index = 0; index < size; index++) {
        const position = offset + 1 + index * 4
        staging[position] = points[index * 2]!
        staging[position + 1] = points[index * 2 + 1]!
        staging[position + 2] = uv[index]![0]!
        staging[position + 3] = uv[index]![1]!
      }
      staging.set(color, offset + 17)
      this.staged++
      if (offset + primitiveStride === staging.length) this.flush()
    } else {
      const data = this.fallback.reserve((this.count + indices.length) * vertexStride, this.count * vertexStride)
      let offset = this.count * vertexStride
      for (const index of indices) {
        data[offset++] = points[index * 2]! / this.width * 2 - 1
        data[offset++] = 1 - points[index * 2 + 1]! / this.height * 2
        data[offset++] = uv[index]![0]!
        data[offset++] = uv[index]![1]!
        for (let channel = 0; channel < 4; channel++) data[offset++] = color[channel]!
      }
    }
    this.count += indices.length
  }

  private assertCurrent(): void {
    if (this.uploaded || this.generation !== (this.native ? nativeGenerations.get(this.native.buffer) : this.fallback.generation)) {
      throw new Error('WebGPU vertex frame has expired')
    }
  }

  private flush(): void {
    if (!this.native || !this.staged) return
    // append may grow memory. Discard this view before entering WASM again.
    this.staging = undefined
    this.native.buffer.append(this.staged, this.width, this.height)
    this.staged = 0
  }

  upload(queue: GPUQueue, buffer: GPUBuffer): void {
    this.assertCurrent()
    this.uploaded = true
    if (this.native) { this.flush(); this.native.buffer.upload(queue, buffer) }
    else queue.writeBuffer(buffer, 0, this.fallback.reserve(this.count * vertexStride).subarray(0, this.count * vertexStride))
  }
}
