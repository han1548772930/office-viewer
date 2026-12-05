let wasm
let memory

self.onmessage = async ({ data }) => {
  try {
    if (data.type === 'initialize') {
      wasm = await import(/* @vite-ignore */ data.modulePath)
      for (const name of ['default', 'compute_protocol_version', 'create_numeric_sort', 'create_numeric_filter', 'compute_yield']) {
        if (typeof wasm[name] !== 'function') throw new Error(`Missing WASM export ${name}`)
      }
      const exports = await wasm.default()
      memory = exports.memory
      if (!(memory instanceof WebAssembly.Memory) || wasm.compute_protocol_version() !== 2) throw new Error('Invalid WASM memory/protocol')
      self.postMessage({ id: data.id, initialized: true, memoryBytes: memory.buffer.byteLength, pool: readPool() })
      return
    }
    if (data.type !== 'task' || !wasm || !memory) throw new Error('Invalid benchmark task state')
    const { rowCount, operation } = data
    const values = data.values
    const states = data.states
    if (!(values instanceof Float64Array) || !(states instanceof Uint8Array)
      || values.length !== rowCount * 2 || states.length !== values.length) throw new Error('Invalid benchmark dataset shape')
    const context = { protocolVersion: 2, requestId: `allocator-${data.id}`, unitId: 'allocator-benchmark',
      baseRevision: 1, kind: operation === 'sort' ? 'sort' : 'filter',
      budget: { maxInputBytes: 256 * 1024 * 1024, maxOutputBytes: 256 * 1024 * 1024, maxWorkingBytes: 768 * 1024 * 1024 } }
    const memoryBeforeBytes = memory.buffer.byteLength
    const poolBefore = readPool()
    const started = performance.now()
    let stepper
    let result
    try {
      stepper = operation === 'sort'
        ? wasm.create_numeric_sort(values, states, { context, rowCount, directions: [0, 1], nullsLast: true })
        : operation === 'filter-dense'
          ? wasm.create_numeric_filter(values, states, { context, rowCount, operators: [9, 9],
            lower: [0, 0], upper: [0, 0], matchAll: true })
          : wasm.create_numeric_filter(values, states, { context, rowCount, operators: [6, 5],
            lower: [-1000, 0], upper: [1000, 0], matchAll: true })
      const inputRetentionMs = performance.now() - started
      let memoryPeakBytes = memory.buffer.byteLength
      while (!stepper.step(65536)) {
        memoryPeakBytes = Math.max(memoryPeakBytes, memory.buffer.byteLength)
        await wasm.compute_yield()
      }
      result = stepper.finish()
      const indices = result.copy_indices()
      const metadata = result.metadata()
      const computeWallMs = performance.now() - started
      result.free()
      result = undefined
      stepper.free()
      stepper = undefined
      const poolAfter = readPool()
      const memoryAfterBytes = memory.buffer.byteLength
      self.postMessage({ id: data.id, rowCount, operation, indices, metadata,
        computeWallMs, inputRetentionMs, memoryBeforeBytes,
        memoryPeakBytes: Math.max(memoryPeakBytes, memoryAfterBytes), memoryAfterBytes,
        poolBefore, poolAfter,
      }, [indices.buffer])
    } finally {
      result?.free()
      stepper?.free()
    }
  } catch (error) {
    self.postMessage({ id: data.id, error: error?.error ?? { message: String(error) } })
  }
}

function readPool() {
  return typeof wasm?.wasm_buffer_pool_metadata === 'function' ? wasm.wasm_buffer_pool_metadata() : null
}
