const status = document.querySelector('#status')
if (!status) throw new Error('Benchmark status element missing')
status.textContent = 'ready'

window.allocatorBenchmark = { run }

async function run({ beforePath, afterPath, sizes, iterations, operations }) {
  if (!Array.isArray(sizes) || !sizes.length || sizes.some(size => !Number.isSafeInteger(size) || size < 1)
    || !Number.isSafeInteger(iterations) || iterations < 1) throw new Error('Invalid benchmark sizes/iterations')
  const samples = []
  const expected = new Map()
  const longTasks = []
  const supportsLongTasks = PerformanceObserver.supportedEntryTypes.includes('longtask')
  const observer = supportsLongTasks ? new PerformanceObserver(list => {
    for (const entry of list.getEntries()) longTasks.push({ startTime: entry.startTime, duration: entry.duration })
  }) : null
  observer?.observe({ type: 'longtask' })
  try {
    for (const rowCount of sizes) {
      for (const [variant, modulePath] of [['before', beforePath], ['after', afterPath]]) {
        for (const operation of operations) {
          const client = await createClient(modulePath)
          try {
            samples.push(await measure(client, variant, 'new-worker', operation, rowCount, 0, expected, longTasks))
          } finally { client.dispose() }
        }
      }
      const before = await createClient(beforePath)
      const after = await createClient(afterPath)
      try {
        for (const client of [before, after]) {
          for (const operation of operations) await measure(client, 'warmup', 'reused-worker', operation, rowCount, -1, expected, longTasks)
        }
        for (let sample = 0; sample < iterations; sample++) {
          const order = sample % 2 === 0 ? [[before, 'before'], [after, 'after']] : [[after, 'after'], [before, 'before']]
          for (const [client, variant] of order) {
            for (const operation of operations) samples.push(await measure(client, variant,
              'reused-worker', operation, rowCount, sample, expected, longTasks))
          }
        }
      } finally { before.dispose(); after.dispose() }
    }
    return { schemaVersion: 1, generatedAt: new Date().toISOString(),
      environment: { userAgent: navigator.userAgent, hardwareConcurrency: navigator.hardwareConcurrency,
        deviceMemoryGiB: navigator.deviceMemory ?? null, viewport: { width: innerWidth, height: innerHeight, dpr: devicePixelRatio },
        renderingBackend: 'Worker computation; no Canvas rendering is part of this benchmark', longTaskObserverAvailable: supportsLongTasks },
      methodology: { sizes, iterations, operations, beforePath, afterPath,
        dataset: 'Two columns: ((row*17)%8191)-4096 with row%127 null; ((row*7919)%12289)-6144 with row%199 null.',
        comparison: 'Same generated WASM API, dataset, step budget, host yield, transfer, result copy, and full element-by-element output comparison; warm order alternates.',
        memoryLimits: [
          'WASM memory.buffer.byteLength is the measured linear-memory page high-water mark, not live allocation size; pages cannot shrink.',
          'Custom allocator counters cover managed retained capacity and bounded cache, not all Rust or browser allocations.',
          'Chrome JS heap readings are sampled and noisy, and do not include complete Worker/GPU process memory.',
          'New-worker wall time below starts after WASM initialization; initialization duration is separately recorded.',
        ] },
      samples, summary: summarize(samples), allParity: samples.every(sample => sample.parity) }
  } finally { observer?.disconnect() }
}

async function createClient(modulePath) {
  const worker = new Worker(new URL('./allocator-benchmark.worker.mjs', import.meta.url), { type: 'module' })
  const pending = new Map()
  let nextId = 0
  worker.onmessage = ({ data }) => {
    const request = pending.get(data.id)
    if (!request) return
    pending.delete(data.id)
    data.error ? request.reject(new Error(JSON.stringify(data.error))) : request.resolve(data)
  }
  worker.onerror = event => {
    for (const request of pending.values()) request.reject(new Error(event.message))
    pending.clear()
  }
  const send = (data, transfer = []) => new Promise((resolve, reject) => {
    const id = ++nextId
    pending.set(id, { resolve, reject })
    worker.postMessage({ ...data, id }, transfer)
  })
  const started = performance.now()
  // The generated WASM loader in public/ must be served without Vite's ?import transform.
  const moduleUrl = new URL(modulePath, location.origin).href
  try { await send({ type: 'initialize', modulePath: moduleUrl }) } catch (error) { worker.terminate(); throw error }
  return { send, initializationMs: performance.now() - started, dispose: () => {
    worker.terminate()
    for (const request of pending.values()) request.reject(new Error('Benchmark worker disposed'))
    pending.clear()
  } }
}

async function measure(client, variant, regime, operation, rowCount, sample, expected, longTasks) {
  const values = new Float64Array(rowCount * 2)
  const states = new Uint8Array(rowCount * 2)
  for (let row = 0; row < rowCount; row++) {
    values[row] = ((row * 17) % 8191) - 4096
    states[row] = row % 127 === 0 ? 0 : 1
    values[rowCount + row] = ((row * 7919) % 12289) - 6144
    states[rowCount + row] = row % 199 === 0 ? 0 : 1
  }
  const heapBeforeBytes = performance.memory?.usedJSHeapSize ?? null
  const started = performance.now()
  const result = await client.send({ type: 'task', operation, rowCount, values, states }, [values.buffer, states.buffer])
  const wallMs = performance.now() - started
  const ended = performance.now()
  if (values.byteLength !== 0 || states.byteLength !== 0) throw new Error('Input transfer did not release main-thread ownership')
  const key = `${operation}-${rowCount}`
  const previous = expected.get(key)
  if (!previous) expected.set(key, result.indices)
  else {
    if (previous.length !== result.indices.length) throw new Error(`Output length changed for ${key}`)
    for (let index = 0; index < previous.length; index++) {
      if (previous[index] !== result.indices[index]) throw new Error(`Output changed for ${key} at ${index}`)
    }
  }
  const transfer = result.metadata.transfer
  if (transfer.inputCopies !== 2 || transfer.inputBytes !== rowCount * 18 || transfer.outputCopies !== 1
    || transfer.outputBytes !== result.indices.byteLength || transfer.rustBufferClones !== 0) throw new Error('Boundary copy contract changed')
  if (variant === 'after' && (!result.poolAfter || result.poolAfter.liveBytes !== 0)) throw new Error('Managed input owner was not released after completion')
  const relevantTasks = longTasks.filter(task => task.startTime >= started && task.startTime < ended)
  const { indices, id, ...metrics } = result
  return { variant, regime, sample, wallMs, initializationMs: client.initializationMs,
    heapBeforeBytes, heapAfterBytes: performance.memory?.usedJSHeapSize ?? null,
    transferInputBytes: rowCount * 18, transferOutputBytes: indices.byteLength,
    longTasks: { count: relevantTasks.length, totalMs: relevantTasks.reduce((sum, task) => sum + task.duration, 0),
      maxMs: Math.max(0, ...relevantTasks.map(task => task.duration)) }, ...metrics, parity: true }
}

function summarize(samples) {
  const groups = new Map()
  for (const sample of samples) {
    const key = `${sample.rowCount}/${sample.operation}/${sample.regime}/${sample.variant}`
    if (!groups.has(key)) groups.set(key, [])
    groups.get(key).push(sample)
  }
  return [...groups.entries()].map(([key, rows]) => ({ key, samples: rows.length,
    p50WallMs: percentile(rows.map(row => row.wallMs), 0.5), p95WallMs: percentile(rows.map(row => row.wallMs), 0.95),
    p50InputRetentionMs: percentile(rows.map(row => row.inputRetentionMs), 0.5),
    maxWasmMemoryBytes: Math.max(...rows.map(row => row.memoryPeakBytes)),
    maxManagedResidentBytes: rows[0].poolAfter ? Math.max(...rows.map(row => row.poolAfter.liveBytes + row.poolAfter.cachedBytes)) : null,
  }))
}

function percentile(values, fraction) {
  values.sort((left, right) => left - right)
  return values[Math.max(0, Math.ceil(values.length * fraction) - 1)]
}
