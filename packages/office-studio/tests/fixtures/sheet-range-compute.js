// Binding fixture for the production Worker planner. Native and browser Rust
// drafts independently cover the real cursor and WASM memory lifetime.
export function sheetRangeWasmFixture(options = {}) {
  const memory = new WebAssembly.Memory({ initial: 2 }), calls = []
  const module = {
    compute_yield: options.yieldWorker ?? (async () => {}),
    create_sheet_range_cursor(rows, columns, { context, params }) {
      const call = { rows: [...rows], columns: [...columns], params, freed: false, batches: 0 }
      calls.push(call)
      let offset = 0, copiedBytes = 0
      const total = params.paired ? rows.length : rows.length * columns.length
      const mod = (value, count) => (value % count + count) % count
      return {
        next_batch(count) {
          const end = Math.min(offset + count, total), batch = new Uint32Array((end - offset) * 7)
          let index = 0
          for (; offset < end; offset++) {
            const row = params.paired ? offset : Math.floor(offset / columns.length), column = params.paired ? offset : offset % columns.length
            const vertical = params.direction === 'up' || params.direction === 'down'
            const ordinal = params.direction === 'up' ? row - rows.length : params.direction === 'down' ? params.sourceRows + row
              : params.direction === 'left' ? column - columns.length : params.direction === 'right' ? params.sourceColumns + column : row
            batch.set([rows[row], columns[column], row, column,
              params.direction === 'copy' ? row % params.sourceRows : vertical ? mod(ordinal, params.sourceRows) : row,
              params.direction === 'copy' ? column % params.sourceColumns : vertical ? column : mod(ordinal, params.sourceColumns), ordinal >>> 0], index)
            index += 7
          }
          call.batches++; copiedBytes += batch.byteLength
          options.corruptBatch?.(batch, call)
          return batch
        },
        metadata() {
          return { context, processed: offset, total, transfer: { inputCopies: 2, inputBytes: (rows.length + columns.length) * 4,
            outputCopies: call.batches, outputBytes: copiedBytes, rustBufferClones: 0, controlDtoConversions: 2, jsonConversions: 0 } }
        },
        free() { call.freed = true },
      }
    },
  }
  return { module, memory, calls, engineVersion: 'sheet-range-binding-fixture' }
}

export function installSheetRangeSubmit(client, dependencies, options = {}) {
  const requests = [], loaded = sheetRangeWasmFixture(options)
  client.submit = (input, submitOptions) => {
    dependencies.validateTask?.(input, submitOptions.memoryBudgetBytes ?? client.memoryBudgetBytes)
    const views = dependencies.taskViews(input)
    const task = submitOptions.ownership === 'transfer' ? structuredClone(input, { transfer: views.map(view => view.buffer) }) : structuredClone(input)
    const requestId = `sheet-range-draft-${requests.length + 1}`
    const request = { task, options: submitOptions, requestId }; requests.push(request)
    const context = dependencies.createWasmTaskControl('sheetRange', requestId, submitOptions.documentId, submitOptions.modelRevision,
      { maxInputBytes: submitOptions.memoryBudgetBytes ?? client.memoryBudgetBytes, maxOutputBytes: submitOptions.memoryBudgetBytes ?? client.memoryBudgetBytes,
        maxWorkingBytes: submitOptions.memoryBudgetBytes ?? client.memoryBudgetBytes })
    const check = () => { if (submitOptions.signal?.aborted) throw new dependencies.ComputeError('COMPUTE_CANCELLED', 'Draft request cancelled') }
    const promise = (async () => {
      await options.beforeCalculate?.(request)
      check()
      const result = await dependencies.calculateSheetRange(loaded, task, context, check, ratio => submitOptions.onProgress?.({
        type: 'progress', requestId, documentId: submitOptions.documentId, modelRevision: submitOptions.modelRevision,
        phase: 'computing', unit: 'cells', ratio, processed: Math.floor(task.params.visitedCells * ratio), total: task.params.visitedCells,
      }))
      check()
      if (!dependencies.readSheetRangeOutput(result.output, task)) throw new dependencies.ComputeError('COMPUTE_PROTOCOL_MISMATCH', 'Draft output contract failed')
      return { type: 'result', requestId, documentId: submitOptions.documentId, modelRevision: submitOptions.modelRevision,
        context, engineVersion: loaded.engineVersion, output: result.output, metrics: { elapsedMs: 0, inputBytes: 0, estimatedPeakBytes: 0,
          boundary: result.boundary, transport: { inputTransfers: views.length, inputBytes: 0, outputTransfers: result.buffers.length, outputBytes: 0, structuredResultMessages: 0 } } }
    })()
    return { requestId, promise, cancel() {} }
  }
  return { requests, loaded }
}

export function deferred() {
  let resolve, reject
  const promise = new Promise((yes, no) => { resolve = yes; reject = no })
  return { promise, resolve, reject }
}
