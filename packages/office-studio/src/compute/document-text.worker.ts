import { ComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'
import type { DocumentBidiTask, DocumentBidiOutput } from './document-bidi-protocol.ts'
import { DOCUMENT_SHAPING_NO_PATH, documentShapingSegmentStride, type DocumentShapingTask, type DocumentShapingOutput } from './document-shaping-protocol.ts'
import { documentTextOutputBytes, documentTextOutputViews, readDocumentBidiOutput, readDocumentShapingOutput } from './document-text-results.ts'
import { validateTask } from './tasks.ts'
import type { LoadedComputeWasm, WasmDocumentBidiResult, WasmDocumentShapingResult, WasmStepper } from './wasm.worker.ts'
import { readBoundaryCopyStats, requireIndependentOutput, requireMatchingWasmResult, requireWasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { BoundaryCopyStats, WasmTaskControl } from '../platform/wasm/task-protocol.ts'

type DocumentTextTask = DocumentBidiTask | DocumentShapingTask
type DocumentTextOutput = DocumentBidiOutput | DocumentShapingOutput
function invalid(): never { throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '文档文字计算结果与请求不一致') }

/** Validate bulk outputs inside the Worker, with cancellable bounded passes.
 * The main thread only repeats dimensions, ownership and boundary metrics. */
export async function validateDocumentTextOutput(output: DocumentTextOutput, task: DocumentTextTask, pause: () => Promise<void>): Promise<void> {
  if (output.kind === 'documentBidi') {
    if (task.kind !== 'documentBidi') invalid()
    for (let start = 0; start < output.levels.length; start += 8192) {
      const end = Math.min(output.levels.length, start + 8192)
      for (let index = start; index < end; index++) if (output.levels[index]! > 126 || output.baseLevels[index]! > 1) invalid()
      await pause()
    }
    for (let start = 0; start < output.paragraphLevels.length; start += 8192) {
      const end = Math.min(output.paragraphLevels.length, start + 8192)
      for (let index = start; index < end; index++) if (output.paragraphLevels[index]! > 1) invalid()
      await pause()
    }
    return
  }
  if (task.kind !== 'documentShaping') invalid()
  if (output.pathOffsets[0] !== 0 || output.pathOffsets[output.pathOffsets.length - 1] !== output.commandCount) invalid()
  const stride = documentShapingSegmentStride(task.params)
  let previousSegment = 0
  for (let start = 0; start < output.glyphCount; start += 2048) {
    const end = Math.min(output.glyphCount, start + 2048)
    for (let index = start; index < end; index++) {
      const offset = index * 5, clusterStart = output.glyphs[offset + 1]!, clusterEnd = output.glyphs[offset + 2]!
      const segment = output.glyphs[offset + 3]!, path = output.glyphs[offset + 4]!
      if (segment < previousSegment || segment >= task.params.segmentCount || clusterStart > clusterEnd || path !== DOCUMENT_SHAPING_NO_PATH && path >= output.pathCount) invalid()
      previousSegment = segment
      const segmentStart = task.segments[segment * stride]!, segmentEnd = segmentStart + task.segments[segment * stride + 1]!
      if (clusterStart < segmentStart || clusterEnd > segmentEnd) invalid()
    }
    await pause()
  }
  for (let start = 1; start < output.pathOffsets.length; start += 8192) {
    const end = Math.min(output.pathOffsets.length, start + 8192)
    for (let index = start; index < end; index++) if (output.pathOffsets[index]! < output.pathOffsets[index - 1]!) invalid()
    await pause()
  }
  for (let start = 0; start < output.pathCommands.length; start += 8192) {
    const end = Math.min(output.pathCommands.length, start + 8192)
    for (let index = start; index < end; index++) if (output.pathCommands[index]! > 4) invalid()
    await pause()
  }
  for (const values of [output.positions, output.pathCoordinates]) for (let start = 0; start < values.length; start += 8192) {
    const end = Math.min(values.length, start + 8192)
    for (let index = start; index < end; index++) if (!Number.isFinite(values[index])) invalid()
    await pause()
  }
}

export async function calculateDocumentText(loaded: LoadedComputeWasm, task: DocumentTextTask, context: WasmTaskControl,
  checkCancellation: () => void, progress: (ratio: number) => void = () => {}): Promise<{ output: DocumentTextOutput; boundary: BoundaryCopyStats; buffers: ArrayBuffer[] }> {
  requireWasmTaskControl(context, task.kind)
  validateTask(task, context.budget.maxWorkingBytes)
  const pause = async () => { checkCancellation(); await loaded.module.compute_yield(); checkCancellation() }
  await pause()
  const candidate: unknown = task.kind === 'documentBidi'
    ? loaded.module.create_document_bidi(task.text, task.paragraphs, task.directions, { context, params: task.params })
    : createDocumentShaping(loaded, task, context)
  if (!isRecord(candidate) || !['step', 'progress', 'finish', 'free'].every(key => typeof candidate[key] === 'function')) {
    throw new ComputeError('COMPUTE_WASM_API_MISSING', '文档文字计算缺少 Rust 步进接口')
  }
  const stepper = candidate as unknown as WasmStepper<WasmDocumentBidiResult | WasmDocumentShapingResult>
  try {
    let done = false
    while (!done) {
      checkCancellation()
      // An individual UAX9 paragraph / HarfRust segment remains indivisible;
      // the client timeout and cancellation grace terminate its Worker.
      done = stepper.step(task.kind === 'documentBidi' ? 8192 : 1)
      progress(stepper.progress())
      await pause()
    }
    const raw: unknown = stepper.finish()
    try {
      const getters = task.kind === 'documentBidi' ? ['copy_levels', 'copy_base_levels', 'copy_paragraph_levels']
        : ['copy_glyphs', 'copy_positions', 'copy_path_offsets', 'copy_path_commands', 'copy_path_coordinates']
      if (!isRecord(raw) || ![...getters, 'metadata', 'free'].every(key => typeof raw[key] === 'function')) {
        throw new ComputeError('COMPUTE_WASM_API_MISSING', '文档文字计算缺少结果所有权接口')
      }
      let output: DocumentTextOutput | null
      let metadata: Record<string, unknown>
      if (task.kind === 'documentBidi') {
        const result = raw as unknown as WasmDocumentBidiResult
        const levels = result.copy_levels(), baseLevels = result.copy_base_levels(), paragraphLevels = result.copy_paragraph_levels()
        metadata = requireMatchingWasmResult(result.metadata(), context)
        if (metadata.textUnits !== task.params.textUnits || metadata.paragraphCount !== task.params.paragraphCount) invalid()
        output = readDocumentBidiOutput({ kind: task.kind, unicodeVersion: metadata.unicodeVersion, levels, baseLevels, paragraphLevels }, task.params)
      } else {
        const result = raw as unknown as WasmDocumentShapingResult
        const glyphs = result.copy_glyphs(), positions = result.copy_positions(), pathOffsets = result.copy_path_offsets()
        const pathCommands = result.copy_path_commands(), pathCoordinates = result.copy_path_coordinates()
        metadata = requireMatchingWasmResult(result.metadata(), context)
        output = readDocumentShapingOutput({ ...metadata, kind: task.kind, glyphs, positions, pathOffsets, pathCommands, pathCoordinates }, task.params)
      }
      if (!output || metadata.byteLength !== documentTextOutputBytes(output)) invalid()
      const buffers = documentTextOutputViews(output).map(view => requireIndependentOutput(view, loaded.memory))
      if (new Set(buffers).size !== buffers.length) invalid()
      await validateDocumentTextOutput(output, task, pause)
      checkCancellation()
      return { output, buffers, boundary: readBoundaryCopyStats(metadata.transfer) }
    } finally { if (isRecord(raw) && typeof raw.free === 'function') (raw.free as () => void).call(raw) }
  } finally { stepper.free() }
}

function createDocumentShaping(loaded: LoadedComputeWasm, task: DocumentShapingTask, context: WasmTaskControl): unknown {
  const module = loaded.module as typeof loaded.module & { create_document_shaping_batch?: typeof loaded.module.create_document_shaping }
  if (task.params.isolatedContexts) {
    if (typeof module.create_document_shaping_batch !== 'function') {
      throw new ComputeError('COMPUTE_WASM_API_MISSING', '字体塑形批次需要匹配 WASM 接口，请执行 build:compute')
    }
    return module.create_document_shaping_batch(task.text, task.segments, task.fontBytes, { context, params: task.params })
  }
  return module.create_document_shaping(task.text, task.segments, task.fontBytes, { context, params: task.params })
}
