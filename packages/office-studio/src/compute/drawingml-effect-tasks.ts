import { ComputeError } from './errors'
import { isRecord } from './protocol'
import { isCompleteArrayBufferView, isLiveArrayBufferView } from '../platform/wasm/task-protocol.ts'
import { assertDrawingMLEffectGraph, compileDrawingMLEffectGraph } from '../features/sheet-shapes/drawingml-effect-model'
import { DRAWINGML_EFFECT_ENGINE, type DrawingMLEffectTask, type DrawingMLEffectParams, type DrawingMLEffectOutput } from './drawingml-effect-protocol'

function invalid(): never { throw new ComputeError('COMPUTE_INVALID_INPUT', 'DrawingML 效果图、栅格或图层输入无效。') }
const positive = (value: unknown, maximum: number) => typeof value === 'number' && Number.isFinite(value) && value > 0 && value <= maximum
export function validateDrawingMLEffectTask(value: unknown): asserts value is DrawingMLEffectTask {
  if (!isRecord(value) || value.kind !== 'drawingmlEffects' || !(value.layers instanceof Uint8Array) || !isRecord(value.params)) invalid()
  const params = value.params
  if (params.schemaVersion !== 1 || !Number.isSafeInteger(params.width) || !Number.isSafeInteger(params.height)
    || !positive(params.width, 16384) || !positive(params.height, 16384) || Number(params.width) * Number(params.height) > (params.sourceTransform === 'signatureWhiteRemoval' ? 4096 * 4096 : 16_000_000)
    || !positive(params.shapeWidth, 1e6) || !positive(params.shapeHeight, 1e6) || !positive(params.ratioX, 1e6) || !positive(params.ratioY, 1e6)
    || typeof params.originX !== 'number' || !Number.isFinite(params.originX) || Math.abs(params.originX) > 1e9
    || typeof params.originY !== 'number' || !Number.isFinite(params.originY) || Math.abs(params.originY) > 1e9
    || !Number.isSafeInteger(params.layerCount) || !positive(params.layerCount, 261) || !isRecord(params.sources) || params.sources.owner !== 0 || !isRecord(params.fills)
    || params.rotation !== undefined && (typeof params.rotation !== 'number' || !Number.isFinite(params.rotation) || Math.abs(params.rotation) > 1e9)
    || params.sourceTransform !== undefined && params.sourceTransform !== 'signatureWhiteRemoval'
    || Object.keys(params).some(key => !['schemaVersion', 'width', 'height', 'shapeWidth', 'shapeHeight', 'originX', 'originY', 'ratioX', 'ratioY', 'rotation', 'sourceTransform', 'layerCount', 'sources', 'fills', 'graph'].includes(key))
    || Object.keys(params.sources).some(key => !['owner', 'fill', 'line', 'fillLine', 'children'].includes(key))) invalid()
  for (const layer of [...Object.values(params.sources), ...Object.values(params.fills)]) if (!Number.isSafeInteger(layer) || Number(layer) < 0 || Number(layer) >= Number(params.layerCount)) invalid()
  assertDrawingMLEffectGraph(params.graph, fill => { if (!isRecord(fill)) invalid() })
  if (value.layers.byteLength !== Number(params.width) * Number(params.height) * Number(params.layerCount) * 4 || !(value.layers.buffer instanceof ArrayBuffer)) invalid()
  if (!isLiveArrayBufferView(value.layers)) invalid()
}
export function estimateDrawingMLEffectMemory(params: DrawingMLEffectParams) {
  const plan = compileDrawingMLEffectGraph(params.graph), uses = plan.nodes.map(() => 0)
  for (const id of plan.order) for (const input of plan.nodes[id]!.inputs) uses[input]!++
  uses[plan.output]!++
  let live = 0, peak = 0
  for (const id of plan.order) {
    if (!plan.nodes[id]!.source) { live++; peak = Math.max(peak, live) }
    for (const input of plan.nodes[id]!.inputs) if (--uses[input]! === 0 && !plan.nodes[input]!.source) live--
  }
  const outputBytes = params.width * params.height * 4, inputBytes = outputBytes * params.layerCount
  return { inputBytes, outputBytes, estimatedPeakBytes: inputBytes * 2 + outputBytes * (Math.max(peak, 2) + 4) + 8 * 1024 * 1024 }
}
export function readDrawingMLEffectOutput(value: unknown, params: DrawingMLEffectParams): DrawingMLEffectOutput | null {
  if (!isRecord(value) || value.kind !== 'drawingmlEffects' || value.engineVersion !== DRAWINGML_EFFECT_ENGINE || value.width !== params.width || value.height !== params.height
    || (value.sourceTransform ?? undefined) !== params.sourceTransform
    || !(value.pixels instanceof Uint8Array) || value.pixels.length !== params.width * params.height * 4 || !isCompleteArrayBufferView(value.pixels)) return null
  return { kind: 'drawingmlEffects', engineVersion: DRAWINGML_EFFECT_ENGINE, width: params.width, height: params.height, pixels: value.pixels,
    ...(params.sourceTransform ? { sourceTransform: params.sourceTransform } : {}) }
}
