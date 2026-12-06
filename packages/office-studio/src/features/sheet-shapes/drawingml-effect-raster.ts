import { OfficeComputeClient, type ComputeClientOptions } from '../../compute/client'
import type { ComputeMetrics } from '../../compute/protocol'
import type { DrawingMLEffectGraph, DrawingMLEffect } from '../../domain/drawingml-effects'
import type { SheetShapeFill } from '../../domain/sheet-shapes'
import { assertDrawingMLEffectGraph, drawingMLEffectSources } from './drawingml-effect-model'
import type { ShapeSurfaceOptions } from './sheet-shape-surface-effects'
import { parseColor } from '../../rendering/geometry'

export interface DrawingMLEffectRasterOptions extends ShapeSurfaceOptions {
  computeClientFactory?: (options?: ComputeClientOptions) => OfficeComputeClient
  signal?: AbortSignal
  sourceTransform?: 'signatureWhiteRemoval'
  isCurrent?(): boolean
  sources?: Partial<Record<'fill' | 'line' | 'fillLine' | 'children', HTMLCanvasElement>>
  paintFill?(target: CanvasRenderingContext2D, fill: SheetShapeFill): void
  onMetrics?(metrics: DrawingMLEffectRasterMetrics): void
}
export interface DrawingMLEffectRasterMetrics {
  canvasReadbacks: number; canvasReadbackBytes: number; packingCopies: number; packingBytes: number
  presentationCopies: number; presentationBytes: number; canvasWrites: number; canvasWriteBytes: number; compute: ComputeMetrics
}
let sequence = 0
const defaultComputeFactory = (options?: ComputeClientOptions) => new OfficeComputeClient(options)
const computers = new WeakMap<typeof defaultComputeFactory, { client: OfficeComputeClient; owners: number }>()

/** Pixel algorithms are exclusively Rust. Canvas supplies glyph/path/fill
 * rasterization and presents the independent result after its owner guard. */
export async function applyDrawingMLEffectRaster(canvas: HTMLCanvasElement, graph: DrawingMLEffectGraph,
  options: DrawingMLEffectRasterOptions): Promise<void> {
  assertDrawingMLEffectGraph(graph, fill => { if (!fill || typeof fill !== 'object') throw new TypeError('效果填充无效。') })
  if (options.signal?.aborted || options.isCurrent?.() === false) throw new DOMException('效果已取消。', 'AbortError')
  const target = canvas.getContext('2d')
  if (!target) throw new Error('无法读取效果源画布。')
  const width = canvas.width, height = canvas.height, bytes = width * height * 4
  const layers: Uint8ClampedArray[] = [target.getImageData(0, 0, width, height).data]
  const sources: Record<string, number> = { owner: 0 }, fills: Record<string, number> = {}
  const add = (source: HTMLCanvasElement) => {
    const context = source.getContext('2d')
    if (!context || source.width !== width || source.height !== height) throw new Error('效果源图层尺寸不一致。')
    if ((layers.length + 1) * bytes > options.budget) throw new RangeError('效果源图层超过内存预算。')
    layers.push(context.getImageData(0, 0, width, height).data)
    return layers.length - 1
  }
  for (const name of drawingMLEffectSources(graph)) {
    const source = options.sources?.[name]
    if (!source) throw new Error(`DrawingML 效果来源 ${name} 尚未准备。`)
    sources[name] = add(source)
  }
  const normalized = structuredClone(graph)
  const visit = (node: DrawingMLEffect, path: string) => {
    for (const color of node.colors ?? []) {
      // Canonicalize using the host's CSS parser; the original author graph is
      // retained untouched and the kernel validates the resolved components.
      target.save(); target.fillStyle = '#000000'; target.fillStyle = color.color
      const channels = parseColor(String(target.fillStyle)); target.restore()
      color.color = `rgba(${Math.round(channels[0] * 255)},${Math.round(channels[1] * 255)},${Math.round(channels[2] * 255)},${channels[3]})`
    }
    if (node.fill) {
      if (!options.paintFill) throw new Error('效果填充缺少宿主栅格适配。')
      const fill = (options.createCanvas ?? (() => canvas.ownerDocument.createElement('canvas')))()
      fill.width = width; fill.height = height
      try {
        const context = fill.getContext('2d'); if (!context) throw new Error('无法准备效果填充。')
        context.setTransform(options.ratioX, 0, 0, options.ratioY, -options.originX * options.ratioX, -options.originY * options.ratioY)
        options.paintFill(context, node.fill); fills[path] = add(fill)
      } finally { fill.width = fill.height = 1 }
    }
    node.children?.forEach((child, index) => visit(child, `${path}/${index}`))
  }
  visit(normalized, '0')
  const layerCount = layers.length, packed = new Uint8Array(bytes * layerCount)
  for (let index = 0; index < layers.length; index++) packed.set(layers[index]!, index * bytes)
  // The packed input now owns the transport bytes. Release the readback views
  // before yielding so they do not stay retained alongside the Worker input.
  layers.length = 0
  const factory = options.computeClientFactory ?? defaultComputeFactory
  let owner = computers.get(factory)
  if (!owner) { owner = { client: factory({ memoryBudgetBytes: 256 * 1024 * 1024 }), owners: 0 }; computers.set(factory, owner) }
  const { client } = owner, documentId = `drawingml-raster-${++sequence}`
  owner.owners++
  try {
    const result = await client.submit({ kind: 'drawingmlEffects', layers: packed, params: { schemaVersion: 1, width, height,
      shapeWidth: options.width, shapeHeight: options.height, originX: options.originX, originY: options.originY,
      ratioX: options.ratioX, ratioY: options.ratioY, rotation: options.rotation ?? 0, ...(options.sourceTransform ? { sourceTransform: options.sourceTransform } : {}),
      layerCount, sources, fills, graph: normalized } },
    { documentId, modelRevision: 0, ownership: 'transfer', signal: options.signal, priority: 'interactive',
      memoryBudgetBytes: Math.min(client.memoryBudgetBytes, Math.max(1, options.budget)) }).promise
    if (options.signal?.aborted || options.isCurrent?.() === false || canvas.width !== width || canvas.height !== height || !client.isCurrent(result)) throw new DOMException('效果宿主已失效。', 'AbortError')
    if (result.output.kind !== 'drawingmlEffects') throw new Error('效果计算结果类型不匹配。')
    const output = target.createImageData(width, height); output.data.set(result.output.pixels)
    target.putImageData(output, 0, 0)
    options.onMetrics?.({ canvasReadbacks: layerCount, canvasReadbackBytes: bytes * layerCount, packingCopies: layerCount, packingBytes: bytes * layerCount,
      presentationCopies: 1, presentationBytes: bytes, canvasWrites: 1, canvasWriteBytes: bytes, compute: result.metrics })
  } finally { client.forgetDocument(documentId); if (--owner.owners === 0) { computers.delete(factory); client.dispose() } }
}

export function drawingMLEffectGraphForList(list: DrawingMLEffect[]): DrawingMLEffectGraph {
  return { kind: 'cont', attributes: { type: 'tree' }, children: list }
}

/** Drive a shared painting pipeline synchronously when no Worker step is
 * required. Explicit async callers use the same generator and await its jobs. */
export type DrawingMLRasterStep = () => Promise<void>
export function runRasterSteps<Result>(steps: Generator<DrawingMLRasterStep, Result, void>): Result {
  const result = steps.next()
  if (!result.done) {
    steps.return(undefined as Result)
    throw new Error('DRAWINGML_ASYNC_REQUIRED: 该效果需要异步画布准备。')
  }
  return result.value
}
export async function runRasterStepsAsync<Result>(steps: Generator<DrawingMLRasterStep, Result, void>): Promise<Result> {
  try {
    let result = steps.next()
    while (!result.done) { await result.value(); result = steps.next() }
    return result.value
  } catch (error) { steps.return(undefined as Result); throw error }
}
