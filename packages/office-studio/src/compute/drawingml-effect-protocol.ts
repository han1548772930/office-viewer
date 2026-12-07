import type { DrawingMLEffectGraph } from '../domain/drawingml-effects'

export const DRAWINGML_EFFECT_ENGINE = 'drawingml-effects-1' as const
export interface DrawingMLEffectParams {
  schemaVersion: 1; width: number; height: number; shapeWidth: number; shapeHeight: number
  originX: number; originY: number; ratioX: number; ratioY: number; layerCount: number
  rotation?: number
  /** Transient raster preparation, excluded from persistent DrawingML. */
  sourceTransform?: 'signatureWhiteRemoval'
  sources: Record<string, number>; fills: Record<string, number>; graph: DrawingMLEffectGraph
}
export interface DrawingMLEffectTask { kind: 'drawingmlEffects'; layers: Uint8Array; params: DrawingMLEffectParams }
export interface DrawingMLEffectOutput {
  kind: 'drawingmlEffects'; engineVersion: typeof DRAWINGML_EFFECT_ENGINE
  width: number; height: number; pixels: Uint8Array
  /** Preserved through Worker normalization so the client can verify the requested transform. */
  sourceTransform?: DrawingMLEffectParams['sourceTransform']
}
