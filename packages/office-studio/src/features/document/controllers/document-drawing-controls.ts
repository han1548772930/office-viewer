import type { DrawingAffineGeometry } from '../../../domain/drawing-affine'
import type { IRotationHandlePlacement } from '../../../rendering/drawing-transformer-rotation'
import { documentShapeCanvasHandles, documentShapeCanvasTransformer, type DocumentShapeCanvasControlView, type DocumentShapeCanvasTransformer } from './document-shape-canvas'
import { documentViewZoomScale } from '../layout/document-view-scale'

export interface DocumentDrawingControlTarget { key: string; geometry: DrawingAffineGeometry; handles: boolean }

/** Editor-owned derived controls. Nothing here enters the document or content history.
 * Fixed Univer 6a0969cc scene.transformer.ts keeps rotation sides across viewport
 * refreshes, prunes them on deselection, and avoids every enabled resize control.
 * Source and Apache-2.0 adaptation: third_party/univer-transformer/NOTICE. */
export class DocumentDrawingControlOwner {
  private readonly sides = new Map<string, IRotationHandlePlacement['side']>()

  prepare(targets: readonly DocumentDrawingControlTarget[], zoom: number, view: Pick<DocumentShapeCanvasControlView, 'bounds' | 'offset'>): ReadonlyMap<string, DocumentShapeCanvasTransformer> {
    const scale = documentViewZoomScale(zoom), keys = new Set(targets.map(target=>target.key))
    for (const key of this.sides.keys()) if (!keys.has(key)) this.sides.delete(key)
    const obstacles = targets.flatMap(target=>target.handles?documentShapeCanvasHandles(target,zoom).filter(control=>control.kind!=='rotate'):[])
      .map(control=>({x:view.offset.x+control.x*scale,y:view.offset.y+control.y*scale,radius:Math.hypot(control.width,control.height)*scale/2}))
    const result = new Map<string,DocumentShapeCanvasTransformer>()
    for (const target of targets) {
      const transformer=documentShapeCanvasTransformer(target,zoom,{...view,obstacles,previousSide:this.sides.get(target.key)},target.handles)
      if (transformer.rotationSide) this.sides.set(target.key,transformer.rotationSide)
      result.set(target.key,transformer)
    }
    return result
  }

  clear(): void { this.sides.clear() }
}
