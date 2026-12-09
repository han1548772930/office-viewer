import type { DocumentModel } from '../../../domain/model'
import type { DrawingAffineGeometry } from '../../../domain/drawing-affine'
import { drawingAffineBounds, drawingAffinePoint, invertDrawingAffine, multiplyDrawingAffine } from '../../../domain/drawing-affine'
import { cloneModel } from '../../../domain/serialization'
import { sheetShapePathStroke } from '../../../domain/sheet-shapes'
import type { DocumentSelection } from '../model/document-model'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { sameDocumentInputLocation, type DocumentInputSession } from '../model/document-input-session'
import type { DocumentShapeCommand } from '../commands/document-shape-commands'
import type { DocumentLayoutShape } from '../layout/document-shape-layout'
import type { DocumentShapeRasterSources } from '../shapes/document-shape-raster'
import { sheetShapeCanvasPath } from '../../sheet-shapes/sheet-shape-geometry'

export interface DocumentShapeCanvasTarget { source: DocumentModel; shapeId: string; selection: DocumentSelection; host?: DocumentAuxiliaryBlockHost; inputSession?: DocumentInputSession }
export interface DocumentShapeCanvasCommandRequest { target: DocumentShapeCanvasTarget; command: DocumentShapeCommand }
export interface DocumentShapeCanvasOperationRequest { target: DocumentShapeCanvasTarget; mode: 'format' | 'text' | 'context' }
export type DocumentShapeHandle = 'nw' | 'ne' | 'sw' | 'se' | 'rotate'
export interface DocumentShapeGesture { target: DocumentShapeCanvasTarget; shape: DocumentLayoutShape; start: { x: number; y: number }; handle?: DocumentShapeHandle; pointerId: number }
export function captureDocumentShapeCanvasTarget(source: DocumentModel, shapeId: string, selection: DocumentSelection, host?: DocumentAuxiliaryBlockHost, inputSession?: DocumentInputSession): DocumentShapeCanvasTarget {
  return { source, shapeId, selection: cloneModel(selection), ...(host ? { host: cloneModel(host) } : {}), ...(inputSession ? { inputSession: cloneModel(inputSession) } : {}) }
}
export function documentShapeCanvasTargetCurrent(target: DocumentShapeCanvasTarget, current: { source: DocumentModel; model: DocumentModel; host?: DocumentAuxiliaryBlockHost; selection: DocumentSelection; session?: DocumentInputSession; requireSession?: boolean; disabled?: boolean }): boolean {
  if (current.disabled || target.source !== current.source || !sameDocumentBlockHost(target.host, current.host)
    || JSON.stringify(target.selection) !== JSON.stringify(current.selection) || !current.model.shapes?.some(shape => shape.id === target.shapeId)) return false
  const input = target.inputSession, latest = current.session
  return !current.requireSession && !input || !!input?.valid && !!latest?.valid && input.modelRevision === latest.modelRevision
    && input.generation === latest.generation && sameDocumentInputLocation(input.location, latest.location)
}
export function documentShapeCanvasCommandMatchesTarget(request: DocumentShapeCanvasCommandRequest): boolean {
  const command = request.command
  return command.id !== 'doc.command.insert-shape' && (command.id === 'doc.command.arrange-shapes' || command.id === 'doc.command.remove-shapes'
    ? command.shapeIds.length === 1 && command.shapeIds[0] === request.target.shapeId : command.shapeId === request.target.shapeId)
}
export function documentShapeCanvasHandles(shape: Pick<DocumentLayoutShape, 'geometry'>, zoom: number): Array<{ kind: DocumentShapeHandle; x: number; y: number }> {
  const geometry = shape.geometry, points = ([['nw',0,0],['ne',1,0],['se',1,1],['sw',0,1]] as const)
    .map(([kind,x,y]) => ({ kind, ...drawingAffinePoint(geometry.matrix, x * geometry.width, y * geometry.height) }))
  const edge = drawingAffinePoint(geometry.matrix, geometry.width / 2, geometry.height), center = drawingAffinePoint(geometry.matrix, geometry.width / 2, geometry.height / 2),
    distance = Math.hypot(edge.x - center.x, edge.y - center.y) || 1, stem = (28 + 2 + 2 + 9) / Math.max(.1, zoom / 100)
  return [...points, { kind: 'rotate', x: edge.x + (edge.x - center.x) / distance * stem, y: edge.y + (edge.y - center.y) / distance * stem }]
}
export function documentShapeCanvasHandleAt(shape: Pick<DocumentLayoutShape, 'geometry'>, x: number, y: number, zoom: number): DocumentShapeHandle | undefined {
  const scale = Math.max(.1, zoom / 100)
  return documentShapeCanvasHandles(shape, zoom).find(point => Math.hypot(point.x - x, point.y - y) * scale <= (point.kind === 'rotate' ? 9 : 7))?.kind
}
export function documentShapeAtPoint(sources: DocumentShapeRasterSources, x: number, y: number, host?: DocumentAuxiliaryBlockHost, includeBehindText = false): DocumentLayoutShape | undefined {
  const candidates = [...sources.values()].filter(({shape}) => shape.shape.selectable !== false && sameDocumentBlockHost(shape.host, host)
    && (includeBehindText || shape.shape.placement.wrappingStyle !== 'behindText') && x >= shape.x && x <= shape.x + shape.width && y >= shape.y && y <= shape.y + shape.height
    && (!shape.clip || x >= shape.clip.x && x <= shape.clip.x + shape.clip.width && y >= shape.clip.y && y <= shape.clip.y + shape.clip.height))
    .sort((a,b) => Number(b.shape.shape.placement.wrappingStyle === 'inFrontOfText') - Number(a.shape.shape.placement.wrappingStyle === 'inFrontOfText')
      || (a.rank!==undefined&&b.rank!==undefined?b.rank-a.rank:b.shape.layer-a.shape.layer))
  for (const {shape,raster} of candidates) {
    const point = drawingAffinePoint(invertDrawingAffine(shape.geometry.matrix), x, y), context = raster.canvas.getContext('2d')
    if (!context) continue
    if (shape.shape.shapeData?.smartArt) return shape
    context.save(); context.setTransform(1,0,0,1,0,0)
    try {
      // The raster owner retains both this Canvas context and the paths until
      // clear/dispose, including viewport deactivation. Pointer hits only read
      // that geometry and always restore the drawing context afterwards.
      for (const [index, path] of (raster.geometry?.paths ?? []).entries()) {
        const outline = raster.hitPaths?.[index] ?? sheetShapeCanvasPath(path.commands)
        if (path.fill !== 'none' && shape.shape.shapeData?.fill?.kind !== 'none' && context.isPointInPath(outline,point.x,point.y,path.fill === 'evenodd' ? 'evenodd' : 'nonzero')) return shape
        const stroke = sheetShapePathStroke(shape.shape.shapeData, index)
        context.lineWidth = Math.max(8, stroke?.width ?? 1)
        context.lineCap = stroke?.cap === 'round' || stroke?.cap === 'square' ? stroke.cap : 'butt'
        if (path.stroke && context.isPointInStroke(outline,point.x,point.y)) return shape
      }
      const rect = raster.geometry?.textRect
      if (shape.shape.shapeData?.text?.text && rect && point.x >= rect.left && point.x <= rect.left + rect.width && point.y >= rect.top && point.y <= rect.top + rect.height) return shape
    } finally { context.restore() }
  }
  return undefined
}
export function documentShapeGestureGeometry(gesture: DocumentShapeGesture, point: {x:number;y:number}, snap = false): DrawingAffineGeometry {
  const original = gesture.shape.geometry, matrix = original.matrix
  if (gesture.handle === 'rotate') {
    const center = drawingAffinePoint(matrix,original.width/2,original.height/2)
    let angle = Math.atan2(point.y-center.y,point.x-center.x)-Math.atan2(gesture.start.y-center.y,gesture.start.x-center.x)
    if (snap) angle = Math.round(angle/(Math.PI/12))*Math.PI/12
    const cosine = Math.cos(angle), sine = Math.sin(angle)
    return {...original,matrix:multiplyDrawingAffine({a:cosine,b:sine,c:-sine,d:cosine,e:center.x-cosine*center.x+sine*center.y,f:center.y-sine*center.x-cosine*center.y},matrix)}
  }
  if (gesture.handle) {
    const inverse = invertDrawingAffine(matrix), fixed = {x:gesture.handle.endsWith('w')?original.width:0,y:gesture.handle.startsWith('n')?original.height:0},
      start = drawingAffinePoint(inverse,gesture.start.x,gesture.start.y), next = drawingAffinePoint(inverse,point.x,point.y)
    let sx = Math.max(.01,Math.min(100,(next.x-fixed.x)/(start.x-fixed.x))), sy = Math.max(.01,Math.min(100,(next.y-fixed.y)/(start.y-fixed.y)))
    if (snap) sx = sy = Math.max(sx,sy)
    return {...original,matrix:multiplyDrawingAffine(matrix,{a:sx,b:0,c:0,d:sy,e:fixed.x*(1-sx),f:fixed.y*(1-sy)})}
  }
  if (gesture.shape.shape.placement.wrappingStyle === 'inline' && !gesture.shape.glyph.shapeAtom?.group) return original
  return {...original,matrix:{...matrix,e:matrix.e+point.x-gesture.start.x,f:matrix.f+point.y-gesture.start.y}}
}
export function documentShapeGestureCommand(gesture: DocumentShapeGesture, geometry: DrawingAffineGeometry): DocumentShapeCommand {
  const shape = gesture.shape, projection = multiplyDrawingAffine(shape.geometry.matrix,invertDrawingAffine(shape.shape.geometry.matrix)),
    local = {...geometry,matrix:multiplyDrawingAffine(invertDrawingAffine(projection),geometry.matrix)}, bounds = drawingAffineBounds(geometry)
  const placement = shape.placementOrigin && !shape.glyph.shapeAtom?.group ? {...shape.shape.placement,
    positionH:{relativeFrom:0,posOffset:bounds.left-shape.placementOrigin.x}, positionV:{relativeFrom:1,posOffset:bounds.top-shape.placementOrigin.y}} : undefined
  return {id:'doc.command.update-shape-data',shapeId:shape.shape.id,patch:{geometry:local},...(placement?{placement}:{})}
}
