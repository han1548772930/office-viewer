import { DocWrapStyle } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DrawingAffineGeometry } from '../../../domain/drawing-affine'
import { drawingAffineBounds, drawingAffinePoint, invertDrawingAffine, multiplyDrawingAffine } from '../../../domain/drawing-affine'
import { cloneModel } from '../../../domain/serialization'
import { sheetShapePathStroke } from '../../../domain/sheet-shapes'
import type { DocumentSelection } from '../model/document-model'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { sameDocumentInputLocation, type DocumentInputSession } from '../model/document-input-session'
import type { DocumentShapeCommand } from '../commands/document-shape-commands'
import { documentDrawingEditInstance } from '../layout/document-drawing-affinity'
import type { DocumentLayoutShape } from '../layout/document-shape-layout'
import type { DocumentShapeRasterSources } from '../shapes/document-shape-raster'
import { sheetShapeCanvasPath } from '../../sheet-shapes/sheet-shape-geometry'
import { placeRotationHandle, type IRotationHandleObstacle, type IRotationHandlePlacement } from '../../../rendering/drawing-transformer-rotation'
import { documentViewZoomScale } from '../layout/document-view-scale'

export interface DocumentShapeInstancePreference { page: number; key?: string }
/** View-only geometry preference. Never store the physical page on the shape. */
export function documentShapeProjectionForInstance(shapes: readonly DocumentLayoutShape[], id: string,
  host?: DocumentAuxiliaryBlockHost, preferred?: DocumentShapeInstancePreference): DocumentLayoutShape | undefined {
  const candidates = shapes.filter(item => item.shape.id === id && sameDocumentBlockHost(item.host, host))
  return preferred ? documentDrawingEditInstance(candidates, preferred) : candidates[0]
}
export interface DocumentShapeCanvasTarget { instance?: DocumentShapeInstancePreference; source: DocumentModel; shapeId: string; selection: DocumentSelection; host?: DocumentAuxiliaryBlockHost; inputSession?: DocumentInputSession }
export interface DocumentShapeCanvasCommandRequest { target: DocumentShapeCanvasTarget; command: DocumentShapeCommand }
export interface DocumentShapeCanvasOperationRequest { target: DocumentShapeCanvasTarget; mode: 'format' | 'text' | 'context' }
export type DocumentShapeHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w' | 'rotate'
export interface DocumentShapeCanvasControl {
  kind: DocumentShapeHandle; x: number; y: number; width: number; height: number; radius: number; angle: number
  stem?: { x1: number; y1: number; x2: number; y2: number }
  icon?: { x: number; y: number; angle: number }
}
/** Placement bounds and obstacles use screen pixels; returned geometry uses document coordinates. */
export interface DocumentShapeCanvasControlView {
  bounds: { left: number; top: number; right: number; bottom: number }
  offset: { x: number; y: number }
  obstacles?: readonly IRotationHandleObstacle[]
  previousSide?: IRotationHandlePlacement['side']
}
export interface DocumentShapeCanvasTransformer {
  outline: Array<{ x: number; y: number }>
  controls: DocumentShapeCanvasControl[]
  rotationSide?: IRotationHandlePlacement['side']
}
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
/** Fixed Univer 6a0969cc, transformer-config.ts / scene.transformer.ts / control.ts.
 * Source and Apache-2.0 adaptation: third_party/univer-transformer/NOTICE.
 * Retain the upstream anchor order, screen spacing and viewport placement.
 * Drawing and picking borrow the same prepared controls, including side hysteresis. */
export function documentShapeCanvasTransformer(shape: Pick<DocumentLayoutShape, 'geometry'>, zoom: number, view?: DocumentShapeCanvasControlView, handles = true): DocumentShapeCanvasTransformer {
  // Fit-width can make the effective Canvas zoom smaller than the user zoom
  // range. Controls and their inverse screen geometry must use that same scale.
  const scale = documentViewZoomScale(zoom)
  if (scale <= 0) return { outline: [], controls: [] }
  const { geometry } = shape, { matrix } = geometry,
    horizontal = Math.atan2(matrix.b, matrix.a), vertical = Math.atan2(matrix.d, matrix.c) - Math.PI / 2,
    horizontalLength = Math.hypot(matrix.a, matrix.b) || 1, verticalLength = Math.hypot(matrix.c, matrix.d) || 1,
    axisX = { x: matrix.a / horizontalLength, y: matrix.b / horizontalLength }, axisY = { x: matrix.c / verticalLength, y: matrix.d / verticalLength }
  const at = (cx: number, cy: number, dx = 0, dy = 0) => {
    const point = drawingAffinePoint(matrix, cx * geometry.width, cy * geometry.height)
    return { x: point.x + (axisX.x * dx + axisY.x * dy) / scale, y: point.y + (axisX.y * dx + axisY.y * dy) / scale }
  }
  // _getOutlinePosition: offset=3, strokeOffset=.5, path width/height +6.
  const outline = [at(0,0,-3.5,-3.5),at(1,0,2.5,-3.5),at(1,1,2.5,2.5),at(0,1,-3.5,2.5)]
  if (!handles) return { outline, controls: [] }
  // All enabled anchors remain present for small objects. Pick in reverse draw order.
  const points: DocumentShapeCanvasControl[] = ([['nw',0,0],['n',.5,0],['ne',1,0],['w',0,.5],['e',1,.5],['sw',0,1],['s',.5,1],['se',1,1]] as const)
    .map(([kind,x,y]) => {
      const side = kind.length === 1, across = kind === 'n' || kind === 's'
      // _createResizeAnchor also subtracts half the 1.5px stroke in both axes.
      return { kind, ...at(x,y,(x===0?-3:x===1?3:0)-.75,(y===0?-3:y===1?3:0)-.75),
        width: (side ? across ? 16 : 5 : 8) / scale, height: (side ? across ? 5 : 16 : 8) / scale,
        radius: (side ? 2.5 : 4) / scale, angle: side ? across ? horizontal : vertical : horizontal }
    })
  const toScreen = (point: {x:number;y:number}) => ({x:point.x*scale+(view?.offset.x??0),y:point.y*scale+(view?.offset.y??0)}),
    fromScreen = (point: {x:number;y:number}) => ({x:(point.x-(view?.offset.x??0))/scale,y:(point.y-(view?.offset.y??0))/scale}),
    corners = [at(0,0),at(1,0),at(1,1),at(0,1)].map(toScreen), center = toScreen(at(.5,.5)),
    preferred = {side:'bottom' as const,center:toScreen(at(.5,1,0,41)),attachment:toScreen(at(.5,1,0,3))},
    opposite = {side:'top' as const,center:toScreen(at(.5,0,0,-41)),attachment:toScreen(at(.5,0,0,-3))}
  if (view) {
    const {bounds} = view, left=Math.max(bounds.left,Math.min(...corners.map(point=>point.x))), right=Math.min(bounds.right,Math.max(...corners.map(point=>point.x))),
      top=Math.max(bounds.top,Math.min(...corners.map(point=>point.y))), bottom=Math.min(bounds.bottom,Math.max(...corners.map(point=>point.y)))
    if (right <= left || bottom <= top) return { outline, controls: points }
  }
  const placement = view ? placeRotationHandle({bounds:view.bounds,radius:22,artworkRadius:10,preferred,opposite,corners,
    obstacles:[...points.map(control=>({...toScreen(control),radius:Math.hypot(control.width,control.height)*scale/2})),...(view.obstacles??[]),{...center,radius:0}],previousSide:view.previousSide})
    : {...preferred,adjusted:false}
  if (!placement) return { outline, controls: points }
  const centerPoint=fromScreen(placement.center),shift=(distance:number)=>({x:centerPoint.x-(axisX.x+axisY.x)*distance/scale,y:centerPoint.y-(axisX.y+axisY.y)*distance/scale}),
    rotation: DocumentShapeCanvasControl = {kind:'rotate',...shift(.5),width:18/scale,height:18/scale,radius:9/scale,angle:horizontal,icon:{...shift(.625),angle:horizontal}}
  if (placement.adjusted) {
    const attachment=fromScreen(placement.attachment),distance=Math.hypot(centerPoint.x-attachment.x,centerPoint.y-attachment.y),t=Math.max(0,1-rotation.radius/Math.max(distance,1/scale))
    rotation.stem={x1:attachment.x,y1:attachment.y,x2:attachment.x+(centerPoint.x-attachment.x)*t,y2:attachment.y+(centerPoint.y-attachment.y)*t}
  }
  // Univer creates rotation controls before resize controls, so resize wins a mouse overlap.
  return { outline, controls: [rotation,...points], rotationSide: placement.side }
}
export function documentShapeCanvasHandles(shape: Pick<DocumentLayoutShape, 'geometry'>, zoom: number, view?: DocumentShapeCanvasControlView): DocumentShapeCanvasControl[] {
  return documentShapeCanvasTransformer(shape,zoom,view).controls
}
export function documentShapeCanvasControlPolygon(control: DocumentShapeCanvasControl): Array<{x:number;y:number}> {
  const { width, height, radius, angle } = control, cosine = Math.cos(angle), sine = Math.sin(angle), points: Array<{x:number;y:number}> = []
  for (const [cx, cy, start] of [[width/2-radius,-height/2+radius,-90],[width/2-radius,height/2-radius,0],[-width/2+radius,height/2-radius,90],[-width/2+radius,-height/2+radius,180]]) {
    for (let step = 0; step <= 6; step++) {
      const theta = (start! + step * 15) * Math.PI / 180, x = cx! + radius * Math.cos(theta), y = cy! + radius * Math.sin(theta)
      points.push({x:control.x+x*cosine-y*sine,y:control.y+x*sine+y*cosine})
    }
  }
  return points
}
export function documentShapeCanvasControlAt(controls: readonly DocumentShapeCanvasControl[], x: number, y: number, zoom: number, pointerType = 'mouse'): DocumentShapeCanvasControl | undefined {
  const scale = documentViewZoomScale(zoom)
  if (scale <= 0) return undefined
  const contains = (control: DocumentShapeCanvasControl) => {
    const dx = x - control.x, dy = y - control.y, cosine = Math.cos(control.angle), sine = Math.sin(control.angle),
      localX = Math.abs(dx * cosine + dy * sine), localY = Math.abs(-dx * sine + dy * cosine),stroke=(control.kind === 'rotate' ? .5 : .75)/scale
    // Control inherits BaseObject.isHit: rectangular bounds, including half the
    // stroke; rounded artwork does not change this fixed mouse-hit contract.
    return localX <= control.width/2+stroke && localY <= control.height/2+stroke
  }
  let nearest: DocumentShapeCanvasControl | undefined, nearestDistance = Infinity
  for (let index=controls.length-1;index>=0;index--) {
    const control=controls[index]!
    if (pointerType !== 'touch') { if (contains(control)) return control; continue }
    const distance=Math.hypot(x-control.x,y-control.y)*scale
    if (distance<nearestDistance&&(distance<=22||contains(control))) {nearest=control;nearestDistance=distance}
  }
  return nearest
}
export function documentShapeCanvasHandleAt(shape: Pick<DocumentLayoutShape, 'geometry'>, x: number, y: number, zoom: number, view?: DocumentShapeCanvasControlView): DocumentShapeHandle | undefined {
  return documentShapeCanvasControlAt(documentShapeCanvasHandles(shape,zoom,view),x,y,zoom)?.kind
}
export function documentShapeAtPoint(sources: DocumentShapeRasterSources, x: number, y: number, host?: DocumentAuxiliaryBlockHost, includeBehindText = false, includeUnselectable = false): DocumentLayoutShape | undefined {
  const candidates = [...sources.values()].filter(({shape}) => (includeUnselectable || shape.shape.selectable !== false) && sameDocumentBlockHost(shape.host, host)
    && (includeBehindText || shape.shape.placement.wrappingStyle !== DocWrapStyle.BehindText) && x >= shape.x && x <= shape.x + shape.width && y >= shape.y && y <= shape.y + shape.height
    && (!shape.clip || x >= shape.clip.x && x <= shape.clip.x + shape.clip.width && y >= shape.clip.y && y <= shape.clip.y + shape.clip.height))
    .sort((a,b) => Number(b.shape.shape.placement.wrappingStyle === DocWrapStyle.InFrontOfText) - Number(a.shape.shape.placement.wrappingStyle === DocWrapStyle.InFrontOfText)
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
  if (!gesture.handle && gesture.shape.shape.placement.wrappingStyle === DocWrapStyle.Inline && !gesture.shape.glyph.shapeAtom?.group) return gesture.shape.geometry
  return documentShapeTransformGeometry(gesture.shape.geometry, gesture.start, point, gesture.handle, snap)
}
/** Canvas policy from fixed Transformer._fixMoveLtRb/_fixMoveLbRt and MINI_*_LIMIT.
 * The explicit transform helper below keeps its existing opt-in ratio semantics.
 * A Group passes keepRatio=false; native images retain their author ratio setting. */
export function documentShapePointerGeometry(original: DrawingAffineGeometry, start: {x:number;y:number}, point: {x:number;y:number}, handle?: DocumentShapeHandle, keepRatio = true, snapRotation = false): DrawingAffineGeometry {
  if (!handle || handle === 'rotate') return documentShapeTransformGeometry(original,start,point,handle,snapRotation)
  if (point.x === start.x && point.y === start.y) return original
  const {matrix,width,height}=original,horizontal=handle.includes('e')||handle.includes('w'),vertical=handle.includes('n')||handle.includes('s'),
    inverse=invertDrawingAffine(matrix),from=drawingAffinePoint(inverse,start.x,start.y),next=drawingAffinePoint(inverse,point.x,point.y),
    signX=handle.includes('w')?-1:1,signY=handle.includes('n')?-1:1,ratio=width/height
  let dx=next.x-from.x,dy=next.y-from.y
  if (keepRatio && horizontal && vertical) {
    if (handle==='nw'||handle==='se') {
      if ((width+dx)/(height+dy)>ratio) dy=dx/ratio
      else dx=dy*ratio
    } else {
      if (Math.abs((width-dx)/(height+dy))>ratio) dy=-dx/ratio
      else dx=-dy*ratio
    }
  }
  const minimumX=20/(width*Math.hypot(matrix.a,matrix.b)),minimumY=20/(height*Math.hypot(matrix.c,matrix.d))
  let sx=horizontal?Math.max(minimumX,1+signX*dx/width):1,sy=vertical?Math.max(minimumY,1+signY*dy/height):1
  if (keepRatio && horizontal && vertical) sx=sy=Math.max(sx,sy)
  return {...original,matrix:multiplyDrawingAffine(matrix,{a:sx,b:0,c:0,d:sy,e:handle.includes('w')?width*(1-sx):0,f:handle.includes('n')?height*(1-sy):0})}
}
/** Use pointer displacement rather than pointer/anchor ratios: a control has
 * screen area, so pressing near its edge must not offset the opposite corner. */
export function documentShapeTransformGeometry(original: DrawingAffineGeometry, start: {x:number;y:number}, point: {x:number;y:number}, handle?: DocumentShapeHandle, snap = false): DrawingAffineGeometry {
  const matrix = original.matrix
  if (handle === 'rotate') {
    const center = drawingAffinePoint(matrix,original.width/2,original.height/2)
    let angle = Math.atan2(point.y-center.y,point.x-center.x)-Math.atan2(start.y-center.y,start.x-center.x)
    if (snap) angle = Math.round(angle/(Math.PI/12))*Math.PI/12
    const cosine = Math.cos(angle), sine = Math.sin(angle)
    return {...original,matrix:multiplyDrawingAffine({a:cosine,b:sine,c:-sine,d:cosine,e:center.x-cosine*center.x+sine*center.y,f:center.y-sine*center.x-cosine*center.y},matrix)}
  }
  if (handle) {
    const horizontal = handle.includes('e') || handle.includes('w'), vertical = handle.includes('n') || handle.includes('s'),
      inverse = invertDrawingAffine(matrix), fixed = {x:handle.includes('w')?original.width:0,y:handle.includes('n')?original.height:0},
      from = drawingAffinePoint(inverse,start.x,start.y), next = drawingAffinePoint(inverse,point.x,point.y)
    let sx = horizontal ? Math.max(.01,Math.min(100,1+(handle.includes('w')?-1:1)*(next.x-from.x)/original.width)) : 1,
      sy = vertical ? Math.max(.01,Math.min(100,1+(handle.includes('n')?-1:1)*(next.y-from.y)/original.height)) : 1
    // Middle handles resize one axis even while Shift is held, like Univer.
    if (snap && horizontal && vertical) sx = sy = Math.max(sx,sy)
    return {...original,matrix:multiplyDrawingAffine(matrix,{a:sx,b:0,c:0,d:sy,e:fixed.x*(1-sx),f:fixed.y*(1-sy)})}
  }
  return {...original,matrix:{...matrix,e:matrix.e+point.x-start.x,f:matrix.f+point.y-start.y}}
}
export function documentShapeGestureCommand(gesture: DocumentShapeGesture, geometry: DrawingAffineGeometry): DocumentShapeCommand {
  const shape = gesture.shape, projection = multiplyDrawingAffine(shape.geometry.matrix,invertDrawingAffine(shape.shape.geometry.matrix)),
    local = {...geometry,matrix:multiplyDrawingAffine(invertDrawingAffine(projection),geometry.matrix)}, bounds = drawingAffineBounds(geometry)
  const placement = shape.placementOrigin && !shape.glyph.shapeAtom?.group ? {...shape.shape.placement,
    positionH:{relativeFrom:0,posOffset:bounds.left-shape.placementOrigin.x}, positionV:{relativeFrom:1,posOffset:bounds.top-shape.placementOrigin.y}} : undefined
  return {id:'doc.command.update-shape-data',shapeId:shape.shape.id,patch:{geometry:local},...(placement?{placement}:{})}
}
