import type {DocumentModel} from '../../../domain/model'
import type {DocumentDrawingRef,DocumentShapePlacement} from '../../../domain/document-shapes'
import {drawingAffineBounds,drawingAffineFromFrame,drawingAffinePoint,invertDrawingAffine,multiplyDrawingAffine,type DrawingAffineGeometry,type DrawingAffineMatrix} from '../../../domain/drawing-affine'
import {cloneModel} from '../../../domain/serialization'
import type {DocumentSelection} from '../model/document-model'
import type {DocumentInputSession} from '../model/document-input-session'
import type {DocumentCommand} from '../commands/document-commands'
import {documentLayoutShapes} from '../layout/document-shape-layout'
import {documentLayoutCharts} from '../layout/document-chart-layout'
import {documentLayoutGroupInstances,documentGroupMemberGeometry} from '../layout/document-drawing-group-layout'
import type {DocumentLayout,LayoutRect} from '../layout/document-layout-types'
import {sameDocumentBlockHost,type DocumentAuxiliaryBlockHost} from '../model/document-block-host'
import {drawingDescendants,drawingRefKey,indexDrawingState,readDrawingState} from '../../drawing-groups/drawing-group-model'
import type {DocumentDrawingCommand,DocumentDrawingGeometryInput} from '../commands/document-drawing-commands'
import {documentImageEntries} from '../images/document-image-model'
import {documentChartPermissionTargets} from '../charts/document-chart-model'
import {documentShapePermissionTargets} from '../shapes/document-shape-permissions'
import {permissionTargetsForImage,resolveDocumentPermission,type DocumentPermissionContext} from '../permissions/document-permissions'
export interface DocumentCanvasDrawing extends LayoutRect{ref:DocumentDrawingRef;geometry:DrawingAffineGeometry;page:number;host?:DocumentAuxiliaryBlockHost;groupId?:string;placement?:DocumentShapePlacement}
export interface DocumentDrawingCanvasRequest {source:DocumentModel;selection:DocumentSelection;host?:DocumentAuxiliaryBlockHost;session?:DocumentInputSession;command:DocumentCommand}
export function documentDrawingCanvasRequest(source:DocumentModel,selection:DocumentSelection,command:DocumentCommand,host?:DocumentAuxiliaryBlockHost,session?:DocumentInputSession):DocumentDrawingCanvasRequest{return {source,selection:cloneModel(selection),command,...(host?{host:cloneModel(host)}:{}),...(session?{session:cloneModel(session)}:{})}}
export function documentDrawingGestureGeometry(geometry:DrawingAffineGeometry,start:{x:number;y:number},next:{x:number;y:number},handle?:'nw'|'ne'|'sw'|'se'|'rotate',snap=false):DrawingAffineGeometry{
  if(!handle)return {...geometry,matrix:{...geometry.matrix,e:geometry.matrix.e+next.x-start.x,f:geometry.matrix.f+next.y-start.y}}
  if(handle==='rotate'){const center=drawingAffinePoint(geometry.matrix,geometry.width/2,geometry.height/2);let angle=Math.atan2(next.y-center.y,next.x-center.x)-Math.atan2(start.y-center.y,start.x-center.x);if(snap)angle=Math.round(angle/(Math.PI/12))*Math.PI/12;const c=Math.cos(angle),s=Math.sin(angle);return {...geometry,matrix:multiplyDrawingAffine({a:c,b:s,c:-s,d:c,e:center.x-c*center.x+s*center.y,f:center.y-s*center.x-c*center.y},geometry.matrix)}}
  const inverse=invertDrawingAffine(geometry.matrix),fixed={x:handle.endsWith('w')?geometry.width:0,y:handle.startsWith('n')?geometry.height:0},from=drawingAffinePoint(inverse,start.x,start.y),to=drawingAffinePoint(inverse,next.x,next.y);let sx=Math.max(.01,Math.min(100,(to.x-fixed.x)/(from.x-fixed.x))),sy=Math.max(.01,Math.min(100,(to.y-fixed.y)/(from.y-fixed.y)));if(snap)sx=sy=Math.max(sx,sy)
  return {...geometry,matrix:multiplyDrawingAffine(geometry.matrix,{a:sx,b:0,c:0,d:sy,e:fixed.x*(1-sx),f:fixed.y*(1-sy)})}
}
export function documentDrawingTransformCommand(model:DocumentModel,layout:DocumentLayout,object:DocumentCanvasDrawing,geometry:DrawingAffineGeometry):DocumentCommand{
  const page=layout.pages[object.page]!,bounds=drawingAffineBounds(geometry),worldDelta=multiplyDrawingAffine(geometry.matrix,invertDrawingAffine(object.geometry.matrix))
  if(object.ref.kind==='group'){
    const group=model.drawingState?.groups.find(group=>group.id===object.ref.id);if(!group)throw new RangeError('组合已删除。')
    const projection=multiplyDrawingAffine(object.geometry.matrix,invertDrawingAffine(group.frame.matrix)),transform=multiplyDrawingAffine(multiplyDrawingAffine(invertDrawingAffine(projection),worldDelta),projection),placement=object.placement
    if(!placement)throw new RangeError('组合缺少真实排版位置。')
    return {id:'doc.command.transform-drawings',selection:[object.ref],transform,groupPlacements:[{groupId:group.id,placement:{...placement,wrappingStyle:placement.wrappingStyle==='inline'?'inFrontOfText':placement.wrappingStyle,positionH:{relativeFrom:0,posOffset:bounds.left-page.x},positionV:{relativeFrom:0,posOffset:bounds.top-page.y}}}]}
  }
  if(object.ref.kind==='chart'){
    const chart=model.charts?.find(chart=>chart.id===object.ref.id);if(!chart)throw new RangeError('图表已删除。')
    return {id:'doc.command.update-chart',chartId:chart.id,patch:{geometry,placement:{...chart.placement,wrappingStyle:chart.placement.wrappingStyle==='inline'?'inFrontOfText':chart.placement.wrappingStyle,positionH:{relativeFrom:0,posOffset:bounds.left-page.x},positionV:{relativeFrom:0,posOffset:bounds.top-page.y}}}}
  }
  throw new RangeError('该绘图使用其对应的编辑工具。')
}
export function documentDrawingCanvasObjects(model:DocumentModel,layout:DocumentLayout,host?:DocumentAuxiliaryBlockHost):DocumentCanvasDrawing[]{
  const result:DocumentCanvasDrawing[]=documentLayoutShapes(layout).map(item=>({...item,ref:{kind:'shape',id:item.shape.id},groupId:item.drawingGroupId,placement:item.shape.placement}))
  for(const chart of documentLayoutCharts(layout))result.push({...chart,ref:{kind:'chart',id:chart.chart.id},placement:chart.chart.placement})
  const seen=new Set<object>();for(const image of [...layout.images,...(layout.auxiliaryContent??[]).flatMap(content=>content.images),...(layout.noteDecorations??[]).flatMap(content=>content.images)]){if(seen.has(image)||!image.objectImage)continue;seen.add(image)
    const geometry=image.localGeometry?{...image.localGeometry,matrix:multiplyDrawingAffine({a:1,b:0,c:0,d:1,e:image.x,f:image.y},image.localGeometry.matrix)}:drawingAffineFromFrame({left:image.x+(image.width-(image.paintWidth??image.width))/2,top:image.y+(image.height-(image.paintHeight??image.height))/2,width:image.paintWidth??image.width,height:image.paintHeight??image.height},image.angle??0)
    result.push({...image,ref:{kind:'image',id:image.blockId},geometry,groupId:image.drawingGroupId})}
  for(const instance of documentLayoutGroupInstances(layout)){const geometry=documentGroupMemberGeometry(instance,instance.group.frame),bounds=drawingAffineBounds(geometry);result.push({ref:{kind:'group',id:instance.group.id},geometry,x:bounds.left,y:bounds.top,width:bounds.width,height:bounds.height,page:instance.line.page,host:instance.line.host,placement:instance.group.placement})}
  return result.filter(item=>sameDocumentBlockHost(item.host,host))
}
export function documentDrawingAtPoint(objects:readonly DocumentCanvasDrawing[],x:number,y:number,includeBehind=false):DocumentCanvasDrawing|undefined{
  return [...objects].reverse().find(item=>{if(item.groupId)return false;if(!includeBehind&&item.placement?.wrappingStyle==='behindText')return false;const point=drawingAffinePoint(invertDrawingAffine(item.geometry.matrix),x,y);return point.x>=0&&point.x<=item.geometry.width&&point.y>=0&&point.y<=item.geometry.height})
}
export function documentDrawingSelectedObjects(objects:readonly DocumentCanvasDrawing[],selection:readonly DocumentDrawingRef[]):DocumentCanvasDrawing[]{return selection.map(ref=>objects.find(item=>drawingRefKey(ref)===drawingRefKey(item.ref))).filter((item):item is DocumentCanvasDrawing=>!!item)}
export function documentDrawingGroupCommand(model:DocumentModel,layout:DocumentLayout,objects:readonly DocumentCanvasDrawing[],selection:DocumentDrawingRef[]):DocumentDrawingCommand{
  const selected=documentDrawingSelectedObjects(objects,selection);if(selected.length!==selection.length||selected.length<2)throw new RangeError('组合需要当前真实对象选区。')
  const state=model.drawingState&&readDrawingState(model.drawingState),leaves=state?drawingDescendants(indexDrawingState(state),selection).filter(ref=>ref.kind!=='group'):selection,
    members:DocumentDrawingGeometryInput[]=leaves.map(ref=>{const object=objects.find(object=>drawingRefKey(object.ref)===drawingRefKey(ref));if(!object)throw new RangeError('组合成员尚无当前物理排版。');return {ref:ref as DocumentDrawingRef,geometry:object.geometry}})
  const primary=selected[0]!,page=layout.pages[primary.page]!,bounds=members.map(member=>drawingAffineBounds(member.geometry)),left=Math.min(...bounds.map(rect=>rect.left)),top=Math.min(...bounds.map(rect=>rect.top)),
    shape=primary.ref.kind==='shape'?model.shapes?.find(shape=>shape.id===primary.ref.id):undefined,chart=primary.ref.kind==='chart'?model.charts?.find(chart=>chart.id===primary.ref.id):undefined,image=primary.ref.kind==='image'?documentImageEntries(model).find(image=>image.imageId===primary.ref.id):undefined,
    anchor=primary.placement?.anchor??shape?.placement.anchor??chart?.placement.anchor??(image?{paragraphId:image.block.id,runId:image.inline?.run.id??`block:${image.block.id}`}:undefined)
  if(!anchor)throw new RangeError('组合缺少真实文字锚点。')
  return {id:'doc.command.group-drawings',selection,members,placement:{anchor,wrappingStyle:'wrapSquare',positionH:{relativeFrom:0,posOffset:left-page.x},positionV:{relativeFrom:0,posOffset:top-page.y},...(primary.host?{host:primary.host}:{})}}
}
export function documentDrawingUngroupCommand(model:DocumentModel,layout:DocumentLayout,objects:readonly DocumentCanvasDrawing[],selection:readonly DocumentDrawingRef[]):DocumentDrawingCommand{
  const groups=selection.filter(ref=>ref.kind==='group');if(groups.length!==selection.length||!model.drawingState)throw new RangeError('取消组合需要真实组合选区。')
  const graph=indexDrawingState(readDrawingState(model.drawingState)),members=drawingDescendants(graph,groups).filter(ref=>ref.kind!=='group').map(ref=>{const object=objects.find(object=>drawingRefKey(object.ref)===drawingRefKey(ref));if(!object)throw new RangeError('组合成员尚无当前排版。');return {ref:ref as DocumentDrawingRef,geometry:object.geometry}}),first=objects.find(object=>drawingRefKey(object.ref)===drawingRefKey(groups[0]!)),page=first&&layout.pages[first.page]
  if(!page)throw new RangeError('组合尚无当前物理页。');return {id:'doc.command.ungroup-drawings',groupIds:groups.map(group=>group.id),members,pageOrigin:{x:page.x,y:page.y}}
}
export function documentDrawingEditable(model:DocumentModel,refs:readonly DocumentDrawingRef[],permission:DocumentPermissionContext):boolean{
  try{const graph=model.drawingState&&indexDrawingState(readDrawingState(model.drawingState)),leaves=graph?drawingDescendants(graph,refs).filter(ref=>ref.kind!=='group'):refs
    const targets=leaves.flatMap(ref=>ref.kind==='shape'?documentShapePermissionTargets(model,ref.id):ref.kind==='chart'?documentChartPermissionTargets(model,ref.id):ref.kind==='image'?permissionTargetsForImage(model,ref.id):[])
    return !!leaves.length&&resolveDocumentPermission(model.permissionRules??[],permission,'view',targets).allowed&&resolveDocumentPermission(model.permissionRules??[],permission,'edit',targets).allowed}catch{return false}
}
