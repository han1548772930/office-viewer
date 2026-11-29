import type {DocumentModel} from '../../../domain/model'
import type {DocumentDrawingRef,DocumentDrawingGroup,DocumentShapePlacement} from '../../../domain/document-shapes'
import type {DrawingAffineGeometry,DrawingAffineMatrix} from '../../../domain/drawing-affine'
import {drawingAffineBounds,drawingAffineFromFrame,multiplyDrawingAffine,normalizeDrawingAffineGeometry,normalizeDrawingAffineMatrix} from '../../../domain/drawing-affine'
import {cloneModel} from '../../../domain/serialization'
import {documentId,textTargets,findDocumentBlock,collapsedSelection,createRun,type RunPatch,type DocumentSelection} from '../model/document-model'
import {sameDocumentBlockHost} from '../model/document-block-host'
import {documentImageEntries,setDocumentImageEntry} from '../images/document-image-model'
import {documentImageWithGeometry} from '../images/document-image-geometry'
import {documentDrawingLeafOwners,normalizeDocumentDrawingState} from '../shapes/document-drawing-state'
import {documentShapeMutationPermissionTargets} from '../shapes/document-shape-permissions'
import {assertDocumentShapeEditable} from './document-shape-commands'
import {assertDocumentImageEditable} from './document-image-commands'
import {assertDocumentChartEditable} from './document-chart-commands'
import {drawingRefKey,drawingDescendants,indexDrawingState,readDrawingState} from '../../drawing-groups/drawing-group-model'
import {assertDocumentPermission,permissionTargetsForChangedBlocks,permissionTargetsForImage,type DocumentPermissionContext} from '../permissions/document-permissions'
import {arrangeDocumentImageOrder} from '../images/document-image-model'
import {assertDocumentWatermarkJson} from '../watermark/document-watermark-model'
import {documentShapePlaceholderIndex,setDocumentShapeAtom,reconcileDocumentShapesAfterTextEdit} from '../shapes/document-shape-anchors'
import {documentChartPlaceholderIndex,setDocumentChartAtom,reconcileDocumentChartsAfterTextEdit} from '../charts/document-chart-model'
import {setDocumentImageAtom} from '../images/document-image-atom'
export interface DocumentDrawingGeometryInput {ref:DocumentDrawingRef;geometry:DrawingAffineGeometry}
export type DocumentDrawingCommand=
  |{id:'doc.command.group-drawings';selection:DocumentDrawingRef[];members:DocumentDrawingGeometryInput[];groupId?:string;placement:DocumentShapePlacement}
  |{id:'doc.command.ungroup-drawings';groupIds:string[];members:DocumentDrawingGeometryInput[];pageOrigin:{x:number;y:number}}
  |{id:'doc.command.transform-drawings';selection:DocumentDrawingRef[];transform:DrawingAffineMatrix;groupPlacements?:Array<{groupId:string;placement:DocumentShapePlacement}>}
  |{id:'doc.command.arrange-drawings';selection:DocumentDrawingRef[];arrange:'front'|'forward'|'back'|'backward'}
export const DOCUMENT_DRAWING_COMMAND_IDS=['doc.command.group-drawings','doc.command.ungroup-drawings','doc.command.transform-drawings','doc.command.arrange-drawings']as const
export function isDocumentDrawingCommand(input:{id:string}):input is DocumentDrawingCommand{return (DOCUMENT_DRAWING_COMMAND_IDS as readonly string[]).includes(input.id)}
function assertLeaf(model:DocumentModel,ref:DocumentDrawingRef,permission:DocumentPermissionContext):void{
  if(ref.kind==='shape')assertDocumentShapeEditable(model,ref.id,permission)
  else if(ref.kind==='chart')assertDocumentChartEditable(model,ref.id,permission)
  else if(ref.kind==='image'){assertDocumentImageEditable(model,ref.id);const targets=permissionTargetsForImage(model,ref.id);assertDocumentPermission(model.permissionRules??[],permission,'view',targets);assertDocumentPermission(model.permissionRules??[],permission,'edit',targets)}
}
function withGeometry(model:DocumentModel,ref:DocumentDrawingRef,geometry:DrawingAffineGeometry):void{
  const valid=normalizeDrawingAffineGeometry(geometry)
  if(ref.kind==='shape')model.shapes=model.shapes!.map(shape=>shape.id===ref.id?{...shape,geometry:valid}:shape)
  else if(ref.kind==='chart')model.charts=model.charts!.map(chart=>chart.id===ref.id?{...chart,geometry:valid,revision:chart.revision+1}:chart)
  else if(ref.kind==='image'){const entry=documentImageEntries(model).find(image=>image.imageId===ref.id);if(!entry)throw new RangeError('绘图图片已删除。');setDocumentImageEntry(entry,documentImageWithGeometry(entry.image,valid))}
}
function geometry(model:DocumentModel,ref:DocumentDrawingRef):DrawingAffineGeometry{
  const result=ref.kind==='shape'?model.shapes?.find(shape=>shape.id===ref.id)?.geometry:ref.kind==='chart'?model.charts?.find(chart=>chart.id===ref.id)?.geometry:ref.kind==='image'?documentImageEntries(model).find(image=>image.imageId===ref.id)?.image.drawingGeometry:undefined
  if(!result)throw new RangeError('绘图变换缺少当前权威几何。');return result
}
export function executeDocumentDrawingCommand(model:DocumentModel,selection:DocumentSelection,input:DocumentDrawingCommand,permission:DocumentPermissionContext,
  replaceText:(model:DocumentModel,selection:DocumentSelection,text:string,marks?:RunPatch)=>DocumentSelection):DocumentSelection{
  assertDocumentWatermarkJson(input,true,32*1024*1024);const command=JSON.parse(JSON.stringify(input))as DocumentDrawingCommand,candidate=cloneModel(model),owners=documentDrawingLeafOwners(candidate),
    state=normalizeDocumentDrawingState(candidate.drawingState,candidate)??{version:1 as const,revision:0,rootOrder:[...owners.values()].map(value=>value.ref),groups:[]},index=indexDrawingState(readDrawingState(state))
  const picked=command.id==='doc.command.ungroup-drawings'?command.groupIds.map(id=>({kind:'group' as const,id})):command.selection
  if(!picked.length||picked.length>1000||new Set(picked.map(drawingRefKey)).size!==picked.length)throw new RangeError('绘图选择无效。')
  const descendants=drawingDescendants(index,picked),leaves=descendants.filter(ref=>ref.kind!=='group')as DocumentDrawingRef[]
  if(leaves.some(ref=>!owners.has(drawingRefKey(ref))))throw new RangeError('绘图选择包含不存在的真实对象。')
  const host=owners.get(drawingRefKey(leaves[0]!))?.host;if(leaves.some(ref=>!sameDocumentBlockHost(owners.get(drawingRefKey(ref))?.host,host)))throw new RangeError('组合绘图必须位于同一内容区。')
  for(const ref of leaves)assertLeaf(candidate,ref,permission)
  let nextSelection=selection
  if(command.id==='doc.command.group-drawings'){
    if(picked.length<2)throw new RangeError('组合需要至少两个对象。')
    const containers=[state.rootOrder,...state.groups.map(group=>group.members)],container=containers.find(items=>picked.every(ref=>items.some(item=>drawingRefKey(item)===drawingRefKey(ref))))
    if(!container)throw new RangeError('组合选择必须属于同一现有绘图层级。')
    const members=new Map(command.members.map(member=>[drawingRefKey(member.ref),member]));if(members.size!==leaves.length||leaves.some(ref=>!members.has(drawingRefKey(ref))))throw new RangeError('组合几何快照必须包含全部真实成员。')
    if(!sameDocumentBlockHost(command.placement.host,host))throw new RangeError('组合锚点宿主与真实成员不同。')
    const id=command.groupId??documentId('drawing-group');if(state.groups.some(group=>group.id===id))throw new RangeError('组合身份重复。')
    for(const ref of leaves)withGeometry(candidate,ref,members.get(drawingRefKey(ref))!.geometry)
    const bounds=[...members.values()].map(member=>drawingAffineBounds(member.geometry)),left=Math.min(...bounds.map(rect=>rect.left)),top=Math.min(...bounds.map(rect=>rect.top)),right=Math.max(...bounds.map(rect=>rect.left+rect.width)),bottom=Math.max(...bounds.map(rect=>rect.top+rect.height)),
      group:DocumentDrawingGroup={id,members:picked,frame:drawingAffineFromFrame({left,top,width:Math.max(.01,right-left),height:Math.max(.01,bottom-top)}),placement:command.placement,...(host?{host}:{})}
    const keys=new Set(picked.map(drawingRefKey)),at=container.findIndex(ref=>keys.has(drawingRefKey(ref)));container.splice(0,container.length,...container.filter(ref=>!keys.has(drawingRefKey(ref))));container.splice(at,0,{kind:'group',id});state.groups.push(group)
  }else if(command.id==='doc.command.transform-drawings'){
    const transform=normalizeDrawingAffineMatrix(command.transform)
    for(const ref of leaves)withGeometry(candidate,ref,{...geometry(candidate,ref),matrix:multiplyDrawingAffine(transform,geometry(candidate,ref).matrix)})
    for(const group of state.groups)if(descendants.some(ref=>ref.kind==='group'&&ref.id===group.id)){group.frame={...group.frame,matrix:multiplyDrawingAffine(transform,group.frame.matrix)}
      const placement=command.groupPlacements?.find(item=>item.groupId===group.id)?.placement;if(placement){if(!sameDocumentBlockHost(placement.host,host)||placement.anchor.paragraphId!==group.placement?.anchor.paragraphId||placement.anchor.runId!==group.placement?.anchor.runId)throw new RangeError('组合变换不能改变真实文字锚点。');group.placement=placement}}
  }else if(command.id==='doc.command.arrange-drawings'){
    const container=[state.rootOrder,...state.groups.map(group=>group.members)].find(items=>picked.every(ref=>items.some(item=>drawingRefKey(item)===drawingRefKey(ref))))
    if(!container)throw new RangeError('绘图排列必须属于同一现有层级。');const byKey=new Map(container.map(ref=>[drawingRefKey(ref),ref])),order=arrangeDocumentImageOrder([...byKey.keys()],picked.map(drawingRefKey),command.arrange);container.splice(0,container.length,...order.map(key=>byKey.get(key)!))
  }else{
    const members=new Map(command.members.map(member=>[drawingRefKey(member.ref),member]));if(leaves.some(ref=>!members.has(drawingRefKey(ref))))throw new RangeError('取消组合需要全部当前成员几何。')
    const root=state.groups.find(group=>group.id===command.groupIds[0]),anchor=root?.placement?.anchor,
      destination=anchor&&findDocumentBlock(candidate,anchor.paragraphId),target=destination&&textTargets(candidate).find(target=>(target.cellBlockId??target.blockId)===destination.id)
    if(!destination||!target)throw new RangeError('取消组合缺少组合的真实文字锚点。')
    const sourceRuns=leaves.map(ref=>{const point=ref.kind==='shape'?documentShapePlaceholderIndex(candidate).get(ref.id):ref.kind==='chart'?documentChartPlaceholderIndex(candidate).get(ref.id):undefined,entry=ref.kind==='image'?documentImageEntries(candidate).find(image=>image.imageId===ref.id):undefined
      return {ref,run:cloneModel(point?.run??entry?.inline?.run??createRun('\uFFFC')),image:entry&&cloneModel(entry.image)}})
    for(const ref of leaves){const point=ref.kind==='shape'?documentShapePlaceholderIndex(candidate).get(ref.id):ref.kind==='chart'?documentChartPlaceholderIndex(candidate).get(ref.id):undefined,entry=ref.kind==='image'?documentImageEntries(candidate).find(image=>image.imageId===ref.id):undefined,
      paragraph=point?.paragraph??entry?.block,offset=point?.offset??entry?.inline?.startOffset,from=paragraph&&textTargets(candidate).find(target=>(target.cellBlockId??target.blockId)===paragraph.id)
      if(offset!==undefined&&from)replaceText(candidate,{anchor:{...from,offset},focus:{...from,offset:offset+1}},'')
      else if(entry)entry.container.splice(entry.container.indexOf(entry.block),1)}
    let offset=0
    for(const source of sourceRuns){const {id:_id,text:_text,...marks}=source.run;nextSelection=replaceText(candidate,collapsedSelection({...target,offset}),'\uFFFC',marks)
      const paragraph=findDocumentBlock(candidate,destination.id)!,run=paragraph.runs.find(run=>run.text==='\uFFFC'&&(source.ref.kind==='shape'?Reflect.get(run.metadata?.shapeAtom??{},'shapeId')===source.ref.id:source.ref.kind==='chart'?Reflect.get(run.metadata?.chartAtom??{},'chartId')===source.ref.id:Reflect.get(run.metadata?.imageAtom??{},'imageId')===source.ref.id))
      if(!run)throw new RangeError('取消组合未产生真实独立对象引用。')
      if(source.ref.kind==='shape'){setDocumentShapeAtom(run,source.ref.id);candidate.shapes=candidate.shapes!.map(shape=>shape.id===source.ref.id?{...shape,placement:{...shape.placement,anchor:{paragraphId:paragraph.id,runId:run.id}}}:shape)}
      else if(source.ref.kind==='chart'){setDocumentChartAtom(run,source.ref.id);candidate.charts=candidate.charts!.map(chart=>chart.id===source.ref.id?{...chart,placement:{...chart.placement,anchor:{paragraphId:paragraph.id,runId:run.id}}}:chart)}
      else if(source.image)setDocumentImageAtom(run,source.ref.id,source.image);offset++}
    for(const ref of leaves){const member=members.get(drawingRefKey(ref))!,bounds=drawingAffineBounds(member.geometry);withGeometry(candidate,ref,member.geometry)
      const positionH={relativeFrom:0,posOffset:bounds.left-command.pageOrigin.x},positionV={relativeFrom:0,posOffset:bounds.top-command.pageOrigin.y}
      if(ref.kind==='shape')candidate.shapes=candidate.shapes!.map(shape=>shape.id===ref.id?{...shape,placement:{...shape.placement,wrappingStyle:'inFrontOfText',positionH,positionV}}:shape)
      if(ref.kind==='chart')candidate.charts=candidate.charts!.map(chart=>chart.id===ref.id?{...chart,placement:{...chart.placement,wrappingStyle:'inFrontOfText',positionH,positionV}}:chart)
      if(ref.kind==='image'){const entry=documentImageEntries(candidate).find(image=>image.imageId===ref.id)!;setDocumentImageEntry(entry,{...entry.image,wrappingStyle:'inFrontOfText',positionH,positionV})}}
    const ids=new Set(command.groupIds),replacements=new Map(state.groups.filter(group=>ids.has(group.id)).map(group=>[group.id,group.members]));for(const container of [state.rootOrder,...state.groups.filter(group=>!ids.has(group.id)).map(group=>group.members)])container.splice(0,container.length,...container.flatMap(ref=>ref.kind==='group'&&replacements.has(ref.id)?replacements.get(ref.id)!:[ref]));state.groups=state.groups.filter(group=>!ids.has(group.id))
  }
  state.revision++;candidate.drawingState=normalizeDocumentDrawingState(state,candidate)
  reconcileDocumentShapesAfterTextEdit(model,candidate);if(candidate.charts?.length)reconcileDocumentChartsAfterTextEdit(model,candidate)
  assertDocumentPermission(model.permissionRules??[],permission,'edit',[...permissionTargetsForChangedBlocks(model,candidate),...documentShapeMutationPermissionTargets(model,candidate)])
  Object.assign(model,candidate);return nextSelection
}
