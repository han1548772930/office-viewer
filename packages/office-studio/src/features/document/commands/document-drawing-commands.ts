import { DocDrawingKind, DocWrapStyle } from '../../../domain/document-kinds'
import type {DocumentModel} from '../../../domain/model'
import type {DocumentDrawingRef,DocumentDrawingGroup,DocumentDrawingPosition,DocumentShapePlacement} from '../../../domain/document-shapes'
import type {DrawingAffineGeometry,DrawingAffineMatrix} from '../../../domain/drawing-affine'
import {drawingAffineBounds,drawingAffineFromFrame,invertDrawingAffine,multiplyDrawingAffine,normalizeDrawingAffineGeometry,normalizeDrawingAffineMatrix} from '../../../domain/drawing-affine'
import {cloneModel} from '../../../domain/serialization'
import {documentId,textTargets,clampPoint,collapsedSelection,type RunPatch,type DocumentSelection} from '../model/document-model'
import {sameDocumentBlockHost} from '../model/document-block-host'
import {documentImageEntries,documentImageEntryMetadata,setDocumentImageEntry,normalizeDocumentImagePosition} from '../images/document-image-model'
import {documentImageAuthorGeometry,documentImageWithGeometry} from '../images/document-image-geometry'
import {documentDrawingLeafOwners,materializeDocumentGroupImageAnchors,reconcileDocumentDrawingOwners,normalizeDocumentDrawingState} from '../shapes/document-drawing-state'
import {documentShapeMutationPermissionTargets} from '../shapes/document-shape-permissions'
import {assertDocumentShapeEditable} from './document-shape-commands'
import {assertDocumentImageEditable} from './document-image-commands'
import {assertDocumentChartEditable} from './document-chart-commands'
import {drawingRefKey,drawingDescendants,drawingSelection,assertDrawingSelectionDisjoint,indexDrawingState,readDrawingState} from '../../drawing-groups/drawing-group-model'
import {assertDocumentPermission,permissionTargetsForChangedBlocks,permissionTargetsForImage,type DocumentPermissionContext} from '../permissions/document-permissions'
import {arrangeDocumentImageOrder} from '../images/document-image-model'
import {assertDocumentWatermarkJson} from '../watermark/document-watermark-model'
import {documentShapePlaceholderIndex,reconcileDocumentShapesAfterTextEdit} from '../shapes/document-shape-anchors'
import {documentChartPlaceholderIndex,reconcileDocumentChartsAfterTextEdit} from '../charts/document-chart-model'
import {ungroupDocumentDrawings} from './document-drawing-ungroup'
export interface DocumentDrawingGeometryInput {ref:DocumentDrawingRef;geometry:DrawingAffineGeometry}
/** Optional axis updates retain each selected object's real anchor, wrapping and host. */
export interface DocumentDrawingPositionInput {ref:DocumentDrawingRef;positionH?:DocumentDrawingPosition;positionV?:DocumentDrawingPosition}
export type DocumentDrawingCommand=
  |{id:'doc.command.group-drawings';selection:DocumentDrawingRef[];members:DocumentDrawingGeometryInput[];groupId?:string;placement:DocumentShapePlacement}
  |{id:'doc.command.ungroup-drawings';groupIds:string[];members:DocumentDrawingGeometryInput[];pageOrigin:{x:number;y:number};groupOrigins?:Array<{groupId:string;x:number;y:number}>}
  |{id:'doc.command.transform-drawings';selection:DocumentDrawingRef[];transform:DrawingAffineMatrix;groupPlacements?:Array<{groupId:string;placement:DocumentShapePlacement}>;positions?:DocumentDrawingPositionInput[]}
  |{id:'doc.command.arrange-drawings';selection:DocumentDrawingRef[];arrange:'front'|'forward'|'back'|'backward'}
  |{id:'doc.command.remove-drawings';selection:DocumentDrawingRef[]}
export const DOCUMENT_DRAWING_COMMAND_IDS=['doc.command.group-drawings','doc.command.ungroup-drawings','doc.command.transform-drawings','doc.command.arrange-drawings','doc.command.remove-drawings']as const
export function isDocumentDrawingCommand(input:{id:string}):input is DocumentDrawingCommand{return (DOCUMENT_DRAWING_COMMAND_IDS as readonly string[]).includes(input.id)}
function assertLeaf(model:DocumentModel,ref:DocumentDrawingRef,permission:DocumentPermissionContext):void{
  if(ref.kind===DocDrawingKind.Shape)assertDocumentShapeEditable(model,ref.id,permission)
  else if(ref.kind===DocDrawingKind.Chart)assertDocumentChartEditable(model,ref.id,permission)
  else if(ref.kind===DocDrawingKind.Image){assertDocumentImageEditable(model,ref.id);const targets=permissionTargetsForImage(model,ref.id);assertDocumentPermission(model.permissionRules??[],permission,'view',targets);assertDocumentPermission(model.permissionRules??[],permission,'edit',targets)}
}
function withGeometry(model:DocumentModel,ref:DocumentDrawingRef,geometry:DrawingAffineGeometry):void{
  const valid=normalizeDrawingAffineGeometry(geometry)
  if(ref.kind===DocDrawingKind.Shape)model.shapes=model.shapes!.map(shape=>shape.id===ref.id?{...shape,geometry:valid}:shape)
  else if(ref.kind===DocDrawingKind.Chart)model.charts=model.charts!.map(chart=>chart.id===ref.id?{...chart,geometry:valid,revision:chart.revision+1}:chart)
  else if(ref.kind===DocDrawingKind.Image){const entry=documentImageEntries(model).find(image=>image.imageId===ref.id);if(!entry)throw new RangeError('绘图图片已删除。');setDocumentImageEntry(entry,documentImageWithGeometry(entry.image,valid))}
}
function geometry(model:DocumentModel,ref:DocumentDrawingRef):DrawingAffineGeometry{
  const image=ref.kind===DocDrawingKind.Image?documentImageEntries(model).find(image=>image.imageId===ref.id):undefined,
    result=ref.kind===DocDrawingKind.Shape?model.shapes?.find(shape=>shape.id===ref.id)?.geometry:ref.kind===DocDrawingKind.Chart?model.charts?.find(chart=>chart.id===ref.id)?.geometry:image?documentImageAuthorGeometry(image.image,documentImageEntryMetadata(image)):undefined
  if(!result)throw new RangeError('绘图变换缺少当前权威几何。');return result
}
export function executeDocumentDrawingCommand(model:DocumentModel,selection:DocumentSelection,input:DocumentDrawingCommand,permission:DocumentPermissionContext,
  replaceText:(model:DocumentModel,selection:DocumentSelection,text:string,marks?:RunPatch)=>DocumentSelection):DocumentSelection{
  assertDocumentWatermarkJson(input,true,32*1024*1024);const command=JSON.parse(JSON.stringify(input))as DocumentDrawingCommand,candidate=cloneModel(model)
  materializeDocumentGroupImageAnchors(candidate)
  const owners=documentDrawingLeafOwners(candidate),
    state=normalizeDocumentDrawingState(candidate.drawingState,candidate)??{version:1 as const,revision:0,rootOrder:[...owners.values()].map(value=>value.ref),groups:[]},index=indexDrawingState(readDrawingState(state))
  const picked=command.id==='doc.command.ungroup-drawings'?command.groupIds.map(id=>({kind:'group' as const,id})):command.selection
  if(!picked.length||picked.length>1000||new Set(picked.map(drawingRefKey)).size!==picked.length)throw new RangeError('绘图选择无效。')
  drawingSelection(index,picked);assertDrawingSelectionDisjoint(index,picked)
  const descendants=drawingDescendants(index,picked),leaves=descendants.filter(ref=>ref.kind!==DocDrawingKind.Group)as DocumentDrawingRef[]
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
    const nestedFrames=new Map(state.groups.filter(group=>descendants.some(ref=>ref.kind===DocDrawingKind.Group&&ref.id===group.id)).map(group=>{
      const leaf=drawingDescendants(index,[{kind:'group',id:group.id}]).find(ref=>ref.kind!==DocDrawingKind.Group)as DocumentDrawingRef|undefined,
        physical=leaf&&members.get(drawingRefKey(leaf)),local=leaf&&geometry(candidate,leaf)
      if(!physical||!local)throw new RangeError('嵌套组合缺少当前成员的真实几何。')
      return [group.id,{...group.frame,matrix:multiplyDrawingAffine(multiplyDrawingAffine(physical.geometry.matrix,invertDrawingAffine(local.matrix)),group.frame.matrix)}]as const
    }))
    for(const ref of leaves)withGeometry(candidate,ref,members.get(drawingRefKey(ref))!.geometry)
    for(const group of state.groups){const frame=nestedFrames.get(group.id);if(frame)group.frame=frame}
    const bounds=[...members.values()].map(member=>drawingAffineBounds(member.geometry)),left=Math.min(...bounds.map(rect=>rect.left)),top=Math.min(...bounds.map(rect=>rect.top)),right=Math.max(...bounds.map(rect=>rect.left+rect.width)),bottom=Math.max(...bounds.map(rect=>rect.top+rect.height)),
      group:DocumentDrawingGroup={id,members:picked,frame:drawingAffineFromFrame({left,top,width:Math.max(.01,right-left),height:Math.max(.01,bottom-top)}),placement:command.placement,...(host?{host}:{})}
    const keys=new Set(picked.map(drawingRefKey)),at=container.findIndex(ref=>keys.has(drawingRefKey(ref)));container.splice(0,container.length,...container.filter(ref=>!keys.has(drawingRefKey(ref))));container.splice(at,0,{kind:'group',id});state.groups.push(group)
  }else if(command.id==='doc.command.transform-drawings'){
    const transform=normalizeDrawingAffineMatrix(command.transform)
    const hasGeometry=!command.positions||transform.a!==1||transform.b!==0||transform.c!==0||transform.d!==1||transform.e!==0||transform.f!==0
    if(hasGeometry)for(const ref of leaves)withGeometry(candidate,ref,{...geometry(candidate,ref),matrix:multiplyDrawingAffine(transform,geometry(candidate,ref).matrix)})
    for(const group of state.groups)if(descendants.some(ref=>ref.kind===DocDrawingKind.Group&&ref.id===group.id)){if(hasGeometry)group.frame={...group.frame,matrix:multiplyDrawingAffine(transform,group.frame.matrix)}
      const placement=command.groupPlacements?.find(item=>item.groupId===group.id)?.placement;if(placement){if(!sameDocumentBlockHost(placement.host,host)||placement.anchor.paragraphId!==group.placement?.anchor.paragraphId||placement.anchor.runId!==group.placement?.anchor.runId)throw new RangeError('组合变换不能改变真实文字锚点。');group.placement=placement}}
    if(command.positions){
      const keys=new Set(picked.map(drawingRefKey)),updates=command.positions
      if(!Array.isArray(updates)||updates.length!==picked.length||new Set(updates.map(item=>drawingRefKey(item.ref))).size!==updates.length
        ||updates.some(item=>!keys.has(drawingRefKey(item.ref))||!item.positionH&&!item.positionV
          ||Object.keys(item).some(key=>!['ref','positionH','positionV'].includes(key))))throw new RangeError('绘图位置更新必须匹配全部真实选区。')
      for(const item of updates){
        const patch={...(item.positionH?{positionH:normalizeDocumentImagePosition(item.positionH)}:{}),...(item.positionV?{positionV:normalizeDocumentImagePosition(item.positionV,true)}:{})},ref=item.ref
        if(ref.kind===DocDrawingKind.Image){const entry=documentImageEntries(candidate).find(image=>image.imageId===ref.id);if(!entry||(entry.image.wrappingStyle??'inline')==='inline')throw new RangeError('行内或已删除图片不能按方向键移动。');setDocumentImageEntry(entry,{...entry.image,...patch})}
        else if(ref.kind===DocDrawingKind.Shape){const shape=candidate.shapes?.find(shape=>shape.id===ref.id);if(!shape||shape.placement.wrappingStyle===DocWrapStyle.Inline)throw new RangeError('行内或已删除形状不能按方向键移动。');shape.placement={...shape.placement,...patch}}
        else if(ref.kind===DocDrawingKind.Chart){const chart=candidate.charts?.find(chart=>chart.id===ref.id);if(!chart||chart.placement.wrappingStyle===DocWrapStyle.Inline)throw new RangeError('行内或已删除图表不能按方向键移动。');chart.placement={...chart.placement,...patch};if(!hasGeometry)chart.revision++}
        else{const group=state.groups.find(group=>group.id===ref.id);if(!group?.placement||group.placement.wrappingStyle===DocWrapStyle.Inline)throw new RangeError('行内或已删除组合不能按方向键移动。');group.placement={...group.placement,...patch}}
      }
    }
  }else if(command.id==='doc.command.arrange-drawings'){
    const container=[state.rootOrder,...state.groups.map(group=>group.members)].find(items=>picked.every(ref=>items.some(item=>drawingRefKey(item)===drawingRefKey(ref))))
    if(!container)throw new RangeError('绘图排列必须属于同一现有层级。');const byKey=new Map(container.map(ref=>[drawingRefKey(ref),ref])),order=arrangeDocumentImageOrder([...byKey.keys()],picked.map(drawingRefKey),command.arrange);container.splice(0,container.length,...order.map(key=>byKey.get(key)!))
  }else if(command.id==='doc.command.remove-drawings'){
    for(const ref of leaves){const point=ref.kind===DocDrawingKind.Shape?documentShapePlaceholderIndex(candidate).get(ref.id):ref.kind===DocDrawingKind.Chart?documentChartPlaceholderIndex(candidate).get(ref.id):undefined,
      image=ref.kind===DocDrawingKind.Image?documentImageEntries(candidate).find(image=>image.imageId===ref.id):undefined,paragraph=point?.paragraph??image?.block,offset=point?.offset??image?.inline?.startOffset,
      target=paragraph&&textTargets(candidate).find(target=>(target.cellBlockId??target.blockId)===paragraph.id)
      if(image)assertDocumentImageEditable(candidate,ref.id,true)
      if(target&&offset!==undefined)nextSelection=replaceText(candidate,{anchor:{...target,offset},focus:{...target,offset:offset+1}},'')
      else if(image)image.container.splice(image.container.indexOf(image.block),1)
      else throw new RangeError('删除绘图缺少真实内容引用。')
    }
    nextSelection=collapsedSelection(clampPoint(candidate,nextSelection.focus))
  }else{
    nextSelection=ungroupDocumentDrawings(candidate,state,command,selection,permission,replaceText)
  }
  candidate.drawingState=state
  materializeDocumentGroupImageAnchors(candidate)
  state.revision++;candidate.drawingState=state
  reconcileDocumentShapesAfterTextEdit(model,candidate);if(candidate.charts?.length)reconcileDocumentChartsAfterTextEdit(model,candidate)
  reconcileDocumentDrawingOwners(model,candidate);candidate.drawingState=normalizeDocumentDrawingState(candidate.drawingState,candidate)
  assertDocumentPermission(model.permissionRules??[],permission,'edit',[...permissionTargetsForChangedBlocks(model,candidate),...documentShapeMutationPermissionTargets(model,candidate)])
  Object.assign(model,candidate);return nextSelection
}
