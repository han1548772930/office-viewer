import { DocDrawingKind } from '../../../domain/document-kinds'
import { createBlankDocument, type DocumentBlock, type DocumentModel } from '../../../domain/model'
import type { DocumentDrawingHost, DocumentDrawingRef, DocumentDrawingShapeDTO,DocumentDrawingGroup } from '../../../domain/document-shapes'
import type {DocumentDrawingChartDTO} from '../../../domain/document-charts'
import {documentChartPlaceholderIndex,normalizeDocumentCharts,documentChartPermissionTargets} from '../charts/document-chart-model'
import { cloneModel } from '../../../domain/serialization'
import { documentId } from '../model/document-model'
import { documentEditingBlockHost, documentStoredBlockHosts } from '../model/document-block-host'
import { documentShapePlaceholderIndex } from './document-shape-anchors'
import { normalizeDocumentShapes, normalizeDocumentDrawingHost } from './document-shape-model'
import { documentDrawingLeafOwners } from './document-drawing-state'
import { detachSheetShapeConnections, type SheetShapeConnectorContext } from '../../sheet-shapes/sheet-shape-connectors'
import { drawingDescendants, drawingRefKey, indexDrawingState, readDrawingState } from '../../drawing-groups/drawing-group-model'
import { assertDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { documentShapePermissionTargets } from './document-shape-permissions'
import { documentImageEntries } from '../images/document-image-model'
import { assertSheetShapeJson } from '../../sheet-shapes/sheet-shape-model'
import { normalizeDocumentDrawingState } from './document-drawing-state'
import { rebindDocumentShapeNativeSource, rebindDocumentGroupNativeSource } from './document-shape-native-source'
import { withDocumentChartResourceIds } from '../charts/document-chart-resources'
import { copyDocumentDrawingCarrierSources, documentDrawingCarrierClipboardSources, normalizeDocumentDrawingCarrierSources } from './document-drawing-carriers'

export function documentShapeClipboardProjection(model:DocumentModel,blocks:DocumentBlock[]):Record<string,unknown>|undefined{
  const ids=new Set(documentShapePlaceholderIndex({...createBlankDocument(),blocks}).keys()),chartIds=new Set(documentChartPlaceholderIndex({...createBlankDocument(),blocks}).keys())
  const copiedImages=documentImageEntries({blocks})
  if(!ids.size&&!chartIds.size&&!copiedImages.length)return undefined
  const all=normalizeDocumentShapes(model.shapes),shapes=detachSheetShapeConnections(all,new Set(all.filter(shape=>!ids.has(shape.id)).map(shape=>shape.id)),{shapes:all})
  if(shapes.length!==ids.size)throw new RangeError('复制形状没有完整的作者数据。')
  const charts=normalizeDocumentCharts(model.charts).filter(chart=>chartIds.has(chart.id)),leaves=new Set([...ids].map(id=>'shape:'+id));for(const id of chartIds)leaves.add('chart:'+id);for(const image of copiedImages)leaves.add('image:'+image.imageId)
  const raw=model.drawingState&&readDrawingState(model.drawingState)
  const carrierSources = documentDrawingCarrierClipboardSources(model, blocks, [...shapes, ...charts])
  const resources = Object.keys(carrierSources).length ? { drawingCarrierSources: carrierSources } : {}
  if(!raw)return {version:1,shapes,charts,...resources}
  const index=indexDrawingState(raw),groups=(model.drawingState?.groups??[]).filter(group=>drawingDescendants(index,[{kind:'group',id:group.id}]).filter(ref=>ref.kind!==DocDrawingKind.Group).every(ref=>leaves.has(drawingRefKey(ref)))),
    groupIds=new Set(groups.map(group=>group.id)),nested=new Set(groups.flatMap(group=>group.members.map(drawingRefKey))),rootOrder=drawingDescendants(index,raw.rootOrder).filter(ref=>(ref.kind===DocDrawingKind.Group?groupIds.has(ref.id):leaves.has(drawingRefKey(ref)))&&!nested.has(drawingRefKey(ref)))
  return {version:1,shapes,charts,drawingState:{version:1,revision:0,groups,rootOrder},...resources}
}
export function documentShapeClipboardSource(value:unknown,base:DocumentModel):DocumentModel{
  assertSheetShapeJson(value)
  if(!value||typeof value!=='object'||Array.isArray(value)||Reflect.get(value,'version')!==1||Object.keys(value).some(key=>!['version','shapes','charts','drawingState','drawingCarrierSources'].includes(key)))throw new TypeError('复制形状来源无效。')
  return {...base,metadata:{...base.metadata,documentDrawingCarrierSources:normalizeDocumentDrawingCarrierSources(Reflect.get(value,'drawingCarrierSources'))},shapes:normalizeDocumentShapes(Reflect.get(value,'shapes')),charts:normalizeDocumentCharts(Reflect.get(value,'charts')),drawingState:normalizeDocumentDrawingState(Reflect.get(value,'drawingState'))}
}

export interface DocumentShapeCopyContext {
  source: DocumentModel; destination: DocumentModel; host?: DocumentDrawingHost
  permission?: DocumentPermissionContext
  geometry?: SheetShapeConnectorContext['geometry']
}
/** Publish copied authors into the caller's detached transaction, after the
 * shared block copier has remapped every real paragraph/run/image identity. */
export function copyDocumentShapeAuthors(context:DocumentShapeCopyContext,blocks:DocumentBlock[],shapeIds:ReadonlyMap<string,string>,imageIds:ReadonlyMap<string,string>,chartIds:ReadonlyMap<string,string>=new Map()):void{
  if(!shapeIds.size&&!imageIds.size&&!chartIds.size)return
  const source=normalizeDocumentShapes(context.source.shapes),selected=new Set(shapeIds.keys()),removed=new Set(source.filter(shape=>!selected.has(shape.id)).map(shape=>shape.id)),
    originals=detachSheetShapeConnections(source,removed,{shapes:source,...(context.geometry?{geometry:context.geometry}:{})})
  if(originals.length!==shapeIds.size)throw new RangeError('复制形状缺少对应的真实作者数据。')
  if(context.permission)for(const id of selected){const targets=documentShapePermissionTargets(context.source,id);assertDocumentPermission(context.source.permissionRules??[],context.permission,'view',targets);assertDocumentPermission(context.source.permissionRules??[],context.permission,'copy',targets)}
  if(context.permission)for(const id of chartIds.keys()){const targets=documentChartPermissionTargets(context.source,id);assertDocumentPermission(context.source.permissionRules??[],context.permission,'view',targets);assertDocumentPermission(context.source.permissionRules??[],context.permission,'copy',targets)}
  const marker=context.destination.metadata?.documentEditingBlockSourceHost,
    host=context.host??(marker===undefined?documentEditingBlockHost(context.destination):normalizeDocumentDrawingHost(marker)),
    placeholders=documentShapePlaceholderIndex({...createBlankDocument(),blocks}),existing=context.destination.drawingState?normalizeDocumentDrawingState(context.destination.drawingState):undefined,
    baseRoots=existing?cloneModel(context.destination.drawingState!.rootOrder):[...documentDrawingLeafOwners(context.destination).values()].map(owner=>owner.ref)
  const copies:DocumentDrawingShapeDTO[]=originals.map(original=>{
    const id=shapeIds.get(original.id)!,point=placeholders.get(id)
    if(!point)throw new RangeError('复制形状的真实占位字符不存在。')
    const {host:_oldHost,...placement}=cloneModel(original.placement),shape=cloneModel(original),connector=shape.shapeData?.connector
    if(connector)for(const key of ['start','end']as const){const endpoint=connector[key];if(endpoint.shapeId!==undefined){const mapped=shapeIds.get(endpoint.shapeId);if(!mapped)throw new RangeError('复制连接线保留了范围外的作者绑定。');connector[key]={...endpoint,shapeId:mapped}}}
    const result={...shape,id,placement:{...placement,anchor:{paragraphId:point.paragraph.id,runId:point.run.id},...(host?{host:cloneModel(host)}:{})}}
    rebindDocumentShapeNativeSource(result,shapeIds);return result
  })
  const refs=new Map<string,DocumentDrawingRef>([...shapeIds].map(([old,id])=>['shape:'+old,{kind:'shape' as const,id}]))
  for(const [old,id]of imageIds)refs.set('image:'+old,{kind:'image',id})
  const chartPoints=documentChartPlaceholderIndex({...createBlankDocument(),blocks}),chartCopies:DocumentDrawingChartDTO[]=[]
  for(const original of normalizeDocumentCharts(context.source.charts))if(chartIds.has(original.id)){const id=chartIds.get(original.id)!,point=chartPoints.get(id);if(!point)throw new RangeError('复制图表缺少真实引用。');const {host:_host,...placement}=original.placement;chartCopies.push(withDocumentChartResourceIds({...cloneModel(original),id,placement:{...placement,anchor:{paragraphId:point.paragraph.id,runId:point.run.id},...(host?{host}:{})}},{chartId:`chart-${id}`,dataSourceId:`data-${id}`}));refs.set('chart:'+original.id,{kind:'chart',id})}
  if(chartCopies.length!==chartIds.size)throw new RangeError('复制图表缺少真实作者数据。')
  const sourceState=context.source.drawingState&&normalizeDocumentDrawingState(context.source.drawingState),sourceIndex=sourceState&&indexDrawingState(sourceState),groups:DocumentDrawingGroup[]=[]
  if(sourceState&&sourceIndex)for(const group of sourceState.groups){const leaves=drawingDescendants(sourceIndex,[{kind:'group',id:group.id}]).filter(ref=>ref.kind!==DocDrawingKind.Group)
    if(leaves.length&&leaves.every(ref=>refs.has(drawingRefKey(ref))))refs.set('group:'+group.id,{kind:'group',id:documentId('drawing-group')})}
  if(sourceState)for(const group of sourceState.groups){const mapped=refs.get('group:'+group.id);if(mapped?.kind!==DocDrawingKind.Group)continue
    const {host:_oldHost,...old}=group,copied=cloneModel(old)
    if(copied.placement){const oldRun=group.placement!.anchor.runId,shape=source.find(shape=>shape.placement.anchor.runId===oldRun),chart=(context.source.charts??[]).find(chart=>chart.placement.anchor.runId===oldRun),sourceImage=[...documentImageEntries(context.source),...documentStoredBlockHosts(context.source).flatMap(host=>documentImageEntries({blocks:host.blocks}))].find(image=>(image.inline?.run.id??`block:${image.block.id}`)===oldRun),
      nextShape=shape&&copies.find(copy=>copy.id===shapeIds.get(shape.id)),nextChart=chart&&chartCopies.find(copy=>copy.id===chartIds.get(chart.id)),nextImage=sourceImage&&documentImageEntries({blocks}).find(image=>image.imageId===imageIds.get(sourceImage.imageId)),anchor=nextShape?.placement.anchor??nextChart?.placement.anchor??(nextImage?{paragraphId:nextImage.block.id,runId:nextImage.inline?.run.id??`block:${nextImage.block.id}`}:undefined)
      if(!anchor)throw new RangeError('复制组合缺少重绑后的真实排版锚点。');const {host:_host,...placement}=copied.placement;copied.placement={...placement,anchor,...(host?{host}:{})}}
    groups.push({...copied,id:mapped.id,members:group.members.map(ref=>{const value=refs.get(drawingRefKey(ref));if(!value)throw new RangeError('复制组合的成员身份不完整。');return value}),...(host?{host:cloneModel(host)}:{})})}
  const groupIds=new Map([...refs].filter(([key])=>key.startsWith('group:')).map(([key,value])=>[key.slice(6),value.id]))
  for(const group of groups)rebindDocumentGroupNativeSource(group,shapeIds,groupIds,imageIds,chartIds)
  const nested=new Set(groups.flatMap(group=>group.members.map(drawingRefKey))),order=sourceState?drawingDescendants(indexDrawingState(sourceState),sourceState.rootOrder):originals.map(shape=>({kind:'shape' as const,id:shape.id})),roots:DocumentDrawingRef[]=[]
  for(const ref of order){const value=refs.get(drawingRefKey(ref));if(value&&!nested.has(drawingRefKey(value))&&!roots.some(root=>drawingRefKey(root)===drawingRefKey(value)))roots.push(value)}
  copyDocumentDrawingCarrierSources(context.source, context.destination, blocks, [...copies, ...chartCopies, ...groups])
  context.destination.shapes=[...(context.destination.shapes??[]),...copies]
  if(chartCopies.length)context.destination.charts=[...(context.destination.charts??[]),...chartCopies]
  if(existing||groups.length)context.destination.drawingState={version:1,revision:(existing?.revision??0)+1,groups:[...(context.destination.drawingState?.groups??[]),...groups],rootOrder:[...baseRoots,...roots]}
}
