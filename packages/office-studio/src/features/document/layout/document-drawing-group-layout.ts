import { DocDrawingKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { verticalTableDrawingMatrix } from './document-table-vertical'
import type { DocumentDrawingRef,DocumentShapePlacement } from '../../../domain/document-shapes'
import type { DocumentImage } from '../model/document-model'
import { documentBlockHostId, documentStoredBlockHosts } from '../model/document-block-host'
import { documentImageEntries,documentImageEntryMetadata } from '../images/document-image-model'
import { documentImageAuthorGeometry,documentImageRelativeGeometry } from '../images/document-image-geometry'
import { documentShapePlaceholderIndex } from '../shapes/document-shape-anchors'
import {documentChartPlaceholderIndex} from '../charts/document-chart-model'
import { drawingDescendants,drawingRefKey,indexDrawingState,readDrawingState } from '../../drawing-groups/drawing-group-model'
import { visitDocumentBlocks } from '../model/document-structural-blocks'
import { drawingAffineBounds,multiplyDrawingAffine,type DrawingAffineGeometry } from '../../../domain/drawing-affine'
import type { DocumentLayout,LayoutGlyph,LayoutImage,LayoutLine } from './document-layout-types'
import type { DocumentShapeLayoutGroup } from './document-shape-layout'

export interface DocumentGroupImage {id:string;image:DocumentImage;geometry:DrawingAffineGeometry}
export function documentDrawingGroupLayoutContext(model:DocumentModel):Map<string,DocumentShapeLayoutGroup>{
  const result=new Map<string,DocumentShapeLayoutGroup>();if(!model.drawingState)return result
  const state=readDrawingState(model.drawingState),graph=indexDrawingState(state),shapes=new Map((model.shapes??[]).map(shape=>[shape.id,shape])),charts=new Map((model.charts??[]).map(chart=>[chart.id,chart])),chartAtoms=documentChartPlaceholderIndex(model),atoms=documentShapePlaceholderIndex(model),images=new Map<string,DocumentGroupImage>(),order=new Map<string,number>();let rank=0
  const collect=(part:Pick<DocumentModel,'blocks'>)=>{visitDocumentBlocks(part.blocks,block=>{order.set(block.id,rank++)});for(const entry of documentImageEntries(part))images.set(entry.imageId,{id:entry.imageId,image:entry.image,geometry:documentImageAuthorGeometry(entry.image,documentImageEntryMetadata(entry))})}
  collect(model);for(const host of documentStoredBlockHosts(model))collect({blocks:host.blocks})
  const entries=new Map(documentImageEntries(model).map(entry=>[entry.imageId,entry]));for(const host of documentStoredBlockHosts(model))for(const entry of documentImageEntries({blocks:host.blocks}))entries.set(entry.imageId,entry)
  for(const root of state.rootOrder){if(root.kind!==DocDrawingKind.Group)continue
    const group=model.drawingState.groups.find(group=>group.id===root.id)!,refs=drawingDescendants(graph,[root]).filter(ref=>ref.kind!==DocDrawingKind.Group) as DocumentDrawingRef[]
    if(!refs.length||refs.some(ref=>ref.kind===DocDrawingKind.Chart&&!charts.has(ref.id)||ref.kind===DocDrawingKind.Shape&&!shapes.has(ref.id)||ref.kind===DocDrawingKind.Image&&!images.has(ref.id)))continue
    const address=(ref:DocumentDrawingRef)=>{const point=ref.kind===DocDrawingKind.Shape?atoms.get(ref.id):ref.kind===DocDrawingKind.Chart?chartAtoms.get(ref.id):undefined,entry=ref.kind===DocDrawingKind.Image?entries.get(ref.id):undefined;return {paragraphId:point?.paragraph.id??entry?.block.id??'',runId:point?.run.id??entry?.inline?.run.id??'',offset:point?.offset??entry?.inline?.startOffset??0}}
    const requested=group.placement?.anchor,primary=[...refs].sort((a,b)=>{const left=address(a),right=address(b);return Number(right.paragraphId===requested?.paragraphId&&right.runId===requested.runId)-Number(left.paragraphId===requested?.paragraphId&&left.runId===requested.runId)||(order.get(left.paragraphId)??Infinity)-(order.get(right.paragraphId)??Infinity)||left.offset-right.offset})[0]!,point=address(primary)
    const shape=primary.kind===DocDrawingKind.Shape?shapes.get(primary.id):primary.kind===DocDrawingKind.Chart?charts.get(primary.id):undefined,image=primary.kind===DocDrawingKind.Image?images.get(primary.id)?.image:undefined
    const placement:DocumentShapePlacement=group.placement??(shape?shape.placement:{anchor:{paragraphId:point.paragraphId,runId:point.runId||`block:${point.paragraphId}`},...(group.host?{host:group.host}:{}),wrappingStyle:image?.wrappingStyle??'inline',...(image?.positionH?{positionH:image.positionH}:{}),...(image?.positionV?{positionV:image.positionV}:{})})
    const value:DocumentShapeLayoutGroup={id:group.id,primaryId:primary.id,primaryRef:primary,frame:group.frame,placement,
      shapes:refs.filter((ref):ref is {kind:'shape';id:string}=>ref.kind===DocDrawingKind.Shape).map(ref=>shapes.get(ref.id)!),charts:refs.filter(ref=>ref.kind===DocDrawingKind.Chart).map(ref=>charts.get(ref.id)!),images:refs.filter(ref=>ref.kind===DocDrawingKind.Image).map(ref=>images.get(ref.id)!)}
    for(const ref of refs)result.set(drawingRefKey(ref),value)
  }
  return result
}
/** A single author can have several painted instances on one page, e.g. a repeated table header in another column. */
export function documentDrawingInstanceKey(line: LayoutLine, glyph: LayoutGlyph): string {
  return JSON.stringify([line.page, line.host ? documentBlockHostId(line.host) : null, line.sectionFragment,
    line.column, line.tableCellId, !!line.repeatedHeader, line.rowKey, line.fragmentIndex, glyph.offset, glyph.drawingSourceX ?? glyph.x, glyph.drawingSourceY ?? glyph.y])
}

export { documentDrawingReflowKey, sameDocumentDrawingFlowAddress } from './document-drawing-affinity'

export interface DocumentGroupLayoutInstance {group:DocumentShapeLayoutGroup;line:LayoutLine;glyph:LayoutGlyph;origin:{x:number;y:number};scale:number}
export function documentLayoutGroupInstances(layout:DocumentLayout,
  lines:readonly LayoutLine[]=[...layout.lines,...(layout.auxiliaryContent??[]).flatMap(content=>content.lines),...(layout.noteDecorations??[]).flatMap(content=>content.lines)],
):DocumentGroupLayoutInstance[]{
  const seen=new Set<LayoutLine>(),result:DocumentGroupLayoutInstance[]=[]
  for(const line of lines){
    if(seen.has(line))continue;seen.add(line)
    for(const glyph of line.glyphs){const atom=glyph.shapeAtom,group=atom?.group??glyph.imageAtom?.group??glyph.chartAtom?.group,ref=atom?{kind:'shape' as const,id:atom.shapeId}:glyph.imageAtom?{kind:'image' as const,id:glyph.imageAtom.imageId}:glyph.chartAtom?{kind:'chart' as const,id:glyph.chartAtom.chartId}:undefined
      if(!group||!ref||drawingRefKey(ref)!==drawingRefKey(group.primaryRef))continue
      const box=atom?.box??glyph.imageAtom?.box??glyph.chartAtom!.box,delta=atom?.origin??glyph.imageAtom?.origin??glyph.chartAtom?.origin,origin=delta?{x:glyph.x+delta.dx,y:glyph.y+delta.dy}:{x:glyph.x,y:glyph.y},bounds=drawingAffineBounds(group.frame)
      result.push({group,line,glyph,origin,scale:box.width/Math.max(1e-7,bounds.width)})
    }
  }return result
}
export function documentGroupMemberGeometry(instance:DocumentGroupLayoutInstance,geometry:DrawingAffineGeometry):DrawingAffineGeometry{
  const bounds=drawingAffineBounds(instance.group.frame),{scale,origin}=instance
  const matrix = multiplyDrawingAffine({a:scale,b:0,c:0,d:scale,e:origin.x-bounds.left*scale,f:origin.y-bounds.top*scale},geometry.matrix)
  return { ...geometry, matrix: verticalTableDrawingMatrix(instance.line, origin, bounds.width * scale, bounds.height * scale, matrix) }
}
/** Add composed bitmap members after physical-page translation. Their source
 * atoms remain real text addresses but reserve flow only at the group anchor. */
export function appendDocumentGroupImages(layout:DocumentLayout):void{
  for(const instance of documentLayoutGroupInstances(layout))for(const image of instance.group.images){const geometry=documentGroupMemberGeometry(instance,image.geometry),bounds=drawingAffineBounds(geometry),line=instance.line,
    projected:LayoutImage={blockId:image.id,src:image.image.src,alt:image.image.alt,x:bounds.left,y:bounds.top,width:bounds.width,height:bounds.height,localGeometry:documentImageRelativeGeometry(geometry,bounds.width,bounds.height),page:line.page,host:line.host,clip:line.clip,objectImage:true,
      sectionId:line.sectionId,sectionFragment:line.sectionFragment,column:line.column,tableRootId:line.tableRootId,tableWindowPath:line.tableWindowPath,
      ...(line.tableInnerClip ? {tableInnerClip:{left:line.x+line.tableInnerClip.left-bounds.left,width:line.tableInnerClip.width}} : {}),
      wrappingStyle:instance.group.placement.wrappingStyle,layer:image.image.layer??0,crop:image.image.crop,drawingGroupId:instance.group.id,groupInstanceKey:documentDrawingInstanceKey(line, instance.glyph),tableCellId:line.tableCellId,repeatedHeader:line.repeatedHeader}
    if(line.host){const content=layout.auxiliaryContent?.find(content=>content.page===line.page&&content.lines.includes(line));if(content){content.images.push(projected);continue}const decoration=layout.noteDecorations?.find(content=>content.page===line.page&&content.lines.includes(line));if(decoration){decoration.images.push(projected);continue}}
    layout.images.push(projected);layout.pageContent[line.page]?.images.push(projected)
  }
}
