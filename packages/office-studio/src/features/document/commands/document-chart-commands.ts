import type { DocumentModel } from '../../../domain/model'
import type { DocumentDrawingChartDTO } from '../../../domain/document-charts'
import type { DocumentShapeParagraphAnchorInput } from '../../../domain/document-shapes'
import { cloneModel } from '../../../domain/serialization'
import { documentId,textTargets,findDocumentBlock,runText,collapsedSelection,type DocumentSelection,type RunPatch } from '../model/document-model'
import { documentEditingBlockHost,sameDocumentBlockHost } from '../model/document-block-host'
import { isDocumentTextBoundary } from '../model/document-story'
import { assertDocumentTextSelectionEditable } from '../services/document-text-formatting'
import { assertDocumentPermission,permissionTargetsForChangedBlocks,permissionTargetsForSelection,type DocumentPermissionContext } from '../permissions/document-permissions'
import { assertDocumentWatermarkJson } from '../watermark/document-watermark-model'
import { documentChartPermissionTargets,documentChartPlaceholderIndex,normalizeDocumentCharts,reconcileDocumentChartsAfterTextEdit,setDocumentChartAtom } from '../charts/document-chart-model'
import { encodeDocumentChartPatch,patchDocumentChart,type DocumentChartPatchEnvelope } from '../charts/document-chart-patch'
import { prepareDocumentChartResourceEdit,type DocumentChartDataEditMode } from '../charts/document-chart-resources'
export type DocumentChartCommand=
  |{id:'doc.command.insert-chart';chart:Omit<DocumentDrawingChartDTO,'placement'|'id'> & {id?:string;placement:Omit<DocumentDrawingChartDTO['placement'],'anchor'|'host'>&{anchor:DocumentShapeParagraphAnchorInput}}}
  |({id:'doc.command.update-chart';chartId:string;dataEditMode?:DocumentChartDataEditMode}&DocumentChartPatchEnvelope)
  |{id:'doc.command.remove-chart';chartId:string}
export const DOCUMENT_CHART_COMMAND_IDS=['doc.command.insert-chart','doc.command.update-chart','doc.command.remove-chart']as const
export function isDocumentChartCommand(command:{id:string}):command is DocumentChartCommand{return (DOCUMENT_CHART_COMMAND_IDS as readonly string[]).includes(command.id)}
export function assertDocumentChartEditable(model:DocumentModel,id:string,context:DocumentPermissionContext):DocumentDrawingChartDTO{
  const chart=model.charts?.find(chart=>chart.id===id),point=documentChartPlaceholderIndex(model).get(id),target=point&&textTargets(model).find(target=>(target.cellBlockId??target.blockId)===point.paragraph.id)
  if(!chart||!point||!target)throw new RangeError('图表已删除或不属于当前内容区。')
  assertDocumentTextSelectionEditable(model,{anchor:{...target,offset:point.offset},focus:{...target,offset:point.offset+1}})
  const targets=documentChartPermissionTargets(model,id);assertDocumentPermission(model.permissionRules??[],context,'view',targets);assertDocumentPermission(model.permissionRules??[],context,'edit',targets);return chart
}
export function executeDocumentChartCommand(model:DocumentModel,selection:DocumentSelection,input:DocumentChartCommand,context:DocumentPermissionContext,
  replaceText:(model:DocumentModel,selection:DocumentSelection,text:string,marks?:RunPatch)=>DocumentSelection):DocumentSelection{
  assertDocumentWatermarkJson(input,true,32*1024*1024)
  const encoded=input.id==='doc.command.update-chart'?encodeDocumentChartPatch(input.patch):undefined,
    command=JSON.parse(JSON.stringify(encoded?{...input,patch:encoded.patch,clear:[...('clear'in input?input.clear??[]:[]),...(encoded.clear??[])]}:input))as DocumentChartCommand,candidate=cloneModel(model);let next=selection
  if(command.id==='doc.command.insert-chart'){
    const anchor=command.chart.placement.anchor,block=findDocumentBlock(candidate,anchor.paragraphId),target=textTargets(candidate).find(target=>(target.cellBlockId??target.blockId)===anchor.paragraphId)
    if(!block||!target)throw new RangeError('图表需要真实的文字段落。')
    const offset=anchor.position==='paragraph-start'?0:anchor.position==='offset'?anchor.offset:runText(block.runs).length
    if(typeof offset!=='number'||!isDocumentTextBoundary(runText(block.runs),offset))throw new RangeError('图表锚点UTF-16边界无效。')
    const point=collapsedSelection({...target,offset}),targets=permissionTargetsForSelection(candidate,point);assertDocumentPermission(candidate.permissionRules??[],context,'edit',targets)
    const id=command.chart.id??documentId('chart');if(candidate.charts?.some(chart=>chart.id===id))throw new RangeError('图表身份重复。')
    next=replaceText(candidate,point,'\uFFFC',{metadata:{chartAtom:{version:1,chartId:id,runId:'pending-chart'}}})
    const paragraph=findDocumentBlock(candidate,anchor.paragraphId)!,run=paragraph.runs.find(run=>run.metadata?.chartAtom&&Reflect.get(run.metadata.chartAtom,'chartId')===id)
    if(!run)throw new RangeError('图表没有创建真实占位字符。');setDocumentChartAtom(run,id)
    const marker=candidate.metadata?.documentEditingBlockSourceHost,host=marker??documentEditingBlockHost(candidate),{anchor:_anchor,...placement}=command.chart.placement
    const chart={...command.chart,id,placement:{...placement,anchor:{paragraphId:paragraph.id,runId:run.id},...(host?{host}:{})}}
    candidate.charts=[...(candidate.charts??[]),...normalizeDocumentCharts([chart])]
  }else{
    const chart=assertDocumentChartEditable(candidate,command.chartId,context)
    if(command.id==='doc.command.remove-chart'){
      const point=documentChartPlaceholderIndex(candidate).get(chart.id)!,target=textTargets(candidate).find(target=>(target.cellBlockId??target.blockId)===point.paragraph.id)!
      next=replaceText(candidate,{anchor:{...target,offset:point.offset},focus:{...target,offset:point.offset+1}},'')
    }else{
      if(command.patch.placement){const placement=command.patch.placement;if(placement.anchor.paragraphId!==chart.placement.anchor.paragraphId||placement.anchor.runId!==chart.placement.anchor.runId||!sameDocumentBlockHost(placement.host,chart.placement.host))throw new RangeError('图表换锚点必须经过真实文字移动事务。')}
      const updated=patchDocumentChart(chart,command)
      candidate.charts=candidate.charts!.map(item=>item.id===chart.id?updated:item)
    }
  }
  prepareDocumentChartResourceEdit(model,candidate,command.id==='doc.command.update-chart'?command.dataEditMode:undefined)
  reconcileDocumentChartsAfterTextEdit(model,candidate)
  assertDocumentPermission(model.permissionRules??[],context,'edit',[...permissionTargetsForChangedBlocks(model,candidate),...(model.charts??[]).filter(chart=>JSON.stringify(chart)!==JSON.stringify(candidate.charts?.find(item=>item.id===chart.id))).flatMap(chart=>documentChartPermissionTargets(model,chart.id))])
  Object.assign(model,candidate);return next
}
