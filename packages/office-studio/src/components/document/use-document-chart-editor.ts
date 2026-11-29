import {computed,nextTick,onDeactivated,onUnmounted,ref,shallowRef,watch} from 'vue'
import type {DocumentModel} from '../../domain/model'
import type {DocumentDrawingChartDTO} from '../../domain/document-charts'
import type {DocumentAuxiliaryBlockHost} from '../../features/document/model/document-block-host'
import type {DocumentInputSession} from '../../features/document/model/document-input-session'
import {sameDocumentInputLocation} from '../../features/document/model/document-input-session'
import type {DocumentCommand} from '../../features/document/commands/document-commands'
import {assertDocumentChartEditable} from '../../features/document/commands/document-chart-commands'
import {normalizeDocumentCharts} from '../../features/document/charts/document-chart-model'
import {documentId,type DocumentSelection} from '../../features/document/model/document-model'
import {drawingAffineFromFrame} from '../../domain/drawing-affine'
import type {DocumentPermissionContext} from '../../features/document/permissions/document-permissions'
export function useDocumentChartEditor(environment:{model():DocumentModel;source():DocumentModel;selection():DocumentSelection;host():DocumentAuxiliaryBlockHost|undefined;session():DocumentInputSession|undefined;permission():DocumentPermissionContext;inactive():boolean;execute(command:DocumentCommand,restoreFocus?:boolean):boolean;focus():void}){
  const open=ref(false),inserting=ref(false),selectedId=ref<string>(),draft=shallowRef<DocumentDrawingChartDTO>(),error=ref('');let token:{source:DocumentModel;session?:DocumentInputSession;userId:string}|undefined,disposed=false,applying=false
  const selected=computed(()=>environment.model().charts?.find(chart=>chart.id===selectedId.value))
  function current(){const latest=environment.session();return !!token&&!disposed&&!environment.inactive()&&token.source===environment.source()&&token.userId===environment.permission().userId&&(!token.session&&!latest||!!token.session&&!!latest&&token.session.generation===latest.generation&&token.session.modelRevision===latest.modelRevision&&sameDocumentInputLocation(token.session.location,latest.location))}
  function show(id?:string){if(disposed||environment.inactive())return false;const chart=id?environment.model().charts?.find(chart=>chart.id===id):undefined;if(id&&!chart)return false
    if(chart)try{assertDocumentChartEditable(environment.model(),chart.id,environment.permission())}catch{return false}
    const point=environment.selection().focus,chartId=chart?.id??documentId('chart');selectedId.value=chart?.id;inserting.value=!chart
    draft.value=chart??{id:chartId,type:'column',data:{fields:['类别','数值'],records:[['类别1',1]]},geometry:drawingAffineFromFrame({left:0,top:0,width:360,height:220}),placement:{anchor:{paragraphId:point.cellBlockId??point.blockId,runId:'pending-chart'},wrappingStyle:'inline',...(environment.host()?{host:environment.host()}:{})},legend:{visible:true,position:'bottom'},categoryField:0,valueFields:[1],xAxis:{scaleType:'linear'},yAxis:{scaleType:'linear'},revision:0}
    token={source:environment.source(),session:environment.session(),userId:environment.permission().userId};error.value='';open.value=true;return true}
  function close(){open.value=false}
  function closed(){if(current())void nextTick(()=>{if(current()&&!open.value)environment.focus()})}
  function apply(value:DocumentDrawingChartDTO){if(!current()){error.value='图表或输入位置已变化，请重新打开。';return}try{const chart=normalizeDocumentCharts([value])[0]!;applying=true
      const {id,revision:_revision,...patch}=chart,point=environment.selection().focus,{anchor:_anchor,host:_host,...placement}=chart.placement,
        command:DocumentCommand=inserting.value?{id:'doc.command.insert-chart',chart:{...chart,placement:{...placement,anchor:{paragraphId:point.cellBlockId??point.blockId,position:'offset',offset:point.offset}}}}:{id:'doc.command.update-chart',chartId:chart.id,patch}
      if(environment.execute(command,false)){selectedId.value=chart.id;token={source:environment.source(),session:environment.session(),userId:environment.permission().userId};open.value=false}else error.value='图表操作未应用。'
    }catch(reason){error.value=reason instanceof Error?reason.message:String(reason)}finally{applying=false}}
  function remove(){if(selectedId.value&&current()&&environment.execute({id:'doc.command.remove-chart',chartId:selectedId.value})){selectedId.value=undefined;open.value=false}}
  watch(()=>[environment.source(),environment.session()?.generation,environment.permission().userId],()=>{if(open.value&&!applying&&!current())error.value='图表或输入位置已变化，请重新打开。'})
  onDeactivated(close);onUnmounted(()=>{disposed=true;close()});return {open,inserting,selectedId,selected,draft,error,current,show,close,closed,apply,remove}
}
