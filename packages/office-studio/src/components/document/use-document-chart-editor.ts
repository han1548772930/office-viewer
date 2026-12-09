import {computed,nextTick,onDeactivated,onUnmounted,ref,shallowRef,watch} from 'vue'
import type {DocumentModel, DocumentPermissionAction} from '../../domain/model'
import type {DocumentDrawingChartDTO} from '../../domain/document-charts'
import type {DocumentAuxiliaryBlockHost} from '../../features/document/model/document-block-host'
import type {DocumentInputSession} from '../../features/document/model/document-input-session'
import {sameDocumentInputLocation} from '../../features/document/model/document-input-session'
import {sameDocumentBlockHost} from '../../features/document/model/document-block-host'
import {cloneModel} from '../../domain/serialization'
import type {DocumentCommand} from '../../features/document/commands/document-commands'
import {assertDocumentChartEditable} from '../../features/document/commands/document-chart-commands'
import {documentChartPermissionTargets,normalizeDocumentCharts} from '../../features/document/charts/document-chart-model'
import {documentChartReplacementPatch} from '../../features/document/charts/document-chart-settings'
import {documentId,type DocumentSelection} from '../../features/document/model/document-model'
import {drawingAffineFromFrame} from '../../domain/drawing-affine'
import type {DocumentPermissionContext} from '../../features/document/permissions/document-permissions'
import {assertDocumentPermission,permissionTargetsForSelection} from '../../features/document/permissions/document-permissions'
import {assertDocumentTextSelectionEditable} from '../../features/document/services/document-text-formatting'
import {equivalentModelData} from '../../platform/commands/model-equivalence'
export function useDocumentChartEditor(environment:{model():DocumentModel;source():DocumentModel;selection():DocumentSelection;host():DocumentAuxiliaryBlockHost|undefined;session():DocumentInputSession|undefined;beginSession?():DocumentInputSession|undefined;permission():DocumentPermissionContext;assertHostAccess?(action:DocumentPermissionAction):void;inactive():boolean;execute(command:DocumentCommand,restoreFocus?:boolean):boolean;focus():void}){
  const open=ref(false),inserting=ref(false),selectedId=ref<string>(),draft=shallowRef<DocumentDrawingChartDTO>(),error=ref('');let token:{source:DocumentModel;session?:DocumentInputSession;userId:string;host?:DocumentAuxiliaryBlockHost;selection:DocumentSelection}|undefined,disposed=false,applying=false
  const selected=computed(()=>environment.model().charts?.find(chart=>chart.id===selectedId.value))
  function capture(session=environment.session()){
    const host=environment.host()
    return {source:environment.source(),session:session&&cloneModel(session),userId:environment.permission().userId,
      host:host&&cloneModel(host),selection:cloneModel(environment.selection())}
  }
  function targetEditable(id?: string): boolean {
    try {
      const model = environment.model(), permission = environment.permission()
      if (id) assertDocumentChartEditable(model, id, permission)
      else {
        const selection = environment.selection()
        if (selection.tableSelection) return false
        assertDocumentTextSelectionEditable(model, selection)
        const targets = permissionTargetsForSelection(model, selection)
        for (const action of ['view', 'edit'] as const) assertDocumentPermission(model.permissionRules ?? [], permission, action, targets)
      }
      return true
    } catch { return false }
  }
  const editable = () => targetEditable(selectedId.value)
  const canInsert = computed(() => !environment.inactive() && targetEditable() && (!open.value || inserting.value))
  function current(){const latest=environment.session();return !!token&&!disposed&&!environment.inactive()&&editable()&&token.source===environment.source()&&token.userId===environment.permission().userId&&sameDocumentBlockHost(token.host,environment.host())&&JSON.stringify(token.selection)===JSON.stringify(environment.selection())&&(!token.session&&!latest||!!token.session?.valid&&!!latest?.valid&&token.session.generation===latest.generation&&token.session.modelRevision===latest.modelRevision&&sameDocumentInputLocation(token.session.location,latest.location))}
  function assertGridAccess(action:DocumentPermissionAction):void{
    if(!open.value||!current())throw new Error('图表或输入位置已变化，请重新打开。')
    const model=environment.model(),id=selectedId.value
    const targets=id?documentChartPermissionTargets(model,id):permissionTargetsForSelection(model,environment.selection())
    assertDocumentPermission(model.permissionRules??[],environment.permission(),action,targets)
    environment.assertHostAccess?.(action)
    if(!current())throw new Error('图表或输入位置已变化，请重新打开。')
  }
  function show(id?:string){if(disposed||environment.inactive())return false;const chart=id?environment.model().charts?.find(chart=>chart.id===id):undefined;if(id&&!chart)return false
    if (!targetEditable(id)) return false
    if(open.value&&current())return selectedId.value===id
    const point=environment.selection().focus,chartId=chart?.id??documentId('chart');selectedId.value=chart?.id;inserting.value=!chart
    draft.value=chart?cloneModel(chart):{id:chartId,type:'column',data:{fields:['类别','数值'],records:[]},geometry:drawingAffineFromFrame({left:0,top:0,width:360,height:220}),placement:{anchor:{paragraphId:point.cellBlockId??point.blockId,runId:'pending-chart'},wrappingStyle:'inline',...(environment.host()?{host:environment.host()}:{})},legend:{visible:true,position:'bottom'},categoryField:0,valueFields:[1],xAxis:{scaleType:'linear'},yAxis:{scaleType:'linear'},revision:0}
    token=capture(environment.beginSession?.()??environment.session())
    if(!current()){token=undefined;return false}
    error.value='';open.value=true;return true}
  function close(){open.value=false}
  function closed(){if(current())void nextTick(()=>{if(current()&&!open.value)environment.focus()})}
  function apply(value:DocumentDrawingChartDTO){if(!current()){error.value='图表或输入位置已变化，请重新打开。';return}try{const chart=normalizeDocumentCharts([value])[0]!;applying=true
      const point=environment.selection().focus,{anchor:_anchor,host:_host,...placement}=chart.placement,previous=environment.model().charts?.find(item=>item.id===chart.id)
      if(!inserting.value&&!previous)throw new RangeError('图表已删除。')
      if(!inserting.value&&equivalentModelData(previous,chart,['revision'])){open.value=false;return}
      const command:DocumentCommand=inserting.value?{id:'doc.command.insert-chart',chart:{...chart,placement:{...placement,anchor:{paragraphId:point.cellBlockId??point.blockId,position:'offset',offset:point.offset}}}}:{id:'doc.command.update-chart',chartId:chart.id,patch:documentChartReplacementPatch(previous!,chart)}
      if(environment.execute(command,false)){selectedId.value=chart.id;token=capture();open.value=false}else error.value='图表操作未应用。'
    }catch(reason){error.value=reason instanceof Error?reason.message:String(reason)}finally{applying=false}}
  function remove(){if(selectedId.value&&current()&&environment.execute({id:'doc.command.remove-chart',chartId:selectedId.value})){selectedId.value=undefined;open.value=false}}
  watch(()=>[environment.source(),environment.session()?.generation,environment.permission().userId],()=>{if(open.value&&!applying&&!current())error.value='图表或输入位置已变化，请重新打开。'})
  onDeactivated(close);onUnmounted(()=>{disposed=true;close()});return {open,inserting,canInsert,selectedId,selected,draft,error,current,assertGridAccess,show,close,closed,apply,remove}
}
