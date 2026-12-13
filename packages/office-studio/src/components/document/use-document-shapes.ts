import { computed, nextTick, onDeactivated, onUnmounted, ref, shallowRef, watch } from 'vue'
import type { FDocument } from '../../api/facade'
import type { DocumentModel } from '../../domain/model'
import type { DocumentDrawingShapeDTO, DocumentShapePlacement } from '../../domain/document-shapes'
import type { ShapeRenderInput, SheetShapeText } from '../../domain/sheet-shapes'
import type { DocumentCommand } from '../../features/document/commands/document-commands'
import type { DocumentShapePatch } from '../../features/document/commands/document-shape-commands'
import { assertDocumentShapeEditable, isDocumentShapeCommand } from '../../features/document/commands/document-shape-commands'
import type { DocumentSelection } from '../../features/document/model/document-model'
import { documentId } from '../../features/document/model/document-model'
import type { DocumentAuxiliaryBlockHost } from '../../features/document/model/document-block-host'
import { sameDocumentBlockHost } from '../../features/document/model/document-block-host'
import { sameDocumentInputLocation, type DocumentInputSession } from '../../features/document/model/document-input-session'
import { documentShapePermissionTargets } from '../../features/document/shapes/document-shape-permissions'
import { permissionTargetsForSelection, resolveDocumentPermission, type DocumentPermissionContext } from '../../features/document/permissions/document-permissions'
import { assertDocumentTextSelectionEditable } from '../../features/document/services/document-text-formatting'
import { documentShapeProjectionForInstance, type DocumentShapeInstancePreference, captureDocumentShapeCanvasTarget, documentShapeCanvasTargetCurrent, documentShapeGestureCommand, type DocumentShapeCanvasTarget } from '../../features/document/controllers/document-shape-canvas'
import { documentLayoutShapes } from '../../features/document/layout/document-shape-layout'
import type { DocumentLayout } from '../../features/document/layout/document-layout-types'
import { DOCUMENT_SHAPE_UI_COMMANDS as UI, type DocumentShapeUiRequest } from '../../api/document-shape-editors'
import { planDocumentShapeUiMutation } from '../../api/document-shape-ui-commands'
import { assertDocumentShapeRequestData } from '../../api/document-shape-command-host'
import { editSheetShapeText, patchSheetShapeText } from '../../features/sheet-shapes/sheet-shape-text-edit'
import { shapeWithAffineTransform } from '../../features/sheet-shapes/shape-affine-transform'
import { prepareDocumentImageSource } from '../../api/document-images'
import { trackDocumentImageTask } from '../../api/document-image-editors'
import type { SheetShapePatch } from '../../features/sheet-shapes/sheet-shape-authoring'
import type { SheetSmartArtOperation } from '../../features/sheet-shapes/sheet-smart-art'
import { SheetSmartArtComputeService } from '../../features/sheet-shapes/sheet-smart-art-compute'
import { sheetSmartArtThemeFromShape } from '../../features/sheet-shapes/sheet-smart-art-theme'
import { sheetSmartArtStableId } from '../../features/sheet-shapes/sheet-smart-art-id'

export function useDocumentShapes(environment:{source():DocumentModel;model():DocumentModel;host():DocumentAuxiliaryBlockHost|undefined;selection():DocumentSelection;
  session():DocumentInputSession|undefined;api():FDocument|undefined;permission():DocumentPermissionContext;inactive():boolean;layout():DocumentLayout|undefined;
  execute(command:DocumentCommand,restoreFocus?:boolean,feedback?:{selectionCurrent:boolean;error?:string}):boolean;focus():void;
  navigate(shape:DocumentDrawingShapeDTO):boolean}) {
  const selectedId=ref<string>(),formatOpen=ref(false),objectsOpen=ref(false),pickerOpen=ref(false),textOpen=ref(false),smartArtOpen=ref(false),toolbarVisible=ref(true),
    error=ref(''),textValue=ref(''),busy=ref(false),target=shallowRef<DocumentShapeCanvasTarget>()
  let disposed=false,applying=false,actor='',controller:AbortController|undefined,closing:DocumentShapeCanvasTarget|undefined
  let panelFocus: (() => void) | undefined, closingPanelFocus: (() => void) | undefined
  const smartArtComputer=new SheetSmartArtComputeService(() => environment.api()?.createAuxiliaryWorker('smartArt') ?? new Worker(new URL('../../features/sheet-shapes/sheet-smart-art.worker.ts', import.meta.url), { type: 'module' }))
  const instance = shallowRef<DocumentShapeInstancePreference>()
  const selected=computed(()=>environment.source().shapes?.find(shape=>shape.id===selectedId.value)),
    userId=computed(()=>environment.permission().userId),
    viewable=computed(()=> (environment.source().shapes??[]).filter(shape=>resolveDocumentPermission(environment.source().permissionRules??[],environment.permission(),'view',documentShapePermissionTargets(environment.source(),shape.id)).allowed)),
    projection=computed(()=>{
      const layout = environment.layout(), shape = selected.value
      if (!shape || !layout) return undefined
      const page = environment.selection().focus.pageAffinity
      return documentShapeProjectionForInstance(documentLayoutShapes(layout), shape.id, environment.host(),
        instance.value ?? (page === undefined ? undefined : { page }))
    }),
    graphics=computed<ShapeRenderInput|undefined>(()=>{if(!selected.value)return undefined;const {placement:_placement,...core}=selected.value;return {...core,geometry:projection.value?.geometry??core.geometry}})
  function capture(shapeId=selectedId.value):DocumentShapeCanvasTarget|undefined{return shapeId?captureDocumentShapeCanvasTarget(environment.source(),shapeId,environment.selection(),environment.host(),environment.session()):undefined}
  function current(value=target.value):boolean{return !!value&&!disposed&&actor===environment.permission().userId&&documentShapeCanvasTargetCurrent(value,{source:environment.source(),model:environment.model(),selection:environment.selection(),host:environment.host(),
    session:environment.session(),requireSession:!!environment.api(),disabled:environment.inactive()})}
  function editable(id=selectedId.value):boolean{if(environment.inactive()||!id)return false;try{assertDocumentShapeEditable(environment.model(),id,environment.permission());return true}catch{return false}}
  const canInsert=computed(()=>{if(environment.inactive())return false;try{assertDocumentTextSelectionEditable(environment.model(),environment.selection());return resolveDocumentPermission(environment.source().permissionRules??[],environment.permission(),'edit',permissionTargetsForSelection(environment.model(),environment.selection())).allowed}catch{return false}})
  function select(shapeId?:string, preferred?:DocumentShapeInstancePreference):boolean{
    if(!shapeId){instance.value=undefined;selectedId.value=undefined;return true}
    const shape=viewable.value.find(shape=>shape.id===shapeId);if(!shape)return false
    if(!sameDocumentBlockHost(shape.placement.host,environment.host())&&!environment.navigate(shape))return false
    if (preferred || selectedId.value !== shapeId) instance.value = preferred && { ...preferred }
    selectedId.value=shapeId;target.value=capture(shapeId);actor=environment.permission().userId;error.value='';return true
  }
  // ONLYOFFICE web-apps f79972a4, Toolbar.onInsertShapeHide completes editing
  // even when no shape was inserted. Bind that return to this document's live
  // input session so a stale picker cannot steal focus from a newer selection.
  function capturePanelFocus(): () => void {
    const source = environment.source(), api = environment.api(), user = environment.permission().userId,
      selection = JSON.stringify(environment.selection()), host = environment.host(), input = environment.session()
    return () => {
      const latest = environment.session()
      if (disposed || environment.inactive() || source !== environment.source() || api !== environment.api()
        || user !== environment.permission().userId || selection !== JSON.stringify(environment.selection())
        || !sameDocumentBlockHost(host, environment.host())) return
      if ((api || input) && (!input?.valid || !latest?.valid || input.modelRevision !== latest.modelRevision
        || input.generation !== latest.generation || !sameDocumentInputLocation(input.location, latest.location))) return
      environment.focus()
    }
  }
  function close(){controller?.abort();busy.value=false;closing=target.value;closingPanelFocus=target.value?undefined:panelFocus;panelFocus=undefined;formatOpen.value=objectsOpen.value=pickerOpen.value=textOpen.value=smartArtOpen.value=false}
  function closeObjects(): boolean {
    if (!objectsOpen.value) return true
    objectsOpen.value = false
    // Closing this drawer must not cancel another editor or a later input session.
    if (formatOpen.value || textOpen.value || pickerOpen.value || smartArtOpen.value) return true
    closing = target.value
    closingPanelFocus = closing ? undefined : panelFocus
    panelFocus = undefined
    target.value = undefined
    selectedId.value = undefined
    return true
  }
  function closeFormat(): boolean {
    if (!formatOpen.value) return true
    formatOpen.value = false
    if (!objectsOpen.value && !pickerOpen.value && !textOpen.value && !smartArtOpen.value) close()
    return true
  }
  function closed(){
    const value=closing,restore=closingPanelFocus;closing=undefined;closingPanelFocus=undefined
    void nextTick(()=>{
      if(formatOpen.value||textOpen.value||objectsOpen.value||pickerOpen.value||smartArtOpen.value)return
      if(value&&current(value))environment.focus()
      else if(!value)restore?.()
    })
  }
  function commit(command:DocumentCommand,checkTarget=true):boolean{
    if(disposed||environment.inactive()||checkTarget&&(!current()||!editable())){error.value='形状、内容区或输入位置已变化，请重新打开。';return false}
    const feedback={selectionCurrent:true,error:undefined as string|undefined};applying=true
    try{const changed=environment.execute({...command,...(environment.host()?{host:environment.host()}:{})},false,feedback)
      if(!changed){error.value=feedback.error??'形状操作未应用。';return false}
      if(feedback.selectionCurrent)target.value=capture();else close()
      error.value='';return true
    }catch(reason){error.value=reason instanceof Error?reason.message:String(reason);return false}finally{applying=false}
  }
  function show(mode:'format'|'text'|'objects'|'picker'|'smart-art',shapeId=selectedId.value):boolean{
    if(disposed||environment.inactive())return false
    if(shapeId&&!select(shapeId))return false
    if(mode!=='objects'&&mode!=='picker'&&!editable())return false
    if(mode==='picker'&&!canInsert.value)return false
    target.value=capture();actor=environment.permission().userId;error.value=''
    panelFocus=mode==='picker'||mode==='objects'?capturePanelFocus():undefined
    if(mode==='format')formatOpen.value=true
    else if(mode==='text'){if(selected.value?.shapeData?.connector)return false;textValue.value=selected.value?.shapeData?.text?.text??'';textOpen.value=true}
    else if(mode==='objects')objectsOpen.value=true
    else if(mode==='picker')pickerOpen.value=true
    else {if(!selected.value?.shapeData?.smartArt)return false;smartArtOpen.value=true}
    return true
  }
  function patch(value:SheetShapePatch):boolean{
    if(!selected.value)return false
    assertDocumentShapeRequestData(value)
    const {placement:_placement,geometry,clear,...fields}=value,patch:DocumentShapePatch={...fields,...(clear?{clear:clear.filter((key):key is 'name'|'description'|'shapeData'=>['name','description','shapeData'].includes(key))}:{})}
    const projected=projection.value
    if (geometry && instance.value && !projected) {
      error.value = '形状的排版位置已变化，请重新选择后调整。'
      return false
    }
    if(geometry&&projected){const command=documentShapeGestureCommand({target:capture()!,shape:projected,start:{x:0,y:0},pointerId:-1},geometry)
      if(command.id==='doc.command.update-shape-data')return commit({...command,patch:{...command.patch,...patch}})}
    return commit({id:'doc.command.update-shape-data',shapeId:selected.value.id,patch:{...patch,...(geometry?{geometry}:{})}})
  }
  function placement(value:DocumentShapePlacement){return !!selected.value&&commit({id:'doc.command.update-shape-placement',shapeId:selected.value.id,placement:value})}
  function textPatch(value:Partial<SheetShapeText>){if(!selected.value)return false;return patch({shapeData:{...selected.value.shapeData,version:1,text:patchSheetShapeText(selected.value.shapeData?.text??{text:''},value,environment.permission().userId)}})}
  function textConfirm(){if(!selected.value)return;const text=editSheetShapeText(selected.value.shapeData?.text??{text:''},textValue.value,environment.permission().userId);if(patch({shapeData:{...selected.value.shapeData,version:1,text}})){closing=target.value;textOpen.value=false}}
  function rotate(angle:number){if(graphics.value)return patch({geometry:shapeWithAffineTransform(graphics.value,{rotation:angle}).geometry})}
  async function picture(files:readonly File[]){const file=files[0],value=target.value;if(!file||!value||!current(value)||busy.value)return
    const active=new AbortController();controller?.abort();controller=active;busy.value=true;const release=trackDocumentImageTask(value.source,active)
    try{const resource=await prepareDocumentImageSource(file,active.signal,()=>current(value));if(active.signal.aborted||!current(value)||!selected.value)return
      patch({shapeData:{...selected.value.shapeData,version:1,fill:{kind:'picture',picture:{resource,mode:'stretch'}}}})
    }catch(reason){if(!active.signal.aborted)error.value=reason instanceof Error?reason.message:String(reason)}finally{release();if(controller===active){controller=undefined;busy.value=false}}}
  async function smartArt(operation:SheetSmartArtOperation):Promise<boolean>{
    const original=selected.value,value=target.value,data=original?.shapeData?.smartArt
    if(!original||!value||!data||!current(value)||busy.value)return false
    if(Object.keys(data.nodes).length<=128)return commit({id:'doc.command.smart-art',shapeId:original.id,operation})
    const active=new AbortController(),theme=sheetSmartArtThemeFromShape(original),user=environment.permission().userId;controller?.abort();controller=active;busy.value=true
    try{const result=await smartArtComputer.run(data,[operation],{documentId:environment.source().id??'document',revision:environment.api()?.getModelRevision(),generation:environment.api()?.getHistoryGeneration(),userId:user,signal:active.signal,theme,
        assertCurrent(){if(!current(value)||environment.permission().userId!==user)throw new RangeError('SmartArt 作者或输入位置已变化。')}})
      if(active.signal.aborted||!current(value))return false
      return commit({id:'doc.command.smart-art',shapeId:original.id,operation,prepared:{authorSignature:sheetSmartArtStableId('smart-art-author',JSON.stringify(data)),operationSignature:sheetSmartArtStableId('smart-art-operations',JSON.stringify([operation])),themeSignature:theme?.sourceSignature??'',data:result.data}})
    }catch(reason){if(!active.signal.aborted)error.value=reason instanceof Error?reason.message:String(reason);return false}finally{if(controller===active){controller=undefined;busy.value=false}}
  }
  function convert(){const smart=selected.value?.shapeData?.smartArt;if(!smart||!selected.value)return false;const ids=smart.presentationOrder.map(()=>documentId('shape'));return commit({id:'doc.command.convert-smart-art',shapeId:selected.value.id,shapeIds:ids})}
  function dispatch(id:string,params?:unknown):boolean{
    try{assertDocumentShapeRequestData(params??{});const input=params&&typeof params==='object'&&!Array.isArray(params)?{...params}:{}
      if ('unitId' in input && input.unitId !== undefined && input.unitId !== environment.source().id) return false
      const closingPanel = 'value' in input && input.value === 'close' || 'close' in input && input.close === true
      if (id === UI.objects && closingPanel) return closeObjects()
      if (id === UI.closeFormat || id === UI.format && closingPanel) return closeFormat()
      const shapeId='shapeId'in input&&typeof input.shapeId==='string'?input.shapeId:selectedId.value
      if(shapeId&&!select(shapeId))return false
      if(isDocumentShapeCommand({id})){const command={...input,id} as DocumentCommand;return commit(command,id!=='doc.command.insert-shape')}
      const mutation=planDocumentShapeUiMutation(environment.model(),environment.selection(),id,{...input,...(shapeId?{shapeId}:{})},environment.permission().userId)
      if(mutation){const changed=commit(mutation,mutation.id!=='doc.command.insert-shape');if(changed&&mutation.id==='doc.command.insert-shape'){instance.value=undefined;selectedId.value=mutation.shapeId;target.value=capture();pickerOpen.value=false}return changed}
      if(id===UI.format)return show('format',shapeId)
      if(id===UI.text)return show('text',shapeId)
      if(id===UI.objects)return show('objects')
      if(id===UI.insert)return show('picker')
      if(id===UI.smartArt)return show('smart-art',shapeId)
      if(id===UI.floating){toolbarVisible.value=!toolbarVisible.value;return true}
      return false
    }catch(reason){error.value=reason instanceof Error?reason.message:String(reason);return false}
  }
  function accept(request:DocumentShapeUiRequest):boolean{
    const api=environment.api();if(!api||request.source!==environment.source()||request.unitId!==api.id||request.revision!==api.getModelRevision()||request.historyGeneration!==api.getHistoryGeneration()
      ||!sameDocumentBlockHost(request.host,environment.host())||JSON.stringify(request.selection)!==JSON.stringify(environment.selection()))return false
    if (request.close) {
      if (request.kind === 'objects') return closeObjects()
      if (request.kind === 'format') return closeFormat()
      close(); return true
    }
    if(request.kind==='toggle-toolbar'){toolbarVisible.value=!toolbarVisible.value;return true}
    return show(request.kind==='smart-art'?'smart-art':request.kind,request.shapeId)
  }
  watch(environment.api,(api,_previous,cleanup)=>{if(_previous&&api!==_previous)close();if(api){const owner=api.bindShapeEditor(accept);cleanup(()=>owner.dispose())}},{immediate:true})
  watch(()=>[environment.source(),environment.host(),environment.selection(),environment.session()?.generation,environment.permission().userId,environment.inactive()],()=>{if(applying)return
    if(selectedId.value&&!environment.source().shapes?.some(shape=>shape.id===selectedId.value))selectedId.value=undefined
    if((formatOpen.value||textOpen.value||smartArtOpen.value)&&!current()){controller?.abort();busy.value=false;error.value='形状或输入位置已变化，请重新打开。'}
  })
  watch(()=>[environment.source().id,environment.host()],(value,previous)=>{if(value[0]!==previous[0]||!sameDocumentBlockHost(value[1] as DocumentAuxiliaryBlockHost|undefined,previous[1] as DocumentAuxiliaryBlockHost|undefined)){close();select()}})
  onDeactivated(()=>{close();select()});onUnmounted(()=>{disposed=true;close();smartArtComputer.dispose()})
  return {selectedId,selected,userId,viewable,graphics,formatOpen,objectsOpen,pickerOpen,textOpen,smartArtOpen,toolbarVisible,error,textValue,busy,current,editable,canInsert,select,show,close,closeObjects,closeFormat,closed,commit,patch,placement,textPatch,textConfirm,rotate,picture,smartArt,convert,dispatch,accept}
}
