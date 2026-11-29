import { applySheetSmartArtOperation, layoutSheetSmartArt, normalizeSheetSmartArt } from './sheet-smart-art.ts'
import { SMART_ART_WORKER_VERSION, SMART_ART_WORKER_DECLARATION_RESERVE, smartArtSerializedBytes, type SmartArtWorkerRequest, type SmartArtWorkerResponse } from './sheet-smart-art-worker-protocol.ts'
import { SheetShapeError } from './sheet-shape-model.ts'

const scope=self as unknown as DedicatedWorkerGlobalScope
scope.onmessage=(event:MessageEvent<SmartArtWorkerRequest>)=>{
  const request=event.data,start=performance.now()
  try{
    if(request.version!==SMART_ART_WORKER_VERSION||request.type!=='run'||!Number.isSafeInteger(request.memoryBudgetBytes)||request.memoryBudgetBytes<1024*1024||request.memoryBudgetBytes>512*1024*1024)throw new SheetShapeError('SHEET_SHAPE_SMARTART_WORKER_PROTOCOL','SmartArt Worker协议或内存预算无效。')
    const inputSerializedBytes=smartArtSerializedBytes({data:request.data,operations:request.operations})
    if(SMART_ART_WORKER_DECLARATION_RESERVE+inputSerializedBytes*6>request.memoryBudgetBytes)throw new SheetShapeError('SHEET_SHAPE_SMARTART_WORKER_MEMORY','SmartArt输入对象超过Worker估算工作预算。')
    let data=normalizeSheetSmartArt(request.data)
    for(const operation of request.operations)data=applySheetSmartArtOperation(data,operation,{userId:request.context.userId})
    if(data.structureDirty)data=layoutSheetSmartArt(data,{...data.viewport,userId:request.context.userId})
    const outputSerializedBytes=smartArtSerializedBytes(data),estimatedPeakBytes=SMART_ART_WORKER_DECLARATION_RESERVE+inputSerializedBytes*6+outputSerializedBytes*4
    if(estimatedPeakBytes>request.memoryBudgetBytes)throw new SheetShapeError('SHEET_SHAPE_SMARTART_WORKER_MEMORY','SmartArt输出对象超过Worker估算工作预算。')
    const response:SmartArtWorkerResponse={type:'result',version:1,context:request.context,data,metrics:{elapsedMs:performance.now()-start,inputSerializedBytes,outputSerializedBytes,structuredCloneInputCopies:1,structuredCloneOutputCopies:1,estimatedPeakBytes}}
    scope.postMessage(response)
  }catch(reason){const response:SmartArtWorkerResponse={type:'error',version:1,context:request.context,code:reason instanceof SheetShapeError?reason.code:'SHEET_SHAPE_SMARTART_WORKER_FAILED',message:reason instanceof Error?reason.message:'SmartArt Worker失败。'};scope.postMessage(response)}
}
