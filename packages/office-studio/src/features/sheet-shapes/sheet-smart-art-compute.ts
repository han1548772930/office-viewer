import type { SheetSmartArtData } from '../../domain/sheet-shapes.ts'
import type { SheetSmartArtOperation } from './sheet-smart-art.ts'
import { assertSheetShapeJson, SheetShapeError } from './sheet-shape-model.ts'
import { SMART_ART_WORKER_VERSION, SMART_ART_WORKER_DECLARATION_RESERVE, smartArtSerializedBytes, type SmartArtWorkerContext, type SmartArtWorkerRequest, type SmartArtWorkerResponse, type SmartArtWorkerMetrics } from './sheet-smart-art-worker-protocol.ts'
import { sheetSmartArtStableId } from './sheet-smart-art-id.ts'
import { assertSheetSmartArtTheme, type SheetSmartArtTheme } from './sheet-smart-art-theme.ts'

export interface SmartArtComputeOptions {documentId:string;revision?:number;generation?:number;userId:string;signal?:AbortSignal;memoryBudgetBytes?:number;timeoutMs?:number;theme?:SheetSmartArtTheme;assertCurrent?():void}
export interface SmartArtComputeResult {data:SheetSmartArtData;metrics:SmartArtWorkerMetrics}
/** One job owns one Worker. Cancellation terminates that owner immediately,
 * including a synchronous constraint solver; it cannot affect another document. */
export class SheetSmartArtComputeService {
  private pending=new Set<{cancel():void}>()
  private disposed=false
  private readonly workerFactory: ()=>Worker;
  constructor(workerFactory:()=>Worker=()=>new Worker(new URL('./sheet-smart-art.worker.ts',import.meta.url),{type:'module'})){
    this.workerFactory = workerFactory;
    }
  run(data:SheetSmartArtData,operations:readonly SheetSmartArtOperation[],options:SmartArtComputeOptions):Promise<SmartArtComputeResult>{
    if(this.disposed)return Promise.reject(new SheetShapeError('SHEET_SHAPE_SMARTART_WORKER_DISPOSED','SmartArt计算服务已释放。'))
    assertSheetSmartArtTheme(options.theme);assertSheetShapeJson({data,operations,...(options.theme?{theme:options.theme}:{})});options.assertCurrent?.()
    if(!options.documentId||!options.userId||![options.revision,options.generation].every(value=>value===undefined||Number.isSafeInteger(value)&&value>=0))return Promise.reject(new SheetShapeError('SHEET_SHAPE_SMARTART_WORKER_PROTOCOL','SmartArt计算上下文无效。'))
    if(options.signal?.aborted)return Promise.reject(new DOMException('SmartArt计算已取消。','AbortError'))
    if(this.pending.size>=2)return Promise.reject(new SheetShapeError('SHEET_SHAPE_SMARTART_WORKER_QUEUE','SmartArt同时计算任务超过2个。'))
    const budget=options.memoryBudgetBytes??128*1024*1024,inputBytes=smartArtSerializedBytes({data,operations,...(options.theme?{theme:options.theme}:{})}),timeout=options.timeoutMs??30000
    if(!Number.isSafeInteger(budget)||budget<1024*1024||budget>512*1024*1024||SMART_ART_WORKER_DECLARATION_RESERVE+inputBytes*6>budget||!Number.isSafeInteger(timeout)||timeout<=0||timeout>300000)return Promise.reject(new SheetShapeError('SHEET_SHAPE_SMARTART_WORKER_MEMORY','SmartArt任务预算或超时无效。'))
    const context:SmartArtWorkerContext={requestId:crypto.randomUUID(),documentId:options.documentId,...(options.revision===undefined?{}:{revision:options.revision}),...(options.generation===undefined?{}:{generation:options.generation}),userId:options.userId,authorSignature:sheetSmartArtStableId('smart-art-author',JSON.stringify(data)),themeSignature:options.theme?.sourceSignature??''}
    return new Promise((resolve,reject)=>{
      const worker=this.workerFactory();let settled=false,timer:ReturnType<typeof setTimeout>|undefined
      const cleanup=()=>{worker.terminate();worker.onmessage=null;worker.onerror=null;worker.onmessageerror=null;options.signal?.removeEventListener('abort',cancel);if(timer!==undefined)clearTimeout(timer);this.pending.delete(job)}
      const finish=(reason?:unknown,result?:SmartArtComputeResult)=>{if(settled)return;settled=true;cleanup();if(reason)reject(reason);else resolve(result!)}
      const cancel=()=>finish(new DOMException('SmartArt计算已取消。','AbortError')),job={cancel};this.pending.add(job)
      worker.onerror=()=>finish(new SheetShapeError('SHEET_SHAPE_SMARTART_WORKER_FAILED','SmartArt Worker运行失败。'))
      worker.onmessageerror=()=>finish(new SheetShapeError('SHEET_SHAPE_SMARTART_WORKER_PROTOCOL','SmartArt Worker返回数据无法读取。'))
      worker.onmessage=(event:MessageEvent<SmartArtWorkerResponse>)=>{
        const response=event.data
        try{if(response.version!==SMART_ART_WORKER_VERSION||JSON.stringify(response.context)!==JSON.stringify(context))throw new SheetShapeError('SHEET_SHAPE_SMARTART_WORKER_PROTOCOL','SmartArt Worker结果宿主或版本不匹配。');options.assertCurrent?.();if(options.signal?.aborted)throw new DOMException('SmartArt计算已取消。','AbortError');if(response.type==='error')throw new SheetShapeError(response.code,response.message);assertSheetShapeJson(response.data);finish(undefined,{data:response.data,metrics:response.metrics})}catch(reason){finish(reason)}
      }
      timer=setTimeout(()=>finish(new SheetShapeError('SHEET_SHAPE_SMARTART_WORKER_TIMEOUT','SmartArt计算超时。')),timeout);options.signal?.addEventListener('abort',cancel,{once:true})
      const request:SmartArtWorkerRequest={type:'run',version:SMART_ART_WORKER_VERSION,context,data,operations:[...operations],memoryBudgetBytes:budget,...(options.theme?{theme:options.theme}:{})};try{worker.postMessage(request)}catch(reason){finish(reason)}
    })
  }
  dispose():void{if(this.disposed)return;this.disposed=true;for(const job of [...this.pending])job.cancel();this.pending.clear()}
}
